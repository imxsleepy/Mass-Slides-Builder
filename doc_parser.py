import io, re
import docx

ALIASES = {
 "Entrance": "entrance hymn|opening", "Penitential": "penitential rite|kyrie|lord have mercy", "Gloria": "",
 "Responsorial Psalm": "psalm|resp. psalm|responsorial",
 "Alleluia": "gospel acclamation|acclamation|allelluia", "Offertory": "", "Hosanna": "holy|holy holy|sanctus",
 "Proclamation": "memorial acclamation|mystery of faith", "Lord's Prayer": "our father|lords prayer",
 "Lamb of God": "agnus dei", "Communion": "", "Recessional": "final|final hymn|closing"}
LOOKUP = {a: k for k, v in ALIASES.items() for a in [k.lower(), *v.split("|")] if a}
MARK = re.compile(r"^\s*(?:(ch|chorus|refrain|response)\s*:|(ch|r)\s*\.|(r)\s*:|(v\s*\d+|verse\s*\d+)\s*[:.])\s*", re.I)

REPEAT = re.compile(r"\(\s*x?\s*\d+\s*x?\s*\)\s*$", re.I)  # "(2)" is a repeat, not a chord

def section_key(name):
    name = (name or "").replace("’", "'").strip().rstrip(":").strip()
    if REPEAT.search(name): return None
    name = re.sub(r"\s*\([^)]*\)\s*$", "", name).strip()
    return LOOKUP.get(name.rstrip(":").strip().lower())

def _docx_lines(data):
    for p in docx.Document(io.BytesIO(data)).paragraphs:
        def bold(run):
            for f in [run, run.style.font if run.style else None]:
                if f is not None and f.bold is not None: return f.bold
            s = p.style
            while s is not None:
                if s.font.bold is not None: return s.font.bold
                s = s.base_style
            return False
        n = sum(len("".join(r.text.split())) for r in p.runs)
        b = sum(len("".join(r.text.split())) for r in p.runs if bold(r))
        for t in p.text.split("\n"):
            yield t, b * 2 > n

def _page_lines(page):
    """Lyric lines of one get_text("dict") page: column by column, margin wraps
    re-joined, and a wide vertical gap reported as a blank line."""
    pieces = [l for block in page["blocks"] for l in block.get("lines", [])
              if "".join(s["text"] for s in l["spans"]).strip()]
    # A second column: many lines sharing one left edge right of the first third.
    starts = [round(l["bbox"][0]) for l in pieces if l["bbox"][0] > 0.4 * page.get("width", 612)]
    split = next((x for x in sorted(starts) if sum(abs(x - y) <= 4 for y in starts) >= 5), None)
    columns = [[], []]
    for l in pieces: columns[split is not None and l["bbox"][0] >= split - 4].append(l)
    rows = []  # per column: [x0, top, x1, bottom, spans]
    for column in columns:
        out = []
        for l in sorted(column, key=lambda l: (round(l["bbox"][1]), l["bbox"][0])):
            x0, y0, x1, y1 = l["bbox"]
            if out and abs(y0 - out[-1][1]) < 0.5 * (y1 - y0):
                out[-1][2] = max(out[-1][2], x1); out[-1][4].extend(l["spans"])
            else: out.append([x0, y0, x1, y1, list(l["spans"])])
        rows.append(out)
    width = max((r[2] - min(q[0] for q in c) for c in rows for r in c), default=0)
    for column in rows:
        if not column: continue
        right = min(r[0] for r in column) + width
        held = None  # [text, bold, x1, bottom]
        for x0, y0, x1, y1, spans in column:
            text = " ".join("".join(s["text"] for s in spans).split())
            n = sum(len("".join(s["text"].split())) for s in spans)
            b = sum(len("".join(s["text"].split())) for s in spans
                    if s["flags"] & 16 or "bold" in s["font"].lower())
            bold = b * 2 > n
            gap = held is not None and y0 - held[3] > 0.7 * (y1 - y0)
            if held and not gap and bold == held[1] and not section_key(text) \
                    and not section_key(held[0]) and not MARK.match(text) and not MARK.fullmatch(held[0]):
                # wrapped if the next line's first word could not have fitted
                need = (x1 - x0) / len(text) * (len(text.split()[0]) + 1)
                tail = held[0][-1]
                if held[2] + need > right and tail not in ".!?" and (text[0].islower() or (tail not in ",;:" and (
                        len(text.split()) <= 2 or held[0].split()[-1].lower() in ("a", "an", "and", "of", "the", "to")))):
                    held = [held[0] + " " + text, bold, x1, y1]; continue
            if held: yield held[0], held[1]
            if gap: yield "", False
            held = [text, bold, x1, y1]
        if held: yield held[0], held[1]

def _pdf_lines(data):
    import fitz
    with fitz.open(stream=data, filetype="pdf") as pdf:
        lines = [x for page in pdf for x in _page_lines(page.get_text("dict"))]
    if not any(t.strip() for t, _ in lines):
        raise ValueError("This PDF has no selectable text (scanned image?). Upload a .docx or a text PDF.")
    return lines

def parse(data):
    """Return {section: [{'lines': [...], 'chorus': bool}]}."""
    out, key, cur, prev_bold, pending = {}, None, None, False, False
    for raw, bold in (_pdf_lines if data[:5] == b"%PDF-" else _docx_lines)(data):
        text = " ".join(raw.split())
        if not text: cur = None; continue
        k = section_key(text)
        if k and (k != key or re.search(r"\([^)]*\)\s*:?$", text)):
            key, cur, pending = k, None, False; out.setdefault(k, []); continue
        if key is None: continue
        m = MARK.match(text)
        if m: text = text[m.end():]
        if m and not text and (m[1] or m[2] or m[3]):
            cur, pending = None, True; continue
        if (cur and cur["lines"] and not m
                and ((len(text.split()) <= 2 and len(cur["lines"][-1]) > 35)
                     or (text[:1].islower() and len(cur["lines"][-1]) >= 30))
                and not cur["lines"][-1].endswith((".", "?", "!"))):
            cur["lines"][-1] += " " + text; continue
        if cur is None or m or (bold != prev_bold and cur["lines"]):
            cur = {"lines": [], "chorus": bool(pending or bold or (m and (m[1] or m[2] or m[3])))}
            pending = False
            out[key].append(cur)
        prev_bold = bold
        if text: cur["lines"].append(text)
        # A non-bold "Response:" in the psalm is one line; the stanza follows it.
        if text and key == "Responsorial Psalm" and m and (m[1] or m[2] or m[3]) and not bold: cur = None
    return {k: [b for b in v if b["lines"]] for k, v in out.items()}

def repeat_chorus(blocks):
    """Chorus keeps its first position, then follows every later verse."""
    first = next((i for i, b in enumerate(blocks) if b["chorus"]), None)
    if first is None: return blocks
    chorus, out = blocks[first], []
    for i, b in enumerate(blocks):
        if b["lines"] == chorus["lines"] and out and out[-1]["lines"] == chorus["lines"]: continue
        out.append(b)
        if i > first and not b["chorus"] and (i + 1 == len(blocks) or not blocks[i + 1]["chorus"]):
            out.append(chorus)
    return out

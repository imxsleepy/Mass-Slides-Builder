import io, re
import docx

ALIASES = {
 "Entrance": "entrance hymn|opening", "Penitential": "penitential rite|kyrie|lord have mercy", "Gloria": "",
 "Responsorial Psalm": "psalm|resp. psalm|responsorial",
 "Alleluia": "gospel acclamation|acclamation|allelluia", "Offertory": "", "Hosanna": "holy|holy holy|sanctus",
 "Proclamation": "memorial acclamation|mystery of faith", "Lord's Prayer": "our father|lords prayer",
 "Lamb of God": "agnus dei", "Communion": "", "Recessional": "final|final hymn|closing"}
LOOKUP = {a: k for k, v in ALIASES.items() for a in [k.lower(), *v.split("|")] if a}
MARK = re.compile(r"^\s*(?:(ch|chorus|refrain|response)\s*:|(r)\s*[.:]|(v\s*\d+|verse\s*\d+)\s*[:.])\s*", re.I)

def section_key(name):
    return LOOKUP.get((name or "").replace("’", "'").strip().rstrip(":").strip().lower())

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

def parse(data):
    """Return {section: [{'lines': [...], 'chorus': bool}]}."""
    out, key, cur, prev_bold = {}, None, None, False
    for raw, bold in _docx_lines(data):
        text = " ".join(raw.split())
        if not text: cur = None; continue
        k = section_key(text)
        if k and k != key:
            key, cur = k, None; out.setdefault(k, []); continue
        if key is None: continue
        m = MARK.match(text)
        if m: text = text[m.end():]
        if (cur and not m and len(text.split()) <= 2 and len(cur["lines"][-1]) > 35
                and not cur["lines"][-1].endswith((".", "?", "!"))):
            cur["lines"][-1] += " " + text; continue
        if cur is None or m or bold != prev_bold:
            cur = {"lines": [], "chorus": bool(bold or (m and (m[1] or m[2])))}
            out[key].append(cur)
        prev_bold = bold
        if text: cur["lines"].append(text)
        # A non-bold "Response:" in the psalm is one line; the stanza follows it.
        if text and key == "Responsorial Psalm" and m and (m[1] or m[2]) and not bold: cur = None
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

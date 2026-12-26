import hashlib
from pathlib import Path
import streamlit as st
from doc_parser import ALIASES, parse, repeat_chorus
from paginator import Box, paginate, to_text, from_text, safe
from pptx_sections import inspect, replace

st.set_page_config(page_title="Mass Slides", layout="wide")
st.title("Mass Slides Builder")
max_font = st.sidebar.slider("Largest font size", 80, 120, 100, step=2)
buffer = st.sidebar.slider("Horizontal safety buffer (%)", 0, 20, 5) / 100
floor = st.sidebar.slider("Smallest font size", 70, 100, 80, step=2)
DEFAULT_DECK = Path(__file__).parent / "base_mass.pptx"
with st.expander("Use a different base PowerPoint (optional)"):
    deck = st.file_uploader("Base Mass PowerPoint", type="pptx")
if deck:
    st.caption(f"Template: {deck.name} (uploaded)")
elif DEFAULT_DECK.exists():
    st.caption(f"Template: {DEFAULT_DECK.name}")
else:
    st.warning("base_mass.pptx is not in the app folder. Add it there, or upload a template above.")
hymns = st.file_uploader("This week's hymns", type=["docx", "pdf"])
if not (hymns and (deck or DEFAULT_DECK.exists())): st.stop()
try:
    data = deck.getvalue() if deck else DEFAULT_DECK.read_bytes()
    found, static = inspect(data)
    doc = parse(hymns.getvalue())
except Exception as e:
    st.error(str(e)); st.stop()

stamp = hashlib.md5(data + hymns.getvalue()).hexdigest()[:8]
chosen, boxes = {}, {}
st.subheader("Sections")
for key in ALIASES:
    status = "Not in PPTX" if key not in found else "Matched" if doc.get(key) else "Not in doc"
    a, b, c = st.columns([3, 2, 3])
    a.write(key); b.write(status)
    if status != "Matched": continue
    if not c.checkbox("Replace", True, key=f"on{stamp}{key}"): continue
    blocks = doc[key]
    if any(x["chorus"] for x in blocks) and c.checkbox(
            "Auto-repeat Chorus after every verse", True, key=f"rep{stamp}{key}"):
        blocks = repeat_chorus(blocks)
    w, h, _ = found[key]
    boxes[key] = Box(w, h, max_font, buffer=buffer, min_pt=floor)
    chosen[key] = to_text(paginate(blocks, boxes[key]))
with st.expander("Untouched static sections"):
    st.write(", ".join(static))
if boxes and not next(iter(boxes.values())).exact:
    st.warning("Arial Black font file not found, so widths are estimated. For exact fitting, copy ariblk.ttf into the app folder.")

for k, x in boxes.items():
    st.sidebar.caption(f"{k} box: {x.args[0]/914400:.1f} x {x.args[1]/914400:.1f} in")
st.subheader("Slide preview (separate slides with ---)")
final = {}
for key, text in chosen.items():
    with st.expander(key, expanded=False):
        edited = st.text_area(key, text, height=300,
                              key=stamp + key + hashlib.md5(f"{text}{max_font}{buffer}{floor}".encode()).hexdigest()[:8])
        final[key], notes = [], []
        for i, lines in enumerate(from_text(edited), 1):
            parts = safe(lines, boxes[key])
            if len(parts) > 1:
                st.info(f"{key}, slide {i} is too long, so it will be split into {len(parts)} slides.")
            for part, size in parts:
                final[key].append((part, size))
                if not boxes[key].best(part): st.error(f"{key}: '{part[0][:30]}' still overflows. Shorten it.")
            notes.append(f"Slide {i}: " + ", ".join(f"{size:g} pt" for _, size in parts))
        st.caption(" | ".join(notes))

if st.button("Generate PowerPoint", type="primary", disabled=not final):
    try:
        st.download_button("Download", replace(data, final), "Mass_updated.pptx")
    except Exception as e:
        st.error(f"Could not build the file: {e}")

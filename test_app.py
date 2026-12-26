import io, zipfile, docx
from pptx import Presentation
from lxml import etree
from doc_parser import parse, repeat_chorus, _page_lines
from paginator import Box, paginate, safe
from pptx_sections import replace, P14

def make_docx():
    d = docx.Document()
    for t, b in [("Mass hymns", False), ("Entrance", False), ("V1: One day every tongue will confess you are", False),
                 ("God", False), ("", False), ("Ch: Sing", True), ("", False), ("Verse two", False)]:
        d.add_paragraph().add_run(t).bold = b
    s = io.BytesIO(); d.save(s); return s.getvalue()

def test_docx_parse_and_repeat():
    blocks = parse(make_docx())["Entrance"]
    assert blocks[0]["lines"] == ["One day every tongue will confess you are God"]
    assert [b["lines"][0][:4] for b in repeat_chorus(blocks)] == ["One ", "Sing", "Vers", "Sing"]

def test_pagination():
    box = Box(12192000, 6858000, 100)
    line = "we lift up your holy name"
    slides = paginate([{"lines": [line] * 4}], box)
    assert len(slides) < 4 and all(box.best(x) for x in slides)
    assert " ".join(" ".join(x) for x in slides) == " ".join([line] * 4)

def test_psalm_response_repeats():
    d = docx.Document()
    for t in ["Psalm", "Response: The Lord is my shepherd", "Fresh and green are the pastures", "", "Near restful waters he leads me"]:
        d.add_paragraph(t)
    s = io.BytesIO(); d.save(s)
    out = repeat_chorus(parse(s.getvalue())["Responsorial Psalm"])
    assert [b["chorus"] for b in out] == [True, False, True, False, True]

def test_section_integrity():
    prs = Presentation()
    for i in range(3):
        prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = f"s{i}"
    ids = [s.get("id") for s in prs.slides._sldIdLst]
    ext = "".join(f'<p14:section name="{n}" id="{{00000000-0000-0000-0000-00000000000{k}}}"><p14:sldIdLst>'
                  f'<p14:sldId id="{ids[k]}"/></p14:sldIdLst></p14:section>'
                  for k, n in enumerate(["Intro", "Entrance", "End"]))
    prs.part._element.append(etree.fromstring(
        '<p:extLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
        f'<p14:sectionLst xmlns:p14="{P14[1:-1]}">{ext}</p14:sectionLst></p:ext></p:extLst>'))
    s = io.BytesIO(); prs.save(s)
    out = replace(s.getvalue(), {"Entrance": [(["one"], 100), (["two"], 90)]})
    x = Presentation(io.BytesIO(out)).part._element
    assert [e.get("id") for e in x.iter(P14 + "sldId")] == [e.get("id") for e in x.sldIdLst]
    a, b = zipfile.ZipFile(s), zipfile.ZipFile(io.BytesIO(out))
    assert a.read("ppt/slides/slide1.xml") == b.read("ppt/slides/slide1.xml")

def test_each_slide_gets_its_own_size():
    box = Box(12192000, 6858000, 100)
    assert box.best(["Jesus is Lord."]).pt == 100
    long = ["Send us your power make us new", "Pour out your joy in our hearts"]
    assert 80 <= box.best(long).pt < 100

def test_chord_headings_ch_dot_and_empty_section():
    d = docx.Document()
    for t in ["Entrance (G)", "Ch. Sing", "", "Verse (2)", "Penitential(G)", "Lord have mercy",
              "Responsorial", "Alleluia()", "Alleluia (2)", "Lord's Prayer (G Maj)", "Our Father"]:
        d.add_paragraph(t)
    s = io.BytesIO(); d.save(s)
    out = parse(s.getvalue())
    assert out["Entrance"] == [{"lines": ["Sing"], "chorus": True}, {"lines": ["Verse (2)"], "chorus": False}]
    assert out["Responsorial Psalm"] == []
    assert out["Alleluia"][0]["lines"] == ["Alleluia (2)"]
    assert set(out) >= {"Penitential", "Lord's Prayer"}

def test_pdf_page_lines_detect_bold_and_gaps():
    line = lambda y, t, f: {"bbox": (0, y, 100, y + 12), "spans": [{"text": t, "font": f, "flags": 0}]}
    page = {"blocks": [{"lines": [line(0, "Sing", "Arial-BoldMT"), line(40, "Verse", "ArialMT")]}]}
    assert list(_page_lines(page)) == [("Sing", True), ("", False), ("Verse", False)]

def test_pdf_columns_wraps_and_lone_ch():
    line = lambda x, y, t, w: {"bbox": (x, y, x + w, y + 11), "spans": [{"text": t, "font": "Arial", "flags": 0}]}
    left = [line(68, 14 * i, t, w) for i, (t, w) in enumerate(
        [("You are seated at the right hand of the", 210), ("Father", 30), ("A", 8), ("B", 8), ("C", 8)])]
    right = [line(296, 14 * i, "Right %d" % i, 40) for i in range(5)]
    got = [t for t, _ in _page_lines({"width": 612, "blocks": [{"lines": left + right}]})]
    assert got[0] == "You are seated at the right hand of the Father" and got[-5] == "Right 0"
    d = docx.Document()
    for t in ["Gloria", "Ch.", "", "Lord Jesus Christ"]: d.add_paragraph(t)
    s = io.BytesIO(); d.save(s)
    assert parse(s.getvalue())["Gloria"] == [{"lines": ["Lord Jesus Christ"], "chorus": True}]

def test_no_slide_overflows():
    box = Box(12192000, 6858000, 100)
    lines = ["Our Father who art in heaven", "Hallowed be thy name", "Thy kingdom come Thy will be done"]
    for text in (lines, [" ".join(lines * 3)]):
        out = safe(text, box)
        assert len(out) > 1 and all(len(s) <= 2 and box.best(s) for s, _ in out)
        assert " ".join(w for s, _ in out for w in s) == " ".join(text)

def test_long_gloria_slide_is_split_and_has_no_shadow():
    box = Box(11893800, 6782912, 100)
    assert box.best(["You alone are the most high, Jesus Christ",
                     "With the Holy Spirit, in the glory of God the Father. Amen."]) is None
    out = replace(open("base_mass.pptx", "rb").read(), {"Gloria": [(["Glory"], 90)]})
    slide = next(s for s in Presentation(io.BytesIO(out)).slides
                 if any(h.has_text_frame and h.text_frame.text == "Glory" for h in s.shapes))
    assert not list(slide._element.iter("{*}outerShdw"))

def test_lyric_boxes_fill_the_slide():
    out = replace(open("base_mass.pptx", "rb").read(), {"Gloria": [(["Glory"], 90)]})
    prs = Presentation(io.BytesIO(out))
    box = next(h for s in prs.slides for h in s.shapes if h.has_text_frame and h.text_frame.text == "Glory")
    assert (box.left, box.top, box.width, box.height) == (0, 0, prs.slide_width, prs.slide_height)

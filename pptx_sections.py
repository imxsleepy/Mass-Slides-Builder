import copy, io, re, zipfile
from pptx import Presentation
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.parts.slide import SlidePart
from doc_parser import section_key

P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

def _sections(prs):
    return list(prs.part._element.iter(P14 + "section"))

def _slide_parts(prs, section):
    by_id = {s.get("id"): s for s in prs.part._element.sldIdLst}
    return [(by_id[e.get("id")], prs.part.related_part(by_id[e.get("id")].get(qn("r:id"))))
            for e in section.iter(P14 + "sldId") if e.get("id") in by_id]

def _text_shape(root):
    shapes = [s for s in root.iter(qn("p:sp")) if "".join(t.text or "" for t in s.iter(qn("a:t"))).strip()]
    return shapes[0] if shapes else None

def _box(part, sp, slide_w, slide_h):
    """Position from the slide, else from its layout/master placeholder."""
    for shape in part.slide.shapes:
        if shape._element is sp or shape.shape_id == int(sp.find(".//" + qn("p:cNvPr")).get("id")):
            r = sp.find(".//" + qn("a:rPr"))
            size = int(r.get("sz")) / 100 if r is not None and r.get("sz") else 100
            width = min(shape.left + shape.width, slide_w) - max(shape.left, 0)
            height = min(shape.top + shape.height, slide_h) - max(shape.top, 0)
            return width, height, size

def inspect(data):
    """-> ({section: (width, height, pt)}, [static section names])"""
    prs, found, static = Presentation(io.BytesIO(data)), {}, []
    for sec in _sections(prs):
        key, parts = section_key(sec.get("name")), _slide_parts(prs, sec)
        sp = _text_shape(parts[0][1]._element) if parts else None
        if key and sp is not None and key not in found: found[key] = _box(parts[0][1], sp, prs.slide_width, prs.slide_height)
        else: static.append(sec.get("name"))
    return found, static

def _fill(sp, lines, pt):
    body = sp.find(qn("p:txBody"))
    paras = body.findall(qn("a:p"))
    rpr = next((r for r in body.iter(qn("a:rPr"))), None)
    ppr = paras[0].find(qn("a:pPr"))
    for p in paras: body.remove(p)
    p = body.makeelement(qn("a:p"), {})
    if ppr is not None: p.append(copy.deepcopy(ppr))
    def props():
        r = copy.deepcopy(rpr) if rpr is not None else p.makeelement(qn("a:rPr"), {})
        if pt: r.set("sz", str(int(pt * 100)))
        if rpr is None:
            r.set("sz", str(int((pt or 100) * 100)))
            r.append(r.makeelement(qn("a:latin"), {"typeface": "Arial Black"}))
        return r
    for i, line in enumerate(lines):
        if i:
            br = p.makeelement(qn("a:br"), {}); br.append(props()); p.append(br)
        run = p.makeelement(qn("a:r"), {}); run.append(props())
        t = run.makeelement(qn("a:t"), {}); t.text = line; run.append(t); p.append(run)
    body.append(p)
    bp = body.find(qn("a:bodyPr"))
    for tag in ("a:noAutofit", "a:normAutofit", "a:spAutoFit"):
        for e in bp.findall(qn(tag)): bp.remove(e)
    # schema order: prstTxWarp, autofit, scene3d...
    at = 1 if bp.find(qn("a:prstTxWarp")) is not None else 0
    bp.insert(at, bp.makeelement(qn("a:noAutofit"), {}))

def _clone(prs, source, lines, number, pt):
    root = copy.deepcopy(source._element)
    for e in root.findall(qn("p:timing")): root.remove(e)
    part = SlidePart(PackURI(f"/ppt/slides/slide{number}.xml"), CT.PML_SLIDE, prs.part.package, root)
    mapping = {}
    for rid, rel in source.rels.items():
        if rel.reltype == RT.NOTES_SLIDE: continue
        mapping[rid] = part.relate_to(rel.target_ref if rel.is_external else rel.target_part,
                                      rel.reltype, is_external=rel.is_external)
    for e in root.iter():
        for name, value in e.attrib.items():
            if name.startswith(R) and value in mapping: e.set(name, mapping[value])
    _fill(_text_shape(root), lines, pt)
    return part

def replace(data, slides_by_section):
    """slides_by_section: {section: [([line, ...], pt), ...]} -> new .pptx bytes"""
    prs = Presentation(io.BytesIO(data))
    lst = prs.part._element.sldIdLst
    number = max(int(m[1]) for n in zipfile.ZipFile(io.BytesIO(data)).namelist()
                 if (m := re.match(r"ppt/slides/slide(\d+)\.xml$", n)))
    next_id = max(int(s.get("id")) for s in lst)
    done = set()
    for sec in _sections(prs):
        key, old = section_key(sec.get("name")), _slide_parts(prs, sec)
        pages = slides_by_section.get(key)
        if not pages or not old or key in done or _text_shape(old[0][1]._element) is None: continue
        done.add(key)
        ids = sec.find(P14 + "sldIdLst")
        for e in list(ids): ids.remove(e)
        for lines, pt in pages:
            number, next_id = number + 1, next_id + 1
            part = _clone(prs, old[0][1], lines, number, pt)
            entry = lst.makeelement(qn("p:sldId"), {"id": str(next_id)})
            entry.set(qn("r:id"), prs.part.relate_to(part, RT.SLIDE))
            old[0][0].addprevious(entry)
            ids.append(ids.makeelement(P14 + "sldId", {"id": str(next_id)}))
        for entry, _ in old:
            rid = entry.get(qn("r:id"))
            lst.remove(entry)
            for show in prs.part._element.iter(qn("p:sld")):
                if show.get(qn("r:id")) == rid: show.getparent().remove(show)
            prs.part.drop_rel(rid)
    saved = io.BytesIO(); prs.save(saved)
    # Put original bytes back for every part we did not intend to change.
    changed = {"[Content_Types].xml", "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"}
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as a, zipfile.ZipFile(saved) as b, \
         zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        originals = set(a.namelist())
        for n in b.namelist():
            z.writestr(n, (a if n in originals and n not in changed else b).read(n))
    return out.getvalue()

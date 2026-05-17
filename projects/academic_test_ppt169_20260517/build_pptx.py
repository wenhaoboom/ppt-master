#!/usr/bin/env python3
"""
SVG-to-PPTX converter (stdlib only, no python-pptx).
Parses SVG elements from svg_output/ and produces native editable PPTX.
Reads speaker notes from notes/ and embeds them.
"""
import zipfile, re, os, sys
from pathlib import Path
from xml.etree import ElementTree as ET

PROJECT = Path(__file__).parent
SVG_DIR = PROJECT / "svg_output"
NOTES_DIR = PROJECT / "notes"
EXPORTS_DIR = PROJECT / "exports"
EXPORTS_DIR.mkdir(exist_ok=True)

W, H = 12192000, 6858000  # 16:9 EMU
SVG_W, SVG_H = 1280, 720
SCALE_X = W / SVG_W
SCALE_Y = H / SVG_H

def emu_x(v): return int(float(v) * SCALE_X)
def emu_y(v): return int(float(v) * SCALE_Y)

NS = {'svg': 'http://www.w3.org/2000/svg', 'xlink': 'http://www.w3.org/1999/xlink'}

# ─── OOXML boilerplate ───
CONTENT_TYPES_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n<Default Extension="xml" ContentType="application/xml"/>\n'
CONTENT_TYPES_TAIL = '</Types>'

ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>'

THEME = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Academic">
<a:themeElements><a:clrScheme name="Academic"><a:dk1><a:srgbClr val="1A1A1A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="2B5B84"/></a:dk2><a:lt2><a:srgbClr val="F5F7FA"/></a:lt2><a:accent1><a:srgbClr val="2B5B84"/></a:accent1><a:accent2><a:srgbClr val="3A8FB7"/></a:accent2><a:accent3><a:srgbClr val="6BA368"/></a:accent3><a:accent4><a:srgbClr val="E0E4E8"/></a:accent4><a:accent5><a:srgbClr val="5C5C5C"/></a:accent5><a:accent6><a:srgbClr val="F5F7FA"/></a:accent6><a:hlink><a:srgbClr val="3A8FB7"/></a:hlink><a:folHlink><a:srgbClr val="2B5B84"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Academic"><a:majorFont><a:latin typeface="Cambria"/><a:ea typeface="SimSun"/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Microsoft YaHei"/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'''

SLIDE_MASTER = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>'''

SLIDE_LAYOUT = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'''

NOTES_SLIDE_TPL = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp></p:spTree></p:cSld></p:notes>'''


def escape_xml(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;").replace("'", "&apos;")


def parse_font_family(ff):
    """Extract first CJK and first Latin font from a CSS font-family string."""
    if not ff:
        return "Calibri", "Microsoft YaHei"
    parts = [p.strip().strip('"').strip("'") for p in ff.split(",")]
    latin = "Calibri"
    ea = "Microsoft YaHei"
    for p in parts:
        if p in ("serif", "sans-serif", "monospace"):
            continue
        if any(c in p for c in ("YaHei", "SimSun", "SimHei", "PingFang", "KaiTi", "FangSong", "Songti", "Heiti")):
            ea = p
            break
    for p in parts:
        if p in ("serif", "sans-serif", "monospace"):
            continue
        if not any(c in p for c in ("YaHei", "SimSun", "SimHei", "PingFang", "KaiTi", "FangSong", "Songti", "Heiti")):
            latin = p
            break
    return latin, ea



shape_id_counter = [1]

def next_id():
    shape_id_counter[0] += 1
    return shape_id_counter[0]


def make_rect_shape(x, y, w, h, fill, fill_opacity=1.0, stroke=None, stroke_w=None, rx=0):
    sid = next_id()
    prst = "roundRect" if rx and float(rx) > 0 else "rect"
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"><a:alpha val="{int(float(fill_opacity)*100000)}"/></a:srgbClr></a:solidFill>' if fill_opacity < 1 else f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
    if fill.lower() == "none":
        fill_xml = '<a:noFill/>'
    line_xml = '<a:ln><a:noFill/></a:ln>'
    if stroke and stroke.lower() != "none":
        sw = int(float(stroke_w or 1) * 12700)
        line_xml = f'<a:ln w="{sw}"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill></a:ln>'
    return f'''<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="Shape{sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{emu_x(x)}" y="{emu_y(y)}"/><a:ext cx="{emu_x(w)}" cy="{emu_y(h)}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}{line_xml}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'''


def make_circle_shape(cx, cy, r, fill, fill_opacity=1.0):
    sid = next_id()
    x = float(cx) - float(r)
    y = float(cy) - float(r)
    d = float(r) * 2
    fill_xml = f'<a:solidFill><a:srgbClr val="{fill}"><a:alpha val="{int(float(fill_opacity)*100000)}"/></a:srgbClr></a:solidFill>' if float(fill_opacity) < 1 else f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>'
    return f'''<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="Circle{sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{emu_x(x)}" y="{emu_y(y)}"/><a:ext cx="{emu_x(d)}" cy="{emu_y(d)}"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>{fill_xml}<a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'''


def make_line_shape(x1, y1, x2, y2, stroke, stroke_w=1):
    sid = next_id()
    lx, ly = min(float(x1), float(x2)), min(float(y1), float(y2))
    rx, ry = max(float(x1), float(x2)), max(float(y1), float(y2))
    w = max(rx - lx, 1)
    h = max(ry - ly, 1)
    sw = int(float(stroke_w) * 12700)
    # Determine flip
    flipH = "1" if float(x1) > float(x2) else "0"
    flipV = "1" if float(y1) > float(y2) else "0"
    return f'''<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{sid}" name="Line{sid}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm flipH="{flipH}" flipV="{flipV}"><a:off x="{emu_x(lx)}" y="{emu_y(ly)}"/><a:ext cx="{emu_x(w)}" cy="{emu_y(h)}"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="{sw}"><a:solidFill><a:srgbClr val="{stroke}"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'''


def collect_text_content(elem):
    """Recursively collect text from element and its tspan children."""
    runs = []
    # Get attributes from parent
    parent_ff = elem.get("font-family", "")
    parent_fs = elem.get("font-size", "20")
    parent_fw = elem.get("font-weight", "")
    parent_fill = elem.get("fill", "1A1A1A")

    # Direct text
    if elem.text and elem.text.strip():
        runs.append((elem.text.strip(), parent_ff, parent_fs, parent_fw, parent_fill))

    # tspan children
    for child in elem:
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == "tspan":
            ff = child.get("font-family", parent_ff)
            fs = child.get("font-size", parent_fs)
            fw = child.get("font-weight", parent_fw)
            fill = child.get("fill", parent_fill)
            txt = (child.text or "") + (child.tail or "")
            if txt.strip():
                runs.append((txt, ff, fs, fw, fill))
        if child.tail and child.tail.strip():
            runs.append((child.tail.strip(), parent_ff, parent_fs, parent_fw, parent_fill))

    return runs


def make_textbox(x, y, w, h, runs, anchor="t", align="l"):
    """Create a text box with multiple runs."""
    sid = next_id()
    algn_map = {"start": "l", "middle": "ctr", "end": "r", "l": "l", "ctr": "ctr", "r": "r"}
    algn = algn_map.get(align, "l")

    runs_xml = ""
    for txt, ff, fs, fw, fill in runs:
        latin, ea = parse_font_family(ff)
        sz = int(float(fs) * 100)  # hundredths of point
        bold = ' b="1"' if fw == "bold" else ""
        color = fill.lstrip("#") if fill.startswith("#") else fill
        if not color or color == "none":
            color = "1A1A1A"
        runs_xml += f'<a:r><a:rPr lang="zh-CN" sz="{sz}"{bold} dirty="0"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:latin typeface="{escape_xml(latin)}"/><a:ea typeface="{escape_xml(ea)}"/></a:rPr><a:t>{escape_xml(txt)}</a:t></a:r>'

    if not runs_xml:
        runs_xml = '<a:r><a:rPr lang="zh-CN" sz="1800" dirty="0"/><a:t> </a:t></a:r>'

    return f'''<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="Text{sid}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{emu_x(x)}" y="{emu_y(y)}"/><a:ext cx="{emu_x(w)}" cy="{emu_y(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="{anchor}"/><a:lstStyle/><a:p><a:pPr algn="{algn}"/>{runs_xml}</a:p></p:txBody></p:sp>'''



def parse_svg_to_shapes(svg_path):
    """Parse SVG file and convert elements to PPTX shape XML strings."""
    tree = ET.parse(str(svg_path))
    root = tree.getroot()
    shapes = []

    def strip_ns(tag):
        return tag.split("}")[-1] if "}" in tag else tag

    def process_element(elem, parent_transform=None):
        tag = strip_ns(elem.tag)

        if tag == "rect":
            x = elem.get("x", "0")
            y = elem.get("y", "0")
            w = elem.get("width", "0")
            h = elem.get("height", "0")
            fill = elem.get("fill", "FFFFFF")
            fill_opacity = elem.get("fill-opacity", "1")
            stroke = elem.get("stroke")
            stroke_w = elem.get("stroke-width", "1")
            rx = elem.get("rx", "0")
            if fill.startswith("#"):
                fill = fill[1:]
            if fill.startswith("url("):
                fill = "F5F7FA"  # fallback for gradients
            if stroke and stroke.startswith("#"):
                stroke = stroke[1:]
            if fill.lower() != "none" or (stroke and stroke.lower() != "none"):
                shapes.append(make_rect_shape(x, y, w, h, fill, float(fill_opacity), stroke, stroke_w, rx))

        elif tag == "circle":
            cx = elem.get("cx", "0")
            cy = elem.get("cy", "0")
            r = elem.get("r", "0")
            fill = elem.get("fill", "FFFFFF")
            fill_opacity = elem.get("fill-opacity", "1")
            if fill.startswith("#"):
                fill = fill[1:]
            if fill.startswith("url("):
                fill = "3A8FB7"
            if fill.lower() != "none":
                shapes.append(make_circle_shape(cx, cy, r, fill, float(fill_opacity)))

        elif tag == "line":
            x1 = elem.get("x1", "0")
            y1 = elem.get("y1", "0")
            x2 = elem.get("x2", "0")
            y2 = elem.get("y2", "0")
            stroke = elem.get("stroke", "E0E4E8")
            stroke_w = elem.get("stroke-width", "1")
            if stroke.startswith("#"):
                stroke = stroke[1:]
            shapes.append(make_line_shape(x1, y1, x2, y2, stroke, stroke_w))

        elif tag == "text":
            x = float(elem.get("x", "0"))
            y = float(elem.get("y", "0"))
            fs = float(elem.get("font-size", "20"))
            anchor = elem.get("text-anchor", "start")

            runs = collect_text_content(elem)
            if not runs:
                return

            # Estimate text width based on content
            total_chars = sum(len(r[0]) for r in runs)
            est_char_w = fs * 0.6
            text_w = max(total_chars * est_char_w, 200)
            text_h = fs * 1.8

            # Adjust x based on text-anchor
            actual_x = x
            if anchor == "middle":
                actual_x = x - text_w / 2
            elif anchor == "end":
                actual_x = x - text_w

            actual_y = y - fs  # SVG y is baseline, PPTX is top

            align = "l"
            if anchor == "middle":
                align = "ctr"
            elif anchor == "end":
                align = "r"

            shapes.append(make_textbox(actual_x, actual_y, text_w, text_h, runs, "t", align))

        elif tag == "g":
            for child in elem:
                process_element(child)

        elif tag == "polygon":
            pass  # Skip small arrow polygons

        elif tag == "use":
            pass  # Icons already embedded in svg_final, skip for now

    # Process all top-level elements (skip defs)
    for elem in root:
        tag = strip_ns(elem.tag)
        if tag == "defs":
            continue
        process_element(elem)

    return shapes


def build_slide_xml(shapes):
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>{"".join(shapes)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'''


def build_notes_xml(text):
    paragraphs = ""
    for line in text.split("\n"):
        line = line.strip()
        if line.startswith("#"):
            continue
        if line == "---":
            continue
        if line:
            paragraphs += f'<a:p><a:r><a:rPr lang="zh-CN" sz="1200" dirty="0"/><a:t>{escape_xml(line)}</a:t></a:r></a:p>'
    if not paragraphs:
        paragraphs = '<a:p><a:endParaRPr lang="zh-CN"/></a:p>'
    return NOTES_SLIDE_TPL.format(paragraphs=paragraphs)


def main():
    svg_files = sorted(SVG_DIR.glob("*.svg"))
    n = len(svg_files)
    print(f"Found {n} SVG files in svg_output/")

    # Load notes
    notes_files = sorted(NOTES_DIR.glob("*.md"))
    notes_map = {}
    for nf in notes_files:
        if nf.name == "total.md":
            continue
        notes_map[nf.stem] = nf.read_text(encoding="utf-8")

    output_path = EXPORTS_DIR / "academic_test.pptx"

    with zipfile.ZipFile(str(output_path), 'w', zipfile.ZIP_DEFLATED) as zf:
        # Content types
        ct = CONTENT_TYPES_HEAD
        ct += f'<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>\n'
        ct += f'<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>\n'
        ct += f'<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>\n'
        ct += f'<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>\n'
        for i in range(1, n + 1):
            ct += f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n'
            ct += f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>\n'
        ct += CONTENT_TYPES_TAIL
        zf.writestr('[Content_Types].xml', ct)

        # Root rels
        zf.writestr('_rels/.rels', ROOT_RELS)

        # Presentation
        sld_ids = "".join(f'<p:sldId id="{256+i}" r:id="rId{i+2}"/>' for i in range(n))
        pres = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>{sld_ids}</p:sldIdLst><p:sldSz cx="{W}" cy="{H}" type="screen16x9"/><p:notesSz cx="{H}" cy="{W}"/></p:presentation>'''
        zf.writestr('ppt/presentation.xml', pres)

        # Presentation rels
        pres_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        pres_rels += '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        for i in range(n):
            pres_rels += f'<Relationship Id="rId{i+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i+1}.xml"/>'
        pres_rels += f'<Relationship Id="rId{n+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
        pres_rels += '</Relationships>'
        zf.writestr('ppt/_rels/presentation.xml.rels', pres_rels)

        # Theme, master, layout
        zf.writestr('ppt/theme/theme1.xml', THEME)
        zf.writestr('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER)
        zf.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>')
        zf.writestr('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT)
        zf.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels',
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')

        # Process each slide
        for i, svg_file in enumerate(svg_files, 1):
            shape_id_counter[0] = 1
            print(f"  Processing: {svg_file.name}")
            shapes = parse_svg_to_shapes(svg_file)
            print(f"    -> {len(shapes)} shapes")
            slide_xml = build_slide_xml(shapes)
            zf.writestr(f'ppt/slides/slide{i}.xml', slide_xml)

            # Slide rels (link to layout + notes)
            slide_rels = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/></Relationships>'
            zf.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', slide_rels)

            # Notes slide
            stem = svg_file.stem
            note_text = notes_map.get(stem, "")
            notes_xml = build_notes_xml(note_text)
            zf.writestr(f'ppt/notesSlides/notesSlide{i}.xml', notes_xml)

            # Notes rels
            notes_rels = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{i}.xml"/></Relationships>'
            zf.writestr(f'ppt/notesSlides/_rels/notesSlide{i}.xml.rels', notes_rels)

    print(f"\n[Done] PPTX saved: {output_path}")
    print(f"  File size: {output_path.stat().st_size / 1024:.1f} KB")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Minimal PPTX generator - creates a 3-slide presentation using only stdlib.
Topic: "PPT Master 测试"

PPTX is a ZIP archive containing Office Open XML files.
This script builds the complete structure from scratch with:
- Editable text boxes (not images)
- Native shapes (rectangles, rounded rects)
- Proper slide layouts
"""

import zipfile
import os
from pathlib import Path

# --- Constants ---
EMU_PER_CM = 360000
SLIDE_WIDTH = 12192000   # 16:9 standard (25.4cm)
SLIDE_HEIGHT = 6858000   # 16:9 standard (14.29cm)

# --- XML Templates ---

CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>'''

RELS_DOT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>'''

PRESENTATION_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rId1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rId2"/>
    <p:sldId id="257" r:id="rId3"/>
    <p:sldId id="258" r:id="rId4"/>
  </p:sldIdLst>
  <p:sldSz cx="{w}" cy="{h}" type="screen16x9"/>
  <p:notesSz cx="{h}" cy="{w}"/>
</p:presentation>'''.format(w=SLIDE_WIDTH, h=SLIDE_HEIGHT)

PRESENTATION_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>'''

SLIDE_MASTER_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg>
      <p:bgPr>
        <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
        <a:effectLst/>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"
    accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst>
    <p:sldLayoutId id="2147483649" r:id="rId1"/>
  </p:sldLayoutIdLst>
</p:sldMaster>'''

SLIDE_MASTER_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''

SLIDE_LAYOUT_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>
      </p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>'''

SLIDE_LAYOUT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''

SLIDE_RELS_TEMPLATE = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>'''

THEME_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PPT Master Theme">
  <a:themeElements>
    <a:clrScheme name="PPT Master">
      <a:dk1><a:srgbClr val="1A1A2E"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="2D2D44"/></a:dk2>
      <a:lt2><a:srgbClr val="F5F5F7"/></a:lt2>
      <a:accent1><a:srgbClr val="6366F1"/></a:accent1>
      <a:accent2><a:srgbClr val="06B6D4"/></a:accent2>
      <a:accent3><a:srgbClr val="10B981"/></a:accent3>
      <a:accent4><a:srgbClr val="F59E0B"/></a:accent4>
      <a:accent5><a:srgbClr val="EF4444"/></a:accent5>
      <a:accent6><a:srgbClr val="8B5CF6"/></a:accent6>
      <a:hlink><a:srgbClr val="6366F1"/></a:hlink>
      <a:folHlink><a:srgbClr val="8B5CF6"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="PPT Master">
      <a:majorFont>
        <a:latin typeface="Calibri Light"/>
        <a:ea typeface="Microsoft YaHei"/>
        <a:cs typeface=""/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Calibri"/>
        <a:ea typeface="Microsoft YaHei"/>
        <a:cs typeface=""/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>'''


def make_textbox(shape_id, name, x, y, cx, cy, text, font_size=1800, bold=False, color="1A1A2E", anchor="ctr", align="ctr"):
    """Create a text box shape XML. font_size in hundredths of a point (1800 = 18pt)."""
    bold_xml = '<a:rPr lang="zh-CN" sz="{fs}" b="1" dirty="0"><a:solidFill><a:srgbClr val="{c}"/></a:solidFill><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr>'.format(fs=font_size, c=color) if bold else '<a:rPr lang="zh-CN" sz="{fs}" dirty="0"><a:solidFill><a:srgbClr val="{c}"/></a:solidFill><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr>'.format(fs=font_size, c=color)

    return '''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{id}" name="{name}"/>
    <p:cNvSpPr txBox="1"/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:noFill/>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" rtlCol="0" anchor="{anchor}"/>
    <a:lstStyle/>
    <a:p>
      <a:pPr algn="{align}"/>
      <a:r>
        {rpr}
        <a:t>{text}</a:t>
      </a:r>
    </a:p>
  </p:txBody>
</p:sp>'''.format(id=shape_id, name=name, x=x, y=y, cx=cx, cy=cy, text=text, rpr=bold_xml, anchor=anchor, align=align)


def make_rect_shape(shape_id, name, x, y, cx, cy, fill_color, line_color=None, rounded=False):
    """Create a rectangle or rounded rectangle shape."""
    prst = "roundRect" if rounded else "rect"
    line_xml = '<a:ln w="12700"><a:solidFill><a:srgbClr val="{c}"/></a:solidFill></a:ln>'.format(c=line_color) if line_color else '<a:ln><a:noFill/></a:ln>'

    return '''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{id}" name="{name}"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
    <a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
    {line}
  </p:spPr>
  <p:txBody>
    <a:bodyPr/>
    <a:lstStyle/>
    <a:p><a:endParaRPr lang="zh-CN"/></a:p>
  </p:txBody>
</p:sp>'''.format(id=shape_id, name=name, x=x, y=y, cx=cx, cy=cy, prst=prst, fill=fill_color, line=line_xml)


def make_shape_with_text(shape_id, name, x, y, cx, cy, fill_color, text, font_size=1400, text_color="FFFFFF", rounded=False):
    """Create a shape with text inside it."""
    prst = "roundRect" if rounded else "rect"
    return '''<p:sp>
  <p:nvSpPr>
    <p:cNvPr id="{id}" name="{name}"/>
    <p:cNvSpPr/>
    <p:nvPr/>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
    <a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/>
    <a:lstStyle/>
    <a:p>
      <a:pPr algn="ctr"/>
      <a:r>
        <a:rPr lang="zh-CN" sz="{fs}" dirty="0">
          <a:solidFill><a:srgbClr val="{tc}"/></a:solidFill>
          <a:latin typeface="Microsoft YaHei"/>
          <a:ea typeface="Microsoft YaHei"/>
        </a:rPr>
        <a:t>{text}</a:t>
      </a:r>
    </a:p>
  </p:txBody>
</p:sp>'''.format(id=shape_id, name=name, x=x, y=y, cx=cx, cy=cy, prst=prst, fill=fill_color, text=text, fs=font_size, tc=text_color)


def make_slide_xml(shapes_xml):
    """Wrap shapes in a slide XML structure."""
    return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm>
      </p:grpSpPr>
      {shapes}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>'''.format(shapes=shapes_xml)


# ============================
# SLIDE 1: Cover Page
# ============================
def build_slide1():
    shapes = []
    # Background gradient rectangle
    shapes.append(make_rect_shape(2, "Background", 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT, "1A1A2E"))
    # Accent bar top
    shapes.append(make_rect_shape(3, "AccentBar", 0, 0, SLIDE_WIDTH, 400000, "6366F1"))
    # Title
    shapes.append(make_textbox(4, "Title", 1500000, 2000000, 9192000, 1200000,
                               "PPT Master 测试", font_size=4400, bold=True, color="FFFFFF"))
    # Subtitle
    shapes.append(make_textbox(5, "Subtitle", 1500000, 3400000, 9192000, 800000,
                               "AI 驱动的原生可编辑 PPTX 生成", font_size=2400, color="06B6D4"))
    # Date tag
    shapes.append(make_shape_with_text(6, "DateTag", 1500000, 5000000, 3000000, 500000,
                                       "6366F1", "2025.05.17 | 最小测试", font_size=1200, text_color="FFFFFF", rounded=True))
    # Decorative line
    shapes.append(make_rect_shape(7, "DecoLine", 1500000, 4600000, 4000000, 40000, "06B6D4"))
    return make_slide_xml("\n".join(shapes))


# ============================
# SLIDE 2: Content Page
# ============================
def build_slide2():
    shapes = []
    # White background
    shapes.append(make_rect_shape(2, "Background", 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT, "F5F5F7"))
    # Title bar
    shapes.append(make_rect_shape(3, "TitleBar", 0, 0, SLIDE_WIDTH, 1200000, "1A1A2E"))
    # Page title
    shapes.append(make_textbox(4, "PageTitle", 600000, 200000, 10992000, 800000,
                               "测试验证项目", font_size=3200, bold=True, color="FFFFFF", anchor="ctr", align="l"))

    # Three feature cards
    card_w = 3200000
    card_h = 3600000
    card_y = 1700000
    gap = 400000
    start_x = (SLIDE_WIDTH - 3 * card_w - 2 * gap) // 2

    cards = [
        ("6366F1", "生成 .pptx", "验证文件可被\nPowerPoint 打开"),
        ("06B6D4", "可编辑文字", "文字和形状均为\n原生可编辑对象"),
        ("10B981", "非截图模式", "每个元素可独立\n选中和修改"),
    ]

    for i, (color, title, desc) in enumerate(cards):
        cx = start_x + i * (card_w + gap)
        # Card background
        shapes.append(make_rect_shape(10 + i * 3, f"Card{i+1}Bg", cx, card_y, card_w, card_h, "FFFFFF", rounded=True))
        # Card icon area (colored circle at top)
        icon_x = cx + (card_w - 800000) // 2
        shapes.append(make_shape_with_text(11 + i * 3, f"Card{i+1}Icon", icon_x, card_y + 400000, 800000, 800000, color, str(i + 1), font_size=3600, text_color="FFFFFF"))
        # Card title
        shapes.append(make_textbox(12 + i * 3, f"Card{i+1}Title", cx + 200000, card_y + 1500000, card_w - 400000, 600000,
                                   title, font_size=2000, bold=True, color="1A1A2E"))
        # Card description
        shapes.append(make_textbox(20 + i, f"Card{i+1}Desc", cx + 200000, card_y + 2200000, card_w - 400000, 1200000,
                                   desc, font_size=1400, color="666666", anchor="t"))

    return make_slide_xml("\n".join(shapes))


# ============================
# SLIDE 3: Closing Page
# ============================
def build_slide3():
    shapes = []
    # Dark background
    shapes.append(make_rect_shape(2, "Background", 0, 0, SLIDE_WIDTH, SLIDE_HEIGHT, "1A1A2E"))
    # Centered thank you text
    shapes.append(make_textbox(3, "ThankYou", 2000000, 2200000, 8192000, 1200000,
                               "测试完成", font_size=4800, bold=True, color="FFFFFF"))
    # Status message
    shapes.append(make_textbox(4, "Status", 2000000, 3600000, 8192000, 800000,
                               "文件已成功生成到 exports 文件夹", font_size=2000, color="06B6D4"))
    # Bottom decorative shapes
    shapes.append(make_rect_shape(5, "BottomDeco1", 3000000, 5500000, 2000000, 60000, "6366F1"))
    shapes.append(make_rect_shape(6, "BottomDeco2", 5200000, 5500000, 1500000, 60000, "06B6D4"))
    shapes.append(make_rect_shape(7, "BottomDeco3", 6900000, 5500000, 1000000, 60000, "10B981"))
    # Footer
    shapes.append(make_textbox(8, "Footer", 2000000, 5800000, 8192000, 500000,
                               "PPT Master | github.com/hugohe3/ppt-master", font_size=1200, color="888888"))
    return make_slide_xml("\n".join(shapes))


def create_pptx(output_path):
    """Build the complete PPTX file."""
    with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zf:
        # Root content types
        zf.writestr('[Content_Types].xml', CONTENT_TYPES)

        # Root relationships
        zf.writestr('_rels/.rels', RELS_DOT_RELS)

        # Presentation
        zf.writestr('ppt/presentation.xml', PRESENTATION_XML)
        zf.writestr('ppt/_rels/presentation.xml.rels', PRESENTATION_RELS)

        # Theme
        zf.writestr('ppt/theme/theme1.xml', THEME_XML)

        # Slide Master
        zf.writestr('ppt/slideMasters/slideMaster1.xml', SLIDE_MASTER_XML)
        zf.writestr('ppt/slideMasters/_rels/slideMaster1.xml.rels', SLIDE_MASTER_RELS)

        # Slide Layout
        zf.writestr('ppt/slideLayouts/slideLayout1.xml', SLIDE_LAYOUT_XML)
        zf.writestr('ppt/slideLayouts/_rels/slideLayout1.xml.rels', SLIDE_LAYOUT_RELS)

        # Slides
        zf.writestr('ppt/slides/slide1.xml', build_slide1())
        zf.writestr('ppt/slides/slide2.xml', build_slide2())
        zf.writestr('ppt/slides/slide3.xml', build_slide3())

        # Slide relationships
        for i in range(1, 4):
            zf.writestr(f'ppt/slides/_rels/slide{i}.xml.rels', SLIDE_RELS_TEMPLATE)

    print(f"PPTX generated: {output_path}")
    print(f"File size: {os.path.getsize(output_path) / 1024:.1f} KB")


if __name__ == '__main__':
    project_dir = Path(__file__).parent
    exports_dir = project_dir / 'exports'
    exports_dir.mkdir(parents=True, exist_ok=True)

    output_file = exports_dir / 'ppt_master_test.pptx'
    create_pptx(str(output_file))
    print(f"\nDone! File saved to: {output_file}")
    print("Open it in PowerPoint to verify:")
    print("  - 3 slides (cover / content / closing)")
    print("  - All text is editable (click to select)")
    print("  - All shapes are native (not images)")

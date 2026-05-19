"""
Pure-Python .docx (OOXML) builder using only stdlib (zipfile + xml strings).

A .docx file is a ZIP archive containing OOXML XML files. This module
exposes a `Document` class that lets you build a document declaratively
and then write it to disk.

Supported features:
- Paragraphs with multiple text runs (font, size, bold, italic, color, underline)
- Heading levels 1-3
- Alignment (left, center, right, justified)
- Indentation, spacing (before/after/line)
- Paragraph borders (top/bottom/left/right)
- Paragraph shading (background color)
- Inline images (PNG)
- Tables with merged cells, shading, borders, widths
- Headers / footers with page numbers
- Numbering (bullets, numbered lists)
- Page break
- Page size and margins
"""

import os
import zipfile
import struct
import datetime
from xml.sax.saxutils import escape as _xml_escape


def xml_escape(s):
    """Escape XML special chars and preserve typographic characters."""
    if s is None:
        return ""
    return _xml_escape(str(s), {'"': "&quot;", "'": "&apos;"})


# ============================================================================
# UNIT HELPERS
# ============================================================================
# Word internally uses several unit systems:
# - Twentieths of a point (twips): 1 inch = 1440 twips
# - EMUs (English Metric Units): 1 inch = 914400 EMU
# - Half-points: for font size (size=22 means 11pt)
# - 60ths of percent: for shading

EMU_PER_INCH = 914400
TWIPS_PER_INCH = 1440
EMU_PER_PIXEL_96DPI = 9525  # 914400 / 96


def px_to_emu(px):
    return int(px * EMU_PER_PIXEL_96DPI)


def in_to_twips(inches):
    return int(inches * TWIPS_PER_INCH)


# ============================================================================
# RUN PROPERTIES
# ============================================================================


def _run_props(font="Arial", size=22, bold=False, italic=False,
               underline=False, color=None, allcaps=False, spacing=None):
    """Generate the <w:rPr> XML."""
    parts = []
    if font:
        parts.append(f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" '
                     f'w:cs="{font}" w:eastAsia="{font}"/>')
    if bold:
        parts.append("<w:b/><w:bCs/>")
    if italic:
        parts.append("<w:i/><w:iCs/>")
    if underline:
        parts.append('<w:u w:val="single"/>')
    if allcaps:
        parts.append("<w:caps/>")
    if color:
        parts.append(f'<w:color w:val="{color}"/>')
    if size:
        parts.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    if spacing:
        parts.append(f'<w:spacing w:val="{spacing}"/>')
    if not parts:
        return ""
    return f'<w:rPr>{"".join(parts)}</w:rPr>'


def run(text, **kwargs):
    """Generate a <w:r> XML element with optional formatting."""
    rpr = _run_props(**kwargs)
    text = xml_escape(text)
    # Preserve spaces, especially leading/trailing
    return f'<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>'


def run_break(kind="page"):
    if kind == "page":
        return '<w:r><w:br w:type="page"/></w:r>'
    return '<w:r><w:br/></w:r>'


def run_tab():
    return '<w:r><w:tab/></w:r>'


def run_pagenum():
    """Insert a PAGE field code."""
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


# ============================================================================
# PARAGRAPH PROPERTIES
# ============================================================================


def _ppr(alignment=None, indent_left=None, indent_right=None,
         indent_first=None, indent_hanging=None,
         spacing_before=None, spacing_after=None, spacing_line=None,
         border=None, shading=None, heading=None,
         numbering_id=None, numbering_level=None,
         tab_stops=None, keep_next=False, page_break_before=False):
    """Generate the <w:pPr> XML.

    Args:
        alignment: 'left'|'center'|'right'|'both' (justified)
        indent_left, indent_right, indent_first, indent_hanging: twips
        spacing_before, spacing_after, spacing_line: twips
        border: dict with keys top/bottom/left/right -> {color, sz, val}
        shading: hex color (no #)
        heading: 1, 2, 3
        numbering_id, numbering_level: numbering reference
        tab_stops: list of dicts {pos, val}
    """
    parts = []
    if heading is not None:
        parts.append(f'<w:pStyle w:val="Heading{heading}"/>')
    if keep_next:
        parts.append('<w:keepNext/>')
    if page_break_before:
        parts.append('<w:pageBreakBefore/>')
    if numbering_id is not None:
        parts.append(f'<w:numPr><w:ilvl w:val="{numbering_level or 0}"/>'
                     f'<w:numId w:val="{numbering_id}"/></w:numPr>')
    if border or shading:
        if border:
            border_parts = []
            for side in ("top", "left", "bottom", "right"):
                if side in border:
                    b = border[side]
                    border_parts.append(
                        f'<w:{side} w:val="{b.get("val","single")}" '
                        f'w:sz="{b.get("sz",6)}" w:space="{b.get("space",1)}" '
                        f'w:color="{b.get("color","000000")}"/>'
                    )
            parts.append(f'<w:pBdr>{"".join(border_parts)}</w:pBdr>')
    if shading:
        parts.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>')

    # Spacing
    spacing_parts = []
    if spacing_before is not None:
        spacing_parts.append(f'w:before="{spacing_before}"')
    if spacing_after is not None:
        spacing_parts.append(f'w:after="{spacing_after}"')
    if spacing_line is not None:
        spacing_parts.append(f'w:line="{spacing_line}" w:lineRule="auto"')
    if spacing_parts:
        parts.append(f'<w:spacing {" ".join(spacing_parts)}/>')

    # Indent
    ind_parts = []
    if indent_left is not None:
        ind_parts.append(f'w:left="{indent_left}"')
    if indent_right is not None:
        ind_parts.append(f'w:right="{indent_right}"')
    if indent_first is not None:
        ind_parts.append(f'w:firstLine="{indent_first}"')
    if indent_hanging is not None:
        ind_parts.append(f'w:hanging="{indent_hanging}"')
    if ind_parts:
        parts.append(f'<w:ind {" ".join(ind_parts)}/>')

    if alignment:
        parts.append(f'<w:jc w:val="{alignment}"/>')

    if tab_stops:
        tab_parts = []
        for ts in tab_stops:
            tab_parts.append(
                f'<w:tab w:val="{ts.get("val","right")}" w:pos="{ts["pos"]}"/>'
            )
        parts.append(f'<w:tabs>{"".join(tab_parts)}</w:tabs>')

    if not parts:
        return ""
    return f'<w:pPr>{"".join(parts)}</w:pPr>'


def paragraph(runs="", **ppr_kwargs):
    """Generate a <w:p> element. `runs` is the XML for runs."""
    if isinstance(runs, list):
        runs = "".join(runs)
    return f'<w:p>{_ppr(**ppr_kwargs)}{runs}</w:p>'


# ============================================================================
# TABLE
# ============================================================================


def _border_xml(side, b):
    return (f'<w:{side} w:val="{b.get("val","single")}" '
            f'w:sz="{b.get("sz",6)}" w:space="{b.get("space",0)}" '
            f'w:color="{b.get("color","000000")}"/>')


def cell(content, width=None, shading=None, borders=None,
         margins=None, valign="top", gridspan=None, vmerge=None):
    """Build a <w:tc> table cell.

    content: a list of paragraph XML strings (or a single string)
    width: width in twips
    shading: hex fill color
    borders: dict of side->{color,sz,val}
    margins: dict of side->twips (top/left/bottom/right)
    valign: 'top'|'center'|'bottom'
    gridspan: number of grid columns spanned
    vmerge: 'restart' to start a vertical merge, 'continue' to continue
    """
    if isinstance(content, str):
        content = [content]
    tcpr_parts = []
    if width is not None:
        tcpr_parts.append(f'<w:tcW w:w="{width}" w:type="dxa"/>')
    if gridspan:
        tcpr_parts.append(f'<w:gridSpan w:val="{gridspan}"/>')
    if vmerge:
        tcpr_parts.append(f'<w:vMerge w:val="{vmerge}"/>')
    if borders:
        b_parts = []
        for side in ("top", "left", "bottom", "right"):
            if side in borders:
                b_parts.append(_border_xml(side, borders[side]))
        tcpr_parts.append(f'<w:tcBorders>{"".join(b_parts)}</w:tcBorders>')
    if shading:
        tcpr_parts.append(
            f'<w:shd w:val="clear" w:color="auto" w:fill="{shading}"/>'
        )
    if margins:
        m_parts = []
        for side in ("top", "left", "bottom", "right"):
            if side in margins:
                m_parts.append(
                    f'<w:{side} w:w="{margins[side]}" w:type="dxa"/>'
                )
        tcpr_parts.append(f'<w:tcMar>{"".join(m_parts)}</w:tcMar>')
    tcpr_parts.append(f'<w:vAlign w:val="{valign}"/>')
    tcpr = f'<w:tcPr>{"".join(tcpr_parts)}</w:tcPr>'
    # Each cell must contain at least one paragraph
    body = "".join(content) if content else paragraph("")
    return f'<w:tc>{tcpr}{body}</w:tc>'


def table_row(cells, height=None):
    """Build a <w:tr>."""
    trpr = ""
    if height is not None:
        trpr = (f'<w:trPr><w:trHeight w:val="{height}" '
                f'w:hRule="atLeast"/></w:trPr>')
    return f'<w:tr>{trpr}{"".join(cells)}</w:tr>'


def table(rows, widths, total_width=None, borders=None):
    """Build a <w:tbl>.

    widths: list of column widths in twips
    """
    if total_width is None:
        total_width = sum(widths)
    grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    tblpr_parts = [
        '<w:tblStyle w:val="TableGrid"/>',
        f'<w:tblW w:w="{total_width}" w:type="dxa"/>',
        '<w:tblInd w:w="0" w:type="dxa"/>',
    ]
    if borders is None:
        borders = {
            "top": {"color": "000000", "sz": 4},
            "left": {"color": "000000", "sz": 4},
            "bottom": {"color": "000000", "sz": 4},
            "right": {"color": "000000", "sz": 4},
            "insideH": {"color": "000000", "sz": 4},
            "insideV": {"color": "000000", "sz": 4},
        }
    if borders:
        b_parts = []
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            if side in borders:
                b_parts.append(_border_xml(side, borders[side]))
        tblpr_parts.append(f'<w:tblBorders>{"".join(b_parts)}</w:tblBorders>')
    tblpr_parts.append('<w:tblLayout w:type="fixed"/>')
    tblpr = f'<w:tblPr>{"".join(tblpr_parts)}</w:tblPr>'
    tblgrid = f'<w:tblGrid>{grid_cols}</w:tblGrid>'
    rows_xml = "".join(rows)
    return f'<w:tbl>{tblpr}{tblgrid}{rows_xml}</w:tbl>'


# ============================================================================
# IMAGE
# ============================================================================


def image_run(rid, width_emu, height_emu, name="Picture"):
    """Generate a <w:r> wrapping a <w:drawing> for an inline image."""
    return f'''<w:r><w:drawing>
<wp:inline distT="0" distB="0" distL="0" distR="0">
  <wp:extent cx="{width_emu}" cy="{height_emu}"/>
  <wp:effectExtent l="0" t="0" r="0" b="0"/>
  <wp:docPr id="{rid}" name="{name}"/>
  <wp:cNvGraphicFramePr>
    <a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/>
  </wp:cNvGraphicFramePr>
  <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:nvPicPr>
          <pic:cNvPr id="{rid}" name="{name}"/>
          <pic:cNvPicPr/>
        </pic:nvPicPr>
        <pic:blipFill>
          <a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId{rid}"/>
          <a:stretch><a:fillRect/></a:stretch>
        </pic:blipFill>
        <pic:spPr>
          <a:xfrm>
            <a:off x="0" y="0"/>
            <a:ext cx="{width_emu}" cy="{height_emu}"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </pic:spPr>
      </pic:pic>
    </a:graphicData>
  </a:graphic>
</wp:inline>
</w:drawing></w:r>'''


# ============================================================================
# DOCUMENT BUILDER
# ============================================================================


class Document:
    def __init__(self, page_width_twips=11906, page_height_twips=16838,
                 margin_top=1134, margin_right=1134, margin_bottom=1134,
                 margin_left=1417):
        self.page_w = page_width_twips
        self.page_h = page_height_twips
        self.margin = (margin_top, margin_right, margin_bottom, margin_left)
        self.body = []  # list of paragraph/table XML strings
        self.images = []  # list of (filepath, rid)
        self.next_rid = 100  # start image rids high to leave room for others
        self.header_xml = None
        self.footer_xml = None
        self.header_images = []
        self.footer_images = []

    def add(self, xml):
        if isinstance(xml, list):
            self.body.extend(xml)
        else:
            self.body.append(xml)

    def usable_width_emu(self):
        twips = self.page_w - self.margin[1] - self.margin[3]
        return int(twips / TWIPS_PER_INCH * EMU_PER_INCH)

    def usable_width_twips(self):
        return self.page_w - self.margin[1] - self.margin[3]

    def add_image(self, filepath, width_px=None, height_px=None,
                  max_width_in=6.0, alignment="center"):
        """Add an image as a centered paragraph.

        Args:
            filepath: path to PNG file
            width_px, height_px: native pixel dimensions; if None, will read
            max_width_in: maximum width in inches
            alignment: paragraph alignment for the image
        """
        if width_px is None or height_px is None:
            width_px, height_px = _read_png_size(filepath)
        # Scale to max_width_in
        target_w_in = max_width_in
        target_h_in = target_w_in * (height_px / width_px)
        cx = int(target_w_in * EMU_PER_INCH)
        cy = int(target_h_in * EMU_PER_INCH)
        rid = self.next_rid
        self.next_rid += 1
        self.images.append((filepath, rid))
        img_run = image_run(rid, cx, cy)
        self.add(paragraph(img_run, alignment=alignment,
                           spacing_before=120, spacing_after=120))
        return rid

    def set_header(self, xml_runs):
        """Set header content (XML runs already wrapped in paragraphs)."""
        self.header_xml = xml_runs

    def set_footer(self, xml_runs):
        self.footer_xml = xml_runs

    # ------------------------------------------------------------------------
    # OOXML PARTS GENERATION
    # ------------------------------------------------------------------------

    def _content_types(self):
        parts = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                 '<Default Extension="xml" ContentType="application/xml"/>',
                 '<Default Extension="png" ContentType="image/png"/>',
                 '<Default Extension="jpeg" ContentType="image/jpeg"/>',
                 '<Default Extension="jpg" ContentType="image/jpeg"/>',
                 '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
                 '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
                 '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
                 '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
                 '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
                 '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>']
        if self.header_xml:
            parts.append('<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>')
        if self.footer_xml:
            parts.append('<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>')
        parts.append('</Types>')
        return "".join(parts)

    def _root_rels(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

    def _document_rels(self):
        rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>']
        if self.header_xml:
            rels.append('<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>')
        if self.footer_xml:
            rels.append('<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>')
        for filepath, rid in self.images:
            fname = os.path.basename(filepath)
            rels.append(f'<Relationship Id="rId{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{fname}"/>')
        rels.append('</Relationships>')
        return "".join(rels)

    def _settings(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="708"/>
  <w:characterSpacingControl w:val="doNotCompress"/>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  </w:compat>
</w:settings>'''

    def _core_props(self):
        now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Mémoire - Matériaux Composites</dc:title>
  <dc:creator>Bounab Hicham &amp; Doucene Imane</dc:creator>
  <cp:lastModifiedBy>Auto-generated</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>'''

    def _app_props(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Kiro Pure-Python OOXML Builder</Application>
</Properties>'''

    def _styles(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/>
        <w:sz w:val="22"/>
        <w:szCs w:val="22"/>
        <w:lang w:val="fr-FR"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:before="80" w:after="80" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="480" w:after="200"/>
      <w:outlineLvl w:val="0"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
      <w:b/>
      <w:color w:val="1B3A6B"/>
      <w:sz w:val="32"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="320" w:after="160"/>
      <w:outlineLvl w:val="1"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
      <w:b/>
      <w:color w:val="1B3A6B"/>
      <w:sz w:val="26"/>
    </w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr>
      <w:keepNext/>
      <w:spacing w:before="240" w:after="120"/>
      <w:outlineLvl w:val="2"/>
    </w:pPr>
    <w:rPr>
      <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
      <w:b/>
      <w:color w:val="2E6DA4"/>
      <w:sz w:val="24"/>
    </w:rPr>
  </w:style>
  <w:style w:type="table" w:default="1" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:basedOn w:val="TableNormal"/>
    <w:tblPr>
      <w:tblBorders>
        <w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
        <w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>
      </w:tblBorders>
    </w:tblPr>
  </w:style>
  <w:style w:type="table" w:styleId="TableNormal">
    <w:name w:val="Normal Table"/>
    <w:tblPr>
      <w:tblInd w:w="0" w:type="dxa"/>
      <w:tblCellMar>
        <w:top w:w="0" w:type="dxa"/>
        <w:left w:w="108" w:type="dxa"/>
        <w:bottom w:w="0" w:type="dxa"/>
        <w:right w:w="108" w:type="dxa"/>
      </w:tblCellMar>
    </w:tblPr>
  </w:style>
</w:styles>'''

    def _numbering(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="•"/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="720" w:hanging="360"/>
      </w:pPr>
      <w:rPr>
        <w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>
      </w:rPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="left"/>
      <w:pPr>
        <w:ind w:left="720" w:hanging="360"/>
      </w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>'''

    def _document_xml(self):
        body_content = "".join(self.body)
        header_ref = ('<w:headerReference w:type="default" r:id="rId4"/>'
                      if self.header_xml else "")
        footer_ref = ('<w:footerReference w:type="default" r:id="rId5"/>'
                      if self.footer_xml else "")
        section = (
            f'<w:sectPr>'
            f'{header_ref}'
            f'{footer_ref}'
            f'<w:pgSz w:w="{self.page_w}" w:h="{self.page_h}"/>'
            f'<w:pgMar w:top="{self.margin[0]}" w:right="{self.margin[1]}" '
            f'w:bottom="{self.margin[2]}" w:left="{self.margin[3]}" '
            f'w:header="708" w:footer="708" w:gutter="0"/>'
            f'<w:cols w:space="708"/>'
            f'<w:docGrid w:linePitch="360"/>'
            f'</w:sectPr>'
        )
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>{body_content}{section}</w:body>
</w:document>'''

    def _header_xml(self):
        if self.header_xml is None:
            return None
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
{self.header_xml}
</w:hdr>'''

    def _footer_xml(self):
        if self.footer_xml is None:
            return None
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
{self.footer_xml}
</w:ftr>'''

    def save(self, path):
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", self._content_types())
            z.writestr("_rels/.rels", self._root_rels())
            z.writestr("word/document.xml", self._document_xml())
            z.writestr("word/_rels/document.xml.rels", self._document_rels())
            z.writestr("word/styles.xml", self._styles())
            z.writestr("word/numbering.xml", self._numbering())
            z.writestr("word/settings.xml", self._settings())
            z.writestr("docProps/core.xml", self._core_props())
            z.writestr("docProps/app.xml", self._app_props())
            if self.header_xml:
                z.writestr("word/header1.xml", self._header_xml())
            if self.footer_xml:
                z.writestr("word/footer1.xml", self._footer_xml())
            for filepath, rid in self.images:
                fname = os.path.basename(filepath)
                with open(filepath, "rb") as f:
                    z.writestr(f"word/media/{fname}", f.read())


# ============================================================================
# PNG SIZE READER (no PIL)
# ============================================================================


def _read_png_size(filepath):
    """Read a PNG file's pixel width and height from its IHDR chunk."""
    with open(filepath, "rb") as f:
        sig = f.read(8)
        if sig[:8] != b"\x89PNG\r\n\x1a\n":
            raise ValueError(f"Not a PNG: {filepath}")
        # Skip 4-byte length + 4-byte tag = 8 bytes, then width and height
        f.read(4)  # length
        tag = f.read(4)
        if tag != b"IHDR":
            raise ValueError(f"Missing IHDR in {filepath}")
        w, h = struct.unpack(">II", f.read(8))
        return w, h

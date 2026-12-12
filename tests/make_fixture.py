#!/usr/bin/env python3
"""Writes tests/fixtures/report.docx: a document with everything a page can read (content controls, a bookmark,
a document variable, a table with a title, headings, a placeholder paragraph and enough text to scroll).
  python tests/make_fixture.py [out.docx [paragraphs [content controls [pictures]]]]   (the last three for a long document)"""
import sys
from pathlib import Path

HOME = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HOME / 'scripts'))
import html2word as h  # noqa: E402

W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'


def p(text, style=None):
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ''
    return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{h.xml_text(text)}</w:t></w:r></w:p>'


def cell(text, bold=False):
    rpr = '<w:rPr><w:b/></w:rPr>' if bold else ''
    return f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r>{rpr}<w:t>{h.xml_text(text)}</w:t></w:r></w:p></w:tc>'


def picture(k, rid):
    """a small picture in the text (a long document has many, and none of them is a page)"""
    cx = cy = 12700 * 36
    return (f'<w:p><w:r><w:drawing><wp:inline xmlns:wp="{h.NS_WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:docPr id="{5000 + k}" name="Picture {k}"/><a:graphic xmlns:a="{h.NS_A}"><a:graphicData uri="{h.NS_PIC}">'
            f'<pic:pic xmlns:pic="{h.NS_PIC}"><pic:nvPicPr><pic:cNvPr id="0" name="Picture {k}"/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm>'
            f'<a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
            f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')


def build(path, filler=40, controls=0, pictures=0):
    pkg = h.new_package('', False)
    border = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    rows = [('Quarter', 'Units', 'Revenue'), ('Q1', '120', '1200'), ('Q2', '150', '1500'), ('Q3', '90', '900')]
    table = ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' + border + '</w:tblBorders>'
             '<w:tblCaption w:val="sales"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
             + ''.join('<w:tr>' + ''.join(cell(c, i == 0) for c in r) + '</w:tr>' for i, r in enumerate(rows)) + '</w:tbl>')
    body = [
        p('Quarterly report', 'Heading1'),
        '<w:p><w:r><w:t xml:space="preserve">Customer: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Customer name"/><w:tag w:val="customer"/>'
        '<w:id w:val="1001"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Contoso</w:t></w:r></w:sdtContent></w:sdt></w:p>',
        '<w:p><w:r><w:t xml:space="preserve">Approved: </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="approved"/><w:id w:val="1002"/>'
        '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
        '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr>'
        '<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>☐</w:t></w:r>'
        '</w:sdtContent></w:sdt></w:p>',
        '<w:p><w:r><w:t xml:space="preserve">Region: </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="region"/><w:id w:val="1003"/>'
        '<w:dropDownList><w:listItem w:displayText="North" w:value="N"/><w:listItem w:displayText="South" w:value="S"/>'
        '<w:listItem w:displayText="East" w:value="E"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>North</w:t></w:r>'
        '</w:sdtContent></w:sdt></w:p>',
        '<w:p><w:r><w:t xml:space="preserve">Total: </w:t></w:r><w:bookmarkStart w:id="1" w:name="total"/><w:r><w:t>1200</w:t></w:r>'
        '<w:bookmarkEnd w:id="1"/><w:r><w:t xml:space="preserve"> units</w:t></w:r></w:p>',
        p('Sales', 'Heading2'),
        table,
        p(''),
        p('{{chart}}'),
        p('Details', 'Heading2'),
    ]
    for i in range(controls):
        body.append(f'<w:p><w:r><w:t xml:space="preserve">Field {i + 1}: </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="f{i + 1}"/>'
                    f'<w:id w:val="{2000 + i}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>{(i + 1) * 3}</w:t></w:r></w:sdtContent></w:sdt></w:p>')
    for i in range(filler):
        body.append(p(f'Paragraph {i + 1}. The quick brown fox jumps over the lazy dog, and the page above keeps running while this text scrolls by.'))
        if pictures and i < pictures:
            body.append(picture(i + 1, 'rIdDot'))
        if filler > 200 and i % 60 == 59:
            body.append(p(f'Section {i // 60 + 1}', 'Heading2'))
    body.append(p('Appendix', 'Heading2'))
    body.append(p('The end of the report.'))
    xml = pkg.text('word/document.xml')
    xml = xml.replace(f'xmlns:r="{h.NS_R}"', f'xmlns:r="{h.NS_R}" xmlns:w14="{W14}"')
    k = xml.index('<w:sectPr>')
    pkg.put('word/document.xml', xml[:k] + ''.join(body) + xml[k:])
    if pictures:
        pkg.put('word/media/dot.png', h.placeholder_png(48, 48))
        pkg.set_default('png', 'image/png')
        pkg.add_rel('word/document.xml', 'rIdDot', h.REL_IMAGE, 'media/dot.png')
    settings = pkg.text('word/settings.xml')
    settings = settings.replace('<w:themeFontLang', '<w:docVars><w:docVar w:name="rate" w:val="0.1"/></w:docVars><w:themeFontLang')
    pkg.put('word/settings.xml', settings)
    pkg.write(path)


if __name__ == '__main__':
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else HOME / 'tests' / 'fixtures' / 'report.docx'
    out.parent.mkdir(parents=True, exist_ok=True)
    nums = [int(a) for a in sys.argv[2:5]]
    build(str(out), *nums)
    print(out)

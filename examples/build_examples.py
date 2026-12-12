#!/usr/bin/env python3
"""Builds the example of this folder again: the plain document (quarterly-report/report.docx) and the document
with its two live pages (quarterly-report.docm). Run it after a change of scripts/vba or scripts/js.

    python examples/build_examples.py                 (into this folder)
    python examples/build_examples.py --out FOLDER    (somewhere else; further arguments go to the builder)

The content is made up. The built document carries no name of a person (--no-author)."""
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / 'scripts'))
import html2word as h  # noqa: E402

W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'


def p(text, style=None):
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ''
    return f'<w:p>{ppr}<w:r><w:t xml:space="preserve">{h.xml_text(text)}</w:t></w:r></w:p>'


def cell(text, bold=False):
    rpr = '<w:rPr><w:b/></w:rPr>' if bold else ''
    return f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r>{rpr}<w:t>{h.xml_text(text)}</w:t></w:r></w:p></w:tc>'


def report(path):
    """A short report with the things a page can read and write: content controls, a bookmark, a table with a title."""
    pkg = h.new_package('', False)
    border = ''.join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="808080"/>' for s in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'))
    rows = [('Quarter', 'Units', 'Revenue'), ('Q1', '120', '1200'), ('Q2', '150', '1500'), ('Q3', '90', '900')]
    table = ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' + border + '</w:tblBorders>'
             '<w:tblCaption w:val="sales"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'
             + ''.join('<w:tr>' + ''.join(cell(c, i == 0) for c in r) + '</w:tr>' for i, r in enumerate(rows)) + '</w:tbl>')
    body = [
        p('Quarterly report', 'Heading1'),
        p('{{outline}}'),
        p('Summary', 'Heading2'),
        '<w:p><w:r><w:t xml:space="preserve">Customer: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Customer name"/><w:tag w:val="customer"/>'
        '<w:id w:val="1001"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Contoso</w:t></w:r></w:sdtContent></w:sdt></w:p>',
        '<w:p><w:r><w:t xml:space="preserve">Approved: </w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="approved"/><w:id w:val="1002"/>'
        '<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
        '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr>'
        '<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>☐</w:t></w:r>'
        '</w:sdtContent></w:sdt></w:p>',
        '<w:p><w:r><w:t xml:space="preserve">Units sold so far: </w:t></w:r><w:bookmarkStart w:id="1" w:name="total"/><w:r><w:t>360</w:t></w:r>'
        '<w:bookmarkEnd w:id="1"/></w:p>',
        p('The numbers of this report are made up. Change the name of the customer, tick the box or change a number in the '
          'table below: the page under the table follows at once. The buttons of the page write back into this document.'),
        p('Sales', 'Heading2'),
        table,
        p(''),
        p('{{chart}}'),
        p('How this works', 'Heading2'),
        p('The chart is a web page that runs in this document (Word for Windows, with macros allowed). It reads the table by its '
          'title "sales" (Table properties > Alt text) and is told when the table changes. Without macros, in Word for the web, '
          'on a phone, on paper and in a PDF the place of the page shows a picture of it; saving or printing the document '
          'renews that picture, so paper shows what the screen showed.'),
        p('In Word for Mac a double click on the picture opens the page in the browser, with the values the document has.'),
        p('Notes', 'Heading2'),
    ]
    for i in range(6):
        body.append(p(f'Note {i + 1}. This paragraph is here so that the document is long enough to scroll: the page above moves with '
                      'the text like any picture, and the outline at the top jumps to each heading.'))
    body.append(p('Appendix', 'Heading2'))
    body.append(p('The end of the report.'))
    xml = pkg.text('word/document.xml')
    xml = xml.replace(f'xmlns:r="{h.NS_R}"', f'xmlns:r="{h.NS_R}" xmlns:w14="{W14}"')
    k = xml.index('<w:sectPr>')
    pkg.put('word/document.xml', xml[:k] + ''.join(body) + xml[k:])
    pkg.write(path)


def main():
    folder = HERE / 'quarterly-report'
    extra = sys.argv[1:]
    out_dir = HERE
    docx = folder / 'report.docx'
    if '--out' in extra:
        # another folder for the results (the checks of the repository build there and leave the files here alone)
        k = extra.index('--out')
        out_dir = Path(extra[k + 1]).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        docx = out_dir / 'report.docx'
        del extra[k:k + 2]
    out = out_dir / 'quarterly-report.docm'
    report(str(docx))
    code = h.main([str(folder / 'chart'), '--doc', str(docx), '-o', str(out), '--at', 'replace:{{chart}}',
                   '--caption', 'Revenue by quarter (a live page: it follows the table above)', '--no-author', '--lang', 'en'] + extra)
    if code:
        return code
    return h.main([str(folder / 'outline'), '--doc', str(out), '-o', str(out), '--fluid', '--at', 'replace:{{outline}}',
                   '--no-author', '--lang', 'en'] + extra)


if __name__ == '__main__':
    sys.exit(main())

#!/usr/bin/env python3
"""Tests of the builder (scripts/html2word.py) that need neither Word nor a browser: documents are built from the
test pages, taken apart again and looked through. Runs on Windows, macOS and Linux with Python 3.9 or newer.

    python tests/test_builder.py
"""
import contextlib
import io
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

HOME = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(HOME / 'scripts'))
sys.path.insert(0, str(HOME / 'tests'))
import html2word as h  # noqa: E402
import make_fixture  # noqa: E402

PAGES = HOME / 'tests' / 'pages'
fails = 0
count = 0


def check(name, ok, detail=''):
    global fails, count
    count += 1
    if ok:
        print('  ok    ' + name)
    else:
        fails += 1
        print('  FAIL  ' + name + ('   ' + str(detail)[:400] if detail != '' else ''))


def run(args):
    """the builder with these arguments: (exit code, what it printed)"""
    out = io.StringIO()
    code = None
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
        try:
            code = h.main([str(a) for a in args] + ['--no-browser', '--lang', 'en'])
        except SystemExit as e:
            code = e.code
    return code, out.getvalue()


def parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def data_part(files):
    for name, body in files.items():
        if name.startswith('customXml/') and b'urn:dochtml:1' in body and b'<page ' in body:
            return body.decode('utf-8')
    return ''


def main():
    tmp = Path(tempfile.mkdtemp(prefix='dochtml-test-'))

    print('a new document with one page')
    out1 = tmp / 'hello.docm'
    code, text = run([PAGES / 'hello', '-o', out1])
    check('the builder ends with 0 and writes the file', code == 0 and out1.is_file(), text)
    f = parts(out1)
    types = f.get('[Content_Types].xml', b'').decode('utf-8')
    doc = f.get('word/document.xml', b'').decode('utf-8')
    check('it is a document with macros', 'application/vnd.ms-word.document.macroEnabled.main+xml' in types and 'vbaProject' in types, types[:300])
    vba = f.get('word/vbaProject.bin', b'')
    check('the macro project is a compound file with the five modules',
          vba[:8] == bytes.fromhex('D0CF11E0A1B11AE1') and all(n.encode('utf-16-le') in vba for n in ('ThisDocument', 'modDocHtml', 'modDocLink', 'modDocWv2', 'clsDhEvents')), len(vba))
    check('the page is a picture in the text with the name the macros look for', 'htmlArea1' in doc and '<wp:inline' in doc and 'wp:anchor' not in doc)
    data = data_part(f)
    check('the files of the page travel in the document', '<page n="1"' in data and '<asset name="bridge">' in data and '<file p="1"' in data and '<blob ' in data, data[:300])
    check('the picture file is there', any(n.startswith('word/media/dochtml1') for n in f), sorted(f)[:20])
    rels = f.get('word/_rels/document.xml.rels', b'').decode('utf-8')
    check('every relationship of the document points at a part that is there',
          all(('word/' + t) in f or t.startswith(('http', '../')) for t in re.findall(r'Target="([^"]+)"', rels)), rels)
    for name, body in f.items():
        if name.endswith(('.xml', '.rels')):
            try:
                h.ElementTree.fromstring(body)
            except Exception as e:  # noqa: BLE001
                check('well-formed XML: ' + name, False, e)
    ui = f.get('customUI/customUI.xml', b'').decode('utf-8')
    root_rels = f.get('_rels/.rels', b'').decode('utf-8')
    check('the document adds its tab to the ribbon: three buttons that run macros of the document',
          ui.count('<button ') == 3 and all(m in ui for m in ('DocHtml_RibbonOpen', 'DocHtml_RibbonToggle', 'DocHtml_RibbonCheck'))
          and root_rels.count('ui/extensibility') == 1 and 'customUI/customUI.xml' in root_rels
          and all(f'Public Sub {m}(' in (HOME / 'scripts' / 'vba' / 'modDocHtml.bas').read_text(encoding='ascii')
                  for m in re.findall(r'onAction="([^"]+)"', ui)), ui[:300])
    check('the same pages give the same file again (byte for byte)', run([PAGES / 'hello', '-o', tmp / 'hello2.docm'])[0] == 0
          and out1.read_bytes() == (tmp / 'hello2.docm').read_bytes())

    print('pages into a document that is there')
    docx = tmp / 'report.docx'
    make_fixture.build(str(docx))
    before = parts(docx)['word/document.xml'].decode('utf-8')
    out2 = tmp / 'report.docm'
    code, text = run([PAGES / 'link', '--doc', docx, '-o', out2, '--at', 'replace:{{chart}}', '--caption', 'Live sales', '--json'])
    check('the page goes in the place of a paragraph', code == 0 and out2.is_file(), text)
    try:
        info = json.loads(text.strip().splitlines()[-1])
    except Exception as e:  # noqa: BLE001
        info = {}
        check('--json prints the result as JSON', False, e)
    # (the same file may be spelled in two ways: a short name on Windows, /private/var on a Mac)
    check('the result names the file and the block', bool(info.get('out')) and Path(info['out']).resolve() == out2.resolve()
          and len(info.get('blocks', [])) == 1 and info['blocks'][0]['n'] == 1, info)
    f = parts(out2)
    doc = f['word/document.xml'].decode('utf-8')
    check('the placeholder is gone, the rest of the document is as it was',
          '{{chart}}' in before and '{{chart}}' not in doc and 'w:val="customer"' in doc and 'w:name="total"' in doc and 'w:tblCaption w:val="sales"' in doc)
    check('the caption is a real caption with a number', 'Live sales' in doc and re.search(r'SEQ\s+Figure', doc) is not None)
    check('the original document is not touched', parts(docx)['word/document.xml'].decode('utf-8') == before)
    code, text = run([PAGES / 'note', '--doc', out2, '-o', out2, '--fluid', '--at', 'after:Details'])
    f = parts(out2)
    data = data_part(f)
    doc = f['word/document.xml'].decode('utf-8')
    check('a second page joins the first', code == 0 and '<page n="1"' in data and '<page n="2"' in data and 'htmlArea1' in doc and 'htmlArea2' in doc, text)
    check('a fluid page is marked as such', re.search(r'<page n="2"[^>]*mode="fluid"', data) is not None, data[:400])
    check('still one tab in the ribbon', f.get('_rels/.rels', b'').decode('utf-8').count('ui/extensibility') == 1)
    check('one macro project, one data part', sum(1 for n in f if n.endswith('vbaProject.bin')) == 1
          and sum(1 for n, b in f.items() if re.fullmatch(r'customXml/item\d+\.xml', n) and b'urn:dochtml:1' in b) == 1, sorted(f))
    code, text = run(['--doc', out2, '--list'])
    check('--list names both blocks', code == 0 and 'block 1' in text and 'block 2' in text, text)
    code, text = run([PAGES / 'hello', '--doc', out2, '-o', tmp / 'swapped.docm', '--replace', '1'])
    data = data_part(parts(tmp / 'swapped.docm')) if code == 0 else ''
    check('--replace puts another page in the place of a block', code == 0 and data.count('<page ') == 2 and 'Hello' in data, text)

    print('the rest')
    code, text = run([PAGES / 'hello', '-o', tmp / 'anon.docm', '--no-author'])
    core = parts(tmp / 'anon.docm').get('docProps/core.xml', b'').decode('utf-8')
    check('--no-author leaves no name of a person', code == 0 and re.search(r'<dc:creator>[^<]+</dc:creator>|<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>', core) is None, core)
    code, text = run([PAGES / 'hello', '--doc', out2, '-o', tmp / 'plain.docm', '--no-ribbon', '--at', 'end'])
    f = parts(tmp / 'plain.docm') if code == 0 else {}
    check('--no-ribbon takes the tab away again', code == 0 and 'customUI/customUI.xml' not in f
          and 'ui/extensibility' not in f.get('_rels/.rels', b'').decode('utf-8') and 'customUI' not in f.get('[Content_Types].xml', b'').decode('utf-8'), sorted(f))
    code, text = run([PAGES / 'hello', docx, '-o', tmp / 'dropped.docm'])
    check('a Word document among the pages is the document they go into', code == 0 and 'w:val="customer"' in parts(tmp / 'dropped.docm')['word/document.xml'].decode('utf-8'), text)
    code, text = run([tmp / 'nothing-here.html', '-o', tmp / 'x.docm'])
    check('a page that is not there: exit code 2 and a sentence, no traceback', code == 2 and 'Traceback' not in text and not (tmp / 'x.docm').exists(), text)
    code, text = run([PAGES / 'hello', '--doc', docx, '-o', tmp / 'y.docm', '--at', 'replace:this text is nowhere'])
    check('a place that is not in the document: exit code 2', code == 2 and 'Traceback' not in text, text)
    refs = [name for name, _guess in h.find_refs('<script>var x = rows.slice(1).map(function (r) { return "b.png"; })</script><img src="a.png"><link href="s.css" rel="stylesheet">', '.html')]
    check('names of files are found, pieces of script are not', 'a.png' in refs and 's.css' in refs and not any('(' in r for r in refs), refs)

    print('the macro sources')
    r = subprocess.run([sys.executable, str(HOME / 'tests' / 'lint_vba.py')], capture_output=True, text=True)
    check('the static check of the VBA finds nothing', r.returncode == 0 and ' 0 finding(s)' in r.stdout, (r.stdout + r.stderr)[-600:])
    bad = []
    for src in sorted((HOME / 'scripts' / 'vba').iterdir()):
        raw = src.read_bytes()
        if any(b > 126 for b in raw):
            bad.append(src.name + ': a byte that is not ASCII')
        if any(len(line) > 1000 for line in raw.split(b'\n')):
            bad.append(src.name + ': a line of more than 1000 characters')
    check('the VBA files are plain ASCII with short lines', not bad, bad)
    src = (HOME / 'scripts' / 'vba' / 'modDocHtml.bas').read_text(encoding='ascii')
    version = (HOME / 'VERSION').read_text(encoding='utf-8').split()[1]
    check('the version is the same in VERSION, the macros and the builder',
          f'DH_VERSION As String = "{version}"' in src and h.VERSION == version, (version, h.VERSION))

    print('')
    print(f'passed {count - fails}, failed {fails}')
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main())

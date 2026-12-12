#!/usr/bin/env python3
"""html2word - puts live HTML pages into a Word document.

    python html2word.py page.html                          a new document with the page in it
    python html2word.py page.html --doc report.docx        the page at the end of report.docx -> report.docm
    python html2word.py chart.html --doc report.docx --at "replace:{{chart}}" --caption "Sales by month"

The result is a macro-enabled document (.docm). Each page sits in the text as an inline picture (what a Word
without macros, Word on the web, a phone, paper and PDF show); the document carries the page's files and the
macros that run the page in the document (Word on Windows) or open it in the browser (Word for Mac).

One file, Python 3.9 or newer, no packages. Windows, macOS and Linux write the same document: nothing of Word
is needed to build it (the macro project is written directly from the sources in scripts/vba; Word compiles it
when the document is opened). When Chrome or Edge is on the computer, the still pictures are taken with it.

Part of DOCHTML-BD (https://github.com/Krocean/DOCHTML-BD, MIT). The page bundling, the pictures and the
writer of the macro project come from its sister projects PPHTML-BD and XLHTML-BD (same author, MIT).
"""
import argparse
import base64
import concurrent.futures
import contextlib
import hashlib
import html as htmllib
import json
import locale
import os
import re
import shutil
import signal
import struct
import subprocess
import sys
import tempfile
import uuid
import zipfile
import zlib
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree

VERSION = '0.1.0'
HOME = Path(__file__).resolve().parent.parent
DATA_NS = 'urn:dochtml:1'
NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
CT_DOCM = 'application/vnd.ms-word.document.macroEnabled.main+xml'
CT_VBA = 'application/vnd.ms-office.vbaProject'
CT_ITEM_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
REL_DOC = NS_R + '/officeDocument'
REL_IMAGE = NS_R + '/image'
REL_CUSTOM_XML = NS_R + '/customXml'
REL_CUSTOM_PROPS = NS_R + '/customXmlProps'
REL_VBA = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'
REL_UI = 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility'
REL_UI14 = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
UI_PART = 'customUI/customUI.xml'
UI_MARK = 'dochtmlTab'
PNG = b'\x89PNG\r\n\x1a\n'
AREA = 'htmlArea'

TEXT = {
    'en': {
        'noEntry': 'The folder {0} has no index.html (and not exactly one .html file).',
        'noPage': 'Not found: {0}',
        'noDoc': 'The document was not found: {0}',
        'badDoc': 'This is not a Word document (.docx or .docm): {0}',
        'foreignMacros': 'The document already has macros of its own: {0}\nSave a copy without macros (.docx) and use that.',
        'noAnchor': 'The document has no paragraph for --at {0}',
        'noBlock': 'The document has no HTML block {0}.',
        'noVba': 'A source of the macros is missing: {0}',
        'vbaAscii': 'The macro source {0} must be plain ASCII.',
        'locked': 'The file is open in Word or cannot be written: {0}',
        'noBrowser': 'No Chrome or Edge was found: the still pictures are plain placeholders.',
        'noShot': 'Page {0}: the still picture could not be taken (a placeholder is used).',
        'pageErr': 'Page {0}: script error while the picture was taken: {1}',
        'missing': 'Page {0}: files the page names that are not there: {1}',
        'outside': 'Page {0}: files outside the folder of the page are not taken: {1}',
        'remote': 'Page {0}: uses {1} address(es) on the internet (they need a connection when the page runs).',
        'nonAscii': 'Page {0}: file names with other letters than ASCII may not open on a Mac: {1}',
        'done': 'Done: {0}',
        'block': '  block {0}: {1}  ({2} x {3} px, {4}, {5} file(s), {6})',
        'total': '  {0} block(s), document {1}',
        'listNone': 'This document has no HTML blocks.',
        'tooBig': 'Page {0} is very large ({1}). Word opens and saves the document slower.',
    },
    'ko': {
        'noEntry': '{0} \ud3f4\ub354\uc5d0 index.html \uc774 \uc5c6\uc2b5\ub2c8\ub2e4(.html \ud30c\uc77c\uc774 \ud558\ub098\ub9cc \uc788\ub294 \uac83\ub3c4 \uc544\ub2d9\ub2c8\ub2e4).',
        'noPage': '\ucc3e\uc744 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4: {0}',
        'noDoc': '\ubb38\uc11c\ub97c \ucc3e\uc744 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4: {0}',
        'badDoc': 'Word \ubb38\uc11c(.docx, .docm)\uac00 \uc544\ub2d9\ub2c8\ub2e4: {0}',
        'foreignMacros': '\ubb38\uc11c\uc5d0 \uc774\ubbf8 \ub2e4\ub978 \ub9e4\ud06c\ub85c\uac00 \uc788\uc2b5\ub2c8\ub2e4: {0}\n\ub9e4\ud06c\ub85c \uc5c6\ub294 \uc0ac\ubcf8(.docx)\uc73c\ub85c \uc800\uc7a5\ud574 \uadf8 \ud30c\uc77c\uc744 \uc4f0\uc138\uc694.',
        'noAnchor': '--at {0} \uc5d0 \ub9de\ub294 \ubb38\ub2e8\uc774 \ubb38\uc11c\uc5d0 \uc5c6\uc2b5\ub2c8\ub2e4.',
        'noBlock': '\ubb38\uc11c\uc5d0 HTML \ube14\ub85d {0} \uc774 \uc5c6\uc2b5\ub2c8\ub2e4.',
        'noVba': '\ub9e4\ud06c\ub85c \uc18c\uc2a4\uac00 \uc5c6\uc2b5\ub2c8\ub2e4: {0}',
        'vbaAscii': '\ub9e4\ud06c\ub85c \uc18c\uc2a4 {0} \ub294 ASCII \ubb38\uc790\ub9cc \uc368\uc57c \ud569\ub2c8\ub2e4.',
        'locked': '\ud30c\uc77c\uc774 Word \uc5d0\uc11c \uc5f4\ub824 \uc788\uac70\ub098 \uc4f8 \uc218 \uc5c6\uc2b5\ub2c8\ub2e4: {0}',
        'noBrowser': 'Chrome \uc774\ub098 Edge \uac00 \uc5c6\uc5b4 \uc815\uc9c0 \uadf8\ub9bc\uc740 \uae30\ubcf8 \uadf8\ub9bc\uc73c\ub85c \ub4e4\uc5b4\uac11\ub2c8\ub2e4.',
        'noShot': '\ud398\uc774\uc9c0 {0}: \uc815\uc9c0 \uadf8\ub9bc\uc744 \ucc0d\uc9c0 \ubabb\ud588\uc2b5\ub2c8\ub2e4(\uae30\ubcf8 \uadf8\ub9bc \uc0ac\uc6a9).',
        'pageErr': '\ud398\uc774\uc9c0 {0}: \uadf8\ub9bc\uc744 \ucc0d\ub294 \ub3d9\uc548 \uc2a4\ud06c\ub9bd\ud2b8 \uc624\ub958: {1}',
        'missing': '\ud398\uc774\uc9c0 {0}: \ud398\uc774\uc9c0\uac00 \uac00\ub9ac\ud0a4\uc9c0\ub9cc \uc5c6\ub294 \ud30c\uc77c: {1}',
        'outside': '\ud398\uc774\uc9c0 {0}: \ud398\uc774\uc9c0 \ud3f4\ub354 \ubc16\uc758 \ud30c\uc77c\uc740 \ub2f4\uc9c0 \uc54a\uc2b5\ub2c8\ub2e4: {1}',
        'remote': '\ud398\uc774\uc9c0 {0}: \uc778\ud130\ub137 \uc8fc\uc18c {1}\uac1c\ub97c \uc501\ub2c8\ub2e4(\uc2e4\ud589\ud560 \ub54c \uc5f0\uacb0\uc774 \ud544\uc694).',
        'nonAscii': '\ud398\uc774\uc9c0 {0}: ASCII \uac00 \uc544\ub2cc \ud30c\uc77c \uc774\ub984\uc740 Mac \uc5d0\uc11c \uc5f4\ub9ac\uc9c0 \uc54a\uc744 \uc218 \uc788\uc2b5\ub2c8\ub2e4: {1}',
        'done': '\uc644\ub8cc: {0}',
        'block': '  \ube14\ub85d {0}: {1}  ({2} x {3} px, {4}, \ud30c\uc77c {5}\uac1c, {6})',
        'total': '  \ube14\ub85d {0}\uac1c, \ubb38\uc11c {1}',
        'listNone': '\uc774 \ubb38\uc11c\uc5d0\ub294 HTML \ube14\ub85d\uc774 \uc5c6\uc2b5\ub2c8\ub2e4.',
        'tooBig': '\ud398\uc774\uc9c0 {0} \uc774 \ub9e4\uc6b0 \ud07d\ub2c8\ub2e4({1}). Word \uac00 \ubb38\uc11c\ub97c \uc5f4\uace0 \uc800\uc7a5\ud558\ub294 \ub370 \ub354 \uc624\ub798 \uac78\ub9bd\ub2c8\ub2e4.',
    },
}
LANG = 'en'


class UserError(Exception):
    """Something the person can put right; shown without a trace."""


def T(key, *args):
    s = TEXT[LANG].get(key) or TEXT['en'].get(key, key)
    return s.format(*args) if args else s


def pick_lang(lang):
    global LANG
    if not lang:
        lang = 'en'
        names = [os.environ.get(k, '') for k in ('LC_ALL', 'LC_MESSAGES', 'LANG')]
        with contextlib.suppress(Exception):
            names.append(locale.getlocale()[0] or '')
        if sys.platform == 'darwin':
            with contextlib.suppress(Exception):
                names.append(subprocess.run(['defaults', 'read', '-g', 'AppleLocale'], capture_output=True,
                                            text=True, timeout=5).stdout)
        if any(n.strip().lower().startswith('ko') for n in names):
            lang = 'ko'
    LANG = lang if lang in TEXT else 'en'


def say(text=''):
    try:
        print(text, flush=True)
    except UnicodeEncodeError:
        enc = sys.stdout.encoding or 'ascii'
        print(text.encode(enc, 'replace').decode(enc), flush=True)


def size_text(n):
    if n >= 1048576:
        return f'{n / 1048576:.1f} MB'
    if n >= 1024:
        return f'{n / 1024:.0f} KB'
    return f'{n} B'


def sha1(data):
    return hashlib.sha1(data).hexdigest()


# ---- the page files ----------------------------------------------------------------------------------------
TEXT_EXT = {'.html', '.htm', '.css', '.js', '.mjs', '.svg'}
ASSET_RX = ('json|jsonl|ndjson|geojson|topojson|webmanifest|csv|tsv|txt|xml|md|yaml|yml|vtt|srt|'
            'png|apng|jpe?g|jfif|gif|svg|webp|avif|ico|cur|bmp|tiff?|mp4|m4v|webm|ogv|mov|mp3|wav|ogg|oga|opus|flac|aac|m4a|'
            'woff2?|ttf|otf|eot|js|mjs|cjs|css|html?|wasm|glb|gltf|obj|mtl|stl|ply|hdr|ktx2?|basis|glsl|frag|vert|wgsl|'
            'bin|dat|data|pdf|map|zip|gz')
BRIDGE_FILE = HOME / 'scripts' / 'js' / 'word-bridge.js'
BRIDGE_TAGS = b'<script src="word-snapshot.js"></script><script src="word-bridge.js"></script>'
RX_ATTR = re.compile(r'''[\s"'](?:src|href|poster|data-src|data|xlink:href)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))''', re.I | re.S)
RX_SRCSET = re.compile(r'''[\s"']srcset\s*=\s*(?:"([^"]*)"|'([^']*)')''', re.I | re.S)
RX_URL = re.compile(r'''url\(\s*(?:"([^"]*)"|'([^']*)'|([^)\s"']+))\s*\)''', re.I)
RX_IMPORT_CSS = re.compile(r'''@import\s+(?:"([^"]+)"|'([^']+)')''', re.I)
RX_IMPORT_JS = re.compile(r'''(?:\bfrom|\bimport)\s*\(?\s*(?:"(\.{0,2}/[^"\r\n]+)"|'(\.{0,2}/[^'\r\n]+)')''')
RX_NAME_JS = re.compile(r'''["'`]((?:\.{0,2}/)?[\w\-.~%@ /]{1,200}\.(?:''' + ASSET_RX + r'''))(?:[?#][^"'`\r\n]*)?["'`]''', re.I)
RX_LOADS = re.compile(r'\bfetch\s*\(|XMLHttpRequest|new\s+(Shared)?Worker\s*\(|importScripts\s*\(|\bimport\s*\(')
RX_MODULE = re.compile(r'''<script[^>]*\btype\s*=\s*["']?module[^>]*\bsrc\s*=|<script[^>]*\bsrc\s*=[^>]*\btype\s*=\s*["']?module''', re.I | re.S)
RX_USES = re.compile(r'''[\s"']data-word(-table|-headings|-stat|-selection|-fit)?\s*[=\s>]|(?<![\w.$])word\.(get|set|watch|table|watchTable|setCell|appendRow|headings|watchHeadings|stats|watchStats|selection|onSelect|goto|insert|saveState|loadState|resize|fit|autoFit|theme|live|ready|onShow|onHide)\b|\bwindow\.word\b''')
SKIP_DIR = re.compile(r'(^|/)(\.git|node_modules|\.svn|__pycache__)/')
SKIP_NAME = re.compile(r'^(~\$|\.DS_Store$|Thumbs\.db$|desktop\.ini$)|\.(xlsx|xlsm|xlsb|xls|pptx|pptm|docx|docm|lnk|tmp)$', re.I)
EMPTY_SNAPSHOT = b'window.__dochtml_snapshot=window.__dochtml_snapshot||null;'


def bridge_text():
    return BRIDGE_FILE.read_text(encoding='utf-8-sig').replace('\r\n', '\n').replace('\r', '\n')


def find_refs(text, ext):
    """The references in a text: (name, found in script text and so only a guess)."""
    out = []

    def add(match, guess):
        value = next((g for g in match.groups() if g is not None), None)
        if value:
            out.append((value, guess))

    if ext not in ('.css', '.js', '.mjs'):
        for m in RX_ATTR.finditer(text):
            add(m, False)
        for m in RX_SRCSET.finditer(text):
            for part in (m.group(1) or m.group(2) or '').split(','):
                words = part.split()
                if words:
                    out.append((words[0], False))
    if ext not in ('.js', '.mjs'):
        for m in RX_URL.finditer(text):
            add(m, False)
        for m in RX_IMPORT_CSS.finditer(text):
            add(m, False)
    if ext != '.css':
        for m in RX_IMPORT_JS.finditer(text):
            add(m, True)
        for m in RX_NAME_JS.finditer(text):
            out.append((m.group(1), True))
    return out


class Bundle:
    def __init__(self, source):
        self.kind = 'bundle'
        self.source = source
        self.entry = ''
        self.title = ''
        self.root = ''
        self.hash = ''
        self.bytes = 0
        self.cells = False          # the page uses the document (the "word" object)
        self.files = []             # {'rel', 'data', 'full'}
        self.remote = []            # addresses on the internet the page uses
        self.missing = []           # local files the page names that are not there
        self.outside = []           # local files outside the page's folder (not taken)
        self.non_ascii = []         # file names a Mac may not be able to write
        self.needs_server = False   # the page loads local files by script


def inside(full, root):
    a, b = os.path.normcase(full), os.path.normcase(root)
    return a.startswith(b.rstrip(os.sep) + os.sep)


def read_bundle(path, whole_folder=False, link=False):
    b = Bundle(path)
    if re.match(r'https?://', path, re.I):
        b.kind = 'url'
        b.entry = b.title = path
        b.hash = sha1(path.encode('utf-8'))[:16]
        return b
    entry_full = None
    if os.path.isdir(path):
        root = os.path.abspath(path)
        whole_folder = True
        for name in ('index.html', 'index.htm'):
            if not entry_full and os.path.isfile(os.path.join(root, name)):
                entry_full = os.path.join(root, name)
        if not entry_full:
            pages = [f for f in sorted(os.listdir(root)) if re.search(r'\.html?$', f, re.I) and os.path.isfile(os.path.join(root, f))]
            if len(pages) != 1:
                raise UserError(T('noEntry', root))
            entry_full = os.path.join(root, pages[0])
    else:
        entry_full = os.path.abspath(path)
        root = os.path.dirname(entry_full)
    b.root = root
    seen = {}
    queue = []

    def rel_of(full):
        return os.path.relpath(full, root).replace(os.sep, '/')

    def take(full, rel):
        key = os.path.normcase(full)
        if key in seen:
            return
        data = Path(full).read_bytes()
        item = {'rel': rel, 'data': data, 'full': full}
        seen[key] = item
        b.files.append(item)
        b.bytes += len(data)
        if os.path.splitext(full)[1].lower() in TEXT_EXT:
            queue.append(item)

    take(entry_full, rel_of(entry_full))
    b.entry = b.files[0]['rel']
    if whole_folder:
        for folder, _dirs, names in os.walk(root):
            for name in sorted(names):
                full = os.path.join(folder, name)
                rel = rel_of(full)
                if SKIP_DIR.search(rel) or SKIP_NAME.search(name):
                    continue
                take(full, rel)
    loads = modules = False
    script_files = 0
    while queue:
        item = queue.pop(0)
        ext = os.path.splitext(item['full'])[1].lower()
        text = item['data'].decode('utf-8', 'replace')
        if ext != '.css':
            if RX_LOADS.search(text):
                loads = True
            if RX_MODULE.search(text):
                modules = True
        from_dir = os.path.dirname(item['full'])
        for ref, guess in find_refs(text, ext):
            ref = ref.strip()
            if not ref or ref.startswith('#') or '{' in ref or '$' in ref or '(' in ref or ')' in ref:
                continue
            if re.match(r'(https?:)?//', ref, re.I):
                if not guess and ref not in b.remote:
                    b.remote.append(ref)
                continue
            if re.match(r'[a-z][a-z0-9+.\-]*:', ref, re.I):
                continue
            ref = re.split(r'[?#]', ref)[0]
            if not ref:
                continue
            with contextlib.suppress(Exception):
                ref = unquote(ref)
            if re.search(r'[<>|*"\x00-\x1f]', ref):
                continue
            # A name in a style sheet or an import counts from that file; a name a script hands to fetch() and
            # the like counts from the page. A name found in script text is tried both ways.
            bases = [from_dir]
            if ref.startswith('/'):
                bases = [root]
            elif guess and os.path.normcase(from_dir) != os.path.normcase(root):
                bases = [from_dir, root]
            found = False
            for base in bases:
                full = os.path.normpath(os.path.join(base, ref.lstrip('/').replace('/', os.sep)))
                if not inside(full, root):
                    if not guess and os.path.isfile(full) and full not in b.outside:
                        b.outside.append(full)
                    found = True
                    continue
                if os.path.isfile(full):
                    if guess:
                        script_files += 1
                    take(full, rel_of(full))
                    found = True
                    break
                if os.path.exists(full):
                    found = True
            if not found and not guess and ref not in b.missing:
                b.missing.append(ref)
    b.needs_server = modules or (loads and (script_files > 0 or (whole_folder and len(b.files) > 1)))
    # The document. In the document (Windows) every page gets the "word" object from the document itself.
    # A page that uses it also carries the script as a file, and loads it first: that is how it gets the
    # values of the document when it is opened in a browser (Word for Mac).
    uses = bool(link)
    if not uses:
        for f in b.files:
            if os.path.splitext(f['rel'])[1].lower() in ('.html', '.htm', '.js', '.mjs') and RX_USES.search(f['data'].decode('utf-8', 'replace')):
                uses = True
                break
    if uses:
        b.cells = True
        folder = b.entry[:b.entry.rfind('/') + 1]
        have = {f['rel'].lower() for f in b.files}
        if (folder + 'word-bridge.js').lower() not in have:
            data = bridge_text().encode('utf-8')
            b.files.append({'rel': folder + 'word-bridge.js', 'data': data, 'full': str(BRIDGE_FILE)})
            b.bytes += len(data)
        if (folder + 'word-snapshot.js').lower() not in have:
            # the place of the values of the document; Word writes them here when the page is opened in a browser
            data = EMPTY_SNAPSHOT
            b.files.append({'rel': folder + 'word-snapshot.js', 'data': data, 'full': ''})
            b.bytes += len(data)
        eb = b.files[0]['data']
        utf16 = eb[:2] in (b'\xff\xfe', b'\xfe\xff')
        # one character per byte, so that a place in the text is a place in the file
        latin = eb.decode('latin-1')
        if not utf16 and not re.search(r'''<script[^>]*\bsrc\s*=\s*["']?[^"'>]*word-bridge.js''', latin, re.I):
            scan = re.sub(r'<!--.*?-->', lambda m: ' ' * len(m.group(0)), latin, flags=re.S)
            m = re.search(r'<script[\s>]', scan, re.I)
            if m:
                pos = m.start()
            else:
                m = re.search(r'</head\s*>', scan, re.I)
                if m:
                    pos = m.start()
                else:
                    m = re.search(r'<body(\s[^>]*)?>', scan, re.I)
                    pos = m.end() if m else len(eb)
            b.files[0]['data'] = eb[:pos] + BRIDGE_TAGS + eb[pos:]
            b.bytes += len(BRIDGE_TAGS)
    page = b.files[0]['data'].decode('utf-8', 'replace')
    m = re.search(r'<title[^>]*>(.*?)</title>', page, re.I | re.S)
    if m:
        b.title = re.sub(r'\s+', ' ', htmllib.unescape(m.group(1))).strip()
    if not b.title:
        b.title = os.path.splitext(os.path.basename(entry_full))[0]
    b.title = b.title[:120]
    # A Mac writes file names through an older interface: the page file itself gets a plain name when it has
    # other letters; other files keep their names (the page refers to them) and are reported.
    if re.search(r'[^\x20-\x7e]', b.entry):
        folder = b.entry[:b.entry.rfind('/') + 1]
        new, n = folder + 'index.html', 1
        while any(f['rel'].lower() == new.lower() for f in b.files):
            n += 1
            new = f'{folder}index{n}.html'
        b.files[0]['rel'] = b.entry = new
    b.non_ascii = [f['rel'] for f in b.files if re.search(r'[^\x20-\x7e]', f['rel'])]
    # fingerprint of the files (the name of the folder they are written to on the viewer's computer)
    mark = bytearray()
    for f in sorted(b.files, key=lambda f: (f['rel'].lower(), f['rel'])):
        mark += f"{f['rel']}\n{len(f['data'])}\n".encode('utf-8') + sha1(f['data']).encode('ascii')
    b.hash = sha1(bytes(mark))[:16]
    return b


def static_keys(bundle):
    """What of the document a page reads, as far as its text tells: 'v|key', 't|key', 'h', 's'."""
    keys = []

    def add(key):
        if 1 <= len(key) <= 300 and key not in keys:
            keys.append(key)

    for f in bundle.files:
        ext = os.path.splitext(f['rel'])[1].lower()
        if ext not in ('.html', '.htm', '.js', '.mjs') or f['rel'].endswith('word-bridge.js'):
            continue
        text = f['data'].decode('utf-8', 'replace')
        for m in re.finditer(r'''[\s"']data-word\s*=\s*(?:"([^"]*)"|'([^']*)')''', text):
            add('v|' + (m.group(1) or m.group(2) or '').strip())
        for m in re.finditer(r'''[\s"']data-word-table\s*=\s*(?:"([^"]*)"|'([^']*)')''', text):
            add('t|' + (m.group(1) or m.group(2) or '').strip())
        if re.search(r'''[\s"']data-word-headings\b|(?<![\w.$])word\.(headings|watchHeadings)\b''', text):
            add('h')
        if re.search(r'''[\s"']data-word-stat\b|(?<![\w.$])word\.(stats|watchStats)\b''', text):
            add('s')
        for m in re.finditer(r'''(?<![\w.$])word\.(get|watch|table|watchTable)\s*\(\s*(?:"([^"\r\n]+)"|'([^'\r\n]+)')''', text):
            add(('t|' if 'able' in m.group(1) else 'v|') + (m.group(2) or m.group(3)).strip())
    return [k for k in keys if k in ('h', 's') or len(k) > 2]


# ---- a browser without a window (Chrome or Edge), when the computer has one -------------------------------
def chrome_path():
    candidates = [
        '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
        '/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge',
        '/Applications/Chromium.app/Contents/MacOS/Chromium',
        Path(os.environ.get('PROGRAMFILES(X86)', '')) / 'Microsoft/Edge/Application/msedge.exe',
        Path(os.environ.get('PROGRAMFILES', '')) / 'Microsoft/Edge/Application/msedge.exe',
        Path(os.environ.get('PROGRAMFILES', '')) / 'Google/Chrome/Application/chrome.exe',
        Path(os.environ.get('PROGRAMFILES(X86)', '')) / 'Google/Chrome/Application/chrome.exe',
        shutil.which('chromium'), shutil.which('google-chrome'), shutil.which('chromium-browser'),
        shutil.which('microsoft-edge'),
    ]
    return next((str(p) for p in candidates if p and Path(p).is_file()), None)


def run_browser(args, output=False):
    """Runs one browser without a window. Returns its output (output=True), b'' otherwise, or None when it
    could not start or ran out of time."""
    try:
        with subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE if output else subprocess.DEVNULL,
                              stderr=subprocess.DEVNULL, start_new_session=os.name != 'nt') as process:
            try:
                if output:
                    return process.communicate(timeout=90)[0]
                process.wait(timeout=90)
                return b''
            except subprocess.TimeoutExpired:
                try:
                    if os.name == 'nt':
                        subprocess.run(['taskkill.exe', '/PID', str(process.pid), '/T', '/F'], stdout=subprocess.DEVNULL,
                                       stderr=subprocess.DEVNULL, timeout=10, check=False)
                    else:
                        os.killpg(process.pid, signal.SIGKILL)
                except (OSError, subprocess.TimeoutExpired):
                    pass
                finally:
                    process.kill()
                return None
    except OSError:
        return None



# What a browser does at its first start with a new profile and a page does not need (it more than halves the
# time of a start; a browser that does not know one of these ignores it).
# (No --disable-features here: with it, Edge 158 never finished the picture of a page less than about 100 px high.)
QUICK_START = ['--disable-component-update', '--disable-sync', '--disable-default-apps',
               '--disable-component-extensions-with-background-pages', '--no-service-autorun',
               '--disable-client-side-phishing-detection', '--no-pings', '--disable-breakpad']


def browser_args(browser, profile, width, height, settle, *extra):
    return [browser, '--headless=new', '--disable-gpu', '--disable-extensions', '--disable-background-networking',
            '--no-first-run', '--no-default-browser-check', '--hide-scrollbars', '--mute-audio', *QUICK_START,
            # the page in the document (Windows) may load its own files by script; so may its picture
            '--allow-file-access-from-files', f'--window-size={width},{height}',
            f'--virtual-time-budget={settle}', '--timeout=30000', '--user-data-dir=' + str(profile), *extra]


# Runs last in the copy of a page that is loaded for its picture: tells the background colour, what of the
# document the page asked for (window.word.__used), the height of its content and its script errors, as
# attributes of <html>.
PROBE = ('<script>/* doc-html build */(function(){var d=document.documentElement,errs=[];function col(c){'
         'var m=/rgba?\\((\\d+),\\s*(\\d+),\\s*(\\d+)(?:,\\s*([\\d.]+))?\\)/.exec(c||"");'
         'if(!m||(m[4]!==undefined&&parseFloat(m[4])<0.5))return null;var h="#";for(var i=1;i<4;i++){'
         'h+=("0"+parseInt(m[i],10).toString(16)).slice(-2)}return h}function put(){try{var b=document.body;'
         'd.setAttribute("data-dochtml-bg",col(getComputedStyle(b).backgroundColor)||'
         'col(getComputedStyle(d).backgroundColor)||"#ffffff");d.setAttribute("data-dochtml-used",'
         'JSON.stringify((window.word&&window.word.__used)?window.word.__used():[]));'
         'd.setAttribute("data-dochtml-h",String(Math.ceil(Math.max(b.scrollHeight,b.offsetHeight,'
         'b.getBoundingClientRect().bottom+window.scrollY))));'
         'if(errs.length){d.setAttribute("data-dochtml-err",errs.slice(0,5).join(" | "))}}catch(e){}}'
         'window.addEventListener("error",function(e){if(e&&e.message){errs.push(String(e.message).slice(0,160))}});'
         'if(document.readyState==="complete"){put()}else{window.addEventListener("load",put)}setInterval(put,150);'
         '})();</script>')


def html_attr(tag, name):
    m = re.search(r'\s' + re.escape(name) + r'="([^"]*)"', tag)
    return htmllib.unescape(m.group(1)) if m else None


def png_size(data):
    if data and data.startswith(PNG) and data[12:16] == b'IHDR':
        return struct.unpack('>II', data[16:24])
    return (0, 0)


def look_at_page(browser, bundle, work, n, css_w, css_h, settle, snapshot, fluid, max_h):
    """Loads the page without a window. Returns {'png', 'bg', 'keys', 'err', 'h'}; 'png' is None when the
    picture could not be taken. snapshot = the values of the document as a script (word-snapshot.js). A fluid
    page is as high as its content (never more than max_h)."""
    out = {'png': None, 'bg': None, 'keys': None, 'err': '', 'h': css_h}
    folder = Path(tempfile.mkdtemp(prefix=f'page{n}-', dir=work))
    if bundle.kind == 'url':
        address = bundle.entry
    else:
        site = folder / 'site'
        for i, f in enumerate(bundle.files):
            target = site.joinpath(*f['rel'].split('/'))
            target.parent.mkdir(parents=True, exist_ok=True)
            data = f['data']
            if i == 0 and data[:2] not in (b'\xff\xfe', b'\xfe\xff'):
                data = data + PROBE.encode('ascii')
            elif f['rel'].rsplit('/', 1)[-1] == 'word-snapshot.js' and not f['full'] and snapshot:
                data = snapshot
            target.write_bytes(data)
        address = site.joinpath(*bundle.entry.split('/')).as_uri()
        # A page with a size of its own is looked at once: what it says and its picture come from one start of
        # the browser. A page that is as high as its content is first asked how high that is.
        both = [] if fluid else ['--force-device-scale-factor=2', '--screenshot=' + str(folder / 'page.png')]
        dom = run_browser(browser_args(browser, folder / 'profile1', css_w, css_h, settle, *both, '--dump-dom', address), output=True)
        tag = re.search(rb'<html\b[^>]*>', dom or b'', re.I)
        if tag:
            tag = tag.group(0).decode('utf-8', 'replace')
            bg = html_attr(tag, 'data-dochtml-bg')
            if bg and re.fullmatch(r'#[0-9a-fA-F]{6}', bg):
                out['bg'] = bg.lower()
            used = html_attr(tag, 'data-dochtml-used')
            if used is not None:
                with contextlib.suppress(ValueError):
                    out['keys'] = [k for k in json.loads(used) if isinstance(k, str) and 1 <= len(k) <= 300]
            out['err'] = html_attr(tag, 'data-dochtml-err') or ''
            h = html_attr(tag, 'data-dochtml-h')
            if fluid and h and h.isdigit() and int(h) >= 16:
                out['h'] = max(24, min(int(h), max_h))
    shot = folder / 'page.png'
    if not shot.is_file():
        run_browser(browser_args(browser, folder / 'profile2', css_w, out['h'], settle, '--force-device-scale-factor=2',
                                 '--screenshot=' + str(shot), address))
    if shot.is_file():
        data = shot.read_bytes()
        if data.startswith(PNG) and data.endswith(b'IEND\xaeB\x60\x82'):
            out['png'] = data
    return out


# ---- a plain picture for a page whose real picture could not be taken -------------------------------------
GLYPHS = {'H': ('10001', '10001', '10001', '11111', '10001', '10001', '10001'),
          'T': ('11111', '00100', '00100', '00100', '00100', '00100', '00100'),
          'M': ('10001', '11011', '10101', '10101', '10001', '10001', '10001'),
          'L': ('10000', '10000', '10000', '10000', '10000', '10000', '11111')}


def placeholder_png(width, height):
    width, height = max(16, int(width)), max(16, int(height))
    back, edge, ink = (245, 247, 250), (203, 213, 225), (100, 116, 139)
    unit = max(2, min(width // 40, height // 14))
    word = 'HTML'
    word_w = (len(word) * 6 - 1) * unit
    left, top = (width - word_w) // 2, (height - 7 * unit) // 2
    rows = []
    for y in range(height):
        row = bytearray(back * width)
        if y < 2 or y >= height - 2:
            row = bytearray(edge * width)
        else:
            row[0:6] = edge * 2
            row[-6:] = edge * 2
            gy = (y - top) // unit
            if 0 <= y - top and gy < 7:
                for i, ch in enumerate(word):
                    for gx, bit in enumerate(GLYPHS[ch][gy]):
                        if bit == '1':
                            x0 = left + (i * 6 + gx) * unit
                            if 0 <= x0 and x0 + unit <= width:
                                row[x0 * 3:(x0 + unit) * 3] = ink * unit
        rows.append(b'\x00' + bytes(row))

    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data) & 0xffffffff)

    return (PNG + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
            + chunk(b'IDAT', zlib.compress(b''.join(rows), 9)) + chunk(b'IEND', b''))


# ---- the document package -----------------------------------------------------------------------------------
def xml_attr(s):
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', ' ', str(s))
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;').replace('\n', '&#10;').replace('\r', '&#13;').replace('\t', '&#9;')


def xml_text(s):
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', ' ', str(s))
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


class Package:
    """The parts of a document file, by name."""

    def __init__(self):
        self.parts = {}

    @classmethod
    def read(cls, path):
        p = cls()
        try:
            with zipfile.ZipFile(path) as z:
                for info in z.infolist():
                    if not info.is_dir():
                        p.parts[info.filename] = z.read(info)
        except (zipfile.BadZipFile, OSError, KeyError) as e:
            raise UserError(T('badDoc', path)) from e
        if '[Content_Types].xml' not in p.parts:
            raise UserError(T('badDoc', path))
        return p

    def text(self, name):
        return self.parts[name].decode('utf-8-sig')

    def put(self, name, data):
        self.parts[name] = data.encode('utf-8') if isinstance(data, str) else bytes(data)

    def main(self):
        """The name of the part with the text of the document."""
        rels = self.text('_rels/.rels') if '_rels/.rels' in self.parts else ''
        for m in re.finditer(r'<Relationship\b[^>]*>', rels):
            tag = m.group(0)
            if html_attr(tag, 'Type') == REL_DOC:
                return (html_attr(tag, 'Target') or '').lstrip('/')
        return 'word/document.xml'

    @staticmethod
    def rels_of(part):
        folder, _, name = part.rpartition('/')
        return (folder + '/' if folder else '') + '_rels/' + name + '.rels'

    def rels(self, part):
        """[(id, type, target)] of a part."""
        name = self.rels_of(part)
        if name not in self.parts:
            return []
        out = []
        for m in re.finditer(r'<Relationship\b[^>]*>', self.text(name)):
            tag = m.group(0)
            out.append((html_attr(tag, 'Id'), html_attr(tag, 'Type'), html_attr(tag, 'Target')))
        return out

    def add_rel(self, part, rid, kind, target):
        name = self.rels_of(part)
        line = f'<Relationship Id="{xml_attr(rid)}" Type="{kind}" Target="{xml_attr(target)}"/>'
        if name in self.parts:
            text = self.text(name)
            if re.search(r'<Relationships\b[^>]*/>', text):
                text = re.sub(r'<Relationships\b([^>]*)/>', lambda m: f'<Relationships{m.group(1)}>{line}</Relationships>', text, count=1)
            else:
                k = text.rfind('</Relationships>')
                text = text[:k] + line + text[k:]
        else:
            text = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{NS_PKG_REL}">{line}</Relationships>'
        self.put(name, text)

    def drop_rel(self, part, rid):
        name = self.rels_of(part)
        if name in self.parts:
            self.put(name, re.sub(r'<Relationship\b[^>]*\bId="' + re.escape(rid) + r'"[^>]*/>', '', self.text(name)))

    def set_type(self, part_name, content_type):
        """The content type of one part."""
        text = self.text('[Content_Types].xml')
        text = re.sub(r'<Override\b[^>]*\bPartName="/' + re.escape(part_name) + r'"[^>]*/>', '', text)
        k = text.rfind('</Types>')
        text = text[:k] + f'<Override PartName="/{part_name}" ContentType="{content_type}"/>' + text[k:]
        self.put('[Content_Types].xml', text)

    def set_default(self, ext, content_type):
        text = self.text('[Content_Types].xml')
        if not re.search(r'<Default\b[^>]*\bExtension="' + re.escape(ext) + '"', text, re.I):
            k = text.find('>', text.find('<Types')) + 1
            text = text[:k] + f'<Default Extension="{ext}" ContentType="{content_type}"/>' + text[k:]
            self.put('[Content_Types].xml', text)

    def drop_part(self, name):
        self.parts.pop(name, None)
        self.parts.pop(self.rels_of(name), None)
        text = self.text('[Content_Types].xml')
        self.put('[Content_Types].xml', re.sub(r'<Override\b[^>]*\bPartName="/' + re.escape(name) + r'"[^>]*/>', '', text))

    def write(self, path):
        first = ['[Content_Types].xml', '_rels/.rels']
        names = [n for n in first if n in self.parts] + [n for n in self.parts if n not in first]
        folder = os.path.dirname(os.path.abspath(path))
        fd, temp = tempfile.mkstemp(prefix='.dochtml-', suffix='.tmp', dir=folder)
        os.close(fd)
        try:
            with zipfile.ZipFile(temp, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as z:
                for name in names:
                    info = zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0))
                    info.compress_type = zipfile.ZIP_DEFLATED
                    info.external_attr = 0o644 << 16
                    z.writestr(info, self.parts[name])
            try:
                os.replace(temp, path)
            except OSError as e:
                raise UserError(T('locked', path)) from e
        finally:
            with contextlib.suppress(OSError):
                os.remove(temp)


def new_package(title, east_asia):
    """An empty document: A4, the fonts and the look of a current Word."""
    p = Package()
    ea = '\ub9d1\uc740 \uace0\ub515' if east_asia else 'Calibri'
    p.put('[Content_Types].xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          f'<Override PartName="/word/document.xml" ContentType="{CT_DOCX}"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
          '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
          '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
          '</Types>')
    p.put('_rels/.rels',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<Relationships xmlns="{NS_PKG_REL}">'
          f'<Relationship Id="rId1" Type="{REL_DOC}" Target="word/document.xml"/>'
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
          f'<Relationship Id="rId3" Type="{NS_R}/extended-properties" Target="docProps/app.xml"/>'
          '</Relationships>')
    p.put('word/_rels/document.xml.rels',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<Relationships xmlns="{NS_PKG_REL}">'
          f'<Relationship Id="rId1" Type="{NS_R}/styles" Target="styles.xml"/>'
          f'<Relationship Id="rId2" Type="{NS_R}/settings" Target="settings.xml"/>'
          '</Relationships>')
    head = ''
    if title:
        head = f'<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">{xml_text(title)}</w:t></w:r></w:p>'
    p.put('word/document.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<w:document xmlns:w="{NS_W}" xmlns:r="{NS_R}"><w:body>{head}'
          '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
          'w:header="851" w:footer="992" w:gutter="0"/><w:cols w:space="425"/></w:sectPr></w:body></w:document>')
    fonts = f'<w:rFonts w:ascii="Calibri" w:eastAsia="{ea}" w:hAnsi="Calibri" w:cs="Times New Roman"/>'
    p.put('word/styles.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<w:styles xmlns:w="{NS_W}"><w:docDefaults><w:rPrDefault><w:rPr>{fonts}<w:sz w:val="22"/><w:szCs w:val="22"/>'
          '<w:lang w:val="en-US" w:eastAsia="ko-KR" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>'
          '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
          '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
          '<w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="120"/>'
          '<w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
          '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
          '<w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="80"/>'
          '<w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="2F5496"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>'
          '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/>'
          '<w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
          '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/>'
          '<w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/>'
          '<w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
          '</w:styles>')
    p.put('word/settings.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<w:settings xmlns:w="{NS_W}"><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>'
          '<w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" '
          'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
          '<w:themeFontLang w:val="en-US" w:eastAsia="ko-KR"/></w:settings>')
    p.put('docProps/core.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
          'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
          'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
          f'<dc:title>{xml_text(title or "")}</dc:title><dc:creator></dc:creator><cp:lastModifiedBy></cp:lastModifiedBy>'
          '</cp:coreProperties>')
    p.put('docProps/app.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
          '<Application>doc-html</Application></Properties>')
    return p


# ---- the text of the document as marked-up text (it is changed in place, never parsed and written anew) -----
RX_TAG = re.compile(r'''<!--.*?-->|<\?.*?\?>|<!\[CDATA\[.*?\]\]>|<(/?)([A-Za-z_][\w.\-]*(?::[A-Za-z_][\w.\-]*)?)((?:[^>"']|"[^"]*"|'[^']*')*?)(/?)>''', re.S)


def w_prefix(xml):
    m = re.search(r'xmlns:([A-Za-z_][\w.\-]*)="' + re.escape(NS_W) + '"', xml[:20000])
    return m.group(1) if m else 'w'


def scan(xml, wp):
    """The elements of the text that matter here, in document order: dicts with name (without prefix), start,
    end, inner (start, end), parent (the nearest of them around it) and depth."""
    want = {f'{wp}:{n}': n for n in ('body', 'p', 'tbl', 'tc', 'sectPr', 'txbxContent')}
    stack = []
    open_spans = []
    out = []
    for m in RX_TAG.finditer(xml):
        q = m.group(2)
        if q is None:
            continue
        if m.group(1):
            while stack:
                top = stack.pop()
                if top[0] == q:
                    if top[1] is not None:
                        top[1]['end'] = m.end()
                        top[1]['inner'] = (top[1]['inner'][0], m.start())
                        open_spans.pop()
                    break
                if top[1] is not None:
                    open_spans.pop()
            continue
        node = None
        if q in want:
            node = {'name': want[q], 'start': m.start(), 'end': m.end(), 'inner': (m.end(), m.end()),
                    'parent': open_spans[-1] if open_spans else None, 'depth': len(open_spans)}
            out.append(node)
        if not m.group(4):
            stack.append((q, node))
            if node is not None:
                open_spans.append(node)
    return out


def plain_text(xml, wp):
    """The text of a piece of the document."""
    parts = []
    for m in re.finditer(rf'<{wp}:t(?:\s[^>]*)?>(.*?)</{wp}:t>|<{wp}:tab/>|<{wp}:br(?:\s[^>]*)?/>', xml, re.S):
        if m.group(1) is not None:
            parts.append(htmllib.unescape(m.group(1)))
        elif m.group(0).startswith(f'<{wp}:tab'):
            parts.append('\t')
        else:
            parts.append('\n')
    return ''.join(parts)


def inside_span(span, name):
    s = span
    while s is not None:
        if s['name'] == name:
            return s
        s = s['parent']
    return None


def twips(tag, name, wp):
    m = re.search(rf'\s{wp}:{name}="(-?\d+)"', tag or '')
    return int(m.group(1)) if m else None


def place_width(xml, wp, spans, offset):
    """How wide the text is at a place of the document, and how high a page of it, in points."""
    cell = None
    for s in spans:
        if s['name'] == 'tc' and s['start'] <= offset <= s['end'] and (cell is None or s['depth'] > cell['depth']):
            cell = s
    sect = None
    for s in spans:
        if s['name'] == 'sectPr' and s['start'] >= offset and inside_span(s, 'txbxContent') is None:
            sect = s
            break
    if sect is None:
        sects = [s for s in spans if s['name'] == 'sectPr']
        sect = sects[-1] if sects else None
    sx = xml[sect['start']:sect['end']] if sect else ''
    size = re.search(rf'<{wp}:pgSz\b[^>]*>', sx)
    mar = re.search(rf'<{wp}:pgMar\b[^>]*>', sx)
    cols = re.search(rf'<{wp}:cols\b[^>]*>', sx)
    page_w = twips(size.group(0) if size else '', 'w', wp) or 12240
    page_h = twips(size.group(0) if size else '', 'h', wp) or 15840
    left = twips(mar.group(0) if mar else '', 'left', wp)
    right = twips(mar.group(0) if mar else '', 'right', wp)
    top = twips(mar.group(0) if mar else '', 'top', wp)
    bottom = twips(mar.group(0) if mar else '', 'bottom', wp)
    gutter = twips(mar.group(0) if mar else '', 'gutter', wp) or 0
    left = 1440 if left is None else left
    right = 1440 if right is None else right
    top = 1440 if top is None else abs(top)
    bottom = 1440 if bottom is None else abs(bottom)
    width = page_w - left - right - gutter
    num = twips(cols.group(0) if cols else '', 'num', wp) or 1
    if num > 1:
        space = twips(cols.group(0), 'space', wp)
        space = 720 if space is None else space
        width = (width - (num - 1) * space) // num
    if cell is not None:
        m = re.search(rf'<{wp}:tcW\b[^>]*>', xml[cell['start']:cell['end']])
        w = twips(m.group(0), 'w', wp) if m and re.search(rf'{wp}:type="dxa"', m.group(0)) else None
        if w and w > 400:
            width = min(width, w - 230)
    height = page_h - top - bottom
    return max(72.0, width / 20.0), max(144.0, height / 20.0)


def find_place(xml, wp, at):
    """Where a block goes: (start, end, kept) - the text between start and end is replaced (start = end: nothing
    is), kept = a section break of the paragraph that is replaced."""
    spans = scan(xml, wp)
    body = next((s for s in spans if s['name'] == 'body'), None)
    if body is None:
        raise UserError(T('badDoc', 'word/document.xml'))
    kind, _, arg = at.partition(':')
    kind = kind.lower()
    paras = [s for s in spans if s['name'] == 'p' and inside_span(s['parent'], 'txbxContent') is None]
    if kind == 'start':
        return body['inner'][0], body['inner'][0], '', spans
    if kind in ('after', 'before', 'replace') and arg:
        want = arg.strip()
        hits = []
        for s in paras:
            text = plain_text(xml[s['start']:s['end']], wp)
            if (text.strip() == want) if kind == 'replace' else (want in text):
                hits.append(s)
        if not hits and kind == 'replace':
            hits = [s for s in paras if want in plain_text(xml[s['start']:s['end']], wp)]
        if not hits:
            raise UserError(T('noAnchor', at))
        hit = hits[0]
        for s in hits[1:]:
            if s['start'] >= hit['start'] and s['end'] <= hit['end']:
                hit = s
        if kind == 'after':
            return hit['end'], hit['end'], '', spans
        if kind == 'before':
            return hit['start'], hit['start'], '', spans
        m = re.search(rf'<{wp}:sectPr\b.*?</{wp}:sectPr>|<{wp}:sectPr\b[^>]*/>', xml[hit['start']:hit['end']], re.S)
        return hit['start'], hit['end'], (m.group(0) if m else ''), spans
    if kind == 'bookmark' and arg:
        m = re.search(rf'<{wp}:bookmarkStart\b[^>]*\s{wp}:name="' + re.escape(xml_attr(arg)) + '"', xml)
        if not m:
            raise UserError(T('noAnchor', at))
        hit = None
        for s in paras:
            if s['start'] <= m.start() < s['end'] and (hit is None or s['depth'] > hit['depth']):
                hit = s
        k = hit['end'] if hit else m.start()
        return k, k, '', spans
    if kind != 'end':
        raise UserError(T('noAnchor', at))
    last = [s for s in spans if s['name'] == 'sectPr' and s['parent'] is body]
    k = last[-1]['start'] if last else body['inner'][1]
    return k, k, '', spans


def caption_style(pkg, main):
    """The id of the style of captions in this document (added when the document has none)."""
    name = None
    for rid, kind, target in pkg.rels(main):
        if kind == NS_R + '/styles':
            name = os.path.normpath(os.path.join(os.path.dirname(main), target)).replace(os.sep, '/')
    if not name or name not in pkg.parts:
        return None
    text = pkg.text(name)
    wp = w_prefix(text)
    for m in re.finditer(rf'<{wp}:style\b[^>]*>.*?</{wp}:style>', text, re.S):
        if re.search(rf'<{wp}:name\s+{wp}:val="caption"\s*/>', m.group(0), re.I):
            sid = re.search(rf'\s{wp}:styleId="([^"]+)"', m.group(0))
            return htmllib.unescape(sid.group(1)) if sid else None
    base = re.search(rf'<{wp}:style\b(?=[^>]*{wp}:type="paragraph")(?=[^>]*{wp}:default="1")[^>]*\s{wp}:styleId="([^"]+)"', text)
    based = f'<{wp}:basedOn {wp}:val="{base.group(1)}"/><{wp}:next {wp}:val="{base.group(1)}"/>' if base else ''
    sid = 'Caption'
    while re.search(rf'\s{wp}:styleId="{sid}"', text):
        sid += 'H'
    style = (f'<{wp}:style {wp}:type="paragraph" {wp}:styleId="{sid}"><{wp}:name {wp}:val="caption"/>{based}'
             f'<{wp}:uiPriority {wp}:val="35"/><{wp}:unhideWhenUsed/><{wp}:qFormat/>'
             f'<{wp}:pPr><{wp}:spacing {wp}:after="200" {wp}:line="240" {wp}:lineRule="auto"/></{wp}:pPr>'
             f'<{wp}:rPr><{wp}:i/><{wp}:iCs/><{wp}:color {wp}:val="44546A"/><{wp}:sz {wp}:val="18"/><{wp}:szCs {wp}:val="18"/></{wp}:rPr></{wp}:style>')
    k = text.rfind(f'</{wp}:styles>')
    if k < 0:
        return None
    pkg.put(name, text[:k] + style + text[k:])
    return sid


def block_xml(n, rid, doc_id, w_pt, h_pt, alt, align, fluid, keep, caption, caption_label, caption_no, caption_sid):
    """The paragraph with the picture of page n (and the paragraph with its caption)."""
    cx, cy = int(round(w_pt * 12700)), int(round(h_pt * 12700))
    ns = (f'xmlns:w="{NS_W}" xmlns:wp="{NS_WP}" xmlns:a="{NS_A}" xmlns:pic="{NS_PIC}" xmlns:r="{NS_R}"')
    lock = '' if fluid else '<a:graphicFrameLocks noChangeAspect="1"/>'
    pic_lock = '<a:picLocks/>' if fluid else '<a:picLocks noChangeAspect="1"/>'
    jc = {'left': 'left', 'center': 'center', 'right': 'right'}.get(align, 'center')
    keep_next = '<w:keepNext/>' if caption else ''
    name = f'{AREA}{n}'
    out = (f'<w:p {ns}><w:pPr>{keep_next}<w:jc w:val="{jc}"/>{keep}</w:pPr><w:r><w:drawing>'
           f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
           f'<wp:effectExtent l="0" t="0" r="0" b="0"/>'
           f'<wp:docPr id="{doc_id}" name="{name}" descr="{xml_attr(alt)}" title="{name}"/>'
           f'<wp:cNvGraphicFramePr>{lock}</wp:cNvGraphicFramePr>'
           f'<a:graphic><a:graphicData uri="{NS_PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="{name}"/>'
           f'<pic:cNvPicPr>{pic_lock}</pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/>'
           f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>'
           f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
           f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
    if caption:
        style = f'<w:pStyle w:val="{xml_attr(caption_sid)}"/>' if caption_sid else ''
        out += (f'<w:p xmlns:w="{NS_W}"><w:pPr>{style}<w:jc w:val="{jc}"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">{xml_text(caption_label)} </w:t></w:r>'
                f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> SEQ {xml_text(caption_label)} \\* ARABIC </w:instrText></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{caption_no}</w:t></w:r>'
                f'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                f'<w:r><w:t xml:space="preserve">. {xml_text(caption)}</w:t></w:r></w:p>')
    return out


# ---- what the document says (for the still pictures, and for a page that is opened in a browser) -----------
def qn(ns, name):
    return '{' + ns + '}' + name


def js_string(s):
    return json.dumps(str(s), ensure_ascii=True).replace('<', '\\u003c')


class DocInfo:
    """The values of a document a page may ask for, read from its parts."""

    def __init__(self, pkg, main):
        self.vals = {}
        self.tables = {}
        self.headings = []
        self.stats = {'words': 0, 'chars': 0, 'charsWithSpaces': 0, 'paragraphs': 0, 'pages': 1}
        self.theme = {'font': 'Calibri', 'fontEA': '', 'size': 11, 'color': '#000000', 'headingFont': '', 'headingFontEA': '',
                      'headingColor': '#2f5496', 'accents': ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'],
                      'link': '#0563c1', 'dark2': '#44546a', 'light2': '#e7e6e6'}
        self.name = ''
        with contextlib.suppress(Exception):
            self.read_styles(pkg, main)
        with contextlib.suppress(Exception):
            self.read_text(pkg, main)
        with contextlib.suppress(Exception):
            self.read_more(pkg, main)

    @staticmethod
    def part_of(pkg, main, kind):
        for _rid, k, target in pkg.rels(main):
            if k == kind:
                name = os.path.normpath(os.path.join(os.path.dirname(main), target)).replace(os.sep, '/')
                if name in pkg.parts:
                    return name
        return None

    def read_styles(self, pkg, main):
        W = lambda n: qn(NS_W, n)
        A = lambda n: qn(NS_A, n)
        self.levels = {}
        minor = {'latin': '', 'ea': ''}
        major = {'latin': '', 'ea': ''}
        theme = self.part_of(pkg, main, NS_R + '/theme')
        lang = ''
        settings = self.part_of(pkg, main, NS_R + '/settings')
        if settings:
            m = re.search(r'themeFontLang\b[^>]*eastAsia="([^"]+)"', pkg.text(settings))
            lang = m.group(1).lower() if m else ''
        script = {'ko': 'Hang', 'ja': 'Jpan', 'zh': 'Hans'}.get(lang[:2], '')
        if lang in ('zh-tw', 'zh-hk', 'zh-mo'):
            script = 'Hant'
        if theme:
            root = ElementTree.fromstring(pkg.parts[theme])
            for kind, into in (('minorFont', minor), ('majorFont', major)):
                el = root.find('.//' + A(kind))
                if el is not None:
                    latin = el.find(A('latin'))
                    into['latin'] = latin.get('typeface', '') if latin is not None else ''
                    ea = el.find(A('ea'))
                    into['ea'] = ea.get('typeface', '') if ea is not None else ''
                    for f in el.findall(A('font')):
                        if script and f.get('script') == script:
                            into['ea'] = f.get('typeface', '')
            scheme = root.find('.//' + A('clrScheme'))

            def colour(name, fallback):
                el = scheme.find(A(name)) if scheme is not None else None
                if el is not None and len(el):
                    v = el[0].get('val') if el[0].tag == A('srgbClr') else el[0].get('lastClr')
                    if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v):
                        return '#' + v.lower()
                return fallback
            self.theme['accents'] = [colour(f'accent{i}', self.theme['accents'][i - 1]) for i in range(1, 7)]
            self.theme['link'] = colour('hlink', self.theme['link'])
            self.theme['dark2'] = colour('dk2', self.theme['dark2'])
            self.theme['light2'] = colour('lt2', self.theme['light2'])
        styles = self.part_of(pkg, main, NS_R + '/styles')
        font, font_ea, size, colour_n = minor['latin'] or 'Calibri', minor['ea'], 10.0, '#000000'
        hfont, hfont_ea, hcolour = major['latin'], major['ea'], ''
        if styles:
            root = ElementTree.fromstring(pkg.parts[styles])

            def fonts(rpr, latin, ea, is_major=False):
                f = rpr.find(W('rFonts')) if rpr is not None else None
                if f is not None:
                    if f.get(W('ascii')):
                        latin = f.get(W('ascii'))
                    elif f.get(W('asciiTheme')):
                        latin = (major if 'major' in f.get(W('asciiTheme')) else minor)['latin'] or latin
                    if f.get(W('eastAsia')):
                        ea = f.get(W('eastAsia'))
                    elif f.get(W('eastAsiaTheme')):
                        ea = (major if 'major' in f.get(W('eastAsiaTheme')) else minor)['ea'] or ea
                return latin, ea

            def hexcolour(rpr, fallback):
                c = rpr.find(W('color')) if rpr is not None else None
                v = c.get(W('val')) if c is not None else None
                return '#' + v.lower() if v and re.fullmatch(r'[0-9A-Fa-f]{6}', v) else fallback

            d = root.find(W('docDefaults') + '/' + W('rPrDefault') + '/' + W('rPr'))
            font, font_ea = fonts(d, font, font_ea)
            if d is not None and d.find(W('sz')) is not None:
                size = int(d.find(W('sz')).get(W('val'), '20')) / 2
            for st in root.findall(W('style')):
                sid = st.get(W('styleId'), '')
                name_el = st.find(W('name'))
                name = (name_el.get(W('val'), '') if name_el is not None else '').lower()
                rpr = st.find(W('rPr'))
                ppr = st.find(W('pPr'))
                m = re.fullmatch(r'heading (\d)', name)
                lvl = ppr.find(W('outlineLvl')) if ppr is not None else None
                if m:
                    self.levels[sid] = int(m.group(1))
                elif lvl is not None and lvl.get(W('val'), '').isdigit() and int(lvl.get(W('val'))) < 9:
                    self.levels[sid] = int(lvl.get(W('val'))) + 1
                if st.get(W('type')) == 'paragraph' and st.get(W('default')) in ('1', 'true'):
                    font, font_ea = fonts(rpr, font, font_ea)
                    if rpr is not None and rpr.find(W('sz')) is not None:
                        size = int(rpr.find(W('sz')).get(W('val'), '20')) / 2
                    colour_n = hexcolour(rpr, colour_n)
                if name == 'heading 1':
                    hfont, hfont_ea = fonts(rpr, hfont or font, hfont_ea or font_ea, True)
                    hcolour = hexcolour(rpr, '')
        self.theme.update({'font': font, 'fontEA': font_ea, 'size': size if size != int(size) else int(size),
                           'color': colour_n, 'headingFont': hfont or font, 'headingFontEA': hfont_ea or font_ea,
                           'headingColor': hcolour or self.theme['accents'][0]})

    def read_text(self, pkg, main):
        W = lambda n: qn(NS_W, n)
        root = ElementTree.fromstring(pkg.parts[main])
        body = root.find(W('body'))
        if body is None:
            return
        levels = getattr(self, 'levels', {})
        out = []                    # the text of the document, in pieces
        marks = {}                  # bookmark id -> (name, place in out)
        table_no = [0]
        paras = []

        def cell_text(tc, rows):
            keep = len(out)
            walk(tc, rows)
            text = ''.join(out[keep:]).rstrip('\n')
            return text

        def walk(el, top_table):
            tag = el.tag
            if tag == W('t'):
                out.append(el.text or '')
            elif tag == W('tab'):
                out.append('\t')
            elif tag in (W('br'), W('cr')):
                out.append('\n')
            elif tag == W('noBreakHyphen'):
                out.append('-')
            elif tag in (W('instrText'), W('delText'), W('pPr'), W('rPr'), W('sdtPr'), W('tblPr'), W('trPr'), W('tcPr'), W('sectPr')):
                return
            elif tag == W('bookmarkStart'):
                name = el.get(W('name'), '')
                if name and not name.startswith('_'):
                    marks[el.get(W('id'))] = (name, len(out))
                    if top_table is not None and name not in self.tables:
                        self.tables[name] = top_table
                        self.tables['bm:' + name] = top_table
            elif tag == W('bookmarkEnd'):
                mark = marks.pop(el.get(W('id')), None)
                if mark and not mark[0].startswith('dh_'):
                    text = ''.join(out[mark[1]:]).rstrip('\n')
                    self.vals.setdefault(mark[0], text[:4000])
                    self.vals.setdefault('bm:' + mark[0], text[:4000])
            elif tag == W('sdt'):
                pr = el.find(W('sdtPr'))
                content = el.find(W('sdtContent'))
                keep = len(out)
                if content is not None:
                    for c in content:
                        walk(c, top_table)
                if pr is not None:
                    tag_el, alias = pr.find(W('tag')), pr.find(W('alias'))
                    box = pr.find(qn(NS_W14, 'checkbox'))
                    if box is not None:
                        checked = box.find(qn(NS_W14, 'checked'))
                        value = 'true' if checked is not None and checked.get(qn(NS_W14, 'val')) in ('1', 'true') else 'false'
                    elif pr.find(W('showingPlcHdr')) is not None:
                        value = ''
                    else:
                        value = ''.join(out[keep:]).rstrip('\n')
                    for el2 in (tag_el, alias):
                        key = el2.get(W('val'), '') if el2 is not None else ''
                        if key:
                            self.vals.setdefault(key, value)
                            self.vals.setdefault('cc:' + key, value)
            elif tag == W('tbl'):
                if top_table is not None:
                    for c in el:
                        walk(c, top_table)
                    return
                table_no[0] += 1
                rows = []
                pr = el.find(W('tblPr'))
                title = pr.find(W('tblCaption')) if pr is not None else None
                for tr in el.findall(W('tr')):
                    rows.append([cell_text(tc, rows) for tc in tr.findall(W('tc'))][:200])
                self.tables['#' + str(table_no[0])] = rows
                if title is not None and title.get(W('val')):
                    self.tables.setdefault(title.get(W('val')), rows)
            else:
                keep = len(out)
                for c in el:
                    walk(c, top_table)
                if tag == W('p'):
                    text = ''.join(out[keep:])
                    paras.append(text)
                    ppr = el.find(W('pPr'))
                    style = ppr.find(W('pStyle')) if ppr is not None else None
                    lvl = levels.get(style.get(W('val'), '')) if style is not None else None
                    direct = ppr.find(W('outlineLvl')) if ppr is not None else None
                    if direct is not None and direct.get(W('val'), '').isdigit() and int(direct.get(W('val'))) < 9:
                        lvl = int(direct.get(W('val'))) + 1
                    if lvl and text.strip():
                        self.headings.append([lvl, text.strip()])
                    out.append('\n')

        for child in body:
            walk(child, None)
        text = ''.join(out)
        self.stats['words'] = len(re.findall(r'\S+', text))
        self.stats['chars'] = len(re.sub(r'\s', '', text))
        self.stats['charsWithSpaces'] = len(text.replace('\n', ''))
        self.stats['paragraphs'] = sum(1 for p in paras if p.strip())

    def read_more(self, pkg, main):
        if 'docProps/app.xml' in pkg.parts:
            m = re.search(r'<Pages>(\d+)</Pages>', pkg.text('docProps/app.xml'))
            if m and int(m.group(1)) > 0:
                self.stats['pages'] = int(m.group(1))
        settings = self.part_of(pkg, main, NS_R + '/settings')
        if settings:
            for m in re.finditer(r'<w:docVar\b[^>]*>', pkg.text(settings)):
                name, val = html_attr(m.group(0), 'w:name'), html_attr(m.group(0), 'w:val')
                if name and val is not None and not name.lower().startswith('dochtml_'):
                    self.vals.setdefault(name, val)
                    self.vals['var:' + name] = val
        if 'docProps/core.xml' in pkg.parts:
            core = pkg.text('docProps/core.xml')
            for prop, tag in (('Title', 'dc:title'), ('Subject', 'dc:subject'), ('Keywords', 'cp:keywords'), ('Category', 'cp:category')):
                m = re.search(rf'<{tag}>(.*?)</{tag}>', core, re.S)
                if m:
                    self.vals['prop:' + prop] = htmllib.unescape(m.group(1))

    def snapshot(self, n, mode, state=None):
        """word-snapshot.js: the values of the document for page n."""
        tables = {}
        cells = 0
        for key, rows in self.tables.items():
            count = sum(len(r) for r in rows)
            if cells + count > 20000:
                continue
            cells += count
            tables[key] = rows
        body = {'n': n, 'live': False, 'ver': VERSION, 'mode': mode, 'doc': {'name': self.name}, 'theme': self.theme,
                'state': state, 'vals': self.vals, 'tables': tables, 'headings': self.headings, 'stats': self.stats}
        text = json.dumps(body, ensure_ascii=True, separators=(',', ':')).replace('<', '\\u003c')
        return ('window.__dochtml_snapshot=' + text + ';if(window.__dochtml_onsnap){window.__dochtml_onsnap()}').encode('ascii')


# ---- the pages inside the document (a custom XML part) ------------------------------------------------------
class Page:
    def __init__(self):
        self.n = 0
        self.title = ''
        self.cw = 960
        self.ch = 540
        self.bg = '#ffffff'
        self.kind = 'bundle'
        self.hash = ''
        self.entry = ''
        self.mode = 'canvas'
        self.files = []             # (rel, data)
        self.uses = []              # 'v|key', 't|key', 'h', 's'


def data_part(doc_id, options, pages):
    blobs = {}
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<d:dochtml xmlns:d="{DATA_NS}" version="{VERSION}" '
           f'id="{doc_id}" pages="{max((p.n for p in pages), default=0)}" options="{xml_attr(options)}">']
    for p in pages:
        out.append(f'<page n="{p.n}" title="{xml_attr(p.title)}" cw="{p.cw}" ch="{p.ch}" bg="{p.bg}" kind="{p.kind}" '
                   f'hash="{p.hash}" entry="{xml_attr(p.entry)}" mode="{p.mode}"/>')
    for p in pages:
        for key in p.uses:
            out.append(f'<use p="{p.n}">{xml_text(key)}</use>')
    out.append('<asset name="bridge">' + base64.b64encode(bridge_text().encode('ascii')).decode('ascii') + '</asset>')
    for p in pages:
        for rel, data in p.files:
            bid = sha1(data)
            blobs.setdefault(bid, data)
            out.append(f'<file p="{p.n}" path="{xml_attr(rel)}" blob="{bid}" bytes="{len(data)}"/>')
    for bid, data in blobs.items():
        if data:
            out.append(f'<blob id="{bid}" bytes="{len(data)}">' + base64.b64encode(data).decode('ascii') + '</blob>')
    out.append('</d:dochtml>')
    return ''.join(out).encode('utf-8')


def find_data_part(pkg):
    for name in pkg.parts:
        if re.fullmatch(r'customXml/item\d+\.xml', name) and (DATA_NS.encode('ascii') in pkg.parts[name][:400]):
            return name
    return None


def read_data_part(pkg):
    """(name of the part, id, options, pages) of a document that has HTML blocks; None when it has none."""
    name = find_data_part(pkg)
    if not name:
        return None
    root = ElementTree.fromstring(pkg.parts[name])
    blobs = {b.get('id'): base64.b64decode(b.text or '') for b in root.findall('blob')}
    pages = {}
    for el in root.findall('page'):
        p = Page()
        p.n = int(el.get('n'))
        p.title, p.bg, p.kind = el.get('title', ''), el.get('bg', '#ffffff'), el.get('kind', 'bundle')
        p.cw, p.ch = int(el.get('cw', '960')), int(el.get('ch', '540'))
        p.hash, p.entry, p.mode = el.get('hash', ''), el.get('entry', ''), el.get('mode', 'canvas')
        pages[p.n] = p
    for el in root.findall('use'):
        if int(el.get('p', '0')) in pages:
            pages[int(el.get('p'))].uses.append(el.text or '')
    for el in root.findall('file'):
        if int(el.get('p', '0')) in pages:
            pages[int(el.get('p'))].files.append((el.get('path'), blobs.get(el.get('blob'), b'')))
    return name, root.get('id', ''), root.get('options', ''), [pages[k] for k in sorted(pages)]


def put_data_part(pkg, main, old_name, data, item_id):
    if old_name:
        name = old_name
    else:
        k = 1
        while f'customXml/item{k}.xml' in pkg.parts or f'customXml/itemProps{k}.xml' in pkg.parts:
            k += 1
        name = f'customXml/item{k}.xml'
        props = f'customXml/itemProps{k}.xml'
        pkg.put(props, '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n'
                       f'<ds:datastoreItem ds:itemID="{item_id}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
                       f'<ds:schemaRefs><ds:schemaRef ds:uri="{DATA_NS}"/></ds:schemaRefs></ds:datastoreItem>')
        pkg.add_rel(name, 'rId1', REL_CUSTOM_PROPS, f'itemProps{k}.xml')
        pkg.set_type(props, CT_ITEM_PROPS)
        pkg.set_default('xml', 'application/xml')
        up = '../' * main.count('/')
        pkg.add_rel(main, 'rIdDocHtmlData', REL_CUSTOM_XML, f'{up}{name}')
    pkg.put(name, data)


# ---- the macro project, written directly (MS-OVBA, MS-CFB) -------------------------------------------------
# Word compiles the sources when the document is opened: no Word is needed to build, and the same project
# serves Windows and Mac. The sources are plain ASCII: a project made on a PC with another code page would stop
# with "Compile error: Syntax error" otherwise.
VBA_MODULES = ('modDocHtml.bas', 'modDocWv2.bas', 'modDocLink.bas', 'clsDhEvents.cls')
VBA_DOCUMENT = 'ThisDocument.cls'
VBA_REFS = (
    ('VBA', '*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications'),
    ('Word', '*\\G{00020905-0000-0000-C000-000000000046}#8.7#0#C:\\Program Files\\Microsoft Office\\root\\Office16\\MSWORD.OLB#Microsoft Word 16.0 Object Library'),
    ('stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'),
    ('Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library'),
)


def ovba_compress(data):
    """The compression of a stream of a macro project (MS-OVBA 2.4.1)."""
    out = bytearray(b'\x01')
    for start in range(0, len(data), 4096):
        d = data[start:start + 4096]
        n = len(d)
        body = bytearray()
        pos = 0
        while pos < n:
            flag_at = len(body)
            body.append(0)
            flags = 0
            for bit in range(8):
                if pos >= n:
                    break
                best = 0
                at = -1
                if pos > 0:
                    bits = 4
                    while (1 << bits) < pos:
                        bits += 1
                    longest = min((0xFFFF >> bits) + 3, n - pos)
                    size = 3
                    while size <= longest:
                        k = d.rfind(d[pos:pos + size], 0, pos + size - 1)
                        if k < 0:
                            break
                        at = k
                        best = size
                        size += 1
                if best >= 3:
                    token = ((pos - at - 1) << (16 - bits)) | (best - 3)
                    body += struct.pack('<H', token)
                    flags |= 1 << bit
                    pos += best
                else:
                    body.append(d[pos])
                    pos += 1
            body[flag_at] = flags
        if len(body) > 4096:
            out += struct.pack('<H', 0x3FFF) + d.ljust(4096, b'\0')
        else:
            out += struct.pack('<H', 0xB000 | (len(body) - 1)) + body
    return bytes(out)


def ovba_decompress(data):
    """The other way round (used to check what ovba_compress wrote)."""
    if not data or data[0] != 1:
        raise ValueError('not a compressed stream of a macro project')
    out = bytearray()
    p = 1
    while p + 1 < len(data):
        head = struct.unpack_from('<H', data, p)[0]
        start = p
        p += 2
        end = min(len(data), start + (head & 0x0FFF) + 3)
        if not head & 0x8000:
            out += data[p:p + 4096]
            p += 4096
            continue
        buf = bytearray()
        while p < end:
            flags = data[p]
            p += 1
            for bit in range(8):
                if p >= end:
                    break
                if not flags & (1 << bit):
                    buf.append(data[p])
                    p += 1
                    continue
                token = struct.unpack_from('<H', data, p)[0]
                p += 2
                bits = 4
                while (1 << bits) < len(buf):
                    bits += 1
                size = (token & (0xFFFF >> bits)) + 3
                back = (token >> (16 - bits)) + 1
                for _ in range(size):
                    buf.append(buf[-back])
        out += buf
    return bytes(out)


def ovba_encrypt(data, project_id, seed):
    """MS-OVBA 2.4.3.2: the form of the three protection values of the PROJECT stream."""
    key = sum(project_id.encode('ascii')) & 0xFF
    out = [seed, seed ^ 2, seed ^ key]
    plain_before, enc_before, enc_before2 = key, seed ^ key, seed ^ 2
    body = bytes(0x51 + i * 7 for i in range((seed & 6) // 2)) + struct.pack('<I', len(data)) + data
    for b in body:
        e = b ^ ((enc_before2 + plain_before) & 0xFF)
        out.append(e)
        enc_before2, enc_before, plain_before = enc_before, e, b
    return ''.join(f'{b:02X}' for b in out)


def cfb_bytes(entries):
    """A compound file (MS-CFB, version 3) of the entries [(path, data)], data None for a storage; a storage
    stands before what is in it, path parts are joined with '/'."""
    FREE, END, FATSECT, NONE = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
    nodes = [{'name': 'Root Entry', 'kind': 5, 'data': None, 'kids': [], 'left': NONE, 'right': NONE, 'child': NONE, 'red': False}]
    by_path = {'': 0}
    for path, data in entries:
        parent, _, name = path.rpartition('/')
        if len(name) > 31 or parent not in by_path or path in by_path:
            raise ValueError('compound file: bad entry ' + path)
        by_path[path] = len(nodes)
        nodes[by_path[parent]]['kids'].append(len(nodes))
        nodes.append({'name': name, 'kind': 1 if data is None else 2, 'data': data, 'kids': [], 'left': NONE, 'right': NONE,
                      'child': NONE, 'red': False})

    def tree(ids, depth, deepest):
        # the names of one storage as a search tree; the lowest, incomplete level is red (a red-black tree)
        if not ids:
            return NONE
        mid = len(ids) // 2
        me = nodes[ids[mid]]
        me['left'] = tree(ids[:mid], depth + 1, deepest)
        me['right'] = tree(ids[mid + 1:], depth + 1, deepest)
        me['red'] = depth == deepest
        return ids[mid]

    for node in nodes:
        if node['kids']:
            # shorter names first, then by their capital letters
            ids = sorted(node['kids'], key=lambda i: (len(nodes[i]['name'].encode('utf-16-le')), nodes[i]['name'].upper().encode('utf-16-be')))
            count = len(ids)
            height = count.bit_length() - 1
            node['child'] = tree(ids, 0, height if count != (1 << (height + 1)) - 1 else -1)

    mini = bytearray()
    mini_fat = []
    big = []
    for node in nodes:
        data = node['data']
        if node['kind'] != 2:
            continue
        node['size'] = len(data)
        if not data:
            node['start'] = END
        elif len(data) < 4096:
            node['start'] = len(mini) // 64
            count = -(-len(data) // 64)
            mini_fat += [node['start'] + i + 1 for i in range(count - 1)] + [END]
            mini += data.ljust(count * 64, b'\0')
        else:
            big.append(node)
    n_dir = -(-len(nodes) // 4)
    n_mini_fat = -(-len(mini_fat) // 128)
    n_mini = -(-len(mini) // 512)
    n_big = sum(-(-n['size'] // 512) for n in big)
    n_fat = 1
    while n_fat * 128 < n_fat + n_dir + n_mini_fat + n_mini + n_big:
        n_fat += 1
    if n_fat > 109:
        raise ValueError('compound file: too large')
    fat = [FATSECT] * n_fat
    sectors = []

    def chain(data, count):
        first = len(fat)
        fat.extend([first + i + 1 for i in range(count - 1)] + [END])
        sectors.append(bytes(data).ljust(count * 512, b'\0'))
        return first

    dir_at = chain(b'', n_dir)                    # filled in below, once every start is known
    mini_fat_at = chain(b''.join(struct.pack('<I', v) for v in mini_fat).ljust(n_mini_fat * 512, b'\xff'), n_mini_fat) if n_mini_fat else END
    nodes[0]['start'] = chain(mini, n_mini) if n_mini else END
    nodes[0]['size'] = len(mini)
    for node in big:
        node['start'] = chain(node['data'], -(-node['size'] // 512))
    directory = bytearray()
    for node in nodes:
        name = node['name'].encode('utf-16-le')
        directory += name.ljust(64, b'\0') + struct.pack('<HBB', len(name) + 2, node['kind'], 0 if node['red'] else 1)
        directory += struct.pack('<III', node['left'], node['right'], node['child']) + bytes(16 + 4 + 8 + 8)
        directory += struct.pack('<IQ', node.get('start', 0), node.get('size', 0))
    while len(directory) % 512:
        directory += bytes(64) + struct.pack('<HBB', 0, 0, 0) + struct.pack('<III', NONE, NONE, NONE) + bytes(16 + 4 + 8 + 8 + 4 + 8)
    sectors[0] = bytes(directory)
    head = bytes.fromhex('D0CF11E0A1B11AE1') + bytes(16) + struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
    head += struct.pack('<IIIIIIIII', 0, n_fat, dir_at, 0, 4096, mini_fat_at, n_mini_fat, END, 0)
    head += b''.join(struct.pack('<I', i) for i in range(n_fat)) + b'\xff' * (4 * (109 - n_fat))
    fat += [FREE] * (n_fat * 128 - len(fat))
    return head + b''.join(struct.pack('<I', v) for v in fat) + b''.join(sectors)


def vba_source(path):
    if not path.is_file():
        raise UserError(T('noVba', str(path)))
    try:
        return path.read_bytes().decode('ascii').replace('\r\n', '\n').replace('\n', '\r\n')
    except UnicodeDecodeError as e:
        raise UserError(T('vbaAscii', str(path))) from e


def vba_project(seed, source_dir=None):
    """The macro project of a document with HTML blocks. seed: the same seed gives the same bytes."""
    source_dir = Path(source_dir) if source_dir else HOME / 'scripts' / 'vba'
    modules = []                                   # (name, kind, source): kind 0 module, 1 class, 3 the document
    modules.append(('ThisDocument', 3, 'Attribute VB_Name = "ThisDocument"\r\nAttribute VB_Base = "1Normal.ThisDocument"\r\n'
                    'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
                    'Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\n'
                    'Attribute VB_TemplateDerived = True\r\nAttribute VB_Customizable = True\r\n' + vba_source(source_dir / VBA_DOCUMENT)))
    for file in VBA_MODULES:
        path = source_dir / file
        code = vba_source(path)
        name = path.stem
        if path.suffix == '.bas':
            modules.append((name, 0, f'Attribute VB_Name = "{name}"\r\n' + code))
        else:
            modules.append((name, 1, f'Attribute VB_Name = "{name}"\r\nAttribute VB_Base = "0{{FCFB3D2A-A0FA-1068-A738-08002B3371B5}}"\r\n'
                            'Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n'
                            'Attribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n'
                            'Attribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = False\r\n' + code))

    def rec(kind, data=b''):
        return struct.pack('<HI', kind, len(data)) + data

    def wide(s):
        return s.encode('utf-16-le')

    d = rec(0x01, struct.pack('<I', 3)) + rec(0x02, struct.pack('<I', 0x0409)) + rec(0x14, struct.pack('<I', 0x0409))
    d += rec(0x03, struct.pack('<H', 1252)) + rec(0x04, b'Project') + rec(0x05) + rec(0x40) + rec(0x06) + rec(0x3D)
    d += rec(0x07, struct.pack('<I', 0)) + rec(0x08, struct.pack('<I', 0))
    d += struct.pack('<HIIH', 0x09, 4, 0x6532A1B4, 0x0C) + rec(0x0C) + rec(0x3C)
    for name, lib in VBA_REFS:
        n, l = name.encode('ascii'), lib.encode('ascii')
        d += rec(0x16, n) + rec(0x3E, wide(name)) + struct.pack('<HII', 0x0D, 4 + len(l) + 6, len(l)) + l + struct.pack('<IH', 0, 0)
    d += rec(0x0F, struct.pack('<H', len(modules))) + rec(0x13, struct.pack('<H', 0xFFFF))
    for name, kind, _source in modules:
        n = name.encode('ascii')
        d += rec(0x19, n) + rec(0x47, wide(name)) + rec(0x1A, n) + rec(0x32, wide(name)) + rec(0x1C) + rec(0x48)
        d += rec(0x31, struct.pack('<I', 0)) + rec(0x1E, struct.pack('<I', 0)) + rec(0x2C, struct.pack('<H', 0xFFFF))
        d += rec(0x21 if kind == 0 else 0x22) + (rec(0x28) if kind == 1 else b'') + rec(0x2B)
    d += struct.pack('<HI', 0x10, 0)

    project_id = '{' + str(uuid.UUID(sha1(('vba' + seed).encode('utf-8'))[:32])).upper() + '}'
    p = f'ID="{project_id}"\r\n'
    for name, kind, _source in modules:
        p += {0: f'Module={name}\r\n', 1: f'Class={name}\r\n', 3: f'Document={name}/&H00000000\r\n'}[kind]
    p += 'Name="Project"\r\nHelpContextID="0"\r\nVersionCompatible32="393222000"\r\n'
    p += f'CMG="{ovba_encrypt(bytes(4), project_id, 0x3A)}"\r\nDPB="{ovba_encrypt(bytes(1), project_id, 0x74)}"\r\n'
    p += f'GC="{ovba_encrypt(bytes([0xFF]), project_id, 0xAE)}"\r\n'
    p += '\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\n'
    p += ''.join(f'{name}=0, 0, 0, 0, C\r\n' for name, _kind, _source in modules)
    names = b''.join(name.encode('ascii') + b'\0' + wide(name) + b'\0\0' for name, _kind, _source in modules) + b'\0\0'

    entries = [('VBA', None), ('VBA/dir', ovba_compress(d)), ('VBA/_VBA_PROJECT', bytes([0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0]))]
    for name, _kind, source in modules:
        raw = source.encode('ascii')
        packed = ovba_compress(raw)
        if ovba_decompress(packed) != raw:
            raise ValueError('macro project: the source of ' + name + ' does not come back as it went in')
        entries.append(('VBA/' + name, packed))
    entries += [('PROJECT', p.encode('ascii')), ('PROJECTwm', names)]
    return cfb_bytes(entries)


# ---- building ------------------------------------------------------------------------------------------------
def length_pt(text, full):
    """'100%', '12cm', '4.5in', '300pt', '400px' as points (full = the width of the text)."""
    m = re.fullmatch(r'\s*([\d.]+)\s*(%|cm|mm|in|pt|px)?\s*', text or '')
    if not m:
        raise UserError('--width: ' + str(text))
    v, unit = float(m.group(1)), m.group(2) or 'pt'
    return {'%': full * v / 100, 'cm': v * 72 / 2.54, 'mm': v * 72 / 25.4, 'in': v * 72, 'pt': v, 'px': v * 0.75}[unit]


def bundle_to_page(b, n):
    p = Page()
    p.n, p.title, p.kind, p.hash, p.entry = n, b.title, b.kind, b.hash, b.entry
    p.files = [(f['rel'], f['data']) for f in b.files]
    return p


def description_of(b):
    if b.kind == 'url' or not b.files:
        return ''
    m = re.search(r'''<meta\s[^>]*name\s*=\s*["']description["'][^>]*>''', b.files[0]['data'].decode('utf-8', 'replace'), re.I)
    if m:
        c = re.search(r'''content\s*=\s*(?:"([^"]*)"|'([^']*)')''', m.group(0), re.I)
        if c:
            return re.sub(r'\s+', ' ', htmllib.unescape(c.group(1) or c.group(2) or '')).strip()[:300]
    return ''


def clear_author(pkg):
    """The names of people leave the document properties (for a file that is published)."""
    if 'docProps/core.xml' in pkg.parts:
        core = pkg.text('docProps/core.xml')
        core = re.sub(r'<dc:creator>.*?</dc:creator>', '<dc:creator></dc:creator>', core, flags=re.S)
        core = re.sub(r'<cp:lastModifiedBy>.*?</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>', core, flags=re.S)
        pkg.put('docProps/core.xml', core)
    if 'docProps/app.xml' in pkg.parts:
        app = pkg.text('docProps/app.xml')
        app = re.sub(r'<(Company|Manager)>.*?</\1>', r'<\1></\1>', app, flags=re.S)
        pkg.put('docProps/app.xml', app)


def list_blocks(path):
    pkg = Package.read(path)
    found = read_data_part(pkg)
    if not found or not found[3]:
        say(T('listNone'))
        return 0
    for p in found[3]:
        size = sum(len(d) for _r, d in p.files)
        say(T('block', p.n, p.title, p.cw, p.ch, p.mode, len(p.files), size_text(size)))
    return 0


def build(args):
    sources = list(args.pages)
    if args.doc:
        if not os.path.isfile(args.doc):
            raise UserError(T('noDoc', args.doc))
        pkg = Package.read(args.doc)
    else:
        pkg = new_package(args.title or '', LANG == 'ko')
    main = pkg.main()
    if main not in pkg.parts:
        raise UserError(T('badDoc', args.doc or ''))
    types = pkg.text('[Content_Types].xml')
    if CT_DOCX not in types and CT_DOCM not in types:
        raise UserError(T('badDoc', args.doc or ''))
    old = read_data_part(pkg)
    vba_name = next((os.path.normpath(os.path.join(os.path.dirname(main), t)).replace(os.sep, '/')
                     for _i, k, t in pkg.rels(main) if k == REL_VBA), None)
    if vba_name and not old:
        raise UserError(T('foreignMacros', args.doc))
    old_name, doc_id, options, pages = old if old else (None, '', '', [])
    by_n = {p.n: p for p in pages}

    out = args.out
    if not out:
        if args.doc:
            out = str(Path(args.doc).with_suffix('.docm'))
        else:
            first = sources[0]
            stem = 'html' if re.match(r'https?://', first, re.I) else (Path(first).stem if os.path.isfile(first) else Path(first).name)
            out = str(Path.cwd() / (stem + '.docm'))
    if not out.lower().endswith('.docm'):
        out += '.docm'

    bundles = []
    for src in sources:
        if not re.match(r'https?://', src, re.I) and not os.path.exists(src):
            raise UserError(T('noPage', src))
        bundles.append(read_bundle(src, args.whole_folder))

    xml = pkg.text(main)
    wp = w_prefix(xml)
    info = DocInfo(pkg, main)
    info.name = os.path.basename(out)
    browser = None if args.no_browser else chrome_path()
    notes = []
    if not browser and not args.no_browser:
        notes.append(T('noBrowser'))

    # 1. where each page goes and how large it is there
    plans = []
    next_n = max(by_n, default=0)
    used_n = set(int(x) for x in re.findall(r'title="' + AREA + r'(\d+)"', xml)) | set(by_n)
    if used_n:
        next_n = max(used_n)
    ats = list(args.at or [])
    for i, b in enumerate(bundles):
        plan = {'bundle': b, 'replace': None}
        if args.replace and i == 0:
            n = args.replace
            m = re.search(r'<wp:docPr\b[^>]*\btitle="' + AREA + str(n) + r'"[^>]*>', xml)
            if n not in by_n or not m:
                raise UserError(T('noBlock', n))
            k0 = xml.rfind('<wp:inline', 0, m.start())
            k1 = xml.find('</wp:inline>', m.end())
            ext = re.search(r'<wp:extent\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', xml[k0:k1])
            plan.update({'n': n, 'replace': (k0, k1), 'w_pt': int(ext.group(1)) / 12700 if ext else 451.0,
                         'page_h': 700.0, 'at': ''})
        else:
            next_n += 1
            at = ats[i] if i < len(ats) else ('' if i > 0 else 'end')
            start, _end, _keep, spans = find_place(xml, wp, at or 'end')
            full, page_h = place_width(xml, wp, spans, start)
            w_pt = min(length_pt(args.width, full), full) if args.width else full
            plan.update({'n': next_n, 'w_pt': w_pt, 'page_h': page_h, 'at': at})
        if args.fluid:
            plan['mode'] = 'fluid'
            plan['cw'] = max(120, int(round(plan['w_pt'] * 96 / 72)))
            plan['ch'] = args.height or 300
            plan['max_h'] = int((plan['page_h'] - 36) * 96 / 72)
        else:
            plan['mode'] = 'canvas'
            plan['cw'], plan['ch'] = args.size
            plan['max_h'] = plan['ch']
        plans.append(plan)

    # 2. the still pictures (the pages are looked at side by side)
    work = Path(tempfile.mkdtemp(prefix='dochtml-'))
    try:
        def look(plan):
            b = plan['bundle']
            state = None
            snap = info.snapshot(plan['n'], plan['mode'], state)
            if not browser:
                return {'png': None, 'bg': None, 'keys': None, 'err': '', 'h': plan['ch'], 'snap': snap}
            fluid = plan['mode'] == 'fluid' and not args.height
            r = look_at_page(browser, b, work, plan['n'], plan['cw'], plan['ch'], args.settle, snap, fluid, plan['max_h'])
            r['snap'] = snap
            return r
        with concurrent.futures.ThreadPoolExecutor(max_workers=max(1, min(4, len(plans)))) as pool:
            looks = list(pool.map(look, plans))
    finally:
        shutil.rmtree(work, ignore_errors=True)

    # 3. the pictures go into the text
    caption_sid = caption_style(pkg, main) if args.caption else None
    xml = pkg.text(main)
    doc_pr = max([int(x) for x in re.findall(r'<wp:docPr\b[^>]*\bid="(\d+)"', xml)] + [100])
    prev_end = None
    summary = []
    pkg.set_default('png', 'image/png')
    for i, (plan, seen) in enumerate(zip(plans, looks)):
        b, n = plan['bundle'], plan['n']
        page = bundle_to_page(b, n)
        page.mode = plan['mode']
        page.cw, page.ch = plan['cw'], seen['h'] if plan['mode'] == 'fluid' else plan['ch']
        page.bg = seen['bg'] or '#ffffff'
        keys = static_keys(b) if b.kind != 'url' else []
        for k in seen['keys'] or []:
            if k not in keys and (k in ('h', 's') or k[:2] in ('v|', 't|')):
                keys.append(k)
        page.uses = keys
        # the copy of the page in the document carries the values the document has now
        if b.kind != 'url':
            page.files = [(rel, seen['snap'] if rel.rsplit('/', 1)[-1] == 'word-snapshot.js' and not full else data)
                          for (rel, data), full in zip(page.files, [f['full'] for f in b.files])]
        png = seen['png']
        if png is None:
            if browser:
                notes.append(T('noShot', n))
            png = placeholder_png(page.cw, page.ch)
        if seen['err']:
            notes.append(T('pageErr', n, seen['err']))
        if b.missing:
            notes.append(T('missing', n, ', '.join(b.missing[:6])))
        if b.outside:
            notes.append(T('outside', n, ', '.join(os.path.basename(x) for x in b.outside[:6])))
        if b.remote:
            notes.append(T('remote', n, len(b.remote)))
        if b.non_ascii:
            notes.append(T('nonAscii', n, ', '.join(b.non_ascii[:6])))
        if b.bytes > 30 * 1048576:
            notes.append(T('tooBig', n, size_text(b.bytes)))
        w_pt = plan['w_pt']
        h_pt = w_pt * page.ch / page.cw
        if h_pt > plan['page_h'] - 36 and not plan['replace']:
            scale = (plan['page_h'] - 36) / h_pt
            w_pt, h_pt = w_pt * scale, h_pt * scale
        media = f'{os.path.dirname(main)}/media/dochtml{n}.png'
        rid = f'rIdDocHtml{n}'
        if plan['replace']:
            k0, k1 = plan['replace']
            piece = xml[k0:k1]
            cx, cy = int(round(w_pt * 12700)), int(round(h_pt * 12700))
            piece = re.sub(r'(<wp:extent\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+(")', rf'\g<1>{cx}\g<2>{cy}\g<3>', piece, count=1)
            piece = re.sub(r'(<a:ext\b[^>]*\bcx=")\d+("[^>]*\bcy=")\d+(")', rf'\g<1>{cx}\g<2>{cy}\g<3>', piece, count=1)
            m = re.search(r'r:embed="([^"]+)"', piece)
            target = next((t for r_, _k, t in pkg.rels(main) if m and r_ == m.group(1)), None)
            if target:
                media = os.path.normpath(os.path.join(os.path.dirname(main), target)).replace(os.sep, '/')
            xml = xml[:k0] + piece + xml[k1:]
            by_n[n] = page
        else:
            alt = args.alt if (args.alt and i == 0) else (b.title + (': ' + description_of(b) if description_of(b) else ''))
            start, end, keep, _spans = find_place(xml, wp, plan['at'] or 'end') if plan['at'] or prev_end is None else (prev_end, prev_end, '', None)
            caption = args.caption[i] if args.caption and i < len(args.caption) else ''
            label = args.caption_label or ('\uadf8\ub9bc' if LANG == 'ko' else 'Figure')
            number = len(re.findall(r'SEQ\s+' + re.escape(xml_text(label)) + r'\b', xml[:start])) + 1
            doc_pr += 1
            piece = block_xml(n, rid, doc_pr, w_pt, h_pt, alt, args.align, plan['mode'] == 'fluid', keep, caption, label, number, caption_sid)
            xml = xml[:start] + piece + xml[end:]
            prev_end = start + len(piece)
            pkg.drop_rel(main, rid)
            pkg.add_rel(main, rid, REL_IMAGE, f'media/dochtml{n}.png')
            by_n[n] = page
        pkg.put(media, png)
        summary.append((n, page, b))
    pkg.put(main, xml)

    # 4. the pages and the macros go into the file
    pages = [by_n[k] for k in sorted(by_n)]
    seed = sha1(('|'.join(f'{p.n}:{p.hash}:{p.cw}x{p.ch}' for p in pages)).encode('utf-8'))
    if not doc_id:
        doc_id = seed[:8]
    opts = [o for o in options.split(';') if o]
    if args.keep_pictures and 'pic=keep' not in opts:
        opts.append('pic=keep')
    item_id = '{' + str(uuid.UUID(sha1(('item' + seed).encode('utf-8'))[:32])).upper() + '}'
    put_data_part(pkg, main, old_name, data_part(doc_id, ';'.join(opts), pages), item_id)
    vba_part = vba_name or f'{os.path.dirname(main)}/vbaProject.bin'
    pkg.put(vba_part, vba_project(seed, args.vba_dir))
    if not vba_name:
        pkg.add_rel(main, 'rIdDocHtmlVba', REL_VBA, 'vbaProject.bin')
    pkg.set_default('bin', CT_VBA)
    pkg.set_type(vba_part, CT_VBA)
    pkg.set_type(main, CT_DOCM)
    put_ribbon(pkg, not args.no_ribbon)
    if args.no_author:
        clear_author(pkg)
    pkg.write(out)

    result = {'out': os.path.abspath(out), 'bytes': os.path.getsize(out), 'blocks': [], 'notes': notes}
    args.result_out = result['out']
    for n, page, b in summary:
        result['blocks'].append({'n': n, 'title': page.title, 'cw': page.cw, 'ch': page.ch, 'mode': page.mode,
                                 'files': len(page.files), 'bytes': b.bytes, 'uses': page.uses})
    if args.json:
        say(json.dumps(result, ensure_ascii=False))
    else:
        say(T('done', result['out']))
        for blk in result['blocks']:
            say(T('block', blk['n'], blk['title'], blk['cw'], blk['ch'], blk['mode'], blk['files'], size_text(blk['bytes'])))
        say(T('total', len(pages), size_text(result['bytes'])))
        for note in notes:
            say('  ! ' + note)
    return 0


def ribbon_xml():
    """The tab the document adds to the ribbon of Word (Windows and Mac): three buttons that run macros of the
    document. The labels are fixed text, not asked from the macros: the tab is complete before any code runs."""
    ko = LANG == 'ko'
    group = 'HTML \ube14\ub85d' if ko else 'HTML blocks'
    buttons = [
        ('dochtmlOpen', 'HyperlinkInsert', 'DocHtml_RibbonOpen',
         '\ube0c\ub77c\uc6b0\uc800\ub85c \uc5f4\uae30' if ko else 'Open in browser',
         '\uc120\ud0dd\ud55c \uadf8\ub9bc\uc758 \ud398\uc774\uc9c0(\uc5c6\uc73c\uba74 \uccab \ud398\uc774\uc9c0)\ub97c \ube0c\ub77c\uc6b0\uc800\ub85c \uc5fd\ub2c8\ub2e4. Mac \uc5d0\uc11c\ub294 \uc774\ub807\uac8c \ubd05\ub2c8\ub2e4.' if ko
         else 'Opens the page of the selected picture (or the first page) in the browser. This is how pages are seen on a Mac.'),
        ('dochtmlToggle', 'MacroPlay', 'DocHtml_RibbonToggle',
         '\uba48\ucda4 / \ub2e4\uc2dc' if ko else 'Pause / run',
         '\ud398\uc774\uc9c0\ub97c \uc7a0\uae50 \uba48\ucdb0 \uadf8\ub9bc\uc744 \uc62e\uae30\uac70\ub098 \ud06c\uae30\ub97c \ubc14\uafc9\ub2c8\ub2e4. \ub2e4\ub978 \uacf3\uc744 \ub204\ub974\uba74 \ub2e4\uc2dc \ub3d5\ub2c8\ub2e4 (Ctrl+Shift+H).' if ko
         else 'Pauses the pages so that their pictures can be moved or resized; a click elsewhere runs them again (Ctrl+Shift+H).'),
        ('dochtmlCheck', 'Help', 'DocHtml_RibbonCheck',
         '\uc810\uac80' if ko else 'Check',
         '\ud398\uc774\uc9c0\uac00 \ub728\uc9c0 \uc54a\uc744 \ub54c: \uc774 \ubb38\uc11c\uc640 \uc774 \ucef4\ud4e8\ud130\uc758 \uc0c1\ud0dc\ub97c \ubcf4\uc5ec \uc90d\ub2c8\ub2e4.' if ko
         else 'When a page does not come up: shows the state of this document on this computer.'),
    ]
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',
           '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"><ribbon><tabs>',
           f'<tab id="{UI_MARK}" label="HTML"><group id="dochtmlGroup" label="{xml_attr(group)}">']
    for bid, image, macro, label, tip in buttons:
        out.append(f'<button id="{bid}" label="{xml_attr(label)}" screentip="{xml_attr(label)}" supertip="{xml_attr(tip)}" '
                   f'imageMso="{image}" size="large" onAction="{macro}"/>')
    out.append('</group></tab></tabs></ribbon></customUI>')
    return ''.join(out)


def put_ribbon(pkg, wanted):
    """Adds the tab of the document to the ribbon (or takes it away again). A document that brings a ribbon of
    its own keeps it: nothing is added then."""
    ours = UI_PART in pkg.parts and UI_MARK in pkg.text(UI_PART)
    other = [r for r in pkg.rels('') if r[1] in (REL_UI, REL_UI14) and not (ours and (r[2] or '').lstrip('/') == UI_PART)]
    if not wanted:
        if ours:
            for rid, kind, target in pkg.rels(''):
                if kind == REL_UI and (target or '').lstrip('/') == UI_PART:
                    pkg.drop_rel('', rid)
            pkg.drop_part(UI_PART)
        return False
    if other or (UI_PART in pkg.parts and not ours):
        return False
    pkg.put(UI_PART, ribbon_xml())
    pkg.set_default('xml', 'application/xml')
    if not any(kind == REL_UI and (target or '').lstrip('/') == UI_PART for _, kind, target in pkg.rels('')):
        pkg.add_rel('', 'rIdDocHtmlUi', REL_UI, UI_PART)
    return True


def open_file(path):
    """Opens a file with the program the computer has for it (the document in Word)."""
    try:
        if sys.platform == 'win32':
            os.startfile(path)  # noqa: only on Windows
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', path])
        else:
            subprocess.Popen(['xdg-open', path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except OSError:
        pass


def size_arg(text):
    m = re.fullmatch(r'(\d{2,5})[xX*](\d{2,5})', text)
    if not m:
        raise argparse.ArgumentTypeError('WIDTHxHEIGHT, for example 960x540')
    return int(m.group(1)), int(m.group(2))


def main(argv=None):
    ap = argparse.ArgumentParser(prog='html2word', description='Puts live HTML pages into a Word document (.docm).')
    ap.add_argument('pages', nargs='*', help='an .html file, a folder with index.html, or an http(s) address; several are allowed')
    ap.add_argument('--doc', help='the Word document (.docx or .docm) the pages go into; without it a new document is made')
    ap.add_argument('-o', '--out', help='the document to write (.docm); default: next to --doc, or in the current folder')
    ap.add_argument('--at', action='append', help='where a page goes: end (default), start, "after:TEXT", "before:TEXT", '
                                                 '"replace:TEXT" (the paragraph with exactly that text), "bookmark:NAME"; '
                                                 'give it once per page')
    ap.add_argument('--size', type=size_arg, default=(960, 540), help='the size of the page in CSS px (default 960x540)')
    ap.add_argument('--fluid', action='store_true', help='lay the page out as wide as its place in the text (1 CSS px = 0.75 pt); '
                                                       'its height follows its content')
    ap.add_argument('--height', type=int, help='with --fluid: the height in CSS px (default: the height of the content)')
    ap.add_argument('--width', help='the width in the document: 100%% (default), 12cm, 4in, 300pt')
    ap.add_argument('--align', choices=('left', 'center', 'right'), default='center')
    ap.add_argument('--caption', action='append', help='a caption below the page (a real Word caption with a number); once per page')
    ap.add_argument('--caption-label', help='the label of the caption (default: Figure)')
    ap.add_argument('--alt', help='the alternative text of the picture (default: the title and description of the page)')
    ap.add_argument('--title', help='a heading for a new document')
    ap.add_argument('--replace', type=int, metavar='N', help='put the (first) page in the place of block N of --doc')
    ap.add_argument('--whole-folder', action='store_true', help='take every file of the folder of the page')
    ap.add_argument('--keep-pictures', action='store_true', help='Word does not renew the still pictures when the document is saved or printed')
    ap.add_argument('--no-author', action='store_true', help='clear the names of people in the document properties')
    ap.add_argument('--no-ribbon', action='store_true', help='do not add the tab "HTML" (Open in browser, Pause, Check) to the ribbon of the document')
    ap.add_argument('--no-browser', action='store_true', help='do not use Chrome or Edge for the still pictures')
    ap.add_argument('--settle', type=int, default=3000, help='how long a page may run before its picture is taken (ms, default 3000)')
    ap.add_argument('--open', action='store_true', help='open the result in Word when it is done')
    ap.add_argument('--list', action='store_true', help='list the HTML blocks of --doc')
    ap.add_argument('--lang', choices=('en', 'ko'), help='the language of the messages')
    ap.add_argument('--json', action='store_true', help='print the result as JSON')
    ap.add_argument('--vba-dir', help=argparse.SUPPRESS)
    ap.add_argument('--version', action='version', version='html2word ' + VERSION)
    args = ap.parse_args(argv)
    pick_lang(args.lang)
    try:
        if args.list:
            if not args.doc:
                ap.error('--list needs --doc')
            return list_blocks(args.doc)
        # a Word document among the pages (files dropped on html2word.cmd) is the document they go into
        if not args.doc:
            docs = [x for x in args.pages if x.lower().endswith(('.docx', '.docm')) and '://' not in x]
            if docs:
                args.doc = docs[0]
                args.pages = [x for x in args.pages if x not in docs]
        if not args.pages:
            ap.error('give at least one page')
        code = build(args)
        if code == 0 and args.open and getattr(args, 'result_out', None):
            open_file(args.result_out)
        return code
    except UserError as e:
        say(str(e))
        return 2


if __name__ == '__main__':
    sys.exit(main())

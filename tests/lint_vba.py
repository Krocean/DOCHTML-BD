#!/usr/bin/env python3
"""A look at the VBA of this repository without Word: what the compiler of VBA would refuse, as far as that can be
told from the text. Word compiles a module when its code first runs, and on a PC where nobody may read the VBA
project from outside (the default) an error then stops in the editor of Visual Basic with no one to see it.
So before Word ever opens a document these are checked:
  - Option Explicit in every module, and every name that is used is declared somewhere (or is a name of VBA / Word)
  - no name of a statement of VBA (Line, Input, Print, ...) is used for a variable, a parameter or a procedure
  - declarations come before the first procedure of a module
  - blocks close (If / For / Do / With / Select / procedures / #If)
  - no name is declared twice in a procedure, no label is jumped to that is not there
  - a line has at most 24 continuations and 1000 characters
Usage: python tests/lint_vba.py [folder with .bas/.cls]   (exit code 1 when something was found)
"""
import re
import sys
from pathlib import Path

HOME = Path(__file__).resolve().parent.parent

KEYWORDS = set('''
and as boolean byref byte byval call case const currency date decimal declare dim do double each else elseif empty
end enum erase error event exit explicit false for friend function get global gosub goto if imp implements in integer
is let lib like long longlong longptr loop lset me mod new next not nothing null object on option optional or
paramarray preserve private property ptrsafe public raiseevent redim rem resume return rset select set single static
step stop string sub then to true type typeof until variant wend while with withevents xor alias attribute base
compare binary text module open close input output append random access read write shared lock unlock line print
put seek name kill mkdir rmdir chdir chdrive defint deflng defstr defbool any eqv addressof debug assert
'''.split())

# names that begin a statement of VBA: as a name of one's own they compile in a declaration and fail where used
STATEMENT_WORDS = set('''
line input print write open close get put seek lock unlock width name kill reset load unload beep stop end error
date time mid rem call let set do loop for next if then else while wend with select case sub function property
type enum dim redim const static public private option on resume goto gosub return exit erase event raiseevent
declare implements lset rset mkdir rmdir chdir chdrive filecopy sendkeys appactivate randomize savesetting
deletesetting debug each to step as new not and or xor is like mod
'''.split())

BUILTINS = set('''
abs array asc ascb ascw atn cbool cbyte ccur cdate cdbl cdec chr chr$ chrb chrw chrw$ choose cint clng clnglng
clngptr command cos createobject csng cstr curdir cvar cverr date$ dateadd datediff datepart dateserial datevalue day
ddb dir doevents environ environ$ eof err exp fileattr filedatetime filelen filter fix format format$ formatnumber
freefile getattr getobject hex hex$ hour iif instr instrb instrrev int isarray isdate isempty iserror ismissing
isnull isnumeric isobject join lbound lcase lcase$ left left$ leftb len lenb loc lof log ltrim ltrim$ mid$ midb
minute month monthname msgbox now oct partition qbcolor replace rgb right right$ rightb rnd round rtrim rtrim$
second setattr sgn shell sin space space$ split sqr str str$ strcomp strconv string$ strptr strreverse switch tan
time$ timer timeserial timevalue trim trim$ typename ubound ucase ucase$ val varptr vartype weekday year objptr
inputbox callbyname unlock mid left right
vbcrlf vbcr vblf vbtab vbnullstring vbnullchar vbnewline vbbinarycompare vbtextcompare vbunicode vbfromunicode
vbuppercase vblowercase vbdirectory vbnormal vbhidden vbobjecterror vbok vbcancel vbyes vbno vbinformation
vbexclamation vbcritical vbquestion vbokonly vbyesno vbokcancel vbstring vbarray vbbyte vblong vbinteger vbdouble
vbboolean vbvariant vbobject vbempty vbnull vbsingle vbdate vberror vbkeyescape vbdefaultbutton2 vbback vbformfeed
vbverticaltab vbsystemmodal vbmsgboxsetforeground vbhide vbnormalfocus vbminimizednofocus vbmethod vbget vblet vbset
collection dictionary errobject vba
'''.split())

# what Word puts in every module (the members of Global and the names of its libraries)
HOST = set('''
application thisdocument activedocument activewindow selection documents windows options word office stdole
normaltemplate customxmlpart customxmlnode customxmlnodes customxmlparts document range inlineshape inlineshapes
shape table cell row bookmark contentcontrol contentcontrols window pane view paragraph style field variable
undorecord templates tasks system statusbar screenupdating
'''.split())

TOKEN = re.compile(r'"(?:[^"]|"")*"|#[A-Za-z]+|&H[0-9A-Fa-f]+&?|\d+(?:\.\d+)?(?:[eE][-+]?\d+)?[#&!@%^]?|[A-Za-z_][A-Za-z0-9_]*[$%&!#@^]?|:=|<>|<=|>=|.')
PROC = re.compile(r'^(?:(public|private|friend)\s+)?(?:static\s+)?(sub|function|property\s+(?:get|let|set))\s+([A-Za-z_][A-Za-z0-9_]*)', re.I)
ENDPROC = re.compile(r'^end\s+(sub|function|property)\b', re.I)
DECLARE = re.compile(r'^(?:(public|private)\s+)?declare\s+(?:ptrsafe\s+)?(?:sub|function)\s+([A-Za-z_][A-Za-z0-9_]*)', re.I)


def logical_lines(text):
    """(first physical line number, text without its comment, continuations joined)"""
    out = []
    buf, start, parts = '', 0, 0
    for no, raw in enumerate(text.replace('\r\n', '\n').split('\n'), 1):
        line = strip_comment(raw)
        if not buf:
            start, parts = no, 0
        if line.rstrip().endswith(' _') or line.rstrip() == '_':
            buf += line.rstrip()[:-1] + ' '
            parts += 1
            continue
        buf += line
        out.append((start, buf, parts, max(len(raw), 0)))
        buf = ''
    if buf:
        out.append((start, buf, parts, 0))
    return out


def strip_comment(line):
    in_str = False
    i = 0
    while i < len(line):
        ch = line[i]
        if ch == '"':
            in_str = not in_str
        elif ch == "'" and not in_str:
            return line[:i]
        elif not in_str and line[i:i + 4].lower() == 'rem ' and (i == 0 or line[:i].strip() == '' or line[:i].rstrip().endswith(':')):
            return line[:i]
        i += 1
    return line


def tokens(code):
    return [t for t in TOKEN.findall(code) if not t.isspace()]


def split_statements(code):
    """the statements of a logical line (split at ':' outside strings and brackets); a label at the start is kept apart"""
    out, depth, cur, in_str = [], 0, '', False
    for ch in code:
        if ch == '"':
            in_str = not in_str
        if not in_str:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == ':' and depth == 0:
                out.append(cur)
                cur = ''
                continue
        cur += ch
    out.append(cur)
    # ':=' was split: join again
    joined = []
    for part in out:
        if joined and part.startswith('='):
            joined[-1] += ':' + part
        else:
            joined.append(part)
    return joined


def bare(name):
    return name.rstrip('$%&!#@^').lower()


def declared_names(decl):
    """names of 'a As T, b(1 To 3) As U, c' """
    names, depth, cur = [], 0, ''
    for ch in decl + ',':
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        if ch == ',' and depth == 0:
            m = re.match(r'\s*(?:withevents\s+)?(?:optional\s+)?(?:byval\s+|byref\s+)?(?:paramarray\s+)?([A-Za-z_][A-Za-z0-9_]*[$%&!#@^]?)', cur, re.I)
            if m:
                names.append(m.group(1))
            cur = ''
        else:
            cur += ch
    return names


class Module:
    def __init__(self, path):
        self.path = path
        self.name = path.stem
        self.is_class = path.suffix.lower() == '.cls'
        self.lines = logical_lines(path.read_text(encoding='ascii', errors='replace'))
        self.public = set()      # seen from other modules
        self.private = set()     # seen in this module
        self.types = set()
        self.members = set()     # members of types (never checked: they come after a dot)
        self.procs = []          # (name, first index, last index)
        self.option_explicit = False
        self.problems = []

    def problem(self, no, text):
        self.problems.append((no, text))

    def scan(self):
        in_proc = None
        in_type = False
        first_proc = None
        cond = 0
        for idx, (no, code, parts, rawlen) in enumerate(self.lines):
            s = code.strip()
            low = s.lower()
            if parts > 24:
                self.problem(no, f'{parts} line continuations (VBA takes 24)')
            if not s:
                continue
            if low.startswith('#if'):
                cond += 1
                continue
            if low.startswith('#end if'):
                cond -= 1
                if cond < 0:
                    self.problem(no, '#End If without #If')
                continue
            if low.startswith('#else'):
                continue
            if low.startswith('attribute '):
                continue
            if in_proc is None:
                m = PROC.match(s)
                if m:
                    scope, kind, name = (m.group(1) or 'public').lower(), m.group(2).lower(), m.group(3)
                    (self.private if scope == 'private' or self.is_class else self.public).add(name.lower())
                    self.private.add(name.lower())
                    in_proc = [name, idx, None, kind.split()[0]]
                    if first_proc is None:
                        first_proc = no
                    if bare(name) in STATEMENT_WORDS:
                        self.problem(no, f'"{name}" is a word of VBA and cannot name a procedure')
                    continue
                if first_proc is not None:
                    self.problem(no, f'only comments may stand between procedures (a declaration after the first procedure, line {first_proc}): {s[:60]}')
                    continue
                if low.startswith('option explicit'):
                    self.option_explicit = True
                    continue
                if low.startswith('option '):
                    continue
                if in_type:
                    if re.match(r'^end\s+(type|enum)\b', low):
                        in_type = False
                    else:
                        m = re.match(r'([A-Za-z_][A-Za-z0-9_]*)', s)
                        if m:
                            self.members.add(m.group(1).lower())
                            if in_type == 'enum':
                                self.private.add(m.group(1).lower())
                    continue
                m = re.match(r'^(?:(public|private)\s+)?(type|enum)\s+([A-Za-z_][A-Za-z0-9_]*)', s, re.I)
                if m:
                    in_type = m.group(2).lower()
                    self.types.add(m.group(3).lower())
                    continue
                m = DECLARE.match(s)
                if m:
                    (self.public if (m.group(1) or 'public').lower() == 'public' and not self.is_class else self.private).add(m.group(2).lower())
                    self.private.add(m.group(2).lower())
                    continue
                m = re.match(r'^(public|private|global|dim)\s+(const\s+)?(.*)$', s, re.I)
                if m:
                    scope = m.group(1).lower()
                    names = []
                    if m.group(2):
                        names = [x for x in re.findall(r'(?:^|,)\s*([A-Za-z_][A-Za-z0-9_]*[$%&!#@^]?)\s*(?:As\s+\w+\s*)?=', m.group(3), re.I)]
                    else:
                        names = declared_names(m.group(3))
                    for n in names:
                        if bare(n) in STATEMENT_WORDS:
                            self.problem(no, f'"{n}" is a word of VBA and cannot name a variable')
                        self.private.add(bare(n))
                        if scope in ('public', 'global') and not self.is_class:
                            self.public.add(bare(n))
                    continue
                m = re.match(r'^const\s+(.*)$', s, re.I)
                if m:
                    for n in re.findall(r'(?:^|,)\s*([A-Za-z_][A-Za-z0-9_]*)\s*(?:As\s+\w+\s*)?=', m.group(1), re.I):
                        self.private.add(n.lower())
                    continue
                if low.startswith('implements ') or low.startswith('version ') or low in ('begin', 'end') or low.startswith('multiuse'):
                    continue
                self.problem(no, f'not understood outside a procedure: {s[:60]}')
            else:
                m = ENDPROC.match(s)
                if m:
                    want = in_proc[3]
                    if m.group(1).lower() != want:
                        self.problem(no, f'End {m.group(1)} closes a {want} ({in_proc[0]})')
                    in_proc[2] = idx
                    self.procs.append(tuple(in_proc[:3]))
                    in_proc = None
                    continue
                if PROC.match(s) and not low.startswith('property') and re.match(r'^(public|private|friend|static)?\s*(sub|function)\s', low):
                    self.problem(no, f'a procedure begins inside {in_proc[0]} (End Sub / End Function missing?)')
        if in_proc is not None:
            self.problem(self.lines[in_proc[1]][0], f'{in_proc[0]} is never closed')
        if cond != 0:
            self.problem(0, '#If without #End If')
        if not self.option_explicit:
            self.problem(1, 'Option Explicit is missing')


BLOCK_OPEN = [
    (re.compile(r'^if\b.*\bthen$', re.I), 'if'),
    (re.compile(r'^for\b', re.I), 'for'),
    (re.compile(r'^do\b', re.I), 'do'),
    (re.compile(r'^while\b', re.I), 'while'),
    (re.compile(r'^with\b', re.I), 'with'),
    (re.compile(r'^select\s+case\b', re.I), 'select'),
]
BLOCK_CLOSE = [
    (re.compile(r'^end\s+if\b', re.I), 'if'),
    (re.compile(r'^next\b', re.I), 'for'),
    (re.compile(r'^loop\b', re.I), 'do'),
    (re.compile(r'^wend\b', re.I), 'while'),
    (re.compile(r'^end\s+with\b', re.I), 'with'),
    (re.compile(r'^end\s+select\b', re.I), 'select'),
]


def check_proc(mod, name, first, last, known_global):
    head_no, head, _, _ = mod.lines[first]
    locals_ = {}
    labels, jumps = set(), []

    def declare(n, no):
        b = bare(n)
        if b in STATEMENT_WORDS:
            mod.problem(no, f'"{n}" is a word of VBA and cannot name a variable (in {name})')
        if b in locals_:
            mod.problem(no, f'"{n}" is declared twice in {name}')
        locals_[b] = no

    m = re.search(r'\((.*)\)', head)
    if m:
        for n in declared_names(m.group(1)):
            declare(n, head_no)
    locals_[name.lower()] = head_no
    # first pass: declarations and labels (a name may be used above its Dim only by mistake, but labels are jumped to forward)
    body = []
    for idx in range(first + 1, last):
        no, code, _, _ = mod.lines[idx]
        s = code.strip()
        if not s or s.startswith('#'):
            continue
        m = re.match(r'^([A-Za-z_][A-Za-z0-9_]*):(?!=)\s*(.*)$', s)
        if m and m.group(1).lower() not in ('else',):
            labels.add(m.group(1).lower())
            s = m.group(2)
            if not s:
                continue
        for st in split_statements(s):
            st = st.strip()
            if st:
                body.append((no, st))
    stack = []
    for no, st in body:
        low = st.lower()
        m = re.match(r'^(dim|static|const)\s+(.*)$', st, re.I)
        if m:
            if m.group(1).lower() == 'const':
                for n in re.findall(r'(?:^|,)\s*([A-Za-z_][A-Za-z0-9_]*)\s*(?:As\s+\w+\s*)?=', m.group(2), re.I):
                    declare(n, no)
            else:
                for n in declared_names(m.group(2)):
                    declare(n, no)
        m = re.match(r'^redim\s+(?:preserve\s+)?(.*)$', st, re.I)
        if m:
            for n in declared_names(m.group(1)):
                if bare(n) not in locals_ and bare(n) not in mod.private:
                    locals_[bare(n)] = no
        for m in re.finditer(r'\b(?:goto|gosub)\s+([A-Za-z_][A-Za-z0-9_]*)', st, re.I):
            jumps.append((no, m.group(1).lower()))
        m = re.match(r'^resume\s+([A-Za-z_][A-Za-z0-9_]*)$', st, re.I)
        if m and m.group(1).lower() != 'next':
            jumps.append((no, m.group(1).lower()))
        # blocks
        one_line_if = re.match(r'^if\b.*\bthen\b\s*\S', st, re.I) is not None
        if not one_line_if:
            done = False
            for rx, kind in BLOCK_CLOSE:
                if rx.match(st):
                    if not stack or stack[-1][0] != kind:
                        mod.problem(no, f'"{st[:30]}" closes nothing that is open in {name}' + (f' (open: {stack[-1][0]} of line {stack[-1][1]})' if stack else ''))
                    else:
                        stack.pop()
                    done = True
                    break
            if not done:
                for rx, kind in BLOCK_OPEN:
                    if rx.match(st):
                        stack.append((kind, no))
                        break
    for kind, no in stack:
        mod.problem(no, f'{kind} block is never closed in {name}')
    for no, lab in jumps:
        if lab not in labels and lab != '0':
            mod.problem(no, f'label "{lab}" is not in {name}')
    # second pass: every name that is used is known
    for no, st in body:
        toks = tokens(st)
        prev = ''
        skip_type = False
        for i, t in enumerate(toks):
            if t.startswith('"') or t.startswith('#') or not re.match(r'^[A-Za-z_]', t):
                prev = t
                skip_type = False
                continue
            b = bare(t)
            nxt = toks[i + 1] if i + 1 < len(toks) else ''
            if prev in ('.', '!'):
                prev = t
                continue
            if skip_type:           # the name of a type after As / New
                skip_type = False
                prev = t
                continue
            if b in ('as', 'new'):
                skip_type = True
                prev = t
                continue
            if nxt == ':=':
                prev = t
                continue
            if b in KEYWORDS or b in BUILTINS or b in HOST or b in locals_ or b in mod.private or b in known_global or b in labels or b in mod.types:
                prev = t
                continue
            if re.match(r'^(wd|mso|vb)[A-Z]', t):
                mod.problem(no, f'"{t}": a named constant (a Mac and a late bound call do not know it: write the number) in {name}')
            else:
                mod.problem(no, f'"{t}" is not declared (in {name})')
            prev = t


def lint(folder):
    mods = [Module(p) for p in sorted(folder.glob('*.bas')) + sorted(folder.glob('*.cls'))]
    known = set()
    for m in mods:
        m.scan()
        known |= m.public
        known.add(m.name.lower())
        known |= {t for t in m.types}
    found = 0
    for m in mods:
        for name, first, last in m.procs:
            check_proc(m, name, first, last, known)
        for no, code, parts, rawlen in m.lines:
            if len(code) > 1000:
                m.problem(no, 'more than 1000 characters')
        seen = set()
        for no, text in sorted(m.problems):
            if (no, text) in seen:
                continue
            seen.add((no, text))
            print(f'{m.path.name}:{no}: {text}')
            found += 1
    print(f'{len(mods)} module(s), {sum(len(m.procs) for m in mods)} procedure(s), {found} finding(s)')
    return found


if __name__ == '__main__':
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else HOME / 'scripts' / 'vba'
    sys.exit(1 if lint(target) else 0)

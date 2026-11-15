#!/usr/bin/env python3
"""Verificare independenta a iesirii: simuleaza rezolvarea numelor ca la compilarea VBA.
Pentru fiecare procedura din fiecare modul/formular, fiecare identificator "liber" (nu dupa punct,
nu local, nu parametru) trebuie sa fie declarat: in acelasi modul, public in alt modul standard,
sau sa fie un nume cunoscut VBA/Excel/MSForms (lista alba = identificatorii folositi deja liber
in codul original, care compila)."""
import re, sys, os, glob, collections
sys.path.insert(0, os.path.dirname(__file__))

OUT = sys.argv[1]; ORIG = sys.argv[2]

def split_code(line):
    parts = []; i = 0; buf = ''
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if buf: parts.append((True, buf)); buf = ''
            j = i + 1
            while j < len(line):
                if line[j] == '"':
                    if j + 1 < len(line) and line[j + 1] == '"': j += 2; continue
                    break
                j += 1
            parts.append((False, line[i:j + 1])); i = j + 1; continue
        if ch == "'":
            if buf: parts.append((True, buf)); buf = ''
            parts.append((False, line[i:])); break
        buf += ch; i += 1
    if buf: parts.append((True, buf))
    return parts
def code(l): return ' '.join(t for c, t in split_code(l) if c)

HDR = re.compile(r'^\s*(Private |Public |Friend )?(Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)', re.I)

def parse(path):
    L = [code(x) for x in open(path, encoding='latin-1').read().replace('\r\n', '\n').split('\n')]
    procs = []; cur = None; modlevel = []
    for i, l in enumerate(L):
        m = HDR.match(l)
        if m and cur is None: cur = [m.group(4), i, (m.group(1) or '').strip().lower() or 'public']
        if cur is None: modlevel.append(l)
        if cur and re.match(r'^\s*End (Sub|Function|Property)\b', l):
            procs.append((cur[0], cur[1], i, cur[2])); cur = None
    decls = {}
    for l in modlevel:
        m = re.match(r'^\s*(Public|Private|Dim|Global)\s+(?:Const\s+|WithEvents\s+|Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+)?(\w+)', l)
        if m: decls[m.group(2).lower()] = 'private' if m.group(1) in ('Private', 'Dim') else 'public'
    for n, a, b, vis in procs: decls[n.lower()] = vis
    return L, procs, decls

def locals_(L, a, b):
    e = a
    while L[e].rstrip().endswith(' _'): e += 1
    sig = ' '.join(L[a:e + 1]); sig = sig[sig.find('('):] if '(' in sig else ''
    loc = set(x.lower() for x in re.findall(r'(\w+)(?:\(\))?\s+As\b', sig))
    body = '\n'.join(L[a:b + 1])
    for d in re.findall(r'^\s*(?:Dim|Static|Const)\s+(.+)$', body, re.M):
        for part in re.split(r',(?![^(]*\))', d):
            mm = re.match(r'\s*(\w+)', part)
            if mm: loc.add(mm.group(1).lower())
    for lab in re.findall(r'^\s*(\w+):\s*$', body, re.M): loc.add(lab.lower())
    for lab in re.findall(r'^\s*(\w+):\s', body, re.M): loc.add(lab.lower())
    return loc, e

KW = set('''and as boolean byref byte byval call case const currency date dim do double each else elseif end
enum erase error exit explicit false for friend function get global gosub goto if implements in integer is let lib like
long longptr loop me mod new next not nothing null object on option optional or paramarray preserve private property
public raiseevent redim rem resume return select set single static step stop string sub then to true type typeof until
variant wend while with withevents xor empty debug print declare ptrsafe alias base compare text binary module
open close input output append line write get put lock unlock seek len vba7 win64 shared access random read'''.split())

files = {os.path.basename(p): p for p in glob.glob(os.path.join(OUT, '*.bas'))}
files['frmProprietari'] = os.path.join(OUT, 'frmProprietari_cod.txt')
for extra in ['Module1.bas', 'ThisWorkbook.cls', 'Sheet1.cls']:
    files[extra] = os.path.join(os.path.dirname(ORIG), extra)
P = {k: parse(v) for k, v in files.items()}
# lista alba: identificatori liberi in sursa originala care NU sunt declarati in ea (=> din biblioteci)
oL, oprocs, odecl = parse(ORIG)
white = set()
for n, a, b, v in oprocs:
    loc, e = locals_(oL, a, b)
    for t in re.findall(r'(?<![.\w])\b([A-Za-z_]\w*)\b', '\n'.join(oL[a:b + 1])):
        tl = t.lower()
        if tl not in loc and tl not in odecl and tl not in KW: white.add(tl)
for k in ['Module1.bas']:
    L, pr, d = P[k]
    for n, a, b, v in pr:
        loc, e = locals_(L, a, b)
        for t in re.findall(r'(?<![.\w])\b([A-Za-z_]\w*)\b', '\n'.join(L[a:b + 1])):
            if t.lower() not in d and t.lower() not in loc: white.add(t.lower())
white |= {k.replace('.bas', '').lower() for k in files} | {'frmproprietari'}
std_public = set()
for k, (L, pr, d) in P.items():
    if k.endswith('.bas'):
        std_public |= {n for n, vis in d.items() if vis == 'public'}

errors = collections.Counter(); samples = collections.defaultdict(list)
for k, (L, pr, d) in P.items():
    if k in ('ThisWorkbook.cls', 'Sheet1.cls', 'Module1.bas'): continue
    for n, a, b, v in pr:
        loc, e = locals_(L, a, b)
        for i in range(e + 1, b):
            for t in re.findall(r'(?<![.\w])\b([A-Za-z_]\w*)\b', L[i]):
                tl = t.lower()
                if tl in KW and not (tl == 'me' and k != 'frmProprietari'): continue
                if tl in loc or tl in d or tl in std_public: continue
                if tl in white: continue
                errors[(k, tl)] += 1
                if len(samples[(k, tl)]) < 2: samples[(k, tl)].append(f'{n}: {L[i].strip()[:100]}')
# nume publice duplicate intre module standard
cnt = collections.Counter()
for k, (L, pr, d) in P.items():
    if k.endswith('.bas'):
        for n, vis in d.items():
            if vis == 'public': cnt[n] += 1
dup = [n for n, c in cnt.items() if c > 1]
# fiecare procedura din original exista exact o data
allp = collections.Counter()
for k, (L, pr, d) in P.items():
    if k in ('ThisWorkbook.cls', 'Sheet1.cls', 'Module1.bas'): continue
    for n, a, b, v in pr: allp[n.lower()] += 1
missing = [n for n, a, b, v in oprocs if allp[n.lower()] == 0 and allp['do_' + n.lower()] == 0]
print('nume nerezolvate:', len(errors))
for (k, t), c in sorted(errors.items()):
    print(f'  {k}: {t} x{c}  -> {samples[(k, t)]}')
print('publice duplicate:', dup)
print('proceduri lipsa:', missing)
print('proceduri original/total:', len(oprocs), sum(allp.values()))

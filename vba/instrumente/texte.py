#!/usr/bin/env python3
"""Muta textele lungi din cod in foaia comuna TEXTE (in add-in).
 Regula B: blocuri de linii consecutive  t = "..." & vbCrLf / t = t & "..." & vbCrLf
           (doar literali si constante vbCrLf/vbLf/vbCr/vbTab/vbNewLine) -> t = TextC("CHEIE")
 Regula A: orice literal ramas de cel putin MINLEN caractere -> TextC("CHEIE")
Rezultatul e identic la executie: foaia contine exact sirul care era in cod.
Iesire: fisierele modificate + texte.txt (CHEIE<TAB>PROCEDURA<TAB>TEXT_CU_ESCAPE)."""
import re, sys, os, glob, collections

SRC, OUT = sys.argv[1], sys.argv[2]
MINLEN = int(sys.argv[3]) if len(sys.argv) > 3 else 80
BLOCKMIN = 80
os.makedirs(OUT, exist_ok=True)

CONSTS = {'vbCrLf': '\r\n', 'vbNewLine': '\r\n', 'vbLf': '\n', 'vbCr': '\r', 'vbTab': '\t'}
LIT = r'"(?:[^"]|"")*"'
ATOM = r'(?:' + LIT + r'|' + '|'.join(CONSTS) + r')'
STATIC = r'(' + ATOM + r'(?:\s*&\s*' + ATOM + r')*)'
HDR = re.compile(r'^\s*(Private |Public |Friend )?(Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)', re.I)

def eval_static(expr):
    out = ''
    for m in re.finditer(LIT + '|' + '|'.join(CONSTS), expr):
        t = m.group(0)
        out += t[1:-1].replace('""', '"') if t.startswith('"') else CONSTS[t]
    return out

def esc(s):
    return s.replace('\\', '\\\\').replace('\r', '\\r').replace('\n', '\\n').replace('\t', '\\t')

texts = collections.OrderedDict()   # key -> (proc, text)
bytext = {}
counters = collections.Counter()

def key_for(proc, text):
    if text in bytext: return bytext[text]          # acelasi text -> aceeasi cheie
    counters[proc] += 1
    k = f'{proc}_{counters[proc]:03d}'
    texts[k] = (proc, text); bytext[text] = k
    return k

def code_split(line):
    """(code_part, comment_part) respectand ghilimelele"""
    q = False
    for i, ch in enumerate(line):
        if ch == '"': q = not q
        elif ch == "'" and not q: return line[:i], line[i:]
    return line, ''

files = sorted(glob.glob(os.path.join(SRC, 'mod*.bas'))) + [os.path.join(SRC, 'frmProprietari_cod.txt')]
files = [f for f in files if not os.path.basename(f).lower().startswith('modinstalare')]
stats = collections.Counter()
for f in files:
    L = open(f, encoding='latin-1', newline='').read().split('\r\n')
    out = []; proc = None; i = 0
    while i < len(L):
        l = L[i]
        m = HDR.match(code_split(l)[0])
        if m: proc = m.group(4)
        if re.match(r'^\s*End (Sub|Function|Property)\b', l): out.append(l); proc = None; i += 1; continue
        code, com = code_split(l)
        if proc is None or HDR.match(code) or re.match(r'^\s*(Const|Case)\b', code) or code.rstrip().endswith(' _') \
           or (i > 0 and code_split(L[i - 1])[0].rstrip().endswith(' _')):
            out.append(l); i += 1; continue
        # ---- regula B
        mB = re.match(r'^(\s*)(\w+) = (?:(\2) & )?' + STATIC + r'\s*$', code)
        if mB and not com.strip():
            ind, var, selfref = mB.group(1), mB.group(2), mB.group(3)
            j = i + 1; txt = eval_static(mB.group(4))
            while j < len(L):
                c2, cm2 = code_split(L[j])
                m2 = re.match(r'^\s*' + var + r' = ' + var + r' & ' + STATIC + r'\s*$', c2)
                if not m2 or cm2.strip(): break
                txt += eval_static(m2.group(1)); j += 1
            if j - i >= 2 and len(txt) >= BLOCKMIN:
                k = key_for(proc, txt)
                out.append(f'{ind}{var} = ' + (f'{var} & ' if selfref else '') + f'TextC("{k}")')
                stats['blocuri'] += 1; stats['linii_blocuri'] += j - i
                i = j; continue
        # ---- regula A
        def repl(mm):
            s = mm.group(0)[1:-1].replace('""', '"')
            if len(s) < MINLEN: return mm.group(0)
            stats['literali'] += 1
            return f'TextC("{key_for(proc, s)}")'
        new = re.sub(LIT, repl, code)
        out.append(new + com); i += 1
    open(os.path.join(OUT, os.path.basename(f)), 'w', encoding='latin-1', newline='').write('\r\n'.join(out))

with open(os.path.join(OUT, 'texte.txt'), 'w', encoding='latin-1', newline='') as fo:
    for k, (p, t) in texts.items():
        assert '\t' not in k and '\t' not in p
        fo.write(f'{k}\t{p}\t{esc(t)}\r\n')
print(dict(stats), 'texte:', len(texts), 'caractere:', sum(len(t) for p, t in texts.values()))
for f in files:
    a = os.path.getsize(f); b = os.path.getsize(os.path.join(OUT, os.path.basename(f)))
    print(f'  {os.path.basename(f):26} {a:7} -> {b:7}')

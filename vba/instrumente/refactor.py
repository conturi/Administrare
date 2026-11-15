#!/usr/bin/env python3
"""Imparte frmProprietari in formular (UI + evenimente) si module standard.

Reguli:
  * variabilele de date (non-UI) ale formularului devin Public intr-un modul (modStare)
  * constantele si Declare-urile devin Public in modUtil
  * o procedura se muta daca nu e handler de eveniment, nu atinge variabile UI
    (controale / WithEvents / Object), nu foloseste membri nativi ai formularului
    fara "Me." si apeleaza doar proceduri care se muta si ele
  * "Me" din procedurile mutate devine "frmProprietari" (instanta implicita folosita de ShowForm)
"""
import re, sys, json, collections, os

SRC = sys.argv[1]
OUT = sys.argv[2]
os.makedirs(OUT, exist_ok=True)
raw = open(SRC, encoding='latin-1').read().replace('\r\n', '\n')
L = raw.split('\n')
if L and L[-1] == '':
    L.pop()

def split_code(line):
    """returneaza lista de (is_code, text) - separa string-uri si comentarii"""
    parts = []; i = 0; buf = ''
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if buf: parts.append((True, buf)); buf = ''
            j = i + 1
            while j < len(line):
                if line[j] == '"':
                    if j + 1 < len(line) and line[j + 1] == '"':
                        j += 2; continue
                    break
                j += 1
            parts.append((False, line[i:j + 1])); i = j + 1; continue
        if ch == "'" or (line[i:i + 4].lower() == 'rem ' and not buf.strip()):
            if buf: parts.append((True, buf)); buf = ''
            parts.append((False, line[i:])); break
        buf += ch; i += 1
    if buf: parts.append((True, buf))
    return parts

def code_only(line):
    return ' '.join(t for c, t in split_code(line) if c)

C = [code_only(l) for l in L]

# ---- proceduri
procs = collections.OrderedDict()
cur = None
hdr = re.compile(r'^\s*(Private |Public |Friend )?(Static )?(Sub|Function|Property (?:Get|Let|Set)) (\w+)', re.I)
for i, l in enumerate(C):
    m = hdr.match(l)
    if m and cur is None:
        cur = (m.group(4), i)
    if cur and re.match(r'^\s*End (Sub|Function|Property)\b', l):
        procs[cur[0]] = [cur[1], i]; cur = None
first = min(a for a, b in procs.values())
# atasam comentariile dintre proceduri la procedura urmatoare
names = list(procs)
prev_end = first - 1
starts = {}
for n in names:
    a, b = procs[n]
    s = a
    while s - 1 > prev_end and (C[s - 1].strip() == '') and L[s - 1].strip() != '':
        s -= 1
    # include comentariile + randurile goale imediat anterioare
    k = a
    while k - 1 > prev_end and (L[k - 1].strip() == '' or L[k - 1].lstrip().startswith("'")):
        k -= 1
    starts[n] = k
    prev_end = b

# ---- declaratii
attr = [l for l in L[:first] if l.startswith('Attribute ')]
decl = [(i, L[i]) for i in range(first) if not L[i].startswith('Attribute ')]
declare_block = []; consts = []; vars_ = []; other = []
in_if = False
for i, l in decl:
    s = l.strip()
    if s.startswith('#If') or in_if:
        declare_block.append(l); in_if = not s.startswith('#End If'); continue
    m = re.match(r'^Private Const (\w+)', s)
    if m: consts.append((m.group(1), l)); continue
    m = re.match(r'^Private (WithEvents )?(\w+)(\([^)]*\))? As (.+)$', s)
    if m:
        vars_.append(dict(name=m.group(2), we=bool(m.group(1)), arr=m.group(3), typ=m.group(4).strip(), line=l)); continue
    other.append(l)

def is_ui(v):
    return v['we'] or v['typ'].startswith('MSForms.') or v['typ'] in ('Object', 'Control')
ui_vars = {v['name'] for v in vars_ if is_ui(v)}
UIMAP = {}
for v in ui_vars:
    mm = re.search(r'Set ' + v + r' = (?:Mk\w+|FrameOver|SubFrame|PList|\w+\.Controls\.Add)\([^,]+, "(\w+)"', raw)
    if mm: UIMAP[v] = mm.group(1)
    elif re.fullmatch(r'btn(Tab|Sub|Ps)\d', v) and re.search(r'MkBtn\(Me, "' + v[:-1] + r'" & CStr\(i \+ 1\)', raw): UIMAP[v] = v
USE_CTL = '--ctl' in sys.argv
data_vars = [v for v in vars_ if not is_ui(v)]
apis = set(re.findall(r'Declare (?:PtrSafe )?Function (\w+)', '\n'.join(declare_block)))

# membri nativi ai UserForm care pot aparea fara "Me."
FORM_MEMBERS = set('''Controls Width Height Caption Left Top Hide Repaint ActiveControl InsideWidth InsideHeight
ScrollBars ScrollTop ScrollLeft ScrollHeight ScrollWidth Tag BackColor ForeColor Font Picture Zoom Visible Enabled
SetFocus StartUpPosition KeepScrollBarsVisible SpecialEffect BorderStyle Cycle WhatsThisButton HelpContextID
DrawBuffer MouseIcon MousePointer PictureAlignment PictureSizeMode PictureTiling RightToLeft VerticalScrollBarSide
Move Scroll SetDefaultTabOrder UndoAction RedoAction CanPaste CanRedo CanUndo Copy Cut Paste Print PrintForm'''.split())

ev = re.compile(r'_(Click|Change|MouseUp|KeyUp|KeyDown|DblClick|Initialize|QueryClose|Activate|Deactivate|Resize|Exit|Enter|AfterUpdate|BeforeUpdate|MouseDown|MouseMove|KeyPress|Terminate|Layout|Scroll|Zoom|AddControl|RemoveControl|Error|BeforeDragOver|BeforeDropOrPaste)$')

def tokens(a, b):
    return re.findall(r'(?<![.\w])\b[A-Za-z_]\w*\b(?![$])', '\n'.join(C[a:b + 1]))

def locals_of(a, b):
    s = '\n'.join(C[a:b + 1])
    loc = set()
    # parametri
    m = re.search(r'\((.*?)\)\s*(As\s+\w+)?\s*$', C[a])
    e = a
    while C[e].rstrip().endswith(' _'): e += 1
    sig = ' '.join(C[a:e + 1])
    for p in re.findall(r'(?:ByVal|ByRef|Optional|ParamArray)?\s*(\w+)(?:\(\))?\s+As\b', sig):
        loc.add(p)
    for d in re.findall(r'^\s*(?:Dim|Static|Const)\s+(.+)$', s, re.M):
        for part in d.split(','):
            mm = re.match(r'\s*(\w+)', part)
            if mm: loc.add(mm.group(1))
    return loc

info = {}
for n in names:
    a, b = procs[n]
    tk = tokens(a, b)
    allt = set(re.findall(r'\b[A-Za-z_]\w*\b', '\n'.join(C[a + 1:b])))
    loc = locals_of(a, b)
    bare_form = {t for t in tk if t in FORM_MEMBERS} - loc
    # "Print" / "Copy" etc. pot fi metode Debug.Print sau .Copy (precedate de punct - deja excluse)
    static = bool(re.search(r'^\s*Static\s', '\n'.join(C[a + 1:b]), re.M)) or 'Static' in C[a].split('(')[0]
    info[n] = dict(all=allt, loc=loc, bare=bare_form, static=static)

blockers = {}
movable = set()
for n in names:
    i = info[n]
    why = []
    if ev.search(n) and (n.startswith('UserForm_') or '--handlers' not in sys.argv): why.append('eveniment')
    used_ui = (i['all'] - i['loc']) & ui_vars
    if USE_CTL:
        a_, b_ = procs[n]
        body_ = '\n'.join(C[a_ + 1:b_])
        unsafe = set()
        for u in used_ui:
            if u not in UIMAP: unsafe.add(u); continue
            if re.search(r'\bSet\s+' + u + r'\b', body_) or re.search(r'(?<![.\w])' + u + r'\s+Is\s+Nothing', body_) \
               or re.search(r'(^|:)\s*' + u + r'\s*=', body_, re.M) or re.search(r'(?<![.\w])' + u + r'\s*\(', body_):
                unsafe.add(u)
        used_ui = unsafe
    if used_ui: why.append('ui:' + ','.join(sorted(used_ui)[:4]))
    if i['bare']: why.append('membri formular:' + ','.join(sorted(i['bare'])))
    if i['static']: why.append('Static')
    if not why: movable.add(n)
    else: blockers[n] = why
changed = True
while changed:
    changed = False
    for n in list(movable):
        dep = (info[n]['all'] - info[n]['loc']) & set(names)
        bad = dep - movable - {n}
        if bad:
            movable.discard(n); blockers[n] = ['apeleaza:' + ','.join(sorted(bad)[:4])]; changed = True

HMOVED = {n: 'Do_' + n for n in movable if ev.search(n)}

# ---- grupare pe module dupa domenii (intervale de linii din sursa originala)
groups = [
    (0,     'modUtil',       'Functii ajutatoare, validari, creare controale'),
    (1069,  'modAsociatie',  'Asociatii, apartamente, CNP/CUI, ANAF'),
    (2210,  'modStructura',  'Structura: blocuri, scari, IBAN, contoare, apometre'),
    (4895,  'modFacturi',    'Facturi lunare, furnizori, plati, repartizare, citiri, import'),
    (9544,  'modIncasari',   'Coloane lista, incasari, restante, penalizari, chitante, dispozitii'),
    (12853, 'modDocumente',  'Documente, registre, rapoarte contabile'),
    (15117, 'modPersonal',   'Personal: angajati, pontaj, salarii, contracte, adeverinte'),
    (18288, 'modRegistre',   'Registre asociatie: mandate, procese-verbale, contracte'),
    (19263, 'modAvizier',    'Avizier, citiri, email, majorari fonduri'),
]
def group_of(n):
    a = procs[n][0] + 1
    g = groups[0][1]
    for start, name, _ in groups:
        if a >= start: g = name
    return g

def fix_me(line, loc=frozenset()):
    out = []
    for c, t in split_code(line):
        if c:
            t = re.sub(r'(?<![.\w])Me\b', 'frmProprietari', t)
            t = re.sub(r'(?<![.\w])\b(\w+)\b', lambda m: HMOVED.get(m.group(1), m.group(1)) if m.group(1) not in loc else m.group(1), t)
            if USE_CTL:
                t = re.sub(r'(?<![.\w"])\b([A-Za-z_]\w*)\b', lambda m: ('Ctl("' + UIMAP[m.group(1)] + '")') if (m.group(1) in UIMAP and m.group(1) not in loc) else m.group(1), t)
        out.append(t)
    return ''.join(out)

def publicize(line):
    return re.sub(r'^(\s*)Private (Sub|Function|Property)\b', r'\1Public \2', line)

mods = collections.OrderedDict((g[1], []) for g in groups)
for n in names:
    if n in movable:
        a, b = procs[n]
        hd = publicize(L[a])
        if n in HMOVED:
            hd = re.sub(r'\b' + n + r'\b', HMOVED[n], hd, count=1)
        body = L[starts[n]:a] + [hd] + [fix_me(x, frozenset(info[n]['loc'])) for x in L[a + 1:b + 1]]
        mods[group_of(n)].append('\n'.join(body))

HEAD = lambda nm, desc: (f'Attribute VB_Name = "{nm}"\nOption Explicit\nOption Private Module\n\n'
                         f"' ============================================================\n"
                         f"'  {desc}\n"
                         f"'  (mutat automat din frmProprietari - nu redenumi procedurile)\n"
                         f"' ============================================================\n\n")

# ---- modStare: variabile de date + constante + Declare + ResetState
def reset_stmt(v):
    n, t = v['name'], v['typ']
    if v['arr'] is not None: return f'    Erase {n}'
    if t in ('Long', 'Integer', 'Double', 'Single', 'Date', 'Byte', 'Currency'): return f'    {n} = 0'
    if t == 'String': return f'    {n} = vbNullString'
    if t == 'Boolean': return f'    {n} = False'
    if t == 'Variant': return f'    {n} = Empty'
    return f'    Set {n} = Nothing'
st = [HEAD('modStare', 'Starea interna a registrului (variabile, constante, API Windows)').rstrip('\n'), '']
st.append('#If VBA7 Then' if False else '')
for l in declare_block:
    st.append(l.replace('Private Declare', 'Public Declare'))
st.append('')
for nm, l in consts:
    st.append(l.replace('Private Const', 'Public Const', 1))
st.append('')
for v in data_vars:
    st.append(v['line'].replace('Private ', 'Public ', 1))
st.append('')
st.append("' Readuce toate variabilele la valorile unei instante noi de formular.")
st.append("' Se apeleaza din UserForm_Initialize (inainte, variabilele erau ale formularului")
st.append("' si se goleau singure la fiecare Unload).")
st.append('Public Sub ResetState()')
for v in data_vars:
    st.append(reset_stmt(v))
st.append('End Sub')
mod_texts = collections.OrderedDict()
mod_texts['modStare'] = '\n'.join(x for x in st) + '\n'
for g, desc in [(g[1], g[2]) for g in groups]:
    if mods[g]:
        mod_texts[g] = HEAD(g, desc) + '\n\n'.join(p.strip('\n') for p in mods[g]) + '\n'

# ---- formular ramas
fl = []
fl += attr
fl.append('Option Explicit')
fl.append("' Starea interna, constantele si functiile fara legatura directa cu controalele")
fl.append("' sunt in modulele mod*. Aici raman controalele, evenimentele si constructia interfetei.")
for v in vars_:
    if is_ui(v): fl.append(v['line'])
fl.append('')
last = first
for n in names:
    a, b = procs[n]
    if n in movable and n not in HMOVED: continue
    seg = L[starts[n]:b + 1]
    if n in HMOVED:
        sig = L[a]
        ps = re.findall(r'(?:ByVal |ByRef |Optional )?(\w+)\s+As\b', sig[sig.find('('):])
        seg = L[starts[n]:a + 1] + ['    ' + HMOVED[n] + ((' ' + ', '.join(ps)) if ps else '')] + [L[b]]
    if n == 'UserForm_Initialize':
        seg = [x if not re.match(r'^Private Sub UserForm_Initialize\(\)', x) else x + '\n    ResetState' for x in seg]
    fl.append('\n'.join(seg))
form_text = '\n'.join(fl) + '\n'

# ---- verificari "de compilator"
problems = []
form_private = ((set(names) - movable) | set(HMOVED)) | (ui_vars - (set(UIMAP) if USE_CTL else set()))
for m, t in mod_texts.items():
    ct = '\n'.join(code_only(x) for x in t.split('\n'))
    tk = set(re.findall(r'(?<![.\w])\b[A-Za-z_]\w*\b', ct))
    # nume private ale formularului folosite din modul (excluzand locale cu acelasi nume - verificat per procedura)
    for n in [p for p in names if p in movable and group_of(p) == m]:
        bad = ((info[n]['all'] - info[n]['loc']) & form_private) - {n}
        if bad: problems.append(f'{m}.{n} foloseste membri privati ai formularului: {sorted(bad)}')
    if re.search(r'(?<![.\w])Me\b', ct): problems.append(f'{m}: contine Me')
# coliziuni de nume la nivel de proiect
public_names = collections.Counter()
for v in data_vars: public_names[v['name'].lower()] += 1
for nm, _ in consts: public_names[nm.lower()] += 1
for a in apis: public_names[a.lower()] += 1
for n in movable: public_names[HMOVED.get(n, n).lower()] += 1
for g in list(mod_texts) : public_names[g.lower()] += 1
dups = [k for k, c in public_names.items() if c > 1]
if dups: problems.append(f'nume publice duplicate: {dups}')
EXCEL_GLOBAL = set(x.lower() for x in '''ActiveCell ActiveChart ActiveDialog ActiveMenuBar ActivePrinter ActiveSheet ActiveWindow ActiveWorkbook AddIns Application Assistant Calculate Cells Charts Columns CommandBars Creator DDEAppReturnCode DDEExecute DDEInitiate DDEPoke DDERequest DDETerminate DialogSheets Evaluate Excel4IntlMacroSheets Excel4MacroSheets ExecuteExcel4Macro Intersect MenuBars Modules Names Parent Range Rows Run Selection SendKeys Sheets ShortcutMenus ThisWorkbook Toolbars Union Windows Workbooks WorksheetFunction Worksheets
Abs Array Asc Atn CBool CByte CCur CDate CDbl CDec Chr CInt CLng Cos CSng CStr CVar Date DateAdd DateDiff DatePart DateSerial DateValue Day Dir Environ EOF Err Error Exp FileLen Filter Fix Format FormatCurrency FormatDateTime FormatNumber FormatPercent FreeFile Hex Hour IIf InputBox InStr InStrRev Int IsArray IsDate IsEmpty IsError IsMissing IsNull IsNumeric IsObject Join LBound LCase Left Len Log LTrim Mid Minute Month MonthName MsgBox Now Oct Replace RGB Right Rnd Round RTrim Second Sgn Shell Sin Space Split Sqr Str StrComp StrConv String StrReverse Switch Tan Time Timer TimeSerial TimeValue Trim TypeName UBound UCase Val VarType Weekday WeekdayName Year Choose Partition Load Unload'''.split())
coll = [k for k in public_names if k in EXCEL_GLOBAL]
if coll: problems.append(f'nume care umbresc functii VBA/Excel: {coll}')
others = set()
for f in ['Module1.bas', 'ThisWorkbook.cls', 'Sheet1.cls']:
    p = os.path.join(os.path.dirname(SRC), f)
    if os.path.exists(p):
        others |= set(x.lower() for x in re.findall(r'^(?:Public |Private )?(?:Sub|Function|Dim|Public|Private)\s+(\w+)', open(p, encoding='latin-1').read(), re.M))
cm = [k for k in public_names if k in others]
if cm: problems.append(f'coliziuni cu Module1/ThisWorkbook: {cm}')

for m, t in mod_texts.items():
    open(os.path.join(OUT, m + '.bas'), 'w', encoding='latin-1', newline='\r\n').write(t)
open(os.path.join(OUT, 'frmProprietari_cod.txt'), 'w', encoding='latin-1', newline='\r\n').write(
    '\n'.join(x for x in form_text.split('\n') if not x.startswith('Attribute ')))

rep = dict(procs=len(names), moved=len(movable), ui_vars=len(ui_vars), data_vars=len(data_vars),
           form_bytes=len(form_text), modules={m: len(t) for m, t in mod_texts.items()},
           problems=problems)
print(json.dumps(rep, indent=1, ensure_ascii=False))
bl = collections.Counter(w.split(':')[0] for n, w in blockers.items() for w in w)
print('motive de blocare:', dict(bl))
json.dump({n: blockers[n] for n in blockers}, open(os.path.join(OUT, '..', 'blockers.json'), 'w'), indent=0, ensure_ascii=False)

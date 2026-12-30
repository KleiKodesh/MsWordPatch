# autofix.py <folder with the patches (DocDesignTaskPane)> <Office's root folder, or one with the DLLs> <out.json>: a first attempt at a new
# Word 365: for each patch no signature of which fits this Word, a new row for its .c file, made from Microsoft's symbols (symcheck.py).
# autofix.py apply <folder with the patches> <json> [...]: writes the rows into the .c files.
# What it can: functions whose code changed shape, and hangwin's places inside them. It never guesses: what it does not find it says, and
# writes no row for that patch. It cannot see that a structure of Word moved, so only the tests in real Word say that a row is right.
import sys,os,re,json,bisect,struct,tempfile
def tokens(t):                                                        # of a C table: names, numbers, strings (joined as C does)
    t=re.sub(r'//[^\n]*','',t)
    return [''.join(re.findall(r'"([^"]*)"',a)) if a else b for a,b in re.findall(r'((?:"[^"]*"\s*)+)|(-?\b\w+\b)',t)]
def half(s,x64):                                                      # the 32-bit or the 64-bit half of a patch: every file has one top-level pair a table is in
    out=[]; st=[]
    for l in s.split('\n'):
        t=l.strip()
        if t.startswith('#if'): st.append(True if re.match(r'#ifndef _M_IX86',t) else False if re.match(r'#ifdef _M_IX86',t) else None)
        elif t.startswith('#else') and st: st[-1]=None if st[-1] is None else not st[-1]
        elif t.startswith('#endif') and st: st.pop()
        out.append(all(v is None or v==x64 for v in st) and any(v is not None for v in st))
    return out
def table(s,name,x64):                                                # (line after "name[] = {", its text)
    L=s.split('\n'); on=half(s,x64)
    for i,l in enumerate(L):
        if on[i] and re.search(rf'\b{name}\[\] = \{{\s*(//.*)?$',l):
            j=next(k for k in range(i,len(L)) if re.search(r'\};\s*(//.*)?$',L[k])); return i+1,'\n'.join(L[i+1:j+1])
    raise SystemExit(f'autofix: no table {name}')
def apply(src,files):
    done=[]                                                           # channels often share a build: a row once
    for f in files:
        for r in json.load(open(f,encoding='utf-8'))['rows']:
            if r in done: continue
            done.append(r)
            p=os.path.join(src,r['file']); b=open(p,'rb').read().decode('utf-8'); crlf='\r\n' in b; s=b.replace('\r\n','\n')
            at,_=table(s,r['table'],r['x64']); L=s.split('\n'); s='\n'.join(L[:at]+[r['text']]+L[at:])
            open(p,'wb').write((s.replace('\n','\r\n') if crlf else s).encode('utf-8')); print(r['file'],r['table'],r['text'].split('\n')[0].strip())
if __name__=='__main__' and sys.argv[1:2]==['apply']: apply(sys.argv[2],sys.argv[3:]); sys.exit()

import capstone
from capstone import x86
SRC,ROOT,OUT=sys.argv[1:4]; sys.argv=['symcheck',SRC,ROOT]
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from symcheck import Dll,rx,named,find
class No(Exception): pass
def text(f): return open(os.path.join(SRC,f),'rb').read().decode('utf-8').replace('\r\n','\n')
def quoted(sig,pad='      '):                                         # a C string in lines of 46 bytes
    q=sig.split(); return ('\n'+pad).join('"'+' '.join(q[i:i+46])+(' "' if i+46<len(q) else '"') for i in range(0,len(q),46))
class Fn:                                                             # one function, disassembled
    def __init__(s,d,rva,end):
        s.d=d; s.rva=rva; s.end=min(end,rva+0x4000); s.code=d.at(rva,s.end-rva); s.I=list(d.cs().disasm(s.code,rva)); s.at={i.address:k for k,i in enumerate(s.I)}
    def target(s,i): return i.operands[0].imm if i.operands and i.operands[0].type==x86.X86_OP_IMM else None
    def hook(s):                                                      # the first whole instructions of 5 bytes or more, that can run elsewhere
        n=0
        for i in s.I:
            if i.group(x86.X86_GRP_CALL) or i.group(x86.X86_GRP_JUMP) or i.group(x86.X86_GRP_RET) or (s.d.x64 and any(o.type==x86.X86_OP_MEM and o.mem.base==x86.X86_REG_RIP for o in i.operands)):
                raise No(f'the first 5 bytes of {s.rva:x} cannot be moved')
            n+=i.size
            if n>=5: return n
    def spot(s,a,b,window):                                           # a signature from instruction a, past b, that is found there first
        sig=[]
        for k in range(a,min(b+12,len(s.I))):
            sig+=s.d.mask(s.I[k])
            if k>=b and len(sig)>=8:
                m=rx(' '.join(sig)).search(s.code[:window+len(sig)])
                if m and s.rva+m.start()==s.I[a].address: return ' '.join(sig)
        raise No(f'no signature for a place in {s.rva:x}')
def field(i):                                                 # [register + disp], disp
    for o in i.operands:
        if o.type==x86.X86_OP_MEM and o.mem.base not in (0,x86.X86_REG_RIP) and not o.mem.index: return o.mem.disp
    return None
class Word:
    def __init__(s,d,P): s.d=d; s.P=P; s.starts=sorted({r for r,_ in P}); s.names={}; [s.names.setdefault(r,[]).append(n) for r,n in P]
    def fn(s,name):
        r=sorted({q for q,n in s.P if named(name).match(n)})
        if len(r)!=1: raise No(f'{len(r)} functions named {name}')
        return Fn(s.d,r[0],next((q for q in s.starts if q>r[0]),r[0]+4096))
    def calls(s,f,want,frm=0):                                        # the first call of a function with this in its name
        for k in range(frm,len(f.I)):
            i=f.I[k]
            if i.group(x86.X86_GRP_CALL):
                for n in s.names.get(f.target(i),[]):
                    if want in n: return k,n
        raise No(f'{want} is not called in {f.rva:x}')
def lost(d,sigs): return not any(len(d.hits(x))==1 for x in sigs)
def entry(d,f):
    g=d.signature(f.rva)
    if not g: raise No(f'no unique signature for {f.rva:x}')
    return g
def centerlast(d,w):
    F='CenterLastLinePatch/native/centerlast.c'; f=w.fn('LserrFGetLastLineJustification')
    if not lost(d,sigs(F,d.x64)): return []
    return [(F,'kMore',f'    {{ WORD_NEW, {quoted(entry(d,f))},\n      {f.hook()}{"" if d.x64 else ", -1"} }},')]
def sigs(F,x64):
    s=text(F); on=half(s,x64); return [t for t in tokens('\n'.join(l for l,o in zip(s.split('\n'),on) if o)) if re.fullmatch(r'(?:[0-9a-f]{2}|\?\?)(?: (?:[0-9a-f]{2}|\?\?)){7,}',t)]
def ftnlay(d,w):
    F='FootnoteLayout/native/ftnlay.c'; s=text(F); out=[]
    f=w.fn('FserrGetFootnoteColumnInfo'); T=tokens(table(s,'kColInfo',d.x64)[1]); S=T if d.x64 else T[0::3]
    if lost(d,S):
        if d.x64:
            if f.hook()!=5: raise No('ftnlay: another hook length')
            row=f'    {quoted(entry(d,f),"    ")},'
        else:
            m=re.compile(rb'\x8b([\xb0-\xbf])..\0\0\xeb\x06\x8b\1..\0\0',re.S).search(f.code,0x80,0x150)
            if not m: raise No('ftnlay: the resolution is not read as before')
            r=m.group(1).hex(); row=f'    {{ {quoted(entry(d,f))},\n      {f.hook()}, "8b {r} ?? ?? 00 00 eb 06 8b {r} ?? ?? 00 00" }},'
        out.append((F,'kColInfo',row))
    for t,n in (('kCa','GetCaFromCmnmseg'),('kXch','XchSafeFetchPdodCp'),('kNm','GetNm1')):
        f=w.fn(n)
        if lost(d,tokens(table(s,t,d.x64)[1])):
            if t=='kCa' and f.hook()!=5: raise No('ftnlay: another hook length')
            out.append((F,t,f'    {quoted(entry(d,f),"    ")},'))
    return out
IN=('IN_APLLEG','IN_FPLEG','IN_FLC'); SIZE=(0x400,0x200,0x1000)       # as in hangwin.c
def hangwin(d,w):
    F='HangingWindowPatch/native/hangwin.c'; s=text(F); on=half(s,d.x64); V={}
    for m in re.finditer(r'(\w+)\[\] = ((?:"[^"]*"\s*)+)','\n'.join(l for l,o in zip(s.split('\n'),on) if o)): V[m[1]]=tokens(m[2])[0]
    T=tokens(table(s,'kGen',d.x64)[1]); N=37; assert len(T)%N==0,len(T); rows=[[V.get(t,t) for t in T[i:i+N]] for i in range(0,len(T),N)]
    fs=[w.fn(n) for n in ('ApplyPapToLine','ApplyPapToLineLegacy','LserrFetchPap','LserrFetchPapLegacy','LserrFetchRun','FormatLineCore','DOD::~DOD','LserrQueryLineCpPpointCore')]
    leg,fpleg,flc=fs[1],fs[3],fs[5]; where=dict(zip(IN,((leg,0x400),(fpleg,0x200),(flc,0x1000))))
    def fits(r):
        if any(d.hits(g)!=[f.rva] for g,f in zip(r,fs)): return False
        return all(r[k+1]=='NULL' or rx(r[k+1]).search(where[r[k]][0].code[:where[r[k]][1]+200]) for k in (15,18,21,26,28,32,35))
    if any(fits(r) for r in rows): return []
    if lost(d,[V['kCpMin']]): raise No('hangwin: FLILS::CpMin changed')
    a='IN_APLLEG'; I=leg.I
    k,_=w.calls(leg,'?Plsparaclient@FLILS@@'); plspc=leg.spot(k-1,k,0x400); plspcAt=I[k-1].size
    def either(name,back):                                            # its first call, compiled in here or there: (where, function, instruction, signature, where in it)
        for t,g,z in ((a,leg,0x400),('IN_FPLEG',fpleg,0x200)):
            try: k,n=w.calls(g,name); return t,g,k,n,g.spot(k-back,k,z),g.I[k].address-g.I[k-back].address
            except No as e: err=e
        raise err
    fuseIn,_,_,_,fuse,fuseAt=either('?FUseParaClientExtraProp@Am@@',1)
    k,n=w.calls(leg,'?CpFirstLineTemp@'); e,_=w.calls(leg,'?CpFirstLineTemp_Deprecated@',k); b=k-2; ext=0
    if 'Facade' not in n:                                             # asked of the extra properties, got by the call before
        b=next((q for q in range(k-1,k-4,-1) if I[q].group(x86.X86_GRP_CALL) and any('GetOrCreate@' in x for x in w.names.get(leg.target(I[q]),[]))),None)
        if b is None: raise No('hangwin: how CpFirstLineTemp is asked is new')
        b-=1; ext=I[b+1].address-I[b].address
    cp=leg.spot(b,e,0x400); at=lambda q,b: I[q].address-I[b].address; ats=(ext,at(k,b),at(e,b))
    pdodIn,g,k,n,pdod,pdodAt=either('?Pdod@',2)
    if 'Facade' not in n: raise No('hangwin: how Pdod is asked is new')
    j=next((g.I[q] for q in range(k-1,k-6,-1) if g.I[q].group(x86.X86_GRP_JUMP) and g.I[q].mnemonic!='jmp'),None); old=g.at.get(g.target(j)) if j else None
    pcDod=field(g.I[old]) if old is not None else None                  # the way without extra properties reads it from the paraclient itself
    if not pcDod: raise No('hangwin: where the paraclient keeps its DOD is not seen')
    L=[struct.unpack('<I',bytes.fromhex(r[27].replace(' ','')[4:12]))[0] for r in rows if '?' not in r[27][6:17]]
    k=next((q for q in range(len(I)) if I[q].mnemonic=='mov' and I[q].bytes[0]==0x8b and I[q].size==6 and field(I[q]) in L and I[q].address-leg.rva<0x400),None)
    if k is None: raise No('hangwin: the left indent is not where it was')
    left=leg.spot(k,k,0x400)
    vt=0x60 if d.x64 else 0x30; J=flc.I; c=[]                         # the getter: a virtual call, on the object got from the paraclient, right after a copy or a push of its result
    for r in rows:
        m=rx(r[33]).search(flc.code[:0x1000])
        if m: c.append((r[33],int(r[34]),flc.code[m.start()+int(r[34])]))
    if not c:
        q=[k for k,i in enumerate(J) if i.address-flc.rva<0x1000 and field(i)==vt and (i.mnemonic=='call' if not d.x64 else i.mnemonic in('mov','call') and i.operands[0].type!=x86.X86_OP_MEM)
           and any(x.mnemonic=='mov' and x.operands[1].type==x86.X86_OP_MEM and x.operands[1].mem.disp==0 and x.operands[1].mem.base for x in J[max(0,k-5):k] if len(x.operands)==2)]
        if len(q)!=1: raise No(f'hangwin: {len(q)} calls look like the getter of the paragraph')
        g=flc.spot(q[0]-3,q[0],0x1000); c=[(g,J[q[0]].address-J[q[0]-3].address+J[q[0]].size-1,vt)]
    getPap,getPapAt,_=c[0]
    k=next((q for q,i in enumerate(I) if i.mnemonic=='or' and i.address-leg.rva<0x400 and field(i) and i.operands[1].type==x86.X86_OP_IMM and i.operands[1].imm==0x80),None)
    flag=f'{{ {a}, {quoted(leg.spot(k,k,0x400))} }}' if k is not None else None
    if not flag:
        g=next((r[36] for r in rows if r[36]!='NULL' and rx(r[36]).search(leg.code[:0x400])),None)
        if not g: raise No('hangwin: the first-line flag is not set as before')
        flag=f'{{ {a}, {quoted(g)} }}'
    row='    { '+',\n      '.join(quoted(entry(d,f)) for f in fs)+',\n      { '+', '.join(str(f.hook()) for f in fs[:7])+' },\n'
    row+=f'      {{ {a}, {quoted(plspc)} }}, {plspcAt}, {{ {fuseIn}, {quoted(fuse)} }}, {fuseAt},\n      {{ {a}, {quoted(cp)} }}, {ats[0]}, {ats[1]}, {ats[2]},\n'
    row+=f'      {{ {a}, {quoted(left)} }}, {{ {pdodIn}, {quoted(pdod)} }}, {pdodAt}, 0x{pcDod:x},\n      {{ IN_FLC, {quoted(getPap)} }}, {getPapAt}, {flag} }},'
    return [(F,'kGen',row)]
def hebnum(d,w): return []                                            # its functions keep their bytes for years; lost = symcheck says so
def vjfix(d,_):                                                       # no symbols: E is the one function that calls K
    F='VerticalJustifyPatch/native/vjfix.c'; s=text(F); x='64' if d.x64 else '32'; T=tokens(table(s,'kE'+x,d.x64)[1]); E=[t for t in T if ' ' in t]
    if not lost(d,E): return []
    i=re.search(rf'\bkK{x}\[\] = ',s).end(); K=[t for t in tokens(s[i:s.index(';',i)]) if ' ' in t and len(d.hits(t))==1]
    if not K: raise No('vjfix: K is lost as well')
    k=d.hits(K[0])[0]; C=[]
    for v,t in d.code:
        for m in re.finditer(rb'\xe8',t):
            q=v+m.start()+5+int.from_bytes(t[m.start()+1:m.start()+5],'little',signed=True); C.append((q,v+m.start()))
    st=sorted({q for q,_ in C if d.at(q,1)}); own={st[bisect.bisect_right(st,c)-1] for q,c in C if q==k}
    if len(own)!=1: raise No(f'vjfix: K is called from {len(own)} functions')
    e=own.pop(); f=Fn(d,e,e+0x400); n=f.hook()
    if not d.x64 and n!=6: raise No('vjfix: another hook length')
    return [(F,'kE'+x,f'    {{ {quoted(entry(d,f))}, {n} }},' if d.x64 else f'    {quoted(entry(d,f),"    ")},')]
def main():
    rows=[]; notes=[]
    with tempfile.TemporaryDirectory() as tmp:
        for dll,todo in (('wwlib.dll',(centerlast,ftnlay,hangwin)),('mspts70.dll',(vjfix,))):
            fn=find(ROOT,dll)
            if not fn: continue
            d=Dll(fn); P=d.names(tmp) if dll=='wwlib.dll' else []
            if P is None: notes.append('no symbols at Microsoft for this build'); continue
            for f in todo:
                try:
                    for F,t,x in f(d,Word(d,P)): rows.append(dict(file=F,table=t,x64=d.x64,text=f'    // {d.version}, by autofix.py\n{x}'))
                except No as e: notes.append(f'{f.__name__}: {e}')
    json.dump(dict(rows=rows,notes=notes),open(OUT,'w',encoding='utf-8'),indent=1)
    print(len(rows),'new rows:',', '.join(f"{os.path.basename(r['file'])} {r['table']}" for r in rows)); print('\n'.join('not fixed: '+n for n in notes))
if __name__=='__main__': main()

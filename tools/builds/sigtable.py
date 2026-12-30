# sigtable.py <folder with the patches (DocDesignTaskPane)> <dir.x86|dir.x64 ...>: how often every signature of the patches matches in the
# DLLs of each build (1 = found; 0 = not there; more = not unique, so not used). Dirs as written by getdlls.py.
import sys,os,re,struct
from multiprocessing import Pool
P=sys.argv[1]; dirs=[d.rstrip('/') for d in sys.argv[2:]]
F=[('HebrewNumbering/native/hebnum.c','mso.dll'),('CenterLastLinePatch/native/centerlast.c','wwlib.dll'),('FootnoteLayout/native/ftnlay.c','wwlib.dll'),
   ('HangingWindowPatch/native/hangwin.c','wwlib.dll'),('VerticalJustifyPatch/native/vjfix.c','tls')]
WW={'kFootnoteSite','kEWw','kKWw','kAskWw','kQsdWw','kInWw'}            # tables of hebnum.c and vjfix.c whose code is in wwlib.dll
def sigs(f):                                                          # (name, arch, signature); #ifdef _M_IX86 / else decides the arch
    s=re.sub(r'//[^\n]*','',open(P+'/'+f,encoding='utf-8').read()); out=[]
    stack=[]; arch=[]
    for ln in s.split('\n'):
        t=ln.strip()
        if t.startswith('#if'): stack.append(('x64' if re.search(r'ndef _M_IX86|!defined\(_M_IX86\)',t) else 'x86' if re.search(r'_M_IX86|!defined\(_M_X64\)|ndef _M_X64|ndef _WIN64',t) else 'x64' if re.search(r'_M_X64|_WIN64|_M_AMD64',t) else None))
        elif t.startswith('#else') and stack: stack[-1]={'x86':'x64','x64':'x86',None:None}[stack[-1]]
        elif t.startswith('#endif') and stack: stack.pop()
        arch.append(next((a for a in reversed(stack) if a),None))
    H=r'"(?:\s*(?:[0-9a-fA-F]{2}|\?\?)\s*)+"'
    for m in re.finditer(rf'{H}(?:\s*{H})*',s):
        sig=' '.join(re.findall(r'[0-9a-fA-F]{2}|\?\?',m[0]))
        if sig.count(' ')<7: continue
        line=s.count('\n',0,m.start()); names=re.findall(r'(\w+)\s*(?:\[\w*\])*\s*=',s[:m.start()])
        out.append((names[-1] if names else '?',arch[line],sig,line+1))
    return out
S=[(os.path.basename(f),'wwlib.dll' if x[0] in WW else dll)+x for f,dll in F for x in sigs(f)]
def one(d):
    a=d[-3:]; r={}
    for dll in ('wwlib.dll','mso.dll','tls'):
        fn=next((p for n in (['mspts70.dll','msptls.dll'] if dll=='tls' else [dll]) for p in [f'{d}/{n}'] if os.path.exists(p)),None)
        if not fn: continue
        b=open(fn,'rb').read(); e=struct.unpack_from('<I',b,60)[0]; n,o=struct.unpack_from('<H',b,e+6)[0],struct.unpack_from('<H',b,e+20)[0]
        T=[]
        for k in range(n):
            q=e+24+o+40*k; v,rs,rp=struct.unpack_from('<III',b,q+12)
            if struct.unpack_from('<I',b,q+36)[0]&0x20000000: T.append((v,b[rp:rp+rs]))
        for i,(f,dl,nm,ar,sig,ln) in enumerate(S):
            if dl==dll and (ar or a)==a:
                rx=re.compile(b''.join(b'.' if x=='??' else re.escape(bytes([int(x,16)])) for x in sig.split()),re.S)
                h=[v+m.start() for v,t in T for m in rx.finditer(t)]; r[i]=f'{h[0]:x}' if len(h)==1 else str(len(h)) if not h else f'{len(h)}x'
    return r
if __name__=='__main__':
    with Pool(4) as p: R=p.map(one,dirs)
    for a in ('x86','x64'):
        c=[(d,r) for d,r in zip(dirs,R) if d.endswith(a)]
        print('\n'+a.ljust(34),*[os.path.basename(d)[:-4].ljust(9) for d,_ in c])
        for i,(f,dl,nm,ar,sig,ln) in enumerate(S):
            if (ar or a)==a: print(f'{f[:-2]:10} {nm[:17]:17} {ln:4} ',*[r.get(i,'-').ljust(9) for _,r in c])

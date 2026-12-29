# sig.py <mod> <name-regex> [maxins]: masked x86 signature from two symbol builds, then its hits in every build
import sys,re,struct,bisect,capstone
BU=['b20625.x86','b20729.x86','mec.x86','saec.x86','ltsc2024.x86']
def load(d,m):
    b=open(f'{d}/{m}.dll','rb').read(); e=struct.unpack_from('<I',b,60)[0]; ns=struct.unpack_from('<H',b,e+6)[0]; o=struct.unpack_from('<H',b,e+20)[0]
    s=[struct.unpack_from('<IIII',b,e+24+o+40*i+8)+(struct.unpack_from('<I',b,e+24+o+40*i+36)[0],) for i in range(ns)]
    return b,s,struct.unpack_from('<I',b,e+52)[0],struct.unpack_from('<I',b,e+80)[0]
def off(s,r): return next(c+r-v for a,v,q,c,_ in s if v<=r<v+q)
def sym(d,m,rx): return next((int(l.split(' ')[0],16) for l in open(f'{d}/{m}.pub') if re.search(rx,l.split(' ',2)[2])),None)
c=capstone.Cs(capstone.CS_ARCH_X86,capstone.CS_MODE_32); c.detail=True
def ins(D,r,n):
    b,s,base,sz=D; o=off(s,r); out=[]
    for i in c.disasm(b[o:o+n*12],r):
        m=[False]*i.size; e=i.encoding
        for eo,es in((e.disp_offset,e.disp_size),(e.imm_offset,e.imm_size)):
            if eo and es==4:
                v=struct.unpack_from('<I',i.bytes,eo)[0]
                if base<=v<base+sz or i.bytes[0] in(0xe8,0xe9) or i.bytes[0]==0x0f and 0x80<=i.bytes[1]<=0x8f:
                    for k in range(4): m[eo+k]=True
        out.append((bytes(i.bytes),m))
        if len(out)>=n: break
    return out
def find(D,sig):
    rx=re.compile(b''.join(b'.' if x is None else re.escape(bytes([x])) for x in sig),re.S); b,s,_,_=D; h=[]
    for a,v,q,o,fl in s:
        if fl&0x20000000:
            for m in rx.finditer(b,o,o+q): h.append(v+m.start()-o)
    return h
def main(m,rx,n=40):
    D={d:load(d,m) for d in BU}; A=[ins(D[d],sym(d,m,rx),n) for d in BU[:2]]; sig=[]; k=0
    for (x,mx),(y,my) in zip(*A):
        if len(x)!=len(y): break
        dif=[p!=q for p,q in zip(x,y)]
        if x[0]!=y[0]: break
        sig+=[None if a or f else p for p,a,f in zip(x,mx,dif)]; k+=1
    print('##',rx,'common ins',k,'bytes',len(sig))
    for L in (len(sig),64,48,40,32,24,18):
        if L>len(sig): continue
        t=sig[:L]
        while t and t[-1] is None: t=t[:-1]
        print(f'  {len(t):3}',{d.split(".")[0]:[hex(z) for z in find(D[d],t)][:3] for d in BU})
    print('  ',' '.join('??' if x is None else '%02x'%x for x in sig[:110]))
if __name__=='__main__': main(sys.argv[1],sys.argv[2],int(sys.argv[3]) if len(sys.argv)>3 else 40)

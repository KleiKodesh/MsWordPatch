import sys,struct,json; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__))); d,anchor=sys.argv[1],int(sys.argv[2],16); sys.argv=['x']; import sig
D=sig.load(d,'wwlib'); b,s,base,sz=D
N={}
try:
    for l in open(d+'/wwlib.pub'): a,_,x=l.rstrip().split(' ',2); N[int(a,16)]=x
except OSError: pass
isx=lambda p:any(v<=p-base<v+q and f&0x20000000 for a,v,q,c,f in s)
def ins(r,n=2500):
    o=sig.off(s,r); return sig.c.disasm(b[o:o+n],r)
def ret(r):
    for i in ins(r):
        if i.mnemonic=='ret': return int(i.op_str,16) if i.op_str else 0
    return -1
def calls(r):
    out=[]
    for k,i in enumerate(ins(r,1800)):
        if i.mnemonic=='call' and i.op_str.startswith('0x'): out.append(int(i.op_str,16)&0xffffffff)
        if i.mnemonic=='ret' : break
    return out
p=struct.pack('<I',base+anchor); o=b.find(p)
while o>=0:
    x=next((v+o-c for a,v,q,c,f in s if c<=o<c+q and not f&0x20000000),None)
    if x:
        lo=o
        while isx(struct.unpack_from('<I',b,lo-4)[0]) or struct.unpack_from('<I',b,lo-4)[0]==0 and isx(struct.unpack_from('<I',b,lo-8)[0]): lo-=4
        hi=o
        while isx(struct.unpack_from('<I',b,hi+4)[0]) or struct.unpack_from('<I',b,hi+4)[0]==0 and isx(struct.unpack_from('<I',b,hi+8)[0]): hi+=4
        print(d,'table with anchor at slot',(o-lo)//4,'of',(hi-lo)//4+1)
        for k in range(max(0,(o-lo)//4-45),min((hi-lo)//4+1,(o-lo)//4+45)):
            w=struct.unpack_from('<I',b,lo+4*k)[0]
            if not w: print(k,0); continue
            r=w-base; cs=calls(r)
            print(k-(o-lo)//4,hex(r),'ret',ret(r),N.get(r,'')[:44],'CALLS_CA' if any(c-0==0x167a38 or c==0x10167a38 for c in cs) else '')
    o=b.find(p,o+1)

import sys,re,struct; sys.argv=['x']; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__))); import sig
W=[8,8,12,44,52,28,20,20,16,12,28,32,32,24]
for d in('ltsc2024.x86','v2408.x86'):
    D=sig.load(d,'wwlib'); b,s,base,sz=D; X=[(v,q,c) for a,v,q,c,f in s if f&0x20000000]
    memo={}
    def ret(p):
        if p in memo: return memo[p]
        r=p-base; x=next(((v,q,c) for v,q,c in X if v<=r<v+q),None); R=None
        if x:
            o=x[2]+r-x[0]; R=-1
            for i in sig.c.disasm(b[o:o+2500],r):
                if i.mnemonic=='ret': R=int(i.op_str,16) if i.op_str else 0; break
        memo[p]=R; return R
    for a,v,q,c,f in s:
        if f&0x20000000: continue
        n=q//4; w=struct.unpack_from('<%dI'%n,b,c)
        code=[any(base+V<=p<base+V+Q for V,Q,_ in X) for p in w]
        for i in range(n-60):
            if all(code[i+k] or w[i+k]==0 for k in range(14)) and code[i+12]:
                g=sum((ret(w[i+k])==W[k]) for k in(0,1,3,4,5,11,12,13) if w[i+k])
                if g>=6:
                    print(d,'table',hex(v+4*i),'match',g,[ret(x) if x else None for x in w[i:i+16]])
                    r=w[i+12]-base; print('  slot12',hex(r)); 
                    for k,z in enumerate(sig.c.disasm(b[sig.off(s,r):sig.off(s,r)+260],r)):
                        print('   ',hex(z.address),z.bytes.hex().ljust(20),z.mnemonic,z.op_str)
                        if z.mnemonic=='ret': break

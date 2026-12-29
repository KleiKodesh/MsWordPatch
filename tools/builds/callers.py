import sys,struct,re,bisect; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__))); d,t=sys.argv[1],int(sys.argv[2],16); sys.argv=['x']; import sig
b,s,base,sz=sig.load(d,'wwlib'); N=[]
try: N=sorted((int(l.split(' ')[0],16),l.rstrip().split(' ',2)[2]) for l in open(d+'/wwlib.pub'))
except OSError: pass
K=[x for x,_ in N]
for a,v,q,c,f in s:
    if not f&0x20000000: continue
    for m in re.finditer(rb'[\xe8\xe9]',b[c:c+q]):
        o=c+m.start(); r=v+m.start()
        if (r+5+struct.unpack_from('<i',b,o+1)[0])&0xffffffff==t:
            i=bisect.bisect_right(K,r)-1; print(d,hex(r),(N[i][1][:60]+'+'+hex(r-N[i][0])) if i>=0 else '')

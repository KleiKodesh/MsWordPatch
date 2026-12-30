# pub.py <pdb> <out>: public symbols of an MSF PDB -> "rva name" (S_PUB32 records + section headers)
import sys,struct
b=open(sys.argv[1],'rb').read()
bs,_,nb,dirsz,_,bm=struct.unpack_from('<6I',b,32)
nd=(dirsz+bs-1)//bs; pages=struct.unpack_from('<%dI'%nd,b,bm*bs)
d=b''.join(b[p*bs:p*bs+bs] for p in pages)[:dirsz]
n=struct.unpack_from('<I',d)[0]; sz=struct.unpack_from('<%dI'%n,d,4); o=4+4*n; st=[]
for s in sz:
    k=0 if s==0xffffffff else (s+bs-1)//bs; st.append((s,struct.unpack_from('<%dI'%k,d,o))); o+=4*k
def S(i): s,p=st[i]; return b''.join(b[x*bs:x*bs+bs] for x in p)[:s]
dbi=S(3); sym=struct.unpack_from('<H',dbi,20)[0]
sizes=struct.unpack_from('<5i',dbi,24); 
modi,sc,sm,src,ts=sizes; mfc,odb=struct.unpack_from('<Ii',dbi,44); ec=struct.unpack_from('<i',dbi,52)[0]
# header 64: ... ModInfo,SecContrib,SecMap,SrcInfo,TypeServerMap,MFCidx,OptDbgHdr,ECSubstream
p=64+modi+sc+sm+src+ts+ec; dbg=struct.unpack_from('<%dh'%(odb//2),dbi,p)
print('dbg',dbg)
sh=S(dbg[5]); secs=[struct.unpack_from('<I',sh,i*40+12)[0] for i in range(len(sh)//40)]
om=None
if len(dbg)>10 and dbg[10]>0 and dbg[4]>0:
    so=S(dbg[10]); secs=[struct.unpack_from('<I',so,i*40+12)[0] for i in range(len(so)//40)]
    x=S(dbg[4]); om=[struct.unpack_from('<II',x,i) for i in range(0,len(x)-7,8)]
import bisect
keys=[a for a,_ in om] if om else None
r=S(sym); o=0; c=0
with open(sys.argv[2],'w',encoding='utf-8') as f:
    while o+4<=len(r):
        l,t=struct.unpack_from('<HH',r,o)
        if t==0x110e:
            fl,off,seg=struct.unpack_from('<IIH',r,o+4); nm=r[o+14:r.index(b'\0',o+14)].decode('latin1')
            if 0<seg<=len(secs):
                a=secs[seg-1]+off
                if om:
                    i=bisect.bisect_right(keys,a)-1; a=om[i][1]+a-om[i][0] if i>=0 and om[i][1] else -1
                if a>=0: f.write('%x %d %s\n'%(a,fl,nm)); c+=1
        o+=l+2
print(sys.argv[1],c,'omap',bool(om))

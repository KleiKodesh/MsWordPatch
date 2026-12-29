# getdlls.py <build> <x86|x64> <outdir>: streams an Office C2R package, keeps only the DLLs whose PDB name is wanted.
import sys,zlib,urllib.request,re,os,struct,time
from concurrent.futures import ThreadPoolExecutor
import os as _o
B='https://officecdn.microsoft.com/pr/'+_o.environ.get('CH','492350f6-3a01-4f97-b9c0-c7c6ddf67d60')+'/Office/Data'
build,arch,out=sys.argv[1:4]; U=f'{B}/{build}/stream.{arch}.x-none.dat'; os.makedirs(out,exist_ok=True)
W=(b'wwlib.pdb',b'mso.pdb',b'mspts70.pdb'); C=16<<20
L=int(urllib.request.urlopen(urllib.request.Request(U,method='HEAD')).headers['Content-Length'])
def get(o):
    for t in range(5):
        try:
            r=urllib.request.Request(U,headers={'Range':f'bytes={o}-{min(o+C,L)-1}'})
            d=urllib.request.urlopen(r,timeout=60).read()
            if len(d)==min(C,L-o): return d
        except Exception as e: err=e
        time.sleep(1)
    raise err
def feed():
    with ThreadPoolExecutor(12) as ex:
        q=[]; o=0
        while o<L or q:
            while o<L and len(q)<16: q.append(ex.submit(get,o)); o+=C
            yield q.pop(0).result()
def pe_info(b):
    e=struct.unpack_from('<I',b,60)[0]
    if b[e:e+4]!=b'PE\0\0': return None
    return hex(struct.unpack_from('<H',b,e+4)[0])
cur=bytearray(); found=set()
def done():
    global cur
    if cur[:2]==b'MZ':
        i=-1
        while (i:=cur.find(b'RSDS',i+1))>=0:
            m=re.match(rb'[ -~]{4,200}\0',cur[i+24:i+230])
            if m:
                n=m.group()[:-1].split(b'\\')[-1].lower()
                if n in W:
                    g=struct.unpack_from('<IHH',cur,i+4); g='%08X%04X%04X'%g+cur[i+12:i+20].hex().upper()+'%X'%struct.unpack_from('<I',cur,i+20)[0]
                    f=n[:-4].decode()+'.dll'
                    if f in found: f=f'dup{len(found)}_'+f
                    open(f'{out}/{f}','wb').write(cur); open(f'{out}/{f}.pdbid','w').write(m.group()[:-1].decode().split('\\')[-1]+' '+g); found.add(f)
                    print(f,len(cur),pe_info(cur),g,flush=True)
                break
    cur=bytearray()
d=zlib.decompressobj(); parts=[]; size=0; t=time.time()
for data in feed():
    while data:
        o=d.decompress(data); parts.append(o); size+=len(o); data=d.unused_data if d.eof else b''
        if d.eof:
            blk=b''.join(parts)
            if cur and lastfull and blk[:2]!=b'MZ': cur+=blk
            else: done(); cur=bytearray(blk)
            lastfull=size==8<<20; parts=[]; size=0; d=zlib.decompressobj()
done(); print('done',build,arch,round(time.time()-t),'s',sorted(found))

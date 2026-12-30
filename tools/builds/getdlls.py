# getdlls.py <build> <x86|x64> <outdir> [name ...]: takes single DLLs out of an Office C2R package on Microsoft's CDN, by its own
# manifest (byte ranges + SHA256), without downloading the rest. env CH = channel guid. Default: wwlib, mso, msptls / mspts70.
# Never commit or upload what it writes: this repository is public.
import sys,os,re,zlib,hashlib,subprocess,tempfile,struct,time,urllib.request
from concurrent.futures import ThreadPoolExecutor
CH=os.environ.get('CH','492350f6-3a01-4f97-b9c0-c7c6ddf67d60'); build,arch,out=sys.argv[1:4]
want=[n.lower() for n in sys.argv[4:]] or ['wwlib.dll','mso.dll','msptls.dll','mspts70.dll']
U=f'https://officecdn.microsoft.com/pr/{CH}/Office/Data/{build}'; os.makedirs(out,exist_ok=True)
def get(url,rng=None):
    for t in range(6):
        try: return urllib.request.urlopen(urllib.request.Request(url,headers={'Range':'bytes=%d-%d'%rng} if rng else {}),timeout=60).read()
        except Exception as e: err=e; time.sleep(1+t)
    raise err
with tempfile.TemporaryDirectory() as t:
    open(t+'/s.cab','wb').write(get(f'{U}/s{arch[-2:].replace("86","32")}0.cab'))
    subprocess.run(['cabextract','-q','-d',t,t+'/s.cab'],check=True,stderr=subprocess.DEVNULL)
    man=open(f'{t}/stream.{arch}.x-none.man.dat','rb').read()
# header: 1, 24 = where the files start, where the ranges start and end. A file: size, length of the name with its null, where its first range
# is, 9 bytes, the name (UTF-16). A range (59 bytes): file id, from, to, package from, package to, SHA256 of the bytes in the package, 7 bytes.
def files():
    i,e=struct.unpack_from('<II',man,4)
    while i<e:
        size,n,o=struct.unpack_from('<IHI',man,i); yield man[i+19:i+17+2*n].decode('utf-16le'),size,o; i+=19+2*n
def file(path,size,o):
    name=path.split('\\')[-1].lower(); rs=[]; got=0; one=man[o:o+4]
    while got<size and man[o:o+4]==one:
        a,b,c,d=struct.unpack_from('<4I',man,o+4); rs.append((a,b-a,c,d-c,man[o+20:o+52])); got+=b-a; o+=59
    if got!=size: sys.exit(f'{path}: ranges make {got} of {size} bytes')
    buf=bytearray(size)
    rs.sort(key=lambda r:r[2]); runs=[]                                # neighbours in the package are fetched together
    for r in rs:
        if runs and r[2]-(runs[-1][-1][2]+runs[-1][-1][3])<65536 and r[2]-runs[-1][0][2]<8<<20: runs[-1].append(r)
        else: runs.append([r])
    def run(g):
        a=g[0][2]; d=get(f'{U}/stream.{arch}.x-none.dat',(a,g[-1][2]+g[-1][3]-1))
        for so,sl,fo,fl,sha in g:
            p=d[fo-a:fo-a+fl]
            if hashlib.sha256(p).digest()!=sha: raise SystemExit(f'{path}: wrong checksum at {so}')
            p=p if fl==sl else zlib.decompress(p)
            if len(p)!=sl: raise SystemExit(f'{path}: wrong length at {so}')
            buf[so:so+sl]=p
    with ThreadPoolExecutor(12) as ex: list(ex.map(run,runs))
    e=struct.unpack_from('<I',buf,60)[0]; pe='x64' if struct.unpack_from('<H',buf,e+4)[0]==0x8664 else 'x86'
    if pe!=arch: return f'{path}: {pe}, skipped'
    fn=f'{out}/{name}'; open(fn,'wb').write(buf); i=-1
    while (i:=buf.find(b'RSDS',i+1))>=0:                               # the name and id of its symbols
        p=re.match(rb'[ -~]{4,200}\0',buf[i+24:i+230])
        if p:
            g=struct.unpack_from('<IHH',buf,i+4)
            open(fn+'.pdbid','w').write(p.group()[:-1].decode().split('\\')[-1]+' '+'%08X%04X%04X'%g+buf[i+12:i+20].hex().upper()+'%X'%struct.unpack_from('<I',buf,i+20)[0]); break
    return f'{path} {len(buf)} checksums ok'
t0=time.time()
for f in files():
    if f[0].split('\\')[-1].lower() in want and f[0].lower().startswith('root'): print(file(*f),flush=True)
print('done',build,arch,round(time.time()-t0),'s')

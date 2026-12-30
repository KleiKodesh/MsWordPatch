# symcheck.py <folder with the patches (DocDesignTaskPane)> <Office's root folder, or one with the DLLs> [out.md]: the functions the patches
# need, by their names in Microsoft's symbols (only recent 365 builds have them), against our signatures. A function that no signature
# matches is LOST: its place and a new signature are printed, ready for a new row in the .c file. mspts70 (vjfix.c) has no symbols.
# Reads files only; needs capstone. The symbols (100 MB each) stay in the temporary folder.
import sys,os,re,struct,glob,subprocess,tempfile,urllib.request,urllib.error
import capstone
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
src,root,report=(sys.argv+[None])[1:4]; sys.argv=['sigtable',src]
from sigtable import S
# start = the signature begins where the function does; inside = somewhere in it (the return address of a call, a call to learn an offset from)
NEED=[('mso.dll','hebnum','MsoCchFormatLongNfc','start'),('mso.dll','hebnum','MsoNfcFirstLast','start'),('wwlib.dll','hebnum','CchXchFootnote','inside'),
  ('wwlib.dll','centerlast','LserrFGetLastLineJustification','start')]
NEED+=[('wwlib.dll','ftnlay',n,'start') for n in ('FserrGetFootnoteColumnInfo','GetCaFromCmnmseg','XchSafeFetchPdodCp','GetNm1')]
NEED+=[('wwlib.dll','hangwin',n,'start') for n in ('ApplyPapToLine','ApplyPapToLineLegacy','LserrFetchPap','LserrFetchPapLegacy','LserrFetchRun','FormatLineCore','DOD::~DOD','LserrQueryLineCpPpointCore')]
NEED+=[('wwlib.dll','hangwin','FLILS::CpMin','inside')]
def named(n):                                                         # how the name begins in the symbols
    if n.startswith('Mso'): return re.compile(rf'_?{n}(@\d+)?$')
    if '::~' in n: return re.compile(rf'\?\?1{n.split("::")[0]}@@')
    return re.compile(r'\?'+'@'.join(reversed(n.split('::')))+'@@')
def rx(sig): return re.compile(b''.join(b'.' if x=='??' else re.escape(bytes([int(x,16)])) for x in sig.split()),re.S)
def find(root,dll): return next((f for f in glob.glob(root+'/**/*',recursive=True) if os.path.basename(f).lower()==dll),None)
class Dll:
    def __init__(s,fn):
        b=s.b=open(fn,'rb').read(); e=struct.unpack_from('<I',b,60)[0]; n,o=struct.unpack_from('<H',b,e+6)[0],struct.unpack_from('<H',b,e+20)[0]
        s.x64=struct.unpack_from('<H',b,e+4)[0]==0x8664; s.base=0 if s.x64 else struct.unpack_from('<I',b,e+52)[0]; s.size=struct.unpack_from('<I',b,e+80)[0]
        T=[struct.unpack_from('<IIII',b,e+24+o+40*k+8)+(struct.unpack_from('<I',b,e+60+o+40*k)[0],) for k in range(n)]
        s.code=[(v,b[c:c+q]) for a,v,q,c,f in T if f&0x20000000]
        i=b.find(b'\xbd\x04\xef\xfe\0\0\1\0'); m,l=struct.unpack_from('<II',b,i+8); s.version=f'{m>>16}.{m&65535}.{l>>16}.{l&65535}'
        i=-1; s.pdb=None
        while (i:=b.find(b'RSDS',i+1))>=0 and not s.pdb:
            p=re.match(rb'[ -~]{4,200}\0',b[i+24:i+230])
            if p: s.pdb=(p.group()[:-1].decode().split('\\')[-1],'%08X%04X%04X'%struct.unpack_from('<IHH',b,i+4)+b[i+12:i+20].hex().upper()+'%X'%struct.unpack_from('<I',b,i+20)[0])
    def at(s,rva,n):
        for v,t in s.code:
            if v<=rva<v+len(t): return t[rva-v:rva-v+n]
        return b''
    def hits(s,sig): r=rx(sig); return [v+m.start() for v,t in s.code for m in r.finditer(t)]
    def names(s,tmp):                                                 # [(rva, name)] or None: Microsoft has no symbols of this build
        n,g=s.pdb; f=f'{tmp}/{n}'
        try:
            with urllib.request.urlopen(f'https://msdl.microsoft.com/download/symbols/{n}/{g}/{n}',timeout=120) as r, open(f,'wb') as o:
                while (d:=r.read(1<<20)): o.write(d)
        except urllib.error.HTTPError as e:
            if e.code==404: return None
            raise
        if open(f,'rb').read(12)!=b'Microsoft C/': return None
        subprocess.run([sys.executable,os.path.join(os.path.dirname(os.path.abspath(__file__)),'pub.py'),f,f+'.pub'],check=True,stdout=subprocess.DEVNULL)
        return sorted((int(x.split(' ',2)[0],16),x.split(' ',2)[2].strip()) for x in open(f+'.pub',encoding='utf-8'))
    def cs(s): c=capstone.Cs(capstone.CS_ARCH_X86,capstone.CS_MODE_64 if s.x64 else capstone.CS_MODE_32); c.detail=True; return c
    def mask(s,i):                                                    # an instruction's bytes; addresses and the places of variables of Word left open
        x=['%02x'%q for q in i.bytes]; e=i.encoding
        for o,n in ((e.disp_offset,e.disp_size),(e.imm_offset,e.imm_size)):
            if o and n==4:
                v=struct.unpack_from('<I',i.bytes,o)[0]
                if i.group(capstone.x86.X86_GRP_CALL) or i.group(capstone.x86.X86_GRP_JUMP) or (s.x64 and o==e.disp_offset and i.modrm&0xc7==5) or (not s.x64 and s.base<=v<s.base+s.size): x[o:o+4]=['??']*4
        return x
    def signature(s,rva):                                             # as long as it takes to be the only one
        out=[]
        for i in s.cs().disasm(s.at(rva,400),rva):
            out+=s.mask(i)
            if len(out)>=40 and len(s.hits(' '.join(out)))==1: return ' '.join(out)
            if len(out)>160: break
        return None
def main():
    out=[]; lost=0
    with tempfile.TemporaryDirectory() as tmp:
        for dll in ('wwlib.dll','mso.dll'):
            fn=find(root,dll)
            if not fn: out.append(f'- {dll}: not found'); continue
            d=Dll(fn); a='x64' if d.x64 else 'x86'; P=d.names(tmp); out.append(f'**{dll} {d.version} {a}**\n')
            if P is None: out.append('No symbols at Microsoft for this build.\n'); continue
            out+=['| patch | function | rva | signature |','|---|---|---|---|']; new=[]
            starts=sorted({r for r,_ in P})
            for dl,patch,name,how in NEED:
                if dl!=dll: continue
                r=sorted({q for q,n in P if named(name).match(n)})
                if len(r)!=1: out.append(f'| {patch} | {name} | {len(r)} functions with this name | ? |'); lost+=1; continue
                r=r[0]; end=next((q for q in starts if q>r),r+4096); got=[]
                for f,x,nm,ar,sig,ln in S:
                    if x!=dll or (ar or a)!=a or not f.startswith(patch+'.'): continue
                    if how=='start':
                        if rx(sig).match(d.at(r,1000)): got.append(f'{nm} (line {ln})')
                    else:
                        h=d.hits(sig)
                        if len(h)==1 and r<=h[0]<end: got.append(f'{nm} (line {ln}) +{h[0]-r:x}')
                out.append(f'| {patch} | {name} | {r:x} | {", ".join(got) or "**LOST**"} |')
                if not got: lost+=1; new.append(f'{patch}.c, {name}: '+(d.signature(r) or 'no unique signature within 160 bytes')+(' (the start of the function; ours is inside it)' if how=='inside' else ''))
            if new: out+=['','New signatures. The structures behind them can have moved too: check the offsets the patch reads before adding a row.','```',*new,'```']
            out.append('')
    t='\n'.join(out); print(t)
    if report: open(report,'w',encoding='utf-8').write(t+'\n')
    print(f'{lost} lost')
if __name__=='__main__': main()

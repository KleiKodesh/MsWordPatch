# dis.py <dir> <mod> <n> <name-or-rva>...  : disassembles functions with symbol names on calls
import sys,struct,bisect,capstone,re
d,m,n=sys.argv[1:4]; n=int(n); b=open(f'{d}/{m}.dll','rb').read(); e=struct.unpack_from('<I',b,60)[0]
x64=struct.unpack_from('<H',b,e+4)[0]==0x8664; ns=struct.unpack_from('<H',b,e+6)[0]; os_=struct.unpack_from('<H',b,e+20)[0]
base=struct.unpack_from('<Q',b,e+48)[0] if x64 else struct.unpack_from('<I',b,e+52)[0]
sec=[struct.unpack_from('<IIII',b,e+24+os_+40*i+8) for i in range(ns)]
def off(r):
    for vs,va,rs,ro in sec:
        if va<=r<va+max(vs,rs): return ro+r-va
sy=[]
try: sy=sorted((int(l.split(' ',2)[0],16),l.split(' ',2)[2].strip()) for l in open(f'{d}/{m}.pub'))
except Exception: pass
K=[a for a,_ in sy]
def nm(r):
    i=bisect.bisect_right(K,r)-1
    if i<0: return ''
    s=sy[i][1]; q=re.match(r'^\?+(\w+)@(\w*)',s); s=(q.group(2)+'::'+q.group(1)).strip(':') if q else s
    return s[:70]+('+%x'%(r-K[i]) if r>K[i] else '')
c=capstone.Cs(capstone.CS_ARCH_X86,capstone.CS_MODE_64 if x64 else capstone.CS_MODE_32)
for q in sys.argv[4:]:
    if re.fullmatch('[0-9a-f]+',q): rs=[int(q,16)]
    else: rs=[a for a,s in sy if re.search(q,s)][:1]
    for r in rs:
        print(f'==== {r:x} {nm(r)}'); o=off(r); k=0
        for i in c.disasm(b[o:o+n*12],base+r):
            t=''
            if i.mnemonic in('call','jmp') and i.op_str.startswith('0x'): t=' ; '+nm(int(i.op_str,16)-base)
            print(f'{i.address-base:x} {i.bytes.hex():<16} {i.mnemonic} {i.op_str}{t}'); k+=1
            if k>=n or (i.mnemonic=='ret' and k>3): break

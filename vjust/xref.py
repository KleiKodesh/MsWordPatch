"""xref.py <dll> <rva_hex>... - find E8/E9 rel32 calls/jumps to each target RVA in executable sections."""
import sys, struct
data = open(sys.argv[1], "rb").read()
pe = struct.unpack_from("<I", data, 0x3C)[0]
nsec = struct.unpack_from("<H", data, pe + 6)[0]; opt = struct.unpack_from("<H", data, pe + 20)[0]
sh = pe + 24 + opt
targets = [int(a, 16) for a in sys.argv[2:]]
for i in range(nsec):
    name, vs, va, rs, ro, _, _, _, _, ch = struct.unpack_from("<8sIIIIIIHHI", data, sh + 40 * i)
    if not ch & 0x20000000: continue
    print("scan", name.rstrip(b"\0").decode(), hex(va), hex(rs), flush=True)
    sec = data[ro:ro + rs]
    for j in range(len(sec) - 5):
        op = sec[j]
        if op not in (0xE8, 0xE9): continue
        t = va + j + 5 + struct.unpack_from("<i", sec, j + 1)[0]
        if t in targets: print(f"  {'call' if op==0xE8 else 'jmp '} at rva {va+j:#x} -> {t:#x}", flush=True)

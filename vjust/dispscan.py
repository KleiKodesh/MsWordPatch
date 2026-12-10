"""dispscan.py <dll> <disp_hex> - list code RVAs whose instruction has a [reg+disp32] equal to disp (rough: finds disp bytes after a ModRM with mod=10)."""
import sys, struct
data = open(sys.argv[1], "rb").read(); disp = struct.pack("<i", int(sys.argv[2], 16))
pe = struct.unpack_from("<I", data, 0x3C)[0]; nsec = struct.unpack_from("<H", data, pe + 6)[0]
sh = pe + 24 + struct.unpack_from("<H", data, pe + 20)[0]
for i in range(nsec):
    name, vs, va, rs, ro, *_r, ch = struct.unpack_from("<8sIIIIIIHHI", data, sh + 40 * i)
    if not ch & 0x20000000: continue
    sec = data[ro:ro + rs]; j = sec.find(disp)
    while j >= 0:
        if (sec[j - 1] >> 6) == 2: print(hex(va + j - 1))
        j = sec.find(disp, j + 1)

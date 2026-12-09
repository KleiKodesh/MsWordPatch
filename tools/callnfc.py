import ctypes, os, sys
from ctypes import wintypes as wt
shared = r"C:\Program Files\Microsoft Office\Root\VFS\ProgramFilesCommonX64\Microsoft Shared\Office16"
office = r"C:\Program Files\Microsoft Office\Root\Office16"
for d in (shared, office): os.add_dll_directory(d)
os.environ["PATH"] = shared + ";" + office + ";" + os.environ["PATH"]
print("loading MSO.DLL...", flush=True)
mso = ctypes.WinDLL(os.path.join(shared, "MSO.DLL"))
f = mso[12096]
f.restype = ctypes.c_int
f.argtypes = [ctypes.c_long, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_int, ctypes.c_ushort, ctypes.c_int]
print("loaded", flush=True)
nfcs = [int(x) for x in sys.argv[1].split(",")] if len(sys.argv) > 1 else [45, 47, 2, 0]
for nfc in nfcs:
    for n in (1, 15, 16, 392, 393, 400, 499, 500, 999, 1000, 5787):
        buf = ctypes.create_unicode_buffer(300)
        r = f(n, buf, nfc, 300, 0x40D, 0)
        print(f"nfc={nfc:3} n={n:5} -> cch={r:3} '{buf.value}'", flush=True)

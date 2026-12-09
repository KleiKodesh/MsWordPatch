import ctypes, os, sys
shared = r"C:\Program Files\Microsoft Office\Root\VFS\ProgramFilesCommonX64\Microsoft Shared\Office16"
office = r"C:\Program Files\Microsoft Office\Root\Office16"
for d in (shared, office): os.add_dll_directory(d)
os.environ["PATH"] = shared + ";" + office + ";" + os.environ["PATH"]
mso = ctypes.WinDLL(os.path.join(shared, "MSO.DLL"))
print("MSO base", hex(mso._handle), flush=True)
T = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_long, ctypes.c_wchar_p, ctypes.c_int, ctypes.c_int, ctypes.c_ushort, ctypes.c_int)
inner = T(mso._handle + 0x4727a0)
for nfc in [int(x) for x in sys.argv[1].split(",")]:
    for n in (1, 15, 16, 391, 392, 393, 394, 400, 500, 1000, 5787):
        buf = ctypes.create_unicode_buffer(300)
        r = inner(n, buf, nfc, 256, 0x40D, 0)
        print(f"nfc={nfc:3} n={n:5} -> {r:4} '{buf.value}'", flush=True)

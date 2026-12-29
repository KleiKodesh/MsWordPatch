# call.py <pid> <dll path> <export> <int arg> : load the DLL into the process (if needed) and run export(arg) there.
import ctypes, sys, os, time
from ctypes import wintypes as wt
k = ctypes.WinDLL("kernel32", use_last_error=True)
k.OpenProcess.restype = wt.HANDLE
k.VirtualAllocEx.restype = ctypes.c_void_p
k.VirtualAllocEx.argtypes = [wt.HANDLE, ctypes.c_void_p, ctypes.c_size_t, wt.DWORD, wt.DWORD]
k.WriteProcessMemory.argtypes = [wt.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_void_p]
k.GetModuleHandleW.restype = wt.HMODULE
k.GetProcAddress.restype = ctypes.c_void_p
k.GetProcAddress.argtypes = [wt.HMODULE, ctypes.c_char_p]
k.CreateRemoteThread.restype = wt.HANDLE
k.CreateRemoteThread.argtypes = [wt.HANDLE, ctypes.c_void_p, ctypes.c_size_t, ctypes.c_void_p, ctypes.c_void_p, wt.DWORD, ctypes.c_void_p]
k.CreateToolhelp32Snapshot.restype = wt.HANDLE
class ME(ctypes.Structure):
    _fields_ = [("dwSize", wt.DWORD), ("id", wt.DWORD), ("pid", wt.DWORD), ("g", wt.DWORD), ("p", wt.DWORD),
                ("base", ctypes.c_void_p), ("size", wt.DWORD), ("h", wt.HMODULE), ("name", wt.WCHAR * 256), ("path", wt.WCHAR * 260)]
pid, dll, export, arg = int(sys.argv[1]), os.path.abspath(sys.argv[2]), sys.argv[3].encode(), int(sys.argv[4], 0)
h = k.OpenProcess(0x1F0FFF, False, pid)
def remote(fn, param):
    t = k.CreateRemoteThread(h, None, 0, fn, param, 0, None)
    k.WaitForSingleObject(t, 10000); c = wt.DWORD(); k.GetExitCodeThread(t, ctypes.byref(c)); return c.value
def find_base():
    for _ in range(100):   # fails with ERROR_BAD_LENGTH (24) while the process is loading modules: Microsoft says to try again
        snap = k.CreateToolhelp32Snapshot(0x18, pid); err = ctypes.get_last_error()
        if snap != wt.HANDLE(-1).value: break
        if err != 24: sys.exit(f"module list of {pid}: error {err}")
        time.sleep(0.05)
    else: sys.exit(f"module list of {pid}: still error 24")
    me = ME(); me.dwSize = ctypes.sizeof(ME)
    ok = k.Module32FirstW(snap, ctypes.byref(me))
    while ok:
        if me.path.lower() == dll.lower(): k.CloseHandle(snap); return me.base
        ok = k.Module32NextW(snap, ctypes.byref(me))
    k.CloseHandle(snap); return None
base = find_base()
if not base:
    data = (dll + "\0").encode("utf-16le")
    mem = k.VirtualAllocEx(h, None, len(data), 0x3000, 0x04)
    k.WriteProcessMemory(h, mem, data, len(data), None)
    got = remote(k.GetProcAddress(k.GetModuleHandleW("kernel32.dll"), b"LoadLibraryW"), mem)
    base = find_base()
    if not base: sys.exit(f"{dll} is not in {pid}; LoadLibraryW returned 0x{got:x}")
    print(f"loaded {os.path.basename(dll)} into {pid} at 0x{base:x}")
local = ctypes.WinDLL(dll)   # DllMain finds no wwlib here: stays inert
off = k.GetProcAddress(local._handle, export) - local._handle
print(f"{export.decode()}(0x{arg:x}) in {pid} returned {remote(base + off, arg)}")

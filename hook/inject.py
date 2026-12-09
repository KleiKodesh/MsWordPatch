# inject.py <pid> <dll> : load a DLL into a running process (CreateRemoteThread + LoadLibraryW)
import ctypes, sys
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
pid, dll = int(sys.argv[1]), sys.argv[2]
h = k.OpenProcess(0x1F0FFF, False, pid)
if not h: sys.exit(f"OpenProcess failed {ctypes.get_last_error()}")
data = (dll + "\0").encode("utf-16le")
mem = k.VirtualAllocEx(h, None, len(data), 0x3000, 0x04)
k.WriteProcessMemory(h, mem, data, len(data), None)
lla = k.GetProcAddress(k.GetModuleHandleW("kernel32.dll"), b"LoadLibraryW")
t = k.CreateRemoteThread(h, None, 0, lla, mem, 0, None)
k.WaitForSingleObject(t, 10000)
code = wt.DWORD(); k.GetExitCodeThread(t, ctypes.byref(code))
print(f"injected into {pid}: LoadLibraryW returned 0x{code.value:x} (low 32 bits; 0 = failed)")

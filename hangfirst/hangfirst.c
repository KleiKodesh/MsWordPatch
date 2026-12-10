// hangfirst.dll - research hook: per-line start indent through Line Services.
// Word calls MSLS70!PTLS7::LsCreateLine once per line (FINDINGS case 4):
//   LsCreateLine(lscontext*, lsparaclient const*, lspap const*, lspappres const*, long cp, lslinerestr const*,
//                lsbreakrecline const* brkIn, lsbreakrecline** brkOut, lslinfo*, CLsLine**)
// lspap +0x24 = start (left) indent, +0x20 = first-line indent. Lines after the first (brkIn != NULL) get a copy of the
// lspap with +0x24 increased. Hooked through WWLIB's delay-import slot for LsCreateLine (no code patched).
#include <windows.h>

typedef unsigned __int64 Q;
typedef LONG (*PFN)(Q,Q,Q,Q,Q,Q,Q,Q,Q,Q);
static PFN g_real;
static volatile LONG g_twips = 720;            // extra start indent for non-first lines (research: fixed)
static volatile LONG g_calls, g_changed, g_all;
#define SLOT_RVA 0x3246ad0                      // WWLIB!__imp_?LsCreateLine@PTLS7@@...
#define LOADTHUNK_RVA 0x17a9a88                 // WWLIB!__imp_load_?LsCreateLine@PTLS7@@... (slot value before first call)
static const char kName[] = "?LsCreateLine@PTLS7@@YAJPEAUlscontext@1@PEBVlsparaclient@1@PEBUlspap@1@PEBUlspappres@1@JPEBUlslinerestr@1@PEBUlsbreakrecline@1@PEAPEAU71@PEAUlslinfo@1@PEAPEAVCLsLine@1@@Z";
#define PAPCOPY 0x200

static LONG Hook(Q ctx, Q pc, Q pap, Q pres, Q cp, Q restr, Q brkIn, Q brkOut, Q linfo, Q line) {
    InterlockedIncrement(&g_calls);
    if ((brkIn || g_all) && pap && g_twips) {
        __declspec(align(16)) BYTE copy[PAPCOPY];
        memcpy(copy, (void*)pap, PAPCOPY);
        LONG dtab = *(LONG*)(copy + 0x34);       // default tab: tells the unit (page layout 204.8/twip, screen ~1/10)
        LONG add = dtab > 0x1000 ? (LONG)(g_twips * 204.8) : g_twips * 0x46 / 720;
        *(LONG*)(copy + 0x24) += add;
        InterlockedIncrement(&g_changed);
        return g_real(ctx, pc, (Q)copy, pres, cp, restr, brkIn, brkOut, linfo, line);
    }
    return g_real(ctx, pc, pap, pres, cp, restr, brkIn, brkOut, linfo, line);
}

__declspec(dllexport) int WINAPI HangFirstConfigure(int twips) { InterlockedExchange(&g_twips, twips); return g_real != NULL; }
__declspec(dllexport) int WINAPI HangFirstAll(int all) { InterlockedExchange(&g_all, all); return 1; }
__declspec(dllexport) int WINAPI HangFirstCount(int changed) { return changed ? g_changed : g_calls; }

static BOOL Install(void) {
    BYTE* wwlib = (BYTE*)GetModuleHandleW(L"wwlib.dll");
    HMODULE ls = LoadLibraryW(L"msls70.dll");
    if (!wwlib || !ls) return FALSE;
    FARPROC real = GetProcAddress(ls, kName);
    if (!real) return FALSE;
    Q* slot = (Q*)(wwlib + SLOT_RVA);
    Q cur;
    __try { cur = *slot; } __except (EXCEPTION_EXECUTE_HANDLER) { return FALSE; }
    if (cur != (Q)real && cur != (Q)(wwlib + LOADTHUNK_RVA)) return FALSE;   // unknown build: stay inert
    g_real = (PFN)real;
    DWORD old;
    if (!VirtualProtect(slot, 8, PAGE_READWRITE, &old)) { g_real = NULL; return FALSE; }
    InterlockedExchange64((volatile LONG64*)slot, (LONG64)(Q)Hook);
    VirtualProtect(slot, 8, old, &old);
    return TRUE;
}

BOOL WINAPI DllMain(HINSTANCE h, DWORD reason, LPVOID reserved) {
    (void)reserved;
    if (reason == DLL_PROCESS_ATTACH) { DisableThreadLibraryCalls(h); Install(); }
    return TRUE;
}


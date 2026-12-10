// hangfirst.dll - "window" hanging indent: only lines 2..1+k of a paragraph are indented.
// The paragraph carries a normal hanging indent (left = W, first = -W). Word decides per line whether it is the first
// line in WWLIB!ApplyPapToLine / ApplyPapToLineLegacy: cp == first-line cp -> set bit 7 of lslinerestr+0x20
// (FINDINGS case 4), and Line Services then adds the first-line indent (-W). We also set that bit on every line AFTER
// the window, so those lines get -W too and run full width. Without this DLL the file shows a plain hanging indent.
#include <windows.h>

typedef unsigned __int64 Q;
typedef void (*PFN7)(Q,Q,Q,Q,Q,Q,Q);
typedef void (*PFN9)(Q,Q,Q,Q,Q,Q,Q,Q,Q);
static PFN7 g_orig;      // ApplyPapToLine(FLILS*, GRFLO, lslinerestr*, long cp, long, lspap const*, DYY*)
static PFN9 g_origLeg;   // ApplyPapToLineLegacy(FLILS*, GRFLO, lslinerestr*, long cp, long, long, bool*, lspap*, DYY*)
static volatile LONG g_window = 1;               // k: lines indented after the first; 0 = off
static volatile LONG g_calls, g_flagged;
#define RVA_APL    0x19f7e10
#define RVA_APLLEG 0x00510a8
static const BYTE kPrologue[16] = { 0x48,0x89,0x5c,0x24,0x10, 0x55, 0x56, 0x57, 0x41,0x54, 0x41,0x55, 0x41,0x56, 0x41,0x57 };
#define FIRSTLINE_BIT 0x80

// Per-thread paragraph state: first-line cp and the first k line-start cps after it.
#define KMAX 8
static __declspec(thread) LONG t_first = -1, t_n, t_cps[KMAX];

// Pure decision, exported for unit tests. Returns 1 when the line must be marked "first line" (full width).
// isFirst: Word already marked it. hanging: lspap first-line indent < 0. State is passed in/out explicitly.
__declspec(dllexport) int HangFirstDecide(int window, int isFirst, int hanging, LONG cp, LONG* first, LONG* n, LONG* cps) {
    if (isFirst) { *first = cp; *n = 0; return 0; }
    if (window <= 0 || !hanging || *first < 0 || cp <= *first) return 0;
    if (window > KMAX) window = KMAX;
    // keep the `window` smallest line-start cps after the first line (lines are formatted in order, re-formats repeat)
    for (LONG i = 0; i < *n; i++) if (cps[i] == cp) return 0;          // a window line seen before
    if (*n < window) {
        LONG i = *n;
        while (i > 0 && cps[i - 1] > cp) { cps[i] = cps[i - 1]; i--; }
        cps[i] = cp; (*n)++;
        return 0;                                                       // still inside the window
    }
    return cp > cps[*n - 1];                                            // after the window: full width
}

// Marker: left = W + 2k twips, first = -W (k = window lines, 1..3). Returns k, 0 = not a window paragraph.
// lspap units differ per path: page layout 204.8 per twip; the other path ~0.097 per twip (marker rounds away there).
__declspec(dllexport) int HangFirstWindowOf(LONG left, LONG first) {
    if (first >= 0) return 0;
    LONG extra = left + first;                       // = 2k twips in lspap units
    if (extra <= 0) return 0;
    double perTwip = left > 5000 ? 204.8 : 140.0 / 1440.0;
    double twips = extra / perTwip;
    int k = (int)(twips / 2.0 + 0.5);
    if (k < 1 || k > 3 || twips > 2.0 * k + 0.6 || twips < 2.0 * k - 0.6) return 0;
    return k;
}

static void After(Q restr, Q pap, LONG cp, int kPre) {
    InterlockedIncrement(&g_calls);
    if (!restr || !pap) return;
    DWORD* flags = (DWORD*)(restr + 0x20);
    int k = g_window ? kPre : 0; (void)pap;
    if (HangFirstDecide(k, (*flags & FIRSTLINE_BIT) != 0, k > 0, cp, &t_first, &t_n, t_cps)) {
        *flags |= FIRSTLINE_BIT;
        InterlockedIncrement(&g_flagged);
    }
}

static volatile LONG g_probe;   // research: add this (lspap units) to the per-line lspap copy's left indent, non-first lines
__declspec(dllexport) int WINAPI HangFirstProbe(int v) { InterlockedExchange(&g_probe, v); return 1; }
static void Probe(Q pap, LONG cp) {
    if (g_probe && pap && HangFirstWindowOf(*(LONG*)(pap + 0x24), *(LONG*)(pap + 0x20)) && cp > t_first && t_first >= 0)
        *(LONG*)(pap + 0x24) += g_probe;
}

static void Hook(Q a1, Q a2, Q a3, Q a4, Q a5, Q a6, Q a7) {
    int k = a6 ? HangFirstWindowOf(*(LONG*)(a6 + 0x24), *(LONG*)(a6 + 0x20)) : 0;
    Probe(a6, (LONG)a4);
    g_orig(a1, a2, a3, a4, a5, a6, a7);
    After(a3, a6, (LONG)a4, k);
}
static void HookLeg(Q a1, Q a2, Q a3, Q a4, Q a5, Q a6, Q a7, Q a8, Q a9) {
    int k = a8 ? HangFirstWindowOf(*(LONG*)(a8 + 0x24), *(LONG*)(a8 + 0x20)) : 0;
    Probe(a8, (LONG)a4);
    g_origLeg(a1, a2, a3, a4, a5, a6, a7, a8, a9);
    After(a3, a8, (LONG)a4, k);
}

__declspec(dllexport) int WINAPI HangFirstConfigure(int window) { InterlockedExchange(&g_window, window); return g_orig != NULL; }
__declspec(dllexport) int WINAPI HangFirstCount(int flagged) { return flagged ? g_flagged : g_calls; }

static void* HookAt(BYTE* target, void* hook, void** orig) {
    __try { if (memcmp(target, kPrologue, sizeof kPrologue) != 0) return NULL; }
    __except (EXCEPTION_EXECUTE_HANDLER) { return NULL; }
    BYTE* tr = (BYTE*)VirtualAlloc(NULL, 64, MEM_COMMIT | MEM_RESERVE, PAGE_EXECUTE_READWRITE);
    if (!tr) return NULL;
    memcpy(tr, target, 16);
    tr[16] = 0xFF; tr[17] = 0x25; *(DWORD*)(tr + 18) = 0;
    *(ULONG_PTR*)(tr + 22) = (ULONG_PTR)(target + 16);
    DWORD old;
    VirtualProtect(tr, 64, PAGE_EXECUTE_READ, &old);
    *orig = tr;                                   // set before the jump goes live
    BYTE patch[16]; patch[0] = 0xFF; patch[1] = 0x25; *(DWORD*)(patch + 2) = 0;
    *(ULONG_PTR*)(patch + 6) = (ULONG_PTR)hook; patch[14] = 0x90; patch[15] = 0x90;
    if (!VirtualProtect(target, 16, PAGE_EXECUTE_READWRITE, &old)) return NULL;
    memcpy(target, patch, 16);
    VirtualProtect(target, 16, old, &old);
    FlushInstructionCache(GetCurrentProcess(), target, 16);
    return tr;
}

static void Install(void) {
    BYTE* wwlib = (BYTE*)GetModuleHandleW(L"wwlib.dll");
    if (!wwlib) return;
    // both prologues must match before either is patched
    __try {
        if (memcmp(wwlib + RVA_APL, kPrologue, 16) || memcmp(wwlib + RVA_APLLEG, kPrologue, 16)) return;
    } __except (EXCEPTION_EXECUTE_HANDLER) { return; }
    HookAt(wwlib + RVA_APLLEG, (void*)HookLeg, (void**)&g_origLeg);
    HookAt(wwlib + RVA_APL, (void*)Hook, (void**)&g_orig);
}

BOOL WINAPI DllMain(HINSTANCE h, DWORD reason, LPVOID reserved) {
    (void)reserved;
    if (reason == DLL_PROCESS_ATTACH) { DisableThreadLibraryCalls(h); Install(); }
    return TRUE;
}


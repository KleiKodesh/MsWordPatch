# MsWordPatch — patching Word/Office internals

Research and patches for bugs inside Word/Office (64-bit Microsoft 365, C2R). Write in English.

**Read `FINDINGS.md` first.** It is the full record of the first case (Hebrew numbering stops at 392): the call chain, the
Office internals already mapped (MSO number formatting, the numeral manager, Word's numbering callers), what worked, and
what wasted time. Reuse what it maps before researching again. Follow its format for every new bug: add a new section,
with status labels (VERIFIED / OBSERVED / DEAD END) and a dated log.

## Rules
- Record every finding, how it was reached, and every dead end in FINDINGS.md *before* reporting. Copy each script you use into `tools\` (or the patch's folder).
- Temp output (logs, dumps, .out/.txt, renders, test docs, PDFs, PNGs) goes to your session scratchpad, never the repo. Only scripts, source and FINDINGS.md live here.
- Every script prints progress live, step by step. No silent long runs.
- Only stop processes you started, by PID. Never kill WINWORD/cdb by name: other sessions run their own.
- A stray WINWORD you did not start (hidden, holding files or old): ask the other sessions (ListAgents / SendMessage) whether it is theirs. If no session claims it, stop it by PID (user, 2026-12-10). Never stop a visible Word: that is the user's.
- Get your own Word's PID from its window: dot-source `tools\ownword.ps1`, `$wpid=Get-OwnWordPid $w`. Never "the newest WINWORD": other sessions start Word at the same moment (that killed another session's test, 2026-12-10).
- Never touch the user's open Word. Test in a hidden Word you start (`New-Object -ComObject Word.Application`, `Visible=$false`). Use a visible Word only when the user asks to see it.
- A patch must never change Office files on disk. Patch in memory, from a DLL loaded into Word (KleiKodesh's VSTO add-in loads it at startup).
- Work from traced facts, not guesses from function names. Confirm in code (offsets) or live.

## Fast path (do these in order; each step is minutes)
1. **Reproduce without Word's UI:** write the test .docx directly as XML (`tools\gen.py`), have a hidden Word update fields, and read results over COM (`tools\render.ps1`). Never use PDF/text extraction.
2. **Find the code by name with public symbols** (no Word running). Example:
   ```
   cdbX64 -z "<dll>" -y "srv*<cache>*https://msdl.microsoft.com/download/symbols" -c ".reload /f; x wwlib!*Keyword*; q"
   ```
   Then `uf /c <fn>` lists a function's calls, and `uf <fn>` gives its branches. Follow the chain down one level at a time (wrapper → callee).
   Word = `...\Office16\WWLIB.DLL`. Shared Office code = `...\VFS\ProgramFilesCommonX64\Microsoft Shared\Office16\MSO.DLL`.
   `_imp_load_X` → `_tailMerge_<dll>` tells you which DLL a delay-loaded import comes from.
3. **Read the deciding branch statically**: follow the switch or compare for your input until you reach the failing check.
4. **Confirm live with one cheap step, never a trace:**
   - Read or write memory: hidden Word does the action, then `cdbX64 -pv -p <pid> -cf cmds.txt` (non-invasive, instant). Put the commands in a file; PowerShell mangles inline quotes. Example: `tools\numerals.ps1`, `tools\poke.ps1`.
   - Who calls X: one logging breakpoint, `bp X ".printf ...; ln poi(@rsp); gc"` (`tools\callers.ps1`). Logging breakpoints only; never `gu`/`wt` inside one.
   - Test the fix idea first by poking memory in a throwaway Word.
5. **Patch:** a native C DLL (`hook\hebnum.c` is the template) inline-hooks the function by export ordinal or address.
   It verifies the exact prologue bytes first and stays inert on any other build. A 14-byte `jmp [rip]` points to the hook; the trampoline is the copied prologue plus a jump back.
   Context (who called) = `RtlCaptureStackBackTrace` + a unique byte signature at the caller's call site.
   Export a pure function so the logic can be unit-tested without Word (`hook\unittest.py`).
6. **Verify:** check output identical to Word where Word was right (`hook\verify.ps1`). Measure speed in separate fresh processes, alternating order, median of 9 (`hook\timing.ps1`), on a quiet machine: background load swings results by up to 2.5×.

## Dead ends (don't repeat)
- Byte-scanning binaries for constants or tables: false positives, and limits are often data (392 was a value in Office's culture data, not code).
- `wt` / single-stepping / a breakpoint on every block: minutes with no result.
- Calling Office internals bare from Python (ctypes): they need Office's culture data / managers, so they return 0.
- Decoding Office's compressed data files (Cultures\OFFICE.ODF) to change data: read the loaded objects from memory instead.

## Tools
- WinDbg (winget `Microsoft.WinDbg`): `%LOCALAPPDATA%\Microsoft\WindowsApps\cdbX64.exe`. Symbol cache: any scratch folder.
- MSVC: `C:\Program Files\Microsoft Visual Studio\18\Community` (`hook\build.cmd` runs vcvars64 + cl).
- Injection for tests only: `hook\inject.py <pid> <dll>` (CreateRemoteThread + LoadLibraryW).
- Shipping: KleiKodesh repo, `KleiKodeshVsto\DocDesign\DocDesignTaskPane`: one DLL with all patches, `Native\WordPatches64.dll`, and the same for
  32-bit Word, `WordPatches32.dll` (`Native\build.cmd` builds both). Sources: `*\native\*.c`; each hooks when its own `...Configure` / `...Remote` is first
  called, so injecting the DLL alone changes nothing. Never commit a DLL not built from the committed sources (word-check.yml builds them: artifact `patches`).
  Find files beside the add-in with `Assembly.CodeBase`, never `Location` (VSTO shadow-copies assemblies).
  End-to-end check through the registered add-in: `hook\addintest.ps1`.

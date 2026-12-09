# Word Hebrew numbering bug (stops at 392 / שצב) — research log

Environment: Microsoft 365 Click-to-Run, Word/MSO build 16.0.20625 (WWLIB.DLL 16.0.20625.20174), Windows 11 x64.
Tools: WinDbg `cdbX64.exe` (installed via winget), Microsoft public symbols (msdl) for WWLIB.pdb and MSO.pdb, Python.
Scripts are in `tools\`. Status labels: **VERIFIED** = seen in code and confirmed live; **OBSERVED** = seen live only;
**DEAD END** = tried, did not work.

## 1. Symptom — VERIFIED (tools\gen.py, render.ps1, render2.ps1)
The docx test files are written directly as XML (gen.py), not by Word. A hidden Word (COM) then updates the fields and
reads each result directly.
- `SEQ`, `=` and `PAGE`/`PAGEREF` fields with `\* hebrew1`: 1–392 are correct; from 393 on, the field shows
  "שגיאה! אין אפשרות לייצג את המספר בתבנית שצוינה." ("Error! Number cannot be represented in specified format").
- `\* hebrew2` (alphabetic: one ת per full round of 22 letters, then a letter) fails the same way from 393.
- Footnotes with `numFmt hebrew1` (read through NOTEREF fields): correct up to 392, an **empty** mark from 393.
- mitmachim.top knows it as "באג שצג" (topic 33221, Dec 2021). It confirms the symptom only; no cause, version, or
  Microsoft reply is given there.

## 2. Call chain — VERIFIED (static disassembly + live breakpoint logging)
```
WWLIB!CchInsertLongNfc(…, n, nfc)          nfc: 45 = hebrew1, 47 = hebrew2, 2 = roman, 0 = arabic
 └ WWLIB!CchLongToRgxchNfc(n, buf, nfc …)   thin wrapper
   └ MSO!MsoCchFormatLongNfc(long n, wchar_t* buf, int nfc, int cch, WORD lid, int flags)   export ordinal 12096
       ├ +0xC4  : checks that nfc has an "NfcMapping" entry (Oleo culture data)
       └ +0x160 : formatter (RVA 0x4727A0)
           ├ maps nfc to a numeral tag (Numbers_Hebrew1 / Numbers_Hebrew2)
           ├ CMsoNumeralManager::HrGetNumeralByTag → CMsoNumeral object
           ├ +0x89D: n < numeral.min (+0x8)  → return 0
           ├ +0x8A6: n > numeral.max (+0xC) and (flags & 0x10) == 0 → return 0   ← THE 393 FAILURE
           ├ hebrew2 (nfc 47) first writes U+200F (RLM)
           └ CMsoNumeral::HrConvertNumber
```
A return of 0 makes Word show the error text in fields and an empty footnote mark.

How it was found:
1. Static byte scan of WWLIB for 392/393 constants. **DEAD END**: the only `3D 88 01 00 00` was part of a `mov`, not a compare.
2. Public symbols listed number-format functions (`x wwlib!*Nfc*`). A live logging breakpoint showed
   `CchInsertLongNfc → CchLongToRgxchNfc` running for both 392 and 393 with nfc 45.
3. `uf /c` showed that CchLongToRgxchNfc only calls `MSO!MsoCchFormatLongNfc` (delay-load from mso.dll).
4. Static reading of MsoCchFormatLongNfc: the nfc switch path for 45/47 reaches the min/max check at +0x89D/+0x8A6.
- `wt` (watch-trace) of the whole field update. **DEAD END**: far too slow. Reading statically and then narrowing with
  a few live checks is the method to use.
- Calling MsoCchFormatLongNfc (ordinal 12096) or the inner formatter directly from Python with ctypes.
  **DEAD END**: it returns 0 for every format, because the Oleo culture data and numeral manager are not set up outside Office.

## 3. Where 392 comes from — VERIFIED (tools\numerals.ps1)
- `CMsoNumeralManager::m_pnmDefaultInstance` holds the vector of loaded numerals (begin +0x50, end +0x58).
  CMsoNumeral layout: +0x4 (another value set to max), +0x8 min, +0xC max, +0x60 flag, +0x68 tag pointer, +0x70 tag length.
- Numerals are built by `CMsoNumeral::HrLoadNmbDataFromOdf`. It reads keyed values (Power, Separator, Sublevel,
  patterns, dictionary) through `MsoOleoHrGetDataValuesRef`, from Office culture data in
  `...\Microsoft Shared\Office16\Cultures\OFFICE.ODF`. That file is a resource-only PE with compressed data, so the keys
  are not visible as text.
- Live read from a hidden Word (non-invasive attach after formatting a hebrew1 field):
  ```
  Numbers_Hebrew1  min=1  max=392
  Numbers_Hebrew2  min=1  max=392
  ```
  **392 is a data value in Office's Hebrew numeral definitions, not a constant in the code.**

## 4. Raising max in memory — OBSERVED (tools\poke.ps1; throwaway hidden Word, no files changed)
With max set to 999999 in memory:
- hebrew1: 393–399 are correct (שצג…שצט). 400, 500, 600–1000 and 5000 give the error. 401 → א, 499 → צט, 1393 → שצג,
  5787 → פז (all wrong).
- hebrew2: correct to 394, then it starts over after 17 repeated ת.

So the definition itself has no ת (400) and no thousands. Raising the limit is **not** a fix: the conversion for
nfc 45/47 has to be replaced.

## 5. Patch plan
Option 1 (chosen, in progress): hook `MSO!MsoCchFormatLongNfc` in the Word process. For nfc 45/47 our code produces the
gematria (ת…, תק…, thousands, ט״ו/ט״ז, and hebrew2 rules); every other nfc goes to the original function. No Office files
are changed. Must not slow Word down.
Option 2 (fallback): rewrite the Hebrew definitions in OFFICE.ODF. This needs its compression decoded, touches a signed
file, and Office updates would overwrite it.

## Working methods — what worked and what did not
Worked (in order of payoff):
- **Public symbols + static reading** (`cdb -z <dll>` with msdl symbols; `x` to list names, `uf /c` for a function's
  calls, `uf` for its branches). This found the call chain, the MSO function and the min/max check without running Word.
  It was the biggest win.
- **Following the code down one level at a time** (wrapper → callee → helper) instead of searching the whole binary.
- **One quick live check per question**: a hidden Word formats one field, then cdb attaches *non-invasively* (`-pv`),
  reads or writes memory and detaches. No breakpoints, no waiting. This read max=392 and ran the "raise max" test in seconds.
- **Test files written directly as docx XML**, with results read straight from Word fields over COM (not PDF text).
- **Short, single-purpose scripts that print every step live.**

Did not work / wasted time:
- **Static byte-pattern scans** for constants (392/393, Hebrew letter tables). They gave false positives (a `mov`
  that looked like `cmp`) and missed data-driven limits.
- **Brute live tracing**: `wt` (watch-trace) of a whole field update, or a breakpoint on every basic block. Far too
  slow (minutes with no result), and it got interrupted. Narrow statically first and only then check live.
- **Breakpoint commands with `gu`** inside cdb event handlers: the debugger skips them ("commands were skipped").
- **Guessing function roles from names** without confirming in code (the user stopped this: work from traced facts).
- **Calling Office internals bare from Python** (ctypes): they need Office's culture data and numeral manager set up,
  so they return 0.
- **Exporting to PDF and extracting text** to read results: indirect and fragile. Read field results over COM instead.
- **Process hygiene**: never kill Word/cdb by name (other sessions run their own). Only stop PIDs this work started.

## 6. Hook (option 1) — hook\hebnum.c, inject.py, verify.ps1, timing.ps1
- hebnum.dll inline-hooks `MsoCchFormatLongNfc`, found by ordinal 12096. It first checks the 15-byte prologue
  (`48 89 5C 24 20 55 56 57 48 81 EC 40 02 00 00`) and does nothing on any other build.
  nfc 45/47 are produced by the DLL; all other formats go to the original function.
- Test-loaded into a hidden Word with CreateRemoteThread(LoadLibraryW). This is for testing only; no permanent loader yet.
- **Correctness — OBSERVED (verify.ps1):** 1–392 are identical to Word's own output (0 differences, hebrew1 and hebrew2).
  Above that: 393 שצג, 400 ת, 415 תטו, 500 תק, 900 תתק, 999 תתקצט. roman is unchanged.
- Open issue: thousands carry no mark (1000 → "א", 5787 → "התשפז"), so 1000 looks the same as 1. A thousands
  convention has to be chosen. hebrew2 still falls back to Office (the error) when more than ~510 ת would be needed (5787).
- **Speed — VERIFIED no slowdown** (timing.ps1, re-run on a quiet machine, alternating order, 9 updates of 392 fields):
  hooked 817 / 922 ms vs plain 866 / 906 ms. The earlier gap (hooked 8692 / 3327 vs plain 6537 / 2222 ms) came from
  background load on the PC (±2.5× noise within the same mode), not from the hook.

## 7. Who calls the converter — VERIFIED (tools\callers.ps1, one logging breakpoint, nfc 45)
Every call reaches MSO through `wwlib!CchLongToRgxchNfc+0x73`. One level up, the context shows:
| Caller of CchLongToRgxchNfc | Context |
|---|---|
| `CchInsertLongNfc+0x60` | fields (`=`, SEQ…) |
| `CchXchFootnote+0xbf` | footnote / endnote marks |
| `CxchPgnFromDocDocMomCpMom+0x296` | page numbers (PAGE in headers) |
| `FUpdateStatusBar+0x236` | status bar page display |
So a separate footnote style is possible, but the hook must look 2 frames up (e.g. RtlCaptureStackBackTrace) and
recognise CchXchFootnote's return site. Public symbols are not available on users' machines, so this needs a
per-build offset or a byte-signature check.

## 8. Hebrew numeral conventions — research (agent, main source en.wikipedia.org/wiki/Hebrew_numerals)
- 15/16 are always ט״ו / ט״ז (in use since the Middle Ages; י״ה / י״ו are obsolete).
- Marks: gershayim before the last letter (שצ״ג); geresh after a single letter (ה׳); Unicode U+05F3/U+05F4 or ASCII ' ";
  or no marks (common for chapters, pages and footnotes).
- Reordering to avoid bad words (customary; no source for a complete list): 270 ער, 272 ערב, 274 עדר, 298 רחצ,
  304 דש, 344 שדמ, 670 תער, 698 תרחצ, optionally 744 תשדמ. Only ער and דש are applied consistently.
- 500–999: repeated ת (ת״ק … תתקצ״ט) is standard; final letters ך ם ן ף ץ = 500–900 are rare (kabbalistic).
- Thousands: letter + geresh (ה׳תשפ״ז, standard); same with a space (ה׳ תשפ״ז); thousands dropped (תשפ״ז, years);
  the word written out (אלף שצ״ג, ה׳ אלפים); 1,000,000 as a word.
- Lists: gematria continuation (כ״ג) is most common in seforim; Word's hebrew2 is alphabetic, with one ת per round of 22.
- Seforim styles to note: brackets (א) [א] א) א., daf/amud ע״א/ע״ב or ב. / ב:.

## 9. Integration into KleiKodesh (KleiKodeshVsto\DocDesign\DocDesignTaskPane\HebrewNumbering\)
- native\hebnum.c (+ build.cmd, prebuilt hebnum.dll, unittest.py): settings through `HebnumConfigure(enabled, marks,
  footnoteMarksNone, taboo, thousands, alphabetic)`; a pure `HebnumFormat` export for tests. Footnote marks are recognised
  by the bytes before CchXchFootnote's call (`44 8B CD 0F 48 CE 66 89 44 24 20 E8`, unique in WWLIB; looked up 2 frames
  up with RtlCaptureStackBackTrace). Final letters were left out (user's decision).
- unittest.py: every option passes (0 failures). verify.ps1 with the new DLL: 1–392 match Word exactly.
- HebrewNumberingFix.cs: `Load()` from ThisAddIn_Startup (64-bit only), LoadLibrary beside the assembly, `Apply()` sends
  the registry settings (KleiKodesh\DocDesign\HebNum*). HebrewNumberingViewModel + a "מספור עברי" section in
  DocDesignView: on/off, marks, footnote marks none, thousands, avoided combinations, alphabetic style. Every change
  saves, applies, updates Hebrew fields in all stories and repaginates.
- The DocDesignTaskPane library builds; hebnum.dll is copied as content.
- **Gotcha, VERIFIED:** VSTO shadow-copies add-in assemblies to a cache folder, so `Assembly.Location` has no hebnum.dll
  beside it and LoadLibrary failed silently. Use `new Uri(Assembly.CodeBase).LocalPath`. After that fix, a hidden Word
  with the registered add-in (bin\Release) loads hebnum.dll by itself: 393 שצג, 500 תק, 5787 ה׳תשפז (hook\addintest.ps1).
- **Pane test, VERIFIED (hook\panetest.ps1, UI Automation):** every combo option, on/off and reset change field results live.
- **Footnote marks were stale, VERIFIED:** a fresh Word with gershayim saved draws footnote marks שצ״ב (hook\fnfresh.ps1),
  but a live setting change did not redraw them (Repaginate is not enough). Fix: RefreshActiveDocument toggles each
  section's Hebrew footnote/endnote NumberStyle away and back (one custom undo record). Now redraws live.
- **"No marks in footnotes" never applied, VERIFIED:** the fixed `RtlCaptureStackBackTrace(2,1)` depth missed
  CchXchFootnote's return site. Fix: scan the first 5 frames for the signature (hook\fnfresh-none.ps1 now plain שצב).
- **Screenshots: window-only (hook\shotwin.ps1, PrintWindow).** Never CopyFromScreen: a covered test window captured
  another window from the user's screen. PrintWindow output of RTL Word is mirrored and the WPF pane is black; fine for checks.

- **QA review (Fable agent, read-only), 2026-12-09.** Fixed: refresh only when the patch is active; whole refresh is
  one undo record, and a failing field doesn't stop it; settings snapshot once per call (race could overrun tmp);
  `buf[0]=0` when the buffer is too small. OPEN: build check is only the 15 generic prologue bytes (add deeper bytes or
  the MSO version); the hook is written without suspending other threads; taboo is skipped in repeat-ת mode at 1000+;
  above the limits (hebrew1 > 999,999, repeat-ת > 200,399) Office's error returns; with geresh thousands, 1 and 1000
  both show א׳ (the convention the user chose).

## 10. Real output, not only screen — VERIFIED for PDF (hook\printtest.ps1, pdftext.py), 2026-12-10
- Hidden Word + hebnum.dll; one doc with `=` fields, a hebrew1 list (390–401), footnotes from 500, PAGE in the footer
  from 500. `SaveAs2(…, 17)` PDF text (pypdf): PG תק; fields שצג / תק / ה׳תשפז; list … שצט ת תא תב; footnote marks
  in text and in the notes תק / תקא. Same as COM. The hook changes the stored/laid-out text, so any output path uses it.
- **Gotcha:** the registered KleiKodesh add-in loads hebnum.dll in every new Word, so a "no hook" run is not a baseline.
- **Gotcha:** list `StartAt` above 392 is refused for hebrew1 (0x800A1200); start lower and count past it.
- `ExportAsFixedFormat` and `PrintOut` to "Microsoft Print to PDF" (WordBasic FilePrintSetup, DoNotSetAsSysDefault)
  both hung in hidden Word. **Print to a real driver: not verified.** Nothing reached any print queue; default printer
  unchanged.

## 11. List "start at" above 392 — VERIFIED fixed (hook\starttest.ps1), 2026-12-10
- Symptom: `ListLevel.StartAt` > 392 for hebrew1/hebrew2 fails (0x800A1200); footnote and page StartingNumber accept 5787.
- Chain (static `uf`, public symbols): `WWLIB!NValidateNfcNStartAt` → `OurNfcFirstLast` (caps last at 0x7FFF) →
  `MSO!MsoNfcFirstLast` (export ordinal 42491, `void (int nfc, int* first, int* last, DWORD)`). It returns Office's
  range, 1..392 for nfc 45/47 (same culture data as section 3); the start value is clamped into it.
- Fix in hebnum.c: second inline hook on ordinal 42491 (16-byte prologue `48 89 5C 24 08 55 56 57 41 56 41 57 48 83 EC 20`,
  checked first). After the original, nfc 45 → last 32767 (Word's limit for every format); nfc 47 Word-style → 999
  (one ת per 22: 5787 would be 264 letters, which overflows Word's list buffer and shows nothing); 47 gematria → 32767.
  Install() now uses one InlineHook() helper for both hooks.
- Result: hebrew1 393 שצג … 5787 ה׳תשפז, 32767 לב׳תשסז; 32768 refused (as Word does). hebrew2 999 OK, 1000 refused.
  unittest.py 0 failures.
- **Gotcha:** the add-in's bin\Debug\hebnum.dll is locked by any open Word; rename it aside, then copy (the running
  Word keeps its mapped copy).

## Log
- 2026-12-10: list start-at limit fixed (section 11).
- 2026-12-10: PDF output verified (section 10).
- 2026-12-09: sections 1–4 found; option 1 chosen.
- 2026-12-09: hook built and verified correct; speed comparison inconclusive (section 6). Work paused by user.
- 2026-12-09: integration; pane test passes; footnote redraw and footnote-context fixes (section 9).

---
# Case 2: run-in footnotes (הערות ברצף) — research log
Goal: lay out all of a page's footnotes as one run-in paragraph (notes follow each other on the same line), in 1 or 2
columns, with an on/off toggle in KleiKodesh (same loader as hebnum).
Also wanted: a setting for the gap between footnote columns (Word has no option for it).
Both the toggle and the gap setting go into the KleiKodesh VSTO task pane.

## 1. First symbol survey — OBSERVED (cdb -z WWLIB.DLL, `x wwlib!*Ftn*`)
- Word already has footnote columns: `HrOamFtnGetLayoutColumns` (Footnote Options → Columns, Word 2013+). So 2 columns
  may come from Word itself; only the run-in flow is missing.
- Also present: `BinaryDocumentProperties::GetFtnLayoutLikeWW8` (a compatibility flag for footnote layout).
- The page/footnote layout itself is probably in the page layout engine, not in functions named *Ftn*. Next: find it.

## 2. Footnote column gap — VERIFIED (static `uf` + runin\colinfo.ps1, logging breakpoints)
- The page layout engine (PTLS7, client callbacks in WWLIB named `Fserr*`) asks Word for the footnote columns through
  `wwlib!FserrGetFootnoteColumnInfo(fsclient*, fsnameclient*, flags, maxCols, out fswdir*, out fscolinfo[] , out int* n)`
  (args 6/7 at entry rsp+0x30/+0x38). It returns at +0x10A.
- With footnote columns on (TLS flag +0x8EA0), it computes gap = max(720 twips, DxaEvenColWidthSpace(...)) and fills
  n entries of {int gapBefore, int width}, in layout units = twips * res/1440, where res = fsclient+0x140
  (+0x144 when flags & 2).
- Live, text width 8286 twips: 1 col {0,1696973}; 2 cols {0,774758},{147457,774758}; 3 cols {0,467354},{147455,467354},
  {147456,467354}. 204.8 units per twip; gap 147456 = 720 twips. Sum of all = the full width. COM positions agree
  (3 cols: notes at x 399.1 / 248.9 / 98.25 pt, step 150 pt = 114 pt column + 36 pt gap).
- Patch: wrap the function; on return, if n >= 2, set every gapBefore (except the first) to the user's gap and share
  the rest of the width evenly.

## 3. Hidden paragraph marks — DEAD END (runin\hidepm.ps1)
Hiding the paragraph mark at the end of each footnote does not join footnotes: each still starts its own line
(y positions unchanged). Each footnote is a separate block (segment) in the layout engine.

## Log
- 2026-12-09: case opened; first symbol survey.
- 2026-12-09: column gap mapped (section 2); hidden paragraph marks tried (section 3).

# Case 3: Center last line of justified paragraphs (hackless)

Current DocDesign hack (`DocDesign\DocDesignTaskPane\Paragraphs\CenterLastLine.cs`): Distribute alignment + a TAB
typed before each paragraph mark + DefaultTabStop=0 (.docx); fallback = line break + center tab stop. Both change the text.

## Log
- 2026-12-10 OBSERVED (symbols, static): Line Services asks Word how to lay out a paragraph's last line through the callback
  `WWLIB!LserrFGetLastLineJustification(ols*, lsparaclient*, lskjust, int, lskalign, endres, int* pfJustify, lskalign* palignOut)`
  (RVA 0x3fce0). It dispatches to `LSPlus::Callbacks::LserrFGetLastLineJustification` (RVA 0x3fbf0) or `...Old` (RVA 0x13ae470).
  LSPlus version: `*palignOut = lskalign (arg5)`, `*pfJustify = 0`, then sets `*pfJustify = 1` for some lskjust values
  (r8d) when endres (arg6, [rsp+88h]) > 2 / == 5 and a para-client flag `[lsparaclient+0x111]`.
  Patch idea: hook the outer callback, call the original, then for chosen paragraphs force `*pfJustify=0, *palignOut=center`.
  Open: which lskjust value Distribute sends (could be the marker, no paragraph lookup needed); live check next.
  Tool: plain `cdbX64 -z WWLIB.DLL` with `x wwlib!*LastLine*` / `uf`.
- 2026-12-10 VERIFIED (live, `centerlast\lastline.ps1`, one hidden Word per alignment): only Distribute calls the callback
  with `lskjust=1` (16 calls with 4 paragraphs); Center sends `lskalign=1`. Calls seen in every run (kjust 0, align 0/1) are other text, likely UI.
- 2026-12-10 VERIFIED (`centerlast\centerlast.c`, `centerlast\test.ps1`): hook at WWLIB+0x3fce0 (15-byte prologue
  `40 53 55 56 57 48 83 EC 48 41 8B F9 41 8B F0` checked), call original, then if kjust==1 set `*pfJustify=0, *palign=1`.
  Page render (Pages(1).EnhMetaFileBits -> PNG, shot0/shot1.png): without hook the last line is stretched; with hook it is
  centered, same x as a Center paragraph with the same words. Full lines stay distributed.
- DEAD END: `Range.Information(5)` x positions in hidden Word are stale/mixed after relayout (even a Center
  paragraph reads as left-aligned). Render the page to an image instead.
- 2026-12-10: the exit 137 in one injected run was the user stopping the process, not a crash. No crash seen.
- Open: RTL/Hebrew text, tables, multi-column, Distribute paragraphs with one line, speed check, add-in loader + setting.
- 2026-12-10 VERIFIED (`centerlast\addintest.ps1`): wired into the add-in (DocDesignTaskPane\CenterLastLinePatch). Setting CenterLastLineMode (0 tab hack, default; 1 clean). Clean: registered add-in loads centerlast.dll and the Distribute last line renders centered (addin1.png); mode 0: DLL not loaded, Word unchanged (addin0.png).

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

## 12. Safe install + real print attempt, 2026-12-10
- InlineHook now suspends Word's other threads while writing the jump, and gives up (Word untouched) if one of them
  is stopped inside the bytes being replaced. starttest.ps1 and printtest.ps1 pass with it; unittest.py 0 failures.
- Real print (hook\printreal.ps1): hidden Word, `ActivePrinter = "Microsoft Print to PDF"`, `PrintOut` to a file.
  **DEAD END:** hangs (the driver waits on its Save dialog in a hidden Word); the 120 s watchdog stops that Word.
  `ActivePrinter` also changes the Windows default printer: the script restores it, but it did not get there when hung,
  so it was restored by hand. Don't rerun it unattended. PDF via SaveAs2 (section 10) is the verified output path.
- Left as is (QA): a deeper build check than the prologue bytes would switch the patch off on more Office updates.

## Log
- 2026-12-10: thread-safe install; real-print test is a dead end in hidden Word (section 12).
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

## 4. Gap hook — VERIFIED live (runin\ftnlay.c, build.cmd, call.py, gaptest.ps1)
- ftnlay.dll finds FserrGetFootnoteColumnInfo by its first 52 bytes (must be unique in WWLIB's code, else inert),
  hooks it (16-byte prologue), and after the original returns rewrites the columns with the chosen gap
  (pure export `FtnLayColumns`, settings `FtnLayConfigure(gapTwips, runIn)`; gapTwips < 0 = Word's own).
- call.py loads the DLL into a test Word and calls an export there with one argument (CreateRemoteThread).
- Text width 414.3 pt. Second-column x (pt) from COM: 2 cols: Word 323.5, gap 0 → 305.5, 1440 → 341.5, 288 → 312.7;
  3 cols: Word 248.4/398.05, gap 0 → 236.05/373.9, 1440 → 260.25/422.75. All match width/gap arithmetic (±1 pt).

## 5. Run-in: how footnotes reach the layout engine — OBSERVED (static `uf /c`, runin\linelog.ps1)
- Layout engine = MSPTLS70SHARED.DLL (PTLS7). Per main-text line it asks Word `FserrGetNumberFootnotes` /
  `FserrGetFootnotes(client, nmPara, cpFirst, cpLim, …, out nm[], …)` (builds one fsnameclient per footnote from
  FootEndNote::GetCp / GetCpRange), then `FserrGetFootnoteSegment(nmFtn)` → segment, then
  `FserrGetFirstPara`/`FserrGetNextPara` over the segment's paragraphs. Each footnote is its own segment, stacked
  vertically. PTLS has no run-in concept.
- Lines are formatted by `FserrFormatLine(client, paraclient, nm, …)` → FserrFormatLineLegacy or
  FormatLineLSPlus::FserrFormatLine. Stack args 9/11/13 = a vertical position (368640 = 1800 twips for the first main
  line; 0 inside a footnote), args 10/12 = line width (1701069 = full text width). Units: 204.8 per twip.
- Name object (CMNM, `CpCmnm`): cp = [nm+8] + base from [nm]; each footnote line had its own [nm] and [nm+0x10],
  [nm+0xC] looks like an index. Not yet decoded.
- Planned approach ("join line"): for each footnote after the first in a column, start its first line at the end of
  the previous footnote's last line (horizontal offset = width used) and pull it up by one line height; nothing changes
  for the first footnote of a column. Needs: (a) where the line start (ur) is set for a line, (b) a way to overlap
  vertically (negative space before, or the segment's height), (c) a safe way to know the previous footnote's last
  line width at that moment (PTLS may re-format footnotes out of order; text-para cache via FserrGet/SetTextParaCache).

## 6. The endnote run-in hack (VBA add-in) — OBSERVED (static: macro read, runin\notesyms.ps1)
- Source: the "Torani design" Word add-in (STARTUP .dotm), macro module `הערות_ברצף`. Extracted with
  `python -m oletools.olevba --decode` from a copy (never the original).
- Ribbon: menu "הערות ברצף" (customUI) → `RibbonControl.FootnoteSequence`: apply = `הערות_ברצף`; update = remove
  (`הסר_עיצוב_הערות_ברצף`, converts endnotes back to footnotes) then apply again; remove = remove only.
- What it does: (1) inserts a next-page section break at the end of every page, so each page is its own section;
  (2) converts all footnotes to endnotes, endnote location = end of section, restart numbering per section;
  (3) in each section, removes paragraph marks inside each endnote and adds a **style separator**
  (`InsertStyleSeparator` = paragraph mark with vanish + specVanish) after every endnote except the last.
- Why it works: Word asks PTLS for ONE segment for all the endnotes of a section (`FserrGetEndnoteSegment`), so the
  endnotes are one text flow, and specVanish marks join their paragraphs on one line. Footnotes get one segment
  each (`FserrGetFootnoteSegment(nmFtn)`), so no paragraph trick can join them (matches section 3).
- Costs of the hack: one section per page (re-run after every edit), footnotes are no longer footnotes, 2 columns
  must be fixed by hand.
- Idea for the patch (not proven): make the footnotes of one page/column flow as ONE segment, like endnotes, and
  join them with specVanish marks, instead of shifting lines by hand (section 5 plan). Next check: how
  `FserrGetEndnoteSegment` builds its single segment, and whether `FserrGetFootnotes` / `FserrGetFootnoteSegment`
  can hand PTLS one segment covering consecutive footnotes.

## 7. Gap shipped in the VSTO — VERIFIED end to end (runin\addingap.ps1, pdfx.py)
- KleiKodesh repo: `KleiKodeshVsto\DocDesign\DocDesignTaskPane\FootnoteLayout\` (FootnoteLayoutFix.cs loader,
  FootnoteLayoutViewModel.cs, native\ftnlay.c/dll). Loaded from ThisAddIn startup like hebnum.dll; settings in the
  DocDesign registry section (`FtnGapEnabled`, `FtnGapTwips`); UI = Columns tab, "footnote columns": on/off + gap in pt.
  A change re-lays the active document by switching each section's footnote LayoutColumns away and back (one undo record).
- Test through the registered add-in (no injection), 2 footnote columns, gap between column starts (COM / PDF via
  SaveAs2): Word's own 225.75 / 225.7 pt; gap 0 → 207.8 / 207.7; 1" → 243.8 / 243.7. Saved PDF = screen.
- Live change in an open document (runin\livegap.ps1): new gap sent to the loaded DLL → second-column x 320.9 →
  302.9 (gap 0) → 338.9 (1"), already before the LayoutColumns away-and-back step (COM position reads re-lay the
  page); the pane keeps that step so the screen redraws too.
- Dead end: Microsoft Print to PDF from a hidden Word hung (dialog); PDF via SaveAs2 is enough (user, 2026-12-10).

## 8. Run-in, "one segment" route: what a segment is — OBSERVED (static uf; runin\limlog.ps1, segs.out)
- `FserrGetFootnoteSegment(client, nmFtn, out seg)` = `GetNm1(3, [nm+10] doc, CpCmnm(nmFtn), out)`: a segment is only
  a name (kind 3, footnote subdoc, start cp). `FserrGetEndnoteSegment` builds the same kind of name, but with the
  endnote subdoc and the cp of the section's FIRST endnote (CpFirstRef / CpAdvanceRMFtn), and reports one per section.
  So "one segment" only decides where the paragraph walk starts; where it stops is decided while walking.
- Live, 3 footnotes (texts at cp 2/11/20 in the footnote story): Word asks FserrGetFirstPara for segments with start cp
  0, 9, 18 (one per footnote, start = the footnote's own paragraph incl. its mark), then FserrGetNextPara once each,
  which goes through `FserrGetNextPara_FromSegmentInformation` (the newer path) and ends the segment.
  `FCpLimSeg` (the old "segment ends here" test) was NOT called: DEAD END for footnotes on this build.
- Next: read `FserrGetNextPara_FromSegmentInformation` / `GetCaFromCmnmseg` (the segment's cp range comes from the
  segment information). Idea: let footnote N's segment continue into N+1's paragraph and report N+1 as no
  separate segment; then the style-separator / specVanish join would work as it does for endnotes. Risk: page breaks
  (N+1's reference may land on the next page).

## 9. Run-in without touching the document: where Word joins lines — OBSERVED (runin\limlog.ps1)
- User (2026-12-10): no document changes (no style separators / hidden marks): the join must be done by hooks only.
- Not called for footnotes, with or without a style separator: `CpLimParaNoFSpecVanish`, `CLsParagraphFetchLegacy::
  FindStyleSeparator`, `CLsPrefetchedParagraph::FindStyleSeparator` (both overloads).
- Called (logging bps): `FVanishRun(lsparaclient, cp, …)` for runs in each footnote paragraph, and, with a style
  separator inside footnote 1 (separator mark at footnote-story cp 12), `FVanishRun cp=12 → hidden`, then
  `FUnvanishEOP(cp=13)`, `FVanishRun cp=13 → hidden`, `FUnvanishEOP(cp=14)`: the line formatter treats the hidden
  mark as an ordinary hidden run and carries the line on into the next paragraph, inside the same segment. Footnotes 2
  and 3 were still separate segments (FirstPara segcp 13, 23).
- So run-in by hooks needs two things, both in memory: (a) the join: make `FVanishRun` / `FUnvanishEOP` report a
  footnote's last paragraph mark as hidden when run-in is on; (b) one segment for consecutive footnotes on a page, so
  the walk can reach the next footnote's text (segment range from `GetCaFromCmnmseg` in
  `FserrGetNextPara_FromSegmentInformation`), and no separate segment for the joined footnotes.
- Next: one live test of (a)+(b) for footnotes 1-2 in a throwaway Word.

## 10. Poke tests: one segment for two footnotes — VERIFIED; join — not yet (runin\pokeca.ps1, calog.ps1, ca.out, vr.out)
- `GetCaFromCmnmseg(CA* out, client, CMNM* seg)` returns the segment's cp range: out = {cpFirst +0, cpLim +4, doc +8};
  single exit at `+0xf1` (rdi = out). Footnote subdoc kind ([doc+0x90]) = 0x800; for footnotes cpLim comes from
  `FootEndNoteStory::GetCpRange` (its own footnote). Live (3 notes): ranges 0-15, 15-29, 29-43.
- Poke (bp at +0xf1, kind 0x800 and cpFirst 0 → cpLim = footnote 2's lim): footnote 1's segment walks on into
  footnote 2's text. PDF: "Note2 text." drawn twice (inside footnote 1's segment on its own line, and as its own
  footnote); footnote area one line taller. So the segment's paragraph walk is controlled by this one range. VERIFIED.
- `FVanishRun` (single exit +0x144, cp in r14d) is NOT called for an ordinary (not hidden) paragraph mark: forcing
  its answer at footnote 1's mark did nothing (bp never hit). FVanishRun is only asked about runs already flagged
  vanish. DEAD END as the join point.
- Layout paragraph end: `FserrGetCpLimPara(client, CMNM* para, cp, long* outCpLim, …)`, single exit `+0x49`
  (rbx = out, rsi = para CMNM; doc kind at [[rsi+10]+0x90]). Poke (with the segment poke): footnote 1's paragraph
  end 15 → 29 took effect (PL lim=29), but the PDF is unchanged: the line still breaks at footnote 1's mark. The
  line fetcher ends a line on any visible paragraph mark. OBSERVED.
- Hidden runs reach `FVanishRun` only through `LSPlus::Staging::FetchVanishRun+0x13d` (after
  SyncWordChpFromRunProp) or `LserrFetchUntilVisibleCompatClient+0x1de`; the choice that a run is hidden is made
  before, in the run fetch (`LSPlus::Callbacks::LserrFetchRunWithoutSpans`), from the run's CHP. Next target: make
  footnote N's mark run come out as hidden there (in memory), with the segment + paragraph-end pokes.
- Next for the join: (1) where the layout paragraph's limit is set (`FserrGetCpLimParaNew`, called from the next-para
  path) so footnote 1's paragraph does not end at its mark; (2) the mark's CHP at fetch (LSPlus::Staging fetch) so it
  is seen as vanish in memory. Then (3) drop the joined footnote's own segment (FserrGetFootnotes) and (4) keep
  footnotes on their reference's page.

## 11. Join: hiding footnote 1's own mark is enough — Word joins by itself (runin\pokeca.ps1 -Mark hide|sep)
- `-Mark hide`: footnote 1's final paragraph mark set `Font.Hidden = 1` (one document change), hidden text not shown.
  WITHOUT any hook (`-NoPoke`, segment ranges stay 0-15 / 15-29 / 29-43) the PDF draws "Note2 text." on footnote 1's
  line, after "Note1 text.", with footnote 2's mark (pdfout\pokeca-nopoke-hide.png). With the segment poke: the same
  picture (pokeca-poke-hide.png). So Word's line fetch walks past a hidden end-of-footnote mark into the next
  footnote's text even across the segment limit; the segment hook is not needed for the join. VERIFIED (PDF).
- Same reason the endnotes hack works. What remains: footnote 2 is still drawn again as its own footnote (line 2), so
  (1) drop a joined footnote's own segment (FserrGetFootnotes) or give it zero height; (2) keep notes on their
  reference's page; (3) the add-in keeps the marks hidden (new notes, toggle off restores).
- `-Mark sep` (InsertStyleSeparator at the end of footnote 1): same join, but COM showed note 2's text with a leading
  space and the 'y' edit lost; messier than `hide`. Use `hide`.

## 12. Run-in footnotes shipped: hidden marks (add-in) + segment hook (ftnlay.dll) — VERIFIED
- Dropping a footnote from `FserrGetFootnotes`' list (poke at +0x26a → +0x2fe, then the same in a C mid-function
  stub) makes Repaginate fail ("command failed"), no exception: the page formatter needs every referenced footnote.
  A cdb bp at FserrGetFootnotes+0x26a alone also broke Repaginate. DEAD END.
- Emptying the joined footnote's own segment works: at GetCaFromCmnmseg's return, cpFirst = cpLim - 1 leaves a
  blank line (its hidden mark); cpFirst = cpLim leaves nothing (pdfout\empty0.png). VERIFIED.
- The native join (section 11) happens only when the notes are formatted in one batch (references on one line).
  With references on separate lines nothing joins, so the hook also widens the chain's first segment: cpLim runs
  on while the char before cpLim is a hidden mark, using `GetNm1(3, ftnDOD, cp, 0, &nm)` (the segment name, as
  FserrGetFootnoteSegment gets it) + the original GetCaFromCmnmseg for the next note's range. VERIFIED (log).
- Hidden test inside the hook: `XchSafeFetchPdodCp(DOD*, cp, 0, CHP*)` (local CPO, no global fetch state; copies 0x7D8
  bytes of CHP). fVanish = CHP dword 0 bit 16 (hidden mark 0x40018000, plain 0x40008000). VERIFIED (live log).
- ftnlay.dll: inline hook on GetCaFromCmnmseg (60-byte signature, 16-byte prologue), GetNm1 and XchSafeFetchPdodCp by
  signature; all three must match or run-in stays off. Test log only if `ftnlay.log` exists beside the DLL.
- Add-in (DocDesignTaskPane\FootnoteLayout\RunInFootnotes.cs), per document (doc variable KleiKodeshRunInFootnotes):
  hides footnote N's final mark iff N+1's reference is on the same page and section (repeats; after 4 passes only
  un-joins, so nothing is joined across pages). Runs only on the pane toggle and in DocumentBeforeSave /
  DocumentBeforePrint, one Undo step each: never in the background, so Undo after typing undoes the typing
  (an earlier 1.5 s timer version put its edits on top of the user's). The marks stay in the file; the pane shows
  an amber warning (as for clean center-last-line). With ¶ shown, the widened block draws each note on its own
  line (all visible), so no special handling is needed (runintest.ps1 -ShowAll -Lines). VERIFIED.
- Tests (`runin\addinrunin.ps1`, through the registered add-in): 8 notes / 2 pages: page 1 "1 Note1 text. 2Note2
  text. 3Note3 text. 4Note4 text.", page 2 same; nothing changes before the first save; the save sets the marks
  (6 `w:vanish` in footnotes.xml); one Undo after typing removes the typing. 30 long notes / 3 pages: one paragraph per page, no note on the wrong page (3 page-edge pairs
  left apart). Column gap unchanged (addingap.ps1: 320.9 / 302.9 / 338.9).

## 13. Live page tracking — research, 2026-12-10 (not shipped)
- Order of segment requests (bin\Debug\ftnlay.log with the add-in's DLL; an injected copy finds the functions
  already hooked by the add-in's DLL and installs nothing — FtnLayRemote returned 0): for each page Word asks
  GetCaFromCmnmseg for ALL footnotes of the page in order, from the page's first footnote, once per trial; trials
  shrink from the end (0->396, 0->381, ... 0->246) until the footnotes fit. So at footnote N the hook cannot know
  which later footnotes stay on the page. OBSERVED.
- DLL break list (FtnLaySetBreaks: footnote starts + "starts a page" flags from the add-in, matched to the DOD by
  sampling the chars before 3 starts) + add-in timer (reference pages read over COM, no edit) + refresh by switching
  ShowAll away and back: FAILED (`runin\addinrunin2.ps1`). Pages read from a layout that already uses the joins
  are circular (run-in frees room, references move back): notes duplicated up to 15 times and on wrong pages.
  The PDF export lays out with another DOD (list not matched) and Word CRASHED in SaveAs2(...,17): the timer
  ticked inside the export and toggled ShowAll. DEAD END as built; reverted (add-in back to the save/print version).
- `LserrFetchHiddenRun` decides a run is hidden right after `SyncWordChpFromRunProp(CHP*, run, ...)`:
  `test dword [chp], 70000h` (fVanish = bit 16, as in section 12) or [r13+3Ch] or bit 22. Setting bit 16 there for
  a footnote's final mark would join notes with NO document change (no Undo, nothing in the file). Missing: the DOD
  from the lsparaclient (paraclient+0x288 is the WWD) and whether the final mark is its own run. Not built yet.
- `GetCaFromCmnmseg` must not be paired with a dropped FserrGetFootnotes entry (section 12).

## 14. In-memory join (no document change) — research, 2026-12-10 (not shipped)
- Trial set is readable: mspts70 footnote loop (RVA 0x701f8, calls the per-footnote format at RVA 0x71b5c from
  0x702e3 / 0x70306) keeps the trial list in r14: [list] = count, [list+8] = fsnameclient* array, [list+1C] = start
  index. The callee pushes rbp,rbx,rsi,rdi,r12,r13,r14,r15 right after its return address P (mspts70+0x702e8 or
  +0x7030b), so from inside GetCaFromCmnmseg: list = [P-56], current name = [P-48], index = [P-64]. VERIFIED static
  + stack (runin\stk.ps1). Order per trial (runin\seqlog.ps1): names once (GetNm1 kind 3, cached), then CA per note
  in order (FirstPara + NextPara); trials shrink from the end (12,11,10,9,8 notes ...). OBSERVED.
- cdb bps inside FserrGetFootnotes crash Word (second-chance AV); use GetNm1 kind 8 instead. Scripts need
  `sxn av; sxn bpe`, and MASM `and` is bitwise: write `(x!=0) and (y)`.
- Footnote final mark = its own run in LS (LserrFetchHiddenRun cp = mark) and in FFetchCp (ccp 1). CHP dword bit i =
  run flag byte [run+8+i], so fVanish = byte [run+0x18] (WordGrfchpFromRunpropFlags). LserrFetchHiddenRun+0x98:
  r14 = run, rbp = DOD, r12d = cp. Poking it makes the run hidden (CHP 40018000, FUnvanishEOP 0, FVanishRun 1,
  same as a real hidden mark) but NO join: paragraph limit / prefetch / segment still come from the document.
  Adding FserrGetCpLimPara (lim 14->28), segment widening and FFetchCp CHP (FCO+0x18, ccp FCO+0xC) pokes: still no
  join (runin\pokerun.ps1, pokefetch.ps1). LserrFetchHiddenRun CRASHES Word on purpose (CrashWithRecovery) if an
  FSimplePara paragraph has a hidden run. DEAD END for a pure in-memory join on this build (too many caches).
- Inverse idea (marks really hidden, hook only splits at the trial's last note): with marks 1,2 hidden and seg1 =
  0-41, the line walked on past the segment limit into note 3 ("Second para. 3 Note3" on one line,
  runin\pokesplit.ps1 -Real). Whether note 3 is then also drawn twice was not settled. OPEN.

- 2026-12-10, trial-aware DLL built (runin\ftnlay.c: stack scan for the loop frame, block = trial's notes,
  FUnvanishEOP hook at block end; runin\addinrunin3.ps1, all marks hidden). The page DECISIONS were right (final
  trial page 1 = note 1, page 2 = notes 6-15 ...), but PTLS formats a segment's LINES once, in the first (largest)
  trial, and reuses them in later trials: FUnvanishEOP only ever saw the first trial's block end (lim 4338), so
  the final layout drew the whole story as one run-on paragraph on page 1 (notes on wrong pages, duplicates).
  Line content cannot depend on the trial. DEAD END; bin\Debug restored to the shipped DLL.
- What would still work: the trial-independent rule (show mark N iff note N+1's reference is on another page)
  decided from the last finished layout, i.e. the add-in's page rule. In-layout it is circular (section 13).

## Log
- 2026-12-10 VERIFIED (`runin\\addinrunin.ps1`): run-in footnotes end-to-end through the add-in. See section 12.
- 2026-12-10 VERIFIED (`runin\pokeca.ps1 -Mark hide -NoPoke`): hidden final mark of footnote 1 alone joins footnote 2
  onto its line; footnote 2 still also drawn as its own block. See section 11.
- 2026-12-09: case opened; first symbol survey.
- 2026-12-09: column gap mapped (section 2); hidden paragraph marks tried (section 3).
- 2026-12-09: gap hook built and verified live (section 4).
- 2026-12-09: run-in path mapped to FserrFormatLine (section 5); approach planned, not yet proven.
- 2026-12-10: endnote VBA hack analysed (section 6); endnotes = one segment per section, footnotes = one each.
- 2026-12-10: gap put into the VSTO (section 7), verified through the add-in and in saved PDF; live change verified.
- 2026-12-10: run-in: footnote segments = start cp only; footnotes use the FromSegmentInformation path, not FCpLimSeg (section 8).
- 2026-12-10: join mechanism found: FVanishRun / FUnvanishEOP inside one segment (section 9).
- 2026-12-10: poke: one segment can hold two footnotes (VERIFIED); FVanishRun not the join point (section 10).
- 2026-12-10: paragraph-end poke works but line still breaks at the mark; next: run fetch CHP (section 10).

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
- 2026-12-10 VERIFIED (`centerlast\cases.ps1`, cases0/1.png): Hebrew RTL paragraph, one-line paragraph, table cell and
  2-column text all get the last line centered with the hook; full lines stay distributed.
- 2026-12-10 VERIFIED (`centerlast\timing.ps1`): 3000 Distribute paragraphs (251 pages), Repaginate, fresh Word per run,
  alternating, 5 each: median 4870 ms without hook, 4474 ms with: no measurable cost (noise ~40%).

# Case 4: Hanging window under the first word (hackless)

Current DocDesign hack (`DocDesign\DocDesignTaskPane\Paragraphs\FirstWordHanging.cs`): at the end of line 1 it types
`\v` + nbsp and widens that nbsp (Font.Spacing) so line 2 starts under the end of the first word + its space
(DoubleWindow: twice, 2 lines). Changes the text; breaks on reflow. Goal: same look natively, with the indent =
width from paragraph start to the end of the first space, for the window lines only (1 or 2), then full width.

## Log
- 2026-12-10 OBSERVED (symbols): Line Services asks Word for paragraph props per line through `LserrFetchPap`
  (RVA 0x19feefc, lspap* = arg 7) and `LserrFetchPapLegacy(lsparaclient*, FIGU const&, cp, durColumn, lspap*)`
  (RVA 0x39ca0, lspap at entry rsp+0x28, ret at +0x14a). Body text uses the Legacy one.
- 2026-12-10 VERIFIED (live, `hangfirst\fetchpap.ps1`, 3 paragraphs x 3 lines): FetchPapLegacy is called once per line,
  r8 = the line's first cp (0,70,140 | 150,215,275 | 300,365,435). The lspap is the same for every line of a paragraph:
  +0x24 = left indent, +0x20 = first-line indent (relative; LS itself applies it only on the paragraph's first line).
  Left 72pt / first -36pt -> +0x24=0x8C, +0x20=-0x46; first +36pt -> +0x20=0x46. Units here: 140 per inch (layout
  res of this call; the non-Legacy call showed 204.8/twip). +0x1C = durColumn (r9).
  Patch idea: for lines 2..k of a marked paragraph, add W (first word + space) to +0x24 on return.
  Open: how to know W and the line index inside the hook; RTL side; a marker for "window" paragraphs.
- 2026-12-10 DEAD END (`hangfirst\poke.ps1`, cdb): poking lspap+0x24 for lines 2+ in FetchPapLegacy / FetchPap does
  nothing; poking every line of a paragraph (`poke_all.ps1`) shifts the WHOLE paragraph (RTL: the right edge moved in).
  The page path (`FserrFormatLine` -> LSPlus) calls `LserrFetchPap` ONCE per paragraph and reuses the lspap for every line.
- 2026-12-10 OBSERVED (`hangfirst\fmtline.ps1`, `dropcap.ps1`): `FserrFormatLine` stack: arg5 (rsp+0x28) 0, arg6 (+0x30)
  = line cp, arg7 (+0x38) = break record in (NULL on a paragraph's first line), args 9/11/13 = 368640 (=1800 twips,
  left margin), args 10/12 = 1701069 (text width), 204.8 units/twip. Drop cap (= a frame the text wraps around, Word's
  own hack): the lines beside it get arg10 reduced by the cap width, arg12 full, arg17 = 0.
- 2026-12-10 DEAD END: changing args 5/9/11/13 per line moves nothing. Changing arg10 per line seemed to cut the line END
  in cdb pokes, but a real hook DLL (old `hangfirst.c` v1, WWLIB+0xc82440, 14-byte prologue) changing arg10/12 on every
  non-first line left the EMF render unchanged (20 calls, 4 changed). cdb pokes catch only some passes: use a DLL.
- 2026-12-10 OBSERVED: Line Services proper is MSLS70.DLL (exports only). Word imports
  `PTLS7::LsCreateLine(ctx, paraclient, lspap*, pappres*, cp, linerestr*, brkIn*, brkOut**, linfo*, CLsLine**)`
  (delay-import slot WWLIB+0x3246ad0) and calls it per line with the lspap (both 140/inch and 204.8/twip units).
- 2026-12-10 DEAD END (`hangfirst\hangfirst.c` v2, import-slot hook, `test.ps1`): giving LsCreateLine a copied lspap
  with +0x24 increased, even for EVERY line, changes nothing in the page render (71 calls, 34 changed). So these calls
  are not the page layout. The page path = FormatLineLSPlus (one FetchPap per paragraph, lines built via an
  `ILsFormatter` from `LsCreateFormatter`). Next: map the LSPlus per-line call (LSPlus::ProcessCreateLineLserr /
  LineRestrictions / RecreateLineFromBreakCore) and find a per-line start there.
- Note: Hidden Word under cdb froze when a breakpoint command had a syntax error (cdb waits). Kill by PID.
- 2026-12-10 OBSERVED (`hangfirst\firstread.ps1`, read data breakpoint on lspap+0x20 armed at LserrFetchPap return):
  the page-path lspap is a stack temp; its only real reader is MSLS70 (no symbols, near LsmsrvFIsOperator+0xbc) called
  from `wwlib!FSetParaInLsFormatter+0xe66` (RVA 0x1c7280; fsclient, fsparaclient, CMNM*, cp, GRFLO, bool, long).
  FSetParaInLsFormatter runs per PARAGRAPH: builds the lsparaclient, calls LserrFetchPap, InitLslinerestr and
  `LsCreateParaBreakingSession(ctx, paraclient, lspap, linerestr, ...)` -> MSLS70 copies the lspap into the session,
  then lines come from that session (FserrFormatLineVariants). The "first line?" test is inside MSLS70 (exports only).
  Next: per-line inputs of the breaking session (FserrFormatLineVariants args / lslinerestr) or MSLS70's first-line branch.
- 2026-12-10 OBSERVED (`hangfirst\both.ps1`, `both2.ps1`): MSLS70 copies the lspap into its formatter object
  (copy routine at `msls70!LsmsrvFIsOperator+0xa0`, called from FSetParaInLsFormatter+0xe66; lspap -> obj+0x10).
  A read breakpoint on the copy's first-line field (obj+0x30) fires PER LINE in `wwlib!FormatLineCore+0x979/+0x9a2`
  and inside MSLS70 (LsCreateLine+0x66f.., no symbols). FserrFormatLineVariants is not used by the page path.
- 2026-12-10 VERIFIED (static): per line, FormatLineCore copies the lspap to a local and calls
  `ApplyPapToLine(FLILS*, GRFLO, lslinerestr*, long cp, long, lspap const*, DYY*)` (RVA 0x19f7e10) or
  `ApplyPapToLineLegacy(FLILS*, GRFLO, lslinerestr*, long cp, long, long, bool*, lspap*, DYY*)` (RVA 0x510a8).
  ApplyPapToLine+0x14c: if cp == CpFirstLineTemp -> FLILS+0x128 |= 8 and **lslinerestr+0x20 bit 7** (`bts [r15+20h],7`).
  That bit is the per-line "first line" flag Line Services uses to add the first-line indent.
- 2026-12-10 VERIFIED (`hangfirst\hangfirst.c` v3, `test2.ps1`, test2_0/1.png): THE WINDOW WORKS. Paragraph = plain hanging
  indent W (left W, first -W). Hook both ApplyPapToLine* (16-byte prologue `48 89 5C 24 10 55 56 57 41 54 41 55 41 56
  41 57`, checked); after the original, if lspap+0x20 < 0 and the line is after the window (tracked per thread: first-line
  cp + the k smallest later line cps), set bit 7 -> that line gets -W too = full width. RTL Hebrew and LTR English,
  justified: line 1 at 0, line 2 indented W on the start side and justified, lines 3+ full width. Without the DLL the
  same file is a normal hanging indent. 223 calls, 36 flagged.
  Open: a marker (now: any hanging paragraph), W = first word + space (add-in measures via COM, or native), k=2, edits /
  re-layout of a single line (per-thread line tracking), lists/numbering with hanging, tables, speed, add-in wiring.
- 2026-12-10 VERIFIED (`hangfirst.c` v4, `test2.ps1`, test2_1.png): marker = left W + 2k twips, first -W (0.1pt per line
  of window, invisible, kept in .docx). `HangFirstWindowOf` decodes k from lspap +0x24/+0x20 (page path 204.8/twip).
  3 paragraphs: 40.1/-40 -> window 1 line, 40.2/-40 -> 2 lines, 40/-40 (plain hanging) -> untouched. RTL and LTR.
  User (2026-12-10): W measured by the VSTO is fine, but better if the indent end is bound natively to the end of the
  first space (follows edits). Next: get that x from Line Services after line 1 is formatted.
- 2026-12-10 DEAD END (`HangFirstProbe`, test2_181920.png): adding 20pt to the per-line lspap copy passed to
  ApplyPapToLine* (before the original) changes nothing: Line Services keeps its own copy (formatter obj+0x10, set once per
  paragraph by FSetParaInLsFormatter). So W must be in the paragraph indent: written by the add-in, or (native idea, not
  tried) patched into the formatter's copy after line 1 is formatted - line 1 does not depend on W (its indent is only
  the 2k-twip marker) - with W from an LS position query on line 1 (MSLS70 export `LsQueryLineCpPpoint`).
- 2026-12-10 DEAD END (crash): ApplyPapToLine's args 5/6 are not set by its caller (symbol signature stale); reading
  arg6 as an lspap crashed Word in the add-in run.
- 2026-12-10 DEAD END (`hangwin.c` with fetch hooks, ring log): k from LserrFetchPap / LserrFetchPapLegacy keyed by
  paraclient. The page path (204.8/twip) sees the marker, but Word's other passes get the lspap in device units
  (~140/inch: W 41.15pt -> 80) where 2 twips round away, use a fresh paraclient per line from a pool of ~5, and some
  page fetches read 0/0. Result: window lines broken at one width and drawn at another (squeezed lines).
- 2026-12-10 VERIFIED (scan of paraclient memory, `addintest.ps1`, addin1.png): **paraclient = [FLILS+0x1d0]; +0x1ac =
  paragraph left indent, +0x1b0 = first-line indent, exact twips (int32)**, in every pass. hangwin.dll now hooks only
  ApplyPapToLine + ApplyPapToLineLegacy, reads the marker there, and keeps a global table (SRW lock) of window paragraphs
  keyed by first-line cp + indents (line with bit 7 = first line; other lines -> entry with same indents and largest
  first-line cp below). Through the registered add-in: Hebrew k=1, English k=2 correct, plain hanging untouched.
  Mode 0 (hack): DLL not loaded.
- 2026-12-10 VERIFIED: PDF export (ExportAsFixedFormat) renders the window the same as the screen (`addintest.ps1`
  exports + Ghostscript, addin1_pdf.png).

### Native W (bind the window to the end of the first space) - research, 2026-12-10
- VERIFIED (`hangwin.c` HANGWIN_RESEARCH, `addintest.ps1 -wscale`, probe.txt): text of a line comes through
  `LserrFetchRun` (RVA 0x55860, prologue `40 53 55 56 57 48 83 EC 68 49 8B F1 49 8B E8`): arg5 low dword = cp, arg10 =
  result: +0 WCHAR* text, +8 cch. First space cp found while line 1 is fetched.
- VERIFIED: after `FormatLineCore` (RVA 0x6c120, prologue `48 8B C4 55 53 56 57 41 54 41 55 41 56 41 57`, 16 args, arg16 =
  TCntPtr<FLILS>* out, arg14 = ILsFormatter*) returns for line 1, calling `LserrQueryLineCpPpointCore` (RVA 0x4bff0;
  FLILS*, cp, 1, 16, lsqsubinfo[16], &depth, lscell*) at cp = space+1 gives lscell+8 = u of that cp: Hebrew 169410
  (page units, = 827 twips incl. the 2-twip line-1 marker), English 217788 (1063 twips). Matches the add-in's COM
  measurement within ~2 twips, after justification. Device-unit passes give 80 / 102 (~140/inch).
  `FLILS::CpMin` = RVA 0x67188. ILsFormatter+0x30 / +0x34 = the formatter's lspap first / left (page units).
- DEAD END: writing u into ILsFormatter+0x34 (and first = sum - u) after line 1 changes nothing in the PDF/EMF render
  (stored W was set to half; window lines stayed at half). The copy is rebuilt per session, and the render's line
  positions come from other passes (device-unit FLILS with no formatter, or lines already broken by a paragraph breaking
  session). Next options: (a) feed W through the paraclient twips (pc+0x1ac/+0x1b0) before the paragraph is fetched,
  from a per-paragraph cache filled by the query (converges on the next layout); (b) add-in re-measures on edit.
- VERIFIED (option a, shipping `hangwin.c`, `addintest.ps1 -wscale 0.5 -edit`, addin1_pdf.png / addin1_edit.png):
  `LserrFetchPap` arg5 (CPOS&) +0 = paragraph cp; `LserrFetchPapLegacy` arg3 = cp. Before the original runs, write the
  cached native W into the paraclient twips (left W + 2k, first -W: k unchanged). Stored at half width -> the PDF shows the
  full first-word width; after inserting "Extra" before the English first word, the window follows "ExtraBeginning ".
  Word's stored indents stay as saved (COM reads the half values). W = round(u / 204.8) - 2k (line 1 starts at the
  marker); measured only in page-unit passes. Window table now keyed by first-line cp + k (indents differ once W is
  applied). FLILS::CpMin and LserrQueryLineCpPpointCore are called directly: their first bytes are checked too.
  Without the DLL, the file shows the add-in's last measured W.
- VERIFIED (exact key, `hangwin.c`): the paragraph's first-line cp = what ApplyPapToLine compares with:
  `Am::FUseParaClientExtraProp` (RVA 0x67800) ? `ParaClientExtraProperty::CpFirstLineTemp`(`ParaClientExtrapropGetOrCreate`(pc))
  (0x55350 / 0x67820) : `lsparaclient::CpFirstLineTemp_Deprecated`(pc) (0x1489350). Table keyed by document
  (DOD* = [[pc+8]+0xf0]) + that cp. Earlier "nearest owner" lookup fell back to the previous paragraph after edits
  (stale entry, window one line too long) - replaced.
- VERIFIED (`hangfirst\stress.ps1` + `checkpdf.py`: N docs x M paragraphs, Hebrew/English, k 1-2, stored W x0.6-1.4,
  PDF per round, letters inserted/deleted between rounds; pixel check of every paragraph's line starts via Ghostscript):
  3x30 x2 rounds all pass. 3x120 and 4x200: 1-3 "line 4" failures per doc - DEAD END as a DLL bug: they were checker
  artifacts, 1-2 px specks (a letter's dot alone in a pixel row band) read as a line; the rendered pages are right.
  Also a short last line split into two bands (ascender tops 1px above the body). Checker now drops bands < 5px wide
  and < 6px tall, and merges bands <= 2px apart. Final: 4 docs x 200 paragraphs x 3 layouts (2 edit rounds), seed 11:
  1956 window-paragraph checks, 0 failures. Separately the window table was a 256-slot ring, too small for a
  book (or several docs): evicted paragraphs would lose line count and W. Replaced by a 65536-slot hash table
  (doc, cp), linear probe 64. Checker note: COM Information(5) is unreliable for RTL / line ends - used only as a hint,
  snapped to the line-1 gap end (gap >= 6px).
- VERIFIED speed (`hangfirst\timing.ps1`, 300 window paragraphs, fresh hidden Word per run, DLL on/off alternating, median
  of 5): layout 898 vs 901 ms, PDF export 56.6 vs 56.7 s. No measurable cost.
- Skip settings (style list, minimum lines): applied by the add-in before either mode (`ValidParagraphs`); a skipped
  paragraph gets no marker, and the DLL acts only on marker indents.

# Case 5: Vertical alignment "Justified" + 2 columns + footnotes: body runs into the footnotes

Test doc: `vjust\bug.docx` (user's file; A4, 2 columns, `<w:vAlign w:val="both"/>`, 10 footnotes, 6 pages). Only with 2 columns (user).
Tools: `vjust\pos.ps1` / `vjust\lines.ps1` (COM line tops), `vjust\pdf.ps1` + Ghostscript to PNG (`vjust\p4.png`).

## Log
- 2026-12-10 REPRODUCED (OBSERVED, PDF page 4): the right (first, RTL) column's last paragraph is pushed down onto the
  footnote separator and footnote text. The left column ends above its footnotes. The footnotes are laid out per column.
- 2026-12-10 OBSERVED: COM `Information(wdVerticalPositionRelativeToPage)` puts that paragraph at 681-713pt, above the footnote (746pt).
  So COM reports the layout before the vertical stretch; it can't measure the bug. Use the rendered page.
- 2026-12-10 Hypothesis (unverified): the stretch for every column uses the footnote height of one column (the last one), not each column's own.
- Note: `Range.GoTo(wdGoToLine)` loop never reaches the next page here (it hangs); kill by PID.
- 2026-12-10 OBSERVED: same Hebrew text with the section and paragraphs set LTR (`vjust\variant.py bug.docx ltrheb.docx 1 0`,
  only `<w:bidi/>`/`<w:rtlGutter/>` removed): page 4 has no overlap, and every column ends above its footnotes.
  Full English copy (Latin letters + LTR, `vjust\mkeng.py`): no overlap on any page. So the bug needs an RTL (bidi) section.
- 2026-12-10 OBSERVED: RTL section + Hebrew letters mapped to Latin (`variant.py ... 0 1`): hidden Word stops responding
  during PDF export, at 0% CPU (probably a hidden dialog). Not followed up.
- Withdrawn: the "footnote height of the last column" guess above was not based on any trace.
- 2026-12-10 OBSERVED: no KleiKodesh hook is involved. `vjust\hookoff.ps1` exported with neither ftnlay.dll nor hebnum.dll
  loaded (module list checked after export), and page 4 still overlaps. (Note: the add-in loads those DLLs only sometimes in
  hidden Word; check the module list in every test.)
- 2026-12-10 VERIFIED (static): `wwlib!FserrGetJustificationProperties` maps the cached section vjc byte (TLS block +0x8ED7;
  TLS index = dwo(wwlib!dwTlsGT)) to PTLS: 0 top -> 0; 1 center -> 1; 2 justified -> kalign 0 + justify flag (out ptr = 1);
  3 bottom -> 2. `FskalignAndJustifyFromVa` is for table cells only (its only caller is near FExtendCaVertMergeCellInFirstCol): DEAD END.
- 2026-12-10 OBSERVED (`vjust\jcalls.ps1`, logging bps attached before open, then open + export): on bug.docx NONE of the
  PTLS vertical functions run (FsJustifySubpage[Core], FsGetObstacleRectanglesForJustificationCore, FsAdjust*Vertical,
  FsShift*Vertical, FsGet/FlushJustificationInfo), and neither does FserrGetJustificationProperties. Sanity bps did hit
  (FserrFormatLine 2600x, FserrGetSectionColumnInfo 119x). So the page stretch is not done by PTLS's justify path.
- 2026-12-10 OBSERVED (`vjust\vjread.ps1`, hardware read bp on TLS+0x8ED7, main thread): readers during open+export are
  FillCmSepFromSep, CpLimSectL, GetPageInfoCso, GetPageInfoItap(Cso), ApplyPropertyModifiers..., and once FinalizeDrs+0x508.
  Other copies of the SEP may also be read; this bp only covers the TLS copy.
- 2026-12-10 CORRECTION (VERIFIED, `vjust\vjread2.ps1` stacks): Word lays pages out with **PAGELAYOUT.DLL + MSPTS70.DLL
  (PTLS7, Office16 folder)**, not MSPTLS.DLL (Ptls6, older copy, still loaded). Every Ptls6 breakpoint above was in the wrong DLL.
  MSPTS70 has export names only (163); internal functions show as "<export>+0x..." and are not that export.
  PAGELAYOUT (`LD::*`, `CM::*`) is the client glue (CM::GetSection -> wwlib!NativeWladClient::GetSection -> FillCmSepFromSep).
- 2026-12-10 VERIFIED (static + live): section -> PTLS7:
  - `wwlib!FillCmSepFromSep` stores the mapped vjc at cmsep+0x3C (0 top->0, 1 center->2, 2 justified->3, 3 bottom->1).
  - `wwlib!GetSectionProperties(out, ctx, nm)` (PTLS7 callback) returns: out+0 = fswdir (xor 4 when the section is RTL,
    byte [cm+0x3FA]); out+0x18 = kalign; out+0x1C = 1 for vertical Justified (cm field [rdi+0x410] == 3).
  - In bug.docx it is called 117x from mspts70+0x537e3 and 18x from mspts70+0xbd297 (the "justification properties"
    loop: reads out+0x1C / +0x18, sets fJustify/kalign).
- 2026-12-10 VERIFIED live (`vjust\jcalls.ps1`, k 10 at mspts70+0xbd297), call chain per page:
  wwlib!LbcFormatPage -> FserrBuildPllrgParaTxt -> mspts70!FsCreatePageFinite -> page formatter (mspts70+0x4a360)
  -> A (mspts70+0x491f0) -> B (mspts70+0x497dc) -> C (mspts70+0xbd3bc) -> justification-props loop -> GetSectionProperties.
  B calls FsQuerySectionDetails, FsQuerySectionBasicColumnList, FsQuerySectionCompositeColumnList and the internal rect
  transform (export TransformFigures+0x380): B is the vertical-justify computation over composite columns (columns with
  their own footnotes). The RTL fault is most likely in B or below it. Not confirmed yet.
- 2026-12-10 VERIFIED (PDF line positions, `vjust\lines.py`, `vjust\gap.py`; COM gives pre-stretch positions only):
  Top vs Justified, last body baseline per column on page 4: LTR first column +12 / second +27; RTL first column +44
  (into the footnotes) / second ~0. The per-column slack PTLS7 computes is IDENTICAL for RTL and LTR (logged at
  mspts70+0x4871b: page 4 col0 47989, col1 109427 units, 4096/pt), so the computation is right and the
  application is wrong. Page 3 of the original shows the swap directly: gaps R 21 / L 45 become R 45 / L 21 after the fix.
- 2026-12-10 VERIFIED (static + live) - THE BUG: E = mspts70+0x4861c (justify apply; arg r8 = info {sect u,v,du,dv;
  n@+0x10; widths*@+0x18; bottoms*@+0x20; flag@+0x28; limit@+0x2C}, built by B). Per column i it calls
  F (mspts70+0x48a90, content bottom in a horizontal band) and then K (mspts70+0xbd174) with
  rect {u = sect.u + sum(width[0..i-1]), v, du = width[i], dv} plus the shift. The bands run left to right in list order,
  but in an RTL section column 0 is the right-hand column, so each column's shift is applied to the other column's lines.
  Section direction: FsQuerySectionDetails (export, mspts70+0x68f70) out+4 = fswdir (4 RTL, 0 LTR; dumped live at B+0x360).
- 2026-12-10 VERIFIED (poke, `vjust\pokeband.ps1`): mirroring each band at the 5 K call sites in E
  (u' = 2*sect.u + sect.du - u - du) makes page 4 correct (no overlap; same layout as the LTR copy, mirrored).
- 2026-12-10 VERIFIED (patch, `vjust\vjfix.c`, `build.cmd`, `fixtest.ps1`, `unittest.py` 6/6): vjfix.dll redirects B's
  "call FsQuerySectionDetails" (B+0x35b, records fswdir per thread) and E's 5 "call K" (E+0x223/0x284/0x2c4/0x300/0x374)
  to thunks in a near block. The K thunk calls FixBand(r9 rect, rdi info) and mirrors only when fswdir == 4. All found by
  unique signatures (E, B, K, FsQuerySectionDetails prologues) and verified; inert otherwise. Results: RTL bug.docx output
  is identical to the poke on all 6 pages, with no overlap on any page (gap.py); LTR copy output unchanged on all 6 pages
  (0 bands mirrored). Not yet tested: mixed-direction sections on one page, 3+ columns, Word UI (screen rendering), shipping.
- 2026-12-10 SHIPPED (VERIFIED end to end, `vjust\addintest.ps1`): KleiKodesh repo
  `KleiKodeshVsto\DocDesign\DocDesignTaskPane\VerticalJustifyPatch\` (VerticalJustifyFix.cs + native\vjfix.c/.dll/build.cmd/
  unittest.py), loaded in ThisAddIn_Startup after FootnoteLayoutFix. Always on. Because vjfix installs in DllMain with
  GetModuleHandle only (no LoadLibrary under the loader lock), the loader first loads mspts70.dll from Word's own folder.
  Hidden Word with the registered add-in: vjfix.dll loaded from bin\Debug, installed before any document (status 3),
  bug.docx export identical to the tested fix (gap.py: no overlap), 222 bands mirrored.
- 2026-12-10 VERIFIED (through the add-in, `vjust\addintest.ps1 <doc> <pdf> <on>`, `vjust\gapn.py`; overlap = body-to-footnote
  baseline gap < 12pt):
  - 3 columns (bug.docx with cols num=3): fix off: page 1 middle column overlaps (-7); fix on: no overlap on 7 pages.
  - LTR 1-column heading + continuous RTL 2-column body (mixA): off: pages 3, 4, 5 overlap; on: none.
  - RTL heading + continuous LTR 2-column body (mixB): identical output off/on, 0 bands mirrored.
  Remaining untested: on-screen rendering in Word's window (same PTLS7 layout as export, so expected the same).

## Case 5b: "snap" vertical justification (user spec, 2026-12-10) - research
Goal (user): every page ends at the bottom margin (footnotes end there; the body ends at the footnote separator), all body
columns and all footnote columns on a page end on one line, space spread between lines and paragraphs, stretch or shrink by
at most about one line; the last page of a section/document is not stretched but its columns end together. Native, in Word's layout.
Switch shipped first: "VjFixEnabled" (KleiKodesh f1ec730bd), checkbox in the column-balance pane; verified via addintest (-1 = query).
- 2026-12-10 VERIFIED (static E.txt + `vjust\slack2.ps1`): E's algorithm per column i: slack = limit(info+0x2C, the same for
  all columns of the page) - max(F content bottom of figures, bottoms[i]); skipped when info+0x28 is set and i is the last column.
  Break points = FsQueryTableObjCellList+0x228 (positions at [rbp-11h], count [rbp-19h]); FsQueryEquationDetails+0x63c marks
  which are usable (count [rbp+57h]). slack is split evenly (remainder 1 unit each to the first ones) over the usable break
  points; bands above each break point get the running shift; the last band reaches limit; footnotes below limit get 0.
  Units: 4096 per pt (limit 2760910 = 674pt on bug.docx page 1).
- 2026-12-10 OBSERVED (`vjust\snapmeas.py`, bug.docx with the fix on): space goes only between paragraphs; page 1 left column
  ends 24pt above the right one; footnote column bottoms differ (page 3: 757 vs 768); the last page (n=1 band) is stretched by ~103pt.
  `nospace.py` copy with space-after 0: no visible stretch, every column ends ~23pt above the limit.
- 2026-12-10 VERIFIED (`vjust\pokesplit.ps1`, compared with the no-op `pokenoop.ps1`): moving the first break point to the
  middle of paragraph 1 does not split it; the paragraph moves as one block. The shift list (K = append {rect, shift}) is applied
  per paragraph, not per line. Shortening a band (leaving part of the column uncovered) makes the page fail to lay out
  (1 page, export fails). So line spacing cannot come from E's bands; it has to come from line formatting.
- 2026-12-10 VERIFIED (`vjust\bpdump.ps1`; natural line positions from `top.docx` = bug.docx without vAlign): the shipped v1
  fix spreads each column's slack over the OTHER column's paragraph gaps. E's break-point query (call at E+0xd8) and F
  (E+0xa5) use left-to-right geometry (col 0 = left), so in RTL col 0 (logical right column, slack from bottoms[0]) gets
  the left column's gaps (114/139/259/396/517pt vs the right column's 192/329/451/587pt). Mirroring u for those two calls
  too is wrong: the mirrored left column (width includes the column gap) touches the right column and returns both lists.
- 2026-12-10 OBSERVED (`vjust\vjfix_v2.c`, research only): reversing info.bottoms[] once (at E's first F call) instead of
  mirroring gives each column its own gaps; bug.docx no overlap, ltrheb unchanged, cols3 no overlap, but mixA (LTR heading +
  RTL body) overlaps on pages 3 and 5 (v1: none). `vjust\ecalls.ps1`: E runs once per page per pass, so it is not a double
  reversal; cause open. Not shipped; the add-in keeps v1.
- 2026-12-10 OBSERVED: even in LTR, Word's justify leaves columns ending 0-24pt apart: bottoms[i] of a column that ends with
  a paragraph end includes that paragraph's space-after (top.docx: right col bottom = last baseline + 4.4 descent; left =
  + 4.4 + 8 space-after), so that column is under-filled. `wwlib!FserrGetDvrSuppressibleBottomSpace` (the client's
  "space-after may hang below the column" value) is called once per line from mspts70+0x947f (line-fit walk), never by E.
  To fix inside E, each column's last-line bottom is needed: next step is decoding the paragraph/line objects E's
  break-point query walks.
- 2026-12-10 VERIFIED (`vjust\kdump.ps1` = every K call + E entry; `vjust\zeroslack.ps1` = slack forced 0, the pre-stretch
  layout): mixA page 3 with v2: all 3 passes register correct bands (left col u=0 total 7pt at its own gaps; right col
  u=1145446 total 32pt at its own gaps). The output still differs: right column moves +12/+24/+10/+12 at its gaps (+58),
  left column moves +3/-4/-9/-4/-4 (-18); sum ~ registered total. So on that page the band consumer (E+0xa54 ->
  FsQueryTrackPara+0x1cc) does not just shift each paragraph by its band; it seems to move space along the text flow
  between the two columns. bug.docx (RTL from the first section) is fine with v2; mixA starts with an LTR section.
  Next: read the consumer (mspts70+0xae27c) for how band shifts become paragraph offsets. v1 stays shipped.
- 2026-12-10 v3 (v2 + v1 band mirror) is wrong on both bug.docx and mixA: DEAD END.
- Tooling note: bin\Debug\vjfix.dll is held by other sessions' hidden Word; rename the locked file aside, then copy.
- 2026-12-10 VERIFIED (static): the band list is packaged by mspts70+0xae27c into an object tagged 'FSSH' (+4 = fswdir =
  E's edx, +8 section rect, +0x18 count, +0x20 bands {u,v,du,dv,shift}). Lookups go through mspts70+0x30920 (inner of export
  FsGetShiftOffset): if (stored ^ query fswdir) & 3 -> error; bit 2 differing -> the query point is mirrored inside the
  section rect; then the band containing the point gives the offset (none -> 0).
- 2026-12-10 OBSERVED (`vjust\dirlog.ps1`): bug.docx and mixA behave alike: E always runs with fswdir 0 (FSSH stored 0);
  lookups come from mspts70 internals (Duplicate+0x56d2 / FsDuplicateSubpageBreakRecord+0x3a59 with query 4,
  FsQueryCompositeColumnFootnoteList+0x123 with query 0, ...); Word itself never calls FsGetShiftOffset.
- 2026-12-10 OBSERVED (`kdump.ps1` + `zeroslack.ps1`, bug.docx p1, v2): actual paragraph moves do not equal the registered
  bands even here (left column: registered 3.9pt per gap -> cumulative 7.9/11.8/15.8/19.7; actual 16/18/20/22). So the
  shift lookups are not a plain "paragraph top -> band" map; the band model is incomplete. Status: v2 not shippable,
  v1 stays. Mapping the lookup callers (which point each one passes) is the next step if this route continues.

### 2026-12-10: gap between joined notes (runin\gapcompare.ps1) - OBSERVED
- Old VBA macro (`הערות_ברצף`, replayed over COM): between a note's last letter and the next number there is ONE
  normal space (U+0020; `^p`->" " then double spaces removed). In RTL text the period of "סוף." lands after the next
  number ("סוףⁱⁱⁱ .") - a bidi glitch of that space + style separator.
- Add-in (hidden final mark + last letter widened 0.9 em): a gap of about one letter, period stays in place.
- No single standard; one normal space ~ 0.25 em at David 10.
- Typesetting standard (researched 2026-12-10): LaTeX manyfoot `para` = `\footglue = 1em plus.3em minus.3em` in the
  footnote size, inserted after each run-in note; bigfoot uses `1em minus 0.5em`. No Hebrew-specific source found.
  Add-in gap set to 1 em of the note's font size (was 0.9). The old macro's single space (~0.25 em) is narrower.
- VERIFIED (`hangfirst\closetest.ps1`, 2026-12-10): the window table frees a closed document's entries. Hook on
  `DOD::~DOD` (RVA 0xf2ec80, prologue `40 53 55 56 57 41 56 48 83 EC 20 48 8B D9`; rcx = the DOD*, the same key the
  table uses). The table grows without limit (doubles at 3/4) and is rebuilt smaller after a close. Live: 2 docs x 300
  paragraphs -> 600 entries; close one -> 300; close both -> 0, table freed. Stress 2x150 x2 layouts after: 0 failures.
- 2026-12-10 Route B (line-level stretch) research. UI first: align-columns mode selector shipped (KleiKodesh ad67d7a52).
  OBSERVED (`vjust\fmtargs.ps1`): wwlib!FserrFormatLine inputs per line = para, dcp in para (0,35,68,...), fswdir 4,
  column ur/dur (368640/776806 = left column; 1292903 = right), and an "available" value of 1073741823 (unbounded).
  No vertical position: lines are formatted position-free and PTLS stacks them; outputs include ascent/descent/advance.
  So a per-column line stretch needs a table keyed by (para, dcp) filled from a previous layout of that page
  (two-pass), plus a way to make Word lay the page out again. Candidates for that loop: PTLS's own column-balancing
  callbacks (FserrFPerformColumnBalancing / FserrCalculateColumnBalancingStep: PTLS re-lays out a section with a
  different column height). Not yet traced.
- 2026-12-11 Snap button (option B: measure once, write spacing into the document; KleiKodesh Columns\SnapColumns.cs).
  - OBSERVED (`snap\snaptest.ps1` + `vjust\snapmeas.py`, bug.docx): after snap, body columns end within 1pt on
    p1/2/3/5 (p4: 689 vs 693), all on the separator line. Footnote columns still differ (757 vs 768 on p3/p6).
  - Last page of a section: a continuous section break at the section's end (user-approved) makes Word balance it
    (p6: 301/301). Snapping that page afterwards is wrong: stretching one column makes Word re-balance and move lines
    (got 17+13 lines, 344 vs 286). So the snap skips a section's last page.
  - VERIFIED (`<scratchpad>` valign4/5 scripts, hidden Word, no add-in): the FIRST page-setup change in a Word process
    takes ~50s on this PC, for any property (vAlign or TopMargin); the next ones take ~20ms. Default printer is a
    WSD network printer; Word queries it on the first change. Through `Range.PageSetup` every change is that slow.
    DEAD END: switching vAlign Justify -> Top before the snap (48-56s of a 56s run). Note: wdAlignVerticalJustify = 2.
  - Fix: vjfix.dll `VjFixSuppress(1)` makes FixBand return shift 0 for every band (K thunk now passes r8d through
    FixBand and takes its result), so Justified lays out like Top while the snap measures; `VjFixSuppress(0)` after.
    Document untouched; after the snap Justify fills the last <=1pt. Whole run 56s -> 6.4s (snap loop ~1s/page).
  - Macro result: Post (BeginInvoke) swallows exceptions; for tests, a COM call 1s after posting waits for it to end.
- VERIFIED (`hangfirst\samelettertest.ps1`, 2026-12-11) - the "2.4pt" stress failures were not a DLL error: with every
  word starting with "x", window line vs line 1's second word = 0..1 px at 150 dpi in all 120 paragraphs. The 5 px
  cases compare different letters (side bearings). Checker: window lines get 6 px tolerance, margin lines keep 4.
  4 docs x 200 x 3 layouts: 0 failures.
- VERIFIED bug + fix (same test without `-ltr`): English text in an RTL paragraph (a new document defaults to RTL
  here) - LserrQueryLineCpPpointCore returns depth 2 and u measured from the right edge (u falls as cp rises), so W
  came out ~400pt and the window line held one word. Fix: native W only when depth == 1; otherwise the entry's W is
  cleared and the add-in's stored W is used (same as without the DLL).
- OBSERVED: ExportAsFixedFormat to a path under %TEMP% hung hidden Word (no COM call on its stack, idle loop); export
  beside the scripts works. Hidden-Word PIDs: take them from the window handle (GetWindowThreadProcessId on
  ActiveWindow.Hwnd), never "first new WINWORD": parallel sessions grabbed each other's Word that way.
  - OBSERVED 2026-12-11 (p4 of bug.docx, `snap\rects.ps1` on the saved result): the right column ends inside a
    paragraph that continues in the next column. Such a column's bottom is set by how many whole lines fit, so extra
    space before (fractional or whole points, three passes, with a Repaginate before each measure) never moves it:
    lines just flow on. DEAD END for spacing-only correction. Closing it would mean stretching the split paragraph,
    which also moves the next column (overflow risk). Left as is (4pt on p4).
  - Footnote columns (p3, p6: 757 vs 768): the SHORT one is the first column. Adding space there pushes footnote
    lines into the next column, raising the separator and changing the body. Not done.
- 2026-12-11 VERIFIED (`vjust\bpdump.ps1` + `vjust\kdump.ps1` copies run from the scratchpad, on the saved snap result of
  bug.docx, p4, v1 on): why Justify does not fill the snap's last points on p4. Col 0 slack 13539 (3.3pt = right column,
  bottom 693.7) but its break points end at 2830015 = the LEFT column's bottom; v1 then registers the bands on the right
  column (u=1292903) at the left column's gaps, last band starting at 690.9pt. Static (E+0x6b3..0x7ba): per column r15,
  the break points come from column object [info+18][r15] (FsQueryTableObjCellList+0x228, then FsQueryEquationDetails
  +0x63c) and the slack from bottoms [info+20][r15]. In this RTL section the two arrays run in opposite orders
  (object 0 = left column, bottoms[0] = right). v1 fixes which column gets the slack but not where it goes; v2
  (reverse bottoms) is the matching fix but broke mixA (see above). Same open question as the v2 entries.
- 2026-12-11 v2 retest through the add-in on the snapped docs (variant built into vjfix.c, then reverted): no better
  than v1 (bug p1-5 column differences v1 1/1/0/4/0, v2 3/0/1/5/1; mixA v1 5/4/5/4/8, v2 5/5/7/6/10). DEAD END.
  Also DEAD END: nudging each page after Justify is back on (no stale layout: reopening the saved file gives the same).
- 2026-12-11 VERIFIED (`snap\gaprule.ps1` idea, hidden Word, bug.docx set to Top, first line top of paragraph 3):
  the gap between two paragraphs is the LARGER of the space after above and the space before below, not the sum:
  SA/SB 0/0 -> 320.7, 8/0 -> 329, 8/3 -> 329, 8/8 -> 329, 8/11 -> 331.75, 3/3 -> 324, 5/2 -> 325.65.
  So every space-before the snap added below a paragraph with 8pt after was swallowed; only its line spacing worked
  (that was the real cause of the p4 residual, not the split paragraph). Fix: SB = max(prev SA, SB) + addition.
  Second fix: stretched line spacing grows every line of a paragraph (first and last too), so each stretched line
  counts one unit (only paragraphs with 2+ lines in the column are stretched).
  Result (`snap\snaptest.ps1` + `vjust\snapmeas.py`): bug and mixA p1-p5 both columns within 1pt (669/669, 669/670,
  704/705, 669/669, 669/669). Also fixed: a page with a continuous section start (mixA p1, LTR heading above the RTL
  body) is snapped by its LAST section; it was skipped as "last page of the section".

# Case 6: 32-bit Word, and many Word builds (2026-12-29)

## 1. Reading any Word build without installing it - VERIFIED (tools\builds)
- Office's public CDN: `officecdn.microsoft.com/pr/<channel guid>/Office/Data/<build>/stream.<x86|x64>.x-none.dat` =
  zlib streams one after the other; `v32.cab` names the build. `getdlls.py <build> <arch> <outdir>` (env CH = channel
  guid) takes wwlib.dll and mso out of it. Never commit or upload Microsoft's DLLs: this repo is public.
- Symbols (msdl): wwlib and mso of the 365 builds. DEAD END: none for mspts70 in any build tried, none for Word 2024
  (17932.21236) or 17932.20114.

## 2. 32-bit facts - VERIFIED (static; builds 20625.x, 20729, and 17932 where named)
- Line services / PTLS callbacks and mso exports are `__stdcall`; Word's own functions are `__fastcall` (ecx, edx, rest on
  the stack, callee pops), also where the symbol name says otherwise.
- mso exports: MsoCchFormatLongNfc = ordinal 3981, MsoNfcFirstLast = 33424 (64-bit: 12096, 42491); also in Word 2024.
- DOD kind at +48h (64-bit +90h). CA = {cpFirst +0, cpLim +4, DOD* +8}. CHP dword 0 bit 16 = hidden, as in 64-bit.
  fsclient resolution +DCh / +E0h; Word 2024 +25Ch / +260h (the patch reads both from the code).
- Hooks: 5-byte `jmp rel32`, found by a byte pattern with wildcards that must match exactly once (hook32.h in the app repo).

## 3. Word 2024 (17932) has other code - VERIFIED statically
- None of the 365 patterns match it, except hebnum's. Functions were found through structure:
  - Last line justification: slot 12 of the line services callback table (static array of function pointers). The table is
    found by the stack bytes its functions pop: 8 8 12 44(40 in 2024) 52 28 20 20 16 12 28 32 32 24 (`cbtab3.py`).
    The slot numbers in 365 are named by symbols, so any other callback can be found this way.
  - FserrGetFootnoteColumnInfo: `ret 1Ch` with the constants 2D0h and 5A0h.
- Page layout callback table (`fstab.py <build dir> <rva of FserrGetFootnoteColumnInfo>` prints it round that slot; 365 with
  names): the entries of 2024 line up with 365 by order and stack bytes, though not slot by slot. Addresses in 17932.21236
  x86: FserrGetFirstPara 155843, FserrGetNextPara 187584, FserrGetFootnoteSegment C3F42C, FserrGetTextProperties 15EFDF.
- DEAD END: searching for GetCaFromCmnmseg by the DOD kinds it compares. The hits in 2024 are flag-copying functions.
- Run-in, VERIFIED (run 52713565083, 17932.21236; 365 Current beside it unchanged): 2024 has no function that returns a segment's CA.
  In 365 GetFirstPara and GetNextPara call GetCaFromCmnmseg; in 2024 both, and nobody else, ask 1594A5 (ecx = client, edx = cp, stack:
  segment, cpFirst; ret 8): nonzero = cp is at or past the segment's end. For a footnote (kind 0x800) it takes the end from C401A9
  (ecx = out {first, end}, edx = the notes' PLC [DOD+2F4], stack: cp; ret 4). The hook on 1594A5 answers yes from the start for a note
  after a hidden mark, and for the first note of a chain the end of the last joined note.
- The DOD's kind is at +2A8 there (+48 in 365), with the same values: found by the masks 148FFh, 4800h, 4900h, 4FFh.
- XchSafeFetchPdodCp = 5A0297 there: same arguments, the CHP copied out the same way, fSpec bit 20 of dword 0.
- Not checked: the second route (717E03 / 717E42), taken when 96DFD answers 1; it did not get in the way in the test.
- GetNm1 is inlined in FserrGetFootnoteSegment (client, note reference, out; ret 0Ch).

## 4. Real Word on clean machines - .github\workflows\word-check.yml
- One machine per version; it installs that Word (32-bit) and compares Word alone with Word plus the patch.
- Passed 2026-12-29 (run 52614372046): hebnum, centerlast, gap, run-in in 365 Current 20729.20116, Monthly 20625.20254 and
  Semi-Annual 20625.20262; hebnum in Word 2024 17932.21236.
- Same day: hebnum, centerlast and gap in LTSC 2024 17932.21236 (run 52617308641). Office 2024 Home and Pro from shops
  (Home2024Retail, ProPlus2024Retail, channel Current) are build 20729.20116, the same as 365 Current: all four pass
  (runs 52618092893, 52620588950). The edition does not matter, the build does.
- Word itself reports some footnotes of a column 3 pt further right (Information(5)), with and without the patch.
- 2026-12-30: through the installed add-in (test setup, run 52708098902 of the app repo), each DLL loaded once from its x86 folder,
  0 failed in all six: 365 Current (run 52711010248), Monthly, Semi-Annual, 2024 LTSC, Home, Pro (run 52712090863).

## 5. Vertical justify in 32-bit mspts70 (case 5)
- FsQuerySectionDetails is an export; the band function K is `55 8B EC 53 8B DA 56 57 8B F9 8B 0B 39 4B 04 75 ?? 6A 1E 5A E8`,
  `__fastcall`(ctx, list, shift, rect*), called by E only (4 sites in 365, 5 in 2024). E = `__fastcall`(ctx, dir, info, ..), info as in
  64-bit with 4-byte pointers. RVAs (E / K): 20625 28B6 / 9216E, 20729 41E20 / 8770F, 17932 80DA1 / 81EE4. The three are hooked whole.
- New x86 DLLs need `/EXPORT:Name=_Name@n`: without it GetProcAddress does not find the name (runs 52712345113, 52712958058).

- In Word, 2026-12-30, injected (runs 52718296243, 52718282577): `vjust\bug.docx` in 365 Current, Monthly and LTSC 2024. Word alone: page 4,
  right column, the text runs 3 pt into the footnotes. With the patch no column does; switched off, as Word alone. 222 bands mirrored.
- `ci\vjgaps.py` measures it. pymupdf 1.28.2 is the version with a 32-bit wheel; without one pip compiles it for a quarter of an hour.

## 6. Hanging window in 32-bit Word (case 4) - VERIFIED injected, 365 Current and Monthly (run 52719353863)
- One and two window lines, English and Hebrew, a changed first word (the window follows, the stored indent stays), a plain hanging indent
  untouched, closed documents forgotten.
- Text put in through the object model on an English machine is not marked right-to-left. A Hebrew first word is then a nested run
  (depth 2), and the window keeps the stored width instead of following. Typed Hebrew is marked; the test uses Selection.RtlRun.
- In Hebrew, Information(5) after the first space is about a space (5 px at 100 dpi) off from where the second word is drawn; the window
  is where the word is drawn. The test measures the picture there.

- LTSC 2024 (17932.21236) has its own patterns and offsets, VERIFIED in Word (run 52722388490, 365 Current beside it unchanged):
  - FormatLineCore 166A88 (ret 40h), ApplyPapToLine 1693CD (8 arguments, ret 18h; no separate legacy one), LserrFetchRun 16A7EC
    (10 arguments; LSFETCHRESULT = kind (5 = text), text +4, cch +8), LserrQueryLineCpPpointCore 1C641C, DOD destructor AF4A4.
  - FetchPap (161AE5) writes the paragraph's stored indents into the paraclient itself, so a W put there before is lost. The hook is on its
    last step 164569 (`__fastcall`(paraclient, column, left, first, right, _, lspap*)): W goes into the paraclient and the arguments.
  - Paraclient left / first +144 / +148, or +44 / +48 when 160523 (extra properties) says no; lspap first +18, left +1C; restr flags +28;
    FLILS CpMin +3A0, paraclient +3A8; the formatter's lspap getter at vtable +2C.
  - Seen, not chased: in Hebrew the window has the stored width (54 px, the word is drawn at 58) until line 1 is laid out again.

- 2026-12-30, all five patches and all cases (table in a footnote included) through the installed add-in, run 52727516316, setup run
  52723326370 (app 64f78f4bc): 0 failed in 32-bit 365 Current, Monthly, Semi-Annual, 2024 LTSC, Home and Pro.

## 7. A table inside a footnote, Word 2024 LTSC - bug found in review, VERIFIED, fixed
- 1594A5 is asked about table cells too (depth [seg+10] > 0, flags 200h / 400h at [seg+14]) and then takes the end from the cell caches.
  The run-in hook gave it the note's end: every cell was drawn again after the first (22 lines instead of 12, run 52719237667).
  The hook now touches only what Word itself answers from the note: as Word alone (run 52719256481). Test case `fntable`.

---

## 8. 64-bit Word: the patches were tied to one build - VERIFIED statically (2026-12-30)
The 64-bit patches were written on 16.0.20625.20174, with exact bytes or fixed RVAs. Looked for in the 64-bit DLLs of today's builds:
| | 20625.20254 / .20262 | 20729.20116 (365 Current, retail 2024) | 17932.21236 (LTSC 2024) |
|---|---|---|---|
| hebnum | found | found | formatter has another prologue: off |
| ftnlay, column gap | found | found | off |
| ftnlay, run-in | off (call targets inside the signature) | off | off |
| vjfix | found | only K found: off | off |
| centerlast, hangwin | off (fixed RVAs) | off | off |
Off = nothing is written, Word stays as it is.
Fix: `Native64\hook64.h` (the twin of hook32.h: signatures with wildcards, exactly one match, a 5-byte jump) used by every patch.
LTSC 2024 x64 has the same shape as its 32-bit one (section 3): no GetCaFromCmnmseg, AtSegmentEnd 36fca0; the DOD's kind +390, the notes' PLC +414;
segment: DOD +10, depth +18, flags +1c; client flags +18. Resolution of the column gap +308 / +30c (365: +140 / +144).
In all five builds vjfix's K is called from E only, so K and FsQuerySectionDetails are hooked whole, as in 32-bit.
In real Word - VERIFIED: injected (runs 52731107191, 52731189990: 365 Current, Monthly, LTSC), then through the installed add-in, every case, in
all six Words of word-check, 32-bit and 64-bit: 888 checks, 0 failed (run 52739075033, setup from release test 52734221869, app 8012206ab).
Known, left so: vjfix's E has a second caller that does not ask FsQuerySectionDetails first (20625 48013, 20729 1aab0, LTSC ae4a8), so the
direction it uses there may be of the section asked last. As before this change; whether a document gets there with several columns: not checked.
hook32.h / hook64.h write nothing when they cannot pause every other thread of Word.

## 9. Every Word (user, 2026-12-30, canon): the patches must work in every year and every edition (Home, Student, Pro, LTSC, 365, ...)
An edition is only a name: what counts is the build. Builds the installer gives today (runs 52739075033, 52732935608), and the state of the patches:
| Build | Sold as | Patches |
|---|---|---|
| 16.0.20729, 20625 | 365 (all plans and channels), 2024 retail (Home, Business, Pro) | done, 32 and 64 |
| 16.0.20827 | 365 Beta (section 10) | done, 32 and 64 |
| 16.0.17932 | 2024 LTSC | done, 32 and 64 |
| 16.0.20326.20498 | 2021 retail (Home, Student, Pro) | done, 32 and 64, through the add-in too (run 52776939886) |
| 16.0.19127.21032 | 2019 and 2016 retail (Home, Student, Pro) | done, 32 and 64, through the add-in too (run 52776939886) |
| 16.0.14334.21116 | 2021 LTSC | done, 32 and 64, through the add-in too (run 52776939886) |
| 16.0.10417.20251 | 2019 volume | done, 32 and 64, through the add-in too (run 52776939886) |
| 16.0.5xxx (MSI) | 2016 volume; its files come in the monthly updates (Microsoft Update Catalog) | written; only disassembly and emulation (16.0.5569): an MSI Word cannot be installed in CI. TRY IT ON A REAL ONE |
| 15.0.5603.1000 | 2013 (channel 39168D7E-077B-48E7-872C-B232C3E72675 on the Office CDN) | done, 32 and 64, through the add-in too (run 52776939886) |

- Landed on app master (c852c0130). Runs 52759510122 (centerlast, hangwin) and 52759623829 (hebnum, gap, runin, fntable,
  vjust): Word 2021 Pro and 2016 Pro retail, 32 and 64-bit, 0 failed.
- Getting the DLLs: `tools/builds/getdlls.py` reads the package's own manifest and takes only the DLLs. 16.0.20326.20498 has an empty
  manifest: its DLLs were joined from the whole package. `tools/builds/sigtable.py`: every signature over every build.
- No symbols at Microsoft for wwlib or mso of any older build looked at; functions are found by comparing with the known builds. How each was found:
| | 20326 x86 | 20326 x64 | 19127 x86 | 19127 x64 |
|---|---|---|---|---|
| centerlast callback | 21d90b | 217a0 | 4e30d2 | 44d8f0 |
| ApplyPapToLine / its legacy | 147b41 / 1b84b0 | 1264644 / 3add0 | 1c1b87 / none | 267474 / none |
| LserrFetchPap / its last step (indents) | 4910a7 / 1a257c | 1264b28 / 307c0 | 1bbfc8 / 22bbc4 | 33f0d0 / 344900 |
| LserrFetchRun / FormatLineCore | 1c5d39 / 711ab | 406d0 / 49fe4 | 1c41ab / 1beb3e | 1663d0 / e6b40 |
| DOD::~DOD / Query | 295219 / 1b7290 | dec210 / 10e93c | 38e357 / 230e8a | 490260 / 1cc99c |
| footnote column info | d5ab49 | bf2010 | bbf136 | db7820 |
| AtSegmentEnd / GetCaFromCmnmseg | 232f1c / d5c19d | 21cba8 / b182c0 | 1a3592 / 1a67cf | 32f4d8 / 332740 |
| vjfix E / K (mspts70) | 2ae7c / ad86d | 78844 / d5e84 | 532ea / a9b56 | ccec0 / cce1c |
- 20326 has two sets of indents in the paraclient; Word's own getter says which one is in use. 20326 and 19127 have both AtSegmentEnd and
  GetCaFromCmnmseg and choose at run time: both are hooked. 20326 x64: FsQuerySectionDetails is inlined where vjfix needs it, so the
  direction is asked when Word asks for the section's column lists.
- **Final run 52776939886 (2026-12-30), VERIFIED**: installer of release test run 52772392125, all patches through the add-in, 16 versions / editions
  (365 Current, Monthly, Semi-Annual; 2024 LTSC, Home, Pro; 2021 LTSC, Home, Pro; 2019 volume, Home, Pro; 2016 Home, Pro; 2013 Home, Pro) x 32 and 64-bit:
  32 jobs, 2560 PASS, 0 failed.
- **One DLL (user, 2026-12-30), VERIFIED**: the five patches are one file, WordPatches64.dll, and WordPatches32.dll for 32-bit Word; each hooks at the first call of its
  own function. Injected: run 52784337614 (365, 2019, 2013, 330 PASS). Through the add-in, same 32 jobs: run 52787565443, 2433 PASS, 0 failed (setup: run 52784733844).
- `WordRows(wwlib)` (hook32.h, hook64.h) reads the file version in memory and leaves out signature rows of other Words; an unlisted version tries all rows.
- Word 2013 differs: Line Services and the page engine are in msptls.dll (Ptls6). centerlast: in compatibility mode 15 argument 3 (kjust) is always 4, the real one is in the
  paraclient (argument 1) at +c8 (x64) / +a8 (x86) (wwlib v2013.x64 fb81c / fb823, read at 1763d1). hangwin: lslinerestr has no first-line bit; one function prepares the
  paraclient per line (Install2013). ftnlay: AtSegmentEnd is __stdcall (client, &cp, seg, flag). hebnum ordinals: 832 / 7803 (x86), 9807 / 5742 (x64); 2016 MSI 3483 / 3161, 2194 / 4422.
- rva, x86 / x64. ftnlay gap: m2016 7e0da3 / 9d6fc4, v2013 84b791 / 8358bc; AtSegmentEnd: m2016 b504c / 18ae44, v2013 73fe1 / 81f94. centerlast: v2021 265119 / 36bd10, v2019 1ba981 / 40f330,
  m2016 3e9305 / 28b12c, v2013 1ee7dc / 15de54. hangwin 2013: prepare 78054 / 877ac, FetchRun 79e9b / 885e4, FormatLineCore's chooser 76c1d / 85b90, ~DOD 23c7c0 / 15932c, query 9cfe6 / b2070.
- Test traps: Word 2013 gives no page picture (Pages.Item(1)) until its window is drawn, and once drawn it opens a hidden "Sign In" dialog that rejects every call: test-word.ps1 closes it.
- 2021 LTSC and 2019 volume, 32 and 64-bit: hebnum, gap, runin, fntable, vjust 0 failed (run 52763208361); centerlast 0 failed (52762803578).
  hangwin: a paragraph already on screen when the patch is switched on keeps the stored indent until its first line is laid out again
  (Hebrew: 43 px instead of 48); laid out whole it is exact, 48 / 48 (run 52763703208). These Words keep line 1 after an edit further on.
- 14334 (2021 LTSC) and 10417 (2019 volume): the page layout is inside wwlib, there is no mspts70.dll. 2013 loads msptls.dll.
- Word 2013 installs in Actions with its own deployment tool (`word-check.yml`, 2013-pro). The 2016 volume edition (MSI): no public
  source to install it from found.

## 10. Weekly check of Word 365 (user, 2026-12-30) - VERIFIED (runs 52837907638, 52840160225)
- word-check.yml runs by itself on Sundays: 365 in Beta, Preview, Current, Monthly, Semi-Annual, 32 and 64-bit; the real tests, then `tools/builds/symcheck.py`: the functions the
  patches need by their names in Microsoft's symbols, against our signatures. LOST = no signature fits; its place and a new signature are printed. A failure opens an issue
  here (or adds a comment to the open one).
- Symbols exist for wwlib and mso of 20625, 20729 and Beta 20827; none for mspts70 (vjfix) and none for LTSC 2024.
- **Beta 16.0.20827.20000 - VERIFIED, all five patches, 32 and 64-bit** (run 52846101223: Beta, Preview, Current, Monthly, Semi-Annual, 10 of 10 jobs; the final source:
  run 52848297187). Same functions, arguments and structures as 20729, other code shape; issue 1. What differs:
  - hangwin 64-bit: CpFirstLineTemp is asked of the core got by ParaContentExtrapropCoreGetOrCreate (as 20625 does), Pdod still through the facade. 32-bit: both facade.
  - ftnlay: the resolution is at +1b0 / +1b4 in 64-bit, +144 / +148 in 32-bit; it is read from the code. vjfix: only E changed shape; K, its callee, is byte for byte the same.
- **The automatic fix (tools/builds/autofix.py), VERIFIED**: with the 20827 rows taken out again, run 52847444608 failed on Beta, wrote 11 rows by itself, and started run 52848368925,
  which built and tested them: all passed, 32 and 64-bit. It also makes 20729's hangwin row again (emulator only). The result goes to the issue; it is never put into the add-in
  by itself (this repo has no right to write there, and a person reads the change first).
  - What it can: new code shapes of known functions; hangwin's places inside them (by the names of what is called); vjfix's E as the one function that calls K.
  - What it cannot: a function that is gone, split or takes other arguments, a structure that moved where the patch has a fixed offset, K itself, a build without symbols.
    Then it says what is missing, or the test run fails, and the issue says so.
- Beta's package on the CDN has an empty manifest (getdlls.py cannot take single DLLs from it); the installer works.

# Case 7: our title bar on Word task panes, every Word version

Question: does the bar of the add-in (KleiKodeshVsto, OfficePaneChrome\OfficeTitleStrip.cs) work in every Word that can be installed,
and where not, why. Test: `.github\workflows\titlebar-check.yml`, `titlebar\`: the published add-in (setup v11.2.0) in real Word on a
clean machine per version, a real mouse, beside a stock Office pane. Sections 1-6, 2026-12-29: the published add-in, not changed.
**Section 7, 2026-12-30: the add-in changed; the bar is seen and works in every Word tested, 365 included.**

## 1. Which versions - VERIFIED (runs 52628000973, 52638438660 for 2016)
| Word | build | bits | Office's own title window | our bar: mouse | our bar: seen |
|---|---|---|---|---|---|
| 2016 ProPlus retail, as installed today | 16.0.19127.21032 | 32, 64 | no | 59/59 | 58/59 |
| 2019 volume | 16.0.10417.20251 | 32, 64 | no | 64/64 | 63/64 |
| LTSC 2021 | 16.0.14334.21116 | 32, 64 | no | 64/64 | 63/64 |
| LTSC 2024 | 16.0.17932.21236 | 32, 64 | no | 64/64 | 63/64 |
| 2024 ProPlus retail | 16.0.20729.20116 | 32 | no | 64/64 | 63/64 |
| 2024 Home retail | 16.0.20729.20116 | 64 | no | 64/64 | 63/64 |
| 365 Current | 16.0.20729.20116 | 32, 64 | yes | 0/36 | 0/36 |
| 365 Monthly Enterprise | 16.0.20625.20254 | 32, 64 | yes | 0/36 | 0/36 |
| 365 Semi-Annual | 16.0.20625.20262 | 32, 64 | yes | 0/36 | 0/36 |
- Checks per job. The one miss of the working versions is the live change to 150% (section 5). "Back to 100%" is not counted: its
  close box is off the screen there, so the check passed for nothing.
- It follows the product, not the build: 2024 retail and 365 Current are the same build, one works and one does not.
- The add-in's log says "attached" and "built" in 365 too, with no error: it cannot tell that nobody sees the bar.

## 2. Why - VERIFIED (part `proof`, run 52635248409: all six 365 jobs alike, all others have neither cause)
Two causes, both needed:
1. Order. In 365 the title is a window of its own in the strip (NetUINativeHWNDHost > NetUIHWND in MsoCommandBar), there before our bar.
   A new child window goes to the bottom of its siblings, and OfficeTitleStrip.Place keeps the order (SWP_NOZORDER). Under it 18 of 18 times
   in each job.
2. Layer. That window draws through DirectComposition, above everything in the surface that ordinary windows share.
   - Its ink: 417 px on the screen, 0 px in the shared surface. In the others all of the title's ink is in the shared surface.
   - CreateTargetForHwnd(NetUIHWND, under children) answers "already composed". Control on a window of ours: free, taken while held, free.
   - A plain coloured window on a stock pane, none of our code: moved to the front it gets the mouse and is fully painted in the shared
     surface, and 0% of it is on the screen.

## 3. What shows the bar in 365 - only TRIED by the test, nothing decided
| the test does to our bar | mouse | seen (5 rounds, each of six 365 jobs) |
|---|---|---|
| nothing | 0/5 | 0/5 |
| front | 5/5 | 0/5 |
| front + layered (WS_EX_LAYERED, alpha 255) | 5/5 | 5/5 |
| front + Office's title window hidden | 5/5 | 5/5 |

The everyday checks with each, 365 Current 64-bit only (run 52633455412), done again by the test after each new creation:
- Layered: 11 of 11 times seen with the mouse; buttons, pop-out, hide, docking, dragging, width, two windows work.
- Title hidden: 5 of 5, but Office's title came back over the bar after a width change, and dragging the pane failed (why: not checked).
- NOT covered by either: scaling, themes, Hebrew, 32-bit. The rounds above cover 32-bit for "seen" and "mouse" only.

## 4. Dead ends
- Why only 365: NOT PROVEN. Word's downloaded switches (HKCU ...\16.0\Common\ExperimentConfigs\Ecs\word\ConfigContextData: hex pieces, joined
  they are a list of "F" name, "V" value), 365 Current against 2024 Home, same build: about 1,800 each, about 50 differ, none names a pane,
  title, chrome or composition. Office records PerpetualLicenseInfo 0 / 2024 and SubscriptionCustomerLicenseInfo 1 / 0: fits
  "by licence type", proves nothing.
- Front alone, and front with a redraw: the mouse, never seen.
- "UI Theme" in the registry is not taken when Word starts: the test picks the theme in Word's Options.

## 5. Smaller findings, also where the bar works
- Scale 100 -> 150% with the pane open: the bar keeps its size (584 px on a pane of 884), the hide button is not seen; back at 100% the
  close box is off the screen.
- Pane dragged wider: the bar stays 8-16 px short (4 px in 365).
- WITHDRAWN (run 52664109993): "a double click on the empty part of the floating bar does not dock it". The test had clicked our selector,
  which fills a 200 px pane up to 6 dip before the hide button. A double click in those 6 dip docks it (section 7).
- Our X stands 5 px across and 1-4 px down from the place of Office's.
- Check "only the selector beside the buttons" fails in every job and is probably too strict: not a finding.
- One time in 2024 Home close and pop-out did not light up under the mouse; not seen again in two more passes.
- NOT EXPLAINED, seen now and then, all without a window over the bar: in 2016 64-bit the bar was not painted about half a second after it came,
  2 of 5 times in one run, 0 of 10 in the next (with the mouse each time); in 2016 64-bit close, once, did not light up under the
  mouse (as in 2024 Home above). Late painting on a slow machine is possible, not shown.

## 6. Not tested
- Word 2016 as it first came: its build 16.0.4229.1024 is refused by the installer (30029). Word 2013: the installer takes it, not tested.
- The Black theme in Word 2016: its list offers Colorful, Dark Gray, White and "Use system setting" only; the checks named "theme Black" ran in Dark Gray.
- 200% scaling (175% is the largest the machines offer), an activated or signed-in Word, more than one screen, a touch screen.

## 7. The changed add-in - VERIFIED in all 16 jobs (run 52674067197, test 105e6620, setup from app commit baaae560, Release test run 52671162367)
| Word | bits | mouse | seen | fits the strip | checks failed |
|---|---|---|---|---|---|
| 2016 | 32, 64 | 59/59 | 59/59 | 31/31 | 52, all the check's own fault (below) |
| 2019, LTSC 2021, LTSC 2024 | 32, 64 | 63/63 | 63/63 | 34/34 | 58, the same |
| 2024 retail (32), 2024 Home (64) | | 63/63 | 63/63 | 34/34 | 0 |
| 365 Current, Monthly Enterprise, Semi-Annual | 32, 64 | 63/63 | 63/63 | 34/34 | 0 |
Checks per job; builds as in section 1. Live scale change included. The proof rounds "as the add-in made it": 10 of 10 in each job.

What was changed (OfficeTitleStrip.cs):
- 365: where a visible window of Office's own lies over the title area, our bar became layered (alpha 255) and went to the front; the other Words
  kept a plain window in this run. Looked for at each fit, at each paint of the strip and when a window is created in it: Office moves one and the
  same title window from strip to strip (windows.log), and the strip gets no create message for that. SINCE CHANGED, see below.
- Size: fitted again when the pane's content is laid out (Office sizes the strip first), with the scale of that moment.
- Colour: under Office's title window the strip's middle holds an older colour (#262626 where Black is #181818, #666666 where Dark Gray is #525252;
  who left it there: not proven). There the strip's edges beside the pane are read. Found by run 52668355429.
- X: centre 16 dip from the pane's edge, 7 px + 16 dip below the strip's top. Off by at most 0.5 px in every job, except 2024 retail and Home at
  100%: ours 2 px higher than Office's (left so).
- The bar's cut round corners are gone: a click there went to the window under it. The X's outermost corner pixel now closes our pane.

The 452 failures, in 8 jobs, are one check, "glyph in its box" of close and pop-out: it still wanted the glyphs at half the bar + 3 px, the place before
the change. Judged again from the recorded positions against the X's line: none of the 1,662 glyphs measured is wrong, at most 0.5 dip off. The check is
corrected; the corrected check has not run. "Off centre" in the old check's text is the distance from that old line, NOT from the middle of the box.
From the middle of the box, by the recorded positions, X at 100% (+ is too low; section 1's run before, this run after):
| | before | after |
|---|---|---|
| 2019, LTSC 2021, LTSC 2024 | +3 px | -1 to -0.5 px |
| 2024 retail and Home | +2.5 px | -0.5 px |
| 365 | not seen | +1.5 px (150%: +2.5 to 3, 175%: +3 to 3.5) |
A second check now measures this for close, pop-out and hide, within 2 dip; on the recorded positions it passes for all 1,662. In 365 the strip is 27 px high
and Office's own X is not in its middle: our boxes keep the full height, so that no click beside them reaches Office's X.

- Double click on the empty part of our floating bar docks it: 2 of 2 in the ten others, 1 of 1 in each 365 job (there the second try did not
  run: our pane did not float again; why: not checked).
- Close, pop-out and hide lit up under the mouse in every job, after 16-79 ms; in one job (365 Semi-Annual 64) after 101-648 ms. The older test
  looked once, after 200 ms: so slow machines may explain the misses of section 5, not proven. The unpainted bar was not seen again.
- Still not tested: section 6; Windows 10 (the machines are Windows Server 2025); a first pane that opens partly off the screen in Black.

After that run (the user's decisions, 2026-12-30) - VERIFIED in all 25 jobs, 0 failures (run 52732935608, test afe4f332, setup from app commit
211b377d, Release test run 52729071158): 838 checks each, 771 in the three 2016 jobs (no Black theme there):
- One method in every Word: the bar is always layered and always kept in front, and its colour is always read at the strip's edges. No search for
  Office's title window any more. Known before: forced so by the test, seen and mouse 5 of 5 rounds in each of the 16 jobs (run 52635248409); the edges
  are 8 px on each side in all 554 fits recorded in run 52674067197 (100, 150, 175%, floating, docked left, Hebrew), and in all 394 pictures of Office's own stock
  strip both have exactly the title's colour. If Windows refuses the layer, that pane keeps Office's own title, now in every Word.
- The selector is as wide as what it shows and leaves a button's width (32 dip) free to drag the pane by. On a narrow pane it shrinks: title cut
  short, then icon and arrow, then the icon alone; only then does the free space shrink. It never goes away.
- New checks: layered and first in the strip; the selector is there; the free width; no black flash while the pane opens and is widened.
- New editions in the workflow: 365 Personal / Family and Business, 2024 Home & Business, 2021 Home & Student and Pro Plus retail, 2019 and 2016 the
  same way (their product names are not on Microsoft's list for the installer).
  All of them were installed and tested. 2019 retail and Home are the same build as 2016 (16.0.19127.21032), and 2021 retail and Home a newer one than
  LTSC 2021 (16.0.20326.20498), with the look of 2024.
- FOUND on the way (run 52722671258, setup from a8832451): until it is painted, a layered window shows what lies behind it, here Office's own title.
  Seen once in 365 Semi-Annual 32-bit, over 0.5 s after hide and show; at opening in LTSC 2024 32-bit our buttons came 833 ms after the bar. The bar is now
  painted at once when it is placed (Control.Update). After it: 45-96 ms at opening, 32-95 ms shown again, 13-39 ms widened, in all 25 jobs. The late
  painting was rare, so one clean run makes it likely, not certain, that it is gone.
- Still not tested: Word 2013, 2016's first build, an activated or signed-in Word, Windows 10, 200% scaling, several screens, touch; the editions Standard,
  Professional and Word alone.

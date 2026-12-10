@echo off
call "C:\Program Files\Microsoft Visual Studio\18\Community\VC\Auxiliary\Build\vcvars64.bat" >nul || exit /b 1
cd /d "c:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\DocDesign\DocDesignTaskPane\HangingWindowPatch\native"
cl /nologo /O2 /W4 /LD /GS- /DHANGWIN_RESEARCH hangwin.c /Fo:research.obj /link /out:"c:\Users\Public\Documents\KleiKodeshProject\KleiKodeshVsto\MsWordPatch\hangfirst\hangwin_research.dll" kernel32.lib || exit /b 1
echo BUILD OK


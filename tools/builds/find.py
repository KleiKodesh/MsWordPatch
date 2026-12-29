import re,sys
P=[r'LserrFGetLastLineJustification',r'^\??_?FserrGetFootnoteColumnInfo',r'^\?GetCaFromCmnmseg',r'^\?XchSafeFetchPdodCp',r'^\?GetNm1@',r'^\??_?CchXchFootnote',r'^[_@]?MsoCchFormatLongNfc',r'^[_@]?MsoNfcFirstLast',r'^\?ApplyPapToLine',r'^\?LserrFetchPap(Legacy)?@',r'^\?LserrFetchRun@',r'^\?FormatLineCore',r'^\?\?1DOD@@',r'^\?CpMin@FLILS',r'^\?LserrQueryLineCpPpointCore',r'FUseParaClientExtraProp@',r'ParaClientExtrapropGetOrCreate',r'^\?CpFirstLineTemp',r'^\?Plsparaclient@FLILS',r'^\?CchLongToRgxchNfc']
known={'LserrFGetLast':'3fce0','ApplyPapToLine@':'19f7e10','ApplyPapToLineLegacy':'510a8','LserrFetchPap@':'19feefc','LserrFetchPapLegacy':'39ca0','LserrFetchRun':'55860','FormatLineCore':'6c120','??1DOD':'f2ec80','CpMin':'67188','LserrQuery':'4bff0','FUsePara':'67800','GetOrCreate':'67820'}
R=[re.compile(p) for p in P]
for d in sys.argv[1:]:
    print('#####',d); L=[l.split(' ',2) for m in('wwlib','mso') for l in open(f'{d}/{m}.pub')]
    for r in R:
        h=[(a,n.strip()) for a,_,n in L if r.search(n) and 'FlilsLegacy' not in n]
        print('--',r.pattern,len(h))
        for a,n in h[:6]: print('  ',a,n[:260])

"""Generate source excerpts for the additional readiness catalogue.

Every excerpt must be on its printed page of src/evalman.json, the in-app EVALMAN text.
"""
from pathlib import Path
import json
import re
ROOT = Path(__file__).resolve().parents[1]
evalman = json.loads((ROOT/'src/evalman.json').read_text(encoding='utf-8'))
pages = {}
for section in evalman['sections']:
    parts = re.split(r'\[(?:Page|PDF page) ([^\]]+)\]', section['text'])
    for label, body in zip(parts[1::2], parts[2::2]):
        pages[label] = pages.get(label, '') + ' ' + body
def norm(s):
    return re.sub(r'\s+', ' ', s.replace('“','"').replace('”','"')).strip()
rows = [
 ('VR-DUTIES',44,'1-11','paragraph 1-2, blocks 28-29; also page 1-12','Enter a brief statement of command employment and significant command'),
 ('VR-RETENTION',55,'1-22','paragraph 1-2, EVAL block 47','Select or place an "X" in Not Recommended or Recommended.'),
 ('VR-RATER',48,'1-15','paragraph 1-2, EVAL block 42; senior rater page 1-23','Type the last name, initials, and grade or rate of the rater and obtain'),
 ('VR-OPS-COUNSEL',93,'5-2','paragraph 5-6, FITREP/CHIEFEVAL counseling blocks 30-32','BLOCKS 30-32 Leave blank.'),
 ('VR-PFA',38,'1-5','paragraph 1-2, block 20; continues pages 1-6 to 1-7; Concurrent exception 4-12, page 4-5','Ensure data entered here matches data entered into the official Navy Physical'),
 ('VR-RS-NAME',42,'1-9','paragraph 1-2, block 22','Place a comma after the last name'),
 ('VR-RS-DESIG',43,'1-10','paragraph 1-2, blocks 23-24','Enter reporting senior\'s four-digit officer designator.'),
 ('VR-CONTACT',56,'1-23','paragraph 1-2, EVAL48/FITREP44/CHIEFEVAL51; OMPF/member-copy distinction','reporting senior\'s address and phone number for'),
 ('VR-PERIODIC',20,'12','enclosure (1), table 1 through 2026; table 1A page 12a (PDF page 21) from 2027; exceptions enclosure (2) 3-4/3-5','A periodic report may be omitted if a Service member has received a graded Regular report within the'),
 ('VR-CONTINUITY',74,'3-1','paragraph 3-2, Regular report continuity','Begin each Regular report on the day following the ending date of the previous'),
]
source = f"BUPERSINST 1610.10H {evalman['change']} ({evalman['changeDate']})"
lines=['Attribute VB_Name = "modValidationReferences"','Option Explicit',"' Excerpts below are generated only after matching the page text in src/evalman.json.",'Public Function ExpandedPolicyReference(ByVal code As String) As String',' Dim page As String, locator As String, excerpt As String, pdfPage As Long',' Select Case code']
q=lambda s:'"'+s.replace('"','""')+'"'
for code,pdf,page,loc,excerpt in rows:
    if norm(excerpt) not in norm(pages[page]): raise ValueError((code,page,excerpt))
    lines.append(f'  Case {q(code)}: pdfPage = {pdf}: page = {q(page)}: locator = {q(loc)}: excerpt = {q(excerpt)}')
lines += ['  Case Else','   ExpandedPolicyReference = NativeValidationReference(code): Exit Function',' End Select',' ExpandedPolicyReference = "'+source+'" & vbCrLf & "Printed page " & page & "; " & locator & " (PDF page " & pdfPage & ")." & vbCrLf & "Excerpt: " & Chr$(34) & excerpt & Chr$(34)','End Function',
'','Public Function NativeValidationReference(ByVal code As String) As String',' Dim method As String',' Select Case code',
'  Case "NV-SSN": method = "ReportCheckSocSecNum / ReportCheckRSSsn"',
'  Case "NV-RATER": method = "ReportCheckRater"',
'  Case "NV-COUNSEL": method = "ReportCheckCounseler"',
'  Case "NV-PFA": method = "ReportCheckPhysicalReadinessDT"',
'  Case "NV-CONTACT": method = "ReportCheckRSAddress"',
'  Case "NV-RATE": method = "ReportCheckRate"',
'  Case "NV-DESIG": method = "ReportCheckDesig"',
'  Case "NV-SUBCAT": method = "ReportCheckBilletSubcat"',
'  Case "NV-RRS": method = "ReportCheckRrsInfo"',
'  Case "NV-GROUP": method = "FolderCheckPeriodic / FolderCheckSpecial"',
'  Case "NV-RS-GROUP": method = "FolderCheckRSGradeConsistency / FolderCheckRSDesigConsistency / FolderCheckRSTitleConsistency"',
'  Case Else: NativeValidationReference = "A source excerpt has not been verified for this rule.": Exit Function',' End Select',
' NativeValidationReference = "NAVFIT98A compatibility review, not an instruction-based policy failure." & vbCrLf & "Version 2.2.0.332, ValidationModule." & method & vbCrLf & "REA evidence ev_8a845642608c3e4eda53106f794403a54b5904eaecf5004a18bdbc639e913c39; executable SHA-256 5366f1c1bb147f1706094c5e3e1d62981f34fc6cb301e4006a892acfbfab58cf."','End Function']
(ROOT/'src/modValidationReferences.bas').write_text('\n'.join(lines)+'\n',encoding='utf-8')
print(f'PASS: {len(rows)} additional source excerpts match their PDF pages')

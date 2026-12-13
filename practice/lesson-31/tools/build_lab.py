"""Generate lesson 31's disconnected starter and solution using stdlib only."""
from pathlib import Path
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[2]/'tools'))
from build_pack import workbook, write_csv

ROOT=Path(__file__).resolve().parents[1]
HEADERS=['RecordID','Period','DepartmentCode','Classification','Amount']
MAP=[['D20','Capital'],['D10','Operating']]

def build():
    for state,classification in [('starter','Operating'),('solution','Capital')]:
        data=[['R104','2026-04','D20',classification,1250],['R105','2026-04','D10','Operating',800]]
        write_csv(ROOT/state/'2026-04.csv',HEADERS,data)
        write_csv(ROOT/state/'approved-map.csv',['DepartmentCode','ExpectedClassification'],MAP)
        # Exact-match lookup only after uniqueness check: duplicate map keys never get first-match approval.
        detail=[HEADERS+['LookupRows','ExpectedClassification','ClassificationCheck']]
        for i,row in enumerate(data,2):
            detail.append(row+[
                f'=COUNTIF(ApprovedMap[DepartmentCode],C{i})',
                f'=IF(F{i}=1,INDEX(ApprovedMap[ExpectedClassification],MATCH(C{i},ApprovedMap[DepartmentCode],0)),"UNRESOLVED")',
                f'=IF(F{i}<>1,"KEY ERROR",IF(EXACT(D{i},G{i}),"OK","MISMATCH"))'])
        sheets=[('START HERE',[
            ['LESSON 31 — DISCONNECTED PRACTICE '+state.upper()],
            ['No queries, connections, macros or scripts. Not an accepted report.'],
            ['Recalculate in Excel before observing formulas. See the companion README.'],
            ['Inputs are a local snapshot; editing the CSV does NOT update this workbook.'],
            ['Starter: R104 Operating conflicts with approved D20 Capital.'],
            ['Solution changes only that Classification value.'],
            ['Overall readiness is deliberately NOT VERIFIED even when arithmetic passes.']],None),
            ('Approved Map',[['DepartmentCode','ExpectedClassification']]+MAP,'ApprovedMap'),
            ('Accepted',detail,'AcceptedRows'),
            ('Audit',[
                ['Control','Calculated (uncached)','Required'],
                ['Source record count',2,2],
                ['Loaded records','=COUNTA(AcceptedRows[RecordID])',2],
                ['Count difference','=B2-B3',0],
                ['Source amount',2050,2050],
                ['Loaded amount','=SUM(AcceptedRows[Amount])',2050],
                ['Amount difference','=ROUND(B5-B6,2)',0],
                ['Classification mismatches','=COUNTIF(AcceptedRows[ClassificationCheck],"MISMATCH")',0],
                ['Unresolved/duplicate keys','=COUNTIF(AcceptedRows[ClassificationCheck],"KEY ERROR")',0],
                ['Fixture controls','=IF(AND(B4=0,B7=0,B8=0,B9=0),"PASS","FAIL")','PASS'],
                ['Other required checks observed','NOT VERIFIED','PASS'],
                ['Overall decision','=IF(AND(B10="PASS",B11="PASS"),"PASS","HOLD")','PASS']],None),
            ('Observation',[
                ['Field','Observed value (operator completes; no results prefilled)'],
                ['Workbook and copy retained',''],['Operator and time',''],['Recalculation completed',''],
                ['Classification mismatches observed',''],['Key errors observed',''],['Accepted count/amount observed',''],
                ['Other required checks and evidence',''],['Overall decision observed',''],
                ['CSV update/loaded-output refresh observed','NOT EXECUTED — disconnected example']],None)]
        workbook(sheets,ROOT/state/f'Audit_{state.capitalize()}_2026-04.xlsx')
    (ROOT/'expected.json').write_text('''{
  "period": "2026-04",
  "acceptedRows": 2,
  "acceptedAmount": "2050.00",
  "starter": {"classificationMismatches": 1, "mismatchedRecord": "R104", "fixtureControls": "FAIL", "overallDecision": "HOLD"},
  "solution": {"classificationMismatches": 0, "fixtureControls": "PASS", "overallDecision": "HOLD"},
  "overallHoldReason": "Other required checks have not been observed."
}
''')

if __name__=='__main__': build()

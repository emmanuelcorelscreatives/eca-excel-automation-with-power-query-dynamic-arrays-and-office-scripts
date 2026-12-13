"""Native Excel input workbooks and paste-ready formula files; no formula evaluation."""
from pathlib import Path
import csv,io,json,sys
sys.dont_write_bytecode=True
ROOT=Path(__file__).resolve().parents[1]; REPO=ROOT.parents[1]
sys.path.insert(0,str(ROOT.parent/'tools'))
from build_pack import workbook,write_csv

def resource(n): return next(REPO.glob(f'modules/05/lessons/{n}-*/resources/01-*')).read_text()
def block(text,start,end): return list(csv.reader(io.StringIO(text.split(start+'\n',1)[1].split(end,1)[0].strip()),delimiter='\t'))
def build():
    text=resource(24)
    summary=block(text,'Period\tDeptKey\tActual\tTarget','\n\nExceptionsData')
    summary.insert(0,['Period','DeptKey','Actual','Target']) # start delimiter consumed the header
    exceptions=block(text,'Period\tRecordID\tDeptKey\tIssue','\n\nReportView:')
    exceptions.insert(0,['Period','RecordID','DeptKey','Issue'])
    formulas={}
    for anchor in ['A6','G6','H6','I6','J6']:
        formulas[anchor]=text.split(anchor+':\n',1)[1].split('\n',1)[0]
    # Companion guards prevent XLOOKUP first-match from silently consuming duplicate period/key summaries.
    formulas['L2']='=IF(COUNTIF(tblDeptMonth[Period],$B$2)=0,"No summary for period",LET(keys,FILTER(tblDeptMonth[DeptKey],tblDeptMonth[Period]=$B$2),IF(MAX(COUNTIFS(tblDeptMonth[Period],$B$2,tblDeptMonth[DeptKey],keys))>1,"Duplicate summary key","OK")))'
    for anchor,value in formulas.items(): (ROOT/f'lesson24/formulas/ReportView-{anchor}.txt').write_text(value+'\n')
    table25=block(resource(25),'Period\tDepartment\tResult\tAmount','\nConvert A1:D5')
    table25.insert(0,['Period','Department','Result','Amount'])
    f25=resource(25).split('Enter this formula only in H5:\n',1)[1].split('\n',1)[0]
    (ROOT/'lesson25/formulas/View-H5.txt').write_text(f25+'\n')
    for state in ['starter','solution']:
        s=[r[:] for r in summary]; e=[r[:] for r in exceptions]; t=[r[:] for r in table25]
        if state=='solution':
            s.append(['M2026-10','D40','70','65']); e.append(['M2026-10','R111','D10','Missing owner']); t.append(['2026-10','Marketing','Exception','95'])
        for r in s[1:]: r[2:]=map(int,r[2:])
        for r in t[1:]: r[3]=int(r[3])
        folder=ROOT/f'lesson24/{state}'
        write_csv(folder/'summary.csv',s[0],s[1:]);write_csv(folder/'exceptions.csv',e[0],e[1:])
        view=[['Period'],['','M2026-10'],[],[],['RecordID','DeptKey','Issue','','','','DeptKey','Actual','Target','Difference']]
        notes=[['Anchor','Formula text: paste into indicated cell after clearing output area']]+[[f'ReportView!{k}',"'"+v] for k,v in formulas.items()]
        workbook([('SummaryData',s,'tblDeptMonth'),('ExceptionsData',e,'tblExceptions'),('ReportView',view,None),('FormulaMap',notes,None),('Verification',[['Check','Expected','Observed','Decision'],['October after growth','3 exceptions; D10 20, D20 -5, D30 -10, D40 5','',''],['Duplicate period/key','L2 reports Duplicate summary key; HOLD','',''],['Native status','NOT EXECUTED; formula anchors intentionally blank','','']],None)],folder/'MonthlyView_Input.xlsx')
        folder=ROOT/f'lesson25/{state}';write_csv(folder/'stage.csv',t[0],t[1:])
        # H4:K4 matches source fixture. No fake dynamic array encoding/caches.
        view=[[],[],[],['']*7+table25[0]]
        workbook([('Stage',t,'tblStage'),('View',view,None),('FormulaMap',[['Anchor','Paste-ready formula'],['View!H5',"'"+f25]],None),('Verification',[['Check','Expected','Observed','Decision','Evidence'],['New row','Marketing95, Sales125, Support80','','','Stage A6:D6 and View H5:K7'],['Blockage','H5 #SPILL! while I7 BLOCK_TEST','','','Clear anchor before placing marker; restore same formula'],['Restoration','Same 3 rows; marker removed, anchor unchanged','','',''],['Native status','NOT EXECUTED','','','']],None)],folder/'Challenge_Input.xlsx')
    expected={'lesson24':{'initialOct':{'exceptionRecords':['R103','R108'],'performance':[['D10',120,100,20],['D20',85,90,-5],['D30',40,50,-10]]},'grownOct':{'exceptionRecords':['R103','R108','R111'],'performance':[['D10',120,100,20],['D20',85,90,-5],['D30',40,50,-10],['D40',70,65,5]],'actual':315,'target':305,'difference':10},'September':{'exceptionRecords':['R088'],'difference':-5},'noPeriod':['No exceptions','No summary for period'],'duplicateRule':'Any repeated selected (Period,DeptKey) is HOLD; do not trust first XLOOKUP match.'},'lesson25':{'initialOrder':['Sales','Support'],'grownOrder':['Marketing','Sales','Support'],'initialAmount':205,'grownAmount':300,'grownSpill':'H5:K7','blocker':'I7','expectedBlockedAnchor':'#SPILL!'},'nativeExecution':'NOT RUN'}
    (ROOT/'expected.json').write_text(json.dumps(expected,indent=2)+'\n')
if __name__=='__main__': build()

"""Extract exact lesson19 inputs and build disconnected inspection snapshots (stdlib only)."""
from pathlib import Path
from decimal import Decimal
import sys, io, csv, json
sys.dont_write_bytecode=True
ROOT=Path(__file__).resolve().parents[1]
REPO=ROOT.parents[1]
sys.path.insert(0,str(ROOT.parent/'tools'))
from build_pack import workbook, write_csv

def source_blocks():
    text=next(REPO.glob('modules/04/lessons/19-*/resources/01-*')).read_text()
    def block(start,end):
        return list(csv.reader(io.StringIO(text.split(start+'\n',1)[1].split('\n\n'+end,1)[0]),delimiter='\t'))
    accepted=block('AcceptedRows','Seeded DepartmentMap')
    seeded=block('Seeded DepartmentMap','Approved DepartmentMap after investigation')
    approved=block('Approved DepartmentMap after investigation','Query checks:')
    return accepted,seeded,approved

def derive(accepted,lookup):
    joined=[]; unmatched=[]; counts={}; keyrows={}
    for key,name in lookup:
        counts[key]=counts.get(key,0)+1; keyrows.setdefault(key,[]).append(name)
    for rid,month,key,amount in accepted:
        if key not in keyrows: unmatched.append([rid,month,key,amount])
        for name in keyrows.get(key,[None]): joined.append([rid,month,key,amount,name])
    groups={}
    for _,month,_,amt,name in joined:
        k=(month,name); n,total=groups.get(k,(0,Decimal(0))); groups[k]=(n+1,total+amt)
    summary=[[month,name,n,total] for (month,name),(n,total) in sorted(groups.items(),key=lambda p:(p[0][0],p[0][1] or ''))]
    duplicates=[[k,n] for k,n in sorted(counts.items()) if n>1]
    return joined,unmatched,duplicates,summary

def build():
    accepted,seeded,approved=source_blocks()
    ah=accepted[0]; data=[[r,m,k,Decimal(a)] for r,m,k,a in accepted[1:]]
    for state,lookup in [('starter',seeded),('solution',approved)]:
        write_csv(ROOT/state/'accepted.csv',ah,data)
        write_csv(ROOT/state/'department-map.csv',lookup[0],lookup[1:])
        joined,unmatched,duplicates,summary=derive(data,lookup[1:])
        outputs=[('joined.csv',ah+['Department'],joined),('unmatched.csv',ah,unmatched),('duplicate-keys.csv',['DepartmentKey','LookupRows'],duplicates),('summary-diagnostic.csv',['Month','Department','RecordCount','TotalAmount'],summary)]
        for filename,headers,rows in outputs:
            write_csv(ROOT/'expected'/state/filename,headers,rows)
        sheets=[('START HERE',[
            ['STAGE 3 — '+state.upper()+' DISCONNECTED INSPECTION SNAPSHOT'],
            ['Exact lesson19 fixture; not an accepted report; query outputs are Python-derived expected snapshots.'],
            ['No embedded M/connection. Install supplied queries manually in a disposable copy.'],
            ['Blank Department in diagnostics represents an unmatched null, not a valid classification.'],
            ['Summary diagnostic is intentionally unsafe when keys are faulty; do not publish it.'],
            ['Native query refresh, formula recalculation and operator acceptance NOT VERIFIED.']],None),
            ('Accepted',[ah]+data,'AcceptedRows'),
            ('Map',lookup,'DepartmentMap'),
            ('Joined Diagnostic',[ah+['Department']]+[[*r[:-1],r[-1] if r[-1] is not None else ''] for r in joined],None),
            ('Unmatched',[ah]+unmatched,None),
            ('Duplicate Keys',[['DepartmentKey','LookupRows']]+duplicates,None),
            ('Summary Diagnostic',[['Month','Department','RecordCount','TotalAmount']]+[[m,d if d is not None else '',n,a] for m,d,n,a in summary],None),
            ('Evidence',[['Check','Expected from source / NOT observed'],['Accepted rows',len(data)],['Accepted amount',sum(r[3] for r in data)],['Expanded joined rows',len(joined)],['Expanded amount',sum(r[3] for r in joined)],['Unmatched records',len(unmatched)],['Duplicate keys',len(duplicates)],['Safe query expected outcome','ERROR — FIX LOOKUP' if unmatched or duplicates else '4 summary rows, 1050'],['Native refresh observed','NOT EXECUTED'],['Overall readiness','NOT VERIFIED']],None)]
        workbook(sheets,ROOT/state/f'Stage3_{state.capitalize()}.xlsx')
    expected={
        'acceptedRows':5,'acceptedAmount':'1050.00',
        'starter':{'joinedRows':7,'joinedAmount':'1300.00','inflation':'250.00','unmatchedRecords':1,'duplicateKeys':1,'validatedSummary':'ERROR'},
        'solution':{'joinedRows':5,'joinedAmount':'1050.00','inflation':'0.00','unmatchedRecords':0,'duplicateKeys':0,'validatedSummaryRows':4},
        'solutionDepartmentAmounts':{'Operations':'100.00','Sales':'250.00','Support':'300.00','Finance':'400.00'},
        'nativeExecution':'NOT RUN','overallAcceptance':'NOT VERIFIED'}
    (ROOT/'expected/checks.json').write_text(json.dumps(expected,indent=2)+'\n')

if __name__=='__main__': build()

"""Build synthetic fixtures and an OOXML snapshot with Python's standard library only."""
from pathlib import Path
import csv, io, json, zipfile
from xml.sax.saxutils import escape
from collections import defaultdict
from decimal import Decimal, InvalidOperation

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent

def write_csv(path, headers, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open('w', newline='') as f:
        w = csv.writer(f, lineterminator='\n'); w.writerow(headers); w.writerows(rows)

def resource(pattern):
    return next(REPO.glob(pattern)).read_text()

def extract(text, start, end):
    return text[text.index(start):text.rindex(end)].strip() + '\n'

def fixtures():
    text = resource('modules/03/lessons/12-*/resources/01-*')
    for month in ('01', '02', '03'):
        name = f'monthly_2026-{month}.csv'
        block = text.split(name + '\n', 1)[1].split('\n\n', 1)[0]
        (ROOT/'data/baseline'/name).write_text(block.strip()+'\n')
    for lesson, patterns in {
        '05': [('01','Transactions_East_2026-09.csv','TxnDate,'),('02','Transactions_West_2026-09.csv','TxnDate,')],
        '09': [('01','Monthly_Extract_2026_01.csv','RecordID,')],
        '13': [('01','2026-09.csv','TransactionID,'),('02','2026-10.csv','TransactionID,')],
        '42': [('01','Transactions_2026-10.csv','TransactionID,')],
    }.items():
        for number,name,header in patterns:
            text=resource(f'modules/*/lessons/{lesson}-*/resources/{number}-*')
            path=ROOT/f'data/lesson-{lesson}'/name
            path.parent.mkdir(parents=True,exist_ok=True)
            path.write_text(extract(text,header,'Verified course plan date:'))
    headers = ['RecordID', 'TransactionDate', 'DepartmentCode', 'Amount']
    write_csv(ROOT/'data/fresh-period/monthly_2026-04.csv', headers,
              [['P001','2026-04-02','D10','100.00'],['P002','2026-04-10','D20','50.00'],['P003','2026-04-20','D10','-5.00']])
    write_csv(ROOT/'data/departments.csv', ['DepartmentCode','Department'], [['D10','Sales'],['D20','Operations']])
    write_csv(ROOT/'data/challenge/departments-duplicate.csv', ['DepartmentCode','Department'], [['D10','Sales'],['D20','Operations'],['D20','Operations East']])
    write_csv(ROOT/'data/challenge/monthly_2026-04.csv', headers,
              [['C001','2026-04-02','D99','100.00'],['C002','2026-04-40','D20','50.00'],['C003','2026-04-20','D10','invalid']])
    for n,name in [('02','qIngestion'),('03','qAccepted'),('04','qRejected'),('05','qFileEvidence')]:
        text = resource(f'modules/03/lessons/12-*/resources/{n}-*')
        (ROOT/f'power-query/{name}.pq').write_text(extract(text,'let\n','Verified course plan date:'))

# Minimal valid .xlsx writer: inline strings, explicit tables, formulas without invented cached results.
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def col(n):
    s=''
    while n:
        n,r=divmod(n-1,26); s=chr(65+r)+s
    return s

def workbook(sheets, output):
    files={}; overrides=[]; sheetdefs=[]; workbookrels=[]; table_id=0
    for i,(name,rows,table) in enumerate(sheets,1):
        sheetdefs.append(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>')
        workbookrels.append(f'<Relationship Id="rId{i}" Type="{REL}/worksheet" Target="worksheets/sheet{i}.xml"/>')
        overrides.append((f'/xl/worksheets/sheet{i}.xml','application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'))
        data=[]
        for r,values in enumerate(rows,1):
            cells=[]
            for c,v in enumerate(values,1):
                ref=f'{col(c)}{r}'
                if isinstance(v,(int,float,Decimal)):
                    cells.append(f'<c r="{ref}"><v>{v}</v></c>')
                elif str(v).startswith('='):
                    cells.append(f'<c r="{ref}"><f>{escape(v[1:])}</f></c>')
                else:
                    cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
            data.append(f'<row r="{r}">'+''.join(cells)+'</row>')
        parts=''
        if table:
            table_id+=1
            ref=f'A1:{col(len(rows[0]))}{len(rows)}'
            columns=''.join(f'<tableColumn id="{j}" name="{escape(h)}"/>' for j,h in enumerate(rows[0],1))
            files[f'xl/tables/table{table_id}.xml']=f'<table xmlns="{NS}" id="{table_id}" name="{table}" displayName="{table}" ref="{ref}" totalsRowShown="0"><autoFilter ref="{ref}"/><tableColumns count="{len(rows[0])}">{columns}</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>'
            files[f'xl/worksheets/_rels/sheet{i}.xml.rels']=f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/table" Target="../tables/table{table_id}.xml"/></Relationships>'
            overrides.append((f'/xl/tables/table{table_id}.xml','application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'))
            parts='<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
        files[f'xl/worksheets/sheet{i}.xml']=f'<worksheet xmlns="{NS}" xmlns:r="{REL}"><sheetData>{"".join(data)}</sheetData>{parts}</worksheet>'
    files['xl/workbook.xml']=f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets>{"".join(sheetdefs)}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
    files['xl/_rels/workbook.xml.rels']='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(workbookrels)+'</Relationships>'
    files['_rels/.rels']=f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    overrides.append(('/xl/workbook.xml','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'))
    files['[Content_Types].xml']='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+''.join(f'<Override PartName="{p}" ContentType="{t}"/>' for p,t in overrides)+'</Types>'
    with zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as z:
        for name,content in sorted(files.items()):
            info=zipfile.ZipInfo(name,(2026,12,7,0,0,0)); info.compress_type=zipfile.ZIP_DEFLATED
            z.writestr(info,content.encode())

def build():
    fixtures()
    accepted=[]; rejected=[]; groups=defaultdict(lambda:[0,Decimal('0')]); evidence=[]
    for path in sorted((ROOT/'data/baseline').glob('*.csv')):
        with path.open(newline='') as f:
            rows=list(csv.DictReader(f))
        count=0; total=Decimal('0')
        for n,row in enumerate(rows,2):
            try: amount=Decimal(row['Amount'])
            except InvalidOperation:
                rejected.append([path.name,n,row['RecordID'],row['TransactionDate'],row['DepartmentCode'],row['Amount'],'Invalid amount']); continue
            accepted.append([path.name,n,row['RecordID'],row['TransactionDate'],row['DepartmentCode'],amount])
            department={'D10':'Sales','D20':'Operations'}[row['DepartmentCode']]
            key=(row['TransactionDate'][:7],department)
            groups[key][0]+=1; groups[key][1]+=amount; count+=1; total+=amount
        evidence.append([path.name,len(rows),count,len(rows)-count,total])
    summary=[[p,d,n,a] for (p,d),(n,a) in sorted(groups.items())]
    write_csv(ROOT/'expected/summary-baseline.csv',['Period','Department','RecordCount','Amount'],summary)
    expected={'sourceRows':6,'acceptedRows':5,'rejectedRows':1,'acceptedAmount':'230.50','freshPeriod':{'period':'2026-04','sourceRows':3,'acceptedAmount':'145.00','Sales':'95.00','Operations':'50.00'}}
    (ROOT/'expected/checks.json').write_text(json.dumps(expected,indent=2)+'\n')
    sheets=[('START HERE', [['OFFLINE PRACTICE SNAPSHOT — NOT AN ACCEPTED REPORT'],['No embedded Power Query connection; install .pq queries manually.'],['Baseline January-March: 6 source, 5 accepted, 1 rejected, accepted 230.50.'],['Fresh April extension: 3 accepted, 145.00. Do not mix challenge files.'],['Audit formula cells have no cached values; recalculate in Excel.'],['No refresh, Office Script, tenant or operator acceptance was executed.']],None),
        ('Departments',[['DepartmentCode','Department'],['D10','Sales'],['D20','Operations']],'tblDepartments'),
        ('Accepted',[['SourceFile','SourceRow','RecordID','TransactionDate','DepartmentCode','Amount']]+accepted,'tblAccepted'),
        ('Rejected',[['SourceFile','SourceRow','RecordID','RawDate','DepartmentCode','RawAmount','RejectReason']]+rejected,'tblRejected'),
        ('FileEvidence',[['SourceFile','SourceRows','AcceptedRows','RejectedRows','AcceptedAmount']]+evidence,'tblFileEvidence'),
        ('Summary',[['Period','Department','RecordCount','Amount']]+summary,'tblDeptMonthly'),
        ('Audit',[['Check','Formula (recalculate in Excel)','Expected'],['Source rows','=SUM(tblFileEvidence[SourceRows])',6],['Accepted rows','=COUNTA(tblAccepted[RecordID])',5],['Rejected rows','=COUNTA(tblRejected[RejectReason])',1],['Count difference','=B2-B3-B4',0],['Accepted amount','=SUM(tblAccepted[Amount])',Decimal('230.50')],['Summary amount','=SUM(tblDeptMonthly[Amount])',Decimal('230.50')],['Amount difference','=ROUND(B6-B7,2)',0]],None),
        ('Run Log',[['Period','Operator','Refresh observed','Audit observed','Decision'],['2026-03','','NOT EXECUTED','NOT EXECUTED','HOLD — unresolved rejected F002']], 'tblRunLog')]
    workbook(sheets,ROOT/'workbooks/Monthly_Report_TEST.xlsx')

if __name__=='__main__': build()

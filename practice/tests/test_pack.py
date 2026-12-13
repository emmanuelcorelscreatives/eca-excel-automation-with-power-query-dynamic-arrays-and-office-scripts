"""Independent expected-value checks; not an M or spreadsheet calculation engine."""
import csv, datetime, io, re, unittest, zipfile
from decimal import Decimal, InvalidOperation
from collections import Counter, defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET
import posixpath

ROOT=Path(__file__).resolve().parents[1]
NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
D=Decimal

def rows(file):
    return list(csv.DictReader(io.StringIO(file.read_text(), newline='')))

def split(files):
    accepted=[]; rejected=[]
    for f in files:
        for rownum,r in enumerate(rows(f),2):
            amt=None; date=None; reasons=[]
            try: date=datetime.date.fromisoformat(r['TransactionDate'])
            except ValueError: reasons.append('Invalid date')
            try: amt=D(r['Amount'])
            except InvalidOperation: reasons.append('Invalid amount')
            record=(f.name,rownum,r['RecordID'],date,r['DepartmentCode'],amt)
            if reasons: rejected.append((record, reasons))
            else: accepted.append(record)
    return accepted,rejected

def groups(accepted, source):
    counts=Counter(r['DepartmentCode'] for r in source)
    if any(n != 1 or not key for key,n in counts.items()): raise ValueError('duplicate or blank lookup key')
    lookup={r['DepartmentCode']:r['Department'] for r in source}
    result=defaultdict(lambda:[0,D(0)])
    for _,_,_,date,key,amt in accepted:
        if key not in lookup: raise ValueError('unmatched department code')
        k=(date.isoformat()[:7],lookup[key]); result[k][0]+=1; result[k][1]+=amt
    return dict(result)

class Pack(unittest.TestCase):
    def test_baseline_and_source_floor(self):
        files=sorted((ROOT/'data/baseline').glob('*.csv'))
        expected=[(2,0,D('125.50')),(1,1,D('40.00')),(2,0,D('65.00'))]
        for path,value in zip(files,expected,strict=True):
            a,r=split([path]); self.assertEqual((len(a),len(r),sum(x[-1] for x in a)),value)
            self.assertEqual(len(rows(path)),len(a)+len(r))
        a,r=split(files)
        self.assertEqual([(v[0][1],v[0][2],v[1]) for v in r],[(3,'F002',['Invalid amount'])])
        self.assertEqual(sum(x[-1] for x in a),D('230.50'))
        summary=groups(a,rows(ROOT/'data/departments.csv'))
        self.assertEqual(summary,{('2026-01','Sales'):[1,D(100)],('2026-01','Operations'):[1,D('25.50')],('2026-02','Sales'):[1,D(40)],('2026-03','Sales'):[1,D(75)],('2026-03','Operations'):[1,D(-10)]})
        self.assertEqual(summary,{(r['Period'],r['Department']):[int(r['RecordCount']),D(r['Amount'])] for r in rows(ROOT/'expected/summary-baseline.csv')})

    def test_fresh_no_formula_rewrite(self):
        a,r=split((ROOT/'data/fresh-period').glob('*.csv'))
        self.assertEqual((len(a),len(r),sum(x[-1] for x in a)),(3,0,D(145)))
        self.assertEqual(groups(a,rows(ROOT/'data/departments.csv')),{('2026-04','Sales'):[2,D(95)],('2026-04','Operations'):[1,D(50)]})

    def test_challenge_is_hold_even_when_counts_balance(self):
        a,r=split((ROOT/'data/challenge').glob('monthly_*.csv'))
        self.assertEqual((len(a),len(r),sum(x[-1] for x in a)),(1,2,D(100)))
        self.assertEqual([(v[0][2],v[1],v[0][-1]) for v in r],[('C002',['Invalid date'],D(50)),('C003',['Invalid amount'],None)])
        with self.assertRaisesRegex(ValueError,'duplicate'): groups(a,rows(ROOT/'data/challenge/departments-duplicate.csv'))
        with self.assertRaisesRegex(ValueError,'unmatched'): groups(a,rows(ROOT/'data/departments.csv'))

    def test_legacy_data_preserves_distinct_contracts(self):
        east=rows(ROOT/'data/lesson-05/Transactions_East_2026-09.csv'); west=rows(ROOT/'data/lesson-05/Transactions_West_2026-09.csv')
        self.assertEqual((len(east),len(west),sum(D(r['Amount_USD']) for r in east+west)),(4,3,D('670.75')))
        locale=rows(ROOT/'data/lesson-09/Monthly_Extract_2026_01.csv'); self.assertEqual(locale[2]['Description'],'Office\n supplies')
        self.assertEqual(locale[0]['RecordID'],'000184'); self.assertEqual(sum(D(r['Amount'].replace('.','').replace(',','.')) for r in locale),D('4568.25'))
        sep,october=[rows(ROOT/f'data/lesson-13/2026-{m}.csv') for m in ('09','10')]
        self.assertEqual(sum(D(r['Amount']) for r in sep+october),D(450)); self.assertEqual(october[1]['Date'],'2026-10-40')
        bad=rows(ROOT/'data/lesson-42/Transactions_2026-10.csv')
        self.assertEqual((bad[1]['TransactionDate'],sum(D(r['Amount']) for r in bad)),('not-a-date',D(253)))

    def test_package_relationships_tables_and_formula_mapping(self):
        with zipfile.ZipFile(ROOT/'workbooks/Monthly_Report_TEST.xlsx') as z:
            self.assertIsNone(z.testzip()); parts={k:ET.fromstring(z.read(k)) for k in z.namelist()}
        for part,root in parts.items():
            if not part.endswith('.rels'): continue
            base='' if part=='_rels/.rels' else part.rsplit('/_rels/',1)[0]
            for rel in root:
                self.assertNotEqual(rel.get('TargetMode'), 'External')
                target=posixpath.normpath(posixpath.join(base,rel.get('Target')))
                self.assertIn(target,parts, (part,target))
        expected={'tblDepartments':'A1:B3','tblAccepted':'A1:F6','tblRejected':'A1:G2','tblFileEvidence':'A1:E4','tblDeptMonthly':'A1:D6','tblRunLog':'A1:E2'}
        self.assertEqual({e.get('name'):e.get('ref') for k,e in parts.items() if k.startswith('xl/tables/')},expected)
        self.assertFalse(any('connections' in k or 'externalLink' in k for k in parts))
        audit=parts['xl/worksheets/sheet7.xml']; cells={c.get('r'):c for c in audit.findall('.//s:c',NS)}
        formulas={k:c.findtext('s:f',None,NS) for k,c in cells.items() if c.find('s:f',NS) is not None}
        self.assertEqual(formulas,{'B2':'SUM(tblFileEvidence[SourceRows])','B3':'COUNTA(tblAccepted[RecordID])','B4':'COUNTA(tblRejected[RejectReason])','B5':'B2-B3-B4','B6':'SUM(tblAccepted[Amount])','B7':'SUM(tblDeptMonthly[Amount])','B8':'ROUND(B6-B7,2)'})
        self.assertTrue(all(cells[k].find('s:v',NS) is None for k in formulas))
        summary=parts['xl/worksheets/sheet6.xml'].findall('.//s:row',NS)[1:]
        total=sum(D(r.findall('s:c',NS)[-1].findtext('s:v',None,NS)) for r in summary)
        self.assertEqual(total,D('230.50'))
        self.assertTrue(all(re.fullmatch(r'2026-0[1-3]',r[0].findtext('s:is/s:t',None,NS)) for r in summary))

    def test_queries_match_load_contract(self):
        for path in (ROOT/'power-query').glob('*.pq'):
            self.assertTrue(path.read_text().startswith('let\n'),path)
            self.assertNotIn('Verified course plan date:',path.read_text())
        q=(ROOT/'power-query/qDeptMonthly.pq').read_text()
        for token in ['tblDepartments','qAccepted','JoinKind.LeftOuter','BadKeys','Unmatched','Table.Group','yyyy-MM','RecordCount','List.Sum([Amount])']:
            self.assertIn(token,q)

if __name__=='__main__': unittest.main(verbosity=2)

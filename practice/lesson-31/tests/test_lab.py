"""Source arithmetic and OOXML inspection; deliberately no Excel formula evaluator."""
from pathlib import Path
from decimal import Decimal
from collections import Counter
import csv, io, json, unittest, zipfile, posixpath
import xml.etree.ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def read(path): return list(csv.DictReader(io.StringIO(path.read_text())))

def classify(records, lookup):
    counts=Counter(r['DepartmentCode'] for r in lookup)
    names={r['DepartmentCode']:r['ExpectedClassification'] for r in lookup}
    states=[]
    for row in records:
        key=row['DepartmentCode']
        if counts[key]!=1: states.append('KEY ERROR')
        else: states.append('OK' if row['Classification']==names[key] else 'MISMATCH')
    return states

class Lab(unittest.TestCase):
    def test_expected_arithmetic_and_single_cell_fix(self):
        starter=read(ROOT/'starter/2026-04.csv'); solution=read(ROOT/'solution/2026-04.csv')
        expected=json.loads((ROOT/'expected.json').read_text())
        diffs=[(i,k,a[k],b[k]) for i,(a,b) in enumerate(zip(starter,solution,strict=True)) for k in a if a[k]!=b[k]]
        self.assertEqual(diffs,[(0,'Classification','Operating','Capital')])
        for state,records in [('starter',starter),('solution',solution)]:
            self.assertEqual(len(records),expected['acceptedRows'])
            self.assertEqual(sum(Decimal(r['Amount']) for r in records),Decimal(expected['acceptedAmount']))
            self.assertEqual({r['Period'] for r in records},{expected['period']})
            lookup=read(ROOT/state/'approved-map.csv')
            states=classify(records,lookup)
            self.assertEqual(states.count('MISMATCH'),expected[state]['classificationMismatches'])
            self.assertEqual(states.count('KEY ERROR'),0)
            self.assertEqual(expected[state]['overallDecision'],'HOLD')
        self.assertEqual(classify(starter,read(ROOT/'starter/approved-map.csv')),['MISMATCH','OK'])
        self.assertEqual(classify(solution,read(ROOT/'solution/approved-map.csv')),['OK','OK'])

    def test_lookup_integrity_and_exact_matching(self):
        records=read(ROOT/'solution/2026-04.csv'); lookup=read(ROOT/'solution/approved-map.csv')
        self.assertEqual(classify(records,lookup+[lookup[0]]),['KEY ERROR','OK'])
        self.assertEqual(classify(records,[lookup[1]]),['KEY ERROR','OK'])
        for spelling in ['capital',' Capital','Capital ']:
            changed=[dict(r) for r in records]; changed[0]['Classification']=spelling
            self.assertEqual(classify(changed,lookup),['MISMATCH','OK'])

    def test_workbooks_have_actual_inputs_and_uncached_formulas(self):
        for state in ('starter','solution'):
            with zipfile.ZipFile(ROOT/state/f'Audit_{state.capitalize()}_2026-04.xlsx') as z:
                self.assertIsNone(z.testzip()); parts={n:ET.fromstring(z.read(n)) for n in z.namelist()}
            for name,root in parts.items():
                if name.endswith('.rels'):
                    base='' if name=='_rels/.rels' else name.rsplit('/_rels/',1)[0]
                    for rel in root:
                        self.assertNotEqual(rel.get('TargetMode'),'External')
                        self.assertIn(posixpath.normpath(posixpath.join(base,rel.get('Target'))),parts)
            tables={e.get('name'):e.get('ref') for n,e in parts.items() if n.startswith('xl/tables/')}
            self.assertEqual(tables,{'ApprovedMap':'A1:B3','AcceptedRows':'A1:H3'})
            def cells(sheet): return {c.get('r'):c for c in parts[f'xl/worksheets/sheet{sheet}.xml'].findall('.//s:c',NS)}
            def value(c): return c.findtext('s:is/s:t',c.findtext('s:v',None,NS),NS)
            data=cells(3)
            records=read(ROOT/state/'2026-04.csv')
            for i,r in enumerate(records,2):
                self.assertEqual([value(data[f'{col}{i}']) for col in 'ABCDE'],[r[k] for k in r])
                for col in 'FGH': self.assertIsNotNone(data[f'{col}{i}'].find('s:f',NS))
                self.assertEqual(data[f'F{i}'].findtext('s:f',None,NS),f'COUNTIF(ApprovedMap[DepartmentCode],C{i})')
                self.assertEqual(data[f'G{i}'].findtext('s:f',None,NS),f'IF(F{i}=1,INDEX(ApprovedMap[ExpectedClassification],MATCH(C{i},ApprovedMap[DepartmentCode],0)),"UNRESOLVED")')
                self.assertEqual(data[f'H{i}'].findtext('s:f',None,NS),f'IF(F{i}<>1,"KEY ERROR",IF(EXACT(D{i},G{i}),"OK","MISMATCH"))')
            audit=cells(4)
            self.assertEqual(value(audit['B11']),'NOT VERIFIED')
            self.assertEqual(audit['B8'].findtext('s:f',None,NS),'COUNTIF(AcceptedRows[ClassificationCheck],"MISMATCH")')
            self.assertEqual(audit['B9'].findtext('s:f',None,NS),'COUNTIF(AcceptedRows[ClassificationCheck],"KEY ERROR")')
            self.assertEqual(audit['B10'].findtext('s:f',None,NS),'IF(AND(B4=0,B7=0,B8=0,B9=0),"PASS","FAIL")')
            self.assertEqual(audit['B12'].findtext('s:f',None,NS),'IF(AND(B10="PASS",B11="PASS"),"PASS","HOLD")')
            for root in parts.values():
                for cell in root.findall('.//s:c',NS):
                    if cell.find('s:f',NS) is not None: self.assertIsNone(cell.find('s:v',NS),'No invented calculated result')
            self.assertFalse(any('connection' in n.lower() or 'vba' in n.lower() for n in parts))

if __name__=='__main__': unittest.main(verbosity=2)

"""Static/native-target file checks; not an Excel formula evaluator."""
from pathlib import Path
import csv,io,json,unittest,zipfile
import xml.etree.ElementTree as ET
ROOT=Path(__file__).resolve().parents[1]; REPO=ROOT.parents[1]
NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def read(path): return list(csv.DictReader(io.StringIO(path.read_text())))
class Lab(unittest.TestCase):
    def test_formulas_preserve_original_anchors(self):
        text=next(REPO.glob('modules/05/lessons/24-*/resources/01-*')).read_text()
        for a in ['A6','G6','H6','I6','J6']:
            self.assertEqual((ROOT/f'lesson24/formulas/ReportView-{a}.txt').read_text().strip(),text.split(a+':\n',1)[1].split('\n',1)[0])
        t=next(REPO.glob('modules/05/lessons/25-*/resources/01-*')).read_text()
        self.assertEqual((ROOT/'lesson25/formulas/View-H5.txt').read_text().strip(),t.split('Enter this formula only in H5:\n',1)[1].split('\n',1)[0])
        guard=(ROOT/'lesson24/formulas/ReportView-L2.txt').read_text()
        for token in ['COUNTIFS','Duplicate summary key','MAX(', 'tblDeptMonth[Period]','tblDeptMonth[DeptKey]']: self.assertIn(token,guard)
    def test_independent_arithmetic_growth_and_order(self):
        expected=json.loads((ROOT/'expected.json').read_text())
        for state in ['starter','solution']:
            s=read(ROOT/f'lesson24/{state}/summary.csv'); e=read(ROOT/f'lesson24/{state}/exceptions.csv')
            perf=sorted([[r['DeptKey'],int(r['Actual']),int(r['Target']),int(r['Actual'])-int(r['Target'])] for r in s if r['Period']=='M2026-10'])
            key='initialOct' if state=='starter' else 'grownOct'
            self.assertEqual(perf,expected['lesson24'][key]['performance'])
            self.assertEqual(sorted(r['RecordID'] for r in e if r['Period']=='M2026-10'),expected['lesson24'][key]['exceptionRecords'])
            self.assertEqual([(r['DeptKey'],int(r['Actual'])-int(r['Target'])) for r in s if r['Period']=='M2026-09'],[('D10',-5)])
            self.assertFalse([r for r in s+e if r['Period']=='M2026-12'])
            t=read(ROOT/f'lesson25/{state}/stage.csv'); chosen=sorted([r for r in t if r['Period']=='2026-10' and r['Result']=='Exception'],key=lambda r:r['Department'])
            k='initial' if state=='starter' else 'grown'
            self.assertEqual([r['Department'] for r in chosen],expected['lesson25'][k+'Order'])
            self.assertEqual(sum(int(r['Amount']) for r in chosen),expected['lesson25'][k+'Amount'])
        grown=expected['lesson24']['grownOct']
        self.assertEqual((sum(r[1] for r in grown['performance']),sum(r[2] for r in grown['performance']),sum(r[3] for r in grown['performance'])),(315,305,10))
        self.assertEqual(read(ROOT/'lesson24/solution/summary.csv')[:-1],read(ROOT/'lesson24/starter/summary.csv'))
        self.assertEqual(read(ROOT/'lesson24/solution/exceptions.csv')[:-1],read(ROOT/'lesson24/starter/exceptions.csv'))
        self.assertEqual(read(ROOT/'lesson25/solution/stage.csv')[:-1],read(ROOT/'lesson25/starter/stage.csv'))
    def test_native_inputs_tables_and_blank_spill_anchors(self):
        for lesson,filename in [(24,'MonthlyView_Input.xlsx'),(25,'Challenge_Input.xlsx')]:
            for state in ['starter','solution']:
                with zipfile.ZipFile(ROOT/f'lesson{lesson}/{state}/{filename}') as z:
                    self.assertIsNone(z.testzip()); parts={n:ET.fromstring(z.read(n)) for n in z.namelist()}
                self.assertFalse(any('connections' in n or 'externalLink' in n for n in parts))
                tables={e.get('name'):e.get('ref') for n,e in parts.items() if n.startswith('xl/tables/')}
                if lesson==24:
                    self.assertEqual(tables,{'tblDeptMonth':'A1:D5' if state=='starter' else 'A1:D6','tblExceptions':'A1:D4' if state=='starter' else 'A1:D5'})
                    specs=[(1,'summary.csv'),(2,'exceptions.csv')]; view=3; anchors=['A6','G6','H6','I6','J6','L2']
                else:
                    self.assertEqual(tables,{'tblStage':'A1:D5' if state=='starter' else 'A1:D6'})
                    specs=[(1,'stage.csv')];view=2;anchors=['H5','I7']
                for i,name in specs:
                    sheet=parts[f'xl/worksheets/sheet{i}.xml']
                    actual=[[c.findtext('s:v',c.findtext('s:is/s:t','',NS),NS) for c in row] for row in sheet.findall('.//s:row',NS)]
                    source=list(csv.reader(io.StringIO((ROOT/f'lesson{lesson}/{state}/{name}').read_text())))
                    self.assertEqual(actual,source)
                    for row in sheet.findall('.//s:row',NS)[1:]:
                        for col in ([2,3] if lesson==24 and name=='summary.csv' else [3] if lesson==25 else []):
                            self.assertIsNotNone(row[col].find('s:v',NS))
                cells={c.get('r') for c in parts[f'xl/worksheets/sheet{view}.xml'].findall('.//s:c',NS)}
                self.assertFalse(cells.intersection(anchors),'anchors must remain empty until native paste')
                self.assertFalse(any(e.findall('.//s:f',NS) for e in parts.values()),'no fake native formula encoding')
if __name__=='__main__':unittest.main(verbosity=2)

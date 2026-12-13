"""Bounded offline fixture/readback checks, not a Power Query interpreter."""
import collections, csv, io, json, posixpath, re, unittest, zipfile
from decimal import Decimal
from pathlib import Path
import xml.etree.ElementTree as ET

ROOT=Path(__file__).resolve().parents[1]
NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}

def rows(path): return list(csv.reader(io.StringIO(path.read_text())))


class Stage3(unittest.TestCase):
    def test_original_fixture_and_approved_edit(self):
        source=next(ROOT.parents[1].glob('modules/04/lessons/19-*/resources/01-*')).read_text()
        for state,start,end in [('starter','Seeded DepartmentMap','Approved DepartmentMap after investigation'),('solution','Approved DepartmentMap after investigation','Query checks:')]:
            found=source.split(start+'\n',1)[1].split('\n\n'+end,1)[0]
            self.assertEqual(rows(ROOT/state/'department-map.csv'),list(csv.reader(io.StringIO(found),delimiter='\t')))
        accepted=source.split('AcceptedRows\n',1)[1].split('\n\nSeeded DepartmentMap',1)[0]
        self.assertEqual(rows(ROOT/'starter/accepted.csv'),list(csv.reader(io.StringIO(accepted),delimiter='\t')))
        self.assertEqual((ROOT/'starter/accepted.csv').read_bytes(),(ROOT/'solution/accepted.csv').read_bytes())
        bad=set(map(tuple,rows(ROOT/'starter/department-map.csv')[1:])); good=set(map(tuple,rows(ROOT/'solution/department-map.csv')[1:]))
        self.assertEqual(bad-good,{('D20','Sales Legacy')}); self.assertEqual(good-bad,{('D40','Finance')})

    def test_independent_join_exception_and_grain_arithmetic(self):
        checks=json.loads((ROOT/'expected/checks.json').read_text())
        for state in ('starter','solution'):
            output=ROOT/'expected'/state
            a=rows(ROOT/state/'accepted.csv')[1:]; lookup=rows(ROOT/state/'department-map.csv')[1:]
            self.assertEqual(len(a),5); self.assertEqual(sum(Decimal(r[3]) for r in a),1050)
            matches=[r+[name] for r in a for k,name in lookup if k==r[2]]
            unjoined=[r for r in a if r[2] not in {k for k,_ in lookup}]
            outer=matches+[r+[''] for r in unjoined]
            counts=collections.Counter(k for k,_ in lookup)
            dup=[[k,str(n)] for k,n in counts.items() if n>1]
            self.assertCountEqual(rows(output/'joined.csv')[1:],outer)
            self.assertCountEqual(rows(output/'unmatched.csv')[1:],unjoined)
            self.assertCountEqual(rows(output/'duplicate-keys.csv')[1:],dup)
            groups={(r[1],r[4]) for r in outer}
            group_rows=[]
            for month,department in groups:
                amounts=[Decimal(r[3]) for r in outer if (r[1],r[4])==(month,department)]
                group_rows.append((month,department,len(amounts),sum(amounts)))
            actual=[(m,d,int(n),Decimal(x)) for m,d,n,x in rows(output/'summary-diagnostic.csv')[1:]]
            self.assertCountEqual(actual,group_rows)
            total=sum(Decimal(r[3]) for r in outer)
            self.assertEqual((len(outer),total),(7,1300) if state=='starter' else (5,1050))
            self.assertEqual((len(unjoined),len(dup)),(1,1) if state=='starter' else (0,0))
            self.assertEqual(checks[state]['joinedRows'],len(outer))
            self.assertEqual(Decimal(checks[state]['joinedAmount']),total)
            self.assertEqual(Decimal(checks[state]['inflation']),total-1050)
            if state=='starter':
                self.assertEqual(unjoined,[['R004','2026-10','D40','400']]); self.assertEqual(dup,[['D20','2']])
                self.assertEqual((len(matches),sum(Decimal(r[3]) for r in matches)),(6,900))
                self.assertEqual(checks[state]['validatedSummary'],'ERROR')
            else:
                self.assertEqual({d:(n,x) for _,d,n,x in actual},{'Finance':(1,400),'Operations':(1,100),'Sales':(2,250),'Support':(1,300)})
                self.assertEqual(checks[state]['validatedSummaryRows'],len(actual))
        self.assertEqual(checks['nativeExecution'],'NOT RUN')

    def test_workbooks_match_cached_csvs_and_have_no_connections(self):
        for state in ('starter','solution'):
            with zipfile.ZipFile(ROOT/state/f'Stage3_{state.capitalize()}.xlsx') as z:
                self.assertIsNone(z.testzip()); parts={name:ET.fromstring(z.read(name)) for name in z.namelist()}
            for name,root in parts.items():
                self.assertNotRegex(name.lower(),'connection|externallink|vbaproject')
                if name.endswith('.rels'):
                    base='' if name=='_rels/.rels' else name.rsplit('/_rels/',1)[0]
                    for rel in root:
                        self.assertNotEqual(rel.get('TargetMode'),'External')
                        self.assertIn(posixpath.normpath(posixpath.join(base,rel.get('Target'))),parts)
            self.assertEqual({e.get('name'):e.get('ref') for n,e in parts.items() if n.startswith('xl/tables/')},{'AcceptedRows':'A1:D6','DepartmentMap':'A1:B5'})
            sources=[f'{state}/accepted.csv',f'{state}/department-map.csv']+[f'expected/{state}/{p}.csv' for p in ('joined','unmatched','duplicate-keys','summary-diagnostic')]
            for i,path in enumerate(sources,2):
                sheet=parts[f'xl/worksheets/sheet{i}.xml']
                cells=[[c.findtext('s:v',c.findtext('s:is/s:t','',NS),NS) for c in r] for r in sheet.findall('.//s:row',NS)]
                self.assertEqual(cells,rows(ROOT/path))
                if i==2:
                    self.assertTrue(all(r[3].find('s:v',NS) is not None for r in sheet.findall('.//s:row',NS)[1:]))
            self.assertFalse(any(root.findall('.//s:f',NS) for root in parts.values()))

    def test_static_m_reference_edges_and_guards(self):
        expected={'qAccepted':set(),'qDepartmentMap':set(),'qDuplicateKeys':{'qDepartmentMap'},'qUnmatchedKeys':{'qAccepted','qDepartmentMap'},'qJoinedDiagnostic':{'qAccepted','qDepartmentMap'},'qSummaryDiagnostic':{'qJoinedDiagnostic'},'qValidatedSummary':{'qDuplicateKeys','qUnmatchedKeys','qSummaryDiagnostic'}}
        actual={p.stem:p.read_text() for p in (ROOT/'power-query').glob('*.pq')}
        self.assertEqual(set(expected),set(actual))
        for k,text in actual.items():
            self.assertEqual(set(re.findall(r'\bq[A-Z]\w*\b',text)),expected[k]); self.assertTrue(text.startswith('let\n'))
            self.assertNotRegex(text,r'Folder\.|Web\.|File\.|OData\.')
        self.assertIn('JoinKind.LeftAnti',actual['qUnmatchedKeys'])
        self.assertIn('JoinKind.LeftOuter',actual['qJoinedDiagnostic'])
        self.assertIn('Table.ExpandTableColumn',actual['qJoinedDiagnostic'])
        self.assertIn('{"Month", "Department"}',actual['qSummaryDiagnostic'])
        self.assertIn('if not Table.IsEmpty(qDuplicateKeys) or not Table.IsEmpty(qUnmatchedKeys)',actual['qValidatedSummary'])
        self.assertIn('else qSummaryDiagnostic',actual['qValidatedSummary'])

if __name__=='__main__': unittest.main(verbosity=2)

"""Regression and workload checks; no network or private business data."""
import unittest
from time import perf_counter
from catalog import SearchIndex, search, from_zip, MAX_TOTAL_BYTES, is_simulated_workbook, auto_choice
from large_catalog import large_entries, large_groups, large_part_zip, root_folder
from demo_catalog import demo_workbook
from scale_benchmark import run_scale_benchmark, scale_metrics, CASES
from ttn import inspect_template


class TestScale(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.entries=large_entries()
        cls.index=SearchIndex(cls.entries)

    def test_structure(self):
        groups=large_groups()
        self.assertEqual(len(groups),250)
        self.assertEqual(len(self.entries),10000)
        self.assertEqual(len({e.path.casefold() for e in self.entries}),10000)
        self.assertTrue(all(len(es)==40 for es in groups.values()))
        self.assertTrue(all('учебн' not in e.path.casefold() for e in self.entries))
        self.assertTrue(all(e.data is None and e.demo_recipe for e in self.entries))
        self.assertIn('АО Астон (Глубокий)',groups)
        self.assertIn('АЗТ (НЗТ, Новороссийск)',groups)

    def test_sample_workbooks(self):
        files=large_groups()['АО Астон (Волгодонск)']
        for e in files[:2]:
            data=demo_workbook(e)
            self.assertTrue(is_simulated_workbook(data))
            template=inspect_template(e.name,data)
            self.assertTrue(template.fields)

    def test_real_generated_zip(self):
        raw=large_part_zip(1)
        self.assertLess(len(raw),MAX_TOTAL_BYTES)
        entries,issues=from_zip(raw)
        self.assertEqual(len(entries),1000)
        self.assertEqual(len({root_folder(e) for e in entries}),25)
        self.assertFalse(issues)
        self.assertTrue(all(e.simulation_marked and not e.demo_recipe for e in entries))
        self.assertTrue(is_simulated_workbook(entries[-1].read_data()))
        self.assertTrue(inspect_template(entries[-1].name,entries[-1].read_data()).fields)
        print(f'ZIP part: {len(raw)/1024**2:.2f} MiB; {len(entries)} actual Excel')

    def test_benchmark(self):
        rows,_=run_scale_benchmark(self.entries,self.index)
        m=scale_metrics(rows)
        self.assertEqual(len(CASES),100)
        self.assertEqual(m['unsafe'],0)
        self.assertEqual(m['safe'],30)
        self.assertGreaterEqual(m['positive_correct'],64)
        self.assertGreaterEqual(m['top1'],67)
        print('Scale test:',m)

    def test_index_preserves_ranking(self):
        queries=('Астон Волгодонск провоз','Агроэко декл СВС','РКХП','НУФ Миллерово Ковалев','Астн Волгодонск провоз','АгроТема Азаов декл СВС','Миллерово ПРОВОЗ','АЗТ Новороссийск','Амилко провоз','декл СВС','Архив','Неизвестный терминал')
        original=self.index.candidates
        try:
            for q in queries:
                with self.subTest(q=q):
                    self.index.candidates=original
                    fast=search(self.entries,q,index=self.index)
                    self.index.candidates=lambda *_:iter(self.index.records)
                    scan=search(self.entries,q,index=self.index)
                    self.assertEqual(fast,scan)
        finally:
            self.index.candidates=original

if __name__=='__main__':
    unittest.main()

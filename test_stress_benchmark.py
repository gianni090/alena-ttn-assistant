import unittest
from collections import Counter
from stress_benchmark import build_cases,dataset_id,run_stress_benchmark,metrics
from catalog import auto_choice,search,Entry

class StressTest(unittest.TestCase):
    def test_dataset_frozen_and_split(self):
        cases=build_cases()
        self.assertEqual(len(cases),3000)
        self.assertEqual(dataset_id(cases),'cda03fd6af76a7dc')
        self.assertEqual(Counter(c.split for c in cases),{'Разработка':1968,'Контроль':1032})
        self.assertEqual(set(Counter(c.category for c in cases).values()),{250})
        self.assertFalse({c.anchor for c in cases if c.split=='Разработка'} & {c.anchor for c in cases if c.split=='Контроль'})

    def test_control_no_unsafe_autoselection(self):
        rows,_,_=run_stress_benchmark(split='Контроль')
        m=metrics(rows)
        self.assertEqual(m['total'],1032)
        self.assertEqual(m['unsafe'],0)
        self.assertEqual(m['safe'],430)
        self.assertGreaterEqual(m['top1'],598)

    def test_real_route_guards(self):
        entries=[Entry('Общие ТТН/Астон Волгодонск/ПРОВОЗ.xlsx',b'x'),
                 Entry('Общие ТТН/Астон Глубокий/ПРОВОЗ.xlsx',b'y')]
        cases=[('Не на Астон Глубокий, а на Астон Волгодонск, ПРОВОЗ',True),
               ('Вместо Астон Глубокий — на Астон Волгодонск, ПРОВОЗ',True),
               ('Астон Волгодонск ПРОВОЗ от ООО Новый',True),
               ('Астон Волгодонск ПРОВОЗ от ООО Новый на Деметра',False),
               ('Астон Волгодонск ПРОВОЗ или Астон Глубокий',False),
               ('Астон Волгодонск ПРОВОЗ декл СВС от ООО Новый',False),
               ('Не на Астон Волгодонск',False)]
        for q,valid in cases:
            with self.subTest(q=q):
                c,_=auto_choice(search(entries,q),q)
                self.assertEqual(c is not None,valid)
                if valid:
                    self.assertIn('Волгодонск',c.entry.path)

if __name__=='__main__': unittest.main()

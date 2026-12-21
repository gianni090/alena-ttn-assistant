"""Regression and adversarial search tests across different catalog shapes."""
import unittest
from time import perf_counter
from catalog import Entry, SearchIndex, search, auto_choice, interpret
from search_benchmark import run_search_benchmark, metrics

class SearchQuality(unittest.TestCase):
    def setUp(self):
        names=[
            'Деметра Трейдинг/Общие/ТТН ПРОВОЗ.xlsx',
            'Деметра Трейдинг/РКХП/ТТН 01 ПРОВОЗ.xls',
            'Деметра Трейдинг/РКХП/ТТН 02 ПРОВОЗ.xlsx',
            'Деметра Трейдинг/РКХП/Архив/ТТН 09 ПРОВОЗ.xls',
            'НУФ Миллерово/Сидоров А.В. (декл СВС).xls',
            'НУФ Миллерово/Сидоров А.В. ПРОВОЗ.xls',
            'НУФ Миллерово/Сидоренко А.В. ПРОВОЗ.xls',
            'Староминская/Терминал Север/ТТН ПРОВОЗ.xls',
            'Староминская/Терминал Север/ТТН декл СВС.xls',
            'Терминал Северный/ТТН ПРОВОЗ.xlsx',
            'Элеватор Берёзовый/ТТН ПРОВОЗ.xlsx',
            'Элеватор Берёзовая/ТТН ПРОВОЗ.xlsx',
            'Контрагент 55/ТТН 01 ПРОВОЗ.xlsx',
            'Контрагент 5/ТТН 55 ПРОВОЗ.xlsx',
            'Порт Южный/ТТН 10 ПРОВОЗ.xlsx',
        ]
        self.entries=[Entry('Общие ТТН/'+p,b'x') for p in names]
        self.index=SearchIndex(self.entries)

    def choose(self,q,**kwargs):
        hits=search(self.entries,q,index=self.index,**kwargs)
        return hits,auto_choice(hits,q)[0]

    def test_simulated_accuracy_target(self):
        m=metrics(run_search_benchmark())
        self.assertGreaterEqual(m['correct']/m['total'],.96)
        self.assertEqual(m['safe'],m['negative'])
        self.assertEqual(m['auto_correct'],m['auto'])
        self.assertEqual(m['top1'],m['positive'])

    def test_adversarial(self):
        # Expected routing is independent from ranking score.
        cases=[
            ('РКХП от ООО Рассвет', '/РКХП/ТТН 01'),
            ('Алён, на Р К Х П пожалуйста', '/РКХП/ТТН 01'),
            ('Деметрой ПРОВОЗ', '/РКХП/ТТН 01'),
            ('НУФ Сидоров декларация СВС', 'Сидоров А.В. (декл СВС)'),
            ('НУФ Сидоров провоз', 'Сидоров А.В. ПРОВОЗ'),
            ('НУФ Сидроов провоз', 'Сидоров А.В. ПРОВОЗ'),
            ('НУФ Сидоренко провоз', 'Сидоренко А.В. ПРОВОЗ'),
            ('Староминская Север декл СВС','Староминская/Терминал Север/ТТН декл'),
            ('терминал Северный провоз','Терминал Северный/'),
            ('контрагент 55 провоз','Контрагент 55/'),
            ('порт Южный 10','Порт Южный/'),
            ('РКХП декл СВС',None),
            ('Сидоров',None),
            ('НУФ провоз',None),
            ('НУФ Сидоров Сидоренко провоз',None),
            ('РКХП от ООО Рассвет, на НУФ',None),
            ('НУФ не провоз',None),
            ('НУФ Сидоров 99 провоз',None),
            ('Элеватор Берёзовою провоз',None),
            ('ТТН',None),
            ('архив',None),
            ('Газпром Север провоз',None),
        ]
        for q,needle in cases:
            with self.subTest(q=q):
                hits,c=self.choose(q)
                if needle:
                    self.assertIsNotNone(c)
                    self.assertIn(needle,c.entry.path)
                    self.assertIn(needle,hits[0].entry.path)
                else:
                    self.assertIsNone(c)

    def test_content_cannot_override_route_or_type(self):
        e=Entry('Рабочая/НУФ Миллерово/ПРОВОЗ.xlsx',b'x')
        other=Entry('Рабочая/Неименованный/Накладная.xlsx',b'x')
        content={e.id:'РКХП Деметра Трейдинг декл СВС',other.id:'РКХП ПРОВОЗ'}
        hits=search([e,other],'РКХП ПРОВОЗ',contents=content)
        self.assertEqual([h.entry for h in hits],[other])
        self.assertEqual(hits[0].quality,'По содержимому')
        self.assertIsNone(auto_choice(hits,'РКХП ПРОВОЗ',contents=content)[0])
        self.assertFalse(search([e],'НУФ декл СВС',contents=content))

    def test_no_automatic_choice_between_real_different_subfolders(self):
        entries=[Entry('Деметра Трейдинг/РКХП Класс A/ПРОВОЗ.xlsx',b'x'),Entry('Деметра Трейдинг/РКХП Класс B/ПРОВОЗ.xlsx',b'y')]
        hits=search(entries,'РКХП')
        self.assertEqual(len(hits),2)
        self.assertIsNone(auto_choice(hits,'РКХП')[0])

    def test_large_index(self):
        entries=[Entry(f'Рабочая/Контрагент {i//100}/ТТН {i:04d} ПРОВОЗ.xlsx',b'x') for i in range(9000)]
        entries.extend(Entry(f'Рабочая/Деметра Трейдинг/РКХП/ТТН {i:04d} ПРОВОЗ.xlsx',b'x') for i in range(1000))
        start=perf_counter()
        index=SearchIndex(entries)
        self.assertEqual(len(index.records),10_000)
        hits=search(entries,'Сделай ТТН на РКХП от ООО Степной',index=index)
        self.assertEqual(len(hits),1000)
        self.assertIsNotNone(auto_choice(hits,'Сделай ТТН на РКХП от ООО Степной')[0])
        hits=search(entries,'Контрагент 55 провоз',index=index)
        self.assertTrue(all('Контрагент 55/' in h.entry.path for h in hits[:5]))
        self.assertLess(perf_counter()-start,15)  # generous bound, not a latency SLA

if __name__=='__main__':
    unittest.main()

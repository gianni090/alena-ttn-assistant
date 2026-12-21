import io
import unittest
import zipfile
from demo_catalog import demo_entries, demo_workbook, demo_zip
from catalog import Entry, search, collect, from_zip, content_text
from ttn import inspect_template, generate
from openpyxl import load_workbook


class TestCatalog(unittest.TestCase):
    def setUp(self):
        self.entries = demo_entries()

    def test_population_and_route_alias(self):
        self.assertEqual(len(self.entries), 224)
        self.assertEqual(len(set(e.path for e in self.entries)), 224)
        for query in ('Алён, сделай ТТН на РКХП','Деметра Трейдинг','Диметра', 'РКХП ПРОВОЗ'):
            with self.subTest(query=query):
                hits=search(self.entries,query)
                self.assertEqual(len(hits),12)
                self.assertTrue(all('/Деметра Трейдинг/' in h.entry.path for h in hits))

    def test_nuf_type(self):
        for variant in ['ПРОВОЗ','декл СВС']:
            hits=search(self.entries,'НУФ Миллерово '+variant)
            self.assertEqual(len(hits),12)
            self.assertTrue(all(h.entry.variant==variant and h.entry.route=='НУФ Миллерово' for h in hits))

    def test_never_offer_wrong_route(self):
        self.assertFalse(search(self.entries,'РКХП декл СВС'))
        self.assertFalse(search(self.entries,'РКХП НУФ'))
        self.assertFalse(search(self.entries,'неизвестный контрагент 9182'))
        self.assertFalse(search(self.entries,'Алёна сделай ТТН'))

    def test_archive_hidden(self):
        self.assertFalse(search(self.entries,'архив'))
        self.assertEqual(len(search(self.entries,'архив',include_archived=True)),20)

    def test_relative_paths_and_content_index(self):
        data=demo_workbook(self.entries[0]); e=Entry('Рабочая/Контрагент 123/Файл.xlsx',data)
        self.assertFalse(search([e],'РКХП'))
        hits=search([e],'РКХП',contents={e.id:content_text(e)})
        self.assertEqual(len(hits),1)
        self.assertEqual(hits[0].entry.path,e.path)
        entries,issues=collect([('Общие ТТН/Деметра Трейдинг/1.xlsx',data),('Общие ТТН/прочее/1.pdf',b'x'),('Общие ТТН/~$1.xlsx',data)])
        self.assertEqual(len(entries),1); self.assertFalse(issues)
        self.assertEqual(len(search(entries,'РКХП')),1)

    def test_demo_download_roundtrip(self):
        for variant in ['ПРОВОЗ','декл СВС']:
            e=next(e for e in self.entries if e.variant==variant)
            t=inspect_template(e.name,demo_workbook(e))
            self.assertEqual(len(t.fields),6 if variant=='ПРОВОЗ' else 2)
            fields={f.key:'Новый учебный текст' for f in t.fields}
            if 'okpo' in fields:fields['okpo']='00000001'
            if 'manager_phone' in fields:fields['manager_phone']='+7 (000) 000-00-02'
            data,changes=generate(t,fields,set())
            self.assertEqual(len(changes),10 if variant=='ПРОВОЗ' else 4)
            b=load_workbook(io.BytesIO(data)); self.assertEqual(b['стр1']['N34'].value,'=1+1');self.assertIsNone(b['стр1']['N30'].value)
            self.assertIn('УЧЕБНЫЙ',b['стр1']['A1'].value)

    def test_zip_nested_and_traversal(self):
        data=demo_workbook(self.entries[0]); b=io.BytesIO()
        with zipfile.ZipFile(b,'w') as z:
            z.writestr('Общие ТТН/Деметра Трейдинг/1.xlsx',data)
            z.writestr('Общие ТТН/НУФ Миллерово/1.xlsx',data)
        entries,issues=from_zip(b.getvalue());self.assertEqual(len(entries),2)
        self.assertEqual(len(search(entries,'РКХП')),1)
        b=io.BytesIO()
        with zipfile.ZipFile(b,'w') as z:z.writestr('../outside.xlsx',data)
        with self.assertRaises(ValueError):from_zip(b.getvalue())

    def test_full_zip(self):
        entries,warnings=from_zip(demo_zip())
        self.assertEqual(len(entries),224);self.assertFalse(warnings)
        self.assertEqual(len(search(entries,'РКХП')),12)

if __name__=='__main__':unittest.main()

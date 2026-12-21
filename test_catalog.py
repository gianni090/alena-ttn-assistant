import io
import re
import unittest
import zipfile
from demo_catalog import demo_entries, demo_workbook, demo_zip
from catalog import Entry, search, collect, from_zip, content_text
from ttn import inspect_template, generate
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock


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
            source=demo_workbook(e)
            t=inspect_template(e.name,source)
            self.assertEqual(len(t.fields),6 if variant=='ПРОВОЗ' else 2)
            fields={f.key:'Новый учебный текст' for f in t.fields}
            if 'okpo' in fields:fields['okpo']='00000001'
            if 'manager_phone' in fields:fields['manager_phone']='+7 (000) 000-00-02'
            data,changes=generate(t,fields,set())
            self.assertEqual(len(changes),10 if variant=='ПРОВОЗ' else 4)
            b=load_workbook(io.BytesIO(data),rich_text=True)
            original=load_workbook(io.BytesIO(source),rich_text=True)
            self.assertEqual(b.sheetnames,['стр1','стр2'])
            self.assertIsNone(b['стр1']['K11'].value) # driver
            self.assertIsNone(b['стр1']['CK60'].value) # driver's signature
            self.assertIn('УЧЕБНЫЙ',b['стр1']['DD1'].value)
            self.assertIn('УЧЕБНЫЙ',b['стр2']['DD1'].value)
            self.assertIn(e.route,b['стр1']['P21'].value)
            self.assertEqual(b['стр1']['B11'].value,'Водитель')
            self.assertEqual(b['стр1']['AS38'].value,'Масса, кг')
            targets={(target.sheet,target.address) for f in t.fields for target in f.targets}
            for sheet in original:
                after=b[sheet.title]
                self.assertGreater(len(sheet.merged_cells.ranges),100)
                self.assertEqual(set(str(x) for x in sheet.merged_cells.ranges),set(str(x) for x in after.merged_cells.ranges))
                self.assertEqual(sheet.print_area,after.print_area)
                self.assertTrue(after.sheet_properties.pageSetUpPr.fitToPage)
                self.assertEqual(after.page_setup.fitToWidth,1)
                self.assertEqual(after.page_setup.fitToHeight,1)
                for row in sheet:
                    for cell in row:
                        if (sheet.title,cell.coordinate) not in targets:
                            self.assertEqual(str(cell.value),str(after[cell.coordinate].value))
            if variant=='декл СВС':
                for addr in ('N6','O13','L15'):
                    value=b['стр1'][addr].value
                    self.assertIsInstance(value,CellRichText)
                    self.assertEqual(str(value),str(original['стр1'][addr].value).replace('+7 (000) 000-00-01','+7 (000) 000-00-02'))
                    self.assertTrue(any(isinstance(run,TextBlock) and run.text=='+7 (000) 000-00-02' and run.font.color.rgb[-6:]=='FF0000' for run in value))
            b.close(); original.close()

    def test_sanitized_full_forms(self):
        for variant in ('ПРОВОЗ','декл СВС'):
            e=next(e for e in self.entries if e.variant==variant)
            with zipfile.ZipFile(io.BytesIO(demo_workbook(e))) as z:
                raw=z.read('xl/sharedStrings.xml').decode('utf-8')
                self.assertNotIn('__DEMO_',raw)
                self.assertTrue(all(set(inn)=={'0'} for inn in re.findall(r'ИНН\s+(\d+)',raw)))
                self.assertFalse(any('externalLink' in name or 'vbaProject' in name for name in z.namelist()))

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

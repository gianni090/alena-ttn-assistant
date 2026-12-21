import io
import re
import unittest
import zipfile
from unittest.mock import patch
from demo_catalog import demo_entries, demo_workbook, demo_zip
from catalog import Entry, search, collect, from_zip, content_text, auto_choice, route_query, is_simulated_workbook, SearchIndex
from ttn import inspect_template, generate
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock


class TestCatalog(unittest.TestCase):
    def setUp(self):
        self.entries = demo_entries()

    def test_realistic_paths_without_training_tokens(self):
        for e in self.entries:
            self.assertTrue(e.path.startswith('Общие ТТН/'))
            self.assertNotIn('учеб',e.path.casefold())
            self.assertNotIn('симуляц',e.path.casefold())
            self.assertNotRegex(e.name,r'^ТТН шаблон \d+')
        hits=search(self.entries,'НУФ Рябов декл СВС')
        self.assertEqual(len(hits),1)
        self.assertIn('Рябов',hits[0].entry.name)
        self.assertEqual(hits[0].entry.variant,'декл СВС')
        self.assertIsNotNone(auto_choice(hits,'НУФ Рябов декл СВС')[0])
        # Do not let reference labels in the synthetic catalogue improve search.
        hidden=Entry('Рабочая/Неизвестный/файл.xlsx',None,'РКХП','ПРОВОЗ',1)
        self.assertFalse(search([hidden],'РКХП'))

    def test_simulation_markers_survive_rename_and_roundtrip(self):
        e=self.entries[0]
        blob=demo_workbook(e)
        self.assertTrue(is_simulated_workbook(blob))
        entries,_=collect([('Другие/Документ.xlsx',blob)])
        self.assertTrue(entries[0].simulation_marked)
        self.assertTrue(e.simulation_marked)
        template=inspect_template(e.name,blob)
        output,_=generate(template,{}, {f.key for f in template.fields})
        self.assertTrue(is_simulated_workbook(output))
        # Unmarked ZIPs remain lazy, but detect samples when opened.
        b=io.BytesIO()
        with zipfile.ZipFile(b,'w') as z:
            z.writestr('Другие/Документ.xlsx',blob)
        entries,_=from_zip(b.getvalue())
        self.assertFalse(entries[0].simulation_marked)
        self.assertTrue(is_simulated_workbook(entries[0].read_data()))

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
            self.assertIn('СИМУЛЯЦИЯ',b['стр1']['DD1'].value)
            self.assertIn('СИМУЛЯЦИЯ',b['стр2']['DD1'].value)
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

    def test_auto_rkhp_from_realistic_manager_message(self):
        for entries in (self.entries, from_zip(demo_zip())[0]):
            q = 'Алён, сделай ТТН на РКХП от ООО Степной'
            hits=search(entries,q)
            self.assertEqual(len(hits),12)
            selected,reason=auto_choice(hits,q)
            self.assertIsNotNone(selected)
            self.assertIn('Деметра Трейдинг', selected.entry.folder)
            self.assertIn('Правило Алёны',reason)
            if selected.entry.demo_recipe:
                t=inspect_template(selected.entry.name,demo_workbook(selected.entry))
            else:
                t=inspect_template(selected.entry.name,selected.entry.read_data())
            self.assertEqual(t.variant,'ПРОВОЗ')
            self.assertEqual(len(t.fields),6)

    def test_auto_blocks_ambiguity_or_weak_match(self):
        def choose(entries,q):
            return auto_choice(search(entries,q),q)[0]
        self.assertIsNone(choose(self.entries,'НУФ Миллерово'))
        self.assertIsNone(choose(self.entries,'РКХП декл СВС'))
        self.assertIsNone(choose(self.entries,'РКХП НУФ'))
        self.assertIsNone(choose(self.entries,'РКХП неизвестная организация'))
        self.assertIsNone(choose(self.entries,'РКХП не ПРОВОЗ'))
        self.assertIsNone(choose([self.entries[0]],'ПРОВОЗ'))
        self.assertIsNone(choose(self.entries,'РКХП от ООО Степной декл СВС'))
        self.assertIsNotNone(choose(self.entries,'НУФ Миллерово ПРОВОЗ'))
        self.assertIsNone(choose([Entry('Рабочая/Деметра Трейдинг/1 ПРОВОЗ.xlsx',b'x'),
                                  Entry('Рабочая/Деметра Трейдинг/2 декл СВС.xlsx',b'y')],'РКХП'))
        self.assertIsNone(choose([Entry('Рабочая/Деметра Трейдинг/А/1.xlsx',b'x'),
                                  Entry('Рабочая/Деметра Трейдинг/Б/2.xlsx',b'y')],'РКХП'))

    def test_large_zip_lazy_lookup_and_explicit_rkhp_folder(self):
        example=demo_workbook(self.entries[0]); buf=io.BytesIO()
        with zipfile.ZipFile(buf,'w',zipfile.ZIP_DEFLATED) as z:
            for i in range(1000):
                z.writestr(f'Общие ТТН/Деметра Трейдинг/ТТН {i:04d} ПРОВОЗ.xlsx',b'other')
            for i in range(50):
                z.writestr(f'Общие ТТН/Деметра Трейдинг/РКХП/ТТН {i:04d} ПРОВОЗ.xlsx',example if i==0 else b'demo')
            for i in range(3000):
                z.writestr(f'Общие ТТН/Контрагент {i//100}/ТТН {i:04d}.xlsx',b'other')
        # Catalog construction/search must not decompress a single Excel.
        with patch.object(zipfile.ZipFile,'open',side_effect=AssertionError('unexpected Excel read')):
            entries,issues=from_zip(buf.getvalue())
            self.assertEqual(len(entries),4050);self.assertFalse(issues)
            hits=search(entries,'Сделай ТТН на РКХП')
            self.assertEqual(len(hits),1050)
            choice,reason=auto_choice(hits,'Сделай ТТН на РКХП')
            self.assertIsNotNone(choice)
            self.assertTrue(choice.entry.folder.endswith('/РКХП'))
            self.assertFalse(choice.entry.demo_recipe)
            self.assertIsNone(choice.entry.data)
        self.assertEqual(choice.entry.read_data(),example)
        t=inspect_template(choice.entry.name, choice.entry.read_data())
        self.assertEqual(len(t.fields),6)

    def test_duplicate_zip_path_rejected(self):
        b=io.BytesIO()
        with zipfile.ZipFile(b,'w') as z:
            z.writestr('folder/A.xlsx',b'a')
            z.writestr('folder/a.xlsx',b'b')
        with self.assertRaises(ValueError):
            from_zip(b.getvalue())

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
        self.assertTrue(all(e.simulation_marked for e in entries))
        self.assertEqual(len(search(entries,'РКХП')),12)

if __name__=='__main__':unittest.main()

import io
import json
import unittest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font
from ttn import inspect_template, generate, validate, rank_templates, format_field_value
from ai import parse_response


def fixture():
    b=Workbook()
    a=b.active; a.title="стр1"
    s2=b.create_sheet("стр2")
    yellow=PatternFill("solid",fgColor="FFFF00")
    for addr,val in [("N6","Организация Тест"),("L15","Организация Тест"),("CS6","12345678"),
                     ("K18","Старый адрес"),("S56","Начальник"),("H60","Начальник"),
                     ("CA56","Тестов Т.Т."),("AJ60","Тестов Т.Т."),
                     ("N62","Старая декларация")]:
        a[addr]=val; a[addr].fill=yellow
    s2["AG23"]="Тестов Т.Т."; s2["AG23"].fill=yellow
    a["B1"]="Демонстрационный РКХП"
    a["B3"]="=1+1"
    a["B4"]="Неизменяемые данные"
    a["B5"]=None
    a.merge_cells("N6:AA6")
    a.print_area="A1:DA62"
    a.page_setup.orientation="landscape"
    buffer=io.BytesIO(); b.save(buffer)
    return buffer.getvalue()


class TestTTN(unittest.TestCase):
    def setUp(self):
        self.data=fixture()
        self.t=inspect_template("ПРОВОЗ тест.xlsx",self.data)

    def test_extract_and_group(self):
        self.assertEqual(len(self.t.fields),6)
        self.assertEqual(len(next(f for f in self.t.fields if f.key=="person").targets),3)
        self.assertEqual(len(next(f for f in self.t.fields if f.key=="organization").targets),2)
        self.assertGreater(rank_templates([self.t],"РКХП")[0][1],0)

    def test_missing_and_invalid_okpo(self):
        self.assertEqual(len(validate(self.t.fields,{},set())),6)
        self.assertTrue(any("ОКПО" in e for e in validate(self.t.fields,{"okpo":"123"},set())))

    def test_roundtrip(self):
        values={f.key:"Новый текст" for f in self.t.fields}
        values["okpo"]="00123456"
        values["organization"]="Новая организация"
        values["person"]="Новый Н.Н."
        values["declaration"]="=НЕФОРМУЛА"
        result,changes=generate(self.t,values,set())
        self.assertEqual(len(changes),10)
        w=load_workbook(io.BytesIO(result))
        a=w["стр1"]
        self.assertEqual(a["N6"].value,"Новая организация")
        self.assertEqual(a["L15"].value,"Новая организация")
        self.assertEqual(w["стр2"]["AG23"].value,"Новый Н.Н.")
        self.assertEqual(a["CS6"].value,"00123456")
        self.assertEqual(a["B3"].value,"=1+1")
        self.assertEqual(a["B4"].value,"Неизменяемые данные")
        self.assertIsNone(a["B5"].value)
        self.assertEqual(a["N62"].data_type,"s")
        self.assertEqual(a.page_setup.orientation,"landscape")
        self.assertIn("$A$1",a.print_area)
        self.assertIn("N6:AA6",str(a.merged_cells))
        old=load_workbook(io.BytesIO(self.data))
        self.assertEqual(old["стр1"]["N6"].value,"Организация Тест")

    def test_multiline_party_details_compact_for_print(self):
        value = "ООО «Учебное Поле»\nИНН: 0000000000\nАдрес: г. Учебный, ул. Примерная, д. 1"
        expected = "ООО «Учебное Поле», ИНН: 0000000000, Адрес: г. Учебный, ул. Примерная, д. 1"
        self.assertEqual(format_field_value("organization", value), expected)
        self.assertEqual(format_field_value("sender_стр1_L15", value), expected)
        self.assertEqual(format_field_value("loading_address", "строка 1\nстрока 2"), "строка 1\nстрока 2")
        self.assertEqual(format_field_value("organization", "ООО «А»,\nИНН: 0000000000"), "ООО «А», ИНН: 0000000000")
        self.assertEqual(format_field_value("organization", expected), expected)
        keep = {f.key for f in self.t.fields if f.key != "organization"}
        result, changes = generate(self.t, {"organization": value}, keep)
        after = load_workbook(io.BytesIO(result))
        self.assertEqual(after["стр1"]["N6"].value, expected)
        self.assertEqual(after["стр1"]["L15"].value, expected)
        self.assertEqual(after["стр1"]["CS6"].value, "12345678")
        self.assertEqual(len(changes), 2)
        self.assertTrue(all(c["Стало"] == expected for c in changes))

    def test_explicit_keep(self):
        result,changes=generate(self.t,{},set(f.key for f in self.t.fields))
        self.assertEqual(changes,[])
        self.assertEqual(load_workbook(io.BytesIO(result))["стр1"]["N6"].value,"Организация Тест")

    def test_phone_only(self):
        w=Workbook(); a=w.active; a.title="стр1"
        for addr in ["N6","O13","L15"]:
            a[addr]="Тестовая организация, ИНН 1234567890, тел.: +7 (999) 123 45 67"
            a[addr].font=Font(color="FF0000")
        buf=io.BytesIO(); w.save(buf)
        t=inspect_template("декл СВС.xlsx",buf.getvalue())
        self.assertEqual([f.key for f in t.fields],["manager_phone"])
        self.assertEqual(len(t.fields[0].targets),3)
        data,changes=generate(t,{"manager_phone":"+7 (900) 555-12-34"},set())
        after=load_workbook(io.BytesIO(data))
        self.assertEqual(len(changes),3)
        for addr in ["N6","O13","L15"]:
            self.assertEqual(after["стр1"][addr].value,"Тестовая организация, ИНН 1234567890, тел.: +7 (900) 555-12-34")

    def test_ai_rejects_unknown_and_missing_evidence(self):
        raw=json.dumps({"fields":{
            "okpo":{"value":"12345678","source":"Битрикс","evidence":"ОКПО 12345678"},
            "unknown":{"value":"x","source":"Битрикс","evidence":"ОКПО 12345678"},
            "person":{"value":"invented","source":"Битрикс","evidence":"not found"},
        }})
        got=parse_response(raw,{"okpo","person"},{"Битрикс":"ОКПО 12345678"})
        self.assertEqual(set(got),{"okpo"})

if __name__=="__main__":
    unittest.main()

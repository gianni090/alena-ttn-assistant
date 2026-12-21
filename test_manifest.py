import unittest,json
from catalog import from_manifest,verify_manifest_upload,search,auto_choice,SearchIndex
from large_catalog import large_entries
from demo_catalog import demo_workbook
from ttn import inspect_template

def manifest(files):
    return json.dumps({'schema':'alena-ttn-catalog-v1','files':files},ensure_ascii=False).encode()

class NetworkCatalogTest(unittest.TestCase):
    def test_10000_metadata(self):
        source=large_entries()
        raw=manifest([{'path':e.path,'size':20000} for e in source])
        self.assertLess(len(raw),2*1024*1024)
        es=from_manifest(raw)
        self.assertEqual(len(es),10000)
        self.assertTrue(all(not e.demo_recipe and not e.simulation_marked and e.data is None for e in es))
        with self.assertRaises(ValueError):
            es[0].read_data()
        ix=SearchIndex(es)
        hits=search(es,'РКХП',index=ix)
        choice,_=auto_choice(hits,'РКХП')
        self.assertIsNotNone(choice)
        self.assertIn('Деметра Трейдинг',choice.entry.path)
        ambiguous='Астон Волгодонск ПРОВОЗ'
        self.assertIsNone(auto_choice(search(es,ambiguous,index=ix),ambiguous)[0])

    def test_selected_file_and_mismatch(self):
        original=large_entries()[0]
        data=demo_workbook(original)
        path=original.path
        e=from_manifest(manifest([{'path':path,'size':len(data)}]))[0]
        verify_manifest_upload(e,e.name,data)
        self.assertTrue(inspect_template(e.name,data).fields)
        with self.assertRaises(ValueError):
            verify_manifest_upload(e,'wrong.xlsx',data)
        with self.assertRaises(ValueError):
            verify_manifest_upload(e,e.name,data+b'x')

    def test_reject_invalid(self):
        for p in (r'\\server\share\secret.xlsx',r'C:\secret.xlsx','root/../x.xlsx','root/x.pdf','root/~$temp.xlsx'):
            with self.subTest(p=p):
                with self.assertRaises(ValueError):
                    from_manifest(manifest([{'path':p,'size':10}]))
        with self.assertRaises(ValueError):
            from_manifest(manifest([{'path':'root/A.xlsx','size':10},{'path':'root/a.xlsx','size':10}]))
        with self.assertRaises(ValueError):
            from_manifest(manifest([{'path':'root/A.xlsx','size':999999999}]))
        with self.assertRaises(ValueError):
            from_manifest(b'{}')
if __name__=='__main__':unittest.main()

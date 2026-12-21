import base64
import unittest
from catalog import Entry
from folder_picker import make_request, receive_book, cache_book


class PickerTest(unittest.TestCase):
    def setUp(self):
        self.entry=Entry("Общие ТТН/РКХП/ПРОВОЗ.xlsx",manifest_size=3)
        self.request=make_request(self.entry,"first")
        self.event={**self.request,"content":base64.b64encode(b"abc").decode()}

    def test_exact_file(self):
        self.assertEqual(receive_book(self.event,self.request,self.entry),b"abc")

    def test_stale_folder_or_path_or_request(self):
        for key in ("generation","path","id"):
            with self.subTest(key=key),self.assertRaises(ValueError):
                receive_book({**self.event,key:"other"},self.request,self.entry)
        other=Entry("Общие ТТН/Другой/ПРОВОЗ.xlsx",manifest_size=3)
        with self.assertRaises(ValueError):
            receive_book(self.event,self.request,other)

    def test_unavailable_or_incomplete_book(self):
        for change in ({"error":True},{"content":"???"},{"content":"YQ=="},{"content":None}):
            with self.subTest(change=change),self.assertRaises(ValueError):
                receive_book({**self.event,**change},self.request,self.entry)

    def test_comparing_many_previews_preserves_active_book(self):
        cache = {"active": b"original"}
        for n in range(10):
            cache_book(cache, n, b"preview", "active")
            self.assertLessEqual(len(cache), 3)
            self.assertEqual(cache["active"], b"original")
            self.assertIn(n, cache)

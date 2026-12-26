import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch, Mock
import tkinter as tk
from tkinter import ttk

import database_manager as dm
import studio as s


def row(name, phone):
    return dict(no=1, name=name, phone=phone, id="", source="Toshkent")


class Logic(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = str(Path(tmp.name, "Лойиҳа #1.dmp2"))
        self.schema = dm.default_schema()
        self.rows = [row("Алишер", "901234567"), row("Ali", "901234568")]

    def test_versions_and_conflicts(self):
        rev = s.save_project(self.path, self.schema, self.rows)
        self.assertEqual(s.load_project(self.path), (self.schema, self.rows, rev))
        with self.assertRaises(ValueError):
            s.save_project(self.path, self.schema, [])
        for i in range(21):
            rev = s.save_project(self.path, self.schema, self.rows[:i%3], rev)
        self.assertEqual(s.load_project(self.path+".bak")[2], rev-1)
        self.assertEqual(len(s.revisions(self.path)), 20)
        self.assertEqual(s.load_project(self.path, 3)[1], self.rows[:1])
        with self.assertRaises(ValueError):
            s.save_project(self.path, self.schema, [], 1)

    def test_rollback(self):
        rev = s.save_project(self.path, self.schema, self.rows)
        with self.assertRaises(TypeError):
            s.save_project(self.path, self.schema, self.rows+[object()], rev)
        self.assertEqual(s.load_project(self.path)[1], self.rows)
        self.assertEqual(len(s.revisions(self.path)), 1)

    def test_existing_file(self):
        Path(self.path).write_bytes(b"unrelated")
        with self.assertRaises(s.sqlite3.DatabaseError):
            s.save_project(self.path, self.schema, [])
        self.assertEqual(Path(self.path).read_bytes(), b"unrelated")

    def test_large(self):
        rows = [row(f"Test {i}", str(i)) for i in range(25000)]
        s.save_project(self.path, self.schema, rows)
        self.assertEqual(s.load_project(self.path)[1], rows)

    def test_compare(self):
        key = lambda r: dm.row_key(r, self.schema)
        new = [row("A", "+998 90 123 45 67"), row("B", "999999999")]
        changes = s.compare(self.rows, new, key, ["name"])
        self.assertEqual([x[0] for x in changes], ["Changed", "Removed", "Added"])
        self.assertEqual(s.merge(self.rows, changes, {0,2}), [new[0], self.rows[1], new[1]])
        self.assertEqual(s.merge(self.rows, changes, {0,1,2}), new)
        self.assertFalse(s.compare(self.rows, self.rows[::-1], key, ["name"]))
        for bad in (new*2, [row("a","")]):
            with self.assertRaises(ValueError):
                s.compare(self.rows, bad, key, ["name"])

    def test_similar(self):
        rows = self.rows + [row("Unknown", "+998901234567"), row("Алишерр", "123")]
        pairs = list(s.similar(rows, "name", lambda r: dm.row_key(r, self.schema)))
        self.assertEqual([(j,i) for j,i,_ in pairs], [(0,2),(0,3)])

    def test_filters(self):
        self.assertTrue(s.matches({"x":"45,2","y":"ALI"}, [("x",3,45),("y",0,"li"),("z",2,"")]))
        self.assertFalse(s.matches({"x":"x"}, [("x",4,45)]))
        self.assertFalse(s.matches({"x":"100"}, [("x",4,45)]))

    def test_pdf(self):
        path = Path(self.path+".pdf")
        s.report(path, {"Total":0,"Clean":0}, lambda k:"Обзор", "#087966")
        self.assertTrue(path.read_bytes().startswith(b"%PDF"))
        self.assertIn(b"%%EOF",path.read_bytes()[-30:])

    @patch("studio.urllib.request.urlopen")
    def test_updates(self, url):
        for tag, expected in [("v1.0.0",None),("v2.0.0",None),("v2.10.0","v2.10.0")]:
            url.return_value.__enter__.return_value.read.return_value = '{"tag_name":"'+tag+'"}'
            self.assertEqual(s.latest(), expected)


class Desktop(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.root = dm.make_root()
        self.root.withdraw()
        self.addCleanup(self.root.destroy)
        with patch.object(dm, "load_config", return_value={"lang":"en"}):
            self.app = dm.DatabaseApp(self.root)
        a = self.app
        a._save_config = Mock()
        a.error = Mock(side_effect=AssertionError)
        a.toast = Mock()
        a.rows = [row("  Mary  Ann ", "901234567"),row("Ali", "901234568")]
        a.renumber()
        a.refresh()
        self.st = a.studio
        self.errors = []
        self.root.report_callback_exception = lambda t,e,tb:self.errors.append(e)

    def tearDown(self):
        self.root.update()
        self.assertFalse(self.errors)

    def click(self, win, title):
        def walk(w):
            for child in w.winfo_children():
                yield child
                yield from walk(child)
        next(c for c in walk(win) if isinstance(c, ttk.Button) and c["text"]==title).invoke()

    def test_project_history(self):
        a = self.app
        path = str(self.folder/"a.dmp2")
        self.assertTrue(self.st.save(path))
        self.st.change("Compare", a.rows[:1])
        self.assertTrue(a.save())
        a._load_base(path)
        self.assertEqual(len(a.rows),1)
        tree = self.st.history()
        tree.selection_set("1")
        self.click(tree.master,"Restore")
        self.assertEqual(len(a.rows),2)
        a.undo()
        self.assertEqual(len(a.rows),1)
        a.redo()
        self.assertEqual(len(a.rows),2)
        self.assertTrue(a.save())

    def test_cleanup(self):
        tree = self.st.cleanup()
        tree.selection_set("0")
        self.click(tree.master,"Apply selected")
        self.assertEqual(self.app.rows[0]["name"],"Mary Ann")
        self.assertEqual(self.app.rows[1]["phone"],"901234568")
        self.app.undo()
        self.assertEqual(self.app.rows[0]["name"],"  Mary  Ann ")

    def test_excel_compare(self):
        a = self.app
        path = str(self.folder/"a.xlsx")
        self.assertTrue(a._write(path))
        a.rows[1]["name"]="Changed"
        with patch("studio.filedialog.askopenfilename",return_value=path):
            self.st.comparison()
        self.click(self.root.grab_current(),"Compare")
        w = self.root.grab_current()
        self.click(w,"Select all")
        self.click(w,"Apply selected")
        self.assertEqual(a.rows[1]["name"],"Ali")
        a.undo()
        self.assertEqual(a.rows[1]["name"],"Changed")

    def test_literal_text(self):
        path = str(self.folder/"literal.xlsx")
        self.app.rows[0]["name"] = "=1+1"
        self.assertTrue(self.app._write(path))
        self.assertEqual(dm.load_rows(path, self.app.schema, True)[0]["name"], "=1+1")

    def test_csv_save(self):
        self.app.path = "input.csv"
        with patch.object(self.app,"save_as") as save:
            self.app.save()
            save.assert_called_once()

    def test_dashboard(self):
        a = self.app
        self.st.menu(a._menu())
        for lang in dm.LANG_ORDER:
            dm.LANG = lang
            w = self.st.dashboard()
            self.root.update()
            w.destroy()
        self.st.filters = [("name",1,"ali")]
        a.refresh()
        self.assertEqual(a.view_index,[1])
        a._on_click_total()
        self.assertEqual(a.view_index,[0,1])
        self.st.filter_dialog()
        self.click(self.root.grab_current(),self.st.tr("Apply"))

"""Regression tests use temporary logs and preferences, never the user's files."""
import json
import os
from pathlib import Path
import runpy
import tempfile
import tkinter as tk
from tkinter import ttk
import unittest
from unittest.mock import patch


SCRIPT = Path(__file__).resolve().parents[1] / "submission-logger.pyw"


def descendants(parent):
    for child in parent.winfo_children():
        yield child
        yield from descendants(child)


class LoggerTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.viewer = runpy.run_path(str(SCRIPT))["Viewer"]
        self.app = self.viewer.__init__.__globals__
        self.app.update(LOG_DIR=self.root, CONFIG=self.root / "app" / "settings.json",
                        AUTOSAVE_MS=75, enable_drop=lambda *args: None)
        for name in ("showwarning", "showerror"):
            dialog = patch("tkinter.messagebox." + name, side_effect=AssertionError)
            dialog.start()
            self.addCleanup(dialog.stop)
        self.addCleanup(self.destroy)
        self.errors = []
        self.v = None

    def destroy(self):
        if self.v is not None:
            self.v.destroy()
        self.assertFalse(self.errors)

    def open(self):
        self.v = self.viewer()
        self.v.report_callback_exception = lambda _, exc, tb: self.errors.append(exc)
        self.v.update()
        return self.v

    def close(self):
        self.v.close_viewer()
        self.v = None

    def wait(self):
        self.v.after(160, self.v.quit)
        self.v.mainloop()

    def log(self, name="paper.json"):
        path = self.root / name
        path.write_text(json.dumps([
            {"id": "1", "date": "2026-01-02", "journal": "Alpha"},
            {"id": "2", "date": "2026-03-03", "journal": "Beta"}
        ]), "utf8")
        return path

    def click(self, rect):
        canvas = self.v.canvas
        x, y, _, _ = canvas.coords(rect)
        pos = dict(x=int(x-canvas.canvasx(0)+10), y=int(y-canvas.canvasy(0)+10))
        for event in ("<Motion>", "<ButtonPress-1>", "<ButtonRelease-1>"):
            canvas.event_generate(event, **pos)
        self.v.update()

    def card(self, index):
        return next(box for r,box in self.v.targets.values() if r[-1] == index)

    def outline(self):
        self.assertEqual(self.v.canvas.find_withtag("selection"), (self.v.selected,))
        return self.v.canvas.itemcget(self.v.selected, "outline")

    def settings(self):
        self.v.settings()
        self.v.update()
        return next(w for w in self.v.winfo_children() if isinstance(w,tk.Toplevel))

    def button(self, win, text):
        return next(w for w in descendants(win) if isinstance(w, ttk.Button) and w["text"] == text)

    def set_limit(self, limit):
        win = self.settings()
        next(w for w in descendants(win) if isinstance(w,ttk.Spinbox)).set(limit)
        self.button(win, "Save").invoke()
        self.v.update()

    def test_untouched_window_and_debounce(self):
        v = self.open()
        self.close()
        self.assertFalse(list(self.root.glob("*.json")))
        v = self.open()
        entry = v.fields["journal"]
        for ch in "Journal":
            entry.insert("end", ch)
        self.assertIsNone(v.path)
        self.wait()
        self.assertEqual(v.undo_count, 1)
        self.assertEqual(json.loads(v.path.read_bytes())[0]["journal"], "Journal")
        self.assertEqual(entry.index("insert"), 7)
        self.assertFalse(v.draft)
        self.wait()
        self.assertEqual(v.undo_count, 1)
        v.fields["title"].insert(0, "Last edit")
        self.close()
        v = self.open()
        self.assertEqual(v.data[0]["title"], "Last edit")
        self.assertEqual(v.undo_count, 2)
        v.fields["title"].focus_force()
        v.update()
        v.fields["title"].event_generate("<Control-z>")
        self.assertEqual(v.data[0]["title"], "")
        self.close()
        v = self.open()
        v.undo()
        self.assertEqual(json.loads(v.path.read_bytes()), [])
        self.assertEqual(v.undo_count, 0)

    def test_click_another_cell_while_autosave_is_pending(self):
        log = self.log()
        v = self.open()
        key,value = v.pairs[-1]
        key.insert(0,"Editor")
        self.assertEqual(len(v.pairs), 2)
        key.focus_force()
        v.update()
        key.event_generate("<Return>")
        self.assertEqual(v.focus_get(), value)
        value.insert(0,"Chen")
        value.event_generate("<Return>")
        self.assertEqual(v.focus_get(), v.pairs[-1][0])
        self.click(self.card(0))
        self.assertEqual(v.current,0)
        self.assertEqual(json.loads(log.read_bytes())[1]["Editor"],"Chen")
        v.fields["date"].value.set("2026-04-02")
        self.click(self.card(1))
        self.assertEqual(v.current,1)
        self.assertNotIn("Editor",v.data[0])
        v.fields["journal"].value.set("Gamma")
        self.click(next(r for r,cell in v.empty_cells.items() if cell[0]=="1"))
        self.assertTrue(v.draft)
        self.assertEqual(v.fields["id"].get(),"1")
        v.fields["title"].value.set("Revised")
        self.close()
        data = json.loads(log.read_bytes())
        self.assertEqual(data[1]["journal"],"Gamma")
        self.assertEqual(data[2]["title"],"Revised")
        self.assertEqual(data[2]["id"],"1")

    def test_decision_delete_and_undo(self):
        self.log()
        v = self.open()
        with patch("tkinter.simpledialog.askstring",return_value="2026-04-04"):
            v.controls[1].invoke()
        self.assertEqual(v.data[1]["acceptance_date"],"2026-04-04")
        self.click(self.card(1))
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.canvas.focus_force()
            v.update()
            v.delete_card(None)
        self.assertEqual(len(v.data),1)
        self.close()
        v = self.open()
        v.undo()
        self.assertEqual(v.data[1]["acceptance_date"],"2026-04-04")
        v.undo()
        self.assertNotIn("acceptance_date",v.data[1])

    def test_legacy_dates_normalized_on_save_and_undo(self):
        log = self.root / "old.json"
        old = [{"id":"1", "date":"2026-01-01", "拒稿日期":"2026-02-01", "备注":"保留"},
               {"id":"2", "date":"2026-03-01", "录用日期":"2026-04-01"}]
        raw = json.dumps(old, ensure_ascii=False).encode()
        log.write_bytes(raw)
        v = self.open()
        self.assertEqual(log.read_bytes(), raw)
        self.assertEqual(v.fields["acceptance_date"].get(), "2026-04-01")
        self.assertEqual(v.custom_keys, ["备注"])
        v.fields["journal"].insert(0, "Science")
        self.assertTrue(v.leave())
        saved = json.loads(log.read_bytes())
        self.assertEqual(saved[0]["备注"], "保留")
        self.assertEqual(saved[0]["rejection_date"], "2026-02-01")
        self.assertEqual(saved[1]["acceptance_date"], "2026-04-01")
        self.assertFalse(any(k in row for k in ("拒稿日期","录用日期") for row in saved))
        # Simulate an undo entry written by the previous version.
        with self.app["history_db"]() as db:
            db.execute("UPDATE undo SET previous=?", (json.dumps(old[1]),))
        v.undo()
        restored = json.loads(log.read_bytes())[1]
        self.assertNotIn("录用日期", restored)
        self.assertEqual(restored["acceptance_date"], "2026-04-01")
        decision = next(box for r,box in v.targets.values() if r[1] == "拒稿")
        self.click(decision)
        v.canvas.focus_force()
        v.update()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.delete_card(None)
        self.assertNotIn("rejection_date", v.data[0])
        self.assertEqual(len(v.data), 2)
        v.undo()
        self.assertEqual(v.data[0]["rejection_date"], "2026-02-01")

    def test_conflicting_and_reserved_dates(self):
        old = {"id":"1", "date":"2026-01-02", "拒稿日期":"2026-01-03"}
        parse = self.app["parse"]
        for values in ({"rejection_date":"2026-02-01"}, {"acceptance_date":"2026-04-01"}):
            with self.assertRaises(ValueError):
                parse(json.dumps([dict(old, **values)]).encode())
        equal = dict(old, rejection_date=old["拒稿日期"])
        self.assertNotIn("拒稿日期", parse(json.dumps([equal]).encode())[0][0])
        v = self.open()
        for key in ("拒稿日期", "录用日期", "rejection_date", "acceptance_date"):
            v.pairs[0][0].value.set(key)
            self.assertFalse(v.leave(quiet=True))
        self.assertIsNone(v.path)

    def test_settings_read_old_keys_and_write_english(self):
        settings = self.app["preferences"]()
        settings["views"]["月"] = [False, True]
        settings["visible"] = {"刷新":False}
        config = self.app["CONFIG"]
        config.parent.mkdir()
        config.write_text(json.dumps(settings), "utf-8")
        v = self.open()
        self.assertFalse(v.empty.get())
        self.assertTrue(v.compact.get())
        self.close()
        saved = json.loads(config.read_bytes())
        for group in ("views", "global", "visible", "session"):
            self.assertTrue(all(k.isascii() for k in saved[group]))
        self.assertFalse(saved["visible"]["refresh"])
        self.assertFalse(self.open().options["visible"]["刷新"])

    def test_uniform_selection_and_save_colors(self):
        self.log()
        v = self.open()
        c = v.canvas
        teal, red = self.app["TEAL"], self.app["UNSAVED"]
        self.assertEqual(self.outline(), teal)
        x, y, right, bottom = c.coords(v.selected)
        self.assertEqual(c.coords(self.card(1)), [x+1, y+1, right-1, bottom-1])
        self.assertEqual(float(c.itemcget(v.selected, "width")), 2)
        v.fields["journal"].insert("end", "x")
        self.assertEqual(self.outline(), red)
        v.fields["journal"].delete(4, "end")
        self.assertEqual(self.outline(), teal)
        self.click(next(r for r,cell in v.empty_cells.items() if cell == ["2", "2026.02"]))
        self.assertEqual(c.coords(v.selected), [x-180, y, right-180, bottom])
        v.fields["journal"].value.set("Gamma")
        self.assertEqual(self.outline(), red)
        v.redraw_position()
        self.assertEqual(self.outline(), red)
        self.wait()
        self.assertEqual(self.outline(), teal)
        self.assertEqual(v.data[-1]["journal"], "Gamma")
        v.new_record()
        v.fields["date"].value.set("invalid")
        self.wait()
        self.assertEqual(self.outline(), red)
        v.undo()
        self.assertEqual(self.outline(), teal)

    def test_find_keyboard_navigation_and_custom_fields(self):
        path = self.root / "paper.json"
        data = [{"id":"1", "date":"2026-01-02", "journal":"Alpha", "title":"Shared topic",
                 "rejection_date":"2026-02-04", "编号":"稿件甲"},
                {"id":"2", "date":"2026-03-03", "journal":"Shared review",
                 "url":"https://example.org/portal"}]
        path.write_text(json.dumps(data), "utf-8")
        v = self.open()
        entry = v.find_entry
        self.assertFalse(entry.winfo_ismapped())
        v.fields["journal"].focus_force()
        v.update()
        v.fields["journal"].event_generate("<Control-f>")
        v.update()
        self.assertTrue(entry.winfo_ismapped())
        self.assertIs(v.focus_get(), entry)
        entry.insert(0, "sHarEd")
        self.assertEqual((v.current, v.find_count["text"]), (0,"1 / 2"))
        entry.event_generate("<Return>")
        self.assertEqual((v.current, v.find_count["text"]), (1,"2 / 2"))
        entry.event_generate("<Return>")
        self.assertEqual(v.current, 0)
        entry.event_generate("<Shift-Return>")
        self.assertEqual(v.current, 1)
        entry.event_generate("<Control-f>")
        self.assertTrue(entry.selection_present())
        for key in ("稿件甲", "编号", "#1", "ALPHA"):
            v.query.set(key)
            self.assertEqual((v.current, v.kind, v.find_count["text"]), (0, "投稿", "1 / 1"))
        for key in ("2026-02-04", "2026.02.04", "拒稿", "rejected"):
            v.query.set(key)
            self.assertEqual((v.current, v.kind), (0, "拒稿"))
        v.query.set("portal")
        self.assertEqual(v.current, 1)
        v.query.set("unavailable")
        self.assertEqual(v.find_count["text"], "No matches")
        self.assertEqual(v.current, 1)
        entry.event_generate("<Escape>")
        v.update()
        self.assertFalse(entry.winfo_ismapped())
        self.assertEqual(v.undo_count, 0)

    def test_find_reveals_cards_and_protects_unsaved_input(self):
        log = self.root / "paper.json"
        data = [{"id":str(i), "date":f"2026-{i:02d}-01", "journal":f"Paper {i}"}
                for i in range(1,13)]
        log.write_text(json.dumps(data), "utf-8")
        v = self.open()
        v.open_find()
        v.update()
        c = v.canvas
        for key in ("#1", "#12", "#2"):
            v.query.set(key)
            v.update()
            x, y, right, bottom = c.coords(v.selected)
            self.assertGreaterEqual(x - c.canvasx(0), v.id_width)
            self.assertGreaterEqual(y - c.canvasy(0), 40)
            self.assertLessEqual(right - c.canvasx(0), c.winfo_width())
            self.assertLessEqual(bottom - c.canvasy(0), c.winfo_height())
        v.fields["date"].value.set("invalid")
        v.query.set("#5")
        self.assertEqual(v.fields["date"].get(), "invalid")
        self.assertEqual(v.current, 1)
        self.assertEqual(self.outline(), self.app["UNSAVED"])
        v.undo()
        v.fields["title"].insert(0, "new title")
        v.query.set("#6")
        self.assertEqual(v.current, 5)
        self.assertEqual(json.loads(log.read_bytes())[1]["title"], "new title")

    def test_custom_field_and_invalid_key_undo(self):
        self.log()
        v = self.open()
        key, value = v.pairs[-1]
        key.insert(0,"Editor")
        self.wait()
        self.assertIs(v.pairs[0][1], value)
        value.insert(0, "Chen")
        self.wait()
        self.assertEqual(v.data[1]["Editor"], "Chen")
        self.assertEqual(len(v.pairs), 2)
        v.pairs[-1][0].insert(0, "Editor")
        self.assertFalse(v.leave(quiet=True))
        v.undo()
        self.assertEqual(v.undo_count, 2)
        self.button(v.pairs[0][0].master, "Remove").invoke()
        self.close()
        v = self.open()
        self.assertNotIn("Editor", v.data[1])
        v.undo()
        self.assertEqual(v.data[1]["Editor"], "Chen")
        v.undo()
        self.assertEqual(v.data[1]["Editor"], "")
        v.undo()
        self.assertNotIn("Editor", v.data[1])

    def test_language_link_and_settings_validation(self):
        self.log()
        v = self.open()
        url = v.fields["url"]
        self.assertEqual(str(url["cursor"]), "xterm")
        url.insert(0,"https://example.org/")
        self.assertEqual(str(url["cursor"]), "hand2")
        with patch("webbrowser.open") as browse:
            url.event_generate("<Button-1>")
            browse.assert_not_called()
            url.event_generate("<Control-Button-1>")
            browse.assert_called_once_with("https://example.org/")
        win = self.settings()
        spin = next(w for w in descendants(win) if isinstance(w,ttk.Spinbox))
        spin.set(-1)
        with patch("tkinter.messagebox.showerror") as alert:
            self.button(win, "Save").invoke()
            alert.assert_called_once()
        spin.set(10)
        next(w for w in descendants(win) if isinstance(w,ttk.Combobox)).current(1)
        self.button(win, "Save").invoke()
        self.assertEqual(v.find_label["text"], "查找")
        self.assertFalse(hasattr(v, "undo_button"))
        self.assertFalse(hasattr(v, "save_status"))
        self.assertEqual([c["text"] for c in v.controls], ["拒稿日期","录用日期"])
        self.close()
        v = self.open()
        self.assertEqual(v.undo_limit,10)
        self.assertEqual(v.find_label["text"], "查找")
        self.assertEqual(str(v.fields["url"]["cursor"]), "hand2")
        self.click(self.card(0))
        self.assertEqual(str(v.fields["url"]["cursor"]), "xterm")

    def test_failed_save_keeps_user_input_and_history(self):
        log = self.log()
        v = self.open()
        v.fields["title"].value.set("valid")
        self.assertTrue(v.leave())
        raw = log.read_bytes()
        v.fields["url"].value.set("https:")
        self.wait()
        self.assertEqual(log.read_bytes(),raw)
        with patch("tkinter.messagebox.showerror") as alert:
            v.close_viewer()
            alert.assert_called_once()
        self.assertEqual(v.fields["url"].get(),"https:")
        v.undo()
        self.assertEqual(v.undo_count,1)
        v.fields["title"].value.set("retry")
        with patch("os.replace",side_effect=PermissionError):
            self.assertFalse(v.leave(quiet=True))
        self.assertEqual(self.outline(), self.app["UNSAVED"])
        self.assertEqual(log.read_bytes(),raw)
        self.assertTrue(v.leave())
        self.assertEqual(self.outline(), self.app["TEAL"])
        self.assertEqual(v.undo_count,2)
        v.undo()
        self.assertEqual(v.data[1]["title"],"valid")

    def test_external_change_does_not_overwrite_or_replay(self):
        log = self.log()
        v = self.open()
        v.fields["title"].value.set("local")
        self.assertTrue(v.leave())
        log.write_text("[]","utf8")
        v.fields["title"].value.set("more")
        self.assertFalse(v.leave(quiet=True))
        v.undo()
        with patch("tkinter.messagebox.showerror") as alert:
            v.undo()
            alert.assert_called_once()
        v.refresh()
        self.assertEqual(v.undo_count,0)
        self.assertEqual(log.read_bytes(),b"[]")

    def test_history_limit_and_clear_across_logs(self):
        older = self.log("z.json")
        os.utime(older,(1000,1000))
        newer = self.log("a.json")
        v = self.open()
        self.assertEqual(v.path,newer)
        for text in ("one","two","three"):
            v.fields["title"].value.set(text)
            self.assertTrue(v.leave())
        self.set_limit(2)
        self.assertEqual(v.undo_count,2)
        self.close()
        v = self.open()
        self.assertEqual(v.undo_limit,2)
        v.undo()
        self.assertEqual(v.data[1]["title"],"two")
        v.load(older)
        self.assertEqual(v.undo_count,0)
        v.fields["title"].value.set("keep")
        win = self.settings()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            self.button(win,"Clear all undo history").invoke()
        self.button(win,"Cancel").invoke()
        self.assertEqual(v.undo_count,0)
        self.assertEqual(v.data[1]["title"],"keep")
        v.load(newer)
        self.assertEqual(v.undo_count,0)
        self.set_limit(0)
        v.fields["title"].value.set("no history")
        self.close()
        v = self.open()
        self.assertEqual(v.undo_count,0)
        self.assertEqual(v.data[1]["title"],"no history")


if __name__ == "__main__":
    unittest.main()

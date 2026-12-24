"""Regression tests use temporary logs and preferences, never the user's files."""
import json
import os
from datetime import datetime
from pathlib import Path
import runpy
import tempfile
import tkinter as tk
from tkinter import ttk
import unittest
from unittest.mock import patch


SCRIPT = Path(__file__).resolve().parents[1] / "submission-logger.pyw"
DEFAULT_EN = ("Submitted","Under Review","Revision","Major Revision","Minor Revision","Accepted","Rejected")
DEFAULT_ZH = ("已提交","外审中","返修中","大修","小修","已录用","已拒稿")


def descendants(parent):
    for child in parent.winfo_children():
        yield child
        yield from descendants(child)


class ViewerCase(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.viewer = runpy.run_path(str(SCRIPT))["Viewer"]
        self.app = self.viewer.__init__.__globals__
        self.app.update(LOG_DIR=self.root, CONFIG=self.root / "app" / "settings.json",
                        AUTOSAVE_MS=75, enable_drop=lambda *args: None)
        for name in ("showwarning", "showerror", "askyesnocancel"):
            dialog = patch("tkinter.messagebox." + name, side_effect=AssertionError)
            dialog.start()
            self.addCleanup(dialog.stop)
        self.addCleanup(self.destroy)
        self.errors = []
        self.v = None

    def destroy(self):
        if self.v is not None:
            self.v.cancel_timer()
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

    def add_status(self, name, date):
        field, when = self.v.progress[-1]
        field.set(name)
        when.value.set(date)
        return field, when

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

    def set_choices(self, **choices):
        win = self.settings()
        for name, index in choices.items():
            next(w for w in descendants(win) if w.winfo_name() == name).current(index)
        self.button(win, "Save").invoke()
        self.v.update()

    def manage(self):
        win = self.settings()
        tab = next(w for w in descendants(win) if isinstance(w,self.app["StatusManager"]))
        tab.master.select(tab)
        self.v.update()
        return win, tab

    def status_log(self):
        path = self.root / "rename.json"
        path.write_text(json.dumps([
            {"id":"1", "date":"2026-02-01", "journal":"Alpha", "title":"With Editro",
             "备注":"With Editro", "status":[
                 {"name":"With Editro","date":"2026-02-03"},
                 {"name":"With Editor","date":"2026-02-03"},
                 {"name":"With Editro","date":"2026-02-16"}]},
            {"id":"2", "date":"2026-03-03", "journal":"Beta",
             "status":[{"name":"WITH EDITRO","date":"2026-03-06"}]},
            {"id":"2", "date":"2026-04-03", "journal":"Gamma",
             "status":[{"name":"With Editor","date":"2026-04-08"}]},
        ]), "utf8")
        return path

    def select_status(self, manager, name):
        manager.tree.selection_set(str(manager.keys.index(name.casefold())))
        self.v.update()

    def set_autosave(self, enabled):
        win = self.settings()
        checkbox = next(w for w in descendants(win) if w.winfo_name()=="autosave")
        if checkbox.instate(["selected"]) != enabled:
            checkbox.invoke()
        self.button(win, "Save").invoke()
        self.v.update()


class OverviewTests(ViewerCase):
    """Drive the view labels and canvas in temporary, English-by-default windows."""
    def sample(self):
        path = self.root / "overview.json"
        path.write_text(json.dumps([
            {"id":"1", "title":"Night light", "journal":"Alpha", "url":"https://example.org/a",
             "status":[{"name":"submitted","date":"2024-11-07"},
                       {"name":"With Editor","date":"2024-12-29"},
                       {"name":"rejected","date":"2025-01-16"}]},
            {"id":"1", "title":"Night lighting", "journal":"Beta",
             "status":[{"name":"submitted","date":"2025-01-19"},
                       {"name":"Under Review","date":"2025-01-31"}]},
            {"id":"2", "title":"Heat", "journal":"Alpha", "date":"2025-03-08"}
        ]), "utf8")
        return path

    def toggle(self):
        v = self.v
        before = v.overview
        v.view_toggle.event_generate("<Button-1>", x=8, y=6)
        v.update()
        self.assertNotEqual(v.overview,before)

    def click_at(self,x,y):
        v = self.v
        c = v.canvas
        x, y = int(x-c.canvasx(0)), int(y-c.canvasy(0))
        self.assertTrue(0 <= x < c.winfo_width() and 0 <= y < c.winfo_height(), (x,y))
        for sequence in ("<Motion>","<ButtonPress-1>","<ButtonRelease-1>"):
            c.event_generate(sequence,x=x,y=y)
        v.update()

    def test_toolbar_real_order_labels_and_reopen(self):
        path = self.sample()
        raw = path.read_bytes()
        v = self.open()
        self.assertTrue(self.app["EN"])
        self.assertFalse(v.options["autosave"])
        self.assertEqual((v.view_toggle["text"],v.stats["text"]),("Timeline","Monthly"))
        self.assertIsInstance(v.view_toggle,tk.Label)
        self.assertEqual(str(v.view_toggle["cursor"]),"hand2")
        self.assertLess(v.period.winfo_x(),v.view_toggle.winfo_x())
        self.assertLess(v.view_toggle.winfo_x(),v.stats.winfo_x())
        v.stats.event_generate("<Button-1>")
        v.period.event_generate("<Button-1>")
        v.update()
        self.assertEqual(v.stats["text"],"Daily")
        self.assertRegex(v.period["text"],r"^\d{4}-\d{2}$")
        first = v.period["text"]
        selected = (v.current,v.position)
        self.toggle()
        self.assertEqual(v.period["text"],first)
        self.assertEqual(v.view_toggle["text"],"Overview")
        self.assertFalse(v.stats.winfo_ismapped())
        self.assertEqual((v.current,v.position),selected)
        self.assertEqual(v.mode.get(),2)
        self.assertEqual(v.column_keys,["Alpha","Beta",None])
        self.close()
        v = self.open()
        self.assertTrue(v.overview)
        self.assertEqual(v.view_toggle["text"],"Overview")
        self.assertFalse(v.stats.winfo_ismapped())
        self.assertRegex(v.period["text"],r"^\d{4}-\d{2}$")
        self.toggle()
        self.assertEqual(v.stats["text"],"Daily")
        self.assertTrue(v.stats.winfo_ismapped())
        self.assertLess(v.view_toggle.winfo_x(),v.stats.winfo_x())
        self.assertEqual(path.read_bytes(),raw)

    def test_every_timeline_mode_uses_a_separate_toggle_in_both_languages(self):
        self.log()
        v = self.open()
        for language,labels in enumerate((("Timeline","Overview"),("时间轴","大视图"))):
            if language:
                self.set_choices(language=1)
            for _ in range(3):
                v.stats.event_generate("<Button-1>")
                v.update()
                self.assertEqual(v.view_toggle["text"],labels[0])
                before = v.mode.get(),v.stats["text"],v.empty.get(),v.compact.get()
                self.toggle()
                self.assertEqual(v.view_toggle["text"],labels[1])
                self.assertFalse(v.stats.winfo_ismapped())
                v.next_view()
                self.toggle()
                self.assertEqual(before,(v.mode.get(),v.stats["text"],v.empty.get(),v.compact.get()))
                self.assertTrue(v.stats.winfo_ismapped())
        self.toggle()
        self.assertEqual(v.view_toggle["text"],"大视图")
        win = self.settings()
        next(w for w in descendants(win) if w.winfo_name()=="language").current(0)
        self.button(win,"保存").invoke()
        v.update()
        self.assertEqual(v.view_toggle["text"],"Overview")
        self.assertFalse(v.stats.winfo_ismapped())

    def test_one_cell_across_years_and_click_every_part(self):
        path = self.sample()
        raw = path.read_bytes()
        v = self.open()
        self.toggle()
        c = v.canvas
        self.assertEqual(v.ids,["1","2"])
        self.assertEqual(v.article_titles["1"],"Night lighting")
        self.assertEqual(list(v.cells["1","Alpha"]),[v.targets[0,j][0] for j in range(3)])
        self.assertEqual(len({r for e,r in v.targets.values()}),3)
        rect = v.targets[0,0][1]
        x,y,right,bottom = c.coords(rect)
        labels = [c.itemcget(item,"text") for item in c.find_all() if c.type(item)=="text"]
        for text in ("2024-11-07","2024-12-29","2025-01-16","Alpha","With Editor","Rejected"):
            self.assertIn(text,labels)
        for pos in range(3):
            center = v.line_centers[0,pos]
            for col in (x-2,x+12,x+v.date_width+18,right-2,right+1):
                self.click_at(col,center)
                self.assertEqual((v.current,v.position),(0,pos))
                self.assertEqual(v.fields["journal"].get(),"Alpha")
                self.assertIs(v.active_status,v.progress[pos][0])
                self.assertEqual(c.coords(v.selected),[x-1,y-1,right+1,bottom+1])
                self.assertEqual(self.outline(), self.app["TEAL"])
        self.click_at(right+1,y-2)
        self.assertEqual((v.current,v.position),(0,0))
        self.click_at(x-2,bottom+1)
        self.assertEqual((v.current,v.position),(0,2))
        self.click_at(v.starts[1]+160,v.line_centers[1,1])
        self.assertEqual((v.current,v.position),(1,1))
        self.assertEqual(v.fields["journal"].get(),"Beta")
        self.assertEqual(path.read_bytes(),raw)
        self.assertFalse(v.dirty())

    def test_blank_cells_never_create_phantom_submissions(self):
        path = self.sample()
        initial = path.read_bytes()
        v = self.open()
        self.toggle()
        self.click(v.grid_rects["2","Beta"])
        self.assertTrue(v.draft)
        self.assertEqual(v.fields["id"].get(),"2")
        self.assertEqual(v.fields["journal"].get(),"Beta")
        self.assertEqual(v.progress[0][1].get(),"")
        v.fields["title"].insert(0,"Temporary title")
        self.assertEqual(v.progress[0][0].get(),"Submitted")
        v.fields["title"].delete(0,"end")
        self.assertEqual(v.progress[0][0].get(),"")
        self.assertFalse(v.dirty())
        self.click(v.grid_rects["1",None])
        self.assertEqual(v.fields["id"].get(),"1")
        self.assertEqual(v.fields["journal"].get(),"")
        self.click(v.grid_rects["","Alpha"])
        self.assertEqual(v.fields["id"].get(),"3")
        self.assertEqual(v.fields["journal"].get(),"Alpha")
        self.assertFalse(v.dirty())
        self.click(v.grid_rects["2","Beta"])
        v.fields["title"].insert(0,"Heat")
        v.progress[0][1].value.set("2025-04-02")
        self.assertTrue(v.dirty())
        self.toggle()
        self.assertFalse(v.draft)
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(v.fields["journal"].get(),"Beta")
        self.toggle()
        self.assertEqual(self.outline(), self.app["UNSAVED"])
        self.assertEqual(path.read_bytes(),initial)
        self.assertTrue(v.save_log())
        self.assertEqual(len(json.loads(path.read_bytes())),4)
        self.assertEqual(v.cells["2","Beta"][0].date.date().isoformat(),"2025-04-02")
        self.assertEqual(self.outline(),self.app["TEAL"])

    def test_same_journal_multiple_records_and_dates_keep_identity(self):
        path = self.root/"repeat.json"
        path.write_text(json.dumps([
            {"id":"7","journal":"Alpha","title":"First","date":"2025-03-11",
             "status":[{"name":"With Editor","date":"2025-04-10"},
                       {"name":"With Editor","date":"2025-04-18"}]},
            {"id":"7","journal":"alpha","title":"Second","date":"2025-05-11"},
            {"id":"7","journal":"","title":"No venue","date":"2026-06-11"},
        ]),"utf8")
        v = self.open()
        self.toggle()
        self.assertEqual(v.column_keys,["Alpha","",None])
        self.assertEqual(len({r for e,r in v.targets.values() if e.journal}),1)
        self.assertNotEqual(v.targets[2,0][1],v.targets[0,0][1])
        self.assertIn(("7",None),v.grid_rects)
        x = v.starts[0]+v.widths[0]-8
        self.click_at(x,v.line_centers[1,0])
        self.assertEqual(v.fields["title"].get(),"Second")
        v.fields["title"].value.set("Updated")
        self.click_at(x,v.line_centers[0,2])
        self.assertEqual((v.current,v.position),(0,2))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(v.fields["title"].get(),"First")
        v.canvas.focus_force()
        v.update()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.canvas.event_generate("<Delete>")
            v.update()
        self.assertEqual([s["date"] for s in v.data[0]["status"]],["2025-03-11","2025-04-10"])
        self.assertEqual(v.data[1]["title"],"Updated")
        v.undo()
        self.assertEqual(len(v.data[0]["status"]),3)
        v.redo()
        self.assertEqual(len(v.data[0]["status"]),2)
        self.assertEqual(len(json.loads(path.read_bytes())[0]["status"]),2)

    def test_empty_overview_without_existing_log(self):
        v = self.open()
        self.toggle()
        self.assertEqual(v.column_keys,[None])
        self.assertEqual(len(v.grid_rects),1)
        self.click(v.grid_rects["",None])
        self.assertEqual(v.fields["id"].get(),"1")
        self.assertFalse(v.dirty())
        self.assertFalse(list(self.root.glob("*.json")))
        v.fields["title"].insert(0,"Only a title")
        self.assertTrue(v.save_log())
        self.assertEqual(v.column_keys,["",None])
        self.assertEqual(len(v.cells["1",""]),1)
        v.fields["journal"].value.set("Named")
        self.assertTrue(v.save_log())
        self.assertEqual(v.column_keys,["Named",None])
        self.toggle()
        self.assertIn("Named",[e.journal for e in v.events])


    def test_find_and_click_after_scrolling_both_axes(self):
        path = self.root/"wide.json"
        data = [{"id":str(i),"journal":f"Journal {i:02d}","title":f"Paper {i:02d}",
                 "date":f"2025-{i:02d}-01"} for i in range(1,13)]
        data[0]["status"]=[{"name":"Stage "+str(i),"date":f"2025-01-{i:02d}"} for i in range(2,24)]
        path.write_text(json.dumps(data),"utf8")
        v = self.open()
        self.toggle()
        c = v.canvas
        v.open_find()
        for term, index in (("Stage 23",0),("Paper 12",11),("Stage 2",0),("Paper 09",8)):
            v.query.set(term)
            v.update()
            self.assertEqual(v.current,index)
            if term=="Stage 23":
                self.assertEqual(v.kind,"Stage 23")
            y = v.line_centers[v.current,v.position] - c.canvasy(0)
            self.assertGreater(y,40)
            self.assertLess(y,c.winfo_height())
            left,_,right,_ = c.coords(v.selected)
            self.assertGreaterEqual(left-c.canvasx(0),v.id_width)
            self.assertLessEqual(right-c.canvasx(0),c.winfo_width())
        v.close_find()
        self.assertGreater(c.canvasx(0),0)
        self.assertGreater(c.canvasy(0),0)
        self.click_at(v.starts[8]+v.widths[8]-2,v.line_centers[8,0])
        self.assertEqual((v.current,v.position),(8,0))
        self.click_at(v.starts[7]+14,v.line_centers[8,0])
        self.assertTrue(v.draft)
        self.assertEqual((v.fields["id"].get(),v.fields["journal"].get()),("9","Journal 08"))
        self.assertFalse(v.dirty())
        self.click_at(c.canvasx(0)+20,v.line_centers[8,0])
        self.assertTrue(v.draft)
        self.assertEqual(v.fields["journal"].get(),"Journal 08")
        self.assertFalse(self.errors)

    def test_views_preserve_invalid_edits_and_unsaved_changes(self):
        path = self.sample()
        raw = path.read_bytes()
        v = self.open()
        self.toggle()
        self.click_at(v.starts[0]+120,v.line_centers[0,1])
        v.progress[1][1].value.set("2025-")
        self.toggle()
        self.assertEqual(v.progress[1][1].get(),"2025-")
        self.assertEqual((v.current,v.position),(0,1))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.toggle()
        self.assertEqual(v.progress[1][1].get(),"2025-")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        v.undo()
        self.assertEqual(self.outline(),self.app["TEAL"])
        v.fields["journal"].value.set("Zebra")
        self.click_at(v.starts[1]+135,v.line_centers[1,0])
        self.assertEqual(v.column_keys,["Alpha","Beta","Zebra",None])
        self.assertEqual(v.current,1)
        self.assertEqual(v.fields["journal"].get(),"Beta")
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertEqual(path.read_bytes(),raw)
        self.click_at(v.starts[2]+78,v.line_centers[0,1])
        self.assertEqual(v.fields["journal"].get(),"Zebra")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.toggle()
        self.assertEqual((v.current,v.position),(0,1))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertTrue(v.save_log())
        self.assertEqual(json.loads(path.read_bytes())[0]["journal"],"Zebra")
        self.toggle()
        self.assertEqual(self.outline(),self.app["TEAL"])

    def test_view_specific_dimensions_survive_resize_and_refresh(self):
        self.sample()
        v = self.open()
        v.manual_heights["1"]=124
        v.manual_widths[v.months[0]]=320
        v.id_width=102
        v.redraw_position()
        self.toggle()
        self.assertNotEqual(v.id_width,102)
        self.assertNotEqual(v.row_heights[0],124)
        v.manual_heights["1"]=155
        v.manual_widths["Alpha"]=300
        v.redraw_position()
        v.update()
        self.assertEqual(v.widths[0],300)
        self.assertLess(v.row_min[0],155)
        self.click_at(v.starts[0]+297,v.row_edges[0]-3)
        self.assertEqual((v.current,v.position),(0,2))
        self.toggle()
        self.assertEqual((v.widths[0],v.row_heights[0],v.id_width),(320,124,102))
        self.toggle()
        self.assertEqual((v.widths[0],v.row_heights[0]),(300,155))
        v.refresh()
        v.update()
        self.assertTrue(v.overview)
        self.assertFalse(v.manual_widths)
        self.assertFalse(v.manual_heights)
        self.assertFalse(v.stats.winfo_ismapped())

    def test_overview_switch_shows_new_status_without_writing_until_save(self):
        path = self.sample()
        original = path.read_bytes()
        v = self.open()
        self.add_status("Under Review","2025-03-19")
        self.toggle()
        self.assertEqual((v.current,v.kind),(2,"外审中"))
        self.assertEqual(v.cells["2","Alpha"][-1].date.isoformat()[:10],"2025-03-19")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(path.read_bytes(),original)
        v.undo()
        self.assertFalse(v.dirty())
        self.assertEqual(len(v.cells["2","Alpha"]),1)
        v.redo()
        self.assertEqual(len(v.cells["2","Alpha"]),2)
        self.assertTrue(v.save_log())
        self.assertEqual(json.loads(path.read_bytes())[2]["status"][-1]["name"],"Under Review")
        self.assertEqual(self.outline(),self.app["TEAL"])

    def test_overview_auto_save_insert_and_change_journal(self):
        path = self.sample()
        v = self.open()
        self.set_autosave(True)
        self.toggle()
        self.click(v.grid_rects["2","Beta"])
        raw = path.read_bytes()
        self.wait()
        self.assertEqual(path.read_bytes(),raw)
        v.fields["title"].insert(0,"Heat")
        self.wait()
        self.assertEqual(json.loads(path.read_bytes())[-1]["journal"],"Beta")
        self.assertEqual(v.current,3)
        v.fields["journal"].value.set("Coastal")
        self.wait()
        self.assertEqual(v.column_keys,["Alpha","Beta","Coastal",None])
        self.assertEqual(v.current,3)
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertEqual(json.loads(path.read_bytes())[-1]["journal"],"Coastal")
        self.assertIn(("2","Beta"),v.grid_rects)

    def test_header_menu_has_no_time_filters_in_overview(self):
        from types import SimpleNamespace
        self.log()
        v = self.open()
        event = SimpleNamespace(widget=v.canvas,x=100,y=12,x_root=120,y_root=50)
        def names():
            with patch.object(v.menu,"tk_popup"):
                v.popup(event)
            return [v.menu.entrycget(i,"label") for i in range(v.menu.index("end")+1)]
        self.assertIn("Show empty columns",names())
        self.toggle()
        self.assertNotIn("Show empty columns",names())
        self.assertNotIn("Compact empty columns",names())
        self.assertIn("Export to Excel",names())
        self.toggle()
        self.assertIn("Compact empty columns",names())

    def test_export_preserves_one_cell_per_pair_with_full_dates(self):
        try:
            from openpyxl import load_workbook
        except ImportError:
            self.skipTest("optional Excel dependency unavailable")
        path = self.sample()
        initial = path.read_bytes()
        v = self.open()
        self.toggle()
        self.click_at(v.starts[0]+110,v.line_centers[0,1])
        v.fields["title"].value.set("Edited title")
        output = self.root/"matrix.xlsx"
        with patch("tkinter.filedialog.asksaveasfilename",return_value=str(output)) as save:
            v.export()
            self.assertEqual(save.call_args.kwargs["initialfile"],"Submissions_Overview.xlsx")
        self.assertEqual(path.read_bytes(),initial)
        book = load_workbook(output)
        try:
            sheet = book.active
            self.assertEqual(sheet.title, "Overview Submissions")
            self.assertEqual(sheet.freeze_panes,"B2")
            self.assertEqual((sheet.max_row,sheet.max_column),(3,3))
            self.assertEqual([c.value for c in sheet[1]],["Manuscript","Alpha","Beta"])
            self.assertEqual(sheet["B2"].value.splitlines(),[
                "2024-11-07  Submitted","2024-12-29  With Editor","2025-01-16  Rejected"])
            self.assertIn("Edited title",sheet["B2"].comment.text)
            self.assertEqual(sheet["B2"].hyperlink.target,"https://example.org/a")
            self.assertEqual(sheet["C2"].value.splitlines()[-1],"2025-01-31  Under Review")
            self.assertIsNone(sheet["C3"].value)
        finally:
            book.close()


class LoggerTests(ViewerCase):
    def open(self):
        # Exercise the original immediate-write behavior with autosave explicitly on.
        if not self.app["CONFIG"].exists():
            self.app["save_preferences"](dict(self.app["preferences"](),autosave=True))
        return super().open()

    def set_multiple(self, enabled):
        win = self.settings()
        checkbox = next(w for w in descendants(win) if w.winfo_name() == "allow_multiple")
        if checkbox.instate(["selected"]) != enabled:
            checkbox.invoke()
        self.button(win,"Save").invoke()
        self.v.update()

    def check_popup_colors(self, box, colors):
        box.tk.call("ttk::combobox::Post", str(box))
        try:
            self.v.update()
            menu = str(box.tk.call("ttk::combobox::PopdownWindow", str(box))) + ".f.l"
            self.assertEqual(box.tk.call(menu,"size"),len(box["values"]))
            for i, label in enumerate(box["values"]):
                bg, fg = colors(label)
                self.assertEqual(box.tk.call(menu,"get",i),label)
                for option,expected in (("-foreground",fg),("-selectforeground",fg),("-selectbackground",bg)):
                    self.assertEqual(str(box.tk.call(menu,"itemcget",i,option)),expected)
        finally:
            box.tk.call("ttk::combobox::Unpost", str(box))
            self.v.update()

    def test_colored_dropdown_order_and_language_persistence(self):
        path = self.log()
        v = self.open()
        self.add_status("With Editor","2026-03-04")
        self.add_status("Under Review","2026-03-05")
        self.assertTrue(v.leave())
        raw = path.read_bytes()
        win,manager = self.manage()
        self.select_status(manager,"With Editor")
        for _ in range(6):
            manager.up.invoke()
        self.assertEqual(manager.keys[1],"with editor")
        self.check_popup_colors(manager.name_box,manager.option_colors)
        self.select_status(manager,"Submitted")
        manager.down.invoke()
        self.button(win,"Cancel").invoke()
        self.assertEqual(v.status_choices(),[*DEFAULT_EN,"With Editor"])
        win,manager = self.manage()
        self.select_status(manager,"With Editor")
        for _ in range(7):
            manager.up.invoke()
        self.assertTrue(manager.up.instate(["disabled"]))
        self.assertEqual(manager.keys[0],"with editor")
        self.button(win,"Save").invoke()
        v.update()
        self.assertEqual(v.status_choices(),["With Editor",*DEFAULT_EN])
        self.check_popup_colors(v.progress[-1][0],v.status_colors)
        self.assertEqual([a.get() for a,b in v.progress],
                         ["Submitted","With Editor","Under Review",""])
        self.assertEqual(path.read_bytes(), raw)
        self.set_choices(language=1)
        self.close()
        v = self.open()
        self.assertEqual(v.status_choices(), ["With Editor",*DEFAULT_ZH])
        self.check_popup_colors(v.progress[-1][0],v.status_colors)
        self.assertEqual(path.read_bytes(),raw)
        v.new_record()
        v.fields["journal"].insert(0,"Journal")
        self.assertEqual(v.progress[0][0].get(),"已提交")
        v.undo()

    def test_review_colors_and_fixed_defaults(self):
        path = self.log()
        v = self.open()
        for i,name in enumerate(DEFAULT_EN[1:5],4):
            self.add_status(name,f"2026-03-{i:02d}")
        self.assertTrue(v.leave())
        raw = path.read_bytes()
        win,manager = self.manage()
        for name in ("Submitted","Accepted","Rejected"):
            self.select_status(manager,name)
            self.assertTrue(all(b.instate(["disabled"]) for b in manager.color_buttons))
            with patch("tkinter.colorchooser.askcolor") as ask:
                manager.pick("foreground")
                ask.assert_not_called()
        colors = {}
        for i, name in enumerate(DEFAULT_EN[1:5]):
            self.select_status(manager,name)
            self.assertTrue(manager.remove.instate(["disabled"]))
            self.assertTrue(manager.name_box.instate(["disabled"]))
            self.assertTrue(all(b.instate(["!disabled"]) for b in manager.color_buttons))
            bg, fg = f"#e{i}ebfa", f"#1{i}4488"
            colors[name] = bg, fg
            with patch("tkinter.colorchooser.askcolor",side_effect=[(None,fg),(None,bg)]):
                manager.color_buttons[0].invoke()
                manager.color_buttons[1].invoke()
            self.assertEqual(manager.samples[0]["fg"],fg)
            self.assertEqual(manager.samples[0]["bg"],bg)
        self.button(win,"Save").invoke()
        v.update()
        self.assertEqual(path.read_bytes(),raw)
        for a,b in v.progress[1:-1]:
            self.assertEqual(str(a["foreground"]),colors[a.get()][1])
            self.assertEqual(str(b["foreground"]),colors[a.get()][1])
        for event, rect in v.targets.values():
            if event.kind in self.app["EDITABLE_STATUSES"]:
                self.assertEqual(v.canvas.itemcget(rect,"fill"),colors[self.app["EVENT_NAMES"][event.kind]][0])
        self.check_popup_colors(v.progress[-1][0],v.status_colors)
        self.close()
        v = self.open()
        for en,zh in zip(DEFAULT_EN,DEFAULT_ZH):
            expected = colors[en] if en in colors else self.app["COLORS"][self.app["status_kind"](en)]
            self.assertEqual(v.status_colors(zh),expected)
        win,manager = self.manage()
        self.select_status(manager,"Under Review")
        manager.reset()
        self.button(win,"Save").invoke()
        self.assertEqual(v.status_colors("Under Review"),self.app["COLORS"]["外审中"])
        self.assertEqual(v.status_colors("大修"),colors["Major Revision"])

    def test_repeat_submitted_default_and_single_card_deletion(self):
        path = self.log()
        v = self.open()
        win = self.settings()
        self.assertTrue(next(w for w in descendants(win) if w.winfo_name()=="allow_multiple").instate(["selected"]))
        self.button(win,"Cancel").invoke()
        self.add_status("Submitted","2026-03-08")
        self.wait()
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertEqual([s["date"] for s in json.loads(path.read_bytes())[1]["status"]],
                         ["2026-03-03","2026-03-08"])
        self.close()
        v = self.open()
        self.click(next(r for e,r in v.targets.values() if e.index==1 and e.position==1))
        v.canvas.focus_force()
        v.update()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.delete_card(None)
        self.assertEqual(len(v.data),2)
        self.assertEqual(len(v.data[1]["status"]),1)
        v.undo()
        self.assertEqual(len(v.data[1]["status"]),2)
        v.redo()
        self.assertEqual(len(v.data[1]["status"]),1)

    def test_multiple_off_prevents_repeats_and_can_reenable_with_pending_input(self):
        path = self.log()
        v = self.open()
        self.set_multiple(False)
        self.close()
        v = self.open()
        self.assertFalse(v.options["allow_multiple"])
        raw = path.read_bytes()
        self.add_status("已提交","2026-03-20")
        self.assertFalse(v.leave(quiet=True))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(path.read_bytes(),raw)
        self.set_multiple(True)
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertEqual(v.data[1]["status"][-1],{"name":"submitted","date":"2026-03-20"})
        self.set_multiple(False)
        self.close()
        v = self.open()
        self.assertEqual(len(v.data[1]["status"]),2)
        v.fields["title"].insert(0,"Still editable")
        self.assertTrue(v.leave())
        self.add_status("Submitted","2026-03-21")
        self.assertFalse(v.leave(quiet=True))
        v.undo()
        self.assertEqual(v.fields["title"].get(),"Still editable")

    def test_multiple_off_allows_resubmission_after_a_decision(self):
        path = self.log()
        v = self.open()
        self.set_multiple(False)
        raw = path.read_bytes()
        v.new_record()
        v.fields["id"].value.set("2")
        v.fields["journal"].value.set("Gamma")
        v.progress[0][1].value.set("2026-03-09")
        self.assertFalse(v.leave(quiet=True))
        self.assertEqual(path.read_bytes(),raw)
        v.undo()
        self.click(self.card(1))
        self.add_status("Rejected","2026-03-10")
        self.assertTrue(v.leave())
        v.new_record()
        v.fields["id"].value.set("2")
        v.fields["journal"].value.set("Gamma")
        v.progress[0][1].value.set("2026-03-09")
        self.assertFalse(v.leave(quiet=True))
        v.progress[0][1].value.set("2026-03-10")
        self.assertTrue(v.leave())
        self.assertEqual(v.data[-1]["journal"],"Gamma")
        self.assertEqual(len(v.data),3)
        v.fields["title"].value.set("Edit")
        self.assertTrue(v.leave())
        v.undo()
        v.redo()
        self.assertEqual(v.data[-1]["title"],"Edit")

    def test_existing_parallel_records_remain_editable_while_off(self):
        self.status_log()
        v = self.open()
        self.set_multiple(False)
        v.fields["title"].value.set("Corrected title")
        self.assertTrue(v.leave())
        self.add_status("Rejected","2026-04-16")
        self.assertTrue(v.leave())
        self.assertEqual(len(v.data),3)
        self.assertEqual(v.data[-1]["status"][-1]["name"],"rejected")
    def test_status_rename_all_records_preserves_dates_colors_and_other_logs(self):
        other = self.status_log().rename(self.root/"other.json")
        original = other.read_bytes()
        os.utime(other,(1000,1000))
        path = self.status_log()
        v = self.open()
        v.open_find()
        v.query.set("2026-03-06")
        self.assertEqual(v.current,1)
        v.close_find()
        win,manager = self.manage()
        self.select_status(manager,"With Editro")
        with patch("tkinter.colorchooser.askcolor",return_value=(None,"#654321")):
            manager.pick("foreground")
        manager.new_name.set("  Editor Assigned  ")
        manager.rename_button.invoke()
        self.assertIn("editor assigned",manager.keys)
        self.assertNotIn("with editro",manager.keys)
        self.assertEqual(path.read_bytes(),original)
        self.button(win,"Save").invoke()
        saved = json.loads(path.read_bytes())
        self.assertEqual([s["name"] for s in saved[0]["status"]],
                         ["submitted","Editor Assigned","With Editor","Editor Assigned"])
        self.assertEqual(saved[1]["status"][1],{"name":"Editor Assigned","date":"2026-03-06"})
        self.assertEqual(saved[0]["title"],"With Editro")
        self.assertEqual(saved[0]["备注"],"With Editro")
        self.assertEqual(saved[2]["status"][1]["name"],"With Editor")
        self.assertEqual(v.current,1)
        self.assertEqual(v.progress[1][0].get(),"Editor Assigned")
        self.assertEqual(v.kind,"Editor Assigned")
        self.assertEqual(v.undo_count,1)
        self.assertEqual(v.status_colors("Editor Assigned")[1],"#654321")
        self.assertEqual(other.read_bytes(),original)
        self.close()
        v = self.open()
        self.assertNotIn("With Editro",v.status_choices())
        self.assertEqual(v.status_colors("Editor Assigned")[1],"#654321")
        v.undo()
        self.assertEqual(v.data[1]["status"][1]["name"],"WITH EDITRO")
        self.assertIn("with editro",v.palette)
        self.assertNotIn("editor assigned",v.palette)
        v.redo()
        self.assertEqual(v.data,saved)
        self.assertEqual(v.status_colors("Editor Assigned")[1],"#654321")
        self.assertNotIn("with editro",v.palette)
        self.assertEqual(other.read_bytes(),original)

    def test_status_merge_uses_existing_color_and_collapses_only_same_day(self):
        path = self.status_log()
        v = self.open()
        original = v.data
        win,manager = self.manage()
        self.select_status(manager,"With Editor")
        with patch("tkinter.colorchooser.askcolor",side_effect=[(None,"#285B80"),(None,"#D5EAFB")]):
            manager.pick("foreground")
            manager.pick("background")
        self.v.update()
        self.select_status(manager,"With Editro")
        manager.name_box.set("with editor")
        self.assertEqual(manager.rename_button["text"],"Merge")
        manager.rename_button.invoke()
        self.button(win,"Save").invoke()
        self.assertEqual(v.status_choices(),[*DEFAULT_EN,"With Editor"])
        self.assertEqual(v.status_colors("With Editor"),("#d5eafb","#285b80"))
        self.assertEqual(v.data[0]["status"][1:],[
            {"name":"With Editor","date":"2026-02-03"},
            {"name":"With Editor","date":"2026-02-16"}])
        self.assertEqual(v.data[1]["status"][1]["name"],"With Editor")
        saved = json.loads(path.read_bytes())
        for e,rect in v.targets.values():
            if e.kind=="With Editor":
                self.assertEqual(v.canvas.itemcget(rect,"fill"),"#d5eafb")
        v.undo()
        self.assertEqual(v.data,original)
        self.assertIn("with editro",v.palette)
        v.redo()
        self.assertEqual(v.data,saved)
        self.assertNotIn("with editro",v.palette)
        self.assertEqual(v.status_colors("With Editor"),("#d5eafb","#285b80"))

    def test_seven_choices_language_aliases_and_builtin_merge(self):
        self.status_log()
        v = self.open()
        self.assertEqual(tuple(v.status_choices()[:7]), DEFAULT_EN)
        self.set_choices(language=1)
        self.assertEqual(tuple(v.status_choices()[:7]), DEFAULT_ZH)
        win,manager=self.manage()
        self.select_status(manager,"With Editro")
        self.assertEqual(tuple(manager.name_box["values"][:7]), DEFAULT_ZH)
        manager.name_box.set("外审中")
        self.assertEqual(manager.rename_button["text"],"合并")
        self.button(win,"保存").invoke()
        self.assertEqual(v.data[0]["status"][1]["name"],"Under Review")
        self.assertEqual(v.status_choices().count("外审中"),1)
        self.assertNotIn("with editro",v.palette)
        self.assertNotIn("under review",v.palette)
        self.assertEqual(v.status_colors("外审中"),v.status_colors("Under Review"))
        v.open_find()
        for text in ("Under Review","外审中"):
            v.query.set(text)
            self.assertEqual(v.find_count["text"],"1 / 2")
            self.assertEqual(v.progress[1][0].get(),"外审中")
        v.close_find()
        for en,zh in zip(DEFAULT_EN,DEFAULT_ZH):
            self.assertEqual(self.app["status_kind"](en),self.app["status_kind"](zh))
            self.assertEqual(v.status_colors(en),v.status_colors(zh))
        self.assertEqual(len({v.status_colors(name) for name in DEFAULT_EN}),7)

    def test_legacy_defaults_are_unique_and_keep_existing_colors(self):
        with self.app["history_db"]() as db:
            db.execute("INSERT INTO status_choices VALUES ('under review','Under Review',134)")
            db.execute("INSERT INTO status_preferences VALUES ('under review','#dbf5eb','#156445',0)")
        path = self.root/"log.json"
        path.write_text(json.dumps([{"id":"1","status":[
            {"name":"投稿","date":"2026-01-01"},{"name":"Under Review","date":"2026-01-02"},
            {"name":"大修","date":"2026-01-04"},{"name":"返修中","date":"2026-01-06"},
            {"name":"Minor Revision","date":"2026-01-10"},{"name":"已录用","date":"2026-01-14"}]}]),"utf8")
        raw=path.read_bytes()
        v = self.open()
        self.assertEqual(path.read_bytes(),raw)
        self.assertEqual(v.status_choices(),list(DEFAULT_EN))
        self.assertEqual(v.status_colors("外审中"),("#dbf5eb","#156445"))
        self.assertEqual([n.get() for n,d in v.progress], [
            "Submitted","Under Review","Major Revision","Revision","Minor Revision","Accepted",""])
        self.assertFalse(v.palette)
        self.assertEqual(v.completed,{0})
        self.set_choices(language=1)
        self.assertEqual([n.get() for n,d in v.progress], ["已提交","外审中","大修","返修中","小修","已录用",""])
        self.assertEqual(path.read_bytes(),raw)

    def test_status_rename_chain_case_change_cancel_and_conflict(self):
        path = self.status_log()
        raw = path.read_bytes()
        v = self.open()
        win,manager = self.manage()
        self.select_status(manager,"With Editro")
        manager.name_box.set("   ")
        self.assertTrue(manager.rename_button.instate(["disabled"]))
        manager.name_box.set("Editor")
        manager.rename_button.invoke()
        v.update()
        manager.name_box.set("EDITOR")
        manager.rename_button.invoke()
        self.button(win,"Cancel").invoke()
        self.assertEqual(path.read_bytes(),raw)
        self.assertNotIn("editor", v.palette)
        win,manager = self.manage()
        self.select_status(manager,"With Editro")
        manager.name_box.set("Editor")
        manager.rename_button.invoke()
        v.update()
        manager.name_box.set("EDITOR")
        manager.rename_button.invoke()
        self.button(win,"Save").invoke()
        self.assertEqual(v.data[1]["status"][1]["name"],"EDITOR")
        self.assertEqual(v.status_choices().count("EDITOR"),1)
        win,manager = self.manage()
        self.select_status(manager,"EDITOR")
        manager.name_box.set("Assigned")
        path.write_text("[]","utf8")
        with patch("tkinter.messagebox.showerror") as alert:
            self.button(win,"Save").invoke()
            alert.assert_called_once()
        self.assertEqual(path.read_bytes(),b"[]")
        self.assertIn("editor",v.palette)
        self.button(win,"Cancel").invoke()

    def test_status_merge_invalid_decision_rolls_back_entire_batch(self):
        path=self.status_log()
        raw=path.read_bytes()
        v=self.open()
        win,manager=self.manage()
        self.select_status(manager,"With Editro")
        manager.name_box.set("Accepted")
        with patch("tkinter.messagebox.showerror") as alert:
            self.button(win,"Save").invoke()
            alert.assert_called_once()
        self.assertEqual(path.read_bytes(),raw)
        self.assertEqual(v.undo_count,0)
        self.button(win,"Cancel").invoke()
        self.close()
        self.assertIn("with editro",self.open().palette)

    def test_custom_status_settings_delete_restore_and_preserve_records(self):
        path = self.log()
        v = self.open()
        win, manager = self.manage()
        self.assertTrue(manager.remove.instate(["disabled"]))
        self.assertEqual(manager.keys, list(self.app["DEFAULT_KEYS"]))
        self.button(win, "Cancel").invoke()
        self.add_status("With Editro","2026-03-06")
        self.assertTrue(v.leave())
        raw, count = path.read_bytes(), v.undo_count
        win, manager = self.manage()
        self.assertIn("with editro", manager.keys)
        self.select_status(manager,"With Editro")
        manager.remove.invoke()
        self.assertNotIn("with editro",manager.keys)
        self.button(win, "Cancel").invoke()
        self.assertIn("With Editro", v.status_choices())
        win, manager = self.manage()
        self.select_status(manager,"With Editro")
        manager.remove.invoke()
        self.button(win, "Save").invoke()
        self.assertEqual(v.status_choices(), list(DEFAULT_EN))
        self.assertNotIn("With Editro",v.progress[-1][0]["values"])
        self.assertEqual(v.progress[1][0].get(),"With Editro")
        self.assertEqual(v.undo_count, count)
        self.assertEqual(path.read_bytes(), raw)
        v.fields["title"].insert(0,"New")
        self.assertTrue(v.leave())
        self.assertNotIn("With Editro", v.status_choices())
        self.close()
        v = self.open()
        self.assertNotIn("With Editro", v.status_choices())
        self.assertEqual(v.data[1]["status"][1]["name"],"With Editro")
        win, manager = self.manage()
        manager.show_removed.set(True)
        manager.refresh()
        self.assertIn("with editro",manager.keys)
        self.select_status(manager,"With Editro")
        self.assertEqual(manager.remove["text"],"Restore choice")
        manager.remove.invoke()
        self.button(win, "Save").invoke()
        self.assertIn("With Editro",v.progress[-1][0]["values"])

    def test_custom_status_palette_preview_save_reset_and_cancel(self):
        path = self.log()
        v = self.open()
        self.add_status("Review","2026-03-06")
        self.add_status("Review","2026-03-07")
        self.assertTrue(v.leave())
        raw = path.read_bytes()
        original = v.status_colors("Review")
        win, manager = self.manage()
        self.select_status(manager,"Review")
        with patch("tkinter.colorchooser.askcolor",return_value=(None,None)):
            manager.color_buttons[0].invoke()
        self.assertEqual(manager.choices, manager.original)
        with patch("tkinter.colorchooser.askcolor",side_effect=[(None,"#285B80"),(None,"#D5EAFB")]):
            manager.color_buttons[0].invoke()
            manager.color_buttons[1].invoke()
        bg,fg = "#d5eafb","#285b80"
        self.assertEqual(manager.samples[0]["bg"],bg)
        self.assertEqual(manager.samples[1]["bg"],self.app["muted"](bg))
        self.assertEqual(v.status_colors("Review"), original)
        self.button(win, "Save").invoke()
        self.assertEqual(v.status_colors("review"), (bg,fg))
        self.assertEqual(path.read_bytes(),raw)
        for name,date in v.progress[1:3]:
            self.assertEqual(str(name["foreground"]),fg)
            self.assertEqual(str(date["foreground"]),fg)
        for event,rect in v.targets.values():
            if event.kind=="Review":
                self.assertEqual(v.canvas.itemcget(rect,"fill"),bg)
        self.close()
        v = self.open()
        self.assertEqual(v.status_colors("Review"), (bg,fg))
        win, manager = self.manage()
        self.select_status(manager,"Review")
        manager.reset()
        self.button(win, "Cancel").invoke()
        self.assertEqual(v.status_colors("Review"),(bg,fg))
        win, manager = self.manage()
        self.select_status(manager,"Review")
        manager.reset()
        self.button(win, "Save").invoke()
        self.assertEqual(v.status_colors("Review"),original)
        for kind,colors in self.app["COLORS"].items():
            self.assertEqual(v.status_colors(kind),colors)

    def test_decided_fill_is_paler_and_brighter(self):
        def channels(color):
            return [int(color[i:i+2],16) for i in (1,3,5)]
        for bg,fg in (*self.app["COLORS"].values(),self.app["hue_colors"](50)):
            previous = channels(bg)
            current = channels(self.app["muted"](bg))
            self.assertGreater(sum(current),sum(previous))
            self.assertLess(max(current)-min(current),max(previous)-min(previous))
            self.assertGreater(max(current)-min(current),8)

    def test_settings_write_failure_does_not_apply_removal(self):
        self.log()
        v = self.open()
        self.add_status("Editorial Check","2026-04-03")
        self.assertTrue(v.leave())
        win, manager = self.manage()
        self.select_status(manager,"Editorial Check")
        manager.remove.invoke()
        with patch("os.replace",side_effect=PermissionError),patch("tkinter.messagebox.showerror") as alert:
            self.button(win, "Save").invoke()
            alert.assert_called_once()
        self.button(win, "Cancel").invoke()
        self.assertIn("Editorial Check", v.status_choices())
        self.close()
        self.assertIn("Editorial Check",self.open().status_choices())

    def test_saved_redo_shortcut_reopen_and_new_branch(self):
        path = self.log()
        v = self.open()
        for text in ("First","Second","Third"):
            v.fields["title"].value.set(text)
            self.assertTrue(v.leave())
        v.undo()
        v.undo()
        self.assertEqual((v.undo_count, v.redo_count),(1,2))
        self.close()
        v = self.open()
        title = v.fields["title"]
        title.focus_force()
        v.update()
        title.event_generate("<Control-Shift-Z>")
        v.update()
        self.assertEqual(json.loads(path.read_bytes())[1]["title"],"Second")
        self.assertEqual((v.undo_count,v.redo_count),(2,1))
        v.open_find()
        v.update()
        v.find_entry.event_generate("<Control-Shift-Z>")
        self.assertEqual(v.data[1]["title"],"Second")
        v.close_find()
        v.redo()
        self.assertEqual(v.data[1]["title"],"Third")
        v.undo()
        v.fields["title"].value.set("New branch")
        v.redo()
        self.assertEqual(v.fields["title"].get(),"New branch")
        self.assertTrue(v.leave())
        self.assertEqual(v.redo_count,0)
        v.redo()
        self.assertEqual(v.data[1]["title"],"New branch")

    def test_redo_new_record_delete_and_restore_order(self):
        v = self.open()
        v.fields["journal"].value.set("Alpha")
        self.assertTrue(v.leave())
        raw = v.path.read_bytes()
        v.undo()
        self.assertEqual(v.data,[])
        v.redo()
        self.assertEqual(v.path.read_bytes(),raw)
        v.new_record()
        v.fields["journal"].value.set("Beta")
        self.assertTrue(v.leave())
        v.commit(0,None)
        v.undo()
        self.assertEqual([d["journal"] for d in v.data],["Alpha","Beta"])
        v.redo()
        self.assertEqual([d["journal"] for d in v.data],["Beta"])
        v.undo()
        v.undo()
        v.redo()
        v.redo()
        self.assertEqual([d["journal"] for d in v.data],["Beta"])

    def test_redo_pending_draft_invalid_input_and_status(self):
        v = self.open()
        v.fields["journal"].value.set("New")
        self.add_status("With Editor","not a date")
        k,value = v.pairs[-1]
        k.insert(0,"Editor")
        value.insert(0,"Chen")
        pending = v.snapshot()
        v.undo()
        self.assertIsNone(v.path)
        v.fields["journal"].focus_force()
        v.update()
        v.fields["journal"].event_generate("<Control-Shift-Z>")
        v.update()
        self.assertEqual(v.snapshot(),pending)
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.wait()
        self.assertIsNone(v.path)
        v.progress[1][1].value.set(datetime.now().date().isoformat())
        self.assertTrue(v.leave())
        v.fields["title"].value.set("Pending text")
        v.undo()
        v.undo()
        self.assertEqual(v.data,[])
        v.redo()
        self.assertEqual(v.data[0]["title"],"")
        v.redo()
        self.assertEqual(v.fields["title"].get(),"Pending text")
        self.wait()
        self.assertEqual(v.data[0]["title"],"Pending text")

    def test_redo_history_scopes_failure_and_external_change(self):
        other = self.log("other.json")
        os.utime(other,(1000,1000))
        path = self.log()
        v = self.open()
        v.fields["title"].value.set("Test")
        self.assertTrue(v.leave())
        v.undo()
        v.load(other)
        self.assertEqual(v.redo_count,0)
        v.load(path)
        self.assertEqual(v.redo_count,1)
        with patch("os.replace",side_effect=PermissionError), patch("tkinter.messagebox.showerror") as alert:
            v.redo()
            alert.assert_called_once()
        self.assertEqual(v.redo_count,1)
        v.redo()
        self.assertEqual(v.data[1]["title"],"Test")
        v.undo()
        path.write_text("[]","utf8")
        with patch("tkinter.messagebox.showerror") as alert:
            v.redo()
            alert.assert_called_once()
        self.assertEqual(path.read_bytes(),b"[]")
        v.refresh()
        self.assertEqual((v.undo_count,v.redo_count),(0,0))

    def test_redo_restores_pending_fields_on_the_right_submission(self):
        self.log()
        v = self.open()
        name, date = self.add_status("With Editor","2026-04-02")
        v.pairs[-1][0].value.set("Editor")
        v.pairs[0][1].value.set("Chen")
        self.assertTrue(v.leave())
        self.click(self.card(0))
        v.fields["title"].value.set("Pending")
        self.add_status("Under Review","2026-04-03")
        v.undo()
        self.click(self.card(1))
        v.redo()
        self.assertEqual(v.current,0)
        self.assertEqual(v.progress[1][0].get(),"Under Review")
        self.assertTrue(v.leave())
        self.assertEqual(v.data[0]["title"],"Pending")
        self.assertNotIn("Editor",v.data[0])
        self.assertEqual(v.data[1]["Editor"],"Chen")

    def test_clear_history_clears_both_stacks_but_keeps_palette(self):
        self.log()
        v = self.open()
        self.add_status("With Editor","2026-03-08")
        self.assertTrue(v.leave())
        v.fields["title"].value.set("Step")
        self.assertTrue(v.leave())
        v.undo()
        self.assertEqual((v.undo_count,v.redo_count),(1,1))
        win = self.settings()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            self.button(win,"Clear all undo history").invoke()
        self.button(win, "Cancel").invoke()
        self.close()
        v = self.open()
        self.assertEqual((v.undo_count,v.redo_count),(0,0))
        self.assertIn("With Editor",v.status_choices())
    def test_empty_dates_auto_submission_and_manual_override(self):
        v = self.open()
        today = datetime.now().date().isoformat()
        self.assertEqual(set(v.fields), {"id","journal","title","url"})
        self.assertEqual(str(v.fields["url"]["foreground"]), "#3354aa")
        for field, text in (("title","test"),("journal","test"),("url","https://example.org/")):
            self.assertEqual([(a.get(),b.get()) for a,b in v.progress], [("","")])
            v.fields[field].insert(0,text)
            self.assertEqual([(a.get(),b.get()) for a,b in v.progress], [("Submitted",today), ("","")])
            v.fields[field].delete(0,"end")
            self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertIsNone(v.path)
        name, date = v.progress[0]
        self.assertIsInstance(name,ttk.Combobox)
        self.assertFalse(name.instate(["readonly"]))
        self.assertEqual(name["values"],DEFAULT_EN)
        name.current(0)
        self.assertEqual(date.get(),today)
        date.value.set("2023-01-01")
        v.fields["journal"].insert(0,"Test")
        self.assertEqual(len(v.progress),2)
        self.assertEqual(date.get(),"2023-01-01")
        for status in ("Rejected","Accepted","Under Review"):
            a,b = v.progress[-1]
            a.set(status)
            self.assertEqual(b.get(), today)
            self.assertEqual(v.progress[-1][1].get(), "")
            a.set("")
            self.assertEqual(b.get(), "")
        self.assertTrue(v.leave())
        self.assertEqual(v.data[0]["status"],[{"name":"submitted","date":"2023-01-01"}])

    def test_dropdown_colors_history_and_per_submission_muting(self):
        log = self.root / "statuses.json"
        log.write_text(json.dumps([
            {"id":"1","journal":"Finished","status":[{"name":"submitted","date":"2024-02-01"},
                {"name":"With Editor","date":"2024-02-03"},{"name":"rejected","date":"2024-02-06"}]},
            {"id":"1","journal":"Open","status":[{"name":"submitted","date":"2024-02-02"},
                {"name":"With Editor","date":"2024-02-07"}]}]),"utf8")
        v = self.open()
        self.assertEqual(v.completed, {0})
        self.assertEqual(v.current,1)
        self.assertIn("With Editor",v.progress[-1][0]["values"])
        palette = v.status_colors("With Editor")
        for event, rect in v.targets.values():
            base, fg = v.status_colors(event.kind)
            actual = v.canvas.itemcget(rect,"fill")
            self.assertEqual(actual, self.app["muted"](base) if event.index==0 else base)
            if event.kind=="With Editor":
                self.assertEqual(fg, palette[1])
        a,b = v.progress[1]
        self.assertEqual(str(a["foreground"]),palette[1])
        self.assertEqual(str(b["foreground"]),palette[1])
        self.assertEqual(str(a.caption["foreground"]),self.app["INK"])
        new,when = self.add_status("Awaiting review","2024-02-10")
        preview = str(new["foreground"])
        self.assertNotEqual(preview,palette[1])
        self.assertTrue(v.leave())
        self.assertEqual(preview, v.status_colors("Awaiting review")[1])
        self.assertIn("Awaiting review",v.progress[-1][0]["values"])
        v.undo()
        self.set_limit(0)
        self.close()
        log.write_text("[]","utf8")
        v = self.open()
        self.assertIn("Awaiting review", v.progress[0][0]["values"])
        self.assertEqual(v.status_colors("Awaiting review")[1],preview)
        self.assertEqual(v.status_colors("with editor"),palette)

    def test_builtin_colors_survive_language_changes(self):
        path = self.root / "bilingual.json"
        path.write_text(json.dumps([
            {"id":"1","date":"2024-01-01","rejection_date":"2024-02-01"},
            {"id":"2","date":"2024-03-01","acceptance_date":"2024-04-01"},
            {"id":"3","date":"2024-05-01"}
        ]), "utf8")
        v = self.open()
        colors = [("Submitted","投稿","#dfedff","#1959a5"),
                  ("Rejected","拒稿","#ffe4e5","#ae3444"),
                  ("Accepted","录用","#d9f5e5","#137349")]
        for en,zh,bg,fg in colors:
            self.assertEqual(v.status_colors(en), (bg,fg))
            self.assertEqual(v.status_colors(zh), (bg,fg))
        for language in (0,1):
            if language:
                self.set_choices(language=1)
            for row,rect in v.targets.values():
                v.show(row,rect)
                en,zh,bg,fg = next(item for item in colors if item[1]==row.kind)
                status,date = v.progress[row.position]
                self.assertEqual(status.get(), (en,DEFAULT_ZH[DEFAULT_EN.index(en)])[language])
                self.assertEqual(str(status["foreground"]),fg)
                self.assertEqual(str(date["foreground"]),fg)
                expected = self.app["muted"](bg) if row.index<2 else bg
                self.assertEqual(v.canvas.itemcget(rect,"fill"),expected)
        self.assertFalse(v.palette)
        self.assertEqual(v.undo_count,0)

    def test_starting_corner_and_wheel_directions(self):
        path = self.root / "many.json"
        data = [{"id":str(i),"date":f"2026-{i:02d}-01"} for i in range(1,13)]
        data[-1]["id"] = "103"
        path.write_text(json.dumps(data), "utf8")
        v = self.open()
        for corner in (3,0,1,2,3):
            c = v.canvas
            x = c.canvasx(0)
            y = c.canvasy(0)
            if corner % 2:
                self.assertAlmostEqual(x+c.winfo_width(),v.starts[-1],delta=1)
            else:
                self.assertEqual(x,0)
            if corner >= 2:
                self.assertAlmostEqual(y+c.winfo_height(),v.row_edges[-2],delta=1)
                self.assertEqual(v.fields["id"].get(), "103")
            else:
                self.assertEqual(y,0)
                self.assertEqual(v.fields["id"].get(), "1")
            if corner == 3 and v.options.get("horizontal_wheel") is False:
                break
            if corner==3:
                c.event_generate("<MouseWheel>",delta=-120)
                self.assertGreater(c.canvasx(0),x)
                self.assertEqual(c.canvasy(0),y)
                c.event_generate("<Control-MouseWheel>",delta=-120)
                self.assertGreater(c.canvasy(0),y)
            self.set_choices(open_at=(corner+1)%4, wheel=int(corner==2))
            self.close()
            v = self.open()
        c.event_generate("<MouseWheel>",delta=120)
        self.assertLess(c.canvasy(0),y)
        self.assertEqual(c.canvasx(0),x)
        c.event_generate("<Control-MouseWheel>",delta=120)
        self.assertLess(c.canvasx(0),x)
        dropdown=v.progress[0][0]
        dropdown.event_generate("<MouseWheel>",delta=-120)
        self.assertEqual(dropdown.get(),"Submitted")
        self.assertEqual(v.undo_count,0)

    def test_short_log_hides_spare_cells_until_scroll(self):
        self.log()
        v = self.open()
        c = v.canvas
        for tag in ("insert_column","insert_row"):
            self.assertTrue(all(c.itemcget(item,"state")=="hidden" for item in c.find_withtag(tag)))
        c.event_generate("<MouseWheel>",delta=-120)
        for tag in ("insert_column","insert_row"):
            self.assertTrue(all(c.itemcget(item,"state")!="hidden" for item in c.find_withtag(tag)))
        v.open_at_corner()
        v.new_record()
        self.assertEqual(c.itemcget(v.plus_rect,"state"),"normal")

    def test_layout_change_reflows_cards_and_excel(self):
        self.log()
        v = self.open()
        self.add_status("Rejected","2026-03-09")
        self.assertTrue(v.leave())
        self.assertEqual(v.completed,{1})
        def boxes():
            return [v.canvas.coords(rect) for e,rect in v.targets.values() if e.index==1]
        first, second = boxes()
        self.assertEqual(first[1], second[1])
        self.assertLess(first[2], second[0])
        self.assertEqual(v.widths[2],360)
        self.click(next(rect for e,rect in v.targets.values() if e.kind=="拒稿"))
        self.assertEqual(v.kind,"拒稿")
        try:
            from openpyxl import load_workbook
        except ImportError:
            load_workbook = None
        def check_excel(cell):
            if not load_workbook:
                return
            v.write_excel(self.root/"cards.xlsx")
            wb = load_workbook(self.root/"cards.xlsx")
            try:
                sheet = wb.active
                self.assertIn("Submitted", sheet["D3"].value)
                self.assertIn("Rejected",sheet[cell].value)
                self.assertEqual(sheet[cell].fill.fgColor.rgb[2:],self.app["muted"](self.app["COLORS"]["拒稿"][0])[1:].upper())
            finally:
                wb.close()
        check_excel("E3")
        self.set_choices(cards=1)
        first, second = boxes()
        self.assertEqual(first[0],second[0])
        self.assertLess(first[3],second[1])
        self.assertEqual(v.kind,"拒稿")
        check_excel("D4")
        self.close()
        v = self.open()
        self.assertFalse(v.options["horizontal_cards"])
        self.assertEqual(boxes()[0][0],boxes()[1][0])
        v.progress[1][0].set("")
        self.assertTrue(v.leave())
        self.assertEqual(v.completed,set())

    def test_trailing_period_with_gaps_and_calendar_boundaries(self):
        timeline = self.app["timeline"]
        dates = [(datetime(2024, 2, 28),), (datetime(2024, 12, 31),)]
        for show_empty in (False, True):
            for mode, expected in enumerate(("2025", "2025.01", "2025.01.01")):
                labels = timeline(dates, mode, show_empty)
                self.assertEqual(labels[-1], expected)
                self.assertEqual(labels.count(expected), 1)
                self.assertEqual(len(timeline([], mode, show_empty)), 2)
            self.assertEqual(timeline(dates[:1], 2, show_empty)[-1], "2024.02.29")
        self.assertEqual(timeline(dates, 1, False), ["2024.02", "2024.12", "2025.01"])
        self.assertEqual(len(timeline(dates, 1)), 12)

    def test_trailing_cell_is_clickable_in_all_views(self):
        self.log()
        v = self.open()
        for mode, label in enumerate(("2027", "2026.04", "2026.03.04")):
            for gaps in (True, False):
                v.mode.set(mode)
                v.empty.set(gaps)
                v.compact.set(True)
                v.draw(focus=0)
                v.canvas.xview_moveto(1)
                v.update()
                self.assertEqual(v.months[-1], label)
                self.assertEqual(v.widths[-1], 180)
                self.assertTrue(all((ident, label) not in v.cells for ident in v.ids))
                rect = next(r for r,cell in v.empty_cells.items() if cell == ["1", label])
                self.click(rect)
                self.assertTrue(v.draft)
                self.assertEqual(v.fields["id"].get(), "1")
                self.assertEqual(v.undo_count, 0)

    def test_inline_progress_sort_save_and_search(self):
        path = self.log()
        v = self.open()
        name, date = v.progress[-1]
        name.insert(0, "With Editor")
        self.assertEqual(len(v.progress), 3)
        self.assertEqual(self.outline(), self.app["UNSAVED"])
        name.focus_force()
        v.update()
        name.event_generate("<Return>")
        self.assertIs(v.focus_get(), date)
        date.value.set("2026.5.7")
        date.event_generate("<Return>")
        self.assertIs(v.focus_get(), v.progress[-1][0])
        self.wait()
        self.assertEqual(self.outline(), self.app["TEAL"])
        self.assertEqual((v.kind,v.position), ("With Editor",1))
        self.assertEqual(v.months[-1], "2026.06")
        earlier, when = v.progress[-1]
        earlier.insert(0, "等待初审")
        when.value.set("2026-04-02")
        v.pairs[-1][0].insert(0,"备注")
        v.pairs[0][1].insert(0,"测试")
        self.assertTrue(v.leave())
        self.assertEqual((v.kind,v.position), ("等待初审",1))
        self.add_status("Accepted", "2026-06-01")
        self.assertTrue(v.leave())
        expected = [{"name":"submitted", "date":"2026-03-03"},
                    {"name":"等待初审", "date":"2026-04-02"},
                    {"name":"With Editor", "date":"2026-05-07"},
                    {"name":"accepted", "date":"2026-06-01"}]
        saved = json.loads(path.read_bytes())[1]
        self.assertEqual(saved["status"], expected)
        self.assertEqual(saved["备注"], "测试")
        self.assertFalse(set(saved) & set(self.app["LEGACY_DATES"]))
        self.assertEqual(len(v.data), 2)
        self.close()
        v = self.open()
        self.assertEqual(v.data[1], saved)
        self.assertEqual(len(v.progress),5)
        self.assertEqual(v.progress[1][0].get(), "等待初审")
        self.assertEqual(v.custom_keys, ["备注"])
        v.open_find()
        v.query.set("WITH ed")
        self.assertEqual((v.current,v.kind,v.position), (1,"With Editor",2))
        self.assertIs(v.active_status, v.progress[2][0])
        v.query.set("2026-04-02")
        self.assertEqual(v.kind, "等待初审")

    def test_repeated_progress_delete_one_undo_and_restore_selection(self):
        path = self.log()
        v = self.open()
        for day in ("2026-03-05", "2026-03-18"):
            self.add_status("With Editor", day)
            self.assertTrue(v.leave())
        self.assertEqual(v.position, 2)
        self.close()
        v = self.open()
        self.assertEqual((v.kind, v.position), ("With Editor", 2))
        self.assertIs(v.active_status, v.progress[2][0])
        v.progress[2][1].value.set("2026-03-04")
        self.assertTrue(v.leave())
        self.assertEqual(v.position, 1)
        v.redraw_position()
        self.assertEqual(v.position, 1)
        later = next(rect for e, rect in v.targets.values() if e.index==1 and e.position==2)
        self.click(later)
        self.assertEqual(v.position, 2)
        v.canvas.focus_force()
        v.update()
        with patch("tkinter.messagebox.askyesno", return_value=True):
            v.delete_card(None)
        remaining = json.loads(path.read_bytes())[1]["status"]
        self.assertEqual([s["date"] for s in remaining], ["2026-03-03", "2026-03-04"])
        v.undo()
        self.assertEqual(len(v.data[1]["status"]), 3)
        self.button(v.progress[1][0].master, "Remove").invoke()
        self.assertTrue(v.leave())
        self.assertEqual(v.data[1]["status"][-1]["date"], "2026-03-05")
        self.assertEqual(len(v.data[1]["status"]), 2)

    def test_parallel_submissions_keep_separate_statuses(self):
        path = self.log()
        v = self.open()
        v.canvas.event_generate("<MouseWheel>",delta=-120)
        self.click(next(r for r,cell in v.empty_cells.items() if cell==["2","2026.04"]))
        v.fields["journal"].value.set("Gamma")
        v.progress[0][1].value.set("2026-03-03")
        self.add_status("Under Review", "2026-04-10")
        self.assertTrue(v.leave())
        self.assertEqual(v.months[-1],"2026.05")
        self.assertEqual(len(v.cells[("2","2026.03")]), 2)
        self.assertEqual(v.ids, ["1", "2"])
        rejected, _ = self.add_status("Rejected","2026-04-20")
        self.assertTrue(v.leave())
        saved = json.loads(path.read_bytes())
        self.assertEqual(saved[1]["journal"], "Beta")
        self.assertEqual(saved[1]["status"], [{"name":"submitted","date":"2026-03-03"}])
        self.assertEqual(saved[2]["journal"], "Gamma")
        self.assertEqual([s["name"] for s in saved[2]["status"]], ["submitted","Under Review","rejected"])
        self.button(rejected.master,"Remove").invoke()
        self.assertTrue(v.leave())
        self.assertEqual([s["name"] for s in v.data[2]["status"]], ["submitted","Under Review"])
        self.assertEqual(v.data[1],saved[1])

    def test_incomplete_progress_never_writes_or_switches(self):
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        for name, date in (("With Editor",""), ("","2026-03-10"), ("With Editor","2026-02-30"),
                           ("With Editor","2026-01-02")):
            a,b = v.progress[-1]
            a.value.set(name)
            b.value.set(date)
            self.assertFalse(v.leave(quiet=True))
            self.assertEqual(path.read_bytes(),raw)
            self.assertEqual(self.outline(), self.app["UNSAVED"])
            v.undo()
            self.assertEqual(len(v.progress), 2)
            self.assertEqual(v.undo_count, 0)
        self.add_status("With Editor", "")
        v.open_find()
        v.query.set("Alpha")
        self.assertEqual(v.current, 1)
        self.assertEqual(path.read_bytes(),raw)

    def test_status_format_validation_and_stable_same_day_order(self):
        parse = self.app["parse"]
        def read(history):
            return parse(json.dumps([{"id":"4","status":history}]).encode())[0][0]
        submitted = {"name":"submitted","date":"2026-05-05"}
        accepted = {"name":"accepted","date":"2026-05-05"}
        custom = {"name":"修改后再审","date":"2026-05-05"}
        self.assertEqual(read([accepted,custom,submitted])["status"], [submitted,custom,accepted])
        self.assertEqual(read([submitted,submitted])["status"],[submitted,submitted])
        for invalid in ([], [custom], [submitted,{"name":3,"date":"2026-05-05"}],
                        [submitted, {"name":"missing date"}], [submitted, accepted, accepted],
                        [submitted, {"name":"With Editor","date":"2026-04-04"}]):
            with self.assertRaises(ValueError):
                read(invalid)

    def test_excel_contains_progress_and_trailing_column(self):
        try:
            from openpyxl import load_workbook
        except ImportError:
            self.skipTest("optional Excel dependency unavailable")
        self.log()
        v = self.open()
        self.add_status("With Editor","2026-04-05")
        self.assertTrue(v.leave())
        output = self.root / "log.xlsx"
        v.write_excel(output)
        wb = load_workbook(output)
        try:
            ws = wb.active
            self.assertEqual(ws["E3"].value,"04.05  With Editor\nBeta")
            self.assertEqual(ws["F1"].value,"2026.05")
            self.assertIsNone(ws["F3"].value)
        finally:
            wb.close()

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
        v.progress[0][1].value.set("2026-04-02")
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
        self.add_status("Accepted", "2026-04-04")
        self.assertTrue(v.leave())
        self.assertEqual(v.data[1]["status"][-1], {"name":"accepted","date":"2026-04-04"})
        self.click(self.card(1))
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.canvas.focus_force()
            v.update()
            v.delete_card(None)
        self.assertEqual(len(v.data),1)
        self.close()
        v = self.open()
        v.undo()
        self.assertEqual(v.data[1]["status"][-1], {"name":"accepted","date":"2026-04-04"})
        v.undo()
        self.assertEqual(v.data[1]["status"], [{"name":"submitted","date":"2026-03-03"}])

    def test_legacy_dates_normalized_on_save_and_undo(self):
        log = self.root / "old.json"
        old = [{"id":"1", "date":"2026-01-01", "拒稿日期":"2026-02-01", "备注":"保留"},
               {"id":"2", "date":"2026-03-01", "录用日期":"2026-04-01"}]
        raw = json.dumps(old, ensure_ascii=False).encode()
        log.write_bytes(raw)
        v = self.open()
        self.assertEqual(log.read_bytes(), raw)
        self.assertEqual(v.progress[1][0].get(), "Accepted")
        self.assertEqual(v.progress[1][1].get(), "2026-04-01")
        self.assertEqual(v.custom_keys, ["备注"])
        v.fields["journal"].insert(0, "Science")
        self.assertTrue(v.leave())
        saved = json.loads(log.read_bytes())
        self.assertEqual(saved[0]["备注"], "保留")
        self.assertEqual(saved[0]["status"], [{"name":"submitted", "date":"2026-01-01"},
                                             {"name":"rejected", "date":"2026-02-01"}])
        self.assertEqual(saved[1]["status"][-1], {"name":"accepted", "date":"2026-04-01"})
        self.assertFalse(any(k in row for k in self.app["LEGACY_DATES"] for row in saved))
        # Simulate an undo entry written by the previous version.
        with self.app["history_db"]() as db:
            db.execute("UPDATE undo SET previous=?", (json.dumps(old[1]),))
        v.undo()
        restored = json.loads(log.read_bytes())[1]
        self.assertNotIn("录用日期", restored)
        self.assertEqual(restored["status"], saved[1]["status"])
        decision = next(box for r,box in v.targets.values() if r[1] == "拒稿")
        self.click(decision)
        v.canvas.focus_force()
        v.update()
        with patch("tkinter.messagebox.askyesno",return_value=True):
            v.delete_card(None)
        self.assertEqual(v.data[0]["status"], saved[0]["status"][:1])
        self.assertEqual(len(v.data), 2)
        v.undo()
        self.assertEqual(v.data[0]["status"], saved[0]["status"])

    def test_conflicting_and_reserved_dates(self):
        old = {"id":"1", "date":"2026-01-02", "拒稿日期":"2026-01-03"}
        parse = self.app["parse"]
        for values in ({"rejection_date":"2026-02-01"}, {"acceptance_date":"2026-04-01"}):
            with self.assertRaises(ValueError):
                parse(json.dumps([dict(old, **values)]).encode())
        equal = dict(old, rejection_date=old["拒稿日期"])
        self.assertNotIn("拒稿日期", parse(json.dumps([equal]).encode())[0][0])
        v = self.open()
        for key in ("拒稿日期", "录用日期", "rejection_date", "acceptance_date", "status"):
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
        self.add_status("Submitted","invalid")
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
        v.progress[0][1].value.set("invalid")
        v.query.set("#5")
        self.assertEqual(v.progress[0][1].get(), "invalid")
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
        self.assertEqual(v.progress[0][0].get(), "已提交")
        self.assertEqual(v.progress[0][0]["values"][:7], DEFAULT_ZH)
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


class ManualSaveTests(ViewerCase):
    def test_custom_hex_preference_survives_discard_without_saving_log(self):
        path = self.status_log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["title"].value.set("Do not save this")
        win,manager = self.manage()
        self.select_status(manager,"With Editor")
        entry = manager.hex_entries["with editor","foreground"]
        entry.value.set("#0055BB")
        self.button(win,"Save").invoke()
        self.assertEqual(v.status_colors("With Editor")[1],"#0055bb")
        self.assertEqual(path.read_bytes(),raw)
        self.assertTrue(v.dirty())
        with patch("tkinter.messagebox.askyesnocancel",return_value=False):
            self.close()
        self.assertEqual(path.read_bytes(),raw)
        self.assertEqual(self.open().status_colors("With Editor")[1],"#0055bb")

    def test_export_uses_working_copy_without_touching_log(self):
        try:
            from openpyxl import load_workbook
        except ImportError:
            self.skipTest("optional Excel dependency unavailable")
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["journal"].value.set("Unsaved journal")
        target = self.root / "review.xlsx"
        with patch("tkinter.filedialog.asksaveasfilename", return_value=str(target)):
            v.export()
        self.assertEqual(path.read_bytes(),raw)
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        book = load_workbook(target)
        try:
            self.assertIn("Unsaved journal",book.active["D3"].value)
        finally:
            book.close()

    def test_delete_last_record_then_cancel_exit_and_save(self):
        path = self.root / "one.json"
        raw = b'[{"id":"1","date":"2026-01-08"}]'
        path.write_bytes(raw)
        v = self.open()
        v.commit(0,None,position=0)
        self.assertTrue(v.dirty())
        self.assertEqual(path.read_bytes(),raw)
        with patch("tkinter.messagebox.askyesnocancel",return_value=None):
            v.close_viewer()
        self.assertTrue(v.save_log())
        self.assertEqual(json.loads(path.read_bytes()),[])
        v.undo()
        self.assertEqual(v.data[0]["id"],"1")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(json.loads(path.read_bytes()),[])

    def test_undo_to_unchanged_legacy_data_avoids_rewrite_or_prompt(self):
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["title"].value.set("temporary")
        self.click(self.card(0))
        v.undo()
        self.assertFalse(v.dirty())
        self.assertTrue(v.save_log())
        self.assertEqual(path.read_bytes(),raw)
        self.close()

    def test_multiple_edits_are_red_until_one_ctrl_s(self):
        path = self.log()
        raw = path.read_bytes()
        modified = path.stat().st_mtime_ns
        v = self.open()
        self.assertFalse(v.options["autosave"])
        win = self.settings()
        checkbox = next(w for w in descendants(win) if w.winfo_name()=="autosave")
        self.assertFalse(checkbox.instate(["selected"]))
        self.button(win,"Cancel").invoke()
        v.fields["title"].insert(0,"Second")
        self.wait()
        self.assertIsNone(v.save_job)
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.click(self.card(0))
        self.assertEqual(self.outline(),self.app["TEAL"])
        v.fields["title"].insert(0,"First")
        self.add_status("Under Review","2026-02-05")
        self.click(self.card(1))
        self.assertEqual(v.fields["title"].get(),"Second")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.click(self.card(0))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        v.redraw_position()
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(path.read_bytes(),raw)
        self.assertEqual(path.stat().st_mtime_ns,modified)
        with self.app["history_db"]() as db:
            self.assertEqual(self.app["history_count"](db,self.app["log_key"](path)),(0,0))
        v.fields["title"].focus_force()
        v.update()
        with patch("os.replace", wraps=os.replace) as replace:
            v.fields["title"].event_generate("<Control-s>")
            v.update()
            self.assertEqual(replace.call_count,1)
        self.assertEqual([d["title"] for d in json.loads(path.read_bytes())],["First","Second"])
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.click(self.card(1))
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.assertFalse(v.dirty())
        self.close()
        self.assertEqual(self.open().undo_count,2)

    def test_close_cancel_discard_or_save_including_invalid_input(self):
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["title"].insert(0,"Edited")
        self.click(self.card(0))
        v.fields["url"].value.set("https:")
        with patch("tkinter.messagebox.askyesnocancel",return_value=None) as ask:
            v.close_viewer()
            ask.assert_called_once()
        self.assertEqual(v.fields["url"].get(),"https:")
        with patch("tkinter.messagebox.askyesnocancel",return_value=True), patch("tkinter.messagebox.showerror") as error:
            v.close_viewer()
            error.assert_called_once()
        self.assertEqual(path.read_bytes(),raw)
        with patch("tkinter.messagebox.askyesnocancel",return_value=False):
            self.close()
        self.assertEqual(path.read_bytes(),raw)
        v = self.open()
        self.assertEqual(v.undo_count,0)
        v.fields["title"].value.set("Kept")
        with patch("tkinter.messagebox.askyesnocancel",return_value=True):
            self.close()
        self.assertEqual(json.loads(path.read_bytes())[1]["title"],"Kept")

    def test_new_log_only_created_on_save(self):
        v = self.open()
        v.fields["journal"].insert(0,"New")
        v.new_record()
        v.fields["journal"].insert(0,"Another")
        self.wait()
        self.assertIsNone(v.path)
        self.assertFalse(list(self.root.glob("*.json")))
        self.assertTrue(v.save_log())
        self.assertTrue(v.path.exists())
        self.assertEqual(len(json.loads(v.path.read_bytes())),2)
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.close()

    def test_manual_undo_redo_delete_reindex_and_discard(self):
        path = self.log()
        v = self.open()
        v.fields["title"].value.set("Before")
        self.assertTrue(v.save_log())
        raw = path.read_bytes()
        v.undo()
        self.assertEqual(v.data[1]["title"],"")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        v.redo()
        self.assertFalse(v.dirty())
        v.fields["title"].value.set("After")
        self.click(self.card(0))
        v.commit(0,None)
        self.assertEqual(v.current,0)
        self.assertEqual(v.fields["title"].get(),"After")
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        v.undo()
        self.assertEqual(self.outline(),self.app["TEAL"])
        self.click(self.card(1))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertEqual(path.read_bytes(),raw)
        with patch("tkinter.messagebox.askyesnocancel",return_value=False):
            self.close()
        v = self.open()
        self.assertEqual((v.undo_count,v.redo_count),(1,0))
        v.undo()
        self.assertTrue(v.save_log())
        self.close()
        v = self.open()
        self.assertEqual((v.undo_count,v.redo_count),(0,1))
        v.redo()
        self.assertTrue(v.save_log())
        self.assertEqual(path.read_bytes(),raw)

    def test_failed_manual_save_never_clears_edits(self):
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["title"].value.set("Not yet saved")
        with patch("os.replace",side_effect=PermissionError), patch("tkinter.messagebox.showerror") as alert:
            self.assertFalse(v.save_log())
            alert.assert_called_once()
        self.assertEqual(path.read_bytes(),raw)
        self.assertTrue(v.dirty())
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertTrue(v.save_log())
        self.assertEqual(self.outline(),self.app["TEAL"])
        v.fields["title"].value.set("Conflict")
        path.write_text("[]","utf8")
        with patch("tkinter.messagebox.showerror") as alert:
            self.assertFalse(v.save_log())
            alert.assert_called_once()
        self.assertEqual(path.read_bytes(),b"[]")
        self.assertEqual(v.fields["title"].get(),"Conflict")
        self.assertTrue(v.dirty())

    def test_search_settings_refresh_and_switch_protect_manual_input(self):
        other = self.log("old.json")
        os.utime(other,(1000,1000))
        path = self.log()
        raw = path.read_bytes()
        v = self.open()
        v.fields["title"].value.set("First edit")
        v.open_find()
        v.query.set("Alpha")
        v.close_find()
        self.assertEqual(v.current,0)
        self.set_choices(cards=1)
        self.assertEqual(path.read_bytes(),raw)
        with patch("tkinter.messagebox.askyesnocancel",return_value=None):
            v.refresh()
            v.load(other)
        self.assertEqual(v.path,path)
        self.assertTrue(v.dirty())
        with patch("tkinter.messagebox.askyesnocancel",return_value=False):
            v.refresh()
        self.assertEqual(path.read_bytes(),raw)
        self.assertFalse(v.dirty())
        v.fields["title"].value.set("Save before switching")
        with patch("tkinter.messagebox.askyesnocancel",return_value=True):
            v.load(other)
        self.assertEqual(v.path,other)
        self.assertEqual(json.loads(path.read_bytes())[1]["title"],"Save before switching")
        self.assertFalse(v.dirty())

    def test_manual_rename_only_persists_on_ctrl_s(self):
        path = self.status_log()
        raw = path.read_bytes()
        v = self.open()
        win,manager = self.manage()
        self.select_status(manager,"With Editro")
        manager.name_box.set("With Editor")
        self.button(win,"Save").invoke()
        self.assertEqual(path.read_bytes(),raw)
        self.assertTrue(v.dirty())
        self.assertNotIn("with editro",v.palette)
        self.click(self.card(0))
        self.assertEqual(self.outline(),self.app["UNSAVED"])
        self.assertTrue(v.save_log())
        self.assertEqual(v.data[1]["status"][1]["name"],"With Editor")
        self.assertNotEqual(path.read_bytes(),raw)
        self.close()
        v = self.open()
        v.undo()
        self.assertIn("with editro",v.palette)
        self.assertTrue(v.dirty())
        with patch("tkinter.messagebox.askyesnocancel",return_value=False):
            self.close()
        self.assertNotIn("with editro",self.open().palette)

    def test_autosave_setting_defaults_off_persists_and_flushes(self):
        path = self.log()
        v = self.open()
        v.fields["journal"].value.set("Manual")
        self.wait()
        self.assertEqual(json.loads(path.read_bytes())[1]["journal"],"Beta")
        self.set_autosave(True)
        self.assertEqual(json.loads(path.read_bytes())[1]["journal"],"Manual")
        self.close()
        v = self.open()
        self.assertTrue(v.options["autosave"])
        v.fields["journal"].value.set("Automatic")
        self.wait()
        self.assertEqual(json.loads(path.read_bytes())[1]["journal"],"Automatic")
        self.set_autosave(False)
        v.fields["journal"].value.set("Manual again")
        self.wait()
        self.assertEqual(json.loads(path.read_bytes())[1]["journal"],"Automatic")
        self.assertTrue(v.save_log())

    def test_click_edit_hex_columns_invalid_codes_scroll_and_persistence(self):
        self.log()
        v = self.open()
        win,manager = self.manage()
        for key in ("submitted","accepted","rejected"):
            self.assertEqual(str(manager.hex_entries[key,"foreground"]["state"]),"readonly")
        fg = manager.hex_entries["under review","foreground"]
        bg = manager.hex_entries["under review","background"]
        self.assertTrue(fg.winfo_ismapped())
        fg.event_generate("<Button-1>", x=8, y=5)
        v.update()
        self.assertTrue(fg.selection_present())
        self.assertEqual(manager.selected_key(),"under review")
        fg.delete(0,"end")
        fg.insert(0,"3354AA")
        bg.delete(0,"end")
        bg.insert(0,"#f0F6ff")
        self.assertEqual(manager.samples[0]["fg"],"#3354aa")
        self.assertEqual(manager.samples[0]["bg"],"#f0f6ff")
        fg.value.set("#12z")
        with patch("tkinter.messagebox.showerror") as alert:
            self.button(win,"Save").invoke()
            alert.assert_called_once()
        self.assertTrue(win.winfo_exists())
        self.assertNotEqual(v.status_colors("Under Review")[1],"#3354aa")
        fg.value.set("#3354aa")
        self.button(win,"Save").invoke()
        self.assertEqual(v.status_colors("Under Review"),("#f0f6ff","#3354aa"))
        self.close()
        v = self.open()
        self.assertEqual(v.status_colors("外审中"),("#f0f6ff","#3354aa"))
        for i in range(8):
            self.add_status("Stage "+str(i),"2026-03-04")
        self.assertTrue(v.save_log())
        win,manager = self.manage()
        manager.tree.yview_moveto(1)
        v.update()
        last = manager.hex_entries["stage 7","foreground"]
        self.assertTrue(last.winfo_ismapped())
        last.value.set("#154e32")
        self.button(win,"Save").invoke()
        self.assertEqual(v.status_colors("Stage 7")[1],"#154e32")


if __name__ == "__main__":
    unittest.main()

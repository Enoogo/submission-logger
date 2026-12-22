import json
import hashlib
import sqlite3
from contextlib import contextmanager
from bisect import bisect_right
import tempfile
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from datetime import datetime, timedelta

LOG_DIR = Path(__file__).resolve().parent
AUTOSAVE_MS = 1000
DEFAULT_UNDO = 50
MAX_UNDO = 1000
SAVE_ERRORS = (ValueError, OSError, sqlite3.Error)


EN = True
TRANSLATIONS = {
    '打开日志': 'Open log',
    '请一次拖入一个 JSON 日志文件': 'Drop one JSON log file at a time.',
    '显示空列': 'Show empty columns',
    '压缩空列': 'Compact empty columns',
    '刷新': 'Refresh',
    '导出为 Excel': 'Export to Excel',
    '设置': 'Settings',
    '需要 JSON 数组': 'Expected a JSON array.',
    '请填写 ID、日期、期刊和标题': 'Enter the ID, date, journal and title.',
    '链接应以 http:// 或 https:// 开头': 'The URL must start with http:// or https://.',
    '同一次投稿只能选择一种结果': 'Select only one outcome per submission.',
    '结果日期不能早于投稿日期': 'The decision date cannot precede the submission date.',
    '文件已被其他程序修改，请先刷新，避免覆盖。': 'The file has changed. Refresh before saving.',
    '投稿日期': 'Submitted',
    '期刊': 'Journal',
    '标题': 'Title',
    '链接': 'URL',
    '拒稿日期': 'Rejection date',
    '录用日期': 'Acceptance date',
    '打开页面': 'Open page',
    '查找': 'Find',
    '无匹配': 'No matches',
    '请先保存': 'Save first',
    '撤回步数': 'Undo steps',
    '清空所有撤回历史': 'Clear all undo history',
    '清空所有日志的撤回记录？日志内容不会改变，此操作无法撤销。': 'Clear undo history for all logs? Your submissions will stay intact. This cannot be undone.',
    '撤回步数须为 0 到 1000 的整数。': 'Enter a whole number from 0 to 1000.',
    '无法读取撤回历史': 'Could not read undo history',
    '无法撤回': 'Could not undo',
    '撤回历史已更改，请刷新日志。': 'Undo history has changed. Refresh the log.',
    '请填写 ID 和投稿日期。': 'Enter an ID and submission date.',
    '日期格式应为 YYYY-MM-DD。': 'Use YYYY-MM-DD for dates.',
    '请修正输入，或按 Ctrl+Z 撤回尚未写入的修改。': 'Correct the entry or press Ctrl+Z to undo the pending edits.',
    '已拒稿': 'Rejected',
    '已录用': 'Accepted',
    '删除本次投稿及关联的结果记录': 'Delete this submission and its outcome',
    '确认删除': 'Confirm deletion',
    '未删除': 'Deletion failed',
    '视图默认值': 'View defaults',
    '日视图': 'Daily',
    '月视图': 'Monthly',
    '年视图': 'Yearly',
    '右键菜单': 'Context menu',
    '勾选全局，否则仅列标题': 'Unchecked items appear only on headers',
    '全局': 'Global',
    '固定行标题（左侧 ID）': 'Freeze row headers (IDs)',
    '固定列标题（顶部日期）': 'Freeze column headers (dates)',
    '删除前确认': 'Confirm before deleting',
    '设置未保存': 'Could not save settings',
    '取消': 'Cancel',
    '保存': 'Save',
    '导出': 'Export',
    '导出失败': 'Export failed',
    '请选择 .xlsx 文件名': 'Choose an .xlsx file name.',
    '超过 Excel 列数限制，请隐藏空列或切换视图': 'Too many columns for Excel. Hide empty columns or change the view.',
    '更改结果': 'Change outcome',
    '取消标记': 'Clear outcome',
    '未保存': 'Could not save',
    '投稿日志': 'Submission logs',
    '所有文件': 'All files',
    '无法读取日志': 'Could not open log',
    '稿件 ID': 'ID',
    '请填写 http:// 或 https:// 链接': 'Enter an http:// or https:// URL.',
    '移除': 'Remove',
    '自定义字段名不能为空或重复': 'Custom field names must be unique and cannot be empty.',
    '语言': 'Language',
}


def tr(text):
    return TRANSLATIONS.get(text,text) if EN else text


def enable_drop(button, load):
    if os.name != "nt":
        return
    import ctypes as ct
    ptr, word, num = ct.c_void_p, ct.c_size_t, ct.c_uint
    shell, common = ct.windll.shell32, ct.windll.comctl32
    callback = ct.WINFUNCTYPE(ct.c_ssize_t, ptr, num, word, ct.c_ssize_t, word, word)
    common.SetWindowSubclass.argtypes = [ptr, callback, word, word]
    common.DefSubclassProc.argtypes = [ptr, num, word, ct.c_ssize_t]
    common.DefSubclassProc.restype = ct.c_ssize_t
    shell.DragAcceptFiles.argtypes = [ptr, ct.c_int]
    shell.DragQueryFileW.argtypes = [ptr, num, ct.c_wchar_p, num]
    shell.DragFinish.argtypes = [ptr]

    pending = []
    common.RemoveWindowSubclass.argtypes = [ptr, callback, word]

    def poll():
        if pending and button.grab_current() is None:
            path = pending[-1]
            pending.clear()
            if path and path.suffix.lower() == ".json":
                load(path)
            else:
                messagebox.showwarning(tr("打开日志"), tr("请一次拖入一个 JSON 日志文件"))
        button.drop_timer = button.after(120, poll)

    @callback
    def handler(hwnd, msg, wp, lp, ident, data):
        if msg == 0x82:
            common.RemoveWindowSubclass(hwnd, handler, 1)
        if msg != 0x233:  # WM_DROPFILES
            return common.DefSubclassProc(hwnd, msg, wp, lp)
        try:
            if shell.DragQueryFileW(wp, 0xffffffff, None, 0) != 1:
                pending.append(None)
            else:
                size = shell.DragQueryFileW(wp, 0, None, 0) + 1
                buf = ct.create_unicode_buffer(size)
                shell.DragQueryFileW(wp, 0, buf, size)
                pending.append(Path(buf.value))
        finally:
            shell.DragFinish(wp)
        return 0

    parent = ct.windll.user32.GetParent
    parent.argtypes = [ptr]
    parent.restype = ptr
    hwnd = button.drop_hwnd = parent(button.winfo_id()) or button.winfo_id()
    button.drop_handler = handler
    if common.SetWindowSubclass(hwnd, handler, 1, 0):
        button.drop_timer = button.after(120, poll)
        button.bind("<Destroy>",lambda e: button.after_cancel(button.drop_timer) if e.widget is button else None,add="+")
        shell.DragAcceptFiles(hwnd, True)



def timeline(rows, mode):
    if not rows:
        return []
    first, last = rows[0][0], rows[-1][0]
    if mode == 2:
        return [(first+timedelta(days=i)).strftime("%Y.%m.%d")
                for i in range((last-first).days+1)]
    if mode == 1:
        return [f"{m//12:04d}.{m%12+1:02d}" for m in
                range(first.year*12+first.month-1, last.year*12+last.month)]
    return [str(y) for y in range(first.year,last.year+1)]


VIEWS = ("年","月","日")
EXPORT_NAMES = ("Yearly", "Monthly", "Daily")
EVENT_NAMES = {"投稿":"Submitted", "拒稿":"Rejected", "录用":"Accepted"}
FORMATS = ("%Y","%Y.%m","%Y.%m.%d")
ACTIONS = ("显示空列","压缩空列","刷新","打开日志","导出为 Excel","设置")
OPTION_NAMES = dict(zip(VIEWS + ACTIONS, (
    "yearly", "monthly", "daily", "show_empty_columns", "compact_empty_columns",
    "refresh", "open_log", "export_excel", "settings")))
CONFIG = Path(os.environ.get("APPDATA",Path.home())) / "SubmissionViewer" / "settings.json"


def option_keys(obj, names):
    """Keep localized menu labels out of the settings file's keys."""
    result = obj.copy()
    for group in ("views", "global", "visible"):
        if group in obj:
            result[group] = {names.get(k, k): v for k, v in obj[group].items()}
    if "order" in obj:
        result["order"] = [names.get(k, k) for k in obj["order"]]
    return result


def save_preferences(obj):
    CONFIG.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w",encoding="utf-8",dir=CONFIG.parent,delete=False) as f:
        json.dump(option_keys(obj, OPTION_NAMES),f,ensure_ascii=False,indent=2)
    os.replace(f.name,CONFIG)


def latest_log():
    candidates=[]
    for path in LOG_DIR.glob("*.json"):
        try:
            if path.is_file():
                candidates.append((path.stat().st_mtime_ns,path.name.casefold(),path))
        except OSError:
            continue
    return max(candidates)[2] if candidates else None


def preferences():
    try:
        obj = option_keys(json.loads(CONFIG.read_text("utf-8")), {v:k for k,v in OPTION_NAMES.items()})
        if isinstance(obj["order"],list) and "打开日志" not in obj["order"] and "刷新" in obj["order"]:
            obj["order"].insert(obj["order"].index("刷新")+1,"打开日志")
            obj["global"]["打开日志"]=True
        if (sorted(obj["order"])==sorted(ACTIONS) and
            all(type(obj["global"][k]) is bool for k in ACTIONS) and
            all(len(obj["views"][k])==2 and all(type(x) is bool for x in obj["views"][k]) for k in VIEWS)):
            return obj
    except (OSError,ValueError,KeyError,TypeError,AttributeError):
        pass
    return {"order":list(ACTIONS),"global":{k:i>=2 for i,k in enumerate(ACTIONS)},
            "views":{"日":[False,True],"月":[True,False],"年":[True,False]}}


INK, TEAL, BG = "#19334a", "#006e65", "#f1f5f8"
UNSAVED = "#d12432"
SELECTION_WIDTH = 2
FONT = "Microsoft YaHei UI"


KEYS = ("id", "date", "journal", "title", "url")


STATUS = {"rejection_date": "拒稿", "acceptance_date": "录用"}
DATE_KEYS = {kind: key for key, kind in STATUS.items()}
LEGACY_DATES = {kind+"日期": key for kind, key in DATE_KEYS.items()}
COLORS = {"投稿": ("#dfedff","#1959a5"), "拒稿": ("#ffe4e5","#ae3444"),
          "录用": ("#d9f5e5","#137349")}


def parse(raw):
    return parse_records(json.loads(raw.decode("utf-8-sig")))


def parse_records(data):
    """Normalize old log entries and undo steps before validating or writing them."""
    if not isinstance(data, list):
        raise ValueError(tr("需要 JSON 数组"))
    rows = []
    for i, d in enumerate(data):
        if not isinstance(d, dict) or not all(isinstance(v, str) for v in d.values()):
            raise ValueError(f"Record {i+1} must contain text fields." if EN else f"第 {i+1} 条记录的字段应为文本")
        for old, key in LEGACY_DATES.items():
            if old in d:
                if key in d and d[key] != d[old]:
                    raise ValueError(f"Record {i+1}: {old} and {key} disagree." if EN
                                     else f"第 {i+1} 条记录的 {old} 和 {key} 不一致。")
                d[key] = d.pop(old)
        if not d.get("id","").strip() or not d.get("date","").strip():
            raise ValueError("Missing ID or date" if EN else "缺少 ID 或日期")
        d.setdefault("journal","")
        d.setdefault("title","")
        url = d.get("url", "")
        if url and not url.lower().startswith(("http://", "https://")):
            raise ValueError(tr("链接应以 http:// 或 https:// 开头"))
        rows.append((datetime.strptime(d["date"], "%Y-%m-%d"), d["id"],
                     d["journal"], d["title"], url, i))
        if all(key in d for key in STATUS):
            raise ValueError(tr("同一次投稿只能选择一种结果"))
        for key in STATUS:
            if key in d and datetime.strptime(d[key], "%Y-%m-%d") < rows[-1][0]:
                raise ValueError(tr("结果日期不能早于投稿日期"))
    return data, sorted(rows, key=lambda r: r[0])


@contextmanager
def history_db():
    """Serialize modifications by windows that share the same settings folder."""
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(CONFIG.with_name("undo.sqlite3"), timeout=2)
    try:
        with db:
            db.execute("BEGIN IMMEDIATE")
            db.execute("""CREATE TABLE IF NOT EXISTS undo (
                step INTEGER PRIMARY KEY, log TEXT NOT NULL, digest BLOB NOT NULL,
                pos INTEGER NOT NULL, action TEXT NOT NULL, previous TEXT)""")
            db.execute("CREATE INDEX IF NOT EXISTS by_log ON undo(log, step)")
            yield db
    finally:
        db.close()


class ExternalChangeError(OSError):
    def __init__(self):
        super().__init__(tr("文件已被其他程序修改，请先刷新，避免覆盖。"))


def log_key(path):
    return os.path.normcase(str(path.resolve()))


def trim_history(db, key, limit):
    db.execute("""DELETE FROM undo WHERE log=? AND step <= (
        SELECT step FROM undo WHERE log=? ORDER BY step DESC LIMIT 1 OFFSET ?)""",
        (key, key, limit))


def resize_history(limit):
    with history_db() as db:
        if limit == 0:
            db.execute("DELETE FROM undo")
        else:
            for key, in db.execute("SELECT DISTINCT log FROM undo").fetchall():
                trim_history(db, key, limit)


def history_count(db, key):
    return db.execute("SELECT count(*) FROM undo WHERE log=?", (key,)).fetchone()[0]


def check_history(db, key, raw):
    # A replaced or externally edited file must not inherit stale record indices.
    head = db.execute("SELECT digest FROM undo WHERE log=? ORDER BY step DESC LIMIT 1",
                      (key,)).fetchone()
    if head and (raw is None or head[0] != hashlib.sha256(raw).digest()):
        db.execute("DELETE FROM undo WHERE log=?", (key,))


def history_size(path, raw, limit):
    with history_db() as db:
        key = log_key(path)
        if path.read_bytes() != raw:
            raise ExternalChangeError()
        check_history(db, key, raw)
        trim_history(db, key, limit)
        return history_count(db, key)


def replace_log(path, old, raw):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
        tmp = Path(f.name)
    try:
        tmp.write_bytes(raw)
        if old is None:
            # Never overwrite a file created by another window.
            if os.name == "nt":
                tmp.rename(path)
            else:
                os.link(tmp, path)
        else:
            if path.read_bytes() != old:
                raise ExternalChangeError()
            os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)


def write_record(path, raw, data, limit, index=None, record=None):
    """Apply one insertion, edit or deletion. With no index, pop an inverse operation."""
    key = log_key(path)
    with history_db() as db:
        check_history(db, key, raw)
        updated = data.copy()
        undoing = index is None
        if undoing:
            step = db.execute("""SELECT step, pos, action, previous FROM undo
                WHERE log=? ORDER BY step DESC LIMIT 1""", (key,)).fetchone()
            if not step:
                raise ValueError(tr("撤回历史已更改，请刷新日志。"))
            step_id, index, action, previous = step
            if action == "insert":
                updated.pop(index)
            elif action == "delete":
                updated.insert(index, json.loads(previous))
            else:
                updated[index] = json.loads(previous)
            db.execute("DELETE FROM undo WHERE step=?", (step_id,))
        elif index == len(data):
            action, previous = "insert", None
            updated.append(record)
        else:
            previous = json.dumps(data[index], ensure_ascii=False)
            if record is None:
                action = "delete"
                updated.pop(index)
            else:
                action = "edit"
                updated[index] = record

        parsed, rows = parse_records(updated)
        new_raw = (json.dumps(parsed, ensure_ascii=False, indent=2)+"\n").encode()
        digest = hashlib.sha256(new_raw).digest()
        if undoing:
            # The initial JSON may have used different whitespace or omitted fields.
            db.execute("""UPDATE undo SET digest=? WHERE step=(
                SELECT max(step) FROM undo WHERE log=?)""", (digest, key))
        elif limit:
            db.execute("INSERT INTO undo(log,digest,pos,action,previous) VALUES (?,?,?,?,?)",
                       (key, digest, index, action, previous))
        trim_history(db, key, limit)
        count = history_count(db, key)
        replace_log(path, raw, new_raw)
    return new_raw, parsed, rows, count, index


class Viewer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.geometry("1080x640")
        self.minsize(760, 530)
        self.configure(bg=BG,cursor="arrow")
        self.option_add("*Font", (FONT, 10))
        self.options = preferences()
        self.undo_limit = self.options.get("undo_limit", DEFAULT_UNDO)
        if type(self.undo_limit) is not int or not 0 <= self.undo_limit <= MAX_UNDO:
            self.undo_limit = DEFAULT_UNDO
        self.undo_count = 0
        self.save_job = None
        self.filling = False
        global EN
        EN = self.options.get("language","en") != "zh"
        state = self.options.get("session",{}) if self.options.get("remember",True) else {}
        if not isinstance(state,dict) or state.get("mode") not in (0,1,2):
            state = {}
        self.normal_geometry = state.get("geometry","1080x640")
        self.restore_geometry()
        self.bind("<Configure>",self.track_geometry)
        self.path = None
        self.draft_cell = None
        self.custom_keys = []
        self.rows = []
        top = tk.Frame(self, bg=BG, padx=16, pady=5)
        top.pack(fill="x")
        self.find_bar = tk.Frame(top, bg=BG)
        self.find_label = tk.Label(self.find_bar, bg=BG, fg=INK)
        self.find_label.pack(side="left", padx=6)
        self.query = tk.StringVar()
        self.find_entry = ttk.Entry(self.find_bar, width=28, textvariable=self.query, cursor="xterm")
        self.find_entry.pack(side="left")
        self.find_count = tk.Label(self.find_bar, bg=BG, fg=TEAL, width=10, anchor="w")
        self.find_count.pack(side="left", padx=(8, 0))
        self.query.trace_add("write", lambda *_: self.find(0))
        self.bind("<Control-f>", self.open_find)
        self.bind("<Escape>", self.close_find)
        for key in ("Return", "KP_Enter"):
            self.find_entry.bind(f"<{key}>", lambda e: self.find(-1 if e.state & 1 else 1))
        # Editing a query must never undo a submission.
        self.find_entry.bind("<Control-z>", lambda e: "break")
        top.configure(height=self.find_entry.winfo_reqheight()+10)
        top.pack_propagate(False)
        self.by_month = bool(state.get("by_month",False))
        self.starts = []
        self.period = tk.Label(top, text=datetime.now().strftime("%Y" if EN else "%Y年"),
                               font=(FONT,10),bg=BG,fg="black",cursor="hand2",width=12,anchor="w")
        self.period.pack(side="left")
        self.period.bind("<Button-1>",self.toggle_period)
        self.stats = tk.Label(top, bg=BG, font=(FONT,10), fg="black",cursor="hand2",width=10,anchor="w")
        self.stats.bind("<Button-1>",self.next_view)
        self.stats.pack(side="left", padx=4)
        self.menu = tk.Menu(self,tearoff=False)

        self.bind("<Button-3>",self.popup)
        self.draft = False
        self.targets = {}
        self.total = 0
        self.selected = None
        self.mode = tk.IntVar(value=state.get("mode",1))
        self.empty = tk.BooleanVar()
        self.compact = tk.BooleanVar()
        self.apply_defaults()
        self.empty.set(bool(state.get("empty",self.empty.get())))
        self.compact.set(bool(state.get("compact",self.compact.get())))
        self.kind = "投稿"
        split = self.split = tk.PanedWindow(self,orient="vertical",sashwidth=6,
                    cursor="arrow",sashcursor="sb_v_double_arrow",showhandle=True,bd=0,bg="#bdcfd9")
        split.pack(fill="both",expand=True)
        area = tk.Frame(split,cursor="arrow",bg=BG,padx=12,pady=4)
        bottom = tk.Frame(split,cursor="arrow",bg="white",padx=16,pady=6)
        split.add(area,minsize=96,stretch="always")
        split.add(bottom,minsize=98,stretch="never")
        self.extra = tk.Canvas(bottom,cursor="arrow",height=1,highlightthickness=0,bg="white",yscrollincrement=1)
        bar = ttk.Scrollbar(bottom,command=self.extra.yview)
        bar.pack(side="right",fill="y")
        self.extra.pack(fill="both",expand=True)
        self.extra.config(yscrollcommand=bar.set)
        sheet = ttk.Frame(self.extra)
        item = self.extra.create_window(0,0,anchor="nw",window=sheet)
        self.extra.bind("<Configure>",lambda e:self.extra.itemconfigure(item,width=e.width))
        sheet.bind("<Configure>",lambda e:self.extra.config(scrollregion=self.extra.bbox("all")))
        self.bind("<MouseWheel>",self.scroll_editor,add="+")
        form = ttk.Frame(sheet)
        form.pack(fill="x")
        form.columnconfigure(5, weight=1)
        self.flags = {}
        self.controls = []
        self.fields = {}
        for key,label,row,col,span,width in [
                ("id","ID",0,0,1,6), ("date","投稿日期",0,2,1,13),
                ("journal","期刊",0,4,1,14), ("title","标题",1,0,5,20),
                ("url","链接",2,0,5,20), ("rejection_date","拒稿日期",0,6,1,12),
                ("acceptance_date","录用日期",0,8,1,12)]:
            if key in STATUS:
                flag = self.flags[key] = tk.BooleanVar()
                color = COLORS[STATUS[key]][1]
                caption = tk.Checkbutton(form,text=label,variable=flag,bg="white",
                    fg=color,activeforeground=color,disabledforeground=color,
                    command=lambda k=key:self.mark(k))
                self.controls.append(caption)
            else:
                caption = ttk.Label(form,text=label)
            caption.grid(row=row,column=col,padx=4,sticky="w")
            entry = self.fields[key] = ttk.Entry(form,width=width,cursor="xterm")
            entry.value = tk.StringVar()
            entry.configure(textvariable=entry.value)
            entry.value.trace_add("write", self.edited)
            entry.grid(row=row,column=col+1,columnspan=span,sticky="ew",pady=2)
        for key in ("title","url"):
            self.fields[key].grid_configure(columnspan=9)
        self.pairs = []
        self.lines = ttk.Frame(sheet)
        self.lines.pack(fill="x")
        url = self.fields["url"]
        url.value.trace_add("write", self.link_cursor)
        url.bind("<Control-Button-1>",self.browse)
        self.bind("<Control-s>",lambda e:self.leave())
        self.bind("<Control-z>",self.undo)
        self.protocol("WM_DELETE_WINDOW",self.close_viewer)
        self.current = None
        self.data = []
        self.raw = None
        self.ids = []
        self.bind("<Control-n>", lambda e: self.new_record())
        c = self.canvas = tk.Canvas(area, cursor="arrow", bg="white", highlightthickness=0)
        for axis, side, fill in [("x", "bottom", "x"), ("y", "right", "y")]:
            scroll = ttk.Scrollbar(area, orient="horizontal" if axis=="x" else "vertical",
                                   command=getattr(c, axis+"view"))
            scroll.pack(side=side, fill=fill)
            if axis=="x":
                self.xbar = scroll
                c.configure(xscrollcommand=self.scroll_period)
            else:
                self.ybar = scroll
                c.configure(yscrollcommand=self.scroll_rows)
        c.pack(fill="both", expand=True)
        c.bind("<MouseWheel>", lambda e: c.yview_scroll(-int(e.delta/120), "units"))
        c.bind("<Shift-MouseWheel>", lambda e: c.xview_scroll(-int(e.delta/120), "units"))
        c.bind("<Control-MouseWheel>", lambda e: c.xview_scroll(-1 if e.delta>0 else 1, "units"))
        self.delete_target = None
        c.bind("<Delete>", self.delete_card)
        c.bind("<BackSpace>", self.delete_card)
        self.manual_widths = {}
        self.manual_heights = {}
        self.row_edges = []
        self.row_drag = None
        c.bind("<Configure>",self.fit_scrollregion)
        self.id_width = 90
        self.drag = None
        c.bind("<Motion>",self.resize_hover)
        c.bind("<Leave>",lambda e: c.config(cursor="arrow") if not self.drag and not self.row_drag else None)
        c.bind("<B1-Motion>",self.drag_resize)
        c.bind("<ButtonRelease-1>",self.finish_resize)
        c.bind("<Button-1>", self.click_card)
        self.bind("<F5>", lambda e: self.refresh())
        self.bind("<Control-comma>",lambda e:self.settings())
        self.localize()
        self.withdraw()
        self.update_idletasks()
        self.fill()
        self.update_idletasks()
        split.paneconfigure(bottom,height=form.winfo_reqheight()+self.lines.winfo_reqheight()+22)
        startup=latest_log()
        restore=startup is not None and state.get("path")==str(startup.resolve())
        self.load(startup)
        if restore and self.raw is not None:
            self.restore_card(state)
        self.deiconify()
        if state.get("zoomed"):
            self.state("zoomed")
        if restore:
            self.update_idletasks()
            for key,move in (("x",self.canvas.xview_moveto),("y",self.canvas.yview_moveto)):
                value = state.get(key,0)
                if isinstance(value,(float,int)) and 0<=value<=1:
                    move(value)
        self.after_idle(lambda:enable_drop(self,self.load))

    def scroll_editor(self,event):
        widget=event.widget
        while widget is not None:
            if widget is self.extra:
                self.extra.yview_scroll(-int(event.delta/120*36),"units")
                return "break"
            widget=getattr(widget,"master",None)

    def open_find(self, event=None):
        if not self.find_bar.winfo_manager():
            self.find_bar.pack(side="right")
        self.find_entry.focus_set()
        self.find_entry.selection_range(0, "end")
        self.find_entry.icursor("end")
        return "break"

    def close_find(self, event=None):
        if self.find_bar.winfo_manager():
            if self.focus_get() is self.find_entry:
                self.canvas.focus_set()
            self.find_bar.pack_forget()
            self.query.set("")
            return "break"

    def update_matches(self):
        """List submissions in grid order, preferring the card that matched."""
        query = self.query.get().strip().casefold()
        hits = {}
        if query:
            for row, rect in self.targets.values():
                date, kind, ident, _, _, _, index = row
                if index in hits:
                    continue
                terms = [kind, EVENT_NAMES[kind], date.strftime("%Y-%m-%d"), date.strftime("%Y.%m.%d")]
                if kind == "投稿":
                    terms.append("#"+ident)
                    for key, value in self.data[index].items():
                        if key not in STATUS:
                            terms.append(value)
                        if key not in self.fields:
                            terms.append(key)
                if any(query in text.casefold() for text in terms):
                    hits[index] = (row, rect)
        self.matches = list(hits.values())
        self.update_match_count()

    def update_match_count(self):
        pos = next((i for i, (row, _) in enumerate(self.matches) if row[-1] == self.current), -1)
        count = f"{pos+1} / {len(self.matches)}" if self.matches else tr("无匹配")
        self.find_count.configure(text=count if self.query.get().strip() else "",
                                  fg=TEAL if self.matches else UNSAVED)
        return pos

    def find(self, step):
        if not step:
            self.update_matches()
        if self.query.get().strip() and not self.leave(quiet=True):
            self.find_count.configure(text=tr("请先保存"), fg=UNSAVED)
            return "break"
        if self.matches:
            pos = self.update_match_count() if step else -1
            target = 0 if step >= 0 else -1
            if pos >= 0:
                target = (pos + step) % len(self.matches)
            row, rect = self.matches[target]
            self.delete_target = None
            if self.current != row[-1] or self.kind != row[1]:
                self.show(row, rect)
            self.reveal_selection()
        return "break"

    def reveal_selection(self):
        """Scroll just far enough to see the selection beyond the frozen headers."""
        c = self.canvas
        left, top, right, bottom = c.bbox(self.selected)
        pinned = self.options.get("pin_ids", True)
        header = "id_header" in c.gettags(self.selected)
        axes = [(top, bottom, c.canvasy(0), c.winfo_height(), self.region[3],
                 40 if self.options.get("pin_dates", True) else 0, c.yview_moveto)]
        if not (pinned and header):
            axes.append((left, right, c.canvasx(0), c.winfo_width(), self.region[2],
                         self.id_width if pinned else 0, c.xview_moveto))
        for start, end, origin, size, total, inset, move in axes:
            if start < origin + inset or end-start > size-inset:
                move((start-inset)/total)
            elif end > origin + size:
                move((end-size)/total)

    @staticmethod
    def record_key(record):
        return hashlib.sha256(json.dumps(record,sort_keys=True).encode()).hexdigest()

    def restore_card(self,state):
        if state.get("draft"):
            target=state.get("cell")
            rect=next((r for r,cell in self.empty_cells.items() if cell==target),None)
            self.new_record(rect)
            return
        idx=state.get("index")
        key=state.get("record")
        if not isinstance(idx,int) or not key:
            return
        if not (0<=idx<len(self.data) and self.record_key(self.data[idx])==key):
            idx=next((i for i,d in enumerate(self.data) if self.record_key(d)==key),None)
        for r,rect in self.targets.values():
            if r[-1]==idx and r[1]==state.get("kind"):
                self.show(r,rect)
                self.canvas.focus_set()
                break

    def restore_geometry(self):
        import re
        match = re.fullmatch(r"(\d{1,5})x(\d{1,5})([+-]\d{1,6})([+-]\d{1,6})",str(self.normal_geometry))
        if not match:
            self.normal_geometry="1080x640"
            return
        w,h,x,y = map(int,match.groups())
        if os.name=="nt":
            import ctypes as ct
            from ctypes import wintypes as wt
            user = ct.windll.user32
            user.MonitorFromPoint.argtypes = [wt.POINT,wt.DWORD]
            user.MonitorFromPoint.restype = ct.c_void_p
            if not user.MonitorFromPoint(wt.POINT(x+60,y+18),0):
                x,y = 20,20
                w=min(w,self.winfo_screenwidth()-50)
                h=min(h,self.winfo_screenheight()-100)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def track_geometry(self,event):
        if event.widget is self and self.state()=="normal":
            self.normal_geometry=self.geometry()

    def close_viewer(self):
        if not self.leave():
            return
        if self.options.get("remember",True):
            c=self.canvas
            obj=preferences()
            if obj.get("remember",True):
                obj["session"]={
                    "path":str(self.path.resolve()) if self.path else None,"index":self.current,"kind":self.kind,
                    "draft":self.draft,"cell":self.draft_cell if self.draft else None,
                    "record":self.record_key(self.data[self.current]) if self.current is not None else None,
                    "geometry":self.geometry() if self.state()=="normal" else self.normal_geometry,
                    "zoomed":self.state()=="zoomed","mode":self.mode.get(),
                    "by_month":self.by_month,"empty":self.empty.get(),"compact":self.compact.get(),
                    "x":c.xview()[0],"y":c.yview()[0]}
                try:
                    save_preferences(obj)
                except OSError as exc:
                    messagebox.showwarning(tr("设置未保存"),str(exc))
        self.destroy()

    def localize(self):
        def visit(widget):
            for w in widget.winfo_children():
                if isinstance(w,(ttk.Label,ttk.Button,tk.Checkbutton)):
                    if not hasattr(w,"translation_key"):
                        text=w["text"]
                        w.translation_key="ID" if text=="ID" else next((k for k,v in TRANSLATIONS.items() if v==text),text)
                    w.config(text=tr(w.translation_key))
                visit(w)
        visit(self)
        self.find_label.config(text=tr("查找"))
        self.minsize(930 if EN else 760,530)

    def header(self,event):
        return event.widget is self.canvas and 0 <= (event.y if self.options.get("pin_dates",True)
                                                    else self.canvas.canvasy(event.y)) < 40

    def apply_defaults(self):
        show, compact = self.options["views"][VIEWS[self.mode.get()]]
        self.empty.set(show)
        self.compact.set(compact)

    def toggle_column_option(self,var):
        var.set(not var.get())
        self.redraw_position()

    def popup(self,event):
        self.menu.delete(0,"end")
        commands = (self.refresh,self.choose,self.export,self.settings)
        for key in self.options["order"]:
            if not self.options.get("visible",{}).get(key,True):
                continue
            if not self.options["global"][key] and not self.header(event):
                continue
            i = ACTIONS.index(key)
            if i<2:
                flag = (self.empty,self.compact)[i]
                self.menu.add_command(label=tr(key),accelerator="✓" if flag.get() else "",
                    command=lambda var=flag:self.toggle_column_option(var),
                    state="disabled" if i and not self.empty.get() else "normal")
            else:
                self.menu.add_command(label=tr(key),command=commands[i-2],accelerator={2:"F5",5:"Ctrl+,"}.get(i,""))
        if self.menu.index("end") is None:
            return "break"
        try:
            self.menu.tk_popup(event.x_root,event.y_root)
        finally:
            self.menu.grab_release()
        return "break"

    def sync_headers(self):
        c = self.canvas
        if not hasattr(self,"pin_offset"):
            return
        x = c.canvasx(0) if self.options.get("pin_ids",True) else 0
        y = c.canvasy(0) if self.options.get("pin_dates",True) else 0
        dx,dy = x-self.pin_offset[0],y-self.pin_offset[1]
        if dx:
            c.move("id_header",dx,0)
        if dy:
            c.move("date_header",0,dy)
        if dx or dy:
            c.move("corner",dx,dy)
        self.pin_offset = x,y

    def scroll_rows(self,first,last):
        self.ybar.set(first,last)
        self.sync_headers()

    def left_index(self):
        return max(0,bisect_right(self.starts,self.canvas.canvasx(self.id_width if self.options.get("pin_ids",True) else 0))-1)

    def update_period(self):
        if not self.starts:
            return
        label = self.months[self.left_index()]
        text = label[:4]+"年"
        if self.by_month and len(label)>=7:
            text += label[5:7]+"月"
        if EN:
            text = label[:7].replace(".","-") if self.by_month else label[:4]
        if self.period["text"] != text:
            self.period.config(text=text)

    def scroll_period(self,first,last):
        self.xbar.set(first,last)
        self.sync_headers()
        self.update_period()

    def toggle_period(self,event=None):
        self.by_month = not self.by_month
        if self.starts and self.mode.get()==2:
            self.redraw_position()
        self.update_period()

    def redraw_position(self):
        c = self.canvas
        if not self.starts:
            return
        i = self.left_index()
        anchor = self.months[i]
        inset = self.id_width if self.options.get("pin_ids",True) else 0
        left = c.canvasx(inset)
        delta = left-self.starts[i]
        fraction = delta/self.widths[i]
        top = c.canvasy(0)
        self.draw(focus=self.current,preserve=True)
        i = min(len(self.months)-1,bisect_right(self.months,anchor))
        if i and self.months[i-1]==anchor:
            i -= 1
        target = left if delta<0 else self.starts[i]+fraction*self.widths[i]
        target -= inset
        x1,_,x2,_ = self.region
        c.xview_moveto((target-x1)/(x2-x1))
        c.yview_moveto(top/self.region[3])

    def new_record(self, rect=None):
        # A flush may rebuild the canvas. Keep the logical target, not its Tk ID.
        cell = self.empty_cells.get(rect)
        if not self.leave():
            return
        self.draft_cell = cell
        self.current = None
        ident = cell[0] if cell else ""
        number = max((int(x) for x in self.ids if x.isdecimal()),default=0)+1
        self.defaults = {"id":ident or str(number), "date":datetime.now().date().isoformat()}
        self.draft = True
        self.kind = "投稿"
        self.select_draft()
        self.fill()
        self.fields["journal"].focus_set()

    @staticmethod
    def card_bounds(x, y, right, bottom):
        # The one-pixel grid lies at x/y and right/bottom. Tk excludes the far
        # edges of a fill, so leave exactly one selection stroke on each side.
        return (x+1+SELECTION_WIDTH, y+1+SELECTION_WIDTH,
                right-SELECTION_WIDTH, bottom-SELECTION_WIDTH)

    def outline_cell(self, bounds, header=False):
        c = self.canvas
        c.delete("selection")
        x, y, right, bottom = bounds
        half = SELECTION_WIDTH / 2
        self.selected = c.create_rectangle(x-half, y-half, right+half, bottom+half,
            outline=TEAL, width=SELECTION_WIDTH, tags="selection", state="disabled")
        c.tag_lower(self.selected, "date_header" if header else "id_header")
        if header:
            c.addtag_withtag("id_header", self.selected)
        self.set_pending(self.snapshot() != self.clean)
        self.update_match_count()

    def select_draft(self):
        rect = next((r for r, cell in self.empty_cells.items() if cell == self.draft_cell), self.plus_rect)
        self.outline_cell(self.card_bounds(*self.canvas.coords(rect)), rect == self.plus_rect)
        self.reveal_selection()

    def next_view(self,event=None):
        self.mode.set((self.mode.get()+1)%3)
        self.switch()
        return "break"

    def refresh(self):
        self.manual_widths.clear(); self.manual_heights.clear()
        self.id_width=90
        self.load()
        self.redraw_position()
        self.canvas.config(cursor="arrow")

    def column_edge(self,event):
        if not self.starts or not self.header(event):
            return None
        x=self.canvas.canvasx(event.x)
        pinned=self.options.get("pin_ids",True)
        pos=event.x if pinned else x
        if abs(pos-self.id_width)<=5:
            return -1
        if pos<self.id_width:
            return None
        i=bisect_right(self.starts,x+5)-2
        if abs(self.total-x)<=5:
            return len(self.widths)-1
        if i>=0 and abs(self.starts[i+1]-x)<=5:
            return i
        return None

    def fit_scrollregion(self,event=None):
        if not hasattr(self,"grid_height"):
            return
        c=self.canvas
        self.region=(0,0,max(self.total,c.winfo_width()),max(self.grid_height,c.winfo_height()))
        c.configure(scrollregion=self.region)

    def row_edge(self,event):
        c=self.canvas
        x=event.x if self.options.get("pin_ids",True) else c.canvasx(event.x)
        if not 0<=x<=self.id_width or self.header(event):
            return None
        y=c.canvasy(event.y)
        i=bisect_right(self.row_edges,y+5)-1
        if i>=0 and abs(y-self.row_edges[i])<=5:
            return i
        return None

    def resize_hover(self,event):
        if self.row_edge(event) is not None:
            cursor="sb_v_double_arrow"
        else:
            cursor="sb_h_double_arrow" if self.column_edge(event) is not None else "arrow"
        if str(self.canvas["cursor"])!=cursor:
            self.canvas.config(cursor=cursor)

    def drag_resize(self,event):
        if self.row_drag is not None:
            i,start,original,shift=self.row_drag
            minimum=max(self.row_min) if shift else self.row_min[i]
            h=max(minimum,original+event.y-start)
            y=self.row_edges[i]+h-original
            c=self.canvas
            c.coords("resize_line",c.canvasx(0),y,c.canvasx(c.winfo_width()),y)
            return h
        if not self.drag:
            return
        i,start,original,edge,shift=self.drag
        minimum=60 if i<0 else 76
        limit=max(100,self.canvas.winfo_width()//2) if i<0 else 2000
        width=max(minimum,min(limit,original+event.x-start))
        x=edge+width-original
        c=self.canvas
        c.coords("resize_line",x,c.canvasy(0),x,c.canvasy(c.winfo_height()))
        return width

    def finish_resize(self,event):
        if self.row_drag is not None:
            i,start,original,shift=self.row_drag
            h=self.drag_resize(event)
            self.row_drag=None
            self.canvas.delete("resize_line")
            if start!=event.y:
                for key in (self.row_keys if shift else [self.row_keys[i]]):
                    self.manual_heights[key]=h
                self.redraw_position()
            self.resize_hover(event)
            return
        if not self.drag:
            return
        i,start,original,edge,shift=self.drag
        width=self.drag_resize(event)
        self.drag=None
        self.canvas.delete("resize_line")
        if event.x!=start:
            if shift:
                for label in self.months:
                    self.manual_widths[label]=width
            if i<0:
                self.id_width=width
            elif not shift:
                self.manual_widths[self.months[i]]=width
            self.redraw_position()
        self.resize_hover(event)

    def click_card(self,event):
        i=self.row_edge(event)
        if i is not None:
            c=self.canvas
            y=self.row_edges[i]
            self.row_drag=(i,event.y,self.row_heights[i],bool(event.state & 1))
            c.config(cursor="sb_v_double_arrow")
            c.create_line(c.canvasx(0),y,c.canvasx(c.winfo_width()),y,
                          fill=TEAL,width=2,tags="resize_line",state="disabled")
            return "break"
        if self.header(event):
            i=self.column_edge(event)
            if i is not None:
                c=self.canvas
                width=self.id_width if i<0 else self.widths[i]
                edge=(self.pin_offset[0]+width if i<0 else self.starts[i]+width)
                self.drag=(i,event.x,width,edge,bool(event.state & 1))
                c.config(cursor="sb_h_double_arrow")
                c.create_line(edge,c.canvasy(0),edge,c.canvasy(c.winfo_height()),
                              fill=TEAL,width=2,tags="resize_line",state="disabled")
            return "break"
        for tag in self.canvas.gettags("current"):
            if tag in self.targets:
                target = self.targets[tag][0]
                if self.leave():
                    matches = [pair for pair in self.targets.values() if pair[0][-1] == target[-1]]
                    self.show(*next((p for p in matches if p[0][1] == target[1]), matches[0]))
                    self.canvas.focus_set()
                    self.delete_target = self.selected
                return
            if tag == "empty":
                self.new_record(self.canvas.find_withtag("current")[0])
                return

    def delete_card(self,event):
        if (self.current is None or self.draft or self.delete_target is None
                or self.delete_target != self.selected or self.focus_get()!=self.canvas):
            return "break"
        i = self.current
        if not self.leave():
            return "break"
        record = self.data[i]
        replacement = None
        if self.kind == "投稿":
            action = tr("删除本次投稿及关联的结果记录")
        else:
            replacement = record.copy()
            replacement.pop(DATE_KEYS[self.kind])
            action = "Remove only the decision date and keep the submission" if EN else "只删除"+self.kind+"日期，保留投稿记录"
        if self.options.get("confirm_delete",True) and not messagebox.askyesno(
                tr("确认删除"), f"{action}{'?' if EN else '？'}\n\n#{record['id']}   {record['date']}\n{record['journal']}",
                default="no",parent=self):
            return "break"
        try:
            self.commit(i, replacement)
        except SAVE_ERRORS as exc:
            messagebox.showerror(tr("未删除"),str(exc))
        return "break"

    def switch(self):
        self.apply_defaults()
        self.draw(focus=self.current, preserve=True)
        self.reveal_selection()
        self.update_period()

    def settings(self):
        if not self.leave():
            return
        win = tk.Toplevel(self)
        win.withdraw()
        win.title(tr("设置"))
        win.transient(self)
        body = ttk.Frame(win,padding=18)
        body.pack(fill="both",expand=True)
        ttk.Label(body,text=tr("视图默认值"),font=(FONT,11,"bold")).grid(row=0,column=0,sticky="w")
        for j,key in enumerate(ACTIONS[:2]):
            ttk.Label(body,text=tr(key)).grid(row=0,column=j+1,padx=12)
        views = {}
        for i,name in enumerate(reversed(VIEWS),1):
            ttk.Label(body,text=tr(name+"视图")).grid(row=i,column=0,sticky="w",pady=4)
            views[name]=[tk.BooleanVar(win,value=b) for b in self.options["views"][name]]
            for j,var in enumerate(views[name]):
                ttk.Checkbutton(body,variable=var).grid(row=i,column=j+1)
        ttk.Separator(body).grid(row=4,columnspan=3,sticky="ew",pady=12)
        ttk.Label(body,text=tr("右键菜单"),font=(FONT,11,"bold")).grid(row=5,column=0,sticky="w")
        ttk.Label(body,text="Global off = headers only" if EN else "未勾选全局时仅在表头显示").grid(row=5,column=1,columnspan=2)
        order = self.options["order"].copy()
        visible = {k:tk.BooleanVar(win,value=self.options.get("visible",{}).get(k,True)) for k in order}
        scope = {k:tk.BooleanVar(win,value=v) for k,v in self.options["global"].items()}
        rows = {}
        def layout():
            for i,k in enumerate(order):
                rows[k].grid(row=i+6,column=0,columnspan=3,sticky="ew",pady=3)
        def move(k,step):
            i=order.index(k)
            if 0<=i+step<len(order):
                order[i],order[i+step]=order[i+step],order[i]
                layout()
        for k in order:
            row = rows[k] = ttk.Frame(body)
            ttk.Label(row,text=tr(k),width=25).pack(side="left")
            ttk.Checkbutton(row,text="Show" if EN else "显示",variable=visible[k]).pack(side="left",padx=4)
            ttk.Checkbutton(row,text=tr("全局"),variable=scope[k]).pack(side="left",padx=10)
            for label,step in (("↓",1),("↑",-1)):
                ttk.Button(row,text=label,width=4,command=lambda k=k,n=step:move(k,n)).pack(side="right")
        layout()
        ttk.Label(body,text="Ctrl+, opens Settings even when hidden" if EN else "隐藏设置后仍可按 Ctrl+, 打开",
                  foreground="#526477").grid(row=12,column=1,columnspan=2,sticky="e",pady=(10,0))
        pin_ids = tk.BooleanVar(win,value=self.options.get("pin_ids",True))
        pin_dates = tk.BooleanVar(win,value=self.options.get("pin_dates",True))
        ttk.Checkbutton(body,text=tr("固定行标题（左侧 ID）"),variable=pin_ids).grid(row=13,columnspan=3,sticky="w")
        ttk.Checkbutton(body,text=tr("固定列标题（顶部日期）"),variable=pin_dates).grid(row=14,columnspan=3,sticky="w",pady=4)
        confirm = tk.BooleanVar(win,value=self.options.get("confirm_delete",True))
        ttk.Checkbutton(body,text=tr("删除前确认"),variable=confirm).grid(row=12,columnspan=1,sticky="w",pady=(10,0))
        ttk.Label(body,text=tr("语言")).grid(row=15,column=0,sticky="w",pady=8)
        language=ttk.Combobox(body,state="readonly",values=("English","简体中文"),width=17)
        language.grid(row=15,column=1,columnspan=2,sticky="ew")
        language.current(0 if EN else 1)
        remember=tk.BooleanVar(win,value=self.options.get("remember",True))
        ttk.Checkbutton(body,text="Remember window, view, selection and scroll position" if EN else "记住窗口、视图、选中单元格和滚动位置",
                        variable=remember).grid(row=16,columnspan=3,sticky="w",pady=3)
        history = ttk.Frame(body)
        history.grid(row=17,columnspan=3,sticky="ew",pady=(10,0))
        ttk.Label(history,text=tr("撤回步数")).pack(side="left")
        steps = ttk.Spinbox(history,from_=0,to=MAX_UNDO,width=7)
        steps.set(self.undo_limit)
        steps.pack(side="left",padx=10)

        notice = ("Per log · 0 disables undo. Lowering this limit removes older steps."
                  if EN else "每份日志单独计算。设为 0 将关闭撤回，调低步数会删除更早的记录。")
        ttk.Label(body,text=notice,foreground="#526477").grid(
            row=18,columnspan=3,sticky="w",pady=(4,0))

        def clear_history():
            if not messagebox.askyesno(tr("清空所有撤回历史"),
                    tr("清空所有日志的撤回记录？日志内容不会改变，此操作无法撤销。"),
                    parent=win,default="no"):
                return
            try:
                resize_history(0)
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("设置未保存"),str(exc),parent=win)
                return
            self.undo_count = 0
            clear_button.state(["disabled"])

        clear_button = ttk.Button(history,text=tr("清空所有撤回历史"),command=clear_history)
        clear_button.pack(side="right")

        def save():
            global EN
            try:
                limit = int(steps.get())
                if not 0 <= limit <= MAX_UNDO:
                    raise ValueError
            except ValueError:
                messagebox.showerror(tr("设置未保存"),tr("撤回步数须为 0 到 1000 的整数。"),parent=win)
                steps.focus_set()
                return
            obj={"views":{k:[v.get() for v in vs] for k,vs in views.items()},
                 "visible":{k:v.get() for k,v in visible.items()},
                 "global":{k:v.get() for k,v in scope.items()},"order":order,"confirm_delete":confirm.get(),
                 "language":"en" if language.current()==0 else "zh","pin_ids":pin_ids.get(),"pin_dates":pin_dates.get()}
            try:
                obj["undo_limit"]=limit
                obj["remember"]=remember.get()
                if remember.get() and "session" in self.options:
                    obj["session"]=self.options["session"]
                if limit < self.undo_limit:
                    resize_history(limit)
                    self.undo_count = min(self.undo_count, limit)
                save_preferences(obj)
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("设置未保存"),str(exc),parent=win)
                return
            changed = obj["views"]!=self.options["views"]
            self.undo_limit = limit
            self.options=obj
            EN = obj["language"]=="en"
            win.destroy()
            self.localize()
            if changed:
                self.apply_defaults()
            self.redraw_position()
        ttk.Button(body,text=tr("取消"),command=win.destroy).grid(row=19,column=1,pady=(14,0))
        ttk.Button(body,text=tr("保存"),command=save).grid(row=19,column=2,pady=(14,0))
        win.update_idletasks()
        win.geometry(f"+{self.winfo_rootx()+(self.winfo_width()-win.winfo_reqwidth())//2}+{self.winfo_rooty()+(self.winfo_height()-win.winfo_reqheight())//2}")
        win.deiconify()
        win.grab_set()

    def export(self):
        if not self.leave() or not self.starts:
            return
        path=filedialog.asksaveasfilename(defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")],
            initialdir=self.path.parent if self.path else LOG_DIR,initialfile="Submissions_"+EXPORT_NAMES[self.mode.get()]+".xlsx")
        if not path:
            return
        if Path(path).suffix.lower()!=".xlsx":
            messagebox.showerror(tr("导出失败"),tr("请选择 .xlsx 文件名"))
            return
        try:
            self.write_excel(Path(path))
        except Exception as exc:
            messagebox.showerror(tr("导出失败"),str(exc))

    def write_excel(self,path):
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        from openpyxl.comments import Comment
        if len(self.months)>16383:
            raise ValueError(tr("超过 Excel 列数限制，请隐藏空列或切换视图"))
        wb=Workbook()
        ws=wb.active
        ws.title=EXPORT_NAMES[self.mode.get()]+" Submissions"
        ws.freeze_panes=("B" if self.options.get("pin_ids",True) else "A")+("2" if self.options.get("pin_dates",True) else "1")
        ws.sheet_view.showGridLines=False
        line=Side(style="thin",color="FFD9E3ED")
        border=Border(left=line,right=line,top=line,bottom=line)
        def put(i,j,text,bg="#FFFFFF",fg=INK,bold=False):
            cell=ws.cell(i,j)
            if text:
                cell.value=text
                cell.data_type="s"
            cell.fill=PatternFill("solid",fgColor="FF"+bg[1:].upper())
            cell.font=Font(name=FONT,size=10,bold=bold,color="FF"+fg[1:].upper())
            cell.border=border
            cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
            return cell
        ws.column_dimensions["A"].width=14
        ws.row_dimensions[1].height=28
        put(1,1,"Manuscript ID","#DFE9EF",bold=True)
        for j,(label,w) in enumerate(zip(self.months,self.widths),2):
            ws.column_dimensions[get_column_letter(j)].width=max(len(label)+4,round(w*32/180))
            put(1,j,label,"#DFE9EF",bold=True)
        row=2
        for ident in self.ids:
            groups=[self.cells.get((ident,m),[]) for m in self.months]
            height=max(1,max(map(len,groups)))
            put(row,1,"#"+ident,"#F1F5F8",bold=True)
            if height>1:
                ws.merge_cells(start_row=row,end_row=row+height-1,start_column=1,end_column=1)
            for k in range(height):
                ws.row_dimensions[row+k].height=74
                for j,group in enumerate(groups,2):
                    if k>=len(group):
                        put(row+k,j,"")
                        continue
                    dt,kind,_,journal,title,url,_idx=group[k]
                    cell=put(row+k,j,f"{dt:%m.%d}  {EVENT_NAMES[kind]}\n{journal}",*COLORS[kind],bold=True)
                    cell.comment=Comment(title,"Submissions")
                    if url:
                        cell.hyperlink=url
            row+=height
        with tempfile.NamedTemporaryFile(dir=path.parent,suffix=".xlsx",delete=False) as f:
            tmp=Path(f.name)
        try:
            wb.save(tmp)
            os.replace(tmp,path)
        finally:
            tmp.unlink(missing_ok=True)
            wb.close()

    def mark(self, key):
        from tkinter.simpledialog import askstring
        i = self.current
        if i is None:
            return
        checked = self.flags[key].get()
        self.flags[key].set(key in self.data[i])
        if not self.leave():
            return
        record = self.data[i].copy()
        if checked == (key in record):
            return
        label = STATUS[key]+"日期"
        try:
            if checked:
                other = next((k for k in STATUS if k in record), None)
                if other:
                    previous = STATUS[other]+"日期"
                    question = (f"Replace {tr(previous)} with {tr(label)}?" if EN
                                else f"用{label}替换已有的{previous}？")
                    if not messagebox.askyesno(tr("更改结果"), question):
                        return
                date = askstring(tr("已"+STATUS[key]), tr(label)+" (YYYY-MM-DD)",
                                 initialvalue=datetime.now().strftime("%Y-%m-%d"), parent=self)
                if date is None:
                    return
                if other:
                    del record[other]
                record[key] = datetime.strptime(date.strip().replace(".", "-"), "%Y-%m-%d").strftime("%Y-%m-%d")
            elif messagebox.askyesno(tr("取消标记"), f"Remove the {tr(label).lower()} and its card?" if EN else f"删除本次投稿的{label}及对应卡片？"):
                record.pop(key)
            else:
                return
            self.commit(i, record, kind=STATUS[key] if checked else "投稿")
        except SAVE_ERRORS as exc:
            messagebox.showerror(tr("未保存"), str(exc))

    def choose(self):
        path = filedialog.askopenfilename(filetypes=[(tr("投稿日志"), "*.json"), (tr("所有文件"), "*")])
        if path:
            self.load(Path(path))

    def load(self, path=None):
        if not self.leave():
            return
        path = path or self.path
        if path is None:
            self.draw(preserve=self.draft)
            return
        try:
            raw = path.read_bytes()
            data, rows = parse(raw)
        except (OSError, ValueError, KeyError) as exc:
            messagebox.showerror(tr("无法读取日志"), str(exc))
            if self.path is None:
                self.draw(preserve=self.draft)
            return
        try:
            self.undo_count = history_size(path, raw, self.undo_limit)
        except SAVE_ERRORS as exc:
            self.undo_count = 0
            messagebox.showwarning(tr("无法读取撤回历史"), str(exc))
        if path == self.path and raw == self.raw:
            return
        if path != self.path:
            self.close_find()
            self.manual_widths.clear(); self.manual_heights.clear()
            self.id_width = 90
        self.path, self.raw, self.data, self.rows = path, raw, data, rows
        self.draft = False
        self.reindex()
        self.draw()

    def reindex(self):
        self.custom_keys = list(dict.fromkeys(k for d in self.data for k in d if k not in self.fields))
        self.ids = sorted({r[1] for r in self.rows}, key=lambda s: (len(s), s))

    def draw(self, event=None, focus=None, preserve=False):
        c = self.canvas
        self.delete_target = None
        self.drag=self.row_drag=None
        c.delete("all")
        self.targets = {}
        self.empty_cells = {}
        mode = self.mode.get()
        counts=(len(self.ids),len(self.rows),len({r[2] for r in self.rows if r[2].strip()}))
        if EN:
            summary="   /   ".join(f"{n} {word}"+("s" if n!=1 else "") for n,word in zip(counts,("manuscript","submission","journal")))
        else:
            summary="{} 篇稿件    /    {} 次投稿    /    {} 家期刊".format(*counts)
        caption = f"{summary}  ·  {self.path}" if self.path else summary
        if getattr(self,"caption",None)!=caption:
            self.caption=caption
            self.title(caption)
        self.stats.config(text=tr(VIEWS[mode]+"视图"))
        if getattr(self,"event_source",None) is not self.data:
            self.event_source=self.data
            self.view_cache={}
            events=[]
            for row in self.rows:
                events.append((row[0],"投稿",*row[1:]))
                for key in STATUS:
                    value=self.data[row[-1]].get(key)
                    if value:
                        events.append((datetime.strptime(value,"%Y-%m-%d"),STATUS[key],*row[1:]))
            self.events=sorted(events,key=lambda r:r[0])
        cache_key=(mode,self.empty.get())
        if cache_key not in self.view_cache:
            fmt=FORMATS[mode]
            cells={}
            for r in self.events:
                cells.setdefault((r[2],r[0].strftime(fmt)),[]).append(r)
            occupied={m for _,m in cells}
            labels=(timeline(self.events,mode) if self.empty.get() else sorted(occupied))
            self.view_cache[cache_key]=(cells,occupied,labels or [datetime.now().strftime(fmt)])
        self.cells,occupied,self.months=self.view_cache[cache_key]
        cells=self.cells
        narrow = 180
        if self.empty.get() and self.compact.get():
            from tkinter.font import Font
            narrow = Font(family=FONT,size=10,weight="bold").measure(("0000年","00月","00" if self.by_month else "00.00")[mode])+16
        columns = []
        total = self.id_width
        for label in self.months:
            w = self.manual_widths.get(label,narrow if label not in occupied else 180)
            columns.append((total,w))
            total += w
        self.total = total
        self.starts = [x for x,w in columns]
        self.widths = [w for x,w in columns]
        self.pin_offset = (0,0)
        c.create_rectangle(self.id_width,0,total,40,fill="#dfe9ef",outline="",tags="date_header")
        c.create_rectangle(0,0,self.id_width,40,fill="#dfe9ef",outline="",tags="corner")
        c.create_text(self.id_width/2,20,text=tr("稿件 ID"),tags="corner",fill=INK,font=(FONT,10,"bold"))
        c.create_line(self.id_width,0,self.id_width,40,fill="#a7becb",tags="corner")
        for (x,w),label in zip(columns,self.months):
            c.create_line(x+w-1,0,x+w-1,40,fill="#a7becb",tags="date_header")
            short = (label+"年",label[5:7]+"月",label[-2:] if self.by_month else label[5:])[mode]
            if EN:
                short = (label,label[5:7],label[-2:] if self.by_month else label[5:])[mode]
            c.create_text(x+w/2,20,text=short,tags="date_header",fill=INK,font=(FONT,10,"bold"))
        y = 40
        cards = []
        self.row_keys=self.ids+[""]
        self.row_edges=[]
        self.row_heights=[]
        self.row_min=[]
        for ident in self.row_keys:
            groups = [cells.get((ident, m), []) for m in self.months]
            slots=max(1,max(map(len,groups)))
            minimum=slots*36
            h=max(minimum,self.manual_heights.get(ident,slots*84))
            self.row_edges.append(y+h)
            self.row_heights.append(h)
            self.row_min.append(minimum)
            if ident:
                c.create_rectangle(0,y,self.id_width,y+h,fill="#f5f9fc",outline="#e1e9ef",tags="id_header")
                c.create_text(self.id_width/2,y+h/2,text="#"+ident,tags="id_header",fill=INK,font=(FONT,13,"bold"))
            else:
                self.plus_rect = c.create_rectangle(0,y,self.id_width,y+h,fill="#f5f9fc",outline="#e1e9ef",tags=("empty","id_header"))
                c.create_text(self.id_width/2,y+h/2,text="＋",tags="id_header",fill=TEAL,font=(FONT,16),state="disabled")
            c.create_line(0,y+h-1,self.id_width,y+h-1,fill="#b5c8d2",tags="id_header")
            for j, group in enumerate(groups):
                x,w = columns[j]
                cell_rect = c.create_rectangle(x,y,x+w,y+h,outline="#e1e9ef",
                                   fill="white" if ident else "#f5f9fc",
                                   tags=("empty","row:"+ident) if not group else "occupied")
                if not group:
                    self.empty_cells[cell_rect]=[ident,self.months[j]]
                for k, r in enumerate(group):
                    t=y+k*h//slots
                    card_height=(k+1)*h//slots-k*h//slots
                    tag = f"card{len(cards)}"
                    bg,fg = COLORS[r[1]]
                    rect = c.create_rectangle(*self.card_bounds(x,t,x+w,t+card_height),
                                              fill=bg, outline="", tags=tag)
                    caption_id=c.create_text(x+13,t+17,text=r[0].strftime(("%d" if EN else "%d日") if mode==2 and self.by_month else "%m.%d")+("" if r[1]=="投稿" and not r[3] else "   "+(EVENT_NAMES[r[1]] if EN else r[1])),fill=fg,
                                  anchor="w",font=("Segoe UI",10,"bold"),tags=tag)
                    name = r[3] if len(r[3]) <= 45 else r[3][:42]+"…"
                    if w<155:
                        limit=max(4,(w-26)//7)
                        name=name if len(name)<=limit else name[:limit-1]+"…"
                        if w<140:
                            c.itemconfigure(caption_id,text=r[0].strftime("%d" if mode==2 and self.by_month else "%m.%d"))
                    if card_height>=52:
                        if card_height<84:
                            limit=max(4,(w-26)//8)
                            name=name if len(name)<=limit else name[:limit-1]+"…"
                        c.create_text(x+13,t+29,text=name,width=w-26,anchor="nw",
                                      fill=INK,font=("Segoe UI",9),tags=tag)
                    cards.append((r, rect))
                    self.targets[tag] = (r,rect)
            y += h
        for tag in ("id_header","date_header","corner"):
            c.tag_raise(tag)
        self.grid_height=y
        self.fit_scrollregion()
        self.sync_headers()
        self.update_period()
        self.selected = None
        self.update_matches()
        if preserve and self.draft:
            self.select_draft()
            return
        if not cards:
            self.new_record()
            return
        row, rect = next((p for p in cards if p[0][-1] == focus and p[0][1] == self.kind),
                         next((p for p in cards if p[0][-1]==focus), max(cards,key=lambda p:p[0][0])))
        self.show(row, rect, preserve)
        _, _, x, y0 = c.coords(rect)
        c.xview_moveto(max(0,x+8-c.winfo_width())/total)
        c.yview_moveto(0 if preserve else max(0,y0+8-c.winfo_height())/y)

    def show(self, r, rect, preserve=False):
        self.draft = False
        dt, self.kind, ident, name, title, url, self.current = r
        self.outline_cell(self.canvas.coords(rect))
        if not preserve:
            self.fill()

    def browse(self,event):
        if self.fields["url"].instate(["disabled"]):
            return "break"
        import webbrowser
        url = self.fields["url"].get().strip()
        if url.lower().startswith(("http://","https://")):
            webbrowser.open(url)
        else:
            messagebox.showinfo(tr("打开页面"),tr("请填写 http:// 或 https:// 链接"))
        return "break"

    def link_cursor(self, *args):
        entry = self.fields["url"]
        url = entry.value.get().strip()
        entry.configure(cursor="hand2" if url.lower().startswith(("https://", "http://")) else "xterm")

    def add_field(self,key="",value="",suggested=False):
        line = ttk.Frame(self.lines)
        line.pack(fill="x")
        a,b = ttk.Entry(line,width=18,cursor="xterm"),ttk.Entry(line,cursor="xterm")
        a.suggestion = key if suggested else None
        a.value = tk.StringVar(value=key)
        b.value = tk.StringVar(value=value)
        for entry in (a,b):
            entry.configure(textvariable=entry.value)
            entry.pack(side="left",padx=4,fill="x" if entry is b else "none",expand=entry is b)
        pair = (a,b)
        self.pairs.append(pair)
        def remove():
            self.pairs.remove(pair)
            line.destroy()
            self.edited()
        button = ttk.Button(line,text=tr("移除"),width=9,command=remove)
        button.pack(side="right")
        def changed(*args):
            self.edited()
            filled = a.value.get() or b.value.get()
            if self.pairs[-1] == pair and filled:
                button.state(["!disabled"])
                self.add_field()
            elif not filled and self.pairs[-2:-1] == [pair]:
                trailing = self.pairs.pop()
                trailing[0].master.destroy()
                button.state(["disabled"])
        if not key and not value:
            button.state(["disabled"])
        for entry in pair:
            trace = entry.value.trace_add("write",changed)
            entry.bind("<Destroy>", lambda event, token=trace:
                       event.widget.value.trace_remove("write", token))
        def advance(event):
            index = self.pairs.index(pair)
            if event.widget is a:
                target = b
            elif index+1 < len(self.pairs):
                target = self.pairs[index+1][0]
            else:
                target = a
            target.focus_set()
            self.extra.update_idletasks()
            bottom = target.master.winfo_y()+target.master.winfo_height()
            if bottom > self.extra.canvasy(self.extra.winfo_height()):
                self.extra.yview_moveto((bottom-self.extra.winfo_height())/self.lines.master.winfo_height())
            return "break"
        for entry in pair:
            entry.bind("<Return>",advance)
            entry.bind("<KP_Enter>",advance)

    def snapshot(self):
        # StringVar traces can run before ttk.Entry has copied the new text.
        pairs = [(a.value.get(), b.value.get()) for a,b in self.pairs]
        return [w.value.get() for w in self.fields.values()], [p for p in pairs if any(p)]

    def fill(self):
        self.cancel_timer()
        self.filling = True
        active = self.draft or self.current is not None
        record = self.defaults if self.draft else (self.data[self.current] if active else {})
        for key,w in self.fields.items():
            w.value.set(record.get(key, ""))
            w.config(state="normal" if active else "disabled")
        for child in self.lines.winfo_children():
            child.destroy()
        self.pairs.clear()
        for key in self.custom_keys:
            self.add_field(key, record.get(key,""), suggested=key not in record)
        self.add_field()
        self.extra.yview_moveto(0)
        self.filling = False
        self.accept_panel()

    def accept_panel(self):
        self.clean = self.snapshot()
        for key, box in zip(STATUS, self.controls):
            self.flags[key].set(self.current is not None and key in self.data[self.current])
            box.configure(state="normal" if self.current is not None else "disabled")
        self.set_pending(False)

    def set_pending(self, pending):
        if self.selected:
            self.canvas.itemconfigure(self.selected, outline=UNSAVED if pending else TEAL)

    def cancel_timer(self):
        if self.save_job is not None:
            self.after_cancel(self.save_job)
            self.save_job = None

    def edited(self, *args):
        if self.filling:
            return
        self.cancel_timer()
        pending = self.snapshot() != self.clean
        self.set_pending(pending)
        if pending:
            self.save_job = self.after(AUTOSAVE_MS, self.autosave)

    def autosave(self):
        self.save_job = None
        if self.drag or self.row_drag:
            self.save_job = self.after(250, self.autosave)
        else:
            self.leave(quiet=True)

    def panel_record(self):
        d = {k:w.get().strip() for k,w in self.fields.items()}
        if not d["id"] or not d["date"]:
            raise ValueError(tr("请填写 ID 和投稿日期。"))
        for key in ("date", *STATUS):
            if not d[key]:
                del d[key]
            else:
                try:
                    date = datetime.strptime(d[key].replace(".", "-"), "%Y-%m-%d")
                except ValueError:
                    raise ValueError(tr("日期格式应为 YYYY-MM-DD。")) from None
                d[key] = date.strftime("%Y-%m-%d")
        # Shared field names are prompts. Don't copy an unused field into every record.
        seen = set(self.fields) | set(LEGACY_DATES)
        for a,b in self.pairs:
            k,v = a.get().strip(),b.get()
            if not k and not v:
                continue
            if not k or k in seen:
                raise ValueError(tr("自定义字段名不能为空或重复"))
            seen.add(k)
            if v or k != a.suggestion:
                d[k] = v
        return d

    def leave(self, quiet=False):
        """Flush pending input before changing selection, opening a log or closing."""
        self.cancel_timer()
        if self.snapshot() == self.clean:
            self.set_pending(False)
            return True
        try:
            record = self.panel_record()
            index = len(self.data) if self.draft else self.current
            if not self.draft and record == self.data[index]:
                self.accept_panel()
            else:
                self.commit(index, record, keep_editor=True)
            return True
        except SAVE_ERRORS as exc:
            self.set_pending(True)
            if not quiet:
                messagebox.showerror(tr("未保存"), f"{exc}\n\n"+tr("请修正输入，或按 Ctrl+Z 撤回尚未写入的修改。"), parent=self)
            return False

    def commit(self, index=None, record=None, *, keep_editor=False, kind=None):
        path = self.path or LOG_DIR / datetime.now().strftime("submissions-%Y%m%d-%H%M%S-%f.json")
        editing = keep_editor and not self.draft
        same_card = editing and all(
            self.data[index].get(k, "") == record.get(k, "") for k in (*KEYS, *STATUS))
        self.raw, self.data, self.rows, self.undo_count, focus = write_record(
            path, self.raw, self.data, self.undo_limit, index, record)
        self.path = path
        self.reindex()
        self.draft = False
        if kind:
            self.kind = kind
        if keep_editor:
            # Leave the widgets, focus, selection and insertion point intact as the user types.
            self.current = index
            self.accept_panel()
            if same_card:
                self.update_matches()
                return
        if editing:
            left, top = self.canvas.canvasx(0), self.canvas.canvasy(0)
        self.draw(focus=focus, preserve=keep_editor)
        if editing:
            self.canvas.xview_moveto(left/self.region[2])
            self.canvas.yview_moveto(top/self.region[3])
        if keep_editor:
            self.reveal_selection()

    def undo(self, event=None):
        self.cancel_timer()
        if self.snapshot() != self.clean:
            self.fill()
            self.update_matches()
        elif self.undo_count:
            try:
                self.commit()
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("无法撤回"), str(exc), parent=self)
        return "break"


if __name__ == "__main__":
    Viewer().mainloop()

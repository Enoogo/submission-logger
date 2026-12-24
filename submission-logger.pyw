import json
import colorsys
import re
import random
import hashlib
import sqlite3
from contextlib import contextmanager
from collections import Counter
from bisect import bisect_right
import tempfile
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, colorchooser
from tkinter.font import Font
from pathlib import Path
from datetime import datetime, timedelta
from typing import NamedTuple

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
    '状态日期不能早于投稿日期': 'A status cannot precede submission.',
    '请至少保留一条「已提交」状态。': 'Keep at least one Submitted status for this submission.',
    '允许一稿多投': 'Allow multiple submissions',
    '已关闭一稿多投，不能重复添加「已提交」。': 'Multiple submissions are off. This record already has a Submitted status.',
    '同一稿件的投稿时间重叠。请先登记上一家的决定日期，或在设置中开启「允许一稿多投」。':
        'Submissions for this manuscript overlap. Enter the previous decision date or enable Allow multiple submissions in Settings.',
    '状态': 'Status',
    '状态日期': 'Status date',
    '字段': 'Field',
    '值': 'Value',
    '请同时填写状态名称和日期。': 'Enter both the status name and its date.',
    '无法保存状态选项': 'Could not save status choices',
    '状态管理': 'Manage statuses',
    '大视图': 'Overview',
    '时间轴': 'Timeline',
    '文章': 'Manuscript',
    '新期刊': 'New journal',
    '下拉选项顺序': 'Dropdown order',
    '上移': 'Move up',
    '下移': 'Move down',
    '新名称': 'New name',
    '重命名': 'Rename',
    '合并': 'Merge',
    '自定义状态已在其他窗口修改，请重新打开设置。': 'Custom statuses changed in another window. Reopen Settings.',
    '显示已删除的选项': 'Show removed choices',
    '删除选项': 'Remove choice',
    '恢复选项': 'Restore choice',
    '文字颜色': 'Text color',
    '卡片底色': 'Card color',
    '请输入六位十六进制颜色码，例如 #3354aa。': 'Enter a six-digit hex color such as #3354aa.',
    '自动保存': 'Autosave',
    '停顿约一秒后写入日志。': 'Write edits after about one second.',
    '按 Ctrl+S 保存全部修改。': 'Press Ctrl+S to save all edits.',
    '保存更改': 'Save changes',
    '当前日志有未保存的更改，是否保存？': 'Save changes to the current log?',
    '保存失败。更改仍保留在窗口中。': 'Could not save. Your changes are still in this window.',
    '重置配色': 'Reset colors',
    '进行中': 'In progress',
    '已出结果': 'Decided',
    '已删除': 'Removed',
    '请先为原有的自定义字段 status 改名。': 'Please rename the existing custom field named status.',
    '文件已被其他程序修改，请先刷新，避免覆盖。': 'The file has changed. Refresh before saving.',
    '期刊': 'Journal',
    '标题': 'Title',
    '链接': 'URL',
    '打开页面': 'Open page',
    '查找': 'Find',
    '无匹配': 'No matches',
    '请先保存': 'Save first',
    '撤回步数': 'Undo steps',
    '清空所有撤回历史': 'Clear all undo history',
    '清空所有日志的撤回和重做记录？日志内容不会改变，此操作无法撤销。': 'Clear undo and redo history for all logs? Your submissions will stay intact. This cannot be undone.',
    '撤回步数须为 0 到 1000 的整数。': 'Enter a whole number from 0 to 1000.',
    '无法读取撤回历史': 'Could not read undo history',
    '无法撤回': 'Could not undo',
    '无法重做': 'Could not redo',
    '撤回历史已更改，请刷新日志。': 'Undo history has changed. Refresh the log.',
    '请填写 ID。': 'Enter a manuscript ID.',
    '日期格式应为 YYYY-MM-DD。': 'Use YYYY-MM-DD for dates.',
    '请修正输入，或按 Ctrl+Z 撤回尚未写入的修改。': 'Correct the entry or press Ctrl+Z to undo the pending edits.',
    '删除本次投稿及全部关联状态': 'Delete this submission and all its statuses',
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
    '未保存': 'Could not save',
    '投稿日志': 'Submission logs',
    '所有文件': 'All files',
    '无法读取日志': 'Could not open log',
    '稿件 ID': 'ID',
    '请填写 http:// 或 https:// 链接': 'Enter an http:// or https:// URL.',
    '移除': 'Remove',
    '自定义字段名不能为空或重复': 'Custom field names must be unique and cannot be empty.',
    '语言': 'Language',
    '滚轮方向': 'Mouse wheel',
    '默认左右，Ctrl 上下': 'Horizontal, Ctrl for vertical',
    '默认上下，Ctrl 左右': 'Vertical, Ctrl for horizontal',
    '同格排列': 'Cards in a cell',
    '左右排列': 'Side by side',
    '上下排列': 'Stacked',
    '打开时定位': 'Open at',
    '左上': 'Top left',
    '右上': 'Top right',
    '左下': 'Bottom left',
    '右下': 'Bottom right',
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



def timeline(events, mode, show_empty=True):
    """Include the next calendar period even when gaps in the log are hidden."""
    fmt = FORMATS[mode]
    first, last = (events[0][0], events[-1][0]) if events else (datetime.now(),)*2
    if not show_empty:
        labels = sorted({event[0].strftime(fmt) for event in events}) or [last.strftime(fmt)]
    elif mode == 2:
        labels = [(first+timedelta(days=i)).strftime(fmt) for i in range((last-first).days+1)]
    elif mode == 1:
        labels = [f"{m//12:04d}.{m%12+1:02d}" for m in
                  range(first.year*12+first.month-1, last.year*12+last.month)]
    else:
        labels = [f"{y:04d}" for y in range(first.year,last.year+1)]
    if mode == 0:
        labels.append(f"{last.year+1:04d}")
    elif mode == 1:
        labels.append(f"{last.year + last.month//12:04d}.{last.month%12+1:02d}")
    else:
        labels.append((last+timedelta(days=1)).strftime(fmt) if last.date() < datetime.max.date()
                      else "10000.01.01")
    return labels


VIEWS = ("年","月","日")
EXPORT_NAMES = ("Yearly", "Monthly", "Daily", "Overview")
EVENT_NAMES = {"投稿":"Submitted", "外审中":"Under Review", "返修中":"Revision",
               "大修":"Major Revision", "小修":"Minor Revision", "录用":"Accepted", "拒稿":"Rejected"}
CHINESE_NAMES = {"投稿":"已提交", "录用":"已录用", "拒稿":"已拒稿"}
OPEN_POSITIONS = {"top_left":"左上", "top_right":"右上", "bottom_left":"左下", "bottom_right":"右下"}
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


KEYS = ("id", "journal", "title", "url", "status")
LEGACY_DATES = {"date":"投稿", "rejection_date":"拒稿", "acceptance_date":"录用",
                "拒稿日期":"拒稿", "录用日期":"录用"}
BUILTIN_NAMES = {value.casefold():key for key,value in EVENT_NAMES.items()}
DEFAULT_KEYS = BUILTIN_NAMES.copy()
BUILTIN_NAMES.update({value:key for key,value in CHINESE_NAMES.items()})
FIXED_STATUSES = frozenset(("投稿","录用","拒稿"))
EDITABLE_STATUSES = EVENT_NAMES.keys() - FIXED_STATUSES
# Palette keys and the saved menu order are independent of the display language.
COLORS = {"投稿": ("#dfedff","#1959a5"), "拒稿": ("#ffe4e5","#ae3444"),
          "录用": ("#d9f5e5","#137349"), "外审中": ("#dff5f6","#126a76"),
          "返修中": ("#eee8ff","#63449f"), "大修": ("#ffe9d9","#994819"),
          "小修": ("#fff4d4","#805e10")}
URL_COLOR = "#3354aa"


def random_hue(used):
    """Pick a hue distinct from built-in and previously assigned colors."""
    taken = [212, 353, 150, 186, 260, 22, 46, *used]
    gaps = [min(180-abs(abs(h-other)-180) for other in taken) for h in range(360)]
    margin = min(28, max(gaps))
    return random.choice([h for h, gap in enumerate(gaps) if gap >= margin])


def hue_colors(hue):
    def color(lightness, saturation):
        rgb = colorsys.hls_to_rgb(hue / 360, lightness, saturation)
        return "#%02x%02x%02x" % tuple(round(c*255) for c in rgb)
    return color(.935, .78), color(.29, .68)


def muted(color):
    # Mix the background with near-white gray, leaving the lettering untouched.
    return "#" + "".join(f"{round(int(color[i:i+2],16)*.55+250*.45):02x}" for i in (1,3,5))


def hex_color(value):
    digits = value.strip().removeprefix("#")
    if re.fullmatch(r"[0-9a-fA-F]{6}", digits):
        return "#" + digits.lower()
    return None


class StatusChoice(NamedTuple):
    name: str
    hue: int
    background: str | None = None
    foreground: str | None = None
    removed: bool = False

    def colors(self):
        bg, fg = hue_colors(self.hue)
        return self.background or bg, self.foreground or fg


def status_label(kind):
    return EVENT_NAMES.get(kind, kind) if EN else CHINESE_NAMES.get(kind,kind)


def ordered_status_keys(options, palette):
    known = [*DEFAULT_KEYS, *palette]
    saved = options.get("status_order", [])
    if not isinstance(saved, list):
        return known
    available = set(known)
    return list(dict.fromkeys([key for key in saved if isinstance(key,str) and key in available] + known))


def status_labels(order, choices, exclude=None):
    return [status_label(DEFAULT_KEYS[key]) if key in DEFAULT_KEYS else choices[key].name
            for key in order if key != exclude and (key in DEFAULT_KEYS or not choices[key].removed)]


class StatusBox(ttk.Combobox):
    """Use Tk's editable combobox and style its listbox after Tk fills it."""
    def __init__(self, parent, colors, **kwargs):
        self.colors = colors
        super().__init__(parent, postcommand=self.prepare_popup, **kwargs)

    def prepare_popup(self):
        self.after_idle(self.color_popup)

    def color_popup(self):
        popup = self.tk.call("ttk::combobox::PopdownWindow", self._w)
        box = f"{popup}.f.l"
        if not self.tk.call("winfo", "exists", box):
            return
        for index, name in enumerate(self["values"]):
            bg,fg = self.colors(name)
            self.tk.call(box, "itemconfigure", index, "-foreground", fg,
                         "-selectforeground", fg, "-selectbackground", bg)


class Event(NamedTuple):
    date: datetime
    kind: str
    ident: str
    journal: str
    title: str
    url: str
    position: int
    index: int


def status_kind(name):
    return BUILTIN_NAMES.get(name.casefold(), name)


def stored_status_name(kind):
    # Preserve the original JSON spellings, including existing "Under Review" entries.
    name = EVENT_NAMES.get(kind,kind)
    return name.lower() if kind in CHINESE_NAMES else name


def status_entry(kind, date):
    return {"name": stored_status_name(kind), "date": date}


def status_order(item):
    # On the same day keep submission first and a decision last.
    return item["date"], {"submitted":-1, "accepted":1, "rejected":1}.get(item["name"], 0)


def normalized_date(text):
    try:
        return datetime.strptime(text.strip().replace(".", "-"), "%Y-%m-%d").date().isoformat()
    except ValueError:
        raise ValueError(tr("日期格式应为 YYYY-MM-DD。")) from None


def parse(raw):
    return parse_records(json.loads(raw.decode("utf-8-sig")))


def parse_records(data):
    """Normalize old log entries and undo steps before validating or writing them."""
    if not isinstance(data, list):
        raise ValueError(tr("需要 JSON 数组"))
    records, events = [], []
    for i, source in enumerate(data):
        if not isinstance(source, dict):
            raise ValueError(f"Record {i+1} must be an object." if EN else f"第 {i+1} 条记录应为对象")
        d = source.copy()
        entries = d.pop("status", [])
        if isinstance(entries, str) and "date" in d:
            raise ValueError(tr("请先为原有的自定义字段 status 改名。"))
        if not isinstance(entries, list) or not all(isinstance(v, str) for v in d.values()):
            raise ValueError(f"Record {i+1} needs a status list and text fields." if EN
                             else f"第 {i+1} 条记录的 status 应为数组，其他字段应为文本。")
        if not d.get("id","").strip():
            raise ValueError(tr("请填写 ID。"))
        d.setdefault("journal","")
        d.setdefault("title","")
        url = d.get("url", "")
        if url and not url.lower().startswith(("http://", "https://")):
            raise ValueError(tr("链接应以 http:// 或 https:// 开头"))
        history = []
        for item in entries:
            if (not isinstance(item, dict) or set(item) != {"name", "date"} or
                    not all(isinstance(v, str) and v.strip() for v in item.values())):
                raise ValueError(f"Record {i+1}: each status needs a name and date." if EN
                                 else f"第 {i+1} 条记录的每个状态都需要 name 和 date。")
            kind = status_kind(item["name"].strip())
            history.append(status_entry(kind, normalized_date(item["date"])))
        for key, kind in LEGACY_DATES.items():
            if key in d:
                entry = status_entry(kind, normalized_date(d.pop(key)))
                old = next((s for s in history if s["name"] == entry["name"]), None)
                if old and old != entry:
                    raise ValueError(f"Record {i+1} has conflicting dates for {key}." if EN
                                     else f"第 {i+1} 条记录的 {key} 日期冲突。")
                if not old:
                    history.append(entry)
        if not any(s["name"] == "submitted" for s in history):
            raise ValueError(tr("请至少保留一条「已提交」状态。"))
        if sum(s["name"] in ("rejected", "accepted") for s in history) > 1:
            raise ValueError(tr("同一次投稿只能选择一种结果"))
        history.sort(key=status_order)
        if history[0]["name"] != "submitted":
            raise ValueError(tr("状态日期不能早于投稿日期"))
        d["status"] = history
        records.append(d)
        for pos, item in enumerate(history):
            events.append(Event(datetime.fromisoformat(item["date"]), status_kind(item["name"]),
                                d["id"], d["journal"], d["title"], url, pos, i))
    return records, sorted(events, key=lambda e: e.date)


class SubmissionLimitError(ValueError):
    pass


def check_submission_limits(records, original):
    """Reject new conflicts only. Older parallel submissions must remain editable."""
    def periods(data):
        result = {}
        for i, record in enumerate(data):
            history = record["status"]
            start = history[0]["date"]
            end = next((s["date"] for s in history if s["name"] in ("accepted","rejected")), None)
            count = sum(s["name"] == "submitted" for s in history)
            result[i] = record["id"], start, end, count
        return result

    def overlaps(a, b):
        if not a or not b or a[0] != b[0]:
            return False
        # A new submission on the day of a decision is allowed.
        return (a[2] is None or b[1] < a[2]) and (b[2] is None or a[1] < b[2])

    old, new = periods(original), periods(records)
    for i, period in new.items():
        previous = old.get(i)
        if previous == period:
            continue
        if period[3] > (previous[3] if previous else 1):
            raise SubmissionLimitError(tr("已关闭一稿多投，不能重复添加「已提交」。"))
        for j, other in new.items():
            if i != j and overlaps(period,other) and not overlaps(previous,old.get(j)):
                raise SubmissionLimitError("#"+period[0]+"  "+tr("同一稿件的投稿时间重叠。请先登记上一家的决定日期，或在设置中开启「允许一稿多投」。"))


@contextmanager
def history_db(buffer=None):
    """Serialize modifications by windows that share the same settings folder."""
    if buffer is None:
        CONFIG.parent.mkdir(parents=True, exist_ok=True)
        db = sqlite3.connect(CONFIG.with_name("undo.sqlite3"), timeout=2)
    else:
        db = buffer.db
    try:
        with db:
            db.execute("BEGIN IMMEDIATE")
            for table in ("undo", "redo"):
                db.execute(f"""CREATE TABLE IF NOT EXISTS {table} (
                    step INTEGER PRIMARY KEY, log TEXT NOT NULL, digest BLOB NOT NULL,
                    pos INTEGER NOT NULL, action TEXT NOT NULL, previous TEXT)""")
            db.execute("CREATE INDEX IF NOT EXISTS by_log ON undo(log, step)")
            db.execute("CREATE INDEX IF NOT EXISTS redo_by_log ON redo(log, step)")
            db.execute("""CREATE TABLE IF NOT EXISTS status_choices (
                key TEXT PRIMARY KEY, name TEXT NOT NULL, hue INTEGER NOT NULL)""")
            db.execute("""CREATE TABLE IF NOT EXISTS status_preferences (
                key TEXT PRIMARY KEY, background TEXT, foreground TEXT,
                removed INTEGER NOT NULL DEFAULT 0)""")
            yield db
    finally:
        if buffer is None:
            db.close()


class ExternalChangeError(OSError):
    def __init__(self):
        super().__init__(tr("文件已被其他程序修改，请先刷新，避免覆盖。"))


def log_key(path):
    return os.path.normcase(str(path.resolve()))


def trim_history(db, key, limit):
    for table in ("undo", "redo"):
        db.execute(f"""DELETE FROM {table} WHERE log=? AND step <= (
            SELECT step FROM {table} WHERE log=? ORDER BY step DESC LIMIT 1 OFFSET ?)""",
            (key, key, limit))


def resize_history(limit):
    with history_db() as db:
        if limit == 0:
            db.execute("DELETE FROM undo")
            db.execute("DELETE FROM redo")
        else:
            for key, in db.execute("SELECT log FROM undo UNION SELECT log FROM redo").fetchall():
                trim_history(db, key, limit)


def history_count(db, key):
    return db.execute("""SELECT (SELECT count(*) FROM undo WHERE log=?),
                                (SELECT count(*) FROM redo WHERE log=?)""", (key,key)).fetchone()


def check_history(db, key, raw):
    # A replaced or externally edited file must not inherit stale record indices.
    digest = hashlib.sha256(raw).digest() if raw is not None else None
    for table in ("undo", "redo"):
        head = db.execute(f"SELECT digest FROM {table} WHERE log=? ORDER BY step DESC LIMIT 1",
                          (key,)).fetchone()
        if head and head[0] != digest:
            db.execute("DELETE FROM undo WHERE log=?", (key,))
            db.execute("DELETE FROM redo WHERE log=?", (key,))
            break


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


def read_choices(db):
    rows = db.execute("""SELECT c.key,c.name,c.hue,p.background,p.foreground,p.removed
        FROM status_choices c LEFT JOIN status_preferences p ON p.key=c.key ORDER BY c.rowid""")
    return {key:StatusChoice(name,hue,bg,fg,bool(removed)) for key,name,hue,bg,fg,removed in rows}


def save_choices(db, changes):
    for key, choice in changes.items():
        if choice is None:
            db.execute("DELETE FROM status_preferences WHERE key=?", (key,))
            db.execute("DELETE FROM status_choices WHERE key=?", (key,))
            continue
        db.execute("""INSERT INTO status_choices(key,name,hue) VALUES (?,?,?)
            ON CONFLICT(key) DO UPDATE SET name=excluded.name,hue=excluded.hue""",
            (key,choice.name,choice.hue))
        db.execute("""INSERT OR REPLACE INTO status_preferences
            (key,background,foreground,removed) VALUES (?,?,?,?)""",
            (key,choice.background,choice.foreground,choice.removed))


class PendingLog:
    """A private working copy of one log's history and status choices until Ctrl+S."""
    def __init__(self, path, raw, records):
        self.path = path
        self.key = log_key(path)
        self.saved_raw = raw
        self.saved = records
        self.originals = list(records)
        self.deleted = []
        self.dirty = set()
        self.db = sqlite3.connect(":memory:")
        with history_db() as disk, history_db(self):
            self.history_heads = self.heads(disk)
            self.copy_steps(disk, self.db)
            self.choices = read_choices(disk)
            save_choices(self.db, self.choices)

    def heads(self, db):
        return tuple(db.execute(f"SELECT max(step) FROM {table} WHERE log=?",
                                (self.key,)).fetchone()[0] for table in ("undo","redo"))

    def copy_steps(self, source, target):
        for table in ("undo","redo"):
            target.execute(f"DELETE FROM {table} WHERE log=?", (self.key,))
            rows = source.execute(f"""SELECT log,digest,pos,action,previous FROM {table}
                                    WHERE log=? ORDER BY step""", (self.key,))
            target.executemany(f"""INSERT INTO {table}(log,digest,pos,action,previous)
                                   VALUES(?,?,?,?,?)""", rows)

    def track(self, before, after, index):
        # Keep each surviving submission paired with its disk version after a deletion.
        if len(after) < len(before):
            self.deleted.append((index,before[index],self.originals.pop(index)))
        elif len(after) > len(before):
            original = None
            for i in range(len(self.deleted)-1,-1,-1):
                pos, record, baseline = self.deleted[i]
                if pos == index and record == after[index]:
                    original = baseline
                    self.deleted.pop(i)
                    break
            self.originals.insert(index,original)
        if after == self.saved:
            self.originals = list(self.saved)
            self.deleted.clear()
        self.dirty = {i for i,record in enumerate(after) if record != self.originals[i]}

    def resize(self, limit):
        with history_db() as disk:
            self.history_heads = self.heads(disk)
        with self.db:
            trim_history(self.db,self.key,limit)

    def save_status_settings(self, current, changes, options):
        # Explicit preference changes for existing names survive discarding log edits.
        # A new or renamed status that only exists in this draft stays with the draft.
        direct = {k:v for k,v in changes.items() if current.get(k) == self.choices.get(k)}
        if not direct:
            save_preferences(options)
            return
        with history_db() as disk:
            stored = read_choices(disk)
            if any(stored.get(k) != self.choices.get(k) for k in direct):
                raise ValueError(tr("自定义状态已在其他窗口修改，请重新打开设置。"))
            save_choices(disk,direct)
            save_preferences(options)
        for key,choice in direct.items():
            if choice is None:
                self.choices.pop(key,None)
            else:
                self.choices[key] = choice

    def save(self, raw, limit):
        with history_db() as disk:
            if self.saved_raw is not None and self.path.read_bytes() != self.saved_raw:
                raise ExternalChangeError()
            if self.history_heads != self.heads(disk):
                raise ValueError(tr("撤回历史已更改，请刷新日志。"))
            working = read_choices(self.db)
            changes = {k:working.get(k) for k in dict.fromkeys([*working,*self.choices])
                       if self.choices.get(k) != working.get(k)}
            stored = read_choices(disk)
            for key in list(changes):
                if stored.get(key) != self.choices.get(key):
                    if key not in self.choices and key in working:
                        # Another window already assigned colors for this new status.
                        del changes[key]
                    elif stored.get(key) != changes[key]:
                        raise ValueError(tr("自定义状态已在其他窗口修改，请重新打开设置。"))
            save_choices(disk,changes)
            self.copy_steps(self.db,disk)
            trim_history(disk,self.key,limit)
            replace_log(self.path,self.saved_raw,raw)

    def close(self):
        self.db.close()


def renamed_statuses(record, renames):
    """Merge names within one submission, retaining distinct dates and unrelated duplicates."""
    history = record["status"]
    targets = {name.casefold():name for name in renames.values()}
    result, seen = [], {}
    for item in history:
        key = item["name"].casefold()
        name = renames.get(key, targets.get(key, item["name"]))
        identity = (name.casefold(), item["date"])
        if identity[0] in targets:
            if identity in seen and seen[identity] != key:
                continue
            seen[identity] = key
        result.append({"name":name, "date":item["date"]})
    return result


def restore_rename(db, updated, saved):
    """Reverse one batch without rolling back independent color edits made later."""
    records = []
    for index, statuses in saved["records"]:
        records.append((index, updated[index]["status"]))
        updated[index] = dict(updated[index], status=statuses)
    current = read_choices(db)
    choices = {}
    for key, value in saved["choices"].items():
        expected = saved["expected"][key]
        if current.get(key) == (StatusChoice(*expected) if expected else None):
            choices[key] = StatusChoice(*value) if value else None
    save_choices(db, choices)
    return json.dumps({"records":records, "choices":{key:current.get(key) for key in choices},
                       "expected":choices}, ensure_ascii=False)


def write_change(db, path, raw, updated, limit, index, action, previous, source=None, *,
                 options=None, check_against=None, buffer=None):
    """Write one log revision and its inverse in the caller's history transaction."""
    key = log_key(path)
    parsed, events = parse_records(updated)
    if check_against is not None:
        check_submission_limits(parsed, check_against)
    new_raw = (json.dumps(parsed, ensure_ascii=False, indent=2)+"\n").encode()
    digest = hashlib.sha256(new_raw).digest()
    if source:
        db.execute(f"""UPDATE {source} SET digest=? WHERE step=(
            SELECT max(step) FROM {source} WHERE log=?)""", (digest, key))
    else:
        db.execute("DELETE FROM redo WHERE log=?", (key,))
    if limit:
        destination = "redo" if source == "undo" else "undo"
        db.execute(f"INSERT INTO {destination}(log,digest,pos,action,previous) VALUES (?,?,?,?,?)",
                   (key, digest, index, action, previous))
    trim_history(db, key, limit)
    counts = history_count(db, key)
    if options is not None:
        save_preferences(options)
    if buffer is None:
        replace_log(path, raw, new_raw)
    return new_raw, parsed, events, counts, index


def write_record(path, raw, data, limit, index=None, record=None, *, redo=False, allow_multiple=True, buffer=None):
    """Apply a change, or replay a saved step and push its inverse to the other stack."""
    key = log_key(path)
    with history_db(buffer) as db:
        check_history(db, key, raw)
        updated = data.copy()
        source = None
        if index is None:
            source = "redo" if redo else "undo"
            step = db.execute(f"""SELECT step, pos, action, previous FROM {source}
                WHERE log=? ORDER BY step DESC LIMIT 1""", (key,)).fetchone()
            if not step:
                raise ValueError(tr("撤回历史已更改，请刷新日志。"))
            step_id, index, action, previous = step
            db.execute(f"DELETE FROM {source} WHERE step=?", (step_id,))
            if action == "rename":
                previous = restore_rename(db, updated, json.loads(previous))
                return write_change(db,path,raw,updated,limit,index,action,previous,source,buffer=buffer)
            # Each stored step describes the operation being reversed.
            action = {"insert":"delete", "delete":"insert", "edit":"edit"}[action]
            record = json.loads(previous) if previous is not None else None
        else:
            action = "insert" if index == len(data) else ("delete" if record is None else "edit")

        previous = None
        if action == "insert":
            updated.insert(index, record)
        else:
            previous = json.dumps(data[index], ensure_ascii=False)
            if action == "delete":
                updated.pop(index)
            else:
                updated[index] = record

        check = not allow_multiple and source is None and action != "delete"
        return write_change(db,path,raw,updated,limit,index,action,previous,source,
                            check_against=data if check else None, buffer=buffer)


class StatusManager(ttk.Frame):
    """Edit a private copy until the settings dialog is saved."""
    def __init__(self, parent, viewer):
        super().__init__(parent, padding=16)
        self.original = viewer.palette.copy()
        self.choices = viewer.palette.copy()
        self.builtin_colors = viewer.builtin_colors.copy()
        self.order = ordered_status_keys(viewer.options, self.choices)
        self.records = viewer.data
        self.counts = Counter(item["name"].casefold() for d in self.records for item in d["status"])
        self.renames = {}
        self.show_removed = tk.BooleanVar(self, False)
        head = ttk.Frame(self)
        head.pack(fill="x", pady=(0,8))
        ttk.Label(head, text=tr("下拉选项顺序"), font=(FONT,11,"bold")).pack(side="left")
        self.up = ttk.Button(head,text="↑ "+tr("上移"),width=-7,command=lambda:self.move(-1))
        self.down = ttk.Button(head,text="↓ "+tr("下移"),width=-7,command=lambda:self.move(1))
        self.up.pack(side="left",padx=(12,4))
        self.down.pack(side="left")
        ttk.Checkbutton(head, text=tr("显示已删除的选项"), variable=self.show_removed,
                        command=self.refresh).pack(side="right")
        pane = ttk.Frame(self)
        pane.pack(fill="both", expand=True)
        self.hex_entries = {}
        self.hex_errors = {}
        self.layout_job = None
        ttk.Style(self).configure("Status.Treeview", rowheight=Font(self,family=FONT,size=10).metrics("linespace")+10)
        tree = self.tree = ttk.Treeview(pane, columns=("name","fg","bg"), show="headings",
                                         selectmode="browse", height=8, style="Status.Treeview")
        for col,label,width in (("name","状态",180),("fg","文字颜色",104),("bg","卡片底色",104)):
            align = "w" if col=="name" else "center"
            tree.heading(col, text=tr(label), anchor=align)
            tree.column(col, width=width, stretch=col=="name", anchor=align)
        scroll = ttk.Scrollbar(pane, command=tree.yview)
        scroll.pack(side="right",fill="y")
        def scrolled(first, last):
            scroll.set(first,last)
            self.layout_entries()
        tree.configure(yscrollcommand=scrolled)
        tree.bind("<Configure>",self.layout_entries)
        tree.bind("<Map>",self.layout_entries)
        tree.pack(fill="both",expand=True)
        tree.bind("<<TreeviewSelect>>", self.preview)
        tree.bind("<Alt-Up>",lambda e:self.move(-1))
        tree.bind("<Alt-Down>",lambda e:self.move(1))
        edit = ttk.Frame(self)
        edit.pack(fill="x",pady=(12,0))
        ttk.Label(edit,text=tr("新名称")).pack(side="left",padx=(0,8))
        self.new_name = tk.StringVar(self)
        self.name_box = StatusBox(edit, self.option_colors, textvariable=self.new_name,width=18)
        self.name_box.pack(side="left",fill="x",expand=True)
        self.name_box.bind("<Return>",self.rename)
        self.name_box.bind("<MouseWheel>",lambda e:"break")
        self.rename_button = ttk.Button(edit,text=tr("重命名"),command=self.rename,width=-10)
        self.rename_button.pack(side="left",padx=(8,0))
        self.rename_hint = ttk.Label(self,foreground="#526477",wraplength=425)
        self.rename_hint.pack(anchor="w",pady=(4,0))
        self.new_name.trace_add("write",self.rename_preview)
        tree.bind("<F2>",self.start_rename)
        tree.bind("<Double-Button-1>",self.start_rename)
        preview = ttk.Frame(self)
        preview.pack(fill="x", pady=(12,10))
        self.samples = []
        for i,caption in enumerate(("进行中","已出结果")):
            preview.columnconfigure(i, weight=1, uniform="sample")
            ttk.Label(preview, text=tr(caption), foreground="#526477").grid(row=0,column=i,sticky="w",padx=4)
            sample = tk.Label(preview, font=(FONT,10,"bold"),width=1,height=2,anchor="w",padx=10)
            sample.grid(row=1,column=i,padx=3,pady=4,sticky="ew")
            self.samples.append(sample)
        buttons = ttk.Frame(self)
        buttons.pack(fill="x")
        self.color_buttons = []
        for text,cmd in (("文字颜色",lambda:self.pick("foreground")),
                         ("卡片底色",lambda:self.pick("background")),("重置配色",self.reset)):
            button = ttk.Button(buttons, text=tr(text), width=-9, command=cmd)
            button.pack(side="left",padx=(0,5))
            self.color_buttons.append(button)
        self.remove = ttk.Button(buttons, command=self.toggle_removed, width=-10)
        self.remove.pack(side="right")
        note = ("Enter a hex code such as #3354aa or use the color pickers."
                if EN else "可以直接输入六位色码（如 #3354aa），也可以点击按钮选色。")
        ttk.Label(self,text=note,wraplength=465,foreground="#526477").pack(anchor="w",pady=(12,0))
        self.refresh()

    def selected_key(self):
        selected = self.tree.selection()
        return self.keys[int(selected[0])] if selected else None

    def layout_entries(self, event=None):
        if self.layout_job is None:
            self.layout_job = self.after_idle(self.place_entries)

    def destroy(self):
        if self.layout_job is not None:
            self.after_cancel(self.layout_job)
            self.layout_job = None
        super().destroy()

    def place_entries(self):
        self.layout_job = None
        for (key,field), entry in self.hex_entries.items():
            box = self.tree.bbox(entry.row, "fg" if field=="foreground" else "bg")
            if box:
                x,y,width,height = box
                entry.place(x=x+4, y=y+2, width=width-8, height=height-4)
            else:
                entry.place_forget()

    def make_hex_entry(self, iid, key, field, color, editable):
        slot = (key, field)
        value = tk.StringVar(self, self.hex_errors.get(slot,color))
        entry = self.hex_entries[slot] = tk.Entry(
            self.tree, textvariable=value, font=("Consolas",10), justify="center", bd=0,
            highlightthickness=1, highlightbackground="#c8d4dd", highlightcolor=TEAL,
            fg=INK, readonlybackground="#eef1f4", exportselection=False)
        entry.row, entry.value = iid, value
        if not editable:
            entry.configure(state="readonly", fg="#647484")

        def activate(event):
            if event.type == tk.EventType.ButtonPress and entry.focus_get() is entry:
                return
            if self.tree.selection() != (iid,):
                self.tree.selection_set(iid)
                self.tree.focus(iid)
            entry.focus_set()
            if hex_color(value.get()):
                entry.initial = value.get()
            entry.selection_range(0,"end")
            entry.icursor("end")
            return "break"

        def changed(*_):
            code = hex_color(value.get())
            entry.configure(highlightbackground="#c8d4dd" if code else UNSAVED,
                            highlightcolor=TEAL if code else UNSAVED)
            if not code:
                self.hex_errors[slot] = value.get()
                return
            self.hex_errors.pop(slot,None)
            self.apply_color(key,field,code)
            bg,fg = self.builtin_colors[DEFAULT_KEYS[key]] if key in DEFAULT_KEYS else self.choices[key].colors()
            self.tree.tag_configure(iid,foreground=fg,background=bg)
            self.tree.set(iid,"fg" if field=="foreground" else "bg",code)
            self.rename_preview()

        def finish(event):
            if slot not in self.hex_errors:
                value.set(hex_color(value.get()))
                self.tree.focus_set()
            else:
                self.bell()
            return "break"

        def escape(event):
            value.set(getattr(entry,"initial",color))
            self.tree.focus_set()
            return "break"

        entry.bind("<Button-1>",activate)
        entry.bind("<FocusIn>",activate)
        entry.bind("<Return>",finish)
        entry.bind("<Escape>",escape)
        entry.bind("<MouseWheel>",lambda e:self.tree.yview_scroll(-int(e.delta/120),"units") or "break")
        if editable:
            trace = value.trace_add("write",changed)
            entry.bind("<Destroy>",lambda e:value.trace_remove("write",trace))
            if slot in self.hex_errors:
                changed()

    def validate_colors(self):
        if not self.hex_errors:
            return True
        self.master.select(self)
        key,field = next(iter(self.hex_errors))
        entry = self.hex_entries[key,field]
        self.tree.selection_set(entry.row)
        self.tree.see(entry.row)
        self.update_idletasks()
        messagebox.showerror(tr("设置未保存"),tr("请输入六位十六进制颜色码，例如 #3354aa。"),
                             parent=self.winfo_toplevel())
        entry.focus_set()
        return False

    def option_colors(self, label):
        kind = status_kind(label)
        if kind in self.builtin_colors:
            return self.builtin_colors[kind]
        return self.choices[label.casefold()].colors()

    def move(self, step):
        key = self.selected_key()
        if key is not None:
            i = self.keys.index(key)
            if 0 <= i+step < len(self.keys):
                a, b = self.order.index(key), self.order.index(self.keys[i+step])
                self.order[a],self.order[b] = self.order[b],self.order[a]
                self.refresh(key)
        return "break"

    def start_rename(self, event=None):
        key = self.selected_key()
        if key in self.choices and not self.choices[key].removed:
            self.new_name.set(self.choices[key].name)
            self.name_box.focus_set()
            self.name_box.selection_range(0,"end")
        return "break"

    def target(self):
        name = self.new_name.get().strip()
        kind = status_kind(name)
        if kind in EVENT_NAMES:
            return stored_status_name(kind), True
        key = name.casefold()
        if key != self.selected_key() and key in self.choices:
            return self.choices[key].name, True
        return name, False

    def rename_preview(self, *_):
        key = self.selected_key()
        selected = self.choices.get(key)
        builtin = DEFAULT_KEYS.get(key)
        target, merge = self.target()
        enabled = selected and not selected.removed and target and target != selected.name
        self.rename_button.configure(text=tr("合并" if merge else "重命名"))
        self.rename_button.state(["!disabled"] if enabled else ["disabled"])
        if enabled:
            source = self.selected_key()
            count = sum(n for key,n in self.counts.items() if self.renames.get(key,key).casefold() == source)
            entries = "1 entry" if count == 1 else f"{count} entries"
            if merge:
                hint = (f"Merge {entries} in this log and use the target colors." if EN
                        else f"将合并当前日志中的 {count} 条状态，沿用目标状态的配色。")
            else:
                hint = (f"Rename {entries} in this log and keep the original colors." if EN
                        else f"将更新当前日志中的 {count} 条状态，保留原有配色。")
        elif self.renames:
            count = sum(self.counts[key] for key in self.renames)
            entries = "1 status entry" if count == 1 else f"{count} status entries"
            hint = (f"Save to update {entries} in this log." if EN
                    else f"点击「保存」后，当前日志中的 {count} 条状态将一起更新。")
        elif builtin in FIXED_STATUSES:
            hint = ("This status can move. Its name and colors are fixed." if EN
                    else "可调整顺序。此状态的名称和配色固定。")
        elif builtin:
            hint = ("Change the text and card colors below, or move this status." if EN
                    else "可调整顺序，也可在下方修改文字颜色和卡片底色。")
        else:
            hint = ("Rename matching entries in this log only." if EN
                    else "重命名会同步更新当前日志中的所有同名状态。")
        self.rename_hint.configure(text=hint)
        if enabled and merge:
            kind = status_kind(target)
            if kind in EVENT_NAMES:
                bg,fg = self.builtin_colors[kind]
            else:
                bg,fg = self.choices[target.casefold()].colors()
            self.show_samples(status_label(kind),bg,fg)
        elif builtin:
            self.show_samples(status_label(builtin), *self.builtin_colors[builtin])
        elif selected:
            self.show_samples(target if enabled else selected.name,*selected.colors())
        else:
            self.show_samples("—",BG,INK)

    def show_samples(self,name,bg,fg):
        for sample,fill in zip(self.samples,(bg,muted(bg))):
            sample.configure(text=name,bg=fill,fg=fg)

    def rename(self, event=None):
        key = self.selected_key()
        if key is None or self.rename_button.instate(["disabled"]) or not self.validate_colors():
            return "break"
        target, merge = self.target()
        dest = target.casefold()
        # Compose changes so A → B → C also updates the original entries for A.
        for original in self.original:
            current = self.renames.get(original, original)
            if current.casefold() == key:
                self.renames[original] = target
        source = self.choices.pop(key)
        if not merge:
            self.order[self.order.index(key)] = dest
            self.choices[dest] = source._replace(name=target)
        else:
            self.order.remove(key)
            if dest in self.choices:
                self.choices[dest] = self.choices[dest]._replace(removed=False)
        self.new_name.set("")
        self.refresh(dest)
        return "break"

    def refresh(self, selected=None):
        tree = self.tree
        for entry in self.hex_entries.values():
            entry.destroy()
        self.hex_entries.clear()
        tree.delete(*tree.get_children())
        self.keys = []
        for key in self.order:
            choice = self.choices.get(key)
            if choice and choice.removed and not self.show_removed.get():
                continue
            iid = str(len(self.keys))
            self.keys.append(key)
            if choice:
                bg, fg = choice.colors()
                name = choice.name + ("  ·  "+tr("已删除") if choice.removed else "")
            else:
                kind = DEFAULT_KEYS[key]
                bg, fg = self.builtin_colors[kind]
                name = status_label(kind)
            tree.tag_configure(iid, foreground=fg, background=bg)
            tree.insert("", "end", iid=iid, values=(name,fg,bg), tags=(iid,))
            editable = (not choice.removed) if choice else kind in EDITABLE_STATUSES
            self.make_hex_entry(iid,key,"foreground",fg,editable)
            self.make_hex_entry(iid,key,"background",bg,editable)
        iid = str(self.keys.index(selected) if selected in self.keys else 0)
        tree.selection_set(iid)
        tree.focus(iid)
        tree.see(iid)
        self.preview()
        self.layout_entries()

    def preview(self, event=None):
        key = self.selected_key()
        choice = self.choices.get(key)
        enabled = choice and not choice.removed
        self.up.state(["disabled"] if key in (None,self.keys[0]) else ["!disabled"])
        self.down.state(["disabled"] if key in (None,self.keys[-1]) else ["!disabled"])
        self.name_box.configure(values=status_labels(self.order,self.choices,exclude=key))
        self.name_box.state(["!disabled"] if enabled else ["disabled"])
        self.new_name.set("")
        allow_colors = enabled or DEFAULT_KEYS.get(key) in EDITABLE_STATUSES
        for button in self.color_buttons:
            button.state(["!disabled"] if allow_colors else ["disabled"])
        self.remove.configure(text=tr("恢复选项" if choice and choice.removed else "删除选项"))
        self.remove.state(["!disabled"] if choice else ["disabled"])

    def apply_color(self, key, field, color):
        kind = DEFAULT_KEYS.get(key)
        if kind in EDITABLE_STATUSES:
            bg,fg = self.builtin_colors[kind]
            self.builtin_colors[kind] = (bg,color) if field=="foreground" else (color,fg)
        elif key in self.choices and not self.choices[key].removed:
            self.choices[key] = self.choices[key]._replace(**{field:color})

    def pick(self, field):
        key = self.selected_key()
        kind = DEFAULT_KEYS.get(key)
        if key is None or kind in FIXED_STATUSES:
            return
        bg,fg = self.builtin_colors[kind] if kind else self.choices[key].colors()
        text = field=="foreground"
        _, color = colorchooser.askcolor(color=fg if text else bg, parent=self.winfo_toplevel(),
                                        title=tr("文字颜色" if text else "卡片底色"))
        if color:
            self.hex_errors.pop((key,field),None)
            self.apply_color(key,field,color.lower())
            self.refresh(key)

    def reset(self):
        key = self.selected_key()
        for field in ("foreground","background"):
            self.hex_errors.pop((key,field),None)
        kind = DEFAULT_KEYS.get(key)
        if kind in EDITABLE_STATUSES:
            self.builtin_colors[kind] = COLORS[kind]
            self.refresh(key)
        elif key in self.choices:
            self.choices[key] = self.choices[key]._replace(background=None,foreground=None)
            self.refresh(key)

    def toggle_removed(self):
        key = self.selected_key()
        if key in self.choices and self.validate_colors():
            choice = self.choices[key]
            self.choices[key] = choice._replace(removed=not choice.removed)
            self.refresh(key)

    def save(self, db, path, raw, limit, options, buffer=None):
        changes = {key:self.choices.get(key) for key in self.original.keys() | self.choices.keys()
                   if self.choices.get(key) != self.original.get(key)}
        current = read_choices(db)
        if any(current.get(k) != self.original.get(k) for k in changes):
            raise ValueError(tr("自定义状态已在其他窗口修改，请重新打开设置。"))
        save_choices(db, changes)
        if not (self.renames.keys() & self.counts.keys()) or path is None:
            if buffer is not None:
                buffer.save_status_settings(current, changes, options)
            else:
                save_preferences(options)
            return None
        updated = self.records.copy()
        before = []
        for i, record in enumerate(self.records):
            statuses = renamed_statuses(record, self.renames)
            if statuses != record["status"]:
                before.append((i,record["status"]))
                updated[i] = dict(record, status=statuses)
        if not before:
            save_preferences(options)
            return None
        # Include only the affected menu choices in the log's undo step.
        keys = changes.keys() & (self.renames.keys() | {v.casefold() for v in self.renames.values()})
        previous = json.dumps({"records":before, "choices":{k:self.original.get(k) for k in keys},
                               "expected":{k:changes[k] for k in keys}},ensure_ascii=False)
        if buffer is None and path.read_bytes() != raw:
            raise ExternalChangeError()
        check_history(db,log_key(path),raw)
        return write_change(db,path,raw,updated,limit,before[0][0],"rename",previous,options=options,
                            check_against=None if options.get("allow_multiple",True) else self.records,
                            buffer=buffer)


class Viewer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.geometry("1080x640")
        self.minsize(760, 530)
        self.configure(bg=BG,cursor="arrow")
        self.option_add("*Font", (FONT, 10))
        self.card_font = Font(self, family="Segoe UI", size=10, weight="bold")
        self.options = preferences()
        self.options["autosave"] = self.options.get("autosave") is True
        self.buffer = None
        self.undo_limit = self.options.get("undo_limit", DEFAULT_UNDO)
        if type(self.undo_limit) is not int or not 0 <= self.undo_limit <= MAX_UNDO:
            self.undo_limit = DEFAULT_UNDO
        self.undo_count = 0
        self.redo_count = 0
        self.pending_redo = None
        self.save_job = None
        self.filling = False
        global EN
        EN = self.options.get("language","en") != "zh"
        state = self.options.get("session",{}) if self.options.get("remember",True) else {}
        if not isinstance(state,dict) or state.get("mode") not in (0,1,2,3):
            state = {}
        self.normal_geometry = state.get("geometry","1080x640")
        self.restore_geometry()
        self.bind("<Configure>",self.track_geometry)
        self.path = None
        self.draft_cell = None
        self.custom_keys = []
        self.palette = {}
        self.builtin_colors = COLORS.copy()
        self.preview_hues = {}
        self.events = []
        self.completed = set()
        self.view_cache = {}
        self.remember_statuses()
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
        # Editing a query must never change a submission.
        for shortcut in ("<Control-z>", "<Control-Shift-Z>", "<Control-Shift-z>"):
            self.find_entry.bind(shortcut, lambda e: "break")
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
        self.view_toggle = tk.Label(top, bg=BG, font=(FONT,10), fg="#526477",
                                    cursor="hand2", width=12, anchor="w")
        self.view_toggle.bind("<Button-1>",self.toggle_large_view)
        self.view_toggle.pack(side="left", padx=4)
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
        self.position = 0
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
        form.columnconfigure(3, weight=1)
        self.fields = {}
        for key,label,row,col,span,width in [
                ("id","ID",0,0,1,8), ("journal","期刊",0,2,1,14),
                ("title","标题",1,0,3,20), ("url","链接",2,0,3,20)]:
            caption = ttk.Label(form,text=label,width=7 if col==0 else None)
            caption.grid(row=row,column=col,padx=4,sticky="w")
            entry = self.fields[key] = ttk.Entry(form,width=width,cursor="xterm")
            entry.value = tk.StringVar()
            entry.configure(textvariable=entry.value)
            entry.value.trace_add("write", self.edited)
            if key != "id":
                entry.value.trace_add("write", self.default_submission)
            entry.grid(row=row,column=col+1,columnspan=span,sticky="ew",pady=2)
        self.progress = []
        self.progress_lines = ttk.Frame(sheet)
        self.progress_lines.pack(fill="x")
        self.pairs = []
        self.lines = ttk.Frame(sheet)
        self.lines.pack(fill="x")
        url = self.fields["url"]
        url.configure(foreground=URL_COLOR)
        url.value.trace_add("write", self.link_cursor)
        url.bind("<Control-Button-1>",self.browse)
        self.bind("<Control-s>",self.save_shortcut)
        self.bind("<Control-z>",self.undo)
        self.bind("<Control-Shift-Z>", self.redo)
        self.bind("<Control-Shift-z>", self.redo)
        self.protocol("WM_DELETE_WINDOW",self.close_viewer)
        self.current = None
        self.data = []
        self.raw = None
        self.ids = []
        self.bind("<Control-n>", lambda e: self.new_record())
        c = self.canvas = tk.Canvas(area, cursor="arrow", bg="white", highlightthickness=0)
        for axis, side, fill in [("x", "bottom", "x"), ("y", "right", "y")]:
            scroll = ttk.Scrollbar(area, orient="horizontal" if axis=="x" else "vertical",
                                   command=lambda *args, axis=axis: self.scroll_table(axis, *args))
            scroll.pack(side=side, fill=fill)
            if axis=="x":
                self.xbar = scroll
                c.configure(xscrollcommand=self.scroll_period)
            else:
                self.ybar = scroll
                c.configure(yscrollcommand=self.scroll_rows)
        c.pack(fill="both", expand=True)
        c.bind("<MouseWheel>", self.scroll_grid)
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
        # Leave room for a saved status, the next empty status and a custom field.
        split.paneconfigure(bottom,height=sheet.winfo_reqheight()+self.progress_lines.winfo_reqheight()+22)
        startup=latest_log()
        self.load(startup)
        # On Windows deiconify can return while the canvas is still 1x1.
        # Wait for the first mapped layout so the margins align to actual pixels.
        def first_map(event):
            c.unbind("<Map>", mapping)
            self.after_idle(self.open_at_corner)
        mapping = c.bind("<Map>", first_map, add="+")
        self.deiconify()
        if state.get("zoomed"):
            self.state("zoomed")
        self.after_idle(lambda:enable_drop(self,self.load))

    def scroll_grid(self, event):
        self.show_insertions()
        horizontal = self.options.get("horizontal_wheel", True)
        if event.state & 4:  # Ctrl reverses the configured axis.
            horizontal = not horizontal
        elif event.state & 1:
            horizontal = True
        move = self.canvas.xview_scroll if horizontal else self.canvas.yview_scroll
        if event.delta:
            steps = max(1, abs(event.delta)//120)
            move(-steps if event.delta > 0 else steps, "units")
        return "break"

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
                date, kind, ident, index = row.date, row.kind, row.ident, row.index
                if index in hits:
                    continue
                terms = [kind, CHINESE_NAMES.get(kind,kind), EVENT_NAMES.get(kind,kind),
                         date.strftime("%Y-%m-%d"), date.strftime("%Y.%m.%d")]
                matched_position = None
                for position, item in enumerate(self.data[index].get("status",())):
                    item_kind = status_kind(item["name"])
                    status_terms = (item["name"], status_label(item_kind),
                                    EVENT_NAMES.get(item_kind,item_kind),
                                    CHINESE_NAMES.get(item_kind,item_kind), item["date"])
                    if any(query in text.casefold() for text in status_terms):
                        matched_position = position
                    terms.extend(status_terms)
                if kind == "投稿":
                    terms.append("#"+ident)
                    for key, value in self.data[index].items():
                        if key != "status":
                            terms.append(value)
                        if key not in KEYS:
                            terms.append(key)
                if any(query in text.casefold() for text in terms):
                    target = (row,rect)
                    if matched_position is not None:
                        target = next((pair for pair in self.targets.values()
                                       if pair[0].index == index and pair[0].position == matched_position),
                                      target)
                    hits[index] = target
        self.matches = list(hits.values())
        self.update_match_count()

    def update_match_count(self):
        pos = next((i for i, (row, _) in enumerate(self.matches) if row.index == self.current), -1)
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
            if self.current != row.index or self.position != row.position:
                self.show(row, rect)
            self.reveal_selection()
        return "break"

    def reveal_selection(self):
        """Scroll just far enough to see the selection beyond the frozen headers."""
        c = self.canvas
        c.update_idletasks()
        left, top, right, bottom = c.bbox(self.selected)
        pinned = self.options.get("pin_ids", True)
        header = "id_header" in c.gettags(self.selected)
        if not header and left >= self.starts[-2] and self.total-left <= c.winfo_width()-self.id_width:
            right = self.total
        axes = [(top, bottom, c.canvasy(0), c.winfo_height(), self.region[3],
                 40 if self.options.get("pin_dates", True) else 0, c.yview_moveto)]
        if not (pinned and header):
            axes.append((left, right, c.canvasx(0), c.winfo_width(), self.region[2],
                         self.id_width if pinned else 0, c.xview_moveto))
        for start, end, origin, size, total, inset, move in axes:
            visible_start = origin + inset
            visible_end = origin + size
            if start < visible_start:
                move(max(0,(start-inset)/total))
            elif end > visible_end:
                move(max(0,(end-size)/total))
        c.update_idletasks()

    def open_at_corner(self):
        """Align the viewport with the record area, excluding the insertion margins."""
        if not self.ids:
            return
        self.show_insertions()
        corner = self.options.get("open_at", "bottom_right")
        if corner not in OPEN_POSITIONS:
            corner = "bottom_right"
        bottom, right = corner.startswith("bottom"), corner.endswith("right")
        ident = self.ids[-1 if bottom else 0]
        row = [pair for pair in self.targets.values() if pair[0].ident == ident]
        self.show(*row[-1 if right else 0])
        c = self.canvas
        end_x, end_y = self.starts[-1], self.row_edges[-2]
        x = max(0, end_x - c.winfo_width()) if right else 0
        y = max(0, end_y - c.winfo_height()) if bottom else 0
        c.xview_moveto(x / self.region[2])
        c.yview_moveto(y / self.region[3])
        # A short log has no scroll offset to hide the spare row or column.
        # Reveal those items on the first scroll, just as for a larger log.
        if right and end_x < c.winfo_width():
            c.itemconfigure("insert_column", state="hidden")
        if bottom and end_y < c.winfo_height():
            c.itemconfigure("insert_row", state="hidden")

    def show_insertions(self):
        self.canvas.itemconfigure("insert_column", state="normal")
        self.canvas.itemconfigure("insert_row", state="normal")
        self.canvas.itemconfigure("plus_text", state="disabled")

    def scroll_table(self, axis, *args):
        self.show_insertions()
        getattr(self.canvas, axis+"view")(*args)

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

    def dirty(self):
        return (self.snapshot() != self.clean or
                (self.buffer is not None and self.data != self.buffer.saved))

    def working_path(self):
        if self.buffer is not None:
            return self.buffer.path
        return self.path or LOG_DIR / datetime.now().strftime("submissions-%Y%m%d-%H%M%S-%f.json")

    def start_buffer(self):
        if self.buffer is None:
            self.buffer = PendingLog(self.working_path(),self.raw,self.data)

    def drop_buffer(self):
        if self.buffer is not None:
            self.buffer.close()
            self.buffer = None

    def flush_buffer(self):
        if self.buffer is None:
            return True
        try:
            if self.data == self.buffer.saved:
                # Do not rewrite untouched legacy JSON or create an empty draft log.
                if self.options["autosave"]:
                    self.raw = self.buffer.saved_raw
                    self.drop_buffer()
                    self.undo_count, self.redo_count = (history_size(self.path,self.raw,self.undo_limit)
                                                        if self.path else (0,0))
                return True
            self.buffer.save(self.raw,self.undo_limit)
        except SAVE_ERRORS as exc:
            self.set_pending(True)
            messagebox.showerror(tr("未保存"),f"{exc}\n\n"+tr("保存失败。更改仍保留在窗口中。"),parent=self)
            return False
        new_file = self.path is None
        self.path = self.buffer.path
        self.drop_buffer()
        self.set_pending(False)
        if new_file:
            self.redraw_position()
        return True

    def save_log(self):
        return self.leave() and self.flush_buffer()

    def save_shortcut(self,event=None):
        self.save_log()
        return "break"

    def confirm_leave(self):
        if self.options["autosave"]:
            return self.save_log()
        if not self.dirty():
            return True
        answer = messagebox.askyesnocancel(tr("保存更改"),tr("当前日志有未保存的更改，是否保存？"),
                                           parent=self,default="yes")
        if answer is None:
            return False
        return not answer or self.save_log()

    def destroy(self):
        self.cancel_timer()
        self.drop_buffer()
        super().destroy()

    def close_viewer(self):
        if not self.confirm_leave():
            return
        if self.options.get("remember",True):
            obj=preferences()
            if obj.get("remember",True):
                obj["session"]={
                    "geometry":self.geometry() if self.state()=="normal" else self.normal_geometry,
                    "zoomed":self.state()=="zoomed","mode":self.mode.get(),
                    "by_month":self.by_month,"empty":self.empty.get(),"compact":self.compact.get()}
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
        self.minsize(760,530)

    def header(self,event):
        return event.widget is self.canvas and 0 <= (event.y if self.options.get("pin_dates",True)
                                                    else self.canvas.canvasy(event.y)) < 40

    def apply_defaults(self):
        if self.mode.get() == 3:
            self.empty.set(False)
            self.compact.set(False)
            return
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
        if self.mode.get() == 3:
            text = "All" if EN else "全部"
            if self.period["text"] != text:
                self.period.config(text=text)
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
        if self.mode.get() == 3:
            return "break"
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
        self.show_insertions()
        # A flush may rebuild the canvas. Keep the logical target, not its Tk ID.
        cell = self.empty_cells.get(rect)
        if not self.leave():
            return
        self.draft_cell = cell
        self.current = None
        ident = cell[0] if cell else ""
        number = max((int(x) for x in self.ids if x.isdecimal()),default=0)+1
        self.defaults = {"id":ident or str(number)}
        if self.mode.get() == 3 and cell and cell[1]:
            self.defaults["journal"] = cell[1]
        self.draft = True
        self.kind = "投稿"
        self.position = 0
        self.select_draft()
        self.fill()
        self.default_submission()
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
        if self.mode.get() == 3:
            self.mode.set(getattr(self,"last_timeline_mode",1))
        else:
            self.mode.set((self.mode.get()+1)%3)
        self.switch()
        return "break"

    def toggle_large_view(self,event=None):
        if self.mode.get() == 3:
            self.mode.set(getattr(self,"last_timeline_mode",1))
        else:
            self.last_timeline_mode = self.mode.get()
            self.mode.set(3)
        self.draw(focus=self.current,preserve=True)
        self.reveal_selection()
        return "break"

    def refresh(self):
        if not self.load():
            return
        self.manual_widths.clear(); self.manual_heights.clear()
        self.id_width=90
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
        minimum=60 if i<0 else 76*(max(self.column_slots) if shift else self.column_slots[i])
        limit=max(100,self.canvas.winfo_width()//2) if i<0 else max(2000,180*self.column_slots[i])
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
        current_tags = self.canvas.gettags("current")
        if self.mode.get() == 3:
            large_tags = [tag for tag in current_tags if tag in self.targets]
            if large_tags:
                candidates = [self.targets[tag][0] for tag in large_tags]
                if self.canvas.type("current") == "rectangle" and len(candidates) > 1:
                    top = self.canvas.coords("current")[1]
                    y = self.canvas.canvasy(event.y)
                    target = min(candidates,
                                 key=lambda item: abs((top+18+item.position*24)-y))
                else:
                    target = candidates[0]
                matches = [pair for pair in self.targets.values()
                           if pair[0].index == target.index]
                same = [p for p in matches if p[0].kind == target.kind
                        and p[0].date == target.date]
                if self.leave():
                    self.show(*next((p for p in same if p[0].position == target.position),
                                    (same or matches)[0]))
                    self.canvas.focus_set()
                    self.delete_target = self.selected
                return
        for tag in current_tags:
            if tag in self.targets:
                target = self.targets[tag][0]
                if self.leave():
                    matches = [pair for pair in self.targets.values() if pair[0].index == target.index]
                    same = [p for p in matches if p[0].kind == target.kind and p[0].date == target.date]
                    self.show(*next((p for p in same if p[0].position == target.position),
                                    (same or matches)[0]))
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
        if self.kind == "投稿" and sum(s["name"]=="submitted" for s in record["status"]) == 1:
            action = tr("删除本次投稿及全部关联状态")
        else:
            replacement = record.copy()
            replacement["status"] = record["status"].copy()
            removed = replacement["status"].pop(self.position)
            label = status_label(self.kind)
            action = (f"Remove only {label} ({removed['date']}) and keep the submission" if EN
                      else f"只删除 {removed['date']} 的「{label}」，保留本次投稿及其他状态")
        if self.options.get("confirm_delete",True) and not messagebox.askyesno(
                tr("确认删除"), f"{action}{'?' if EN else '？'}\n\n#{record['id']}   {record['status'][0]['date']}\n{record['journal']}",
                default="no",parent=self):
            return "break"
        try:
            self.commit(i, replacement, position=0)
        except SAVE_ERRORS as exc:
            messagebox.showerror(tr("未删除"),str(exc))
        return "break"

    def switch(self):
        self.apply_defaults()
        self.draw(focus=self.current, preserve=True)
        self.reveal_selection()
        self.update_period()

    def settings(self):
        if not self.leave(for_settings=True):
            return
        pending = self.snapshot() != self.clean
        win = tk.Toplevel(self)
        win.withdraw()
        win.title(tr("设置"))
        win.transient(self)
        tabs = ttk.Notebook(win)
        tabs.pack(fill="both", expand=True, padx=12, pady=(12,0))
        body = ttk.Frame(tabs,padding=16)
        menu_body = ttk.Frame(tabs,padding=16)
        tabs.add(body, text="Table and startup" if EN else "表格与启动")
        tabs.add(menu_body, text=tr("右键菜单"))
        manager = StatusManager(tabs, self)
        tabs.add(manager, text=tr("状态管理"))
        body.columnconfigure(0, weight=1)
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
        menu_body.columnconfigure(0, weight=1)
        ttk.Label(menu_body,text="Global off = headers only" if EN else "未勾选全局时仅在表头显示").grid(row=5,column=0,sticky="w",pady=(0,8))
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
            row = rows[k] = ttk.Frame(menu_body)
            ttk.Label(row,text=tr(k),width=25).pack(side="left")
            ttk.Checkbutton(row,text="Show" if EN else "显示",variable=visible[k]).pack(side="left",padx=4)
            ttk.Checkbutton(row,text=tr("全局"),variable=scope[k]).pack(side="left",padx=10)
            for label,step in (("↓",1),("↑",-1)):
                ttk.Button(row,text=label,width=4,command=lambda k=k,n=step:move(k,n)).pack(side="right")
        layout()
        ttk.Label(menu_body,text="Ctrl+, opens Settings even when hidden" if EN else "隐藏设置后仍可按 Ctrl+, 打开",
                  foreground="#526477").grid(row=12,columnspan=3,sticky="w",pady=(10,0))
        pin_ids = tk.BooleanVar(win,value=self.options.get("pin_ids",True))
        pin_dates = tk.BooleanVar(win,value=self.options.get("pin_dates",True))
        ttk.Checkbutton(body,text=tr("固定行标题（左侧 ID）"),variable=pin_ids).grid(row=13,columnspan=3,sticky="w")
        ttk.Checkbutton(body,text=tr("固定列标题（顶部日期）"),variable=pin_dates).grid(row=14,columnspan=3,sticky="w",pady=4)
        confirm = tk.BooleanVar(win,value=self.options.get("confirm_delete",True))
        ttk.Checkbutton(body,text=tr("删除前确认"),variable=confirm).grid(row=12,columnspan=1,sticky="w",pady=(10,0))
        def choice(row, name, text, values, index):
            ttk.Label(body,text=tr(text)).grid(row=row,column=0,sticky="w",pady=5)
            box = ttk.Combobox(body, name=name, state="readonly",
                               values=[tr(value) for value in values], width=26)
            box.grid(row=row,column=1,columnspan=2,sticky="ew")
            box.current(index)
            box.bind("<MouseWheel>", lambda e: "break")
            return box
        language = choice(5, "language", "语言", ("English","简体中文"), 0 if EN else 1)
        opening = self.options.get("open_at","bottom_right")
        position = choice(6, "open_at", "打开时定位", OPEN_POSITIONS.values(),
                          list(OPEN_POSITIONS).index(opening) if opening in OPEN_POSITIONS else 3)
        wheel = choice(7, "wheel", "滚轮方向", ("默认左右，Ctrl 上下","默认上下，Ctrl 左右"),
                       0 if self.options.get("horizontal_wheel",True) else 1)
        cards = choice(8, "cards", "同格排列", ("左右排列","上下排列"),
                       0 if self.options.get("horizontal_cards",True) else 1)
        allow_multiple = tk.BooleanVar(win,value=self.options.get("allow_multiple",True))
        ttk.Checkbutton(body, name="allow_multiple", text=tr("允许一稿多投"),
                        variable=allow_multiple).grid(row=9,columnspan=3,sticky="w",pady=(8,0))
        autosave = tk.BooleanVar(win,value=self.options["autosave"])
        save_hint = ttk.Label(body,foreground="#526477")
        def update_save_hint():
            save_hint.configure(text=tr("停顿约一秒后写入日志。" if autosave.get() else "按 Ctrl+S 保存全部修改。"))
        ttk.Checkbutton(body,name="autosave",text=tr("自动保存"),variable=autosave,
                        command=update_save_hint).grid(row=10,column=0,sticky="w",pady=(6,0))
        save_hint.grid(row=10,column=1,columnspan=2,sticky="w",pady=(6,0))
        update_save_hint()
        remember=tk.BooleanVar(win,value=self.options.get("remember",True))
        ttk.Checkbutton(body,text="Remember window size, position and view" if EN else "记住窗口大小、位置和时间视图",
                        variable=remember).grid(row=16,columnspan=3,sticky="w",pady=3)
        history = ttk.Frame(body)
        history.grid(row=17,columnspan=3,sticky="ew",pady=(10,0))
        ttk.Label(history,text=tr("撤回步数")).pack(side="left")
        steps = ttk.Spinbox(history,from_=0,to=MAX_UNDO,width=7)
        steps.set(self.undo_limit)
        steps.pack(side="left",padx=10)

        notice = ("Per log · 0 disables saved undo and redo. Lower limits remove older steps."
                  if EN else "每份日志单独计算。设为 0 关闭已保存的撤回和重做，调低步数会删除旧记录。")
        ttk.Label(body,text=notice,foreground="#526477").grid(
            row=18,columnspan=3,sticky="w",pady=(4,0))

        def clear_history():
            if not messagebox.askyesno(tr("清空所有撤回历史"),
                    tr("清空所有日志的撤回和重做记录？日志内容不会改变，此操作无法撤销。"),
                    parent=win,default="no"):
                return
            try:
                resize_history(0)
                if self.buffer is not None:
                    self.buffer.resize(0)
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("设置未保存"),str(exc),parent=win)
                return
            self.undo_count = self.redo_count = 0
            self.pending_redo = None
            clear_button.state(["disabled"])

        clear_button = ttk.Button(history,text=tr("清空所有撤回历史"),command=clear_history)
        clear_button.pack(side="right")

        def save():
            global EN
            if not manager.validate_colors():
                return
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
                obj["open_at"] = list(OPEN_POSITIONS)[position.current()]
                obj["horizontal_wheel"] = wheel.current() == 0
                obj["horizontal_cards"] = cards.current() == 0
                obj["allow_multiple"] = allow_multiple.get()
                obj["autosave"] = autosave.get()
                if remember.get() and "session" in self.options:
                    obj["session"]=self.options["session"]
                if limit < self.undo_limit:
                    resize_history(limit)
                    if self.buffer is not None:
                        self.buffer.resize(limit)
                    self.undo_count = min(self.undo_count, limit)
                    self.redo_count = min(self.redo_count, limit)
                    self.pending_redo = None
                if manager.new_name.get().strip():
                    manager.rename()
                obj["status_order"] = manager.order
                obj["status_colors"] = {EVENT_NAMES[kind].casefold():list(manager.builtin_colors[kind])
                                        for kind in EVENT_NAMES if kind in EDITABLE_STATUSES}
                if pending and manager.renames:
                    raise ValueError("Save pending edits before renaming statuses." if EN
                                     else "请先保存当前投稿，再批量重命名状态。")
                revision = None
                if manager.choices != manager.original or manager.renames:
                    if not obj["autosave"] and manager.renames.keys() & manager.counts.keys():
                        self.start_buffer()
                    with history_db(self.buffer) as db:
                        revision = manager.save(db, self.working_path() if self.buffer else self.path,
                                                self.raw, limit, obj, self.buffer)
                    self.palette = manager.choices
                else:
                    save_preferences(obj)
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("设置未保存"),str(exc),parent=win)
                return
            changed = obj["views"]!=self.options["views"]
            if obj["horizontal_cards"] != self.options.get("horizontal_cards",True):
                self.manual_widths.clear()
                self.manual_heights.clear()
            language_changed = EN != (obj["language"]=="en")
            self.undo_limit = limit
            self.options=obj
            self.builtin_colors = manager.builtin_colors
            EN = obj["language"]=="en"
            win.destroy()
            self.localize()
            if revision is not None:
                self.raw, self.data, self.events, counts, _ = revision
                if self.buffer is not None:
                    self.buffer.track(manager.records,self.data,revision[-1])
                self.undo_count, self.redo_count = counts
                self.pending_redo = None
                if self.current is not None:
                    old = manager.records[self.current]["status"][self.position]
                    name = manager.renames.get(old["name"].casefold(),old["name"])
                    items = self.data[self.current]["status"]
                    self.position = next((i for i,s in enumerate(items)
                                          if s["date"] == old["date"] and s["name"].casefold() == name.casefold()),0)
                    self.kind = status_kind(items[self.position]["name"])
                self.reindex()
            if pending:
                self.refresh_status_fields()
                if allow_multiple.get():
                    self.leave()
            elif language_changed or revision is not None:
                self.fill()
            else:
                self.refresh_status_fields()
            if changed:
                self.apply_defaults()
            self.redraw_position()
            if self.options["autosave"] and not pending:
                self.flush_buffer()
        actions = ttk.Frame(win,padding=12)
        actions.pack(fill="x")
        ttk.Button(actions,text=tr("保存"),command=save).pack(side="right")
        ttk.Button(actions,text=tr("取消"),command=win.destroy).pack(side="right", padx=10)
        win.update_idletasks()
        x = self.winfo_rootx()+(self.winfo_width()-win.winfo_reqwidth())//2
        y = self.winfo_rooty()+(self.winfo_height()-win.winfo_reqheight())//2
        win.geometry(f"+{x}+{max(0,y)}")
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
        if self.mode.get() == 3:
            return self.write_large_excel(path)
        if sum(self.column_slots)>16383:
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
        j = 2
        for label,w,span in zip(self.months,self.widths,self.column_slots):
            for col in range(j,j+span):
                ws.column_dimensions[get_column_letter(col)].width=max(len(label)+4,round(w*32/(180*span)))
            put(1,j,label,"#DFE9EF",bold=True)
            if span > 1:
                ws.merge_cells(start_row=1,end_row=1,start_column=j,end_column=j+span-1)
            j += span
        horizontal = self.options.get("horizontal_cards", True)
        row=2
        for ident in self.ids:
            groups=[self.cells.get((ident,m),[]) for m in self.months]
            height=1 if horizontal else max(1,max(map(len,groups)))
            put(row,1,"#"+ident,"#F1F5F8",bold=True)
            if height>1:
                ws.merge_cells(start_row=row,end_row=row+height-1,start_column=1,end_column=1)
            for k in range(height):
                ws.row_dimensions[row+k].height=74
                j = 2
                for group,span in zip(groups,self.column_slots):
                    events = group if horizontal else group[k:k+1]
                    count = max(1,len(events))
                    for n in range(count):
                        start, end = j+n*span//count, j+(n+1)*span//count-1
                        if not events:
                            put(row+k,start,"")
                        else:
                            event = events[n]
                            label = EVENT_NAMES.get(event.kind, event.kind)
                            cell=put(row+k,start,f"{event.date:%m.%d}  {label}\n{event.journal}",
                                     *self.event_colors(event),bold=True)
                            cell.comment=Comment(event.title,"Submissions")
                            if event.url:
                                cell.hyperlink=event.url
                        if end > start:
                            ws.merge_cells(start_row=row+k,end_row=row+k,start_column=start,end_column=end)
                    j += span
            row+=height
        with tempfile.NamedTemporaryFile(dir=path.parent,suffix=".xlsx",delete=False) as f:
            tmp=Path(f.name)
        try:
            wb.save(tmp)
            os.replace(tmp,path)
        finally:
            tmp.unlink(missing_ok=True)
            wb.close()

    def write_large_excel(self,path):
        from openpyxl import Workbook
        from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        from openpyxl.comments import Comment
        wb = Workbook()
        ws = wb.active
        ws.title = "Overview Submissions"
        ws.sheet_view.showGridLines = False
        line = Side(style="thin",color="FFD9E3ED")
        border = Border(left=line,right=line,top=line,bottom=line)
        def put(i,j,text,bg="#FFFFFF",fg=INK,bold=False):
            cell=ws.cell(i,j,text or None)
            cell.fill=PatternFill("solid",fgColor="FF"+bg[1:].upper())
            cell.font=Font(name=FONT,size=10,bold=bold,color="FF"+fg[1:].upper())
            cell.border=border
            cell.alignment=Alignment(horizontal="left",vertical="top",wrap_text=True)
            return cell
        ws.column_dimensions["A"].width=14
        put(1,1,"Manuscript ID","#DFE9EF",bold=True)
        for j,label in enumerate(self.months,2):
            ws.column_dimensions[get_column_letter(j)].width=30
            put(1,j,label or ("New journal" if EN else "新期刊"),"#DFE9EF",bold=True)
        groups={}
        for index, record in enumerate(self.data):
            groups.setdefault((record["id"],record["journal"]),[]).append(index)
        row=2
        for ident in self.ids:
            put(row,1,"#"+ident,"#F1F5F8",bold=True)
            for j,journal in enumerate(self.months,2):
                indices=groups.get((ident,journal),[])
                if not indices:
                    put(row,j,"")
                    continue
                chunks=[]
                last=None
                for index in indices:
                    record=self.data[index]
                    lines=[]
                    for item in record["status"]:
                        kind=status_kind(item["name"])
                        lines.append(f"{item['date'][5:]}  {status_label(kind)}")
                    chunks.append("\n".join(lines))
                    last=Event(datetime.fromisoformat(record["status"][-1]["date"]),
                               status_kind(record["status"][-1]["name"]),ident,journal,
                               record["title"],record.get("url",""),len(record["status"])-1,index)
                bg,fg=self.event_colors(last)
                cell=put(row,j,"\n\n".join(chunks),bg,fg,bold=True)
                cell.comment=Comment("\n\n".join(self.data[i].get("title","") for i in indices),
                                     "Submissions")
                if last.url:
                    cell.hyperlink=last.url
            ws.row_dimensions[row].height=90
            row += 1
        with tempfile.NamedTemporaryFile(dir=path.parent,suffix=".xlsx",delete=False) as f:
            tmp=Path(f.name)
        try:
            wb.save(tmp)
            os.replace(tmp,path)
        finally:
            tmp.unlink(missing_ok=True)
            wb.close()

    def choose(self):
        path = filedialog.askopenfilename(filetypes=[(tr("投稿日志"), "*.json"), (tr("所有文件"), "*")])
        if path:
            self.load(Path(path))

    def load(self, path=None):
        if not self.confirm_leave():
            return False
        opening = path is not None
        path = path or self.path
        if path is None:
            self.drop_buffer()
            self.raw, self.data, self.events = None, [], []
            self.undo_count = self.redo_count = 0
            self.pending_redo = None
            self.current = None
            self.draft = False
            self.fill()
            self.reindex()
            self.draw()
            return True
        try:
            raw = path.read_bytes()
            data, events = parse(raw)
        except (OSError, ValueError, KeyError) as exc:
            messagebox.showerror(tr("无法读取日志"), str(exc))
            if self.path is None and not self.dirty():
                self.draw(preserve=self.draft)
            return False
        try:
            self.undo_count, self.redo_count = history_size(path, raw, self.undo_limit)
        except SAVE_ERRORS as exc:
            self.undo_count = self.redo_count = 0
            messagebox.showwarning(tr("无法读取撤回历史"), str(exc))
        if path == self.path and raw == self.raw and self.buffer is None and not self.dirty():
            if opening:
                self.open_at_corner()
            return True
        if path != self.path:
            self.close_find()
            self.manual_widths.clear(); self.manual_heights.clear()
            self.id_width = 90
        self.pending_redo = None
        self.drop_buffer()
        self.path, self.raw, self.data, self.events = path, raw, data, events
        self.current = None
        self.draft = False
        self.fill()
        self.reindex()
        self.draw()
        if opening and self.winfo_ismapped():
            self.open_at_corner()
        return True

    def remember_statuses(self):
        # Store choices from complete records only, not from every keystroke.
        names = {e.kind.casefold():e.kind for e in self.events if e.kind not in EVENT_NAMES}
        def populate(db):
            if db is not None:
                self.palette = {}
                self.builtin_colors = COLORS.copy()
                for key,choice in read_choices(db).items():
                    kind = status_kind(choice.name)
                    if kind not in EVENT_NAMES:
                        self.palette[key] = choice
                    elif kind not in CHINESE_NAMES:
                        # Keep any colors set before this became a default status.
                        self.builtin_colors[kind] = choice.colors()
            for key, name in names.items():
                if key in self.palette:
                    continue
                hue = self.preview_hues.get(key)
                if hue is None:
                    hue = random_hue(choice.hue for choice in self.palette.values())
                if db is not None:
                    db.execute("INSERT INTO status_choices VALUES (?,?,?)", (key,name,hue))
                self.palette[key] = StatusChoice(name,hue)
        try:
            with history_db(self.buffer) as db:
                populate(db)
        except SAVE_ERRORS as exc:
            populate(None)
            messagebox.showwarning(tr("无法保存状态选项"), str(exc), parent=self)
        overrides = self.options.get("status_colors",{})
        if isinstance(overrides,dict):
            for kind in EDITABLE_STATUSES:
                colors = overrides.get(EVENT_NAMES[kind].casefold())
                if (isinstance(colors,list) and len(colors)==2 and
                        all(isinstance(c,str) and len(c)==7 and c.startswith("#") and
                            all(ch in "0123456789abcdefABCDEF" for ch in c[1:]) for c in colors)):
                    self.builtin_colors[kind] = tuple(colors)
        self.preview_hues.clear()

    def status_choices(self):
        return status_labels(ordered_status_keys(self.options,self.palette),self.palette)

    def status_colors(self, kind):
        kind = status_kind(kind)
        if kind in self.builtin_colors:
            return self.builtin_colors[kind]
        key = kind.casefold()
        if key in self.palette:
            return self.palette[key].colors()
        if key not in self.preview_hues:
            self.preview_hues[key] = random_hue(choice.hue for choice in self.palette.values())
        return hue_colors(self.preview_hues[key])

    def event_colors(self, event):
        bg, fg = self.status_colors(event.kind)
        return (muted(bg) if event.index in self.completed else bg), fg

    def reindex(self):
        self.view_cache.clear()
        self.remember_statuses()
        self.completed = {e.index for e in self.events if e.kind in ("拒稿","录用")}
        self.custom_keys = list(dict.fromkeys(k for d in self.data for k in d if k not in KEYS))
        self.ids = sorted({d["id"] for d in self.data},
                          key=lambda s: (1,int(s),s) if s.isdecimal() else (0,len(s),s))

    def fit_caption(self, caption, width):
        caption = " ".join(caption.splitlines())
        if self.card_font.measure(caption) <= width:
            return caption
        lo, hi = 0, len(caption)
        while lo + 1 < hi:
            mid = (lo + hi) // 2
            if self.card_font.measure(caption[:mid]+"…") <= width:
                lo = mid
            else:
                hi = mid
        return caption[:lo].rstrip()+"…"

    def draw_large(self, focus=None, preserve=False):
        """Draw one cell per manuscript and journal, with all statuses inside it."""
        c = self.canvas
        self.delete_target = None
        self.drag = self.row_drag = None
        c.delete("all")
        self.targets = {}
        self.empty_cells = {}
        counts = (len(self.ids), len(self.data),
                  len({d["journal"] for d in self.data if d["journal"].strip()}))
        summary = ("   /   ".join(f"{n} {word}"+("s" if n != 1 else "")
                                 for n,word in zip(counts,("manuscript","submission","journal")))
                   if EN else "{} 篇稿件    /    {} 次投稿    /    {} 家期刊".format(*counts))
        caption = f"{summary}  ·  {self.path}" if self.path else summary
        if getattr(self,"caption",None) != caption:
            self.caption = caption
            self.title(caption)
        self.period.config(text="All" if EN else "全部")
        self.stats.config(text=tr("大视图"))
        self.view_toggle.config(text=tr("时间轴"))

        journals = sorted({d["journal"] for d in self.data if d["journal"].strip()},
                          key=str.casefold)
        if "" in {d["journal"] for d in self.data}:
            journals.append("")
        elif not journals:
            journals.append("")
        else:
            journals.append("")
        self.months = journals
        self.cells = {}
        for index, record in enumerate(self.data):
            journal = record["journal"]
            statuses = []
            for position, item in enumerate(record["status"]):
                statuses.append(Event(datetime.fromisoformat(item["date"]),
                                      status_kind(item["name"]), record["id"],
                                      journal, record["title"], record.get("url",""),
                                      position, index))
            self.cells.setdefault((record["id"],journal), []).append(statuses)
        self.occupied = {journal for ident,journal in self.cells}
        self.column_slots = [1] * len(self.months)
        columns, total = [], self.id_width
        for label in self.months:
            width = self.manual_widths.get(label, 230)
            columns.append((total,width))
            total += width
        self.total = total
        self.starts = [x for x,w in columns]
        self.widths = [w for x,w in columns]
        self.pin_offset = (0,0)
        c.create_rectangle(self.id_width,0,total,40,fill="#dfe9ef",outline="",tags="date_header")
        c.create_rectangle(0,0,self.id_width,40,fill="#dfe9ef",outline="",tags="corner")
        c.create_text(self.id_width/2,20,text=tr("文章"),tags="corner",
                      fill=INK,font=(FONT,10,"bold"))
        c.create_line(self.id_width,0,self.id_width,40,fill="#a7becb",tags="corner")
        for (x,w),label in zip(columns,self.months):
            tags = ("date_header","insert_column") if label == self.months[-1] else ("date_header",)
            c.create_rectangle(x,0,x+w,40,fill="#dfe9ef",outline="",tags=tags)
            c.create_line(x+w-1,0,x+w-1,40,fill="#a7becb",tags=tags)
            text = label or tr("新期刊")
            c.create_text(x+w/2,20,text=text,tags=tags,fill=INK,
                          font=(FONT,10,"bold"),width=w-12)

        cards, y = [], 40
        self.row_keys = self.ids + [""]
        self.row_edges, self.row_heights, self.row_min = [], [], []
        horizontal = self.options.get("horizontal_cards", True)
        for ident in self.row_keys:
            groups = [self.cells.get((ident,label), []) for label in self.months]
            def card_height(history):
                return max(92, 25*len(history)+28)
            if horizontal:
                height = max([max((card_height(h) for h in group), default=92)
                              for group in groups] or [92])
            else:
                height = max([sum(card_height(h) for h in group) or 92
                              for group in groups] or [92])
            height = max(height, self.manual_heights.get(ident, height))
            self.row_edges.append(y+height)
            self.row_heights.append(height)
            self.row_min.append(height)
            if ident:
                c.create_rectangle(0,y,self.id_width,y+height,fill="#f5f9fc",
                                   outline="#e1e9ef",tags="id_header")
                c.create_text(self.id_width/2,y+height/2,text="#"+ident,
                              tags="id_header",fill=INK,font=(FONT,13,"bold"))
            else:
                self.plus_rect = c.create_rectangle(0,y,self.id_width,y+height,
                    fill="#f5f9fc",outline="#e1e9ef",tags=("empty","id_header","insert_row"))
                c.create_text(self.id_width/2,y+height/2,text="＋",
                              tags=("id_header","insert_row","plus_text"),fill=TEAL,
                              font=(FONT,16),state="disabled")
            c.create_line(0,y+height-1,self.id_width,y+height-1,fill="#b5c8d2",
                          tags=("id_header","insert_row") if not ident else "id_header")
            for col,(x,w) in enumerate(columns):
                label = self.months[col]
                group = groups[col]
                cell_rect = c.create_rectangle(x,y,x+w,y+height,outline="#e1e9ef",
                    fill="white" if ident else "#f5f9fc",
                    tags=("empty","row:"+ident) if not group else "occupied")
                if not group:
                    self.empty_cells[cell_rect] = [ident,label]
                    if not ident:
                        c.addtag_withtag("insert_row",cell_rect)
                    if col == len(columns)-1:
                        c.addtag_withtag("insert_column",cell_rect)
                    continue
                offset = 0
                for n,history in enumerate(group):
                    ch = card_height(history)
                    if horizontal:
                        left = x + n*w//len(group)
                        right = x + (n+1)*w//len(group)
                        top = y
                        bottom = y+height
                        if n:
                            c.create_line(left,y,left,y+height,fill="#d9e3ea")
                    else:
                        left,right = x,x+w
                        top = y+offset
                        bottom = top+ch
                        offset += ch
                        if n:
                            c.create_line(x,top,x+w,top,fill="#d9e3ea")
                    latest = history[-1]
                    fill, _ = self.event_colors(latest)
                    rect = c.create_rectangle(*self.card_bounds(left,top,right,bottom),
                                              fill=fill,outline="",tags=())
                    for event in history:
                        tag = f"large{len(cards)}"
                        self.targets[tag] = (event,rect)
                        cards.append((event,rect))
                        # The whole record card is clickable, including its
                        # blank area. Text items keep the same tag so a click
                        # on a particular status still selects that status.
                        c.addtag_withtag(tag,rect)
                        bg,fg = self.status_colors(event.kind)
                        stamp = event.date.strftime("%m.%d")
                        label_text = f"{stamp}  {status_label(event.kind)}"
                        yy = top + 18 + event.position*24
                        c.create_text(left+12,yy,text=self.fit_caption(label_text,right-left-24),
                                      fill=fg,anchor="w",font=self.card_font,tags=tag)
                    c.create_text(left+12,top+18+24*len(history),
                                  text=self.fit_caption(latest.journal,right-left-24),
                                  fill=INK,anchor="w",font=("Segoe UI",9),
                                  tags=f"large_meta{len(cards)}")
            y += height
        for tag in ("id_header","date_header","corner"):
            c.tag_raise(tag)
        self.grid_height = y
        self.fit_scrollregion()
        self.sync_headers()
        self.update_period()
        self.selected = None
        self.update_matches()
        if not cards:
            self.new_record()
            return
        targets = [p for p in cards if p[0].index == focus]
        row, rect = next((p for p in targets
                          if p[0].position == self.position and p[0].kind == self.kind),
                         targets[0] if targets else max(cards,key=lambda p:p[0].date))
        self.show(row,rect,preserve)
        if not preserve:
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)
        self.view_cache.clear()

    def draw(self, event=None, focus=None, preserve=False):
        if self.mode.get() == 3:
            self.draw_large(focus,preserve)
            return
        c = self.canvas
        self.delete_target = None
        self.drag=self.row_drag=None
        c.delete("all")
        self.targets = {}
        self.empty_cells = {}
        mode = self.mode.get()
        counts=(len(self.ids),len(self.data),len({d["journal"] for d in self.data if d["journal"].strip()}))
        if EN:
            summary="   /   ".join(f"{n} {word}"+("s" if n!=1 else "") for n,word in zip(counts,("manuscript","submission","journal")))
        else:
            summary="{} 篇稿件    /    {} 次投稿    /    {} 家期刊".format(*counts)
        caption = f"{summary}  ·  {self.path}" if self.path else summary
        if getattr(self,"caption",None)!=caption:
            self.caption=caption
            self.title(caption)
        self.stats.config(text=tr(VIEWS[mode]+"视图"))
        self.view_toggle.config(text=tr("大视图"))
        cache_key=(mode,self.empty.get())
        if cache_key not in self.view_cache:
            fmt=FORMATS[mode]
            cells={}
            for r in self.events:
                cells.setdefault((r.ident,r.date.strftime(fmt)),[]).append(r)
            occupied={m for _,m in cells}
            labels = timeline(self.events, mode, self.empty.get())
            self.view_cache[cache_key]=(cells,occupied,labels)
        self.cells,occupied,self.months=self.view_cache[cache_key]
        cells=self.cells
        narrow = 180
        if self.empty.get() and self.compact.get():
            narrow = Font(family=FONT,size=10,weight="bold").measure(("0000年","00月","00" if self.by_month else "00.00")[mode])+16
        columns = []
        total = self.id_width
        horizontal = self.options.get("horizontal_cards", True)
        slots_by_period = {}
        if horizontal:
            for (_, period), group in cells.items():
                slots_by_period[period] = max(slots_by_period.get(period, 1), len(group))
        self.column_slots = [slots_by_period.get(label, 1) for label in self.months]
        for label, count in zip(self.months, self.column_slots):
            default = 180*count if label in occupied or label == self.months[-1] else narrow
            w = self.manual_widths.get(label, default)
            if count > 1:
                w = max(w, 76*count)
            columns.append((total,w))
            total += w
        self.total = total
        self.starts = [x for x,w in columns]
        self.widths = [w for x,w in columns]
        self.pin_offset = (0,0)
        c.create_rectangle(0,0,self.id_width,40,fill="#dfe9ef",outline="",tags="corner")
        c.create_text(self.id_width/2,20,text=tr("稿件 ID"),tags="corner",fill=INK,font=(FONT,10,"bold"))
        c.create_line(self.id_width,0,self.id_width,40,fill="#a7becb",tags="corner")
        for (x,w),label in zip(columns,self.months):
            tags = ("date_header","insert_column") if label==self.months[-1] else ("date_header",)
            c.create_rectangle(x,0,x+w,40,fill="#dfe9ef",outline="",tags=tags)
            c.create_line(x+w-1,0,x+w-1,40,fill="#a7becb",tags=tags)
            short = (label+"年",label[5:7]+"月",label[-2:] if self.by_month else label[5:])[mode]
            if EN:
                short = (label,label[5:7],label[-2:] if self.by_month else label[5:])[mode]
            c.create_text(x+w/2,20,text=short,tags=tags,fill=INK,font=(FONT,10,"bold"))
        y = 40
        cards = []
        self.row_keys=self.ids+[""]
        self.row_edges=[]
        self.row_heights=[]
        self.row_min=[]
        for ident in self.row_keys:
            groups = [cells.get((ident, m), []) for m in self.months]
            slots=1 if horizontal else max(1,max(map(len,groups)))
            minimum=slots*36
            h=max(minimum,self.manual_heights.get(ident,slots*84))
            self.row_edges.append(y+h)
            self.row_heights.append(h)
            self.row_min.append(minimum)
            if ident:
                c.create_rectangle(0,y,self.id_width,y+h,fill="#f5f9fc",outline="#e1e9ef",tags="id_header")
                c.create_text(self.id_width/2,y+h/2,text="#"+ident,tags="id_header",fill=INK,font=(FONT,13,"bold"))
            else:
                self.plus_rect = c.create_rectangle(0,y,self.id_width,y+h,fill="#f5f9fc",outline="#e1e9ef",tags=("empty","id_header","insert_row"))
                c.create_text(self.id_width/2,y+h/2,text="＋",tags=("id_header","insert_row","plus_text"),fill=TEAL,font=(FONT,16),state="disabled")
            c.create_line(0,y+h-1,self.id_width,y+h-1,fill="#b5c8d2",
                          tags="id_header" if ident else ("id_header","insert_row"))
            for j, group in enumerate(groups):
                x,w = columns[j]
                cell_rect = c.create_rectangle(x,y,x+w,y+h,outline="#e1e9ef",
                                   fill="white" if ident else "#f5f9fc",
                                   tags=("empty","row:"+ident) if not group else "occupied")
                if not group:
                    self.empty_cells[cell_rect]=[ident,self.months[j]]
                    if not ident:
                        c.addtag_withtag("insert_row", cell_rect)
                    if j == len(columns)-1:
                        c.addtag_withtag("insert_column", cell_rect)
                for k, r in enumerate(group):
                    if horizontal:
                        left = x + k*w//len(group)
                        right = x + (k+1)*w//len(group)
                        t, card_height = y, h
                        if k:
                            c.create_line(left,y,left,y+h,fill="#e1e9ef")
                    else:
                        left, right = x, x+w
                        t=y+k*h//slots
                        card_height=(k+1)*h//slots-k*h//slots
                        if k:
                            c.create_line(x,t,x+w,t,fill="#e1e9ef")
                    card_width = right-left
                    tag = f"card{len(cards)}"
                    bg,fg = self.event_colors(r)
                    rect = c.create_rectangle(*self.card_bounds(left,t,right,t+card_height),
                                              fill=bg, outline="", tags=tag)
                    stamp = r.date.strftime(("%d" if EN else "%d日") if mode==2 and self.by_month else "%m.%d")
                    caption = stamp+"   "+status_label(r.kind)
                    c.create_text(left+13,t+17,text=self.fit_caption(caption, card_width-26),fill=fg,
                                  anchor="w",font=self.card_font,tags=tag)
                    name = r.journal if len(r.journal) <= 45 else r.journal[:42]+"…"
                    if card_width<155:
                        limit=max(4,(card_width-26)//7)
                        name=name if len(name)<=limit else name[:limit-1]+"…"
                    if card_height>=52:
                        if card_height<84:
                            limit=max(4,(card_width-26)//8)
                            name=name if len(name)<=limit else name[:limit-1]+"…"
                        c.create_text(left+13,t+29,text=name,width=card_width-26,anchor="nw",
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
        targets = [p for p in cards if p[0].index == focus]
        row, rect = next((p for p in targets if p[0].position == self.position and p[0].kind == self.kind),
                         targets[0] if targets else max(cards, key=lambda p:p[0].date))
        self.show(row, rect, preserve)
        _, _, x, y0 = c.coords(rect)
        c.xview_moveto(max(0,x+8-c.winfo_width())/total)
        c.yview_moveto(0 if preserve else max(0,y0+8-c.winfo_height())/y)

    def show(self, r, rect, preserve=False):
        self.draft = False
        self.kind, self.position, self.current = r.kind, r.position, r.index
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

    def default_submission(self, *_):
        if self.filling or not self.draft:
            return
        has_info = any(self.fields[k].value.get().strip() for k in ("journal","title","url"))
        if not has_info:
            if self.auto_row is not None:
                self.auto_row.value.set("")
            return
        if not any(status_kind(a.value.get().strip()) == "投稿" for a,_ in self.progress):
            name = self.progress[-1][0]
            name.value.set(status_label("投稿"))
            self.auto_row = name

    def color_status_row(self, name, date):
        kind = status_kind(name.value.get().strip())
        if not kind:
            color = INK
            name.preview = None
        else:
            # Keep the preview steady while a new name is being typed.
            key = kind.casefold()
            if kind not in COLORS and key not in self.palette:
                if name.preview is None:
                    name.preview = random_hue([choice.hue for choice in self.palette.values()] +
                                              list(self.preview_hues.values()))
                self.preview_hues.setdefault(key, name.preview)
            color = self.status_colors(kind)[1]
        name.configure(foreground=color)
        date.configure(foreground=color)

    def reveal_field(self, entry):
        self.extra.update_idletasks()
        line = entry.master
        top = line.master.winfo_y() + line.winfo_y()
        bottom = top + line.winfo_height()
        height = self.extra.winfo_height()
        sheet_height = max(1, line.master.master.winfo_height())
        if top < self.extra.canvasy(0):
            self.extra.yview_moveto(top / sheet_height)
        elif bottom > self.extra.canvasy(height):
            self.extra.yview_moveto((bottom-height) / sheet_height)

    def add_field(self, key="", value="", *, suggestion=None, progress=False):
        pairs = self.progress if progress else self.pairs
        line = ttk.Frame(self.progress_lines if progress else self.lines)
        line.pack(fill="x")
        if progress:
            a = StatusBox(line, self.status_colors, width=22, values=self.status_choices())
            a.preview = None
            # Scrolling over a closed dropdown should not edit the selected record.
            a.bind("<MouseWheel>", self.scroll_editor)
        else:
            a = ttk.Entry(line, width=22, cursor="xterm")
        b = ttk.Entry(line,width=14,cursor="xterm")
        a.suggestion = suggestion
        a.value = tk.StringVar(value=key)
        b.value = tk.StringVar(value=value)
        a.caption = ttk.Label(line, text=tr("状态" if progress else "字段"), width=7, foreground=INK)
        a.caption.pack(side="left",padx=4)
        for entry in (a,b):
            if entry is b:
                ttk.Label(line, text=tr("状态日期" if progress else "值")).pack(side="left",padx=4)
            entry.configure(textvariable=entry.value)
            expand = entry is (a if progress else b)
            entry.pack(side="left",padx=4,fill="x" if expand else "none",expand=expand)
        pair = (a,b)
        pairs.append(pair)
        if progress:
            self.color_status_row(a,b)
        def remove():
            pairs.remove(pair)
            if self.active_status is a:
                self.active_status = None
            if self.auto_row is a:
                self.auto_row = None
            line.destroy()
            self.edited()
        button = ttk.Button(line,text=tr("移除"),width=9,command=remove)
        button.pack(side="right")
        updating = False
        def changed(variable, *_):
            nonlocal updating
            if updating:
                return
            if progress:
                if self.auto_row is a:
                    self.auto_row = None
                self.active_status = a
                if variable == str(a.value):
                    updating = True
                    try:
                        if not a.value.get().strip():
                            b.value.set("")
                        elif not b.value.get().strip():
                            b.value.set(datetime.now().date().isoformat())
                    finally:
                        updating = False
                    self.color_status_row(a,b)
            self.edited()
            filled = a.value.get() or b.value.get()
            if pairs[-1] == pair and filled:
                button.state(["!disabled"])
                self.add_field(progress=progress)
            elif not filled and pairs[-2:-1] == [pair]:
                trailing = pairs.pop()
                trailing[0].master.destroy()
                button.state(["disabled"])
        if not key and not value:
            button.state(["disabled"])
        for entry in pair:
            trace = entry.value.trace_add("write",changed)
            entry.bind("<Destroy>", lambda event, token=trace:
                       event.widget.value.trace_remove("write", token))
        def advance(event):
            index = pairs.index(pair)
            if event.widget is a:
                target = b
            elif index+1 < len(pairs):
                target = pairs[index+1][0]
            else:
                target = a
            target.focus_set()
            if progress and target is b:
                b.selection_range(0, "end")
                b.icursor("end")
            self.reveal_field(target)
            return "break"
        for entry in pair:
            entry.bind("<Return>",advance)
            entry.bind("<KP_Enter>",advance)
        return a

    def snapshot(self):
        # StringVar traces can run before ttk.Entry has copied the new text.
        def values(pairs):
            return [p for p in ((a.value.get(),b.value.get()) for a,b in pairs) if any(p)]
        return [w.value.get() for w in self.fields.values()], values(self.progress), values(self.pairs)

    def rebuild_rows(self, statuses, fields, selected, auto=None):
        for group in (self.progress_lines, self.lines):
            for child in group.winfo_children():
                child.destroy()
        self.progress.clear()
        self.active_status = self.auto_row = None
        self.preview_hues.clear()
        for pos, (name,date) in enumerate(statuses):
            entry = self.add_field(name,date,progress=True)
            if pos == selected:
                self.active_status = entry
            if pos == auto:
                self.auto_row = entry
        self.add_field(progress=True)
        self.pairs.clear()
        for name,value,suggestion in fields:
            self.add_field(name,value,suggestion=suggestion)
        self.add_field()

    def fill(self):
        self.cancel_timer()
        self.filling = True
        active = self.draft or self.current is not None
        record = self.defaults if self.draft else (self.data[self.current] if active else {})
        for key,w in self.fields.items():
            w.value.set(record.get(key, ""))
            w.config(state="normal" if active else "disabled")
        statuses = [(status_label(status_kind(s["name"])),s["date"]) for s in record.get("status", [])]
        fields = [(k,record.get(k,""),k if k not in record else None) for k in self.custom_keys]
        self.rebuild_rows(statuses, fields, self.position)
        self.extra.yview_moveto(0)
        self.filling = False
        self.accept_panel()
        if self.active_status is not None and self.winfo_ismapped():
            self.reveal_field(self.active_status)

    def accept_panel(self):
        self.clean = self.snapshot()
        self.auto_row = None
        self.refresh_status_fields()
        self.set_pending(False)

    def refresh_status_fields(self):
        choices = self.status_choices()
        for a,b in self.progress:
            a.configure(values=choices)
            a.preview = None
            self.color_status_row(a,b)
            a.caption.configure(background="#dfe9ef" if a is self.active_status and a.get().strip() else "")

    def set_pending(self, pending):
        if self.buffer is not None and self.current in self.buffer.dirty:
            pending = True
        if self.selected:
            self.canvas.itemconfigure(self.selected, outline=UNSAVED if pending else TEAL)

    def cancel_timer(self):
        if self.save_job is not None:
            self.after_cancel(self.save_job)
            self.save_job = None

    def edited(self, *args):
        if self.filling:
            return
        self.pending_redo = None
        self.cancel_timer()
        pending = self.snapshot() != self.clean
        self.set_pending(pending)
        if pending and self.options["autosave"]:
            self.save_job = self.after(AUTOSAVE_MS, self.autosave)

    def autosave(self):
        self.save_job = None
        if not self.options["autosave"]:
            return
        if self.drag or self.row_drag:
            self.save_job = self.after(250, self.autosave)
        else:
            self.leave(quiet=True)

    def panel_record(self):
        d = {k:w.get().strip() for k,w in self.fields.items()}
        if not d["id"]:
            raise ValueError(tr("请填写 ID。"))
        history = []
        for a, b in self.progress:
            name, date = a.get().strip(), b.get().strip()
            if not name and not date:
                continue
            if not name or not date:
                raise ValueError(tr("请同时填写状态名称和日期。"))
            history.append((status_entry(status_kind(name), normalized_date(date)), a))
        history.sort(key=lambda pair: status_order(pair[0]))
        d["status"] = [item for item, _ in history]
        position = next((i for i, (_, entry) in enumerate(history) if entry is self.active_status), 0)
        # Shared field names are prompts. Don't copy an unused field into every record.
        seen = set(KEYS) | set(LEGACY_DATES)
        for a,b in self.pairs:
            k,v = a.get().strip(),b.get()
            if not k and not v:
                continue
            if not k or k in seen:
                raise ValueError(tr("自定义字段名不能为空或重复"))
            seen.add(k)
            if v or k != a.suggestion:
                d[k] = v
        return d, position

    def leave(self, quiet=False, *, for_settings=False):
        """Validate and apply the current editor to the working log."""
        self.cancel_timer()
        if self.snapshot() == self.clean:
            self.set_pending(False)
            return True
        try:
            record, position = self.panel_record()
            index = len(self.data) if self.draft else self.current
            if not self.draft and record == self.data[index]:
                self.accept_panel()
            else:
                self.commit(index, record, keep_editor=True, position=position)
            if self.options["autosave"] and self.buffer is not None:
                return self.flush_buffer()
            return True
        except SAVE_ERRORS as exc:
            self.set_pending(True)
            if for_settings and isinstance(exc,SubmissionLimitError):
                # Let the user turn multiple submissions back on without losing input.
                return True
            if not quiet:
                messagebox.showerror(tr("未保存"), f"{exc}\n\n"+tr("请修正输入，或按 Ctrl+Z 撤回尚未写入的修改。"), parent=self)
            return False

    def commit(self, index=None, record=None, *, keep_editor=False, position=None, redo=False):
        if not self.options["autosave"]:
            self.start_buffer()
        path = self.working_path()
        before = self.data
        editing = keep_editor and not self.draft
        same_card = editing and all(
            self.data[index].get(k, "") == record.get(k, "") for k in KEYS)
        self.raw, self.data, self.events, counts, focus = write_record(
            path, self.raw, self.data, self.undo_limit, index, record, redo=redo,
            allow_multiple=self.options.get("allow_multiple",True), buffer=self.buffer)
        if self.buffer is None:
            self.path = path
        else:
            self.buffer.track(before,self.data,focus)
        self.undo_count, self.redo_count = counts
        if index is not None:
            self.pending_redo = None
        self.reindex()
        self.draft = False
        if position is not None and focus < len(self.data):
            self.position = position
            self.kind = status_kind(self.data[focus]["status"][position]["name"])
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
        snapshot = self.snapshot()
        if snapshot != self.clean:
            # Preserve incomplete dates, duplicate names and other unvalidated input.
            self.pending_redo = {
                "depth": self.redo_count, "index": self.current, "position": self.position,
                "cell": self.draft_cell, "fields": snapshot[0],
                "statuses": [(a.get(),b.get()) for a,b in self.progress[:-1]],
                "custom": [(a.get(),b.get(),a.suggestion) for a,b in self.pairs[:-1]],
                "active": next((i for i,(a,_) in enumerate(self.progress) if a is self.active_status), None),
                "auto": next((i for i,(a,_) in enumerate(self.progress) if a is self.auto_row), None),
            }
            self.fill()
            self.update_matches()
        elif self.undo_count:
            try:
                self.commit()
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("无法撤回"), str(exc), parent=self)
        return "break"

    def restore_pending(self, pending):
        if pending["index"] is None:
            rect = next((r for r,cell in self.empty_cells.items() if cell == pending["cell"]), None)
            self.new_record(rect)
        else:
            target = next(((e,r) for e,r in self.targets.values()
                           if e.index == pending["index"] and e.position == pending["position"]), None)
            if target is None:
                return
            self.show(*target)
            self.reveal_selection()
        self.filling = True
        try:
            for w, value in zip(self.fields.values(), pending["fields"]):
                w.value.set(value)
            self.rebuild_rows(pending["statuses"],pending["custom"],pending["active"],pending["auto"])
        finally:
            self.filling = False
        self.edited()
        self.update_matches()
        if self.active_status is not None:
            self.reveal_field(self.active_status)

    def redo(self, event=None):
        if self.snapshot() != self.clean:
            return "break"
        if self.pending_redo and self.pending_redo["depth"] == self.redo_count:
            self.restore_pending(self.pending_redo)
        elif self.redo_count:
            try:
                self.commit(redo=True)
            except SAVE_ERRORS as exc:
                messagebox.showerror(tr("无法重做"), str(exc), parent=self)
        return "break"


if __name__ == "__main__":
    Viewer().mainloop()

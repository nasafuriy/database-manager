"""Project storage, review tools and reports for Database Manager."""
from collections import Counter, defaultdict
from contextlib import closing
from datetime import datetime
from difflib import SequenceMatcher
import json
from pathlib import Path
import queue
import re
import sqlite3
import tempfile
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import urllib.request
import webbrowser

VERSION = "2.0.0"
REPO = "nasafuriy/database-manager"
APP_ID = 0x444D5032


def connect(path, write=False):
    mode = "rwc" if write else "ro"
    db = sqlite3.connect(Path(path).resolve().as_uri() + "?mode=" + mode, uri=True)
    try:
        db.execute("PRAGMA trusted_schema=OFF")
        if db.execute("PRAGMA application_id").fetchone()[0] != APP_ID:
            if not write or db.execute("SELECT count(*) FROM sqlite_master").fetchone()[0]:
                raise ValueError("Invalid Database Manager project")
            db.executescript("""
                BEGIN;
                CREATE TABLE versions(id INTEGER PRIMARY KEY, stamp TEXT, layout TEXT, size INTEGER);
                CREATE TABLE records(version INTEGER, pos INTEGER, data TEXT,
                                     PRIMARY KEY(version,pos)) WITHOUT ROWID;
                PRAGMA application_id=1145917490;
                COMMIT;
            """)
        return db
    except Exception:
        db.close()
        raise


def save_project(path, schema, rows, expected=None):
    with closing(connect(path, True)) as db, db:
        db.execute("BEGIN IMMEDIATE")
        latest = db.execute("SELECT max(id) FROM versions").fetchone()[0]
        if latest != expected:
            raise ValueError("Project already exists or changed. Reopen it or choose a new name.")
        if latest is not None:
            # Copy the last committed snapshot under the writer lock.
            fd, tmp = tempfile.mkstemp(dir=Path(path).parent, suffix=".writing.tmp")
            os.close(fd)
            try:
                with closing(connect(path)) as src, closing(sqlite3.connect(tmp)) as dst:
                    src.backup(dst)
                os.replace(tmp, str(path) + ".bak")
            finally:
                Path(tmp).unlink(missing_ok=True)
        rev = db.execute("INSERT INTO versions(stamp,layout,size) VALUES(?,?,?)",
                         (datetime.now().isoformat(" ", "seconds"), json.dumps(schema), len(rows))).lastrowid
        db.executemany("INSERT INTO records VALUES(?,?,?)",
                       ((rev, i, json.dumps(row, ensure_ascii=False)) for i, row in enumerate(rows)))
        for table, field in (("records", "version"), ("versions", "id")):
            db.execute(f"DELETE FROM {table} WHERE {field} <= ?", (rev - 20,))
        return rev


def revisions(path):
    with closing(connect(path)) as db:
        return db.execute("SELECT id,stamp,size FROM versions ORDER BY id DESC").fetchall()


def load_project(path, rev=None):
    with closing(connect(path)) as db:
        db.execute("BEGIN")
        result = db.execute("SELECT id,layout,size FROM versions WHERE ? IS NULL OR id=? "
                            "ORDER BY id DESC LIMIT 1", (rev, rev)).fetchone()
        if not result:
            raise ValueError("Missing revision")
        rev, layout, size = result
        schema = json.loads(layout)
        keys = [c["key"] for c in schema["cols"]]
        if not keys or len(keys) != len(set(keys)):
            raise ValueError("Invalid columns")
        rows = [json.loads(data) for data, in db.execute(
            "SELECT data FROM records WHERE version=? ORDER BY pos", (rev,))]
        if len(rows) != size or any(not isinstance(r, dict) for r in rows):
            raise ValueError("Incomplete project")
        return schema, rows, rev


def compare(old, new, key, fields):
    def index(rows):
        result = {}
        for row in rows:
            k = key(row)
            if not k or k in result:
                raise ValueError("Choose a unique, non-empty key")
            result[k] = row
        return result
    left, right = index(old), index(new)
    changes = []
    for k, row in left.items():
        if k not in right:
            changes.append(("Removed", k, row, None))
        elif any(str(row.get(f, "")) != str(right[k].get(f, "")) for f in fields):
            changes.append(("Changed", k, row, right[k]))
    changes.extend(("Added", k, None, row) for k, row in right.items() if k not in left)
    return changes


def merge(rows, changes, selected):
    replacements = {id(before): after for i, (_, _, before, after) in enumerate(changes)
                    if i in selected and before is not None}
    output = [replacements.get(id(row), row) for row in rows]
    return [row for row in output if row is not None] + [
        after for i, (_, _, before, after) in enumerate(changes) if i in selected and before is None]


def similar(rows, field, key):
    buckets = defaultdict(list)
    for i, row in enumerate(rows):
        name = "".join(sorted(re.findall(r"\w+", str(row.get(field, "")).casefold())))
        k = key(row)
        candidates = set()
        tokens = []
        if k:
            tokens.append(("key", k))
        if len(name) >= 4:
            tokens.extend([("prefix", name[:3]), ("suffix", name[-3:])])
        for token in tokens:
            candidates.update(buckets[token][-40:])
            buckets[token].append((i, name, k))
        for j, other, prev in sorted(candidates):
            exact = bool(k and k == prev)
            score = SequenceMatcher(None, name, other).ratio() if name and other else 0
            if exact or score >= .84:
                yield j, i, "Key" if exact else f"{score:.0%}"


def matches(row, filters):
    for field, op, term in filters:
        val = str(row.get(field, "")).strip().casefold()
        if op == 0 and term not in val or op == 1 and val != term or op == 2 and val:
            return False
        if op >= 3:
            try:
                number = float(val.replace(",", "."))
            except ValueError:
                return False
            if not (number >= term if op == 3 else number <= term):
                return False
    return True


def latest():
    url = f"https://api.github.com/repos/{REPO}/releases/latest"
    with urllib.request.urlopen(url, timeout=8) as response:
        tag = json.load(response)["tag_name"]
    if not re.fullmatch(r"v\d+\.\d+\.\d+", tag):
        raise ValueError(tag)
    return tag if tuple(map(int, tag[1:].split("."))) > tuple(map(int, VERSION.split("."))) else None


LABELS = {
    "Dashboard": ("Tahlil", "Обзор"),
    "Save project": ("Loyihani saqlash", "Сохранить проект"),
    "History": ("Tarix", "История"),
    "Compare": ("Solishtirish", "Сравнение"),
    "Similar records": ("O‘xshash yozuvlar", "Похожие строки"),
    "Smart cleanup": ("Aqlli tozalash", "Умная очистка"),
    "Filters": ("Filtrlar", "Фильтры"),
    "Check for updates": ("Yangilanishni tekshirish", "Проверить обновления"),
    "Automatic checks": ("Avtomatik tekshirish", "Автопроверка обновлений"),
    "Apply selected": ("Tanlanganni qo‘llash", "Применить выбранное"),
    "Select all": ("Barchasini tanlash", "Выбрать всё"),
    "Restore": ("Tiklash", "Восстановить"),
    "Before": ("Avval", "До"),
    "After": ("Keyin", "После"),
    "Changed": ("O‘zgargan", "Изменено"),
    "Added": ("Yangi", "Добавлено"),
    "Removed": ("O‘chirilgan", "Удалено"),
    "Unchanged": ("O‘zgarishsiz", "Без изменений"),
    "Key": ("Kalit", "Ключ"),
    "Total": ("Jami", "Всего"),
    "Duplicates": ("Takroriy", "Дубликаты"),
    "Issues": ("Muammolar", "Ошибки"),
    "Clean": ("Toza", "Без замечаний"),
    "No results": ("Natija yo‘q", "Нет результатов"),
    "Contains": ("O‘z ichiga oladi", "Содержит"),
    "Equals": ("Teng", "Равно"),
    "Empty": ("Bo‘sh", "Пусто"),
    "Apply": ("Qo‘llash", "Применить"),
    "Reset": ("Tozalash", "Сбросить"),
    "Accent": ("Rang", "Цвет"),
    "Up to date": ("So‘nggi versiya", "Установлена последняя версия"),
    "Open release?": ("Yangilanishni ochish?", "Открыть страницу версии?"),
    "Saved versions": ("Saqlangan versiyalar", "Сохранённые версии"),
    "Export PDF": ("PDF saqlash", "Сохранить PDF"),
    "Undo": ("Bekor qilish", "Отменить"),
    "Redo": ("Qaytarish", "Повторить"),
}


class Studio:
    def __init__(self, app, dm):
        self.a, self.dm = app, dm
        self.reset()
        self.checking = False
        self.auto = tk.BooleanVar(app.root, value=bool(app.cfg.get("updates")))
        self.actions = [
            ("Dashboard", "d", self.dashboard),
            ("Save project", "p", self.save_as),
            ("History", "h", self.history),
            ("Compare", "m", self.comparison),
            ("Filters", "l", self.filter_dialog),
            ("Similar records", "", self.similarity),
            ("Smart cleanup", "", self.cleanup),
            ("Export PDF", "", self.pdf),
            ("Check for updates", "", self.update),
        ]
        for _, shortcut, fn in self.actions:
            if shortcut:
                app.root.bind(f"<Control-{shortcut}>", lambda e, f=fn: f())
        if self.auto.get():
            app.root.after(2000, lambda: self.update(True))

    def reset(self):
        self.rev = None
        self.filters = ()

    def tr(self, word):
        if self.dm.LANG == "en" or word not in LABELS:
            return word
        return LABELS[word][self.dm.LANG == "ru"]

    def menu(self, parent):
        menu = self.a._menu(parent)
        for name, key, fn in self.actions:
            menu.add_command(label=self.tr(name), command=fn,
                             accelerator="Ctrl+" + key.upper() if key else "")
        menu.add_checkbutton(label=self.tr("Automatic checks"), variable=self.auto,
                             command=self.toggle_updates)
        parent.add_cascade(label="  Studio  " + VERSION, menu=menu)
        parent.add_separator()

    def toggle_updates(self):
        self.a.cfg["updates"] = self.auto.get()
        self.a._save_config()
        if self.auto.get():
            self.update()

    def update(self, silent=False):
        if self.checking:
            return
        self.checking = True
        results = queue.Queue()

        def fetch():
            try:
                results.put(latest())
            except Exception as exc:
                results.put(exc)

        def poll():
            if results.empty():
                self.a.root.after(150, poll)
                return
            self.checking = False
            tag = results.get()
            if isinstance(tag, Exception):
                if not silent:
                    self.a.error(self.tr("Check for updates"), str(tag))
            elif tag:
                if messagebox.askyesno("GitHub", f"{tag} · {self.tr('Open release?')}", parent=self.a.root):
                    webbrowser.open(f"https://github.com/{REPO}/releases/tag/{tag}")
            elif not silent:
                self.a.toast(self.tr("Up to date"))
        threading.Thread(target=fetch, daemon=True).start()
        poll()

    def save_as(self):
        path = filedialog.asksaveasfilename(defaultextension=".dmp2", filetypes=[("SQLite", "*.dmp2")],
                                            initialdir=self.a._dialog_dir())
        if path:
            if not path.lower().endswith(".dmp2"):
                self.a.error(self.tr("Save project"), "*.dmp2")
                return False
            return self.save(path)
        return False

    def save(self, path):
        a = self.a
        try:
            self.rev = save_project(path, a.schema, a.rows, self.rev if path == a.path else None)
        except Exception as exc:
            a.error(self.tr("Save project"), str(exc))
            return False
        a.path, a.dirty, a.new_from = path, False, None
        a._remember(path)
        a.refresh()
        a.toast(f"{self.tr('Save project')} · #{self.rev}")
        return True

    def window(self, title):
        win = tk.Toplevel(self.a.root)
        win.title(self.tr(title))
        win.transient(self.a.root)
        win.bind("<Escape>", lambda e: win.destroy())
        win.grab_set()
        return win

    def grid(self, title, columns, items, action=None, button="Apply selected", single=False):
        if not items:
            self.a.toast(self.tr("No results"))
            return
        w = self.window(title)
        w.geometry(f"{min(1000,w.winfo_screenwidth()-70)}x510")
        bar = ttk.Frame(w, padding=10)
        bar.pack(side="bottom", fill="x")
        tree = ttk.Treeview(w, columns=list(range(len(columns))), show="headings",
                            selectmode="browse" if single else "extended")
        for i, label in enumerate(columns):
            tree.heading(i, text=self.tr(label))
            tree.column(i, width=155, minwidth=95)
        scroll = ttk.Scrollbar(w, command=tree.yview)
        scroll.pack(side="right", fill="y")
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(fill="both", expand=True)
        for i, values in enumerate(items):
            tree.insert("", "end", iid=str(i), values=values)

        def detail(event):
            index = tree.identify_row(event.y)
            if index:
                messagebox.showinfo(title, "\n\n".join(f"{self.tr(k)}\n{v}" for k, v in
                                    zip(columns, items[int(index)])), parent=w)
        tree.bind("<Double-1>", detail)
        ttk.Label(bar, text=f"{len(items):,}").pack(side="left")
        if action:
            def apply():
                selected = {int(i) for i in tree.selection()}
                if selected:
                    w.destroy()
                    action(selected)
            ttk.Button(bar, text=self.tr(button), command=apply).pack(side="right")
            if not single:
                ttk.Button(bar, text=self.tr("Select all"),
                           command=lambda: tree.selection_set(tree.get_children())).pack(side="right")
        return tree

    def change(self, title, rows):
        a = self.a
        a._push_undo(self.tr(title))
        a.rows, a.dirty, a.new_from = rows, True, None
        a.renumber()
        a.refresh()

    def history(self):
        a = self.a
        steps = [(self.tr("Undo"), s[0], len(s[1])) for s in reversed(a._undo)]
        undo_count = len(steps)
        steps.extend((self.tr("Redo"), s[0], len(s[1])) for s in reversed(a._redo))
        count = len(steps)
        try:
            saved = revisions(a.path) if self.rev else []
        except Exception as exc:
            a.error(self.tr("History"), str(exc))
            return
        steps.extend((f"#{n}", stamp, size) for n, stamp, size in saved)

        def restore(selection):
            i = next(iter(selection))
            if i >= count:
                try:
                    schema, rows, _ = load_project(a.path, saved[i-count][0])
                    if schema != a.schema:
                        raise ValueError("Different project schema")
                except Exception as exc:
                    a.error(self.tr("History"), str(exc))
                    return
                self.change("Restore", rows)
            else:
                backward = i < undo_count
                for _ in range(i+1 if backward else i-undo_count+1):
                    (a.undo if backward else a.redo)()
        return self.grid("History", ["History", "Studio", "Total"], steps, restore, "Restore", True)

    def describe(self, row, fields=None):
        if row is None:
            return "—"
        return "  ·  ".join(f"{self.dm.col_title(c)}: {row.get(c['key'], '')}"
                            for c in self.dm.data_cols(self.a.schema, True)
                            if fields is None or c["key"] in fields)

    def comparison(self):
        a, dm = self.a, self.dm
        path = filedialog.askopenfilename(filetypes=[("Excel / CSV / SQLite", "*.xlsx *.xlsm *.csv *.dmp2")])
        if not path:
            return
        try:
            cols = dm.data_cols(a.schema, True)
            fields = [c["key"] for c in cols]
            if path.lower().endswith(".dmp2"):
                schema, new, _ = load_project(path)
                if dm.schema_fields(schema) != dm.schema_fields(a.schema):
                    raise ValueError("Different project columns")
            else:
                table = dm.read_table(path)
                mapping = dm.match_header(table[0], a.schema, True) if table else {}
                if not mapping or any(f not in mapping for f in fields):
                    raise ValueError("Expected headers: " + ", ".join(map(dm.col_title, cols)))
                new = dm.rows_from_table(table, a.schema, True)
            if not new:
                raise ValueError("Empty file")
        except Exception as exc:
            a.error(self.tr("Compare"), str(exc))
            return
        w = self.window("Compare")
        ttk.Label(w, text=self.tr("Key"), padding=10).pack()
        box = ttk.Combobox(w, values=list(map(dm.col_title, cols)), state="readonly")
        box.current(fields.index(a.schema["key_col"]) if a.schema.get("key_col") in fields else 0)
        box.pack(padx=16)

        def preview():
            field = fields[box.current()]
            key = a.key_of if field == a.schema.get("key_col") else lambda r: dm.cell_text(r.get(field)).casefold()
            try:
                changes = compare(a.rows, new, key, fields)
            except ValueError as exc:
                messagebox.showerror(self.tr("Compare"), str(exc), parent=w)
                return
            w.destroy()
            counts = Counter(c[0] for c in changes)
            counts["Unchanged"] = len(a.rows) - counts["Removed"] - counts["Changed"]
            title = "   ·   ".join(f"{self.tr(k)} {counts[k]}" for k in ("Added","Changed","Removed","Unchanged"))
            items = []
            for kind, k, old, after in changes:
                diff = [f for f in fields if (old or {}).get(f) != (after or {}).get(f)]
                items.append((self.tr(kind), k, self.describe(old, diff), self.describe(after, diff)))
            if not items:
                a.toast(title)
                return
            self.grid(title, ["Compare", "Key", "Before", "After"], items,
                      lambda selected: self.change("Compare", merge(a.rows, changes, selected)))
        ttk.Button(w, text=self.tr("Compare"), command=preview).pack(pady=12)

    def similarity(self):
        a = self.a
        field = self.dm.role_col(a.schema, "name") or a.schema.get("key_col")
        items = []
        for j, i, reason in similar(a.rows, field, a.key_of):
            items.append((self.tr(reason), f"#{j+1}   {self.describe(a.rows[j])}",
                          f"#{i+1}   {self.describe(a.rows[i])}"))
            if len(items) == 1000:
                break
        title = self.tr("Similar records") + (" (1000 max)" if len(items) == 1000 else "")
        return self.grid(title, ["Key", "A", "B"], items)

    def cleanup(self):
        a, dm = self.a, self.dm
        rows = [dict(r) for r in a.rows]
        dm.clean_trim(rows, a.schema)
        phone = dm.role_col(a.schema, "phone")
        items, indexes = [], []
        for i, row in enumerate(rows):
            value = dm.cell_text(row.get(phone))
            if phone and re.fullmatch(r"\+?[\d ()-]+", value):
                row[phone] = dm.pretty_phone(value)
            diff = [k for k in row if row[k] != a.rows[i].get(k)]
            if diff:
                indexes.append(i)
                items.append((i+1, self.describe(a.rows[i], diff), self.describe(row, diff)))

        def apply(selected):
            result = list(a.rows)
            for i in selected:
                result[indexes[i]] = rows[indexes[i]]
            self.change("Smart cleanup", result)
        return self.grid("Smart cleanup", ["#", "Before", "After"], items, apply)

    def filter_dialog(self):
        a, dm = self.a, self.dm
        w = self.window("Filters")
        fields = dm.schema_fields(a.schema)
        ops = [self.tr(k) for k in ("Contains", "Equals", "Empty", "≥", "≤")]
        widgets = []
        for i in range(3):
            col = ttk.Combobox(w, state="readonly", values=["—"] + dm.headers(a.schema))
            op = ttk.Combobox(w, state="readonly", values=ops)
            term = ttk.Entry(w)
            widgets.append((col, op, term))
            for j, widget in enumerate(widgets[-1]):
                widget.grid(row=i, column=j, padx=6, pady=6)
            col.current(0)
            op.current(0)
            if i < len(self.filters):
                k, mode, val = self.filters[i]
                col.current(fields.index(k)+1)
                op.current(mode)
                term.insert(0, str(val))

        def apply(reset=False):
            filters = []
            for col, op, term in widgets:
                if reset or not col.current():
                    continue
                mode = op.current()
                value = term.get().strip().casefold()
                if mode >= 3:
                    try:
                        value = float(value.replace(",", "."))
                    except ValueError:
                        term.focus_set()
                        term.selection_range(0, "end")
                        w.bell()
                        return
                filters.append((fields[col.current()-1], mode, value))
            self.filters = filters
            w.destroy()
            a.refresh_table()
        ttk.Button(w, text=self.tr("Apply"), command=apply).grid(row=3, column=2, pady=10)
        ttk.Button(w, text=self.tr("Reset"), command=lambda: apply(True)).grid(row=3, column=0)

    def stats(self):
        a = self.a
        duplicates = issues = clean = 0
        for row in a.rows:
            dup = a.key_of(row) in a.dup_keys
            bad = self.dm.row_problem(row, a.schema) is not None
            duplicates += dup
            issues += bad
            clean += not (dup or bad)
        return {"Total": len(a.rows), "Clean": clean, "Duplicates": duplicates, "Issues": issues}

    def dashboard(self):
        a = self.a
        stats = self.stats()
        w = self.window("Dashboard")
        pal = a.pal
        canvas = tk.Canvas(w, width=540, height=325, bg=pal["surface"], highlightthickness=0)
        canvas.pack()
        total = stats["Total"]
        quality = f"{stats['Clean']/total:.1%}" if total else "—"
        canvas.create_text(28, 35, text=f"{self.tr('Clean')}   {quality}", anchor="w",
                           font=(a.f_disp, 21, "bold"), fill=pal["text"])
        bars = []
        for i, (name, count) in enumerate(stats.items()):
            y = 90 + i*61
            canvas.create_text(28, y, text=self.tr(name), anchor="w", fill=pal["text"], font=(a.f_ui, 11))
            canvas.create_text(510, y, text=f"{count:,}", anchor="e", fill=pal["text"])
            canvas.create_line(32, y+20, 508, y+20, width=10, fill=pal["border"], capstyle="round")
            if count:
                line = canvas.create_line(32, y+20, 33, y+20, width=10, capstyle="round",
                                          fill=[pal["accent"], "#159971", "#d05757", "#d69024"][i])
                bars.append((line, y+20, count/total))
            if name != "Clean":
                def show(event, key=name):
                    w.destroy()
                    a._on_click_total()
                    a.only_dups.set(key == "Duplicates")
                    a.only_bad.set(key == "Issues")
                    a.refresh_table()
                canvas.addtag_overlapping(name, 10, y-15, 530, y+35)
                canvas.tag_bind(name, "<Button-1>", show)

        timer = None

        def animate(step=1):
            nonlocal timer
            for line, y, ratio in bars:
                canvas.coords(line, 32, y, 32+476*ratio*(1-(1-step/16)**3), y)
            if step < 16:
                timer = canvas.after(16, animate, step+1)
        canvas.bind("<Destroy>", lambda e: canvas.after_cancel(timer) if timer else None)
        animate()
        bar = ttk.Frame(w, padding=14)
        bar.pack(fill="x")
        ttk.Label(bar, text=self.tr("Accent")).pack(side="left")

        def accent(color):
            a.cfg["accent"] = color
            a._save_config()
            w.destroy()
            a._rebuild_ui()
        for color in ("#0f6cbd", "#087966", "#7541b4", "#ae4052"):
            tk.Button(bar, width=3, bg=color, relief="flat", command=lambda c=color: accent(c)).pack(side="left", padx=4)
        ttk.Button(bar, text=self.tr("Export PDF"), command=self.pdf).pack(side="right")
        return w

    def pdf(self):
        path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            report(path, self.stats(), self.tr, self.a.pal["accent"])
            self.a.toast(self.tr("Export PDF"))
        except Exception as exc:
            messagebox.showerror("PDF", str(exc), parent=self.a.root)


def report(path, stats, tr, accent):
    from PIL import Image, ImageDraw, ImageFont
    from io import BytesIO
    page = Image.new("RGB", (1240, 1754), "white")
    draw = ImageDraw.Draw(page)

    def label(x, y, text, size, color="#172b45", bold=False):
        font = ImageFont.truetype("segoeuib.ttf" if bold else "segoeui.ttf", size)
        draw.text((x,y), text, fill=color, font=font)
    draw.rectangle((0, 0, 1240, 330), fill="#172b45")
    label(90, 75, "DATABASE MANAGER    /    " + VERSION, 30, "white", True)
    label(90, 150, tr("Dashboard"), 78, "white", True)
    label(90, 390, datetime.now().strftime("%Y-%m-%d     %H:%M"), 32)
    for i, (key, count) in enumerate(stats.items()):
        y = 540 + 225*i
        label(90, y, tr(key), 46, bold=True)
        label(720, y, f"{count:,}", 44)
        ratio = count/max(1,stats["Total"])
        label(975, y, f"{ratio:.1%}", 40, accent)
        draw.rounded_rectangle((90,y+100,1150,y+130), 15, fill="#e7eef4")
        if count:
            draw.rounded_rectangle((90,y+100,90+1060*ratio,y+130), 15, fill=accent)
    draw.line((90,1550,1150,1550), fill="#d4dfed", width=3)
    label(90, 1590, "github.com/" + REPO, 28)
    data = BytesIO()
    page.save(data, "PDF", resolution=150)
    Path(path).write_bytes(data.getvalue())

"""
Поиск больших файлов на диске с графическим интерфейсом на tkinter.

Что делает:
  • рекурсивно обходит выбранный диск/папку в фоновом потоке;
  • находит файлы больше заданного размера (по умолчанию 100 МБ);
  • показывает результаты в таблице с сортировкой;
  • умеет открыть папку, переместить файл в корзину или удалить навсегда.

Требуемые библиотеки:
    pip install send2trash
"""

import os
import queue
import stat
import string
import subprocess
import sys
import threading
import time
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from send2trash import send2trash
except ImportError:  # без библиотеки всё работает, кроме «В корзину»
    send2trash = None


APP_TITLE = "Поиск больших файлов"
DEFAULT_MIN_MB = 100
QUEUE_POLL_MS = 100
STATUS_THROTTLE_S = 0.15


def human_size(size_bytes):
    """Байты → удобочитаемая строка (КБ / МБ / ГБ / ТБ)."""
    size = float(size_bytes)
    for unit in ("Б", "КБ", "МБ", "ГБ", "ТБ"):
        if size < 1024 or unit == "ТБ":
            return f"{int(size)} {unit}" if unit == "Б" else f"{size:.1f} {unit}"
        size /= 1024


def format_mtime(timestamp):
    """Время изменения файла в виде «дд.мм.гггг чч:мм»."""
    try:
        return datetime.fromtimestamp(timestamp).strftime("%d.%m.%Y %H:%M")
    except (OverflowError, OSError, ValueError):
        return "—"


def format_count(number):
    """1234567 → «1 234 567»."""
    return f"{number:,}".replace(",", " ")


def available_drives():
    """Список доступных дисков (Windows) или стартовых путей (другие ОС)."""
    if os.name == "nt":
        drives = []
        for letter in string.ascii_uppercase:
            root = f"{letter}:\\"
            try:
                if os.path.exists(root):
                    drives.append(root)
            except OSError:
                pass
        return drives or [os.path.expanduser("~")]
    return ["/", os.path.expanduser("~")]


def open_containing_folder(path):
    """Открывает проводник с выделенным файлом (или просто его папку)."""
    folder = os.path.dirname(path) or path
    try:
        if os.name == "nt":
            subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
        elif sys.platform == "darwin":
            subprocess.Popen(["open", "-R", path])
        else:
            subprocess.Popen(["xdg-open", folder])
    except OSError:
        try:
            if os.name == "nt":
                os.startfile(folder)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
        except OSError:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку:\n{folder}")


class LargeFileFinder(tk.Tk):
    """Главное окно приложения."""

    HEADINGS = {
        "name": "Имя файла",
        "size": "Размер",
        "path": "Полный путь",
        "mtime": "Дата изменения",
    }

    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1150x680")
        self.minsize(900, 520)

        # --- состояние приложения ---
        self.msg_queue = queue.Queue(maxsize=10000)
        self.stop_event = None
        self.scan_thread = None
        self.scanning = False
        self._poll_after_id = None
        self.records = {}          # id строки Treeview -> сведения о файле
        self.total_size = 0
        self.sort_column = "size"
        self.sort_reverse = True   # по умолчанию самые большие сверху

        self.dir_var = tk.StringVar(value=os.path.expanduser("~"))
        self.min_mb_var = tk.StringVar(value=str(DEFAULT_MIN_MB))
        self.status_var = tk.StringVar(value="Готов к работе")
        self.path_var = tk.StringVar(value="Выберите диск или папку и нажмите «Сканировать».")
        self.totals_var = tk.StringVar(value="Найдено: 0 файлов")

        self._build_style()
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ UI --
    def _build_style(self):
        """Настраивает шрифты и цвета ttk-виджетов."""
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        base_font = ("Segoe UI", 10)
        self.configure(bg="#f2f4f7")
        style.configure(".", font=base_font, background="#f2f4f7")
        style.configure("TFrame", background="#f2f4f7")
        style.configure("TLabel", background="#f2f4f7", foreground="#1f2933")
        style.configure("Muted.TLabel", foreground="#6b7280")
        style.configure("TButton", padding=(10, 6))
        style.configure("Accent.TButton", background="#2563eb", foreground="white", borderwidth=0)
        style.map(
            "Accent.TButton",
            background=[("active", "#1d4ed8"), ("disabled", "#93c5fd")],
            foreground=[("disabled", "#eef2ff")],
        )
        style.configure("Danger.TButton", foreground="#b91c1c")
        style.map("Danger.TButton", foreground=[("active", "#7f1d1d")])
        style.configure(
            "Treeview",
            rowheight=26,
            background="white",
            fieldbackground="white",
            borderwidth=0,
        )
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 10), padding=(6, 6))
        style.map(
            "Treeview",
            background=[("selected", "#2563eb")],
            foreground=[("selected", "white")],
        )
        style.configure("TEntry", padding=4)
        style.configure(
            "Horizontal.TProgressbar",
            background="#2563eb",
            troughcolor="#e5e7eb",
            bordercolor="#e5e7eb",
            lightcolor="#2563eb",
            darkcolor="#2563eb",
        )

    def _build_ui(self):
        """Создаёт все элементы интерфейса."""
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill="both", expand=True)

        # --- выбор диска / папки ---
        path_row = ttk.Frame(outer)
        path_row.pack(fill="x")
        ttk.Label(path_row, text="Папка для сканирования:").pack(side="left")
        self.dir_entry = ttk.Entry(path_row, textvariable=self.dir_var)
        self.dir_entry.pack(side="left", fill="x", expand=True, padx=(8, 8))
        self.drive_combo = ttk.Combobox(
            path_row, values=available_drives(), width=10, state="readonly"
        )
        self.drive_combo.pack(side="left", padx=(0, 8))
        self.drive_combo.bind("<<ComboboxSelected>>", self._on_drive_selected)
        self.browse_btn = ttk.Button(path_row, text="Обзор…", command=self._choose_directory)
        self.browse_btn.pack(side="left")

        # --- фильтр, запуск и прогресс ---
        filter_row = ttk.Frame(outer)
        filter_row.pack(fill="x", pady=(10, 0))
        ttk.Label(filter_row, text="Минимальный размер, МБ:").pack(side="left")
        self.min_entry = ttk.Entry(filter_row, textvariable=self.min_mb_var, width=8)
        self.min_entry.pack(side="left", padx=(8, 12))
        self.scan_btn = ttk.Button(
            filter_row, text="Сканировать", style="Accent.TButton", command=self._start_scan
        )
        self.scan_btn.pack(side="left")
        self.stop_btn = ttk.Button(
            filter_row, text="Остановить", command=self._stop_scan, state="disabled"
        )
        self.stop_btn.pack(side="left", padx=(8, 16))
        self.progress = ttk.Progressbar(filter_row, mode="indeterminate")
        self.progress.pack(side="left", fill="x", expand=True)

        # --- статус ---
        status_row = ttk.Frame(outer)
        status_row.pack(fill="x", pady=(8, 4))
        ttk.Label(status_row, textvariable=self.status_var).pack(side="left")
        ttk.Label(
            status_row, textvariable=self.totals_var, style="Muted.TLabel"
        ).pack(side="right")
        ttk.Label(
            outer, textvariable=self.path_var, style="Muted.TLabel", anchor="w"
        ).pack(fill="x")

        # --- таблица результатов ---
        table_frame = ttk.Frame(outer)
        table_frame.pack(fill="both", expand=True, pady=(8, 8))
        columns = ("name", "size", "path", "mtime")
        self.tree = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="extended"
        )
        for col in columns:
            self.tree.heading(col, text=self.HEADINGS[col], command=lambda c=col: self._sort_by(c))
        self.tree.column("name", width=260, anchor="w", stretch=False)
        self.tree.column("size", width=110, anchor="e", stretch=False)
        self.tree.column("path", width=560, anchor="w")
        self.tree.column("mtime", width=150, anchor="center", stretch=False)

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.tag_configure("huge", foreground="#b91c1c")
        self.tree.bind("<Double-1>", lambda _event: self._open_folder())
        self.tree.bind("<Button-3>", self._show_context_menu)
        self._build_context_menu()

        # --- кнопки действий ---
        actions = ttk.Frame(outer)
        actions.pack(fill="x")
        ttk.Button(actions, text="Открыть папку", command=self._open_folder).pack(side="left")
        ttk.Button(actions, text="В корзину", command=self._move_to_trash).pack(
            side="left", padx=8
        )
        ttk.Button(
            actions,
            text="Удалить навсегда",
            style="Danger.TButton",
            command=self._delete_permanently,
        ).pack(side="left")
        ttk.Button(actions, text="Копировать путь", command=self._copy_path).pack(side="right")

        self._update_headings()

    def _build_context_menu(self):
        """Контекстное меню по правому клику на строке таблицы."""
        self.menu = tk.Menu(self, tearoff=False)
        self.menu.add_command(label="Открыть папку с файлом", command=self._open_folder)
        self.menu.add_command(label="Переместить в корзину", command=self._move_to_trash)
        self.menu.add_command(label="Удалить навсегда", command=self._delete_permanently)
        self.menu.add_separator()
        self.menu.add_command(label="Копировать путь", command=self._copy_path)

    # ------------------------------------------------------- выбор папки --
    def _on_drive_selected(self, _event=None):
        self.dir_var.set(self.drive_combo.get())

    def _choose_directory(self):
        initial = self.dir_var.get() or os.path.expanduser("~")
        directory = filedialog.askdirectory(initialdir=initial, title="Выберите диск или папку")
        if directory:
            self.dir_var.set(os.path.normpath(directory))

    # ------------------------------------------------------------ скан --
    def _start_scan(self):
        """Проверяет ввод и запускает сканирование в фоновом потоке."""
        if self.scanning:
            return

        root_dir = self.dir_var.get().strip().strip('"')
        if not root_dir or not os.path.isdir(root_dir):
            messagebox.showerror("Ошибка", "Укажите существующую папку или диск для сканирования.")
            return

        try:
            min_mb = float(self.min_mb_var.get().strip().replace(",", "."))
            if not (0 <= min_mb < 10 ** 9):
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Ошибка", "Минимальный размер должен быть неотрицательным числом (в мегабайтах)."
            )
            return

        self._clear_results()
        self.scanning = True
        self.stop_event = threading.Event()
        self.scan_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.browse_btn.configure(state="disabled")
        self.drive_combo.configure(state="disabled")
        self.min_entry.configure(state="disabled")
        self.status_var.set("Идёт сканирование…")
        self.path_var.set("")
        self.progress.start(12)

        self.scan_thread = threading.Thread(
            target=self._scan_worker,
            args=(root_dir, int(min_mb * 1024 * 1024), self.stop_event, self.msg_queue),
            daemon=True,
        )
        self.scan_thread.start()
        self._schedule_poll()

    def _stop_scan(self):
        """Просит фоновый поток завер��иться."""
        if self.stop_event is not None:
            self.stop_event.set()
            self.stop_btn.configure(state="disabled")
            self.status_var.set("Останавливаю сканирование…")

    @staticmethod
    def _scan_worker(root_dir, min_bytes, stop_event, out_queue):
        """
        Фоновый обход дерева каталогов.

        Ошибки доступа (PermissionError и прочие OSError) молча пропускаются,
        поэтому системные папки не роняют программу.
        """
        scanned = 0
        found = 0
        started = time.time()
        last_status = 0.0
        visited = set()

        def emit_status(path, force=False):
            nonlocal last_status
            now = time.time()
            if force or now - last_status >= STATUS_THROTTLE_S:
                out_queue.put(("status", path, scanned, found))
                last_status = now

        def ignore_walk_error(_error):
            # сюда попадают PermissionError и другие ошибки os.walk
            pass

        for dirpath, dirnames, filenames in os.walk(
            root_dir, topdown=True, onerror=ignore_walk_error
        ):
            if stop_event.is_set():
                break

            # не спускаемся в символические ссылки и уже посещённые каталоги
            # (защита от циклов из junction-точек в Windows)
            dirnames[:] = [
                d for d in dirnames if not os.path.islink(os.path.join(dirpath, d))
            ]
            try:
                st_dir = os.stat(dirpath)
                if st_dir.st_ino:
                    key = (st_dir.st_dev, st_dir.st_ino)
                    if key in visited:
                        dirnames[:] = []
                        continue
                    visited.add(key)
            except OSError:
                pass

            emit_status(dirpath)

            for name in filenames:
                if stop_event.is_set():
                    break
                full_path = os.path.join(dirpath, name)
                try:
                    st = os.stat(full_path, follow_symlinks=False)
                except OSError:
                    continue
                if not stat.S_ISREG(st.st_mode):
                    continue
                scanned += 1
                if st.st_size >= min_bytes:
                    found += 1
                    out_queue.put(
                        (
                            "found",
                            {
                                "name": name,
                                "size": st.st_size,
                                "path": full_path,
                                "mtime": st.st_mtime,
                            },
                        )
                    )
            emit_status(dirpath)

        out_queue.put(
            (
                "done",
                {
                    "stopped": stop_event.is_set(),
                    "scanned": scanned,
                    "found": found,
                    "elapsed": time.time() - started,
                },
            )
        )

    # ------------------------------------------- обработка очереди сообщений --
    def _schedule_poll(self):
        if self._poll_after_id is None:
            self._poll_after_id = self.after(QUEUE_POLL_MS, self._poll_queue)

    def _poll_queue(self):
        """Забирает сообщения фонового потока и обновляет интерфейс."""
        self._poll_after_id = None
        processed = 0
        max_per_tick = 400  # чтобы интерфейс не подвисал на большом потоке результатов
        while processed < max_per_tick:
            try:
                message = self.msg_queue.get_nowait()
            except queue.Empty:
                break
            processed += 1
            kind = message[0]
            if kind == "status":
                _, path, scanned, found = message
                self.path_var.set(self._short_path(path))
                self.status_var.set(
                    f"Идёт сканирование… проверено: {format_count(scanned)}, "
                    f"найдено: {format_count(found)}"
                )
            elif kind == "found":
                self._add_result(message[1])
            elif kind == "done":
                self._finish_scan(message[1])

        if self.scanning or not self.msg_queue.empty():
            self._schedule_poll()

    def _finish_scan(self, summary):
        """Возвращает интерфейс в обычное состояние после сканирования."""
        self.scanning = False
        self.progress.stop()
        self.progress.configure(value=0)
        self.scan_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.browse_btn.configure(state="normal")
        self.drive_combo.configure(state="readonly")
        self.min_entry.configure(state="normal")
        self.path_var.set("")
        prefix = "Сканирование остановлено" if summary["stopped"] else "Готово"
        self.status_var.set(
            f"{prefix}: проверено {format_count(summary['scanned'])}, "
            f"найдено {format_count(summary['found'])} за {summary['elapsed']:.1f} с"
        )
        self._apply_sort()

    # --------------------------------------------------- таблица результатов --
    def _add_result(self, record):
        """Добавляет найденный файл в таблицу."""
        index = len(self.records)
        tags = []
        if index % 2:
            tags.append("odd")
        if record["size"] >= 1024 ** 3:
            tags.append("huge")
        item = self.tree.insert(
            "",
            "end",
            values=(
                record["name"],
                human_size(record["size"]),
                record["path"],
                format_mtime(record["mtime"]),
            ),
            tags=tags,
        )
        self.records[item] = record
        self.total_size += record["size"]
        self.totals_var.set(
            f"Найдено: {format_count(len(self.records))} · {human_size(self.total_size)}"
        )

    def _sort_by(self, column):
        """Сортировка по клику на заголовок столбца (повторный клик — реверс)."""
        if column == self.sort_column:
            self.sort_reverse = not self.sort_reverse
        else:
            self.sort_column = column
            self.sort_reverse = column in ("size", "mtime")
        self._apply_sort()

    def _apply_sort(self):
        """Переставляет строки таблицы согласно текущей сортировке."""
        items = list(self.tree.get_children(""))
        if not items:
            self._update_headings()
            return

        column = self.sort_column

        def key(item):
            record = self.records[item]
            if column == "name":
                return record["name"].casefold()
            if column == "size":
                return record["size"]
            if column == "mtime":
                return record["mtime"]
            return record["path"].casefold()

        items.sort(key=key, reverse=self.sort_reverse)
        for index, item in enumerate(items):
            self.tree.move(item, "", index)

        # обновляем «зебру» и подсветку очень больших файлов после сортировки
        for index, item in enumerate(items):
            record = self.records[item]
            tags = ["odd"] if index % 2 else []
            if record["size"] >= 1024 ** 3:
                tags.append("huge")
            self.tree.item(item, tags=tags)

        self._update_headings()

    def _update_headings(self):
        """Показывает стрелку направления сортировки в заголовке."""
        for col, title in self.HEADINGS.items():
            arrow = ""
            if col == self.sort_column:
                arrow = " ▼" if self.sort_reverse else " ▲"
            self.tree.heading(col, text=title + arrow)

    # --------------------------------------------------------- действия --
    def _show_context_menu(self, event):
        item = self.tree.identify_row(event.y)
        if not item:
            return
        if item not in self.tree.selection():
            self.tree.selection_set(item)
        try:
            self.menu.tk_popup(event.x_root, event.y_root)
        finally:
            self.menu.grab_release()

    def _open_folder(self):
        items = self.tree.selection()
        if not items:
            messagebox.showinfo("Открыть папку", "Сначала выберите файл в таблице.")
            return
        record = self.records.get(items[0])
        if record:
            open_containing_folder(record["path"])

    def _move_to_trash(self):
        items = self.tree.selection()
        if not items:
            messagebox.showinfo("Корзина", "Сначала выберите файл в таблице.")
            return
        if send2trash is None:
            messagebox.showerror(
                "Нет библиотеки send2trash",
                "Для перемещения в корзину установите библиотеку:\n\npip install send2trash",
            )
            return
        if len(items) > 1 and not messagebox.askyesno(
            "Подтверждение", f"Переместить {len(items)} файлов в корзину?"
        ):
            return

        errors = []
        for item in items:
            record = self.records.get(item)
            if not record:
                continue
            try:
                send2trash(record["path"])
            except Exception as exc:  # разные ОС дают разные типы ошибок
                errors.append(f"{record['path']}\n  → {exc}")
                continue
            self._remove_item(item)
        if errors:
            messagebox.showwarning(
                "Не удалось переместить в корзину", "\n\n".join(errors[:10])
            )

    def _delete_permanently(self):
        items = self.tree.selection()
        if not items:
            messagebox.showinfo("Удаление", "Сначала выберите файл в таблице.")
            return

        preview = "\n".join(
            self.records[i]["path"] for i in items[:5] if i in self.records
        )
        if len(items) > 5:
            preview += f"\n… и ещё {len(items) - 5}"
        if not messagebox.askyesno(
            "Удалить навсегда?",
            "Файлы будут удалены БЕЗ возможности восстановления.\n\n"
            f"{preview}\n\nПродолжить?",
            icon="warning",
        ):
            return

        errors = []
        for item in items:
            record = self.records.get(item)
            if not record:
                continue
            try:
                os.remove(record["path"])
            except OSError as exc:
                errors.append(f"{record['path']}\n  → {exc}")
                continue
            self._remove_item(item)
        if errors:
            messagebox.showwarning("Не удалось удалить", "\n\n".join(errors[:10]))

    def _copy_path(self):
        items = self.tree.selection()
        paths = [self.records[i]["path"] for i in items if i in self.records]
        if paths:
            self.clipboard_clear()
            self.clipboard_append("\n".join(paths))

    def _remove_item(self, item):
        """Убирает строку из таблицы и обновляет итоги."""
        record = self.records.pop(item, None)
        if record:
            self.total_size -= record["size"]
        if self.tree.exists(item):
            self.tree.delete(item)
        self.totals_var.set(
            f"Найдено: {format_count(len(self.records))} · {human_size(max(self.total_size, 0))}"
        )

    def _clear_results(self):
        for item in self.tree.get_children(""):
            self.tree.delete(item)
        self.records.clear()
        self.total_size = 0
        self.totals_var.set("Найдено: 0 файлов")

    @staticmethod
    def _short_path(path, limit=120):
        """Обрезает длинный путь для строки статуса."""
        if len(path) <= limit:
            return path
        return "…" + path[-limit:]

    def _on_close(self):
        """Аккуратно завершает сканирование при закрытии окна."""
        if self.scanning and self.stop_event is not None:
            if not messagebox.askyesno("Выход", "Сканирование ещё идёт. Остановить и выйти?"):
                return
            self.stop_event.set()
        self.destroy()


def main():
    # чёткая отрисовка на экранах с масштабированием (Windows)
    if os.name == "nt":
        try:
            import ctypes

            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    app = LargeFileFinder()
    app.mainloop()


if __name__ == "__main__":
    main()

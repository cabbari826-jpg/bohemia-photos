#!/usr/bin/env python3
"""Окно программы. Сначала выбирается действие:
  • «Proforma / Invoice → Excel» — PDF или Excel документов в Excel-отчёт, по желанию сверка с прайсами;
  • «Фото из каталогов» — вырезка фото по прайсам (бренд каждого прайса — Bohemia, Guzzini, Helios
    или Coincasa — определяется сам, его можно поменять).
"""
import os
import sys
import queue
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import bohemia_photos as core
import guzzini_photos
import coincasa_photos
import invoice_reader
import updater
import ui_theme as ui
import motion
from motion import MotionButton

APP_TITLE = 'Inventa — каталоги и документы'
BRANDS = {'bohemia': ('Bohemia', core), 'guzzini': ('Guzzini', guzzini_photos), 'helios': ('Helios', guzzini_photos),
          'coincasa': ('Coincasa', coincasa_photos)}
PRICE_TYPES = [('Excel и PDF', '*.xlsx *.xls *.csv *.pdf *.PDF'), ('Все файлы', '*.*')]


def open_path(p):
    if not p or not os.path.exists(p):
        return
    if sys.platform.startswith('win'):
        os.startfile(p)
    elif sys.platform == 'darwin':
        os.system(f'open "{p}"')
    else:
        os.system(f'xdg-open "{p}"')


# ---- перетаскивание файлов мышью (tkinterdnd2; без него программа работает как раньше)
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except Exception:          # библиотеки нет — просто без drag'n'drop
    TkinterDnD = DND_FILES = None
DND_OK = False


def enable_dnd(root):
    global DND_OK
    if TkinterDnD is None:
        return
    try:
        TkinterDnD._require(root)
        DND_OK = True
    except Exception:
        DND_OK = False


def _settings_path():
    return os.path.join(os.environ.get('LOCALAPPDATA') or os.path.expanduser('~'), 'Inventa', 'settings.json')


def load_settings():
    import json
    try:
        with open(_settings_path(), encoding='utf-8') as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(**kw):
    import json
    d = load_settings()
    d.update(kw)
    try:
        os.makedirs(os.path.dirname(_settings_path()), exist_ok=True)
        with open(_settings_path(), 'w', encoding='utf-8') as f:
            json.dump(d, f)
    except OSError:
        pass


def drop_weight(paths):
    """Сколько весят перетащенные файлы (папка — сумма файлов в ней, без вложенных)."""
    total = 0
    for p in paths:
        try:
            if os.path.isdir(p):
                total += sum(os.path.getsize(os.path.join(p, f)) for f in os.listdir(p)
                             if os.path.isfile(os.path.join(p, f)))
            else:
                total += os.path.getsize(p)
        except OSError:
            pass
    return total


def on_drop(widget, callback, field=None):
    """callback(список путей) при перетаскивании файлов/папок на виджет; field — поле, которое
    подсвечивается, пока файлы над ним, и «подпрыгивает» при сбросе."""
    if not DND_OK:
        return

    def handler(e):
        try:
            paths = [p for p in widget.tk.splitlist(e.data) if p]
            if field is not None:
                field.dropped(drop_weight(paths))
            if paths:
                callback(paths)
        except Exception:
            traceback.print_exc()
        return e.action

    def enter(e):
        if field is not None:
            field.drag_over(True)
        return e.action

    def leave(e):
        if field is not None:
            field.drag_over(False)
        return e.action

    targets = [widget] + ([field] if field is not None and field is not widget else [])
    for w in targets:
        try:
            w.drop_target_register(DND_FILES)
            w.dnd_bind('<<Drop>>', handler)
            w.dnd_bind('<<DropEnter>>', enter)
            w.dnd_bind('<<DropLeave>>', leave)
        except Exception:
            pass


def step(parent, r, num, title, hint=''):
    """Левая колонка шага: кружок с номером, название и подсказка."""
    cell = tk.Frame(parent, bg=ui.CARD)
    cell.grid(row=r, column=0, sticky='nw', pady=(8, 6), padx=(0, 14))
    ui.badge(cell, str(num)).grid(row=0, column=0, rowspan=2, sticky='n', padx=(0, 10))
    tk.Label(cell, text=title, bg=ui.CARD, fg=ui.INK, font=ui.F['bold'], anchor='w', justify='left').grid(
        row=0, column=1, sticky='w')
    if hint:
        tk.Label(cell, text=hint, bg=ui.CARD, fg=ui.MUTED, font=ui.F['small'], anchor='w', justify='left').grid(
            row=1, column=1, sticky='w')
    return cell


BTN_W, BTN_H, FIELD_H = 128, 44, 52      # одинаковые размеры кнопок и полей на всех экранах


def button_pair(parent, first, second, extra=()):
    """Две кнопки одинакового размера в ряд (+ дополнительные ниже)."""
    f = tk.Frame(parent, bg=ui.CARD)
    for k, (text, cmd) in enumerate((first, second)):
        MotionButton(f, text=text, command=cmd, width=BTN_W, height=BTN_H).grid(row=0, column=k)
    for k, (text, cmd) in enumerate(extra):
        MotionButton(f, text=text, command=cmd, width=BTN_W, height=BTN_H).grid(row=k + 1, column=0)
    return f


def path_row(parent, r, num, label, var, cmd, folder=True, hint=''):
    step(parent, r, num, label, hint)
    fld = motion.entry_field(parent, var, height=FIELD_H)
    fld.grid(row=r, column=1, sticky='new', pady=(4, 4))

    def open_it():
        p = var.get().strip()
        if p and not os.path.isdir(p):
            p = os.path.dirname(p)
        if p and os.path.isdir(p):
            open_path(p)
        else:
            messagebox.showinfo(APP_TITLE, 'Сначала выберите папку.')
    button_pair(parent, ('Обзор…', cmd), ('Открыть', open_it)).grid(row=r, column=2, sticky='ne', padx=(6, 0),
                                                                   pady=(4, 4))
    # перетащили файл в поле папки — берём папку, где он лежит
    on_drop(fld.inner, lambda ps: var.set(os.path.normpath(ps[0] if not folder or os.path.isdir(ps[0])
                                                           else os.path.dirname(ps[0]))), field=fld)
    return fld


class FileList(ttk.Frame):
    """Список файлов с кнопками «Добавить…» / «Убрать». label(path) — как показывать строку."""

    def __init__(self, master, title, filetypes, label=os.path.basename, extra=None, height=4):
        super().__init__(master, style='Flat.TFrame')
        self.paths, self.title, self.filetypes, self.label = [], title, filetypes, label
        self.columnconfigure(0, weight=1)
        self.field = motion.list_field(self, rows=height, selectmode='extended')
        self.field.grid(row=0, column=0, sticky='new')
        self.box = self.field.inner
        button_pair(self, ('+  Добавить…', self.add), ('Убрать', self.remove), extra or ()).grid(
            row=0, column=1, sticky='n', padx=(6, 0))
        self.on_add = None
        on_drop(self.box, self.add_paths, field=self.field)
        if DND_OK and not self.paths:
            self.box.insert('end', '↓  перетащите файлы сюда')
            self.box.itemconfigure(0, foreground=ui.MUTED)
            self._hint = True

    _hint = False

    def _exts(self):
        ext = set()
        for _, pat in self.filetypes:
            for x in pat.split():
                if x in ('*.*', '*'):
                    continue
                ext.add(x.lstrip('*').lower())
            break      # первая группа — «свои» типы файлов
        return ext

    def add_paths(self, ps):
        """Перетащенные файлы и папки (из папки — файлы подходящих типов)."""
        ext = self._exts()
        files = []
        for p in ps:
            p = os.path.normpath(p)
            if os.path.isdir(p):
                files += sorted(os.path.join(p, f) for f in os.listdir(p)
                                if os.path.splitext(f)[1].lower() in ext and not f.startswith('~$'))
            elif os.path.isfile(p):
                files.append(p)
        skipped = [f for f in files if ext and os.path.splitext(f)[1].lower() not in ext]
        files = [f for f in files if f not in skipped]
        self._add(files)
        if skipped:
            messagebox.showwarning(APP_TITLE, 'Не добавлены (другой тип файла):\n' +
                                   '\n'.join(os.path.basename(f) for f in skipped[:15]))

    def add(self):
        self._add(filedialog.askopenfilenames(title=self.title, filetypes=self.filetypes))

    def _add(self, ps):
        if ps and self._hint:
            self.box.delete(0, 'end')
            self._hint = False
        new = []
        for p in ps:
            if p not in self.paths:
                self.paths.append(p)
                self.box.insert('end', self.label(p))
                new.append(len(self.paths) - 1)
        if new:
            self.box.see(new[-1])
            motion.flash_items(self.box, new)
        if ps and self.on_add:
            self.on_add(ps)

    def remove(self):
        if self._hint:
            return
        for i in reversed(self.box.curselection()):
            self.box.delete(i)
            del self.paths[i]

    def refresh(self):
        if self._hint:
            return
        sel = self.box.curselection()
        self.box.delete(0, 'end')
        for p in self.paths:
            self.box.insert('end', self.label(p))
        for i in sel:
            self.box.selection_set(i)


class DocsScreen(ttk.Frame):
    """Proforma / Invoice -> Excel."""
    action = 'Сделать Excel'
    eyebrow = 'ДОКУМЕНТЫ ПОСТАВЩИКА'
    heading = 'Proforma / Invoice → Excel, сверка с заказом'

    def __init__(self, master):
        super().__init__(master)
        self.out = tk.StringVar()
        box = ui.card(self, padding=(26, 16, 26, 4))
        box.pack(fill='x')
        frm = ttk.Frame(box, style='Flat.TFrame')
        frm.pack(fill='x')
        # запас внизу карточки: когда поле «проседает» от упавшего файла, запас уменьшается на столько же,
        # и карточка не меняет размер — двигаются только соседние строки внутри неё (быстро, без мигания)
        self.after_idle(lambda: motion.attach_spacer(frm, box))
        frm.columnconfigure(1, weight=1)
        step(frm, 0, 1, 'Документы поставщика', 'Proforma / Invoice, PDF или Excel')
        self.docs = FileList(frm, 'Proforma / Invoice',
                             [('PDF и Excel', '*.pdf *.PDF *.xlsx *.xls *.csv'), ('Все файлы', '*.*')], height=3)
        self.docs.grid(row=0, column=1, columnspan=2, sticky='ew', pady=6)
        self.docs.on_add = self._suggest_out
        step(frm, 1, 2, 'Наши заказы поставщику', 'Excel, необязательно')
        self.orders = FileList(frm, 'Заказы поставщику', [('Excel', '*.xlsx *.xls *.csv'), ('Все файлы', '*.*')],
                               height=2)
        self.orders.grid(row=1, column=1, columnspan=2, sticky='ew', pady=6)
        self.orders.on_add = self._suggest_out
        step(frm, 2, 3, 'Прайсы для сверки', 'необязательно, можно несколько')
        self.prices = FileList(frm, 'Прайс-листы', PRICE_TYPES, height=2)
        self.prices.grid(row=2, column=1, columnspan=2, sticky='ew', pady=6)
        out_e = path_row(frm, 3, 4, 'Куда сохранить Excel', self.out, self.pick_out, folder=False)
        # перетащили папку — отчёт в неё, перетащили xlsx — в этот файл
        on_drop(out_e.inner, lambda ps: self.out.set(os.path.join(ps[0], 'documents_report.xlsx')
                                                     if os.path.isdir(ps[0]) else os.path.normpath(ps[0])),
                field=out_e)
        ttk.Label(self, style='Muted.TLabel',
                  text='Если добавить и документы, и заказы — в отчёте будет лист «Сверка с заказом»: '
                       'чего нет, что лишнее, где другое кол-во или цена.', wraplength=820, justify='left').pack(
            anchor='w', pady=(8, 0))

    def _suggest_out(self, ps):
        if not self.out.get():
            self.out.set(os.path.join(os.path.dirname(ps[0]), 'documents_report.xlsx'))

    def pick_out(self):
        p = filedialog.asksaveasfilename(title='Куда сохранить Excel', defaultextension='.xlsx',
                                         filetypes=[('Excel', '*.xlsx')], initialfile='documents_report.xlsx')
        if p:
            self.out.set(p)

    def result_path(self):
        return self.out.get().strip()

    def job(self):
        files, prices, out = list(self.docs.paths), list(self.prices.paths), self.out.get().strip()
        orders = list(self.orders.paths)
        if not files and not orders:
            messagebox.showwarning(APP_TITLE, 'Добавьте документы поставщика (Proforma / Invoice) '
                                              'и/или наши заказы — кнопки «Добавить…».')
            return None
        if not out:
            messagebox.showwarning(APP_TITLE, 'Укажите, куда сохранить Excel.')
            return None
        if not out.lower().endswith('.xlsx'):
            out += '.xlsx'
            self.out.set(out)

        def work(log, progress):
            r = invoice_reader.run(files, out, prices or None, log=log, progress=progress, order_paths=orders or None)
            msg = f'Готово. Документов: {r["docs"]}, позиций: {r["items"]}\n'
            if r['orders']:
                msg += f'Позиций в заказах: {r["orders"]}\n'
            if r['order_stats']:
                msg += '\nСверка заказа с документами:\n' + '\n'.join(
                    f'  {k}: {v}' for k, v in r['order_stats'].most_common()) + '\n'
            if r['bad_lines']:
                msg += f'Строк, где кол-во × цена ≠ сумма: {r["bad_lines"]}\n'
            if r['stats']:
                msg += '\nСверка с прайсом:\n' + '\n'.join(f'  {k}: {v}' for k, v in r['stats'].most_common())
            if r['errors']:
                msg += '\n\nНе прочитаны:\n' + '\n'.join(r['errors'])
            return msg + f'\n\nExcel: {out}', out
        return work


class PhotosScreen(ttk.Frame):
    """Фото из каталогов по одному или нескольким прайсам."""
    action = 'Вырезать фото'
    eyebrow = 'КАТАЛОГИ'
    heading = 'Фото из каталогов'

    def __init__(self, master):
        super().__init__(master)
        self.brand = {}
        self.catalogs, self.existing, self.out = tk.StringVar(), tk.StringVar(), tk.StringVar()
        box = ui.card(self, padding=(26, 16, 26, 4))
        box.pack(fill='x')
        frm = ttk.Frame(box, style='Flat.TFrame')
        frm.pack(fill='x')
        # запас внизу карточки: когда поле «проседает» от упавшего файла, запас уменьшается на столько же,
        # и карточка не меняет размер — двигаются только соседние строки внутри неё (быстро, без мигания)
        self.after_idle(lambda: motion.attach_spacer(frm, box))
        frm.columnconfigure(1, weight=1)
        step(frm, 0, 1, 'Прайс-листы', 'можно несколько брендов')
        self.prices = FileList(frm, 'Прайс-листы', PRICE_TYPES, label=self._label,
                               extra=[('Сменить бренд', self.toggle_brand)])
        self.prices.grid(row=0, column=1, columnspan=2, sticky='ew', pady=6)
        self.prices.on_add = self._added
        path_row(frm, 1, 2, 'Папка с каталогами', self.catalogs, self.pick_catalogs, hint='PDF-каталоги, для Coincasa — PDF заказов')
        path_row(frm, 2, 3, 'Имеющиеся фото', self.existing, self.pick_existing, hint='необязательно — их пропустим')
        path_row(frm, 3, 4, 'Куда сохранить результат', self.out, self.pick_out)
        ttk.Label(self, style='Muted.TLabel',
                  text='Бренд каждого прайса определяется по кодам. Если ошибся — выделите прайс и нажмите '
                       '«Сменить бренд». Coincasa: прайс Cat_XXXX_dbformat.xlsx, в папке — PDF заказов '
                       '(ORDER PROPOSAL); фото сохраняются по Article Code, цены и кол-во сверяются с прайсом.', wraplength=820, justify='left').pack(anchor='w', pady=(8, 0))

    def _label(self, p):
        name = BRANDS[self.brand.get(p, 'bohemia')][0]
        return f'{name}  —  {os.path.basename(p)}'

    def _added(self, ps):
        for p in ps:
            if p not in self.brand:
                try:
                    self.brand[p] = guzzini_photos.detect_brand(p)
                except Exception:
                    self.brand[p] = 'bohemia'
        self.prices.refresh()
        if not self.catalogs.get():
            self.catalogs.set(os.path.dirname(ps[0]))
        if not self.out.get():
            self.out.set(os.path.join(os.path.dirname(ps[0]), 'photos_result'))

    def toggle_brand(self):
        sel = [] if self.prices._hint else self.prices.box.curselection()
        if not sel:
            messagebox.showinfo(APP_TITLE, 'Выделите прайс в списке, потом нажмите «Сменить бренд».')
            return
        for i in sel:
            p = self.prices.paths[i]
            order = list(BRANDS)
            self.brand[p] = order[(order.index(self.brand.get(p, 'bohemia')) + 1) % len(order)]
        self.prices.refresh()

    def pick_catalogs(self):
        p = filedialog.askdirectory(title='Папка с PDF-каталогами')
        if p:
            self.catalogs.set(p)

    def pick_existing(self):
        p = filedialog.askdirectory(title='Папка с уже имеющимися фото')
        if p:
            self.existing.set(p)

    def pick_out(self):
        p = filedialog.askdirectory(title='Папка для результата')
        if p:
            self.out.set(p)

    def result_path(self):
        return self.out.get().strip()

    def job(self):
        prices, cats, out = list(self.prices.paths), self.catalogs.get().strip(), self.out.get().strip()
        if not prices:
            messagebox.showwarning(APP_TITLE, 'Нажмите «Добавить…» и выберите один или несколько прайс-листов.')
            return None
        if not os.path.isdir(cats):
            messagebox.showwarning(APP_TITLE, 'Выберите папку с PDF-каталогами.')
            return None
        if not out:
            messagebox.showwarning(APP_TITLE, 'Выберите папку для результата.')
            return None
        existing = self.existing.get().strip() or None
        if existing and not os.path.isdir(existing):
            messagebox.showwarning(APP_TITLE, 'Папка с имеющимися фото не найдена.')
            return None
        brands = {p: self.brand.get(p, 'bohemia') for p in prices}

        def work(log, progress):
            lines, last = [], out
            for n, p in enumerate(prices):
                name, module = BRANDS[brands[p]]
                stem = os.path.splitext(os.path.basename(p))[0]
                dest = out if len(prices) == 1 else os.path.join(out, f'{name}_{stem}')
                log(f'\n=== {name}: {os.path.basename(p)} ===')

                def prog(v, n=n):
                    progress((n + v) / len(prices))
                try:
                    stats, saved = module.run(p, cats, dest, log=log, progress=prog, existing_dir=existing)
                except core.PriceError as e:
                    log(f'Ошибка: {e}')
                    lines.append(f'{name} — {os.path.basename(p)}: ошибка: {e}')
                    continue
                found = sum(v for k, v in stats.items() if k not in ('есть в папке', 'нет в каталогах'))
                check = sum(v for k, v in stats.items() if k.startswith('проверить'))
                lines.append(f'{name} — {os.path.basename(p)}: артикулов {sum(stats.values())}, '
                             f'новых фото {found}, проверить {check}, уже есть {stats.get("есть в папке", 0)}, '
                             f'нет в каталогах {stats.get("нет в каталогах", 0)}')
                last = dest
            return 'Готово.\n\n' + '\n\n'.join(lines) + f'\n\nРезультат: {out}', out if len(prices) > 1 else last
        return work


def enable_dpi_awareness():
    """Windows с масштабом 125–175 %: без этого окно растягивается системой, выходит за экран и размыто."""
    if sys.platform.startswith('win'):
        try:
            import ctypes
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(1)
            except Exception:
                ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class App(tk.Tk):
    def __init__(self):
        enable_dpi_awareness()
        ui.load_fonts()
        super().__init__()
        enable_dnd(self)
        motion.set_enabled(load_settings().get('animation', True))
        ui.apply(self)
        self.title(APP_TITLE)
        try:   # иконка окна (в exe файл вшит рядом с программой)
            base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
            self.iconbitmap(default=os.path.join(base, 'app.ico'))
        except Exception:
            pass
        self.place_window()
        self.q = queue.Queue()
        self.worker = None
        self.last_out = None
        self._build_header()
        self.container = ttk.Frame(self)
        self.container.pack(fill='both', expand=True)
        self.container.rowconfigure(0, weight=1)
        self.container.columnconfigure(0, weight=1)
        # Все экраны лежат стопкой в одной ячейке и всегда «на месте»: переход — это просто поднять
        # нужный наверх. Ничего не перекладывается и не перерисовывается заново, поэтому мгновенно.
        self.home = self._build_home()
        self.screens = {'docs': DocsScreen, 'photos': PhotosScreen}
        self.work_frame = self._build_work()
        self.work_frame.grid(row=0, column=0, sticky='nsew')
        self.home.grid(row=0, column=0, sticky='nsew')
        self.current = None
        self.show_home()
        self.after(100, self.poll)
        self.after(400, self._prebuild)        # экраны задач строим заранее, пока пользователь смотрит на главный
        if getattr(sys, 'frozen', False):
            self.after(300, self.after_update)
            self.after(1500, self.check_updates)    # тихая проверка при запуске собранной программы

    def place_window(self):
        """Окно по центру экрана и целиком на экране; на маленьком экране — развернуть."""
        self.update_idletasks()
        scale = max(1.0, self.winfo_fpixels('1i') / 96)        # масштаб Windows (1.25, 1.5…)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(int(900 * scale), int(sw * 0.9))
        h = min(int(780 * scale), int(sh * 0.88))               # запас на панель задач
        self.minsize(min(int(640 * scale), w), min(int(480 * scale), h))
        x, y = max(0, (sw - w) // 2), max(0, (sh - h) // 2 - int(20 * scale))
        self.geometry(f'{w}x{h}+{x}+{y}')
        if sh < 800 * scale and sys.platform.startswith('win'):
            try:
                self.state('zoomed')
            except tk.TclError:
                pass

    # ---- экраны
    def _build_header(self):
        h = tk.Frame(self, bg=ui.TEAL, height=ui._px(62))
        h.pack(fill='x')
        h.pack_propagate(False)
        self._logo = ui.logo(self, 30)
        if self._logo:
            tk.Label(h, image=self._logo, bg=ui.TEAL).pack(side='left', padx=(18, 10))
        tk.Label(h, text='Inventa', bg=ui.TEAL, fg='#ffffff', font=ui.F['brand']).pack(side='left', pady=(0, 6))
        tk.Label(h, text='by Jooble Soft', bg=ui.TEAL, fg='#9cc3cc', font=ui.F['small']).pack(
            side='left', padx=(10, 0), pady=(8, 0))
        self.upd_btn = MotionButton(h, text='Проверить обновления', kind='ghost', width=176, height=34, bg=ui.TEAL,
                                    command=lambda: self.check_updates(True))
        self.upd_btn.pack(side='right', padx=(0, 18))
        self.anim_btn = MotionButton(h, text=self._anim_text(), kind='ghost', width=150, height=34, bg=ui.TEAL,
                                     command=self.toggle_animation)
        self.anim_btn.pack(side='right', padx=(0, 8))
        tk.Label(h, text=f'версия {updater.current_version()}', bg=ui.TEAL, fg='#9cc3cc',
                 font=ui.F['small']).pack(side='right', padx=(0, 12))
        self.upd_label = tk.Label(h, text='', bg=ui.TEAL, fg=ui.AMBER, font=ui.F['small'])
        self.upd_label.pack(side='right', padx=(0, 12))

    @staticmethod
    def _anim_text():
        return 'Анимация: вкл' if motion.ENABLED else 'Анимация: выкл'

    def toggle_animation(self):
        motion.set_enabled(not motion.ENABLED)
        save_settings(animation=motion.ENABLED)
        self.anim_btn.configure(text=self._anim_text())

    TASKS = [
        ('docs', '📄', 'Proforma / Invoice → Excel',
         'Позиции из PDF или Excel документов поставщика — в аккуратную таблицу Excel.',
         ['Сверка с нашим заказом: чего нет, что лишнее', 'Сверка цен с прайс-листами',
          'Проверка «кол-во × цена = сумма»']),
        ('photos', '🖼', 'Фото из каталогов',
         'По кодам из прайс-листа находит товары в PDF-каталогах и сохраняет их фото.',
         ['Bohemia, Guzzini, Helios, Coincasa', 'Несколько прайсов за один запуск', 'Пропускает фото, которые уже есть']),
    ]

    def _build_home(self):
        f = ttk.Frame(self.container, padding=(28, 22, 28, 18))
        ttk.Label(f, text='ЗАДАЧИ', style='Eyebrow.TLabel').pack(anchor='w')
        ttk.Label(f, text='Что нужно сделать?', style='H1.TLabel').pack(anchor='w', pady=(2, 2))
        ttk.Label(f, text='Выберите задачу, добавьте файлы (можно перетащить мышью) и нажмите одну кнопку. '
                         'Исходные файлы не меняются.', style='Muted.TLabel').pack(anchor='w', pady=(0, 18))
        row = ttk.Frame(f)
        row.pack(fill='both', expand=True)
        for col, (key, icon, title, desc, points) in enumerate(self.TASKS):
            row.columnconfigure(col, weight=1, uniform='task')
            c = ui.card(row, padding=(28, 26, 28, 26), cursor='hand2')
            c.grid(row=0, column=col, sticky='nsew', padx=(0 if col == 0 else 8, 8 if col == 0 else 0))
            ic = ui.icon_tile(c, icon)
            ic.pack(anchor='w')
            tk.Label(c, text=title, bg=ui.CARD, fg=ui.INK, font=ui.F['h3'], anchor='w').pack(
                anchor='w', pady=(14, 4))
            d = tk.Label(c, text=desc, bg=ui.CARD, fg=ui.INK_SOFT, font=ui.F['body'], justify='left', anchor='w',
                         wraplength=330)
            d.pack(anchor='w', fill='x')
            tk.Frame(c, bg=ui.LINE, height=1).pack(fill='x', pady=12)
            for ptxt in points:
                ui.bullet(c, ptxt).pack(anchor='w', fill='x', pady=2)
            MotionButton(c, text='Открыть  →', kind='accent', width=160, height=46, bg=ui.CARD,
                         command=lambda k=key: self.show(k)).pack(anchor='w', pady=(14, 0))
            # вся карточка кликабельна; при наведении — бирюзовая рамка
            for w in [c] + list(c.winfo_children()):
                if isinstance(w, (tk.Label, ttk.Frame)) or w is c:
                    w.bind('<Button-1>', lambda e, k=key: self.show(k))
            hv = motion.CardHover(c, [f'CardH{i}.TFrame' for i in range(8)])
            c.bind('<Enter>', lambda e, hv=hv: hv.set(True))
            c.bind('<Leave>', lambda e, c=c, hv=hv: hv.set(
                str(c.winfo_containing(e.x_root, e.y_root) or '').startswith(str(c))))
            c.bind('<Configure>', lambda e, d=d: d.configure(wraplength=max(200, e.width - 60)))
        return f

    # ---- обновления
    def after_update(self):
        """Проверка после автообновления: версия сменилась или нет (тогда — журнал установщика)."""
        try:
            res = updater.pending_result()
        except Exception:
            return
        if not res:
            return
        if res[0] == 'ok':
            self.upd_label.configure(text=f'Обновлено до версии {res[1]}')
            return
        if messagebox.askyesno(APP_TITLE, f'Обновление до версии {res[1]} не установилось '
                                          f'(сейчас {updater.current_version()}).\n\n'
                                          f'Конец журнала установки:\n{res[2][-1200:]}\n\n'
                                          f'Открыть страницу загрузки, чтобы поставить вручную?'):
            import webbrowser
            webbrowser.open(f'https://github.com/{updater.REPO}/releases/latest')

    def check_updates(self, manual=False):
        self.upd_btn.configure(state='disabled')
        self.upd_label.configure(text='Проверяю…' if manual else '')

        def worker():
            try:
                self.q.put(('upd', (updater.check(), manual, None)))
            except Exception as e:
                self.q.put(('upd', (None, manual, e)))
        threading.Thread(target=worker, daemon=True).start()

    def _on_update(self, rel, manual, err):
        self.upd_btn.configure(state='normal')
        if err:
            self.upd_label.configure(text='')
            if manual:
                if getattr(err, 'code', None) == 404:
                    messagebox.showwarning(APP_TITLE, 'Не удалось найти релизы: репозиторий программы на GitHub '
                                                      'закрыт (private), а программа заходит туда без входа. '
                                                      'Сделайте репозиторий публичным, и обновления заработают.')
                elif messagebox.askyesno(APP_TITLE, f'Не удалось проверить обновления (нет интернета или GitHub '
                                                    f'недоступен).\n\n{err}\n\nОткрыть страницу загрузки в браузере, '
                                                    f'чтобы скачать новую версию вручную?'):
                    import webbrowser
                    webbrowser.open(f'https://github.com/{updater.REPO}/releases/latest')
            return
        if not rel:
            self.upd_label.configure(text='Установлена последняя версия' if manual else '')
            return
        self.upd_label.configure(text=f'Есть версия {rel["version"]}')
        notes = rel['notes'].strip()
        if len(notes) > 900:
            notes = notes[:900] + '…'
        if updater.is_installed() and rel['setup_url']:
            if messagebox.askyesno(APP_TITLE, f'Доступна новая версия {rel["version"]} '
                                              f'(у вас {updater.current_version()}).\n\n{notes}\n\n'
                                              f'Скачать и установить сейчас? Программа закроется и откроется снова.'):
                self.install_update(rel)
        elif messagebox.askyesno(APP_TITLE, f'Доступна новая версия {rel["version"]} '
                                            f'(у вас {updater.current_version()}).\n\n'
                                            f'Эта копия запущена без установки. Открыть страницу загрузки?'):
            import webbrowser
            webbrowser.open(rel['page'])

    def install_update(self, rel):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo(APP_TITLE, 'Дождитесь окончания текущей работы и повторите.')
            return
        self.upd_btn.configure(state='disabled')
        self.upd_label.configure(text='Скачиваю обновление…')
        self._upd_version = rel['version']

        def worker():
            try:
                path = updater.download(rel['setup_url'],
                                        lambda v: self.q.put(('upd_prog', v)))
                self.q.put(('upd_ready', path))
            except Exception as e:
                self.q.put(('upd_fail', str(e)))
        threading.Thread(target=worker, daemon=True).start()

    def _build_work(self):
        f = ttk.Frame(self.container, padding=(28, 14, 28, 16))
        top = ttk.Frame(f)
        top.pack(fill='x')
        self.back_btn = MotionButton(top, text='←  Все задачи', kind='back', width=150, height=36, bg=ui.PAPER,
                                     command=self.show_home)
        self.back_btn.pack(anchor='w')
        self.eyebrow = ttk.Label(f, text='', style='Eyebrow.TLabel')
        self.eyebrow.pack(anchor='w', pady=(8, 0))
        self.heading = ttk.Label(f, text='', style='H2.TLabel')
        self.heading.pack(anchor='w', pady=(0, 12))
        self.body = ttk.Frame(f, height=1)
        self.body.pack(fill='x')
        self.body.columnconfigure(0, weight=1)
        self.body.grid_propagate(False)     # высота — по текущему экрану (см. show)
        bar = ttk.Frame(f)
        bar.pack(fill='x', pady=(14, 10))
        self.btn = MotionButton(bar, text='Запустить', kind='accent', width=210, height=50, bg=ui.PAPER,
                                command=self.start)
        self.btn.pack(side='left')
        self.open_btn = MotionButton(bar, text='Открыть результат', width=210, height=50, bg=ui.PAPER,
                                     command=self.open_out, state='disabled')
        self.open_btn.pack(side='left', padx=10)
        self.status = ttk.Label(bar, text='', style='Status.TLabel')
        self.status.pack(side='right')
        self.pb = ttk.Progressbar(f, mode='determinate', maximum=100)
        self.pb.pack(fill='x')
        lc = ttk.Frame(f, style='FieldP.TFrame', padding=(18, 12))
        lc.pack(fill='both', expand=True, pady=(12, 0))
        self.log = tk.Text(lc, height=8, wrap='word', state='disabled', bg=ui.FIELD, fg=ui.INK_SOFT,
                           font=ui.F['mono'], relief='flat', bd=0, padx=4, pady=4, highlightthickness=0)
        self.log.pack(fill='both', expand=True)
        self.built = {}
        return f

    def _prebuild(self, keys=None):
        """Строит экраны задач в фоне по одному (не показывая), чтобы переход на них был мгновенным."""
        keys = list(self.screens) if keys is None else keys
        while keys and keys[0] in self.built:
            keys.pop(0)
        if not keys:
            return
        self._add_screen(keys[0])
        self.after(50, self._prebuild, keys[1:])

    def _add_screen(self, key):
        scr = self.built[key] = self.screens[key](self.body)
        scr.grid(row=0, column=0, sticky='new')
        scr.bind('<Configure>', lambda e: self.after_idle(self._fit_body), add='+')
        if self.current is not None:
            self.current.tkraise()
        return scr

    def _fit_body(self):
        if self.current is not None:
            h = max(1, self.current.winfo_reqheight())
            if int(self.body.cget('height')) != h:
                self.body.configure(height=h)

    def show_home(self):
        if self.worker and self.worker.is_alive():
            return
        self.home.tkraise()

    def show(self, key):
        if key not in self.built:
            self._add_screen(key)
        self.current = self.built[key]
        self.current.tkraise()
        self._fit_body()
        self.heading.configure(text=self.current.heading)
        self.eyebrow.configure(text=self.current.eyebrow)
        self.btn.configure(text=self.current.action)
        self.open_btn.configure(state='disabled')
        self.status.configure(text='')
        self.pb['value'] = 0
        self._clear_log()
        self.work_frame.tkraise()

    # ---- запуск
    def open_out(self):
        open_path(self.last_out)

    def start(self):
        if self.worker and self.worker.is_alive():
            return
        work = self.current.job()
        if not work:
            return
        self.btn.configure(state='disabled')
        self.back_btn.configure(state='disabled')
        self.open_btn.configure(state='disabled')
        self.pb['value'] = 0
        self.status.configure(text='Работаю…', foreground=ui.INK_SOFT)
        self._clear_log()
        self.worker = threading.Thread(target=self._work, args=(work,), daemon=True)
        self.worker.start()

    def _work(self, work):
        try:
            msg, out = work(lambda m: self.q.put(('log', m)), lambda v: self.q.put(('prog', v)))
            self.q.put(('done', (msg, out)))
        except (core.PriceError, invoice_reader.InvoiceError) as e:
            self.q.put(('log', f'\nОшибка: {e}'))
            self.q.put(('error', str(e)))
        except Exception as e:
            self.q.put(('log', traceback.format_exc()))
            self.q.put(('error', str(e)))

    def poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == 'log':
                    self._append(val)
                elif kind == 'prog':
                    self.pb['value'] = val * 100
                elif kind == 'done':
                    msg, self.last_out = val
                    self.pb['value'] = 100
                    self.status.configure(text='✓ Готово', foreground=ui.OK)
                    self.btn.configure(state='normal')
                    self.back_btn.configure(state='normal')
                    self.open_btn.configure(state='normal')
                    messagebox.showinfo(APP_TITLE, msg)
                elif kind == 'upd':
                    self._on_update(*val)
                elif kind == 'upd_prog':
                    self.upd_label.configure(text=f'Скачиваю обновление… {int(val * 100)}%')
                elif kind == 'upd_ready':
                    self.upd_label.configure(text='Устанавливаю…')
                    try:
                        updater.run_installer(val, self._upd_version)
                    except Exception as e:
                        self.upd_btn.configure(state='normal')
                        self.upd_label.configure(text='')
                        messagebox.showerror(APP_TITLE, f'Не удалось запустить установщик: {e}\n\n'
                                                        f'Файл установщика: {val}\nЕго можно запустить вручную.')
                    else:
                        # выходим совсем, чтобы освободить Inventa.exe для замены
                        self.after(300, lambda: (self.destroy(), os._exit(0)))
                elif kind == 'upd_fail':
                    self.upd_btn.configure(state='normal')
                    self.upd_label.configure(text='')
                    if messagebox.askyesno(APP_TITLE, f'Не удалось скачать обновление: {val}\n\n'
                                                      f'Открыть страницу загрузки, чтобы скачать установщик вручную?'):
                        import webbrowser
                        webbrowser.open(f'https://github.com/{updater.REPO}/releases/latest')
                elif kind == 'error':
                    self.status.configure(text='Ошибка', foreground=ui.BAD)
                    self.btn.configure(state='normal')
                    self.back_btn.configure(state='normal')
                    messagebox.showerror(APP_TITLE, f'Ошибка: {val}')
        except queue.Empty:
            pass
        self.after(100, self.poll)

    def _append(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text + '\n')
        self.log.see('end')
        self.log.configure(state='disabled')

    def _clear_log(self):
        self.log.configure(state='normal')
        self.log.delete('1.0', 'end')
        self.log.configure(state='disabled')


def selftest(path):
    """Проверка собранной программы в CI (INVENTA_SELFTEST=файл): каталог читается в нескольких
    процессах и из кеша, результат пишется в файл. В exe дочерние процессы работают только при
    freeze_support, поэтому это нужно проверять именно на собранной программе."""
    import tempfile
    import time
    import pymupdf
    import index_cache
    tmp = tempfile.mkdtemp()
    doc = pymupdf.open()
    for i in range(90):
        page = doc.new_page()
        pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
        pix.clear_with(200)
        page.insert_image(pymupdf.Rect(100, 100, 200, 200), pixmap=pix)
        page.insert_text((110, 220), f'1SI{i:02d}/00000/630')
    doc.save(os.path.join(tmp, 'test.pdf'))
    lines = []
    for run in ('cold', 'warm'):
        t = time.perf_counter()
        index, n = core.build_index(tmp, log=lines.append)
        lines.append(f'{run}: codes {len(index)}, {time.perf_counter() - t:.2f} s, workers {index_cache._workers()}')
    try:        # проверка обновлений из собранной программы (сертификаты через хранилище Windows)
        rel = updater.latest()
        lines.append(f'update check ok: latest {rel["version"]}, ssl {type(updater.ssl_context()).__module__}')
    except Exception as e:
        lines.append(f'update check FAILED: {e}')
    with open(path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines) + '\n')


if __name__ == '__main__':
    import multiprocessing
    multiprocessing.freeze_support()          # дочерние процессы для чтения каталогов в exe
    if os.environ.get('INVENTA_SELFTEST'):
        selftest(os.environ['INVENTA_SELFTEST'])
        sys.exit(0)
    app = App()
    if os.environ.get('INVENTA_EXIT_AFTER_START'):      # замер времени запуска в CI
        app.after(10, app.destroy)
    app.mainloop()

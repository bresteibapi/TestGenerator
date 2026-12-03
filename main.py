import os
import json
import webbrowser
import sys
import random
import tempfile
import shutil
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from html import escape
from collections import defaultdict
from openpyxl import load_workbook, Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, PageBreak,
                                KeepTogether, Table, TableStyle)

INPUT_FONT = ('Segoe UI', 11)
APP_DIR = Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent
HEADERS = ['Класс', 'Тема', 'Вопрос', 'Правильный ответ', 'Неверный 1', 'Неверный 2', 'Неверный 3']
LETTERS = 'АБВГДЕЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ'


SETTINGS_FILE = Path(os.environ.get('LOCALAPPDATA') or Path.home() / '.config') / 'TestGenerator' / 'settings.json'


def read_database_path():
    default = APP_DIR / 'База вопросов.xlsx'
    try:
        settings = json.loads(SETTINGS_FILE.read_text(encoding='utf-8-sig'))
        value = settings.get('database_path')
        if isinstance(value, str) and value:
            saved = Path(value).expanduser()
            if saved.is_file():
                return saved.resolve()
    except (OSError, ValueError, AttributeError):
        pass
    return default


def ensure_default_database():
    """Создаёт пустой шаблон, не перезаписывая существующую базу."""
    path = APP_DIR / 'База вопросов.xlsx'
    if path.is_file():
        return path, False
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = 'Вопросы'
        ws.append(HEADERS)
        ws.freeze_panes = 'A2'
        for col, width in zip('ABCDEFG', (10, 30, 65, 35, 35, 35, 35)):
            ws.column_dimensions[col].width = width
        # Режим xb исключает случайную перезапись существующего файла.
        try:
            with path.open('xb') as f:
                try:
                    wb.save(f)
                except Exception:
                    f.close()
                    path.unlink(missing_ok=True)
                    raise
        except FileExistsError:
            if not path.is_file():
                raise
            return path, False
    finally:
        wb.close()
    return path, True


def save_database_path(path):
    SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
    settings = {'database_path': str(path.resolve())}
    # Уникальный временный файл и атомарная замена настроек.
    temp = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8',
                dir=SETTINGS_FILE.parent, delete=False, suffix='.tmp') as f:
            temp = Path(f.name)
            json.dump(settings, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        temp.replace(SETTINGS_FILE)
        actual = json.loads(SETTINGS_FILE.read_text(encoding='utf-8'))
        if actual.get('database_path') != settings['database_path']:
            raise OSError('Проверка сохранённого пути не пройдена.')
    finally:
        if temp is not None:
            temp.unlink(missing_ok=True)


def open_in_browser(path):
    uri = path.resolve().as_uri()
    if sys.platform == 'win32':
        # Для file:// не используем os.startfile: он может открыть PDF-просмотрщик.
        import winreg
        import ctypes
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                r'Software\Microsoft\Windows\Shell\Associations\UrlAssociations\https\UserChoice') as key:
            progid = winreg.QueryValueEx(key, 'ProgId')[0]
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r'\shell\open\command') as key:
            command = winreg.QueryValueEx(key, None)[0]
        command = os.path.expandvars(command)
        argc = ctypes.c_int()
        parse = ctypes.windll.shell32.CommandLineToArgvW
        parse.argtypes = [ctypes.c_wchar_p, ctypes.POINTER(ctypes.c_int)]
        parse.restype = ctypes.POINTER(ctypes.c_wchar_p)
        argv = parse(command, ctypes.byref(argc))
        if not argv:
            raise RuntimeError('Не удалось определить команду браузера.')
        try:
            args = [argv[i] for i in range(argc.value)]
        finally:
            free = ctypes.windll.kernel32.LocalFree
            free.argtypes = [ctypes.c_void_p]
            free.restype = ctypes.c_void_p
            free(argv)
        replaced = False
        for i, arg in enumerate(args):
            if arg in ('%1', '%L', '%l', '%*'):
                args[i] = uri
                replaced = True
        if not replaced:
            args.append(uri)
        subprocess.Popen(args)
        return True
    return webbrowser.open(uri, new=2)


def load_questions(path):
    """Первая вкладка Excel; одна строка — один вопрос."""
    wb = load_workbook(path, read_only=True, data_only=True)
    data = defaultdict(lambda: defaultdict(list))
    seen = set()
    errors = []
    try:
        rows = wb.worksheets[0].iter_rows(min_col=1, values_only=True)
        header = next(rows, ())
        if [str(x or '').strip().casefold() for x in header[:5]] != [x.casefold() for x in HEADERS[:5]]:
            raise ValueError('Первая строка должна содержать: ' + ', '.join(HEADERS[:5]))
        for n, row in enumerate(rows, 2):
            if all(x is None or str(x).strip() == '' for x in row):
                continue
            values = [str(x).strip() if x is not None else '' for x in row]
            grade, topic, question, correct, *wrong = values + [''] * max(0, 5 - len(values))
            # Все непустые ячейки после правильного ответа — неверные ответы.
            # Дополнительные заголовки не обязательны, пропуски допускаются.
            wrong = [x for x in wrong if x]
            if not all((grade, topic, question, correct)) or len(wrong) < 1 or grade not in [str(i) for i in range(1, 12)]:
                errors.append(f'Строка {n}: заполните класс (1–11), тему, вопрос, правильный и минимум 1 неверный ответ.')
                continue
            if 1 + len(wrong) > len(LETTERS):
                errors.append(f'Строка {n}: максимум {len(LETTERS)} вариантов ответа.')
                continue
            if len({x.casefold() for x in [correct, *wrong]}) != 1 + len(wrong):
                errors.append(f'Строка {n}: ответы повторяются.')
                continue
            key = (grade, question.casefold())
            if key in seen:
                errors.append(f'Строка {n}: вопрос повторяется в этом классе.')
                continue
            seen.add(key)
            data[grade][topic].append((question, correct, wrong))
    finally:
        wb.close()
    if errors:
        raise ValueError('\n'.join(errors[:15]) + (f'\nВсего ошибок: {len(errors)}' if len(errors) > 15 else ''))
    return data


def register_fonts():
    """Используем системный шрифт с кириллицей, без отдельного файла шрифта."""
    win = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'
    pairs = [(win/'arial.ttf', win/'arialbd.ttf'),
             (Path('/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'), Path('/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf')),
             (Path('/System/Library/Fonts/Supplemental/Arial.ttf'), Path('/System/Library/Fonts/Supplemental/Arial Bold.ttf'))]
    for normal, bold in pairs:
        if normal.is_file() and bold.is_file():
            pdfmetrics.registerFont(TTFont('TestRegular', str(normal)))
            pdfmetrics.registerFont(TTFont('TestBold', str(bold)))
            return
    raise RuntimeError('Не найден шрифт Arial или DejaVu Sans для PDF.')


def build_variants(pool, count, variants):
    result = []
    for code in random.sample(range(1000, 10000), variants):
        questions = []
        for question, correct, wrong in random.sample(pool, count):
            options = [(correct, True)] + [(x, False) for x in wrong]
            random.shuffle(options)
            key = next(LETTERS[i] for i, (_, flag) in enumerate(options) if flag)
            questions.append((question, [x for x, _ in options], key))
        result.append((code, questions))
    return result


def create_pdf(path, grade, topic, variants, include_keys=True):
    """Компактный A4: каждый вариант начинается с нового листа."""
    from reportlab.pdfgen import canvas
    register_fonts()
    W, H = A4
    margin = 36
    width = W - 2 * margin
    top = H - 62
    bottom = 40
    normal = ParagraphStyle('normal', fontName='TestRegular', fontSize=10.5, leading=13)
    bold = ParagraphStyle('bold', parent=normal, fontName='TestBold')
    c = canvas.Canvas(str(path), pagesize=A4)
    c.setTitle('Тест')

    def paragraph(text, style, w):
        p = Paragraph(escape(str(text)).replace('\n', '<br/>'), style)
        _, h = p.wrap(w, H)
        return p, h

    def option_rows(options):
        rows, row, x, height = [], [], 0, 0
        for i, text in enumerate(options):
            label = f'{LETTERS[i]}) {text}'
            w = min(width, max(pdfmetrics.stringWidth(s, 'TestRegular', 10.5)
                               for s in label.split('\n')) + 1)
            if row and x + w > width:
                rows.append((row, height))
                row, x, height = [], 0, 0
            p, h = paragraph(label, normal, w)
            row.append((x, p, w))
            height = max(height, h)
            x += w + 16
        if row:
            rows.append((row, height))
        return rows

    student_pages = 0
    # Сначала раскладываем строки по страницам, затем рисуем их с локальной нумерацией.
    for code, questions in variants:
        pages = [[]]
        y = top
        def add_row(row, h):
            nonlocal y
            if y - h < bottom:
                pages.append([])
                y = top
            pages[-1].append((y, row, h))
            y -= h

        def add_paragraph(p, h):
            # Даже исключительно длинный текст можно разбить на несколько страниц.
            if h <= top - bottom:
                add_row([(0, p, width)], h)
                return
            pending = [p]
            while pending:
                part = pending.pop(0)
                _, ph = part.wrap(width, H)
                if ph <= top - bottom:
                    add_row([(0, part, width)], ph)
                else:
                    pieces = part.split(width, top - bottom)
                    if len(pieces) < 2:
                        raise ValueError('Не удалось разместить слишком длинный текст.')
                    pending = pieces + pending

        for n, (question, options, key) in enumerate(questions, 1):
            q, qh = paragraph(f'{n}. {question}', bold, width)
            rows = option_rows(options)
            block_h = qh + 2 + sum(h for _, h in rows) + 5
            if block_h <= top-bottom and y-block_h < bottom:
                pages.append([])
                y = top
            elif qh + 2 + rows[0][1] <= top-bottom and y-qh-2-rows[0][1] < bottom:
                pages.append([])
                y = top
            add_paragraph(q, qh)
            y -= 2
            for row, h in rows:
                if h > top-bottom:
                    add_paragraph(row[0][1], h)
                else:
                    add_row(row, h)
            y -= 5
        student_pages += len(pages)
        for page_no, page in enumerate(pages, 1):
            c.setFont('TestBold', 10.5)
            c.drawString(margin, H-37, f'Вариант № {code}')
            c.setFont('TestRegular', 10.5)
            c.drawString(margin+132, H-37, 'ФИО:')
            c.line(margin+164, H-39, W-margin-92, H-39)
            c.drawString(W-margin-85, H-37, 'Класс:')
            c.line(W-margin-46, H-39, W-margin, H-39)
            c.setLineWidth(0.5)
            c.line(margin, H-47, W-margin, H-47)
            for yy, row, h in page:
                for x, p, w in row:
                    _, ph = p.wrap(w, H)
                    p.drawOn(c, margin+x, yy-ph)
            if len(pages) > 1:
                c.setFont('TestRegular', 9)
                c.drawCentredString(W/2, 22, f'{page_no} из {len(pages)}')
            c.showPage()

    if not include_keys:
        c.save()
        return student_pages, student_pages

    def keys_header():
        c.setFont('TestBold', 15)
        c.drawString(margin, H-38, 'Ответы для преподавателя')
        p, h = paragraph(f'{grade} класс • {topic}', normal, width)
        p.drawOn(c, margin, H-48-h)
        return H-60-h

    key_pages = 1
    y = keys_header()
    for code, questions in variants:
        prefix = f'Вариант № {code}:'
        tokens = [f'{i} — {q[2]}' for i, q in enumerate(questions, 1)]
        prefix_w = pdfmetrics.stringWidth(prefix, 'TestBold', 10.5) + 12
        x = prefix_w
        if y < bottom:
            c.showPage(); key_pages += 1; y = keys_header()
        c.setFont('TestBold', 10.5)
        c.drawString(margin, y, prefix)
        for token in tokens:
            tw = pdfmetrics.stringWidth(token, 'TestRegular', 10.5)
            if x + tw > width:
                y -= 15
                x = prefix_w
                if y < bottom:
                    c.showPage(); key_pages += 1; y = keys_header()
                    c.setFont('TestBold', 10.5)
                    c.drawString(margin, y, prefix)
            c.setFont('TestRegular', 10.5)
            c.drawString(margin+x, y, token)
            x += tw + 12
        y -= 22
    c.save()
    return student_pages, student_pages + key_pages


class App:
    def __init__(self, root):
        self.root = root
        self.data = {}
        self.path = read_database_path()
        root.title('Генератор тестов')
        root.geometry('500x290')
        root.minsize(420, 270)
        root.option_add('*TCombobox*Listbox.font', INPUT_FONT)
        self.grade = tk.StringVar()
        self.topic = tk.StringVar()
        self.count = tk.StringVar(value='10')
        self.variants = tk.StringVar(value='3')
        self.available = tk.StringVar(value='Доступно вопросов: 0')
        self.status = tk.StringVar(value='База вопросов не подключена')
        menu = tk.Menu(root)
        file_menu = tk.Menu(menu, tearoff=0)
        file_menu.add_command(label='Выход', command=root.destroy)
        menu.add_cascade(label='Файл', menu=file_menu)
        db = tk.Menu(menu, tearoff=0)
        db.add_command(label='Открыть базу в Excel', command=self.open_database)
        db.add_command(label='Выбрать файл базы', command=self.choose_database)
        db.add_separator()
        db.add_command(label='Обновить данные', command=self.reload)
        db.add_command(label='Проверить базу на ошибки', command=lambda: self.reload(True))
        menu.add_cascade(label='База вопросов', menu=db)
        root.config(menu=menu)
        main = ttk.Frame(root, padding=15)
        main.pack(fill='both', expand=True)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(3, weight=1)
        ttk.Label(main, text='Класс:').grid(row=0,column=0,sticky='w')
        ttk.Label(main, text='Тема:').grid(row=0,column=1,sticky='w')
        self.grade_box = ttk.Combobox(main, textvariable=self.grade, state='readonly', width=3, font=INPUT_FONT)
        self.grade_box.grid(row=1,column=0,sticky='nw',padx=(0,15))
        self.grade_box.bind('<<ComboboxSelected>>', self.update_topics)
        self.topic_box = ttk.Combobox(main, textvariable=self.topic, state='readonly', font=INPUT_FONT)
        self.topic_box.grid(row=1,column=1,sticky='ew')
        self.topic_box.bind('<<ComboboxSelected>>', self.update_count)
        ttk.Label(main,textvariable=self.available,foreground='gray').grid(row=2,column=1,sticky='w',pady=(5,0))
        counts = ttk.Frame(main)
        counts.grid(row=3,column=0,columnspan=2,sticky='new',pady=(15,0))
        counts.columnconfigure((0,1), weight=1)
        ttk.Label(counts,text='Количество вопросов:').grid(row=0,column=0,sticky='w')
        ttk.Label(counts,text='Количество вариантов:').grid(row=0,column=1,sticky='w')
        self.count_box = ttk.Spinbox(counts,textvariable=self.count,from_=1,to=100,width=4,font=INPUT_FONT)
        self.count_box.grid(row=1,column=0,sticky='w',pady=(5,0))
        ttk.Spinbox(counts,textvariable=self.variants,from_=1,to=100,width=4,font=INPUT_FONT).grid(row=1,column=1,sticky='w',pady=(5,0))
        buttons = ttk.Frame(main)
        buttons.grid(row=4,column=0,columnspan=2,sticky='ew',pady=(15,0))
        buttons.columnconfigure((0,1),weight=1)
        ttk.Button(buttons,text='По всем темам класса',command=lambda:self.generate(True)).grid(row=0,column=0,sticky='ew',padx=(0,5),ipady=5)
        ttk.Button(buttons,text='По конкретной теме',command=lambda:self.generate(False)).grid(row=0,column=1,sticky='ew',padx=(5,0),ipady=5)
        ttk.Separator(root).pack(fill='x')
        ttk.Label(root,textvariable=self.status,foreground='gray',padding=(10,5)).pack(fill='x')
        self.reload(notify=False)

    def choose_database(self):
        path = filedialog.askopenfilename(parent=self.root, title='Выберите базу вопросов',
            initialdir=str(self.path.parent if self.path.parent.is_dir() else APP_DIR),
            filetypes=[('Excel', '*.xlsx')])
        if not path:
            return False
        candidate = Path(path).resolve()
        try:
            data = load_questions(candidate)
        except Exception as e:
            messagebox.showerror('Ошибка базы', str(e), parent=self.root)
            return False
        self.path = candidate
        self.apply_data(data)
        self.persist_path()
        return True

    def persist_path(self):
        try:
            save_database_path(self.path)
        except (OSError, ValueError, AttributeError) as e:
            messagebox.showwarning('Настройки', f'База загружена, но путь не удалось сохранить:\n{SETTINGS_FILE}\n\n{e}', parent=self.root)
            return False
        return True

    def apply_data(self, data):
        self.data = data
        classes = sorted(data, key=int)
        self.grade_box['values'] = classes
        if self.grade.get() not in classes:
            self.grade.set(classes[0] if classes else '')
        self.update_topics()
        total = sum(len(qs) for topics in data.values() for qs in topics.values())
        self.status.set(f'{self.path.name} · {total} вопросов' if total else f'{self.path.name} · база пуста, добавьте вопросы в Excel')
        return total

    def recover_database(self):
        if self.path.is_file():
            return True
        try:
            self.path, created = ensure_default_database()
        except Exception as e:
            self.apply_data({})
            self.status.set('Не удалось создать базу')
            messagebox.showerror('Ошибка создания базы',
                f'Не удалось создать файл рядом с программой:\n{APP_DIR}\n\n{e}', parent=self.root)
            return False
        self.apply_data({})
        if created:
            messagebox.showinfo('База вопросов',
                f'Создана пустая база:\n{self.path}\n\nДобавьте вопросы через Excel и нажмите «Обновить данные».', parent=self.root)
        return True

    def reload(self, show=False, notify=True):
        if not self.recover_database():
            return False
        try:
            data = load_questions(self.path)
        except Exception as e:
            self.status.set('Ошибка базы · используются прежние данные' if self.data else 'Ошибка базы · вопросы не загружены')
            messagebox.showerror('Ошибка базы', str(e), parent=self.root)
            return False
        total = self.apply_data(data)
        self.persist_path()
        if notify:
            messagebox.showinfo('Проверка базы' if show else 'Обновление базы',
            (f'Ошибок структуры не найдено.\nФайл: {self.path.name}\nВопросов: {total}' if show else f'Данные обновлены.\nВопросов: {total}') + ('\nДобавьте вопросы в Excel.' if not total else ''), parent=self.root)
        return True

    def open_database(self):
        if not self.path.is_file() and not self.reload(notify=False):
            return
        try:
            if sys.platform == 'win32':
                os.startfile(str(self.path))
            else:
                subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open', str(self.path)])
        except OSError as e:
            messagebox.showerror('Ошибка открытия базы', str(e), parent=self.root)

    def update_topics(self, event=None):
        topics = self.data.get(self.grade.get(), {})
        self.topic_box['values'] = list(topics)
        if self.topic.get() not in topics:
            self.topic.set(next(iter(topics), ''))
        maximum = sum(map(len, topics.values()))
        self.count_box.configure(to=max(1,maximum))
        try:
            count = int(self.count.get())
        except ValueError:
            count = 10
        self.count.set(str(max(1,min(count,maximum))))
        self.update_count()

    def update_count(self, event=None):
        self.available.set(f'Доступно вопросов: {len(self.data.get(self.grade.get(),{}).get(self.topic.get(),[]))}')

    def generate(self, all_topics):
        if not self.path.is_file():
            self.reload(notify=False)
            return
        topics = self.data.get(self.grade.get(), {})
        pool = [q for qs in topics.values() for q in qs] if all_topics else topics.get(self.topic.get(), [])
        if not pool:
            messagebox.showwarning('База вопросов', 'Сначала загрузите базу с вопросами.')
            return
        try:
            count, variants = int(self.count.get()), int(self.variants.get())
            if not 1 <= count <= len(pool) or not 1 <= variants <= 100:
                raise ValueError
        except ValueError:
            messagebox.showwarning('Ошибка',f'Количество вопросов: от 1 до {len(pool)}.\nКоличество вариантов: от 1 до 100.')
            return
        folder = None
        try:
            result = build_variants(pool, count, variants)
            grade = self.grade.get()
            topic = 'Все темы' if all_topics else self.topic.get()
            # Не удаляем сразу: внешний просмотрщик может читать PDF позже.
            folder = Path(tempfile.mkdtemp(prefix='test_generator_'))
            full_pdf = folder / 'Тест.pdf'
            student_pdf = folder / 'Тест для учеников.pdf'
            student_pages, total_pages = create_pdf(full_pdf, grade, topic, result)
            create_pdf(student_pdf, grade, topic, result, include_keys=False)
        except Exception as e:
            if folder is not None:
                shutil.rmtree(folder, ignore_errors=True)
            messagebox.showerror('Ошибка генерации', str(e))
            return
        self.status.set(f'Тест сформирован · {variants} вариантов')
        self.show_result(full_pdf, student_pdf, count, variants, student_pages, total_pages)

    def show_result(self, full_pdf, student_pdf, count, variants, student_pages, total_pages):
        window = tk.Toplevel(self.root)
        window.title('Тест сформирован')
        window.transient(self.root)
        window.resizable(False, False)
        frame = ttk.Frame(window, padding=18)
        frame.pack(fill='both', expand=True)
        ttk.Label(frame, text='Тест успешно сформирован', font=('Segoe UI', 13, 'bold')).pack(anchor='w')
        ttk.Label(frame, text=f'Количество вариантов: {variants}\nВопросов в варианте: {count}\nВсего страниц: {total_pages} (для учеников: {student_pages})', justify='left').pack(anchor='w', pady=(8, 10))
        ttk.Separator(frame).pack(fill='x', pady=(0, 10))
        only_students = tk.BooleanVar(window, value=False)
        ttk.Checkbutton(frame, text='Без ответов преподавателя', variable=only_students).pack(anchor='w', pady=(0, 10))

        def selected_pdf():
            return student_pdf if only_students.get() else full_pdf

        def open_pdf(printing=False):
            try:
                path = selected_pdf().resolve()
                if not open_in_browser(path):
                    raise RuntimeError('Не удалось открыть браузер. Проверьте браузер по умолчанию.')
                hint.set('В браузере нажмите значок принтера или Ctrl+P.' if printing else 'PDF открыт в браузере.')
            except (OSError, RuntimeError) as e:
                messagebox.showerror('Ошибка открытия PDF', str(e), parent=window)

        def save_pdf():
            path = filedialog.asksaveasfilename(parent=window, defaultextension='.pdf',
                filetypes=[('PDF', '*.pdf')], initialfile=selected_pdf().name)
            if not path:
                return
            try:
                shutil.copyfile(selected_pdf(), path)
                hint.set('PDF сохранён.')
            except OSError as e:
                messagebox.showerror('Ошибка сохранения', str(e), parent=window)

        ttk.Button(frame, text='Печать в браузере', command=lambda: open_pdf(True)).pack(fill='x', pady=3, ipady=4)
        ttk.Button(frame, text='Предварительный просмотр', command=open_pdf).pack(fill='x', pady=3, ipady=4)
        ttk.Button(frame, text='Сохранить PDF', command=save_pdf).pack(fill='x', pady=3, ipady=4)
        hint = tk.StringVar(window, value='PDF создаётся во временной папке.')
        ttk.Label(frame, textvariable=hint, foreground='gray', wraplength=340).pack(anchor='w', pady=(8, 0))
        ttk.Button(frame, text='Закрыть', command=window.destroy).pack(anchor='e', pady=(10, 0))
        window.grab_set()
        window.focus_set()


if __name__ == '__main__':
    root = tk.Tk()
    app = App(root)
    root.mainloop()

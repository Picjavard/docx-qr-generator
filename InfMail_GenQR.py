import os
import json
import re
import sys # НОВОЕ: для открытия папки
from urllib.parse import urlparse, urlunparse
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import qrcode
from tempfile import NamedTemporaryFile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# === ПОДКЛЮЧЕНИЕ DRAG & DROP ===
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except ImportError:
    print("Библиотека tkinterdnd2 не установлена. Зона перетаскивания будет отключена.")
    class TkinterDnD:
        Tk = tk.Tk
    DND_FILES = "DND_FILES"
    HAS_DND = False

# === НАСТРОЙКИ ===
CONFIG_FILE = "app_config.json"

# === КЛАСС ПРИЛОЖЕНИЯ ===
class QRGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор QR для ссылок в документе")
        # НОВОЕ:
        self.root.geometry("450x300")

        # === Переменные (объявляем ДО load_config) ===
        self.input_file_path = tk.StringVar()
        self.output_dir_path = tk.StringVar()
        self.use_custom_output_dir = tk.BooleanVar(value=False) # По умолчанию False

        # Загружаем конфиг (теперь self.use_custom_output_dir существует)
        self.config = self.load_config()

        # === Интерфейс ===
        self.create_widgets()

        # Применяем сохранённые настройки - теперь не здесь, а в create_widgets

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                config = json.load(f)
                # Больше не устанавливаем переменную здесь
                return config
        # Возвращаем значения по умолчанию
        return {"blacklist": "", "output_dir": "", "use_custom_output_dir": False}

    def save_config(self):
        blacklist = self.blacklist_text.get("1.0", tk.END).strip()
        output_dir = self.output_dir_path.get().strip()
        use_custom = self.use_custom_output_dir.get()
        config = {
            "blacklist": blacklist,
            "output_dir": output_dir,
            "use_custom_output_dir": use_custom
        }
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)

    def create_widgets(self):
        # === Основные фреймы ===
        top_frame = ttk.Frame(self.root)
        top_frame.pack(fill=tk.X, padx=5, pady=2)

        # Кнопки внизу
        button_frame = ttk.Frame(self.root)
        button_frame.pack(fill=tk.X, padx=5, pady=5)

        # === Ввод исходного файла ===
        ttk.Label(top_frame, text="Файл:").grid(row=0, column=0, sticky=tk.W, padx=(0, 2))
        ttk.Entry(top_frame, textvariable=self.input_file_path, width=30).grid(row=0, column=1, padx=2, sticky=tk.EW)
        ttk.Button(top_frame, text="Обзор", command=self.browse_input_file).grid(row=0, column=2, padx=(2, 0))

        # === ЗОНА ПЕРЕТАСКИВАНИЯ (только если tkinterdnd2 установлен) ===
        # Повышаем высоту
        if HAS_DND:
            # Помещаем в отдельный фрейм для лучшего контроля
            dnd_frame = ttk.Frame(self.root)
            dnd_frame.pack(fill=tk.X, padx=5, pady=2)
            drop_zone = tk.Label(dnd_frame, text="Перетащите .docx сюда", bg="lightgray", relief="sunken", height=3) # Высота 3
            drop_zone.pack(fill=tk.BOTH, expand=True) # Заполняет весь фрейм
            drop_zone.drop_target_register(DND_FILES)
            drop_zone.dnd_bind('<<Drop>>', self.on_drop)
        else:
            # Если DnD отключен, просто отображаем метку
            drop_zone_label = tk.Label(top_frame, text="(DnD откл.)", bg="lightgray", relief="sunken", height=1)
            drop_zone_label.grid(row=1, column=0, columnspan=3, sticky=tk.EW, padx=5, pady=2)

        # === Галочка и путь сохранения ===
        output_frame = ttk.Frame(self.root)
        output_frame.pack(fill=tk.X, padx=5, pady=2)

        ttk.Checkbutton(
            output_frame,
            text="Отд. папка",
            variable=self.use_custom_output_dir,
            command=self.on_output_dir_checkbox_change
        ).pack(side=tk.LEFT)

        # Поле и кнопка выбора папки
        self.output_dir_entry = ttk.Entry(output_frame, textvariable=self.output_dir_path, width=30)
        self.output_dir_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)
        self.output_dir_button = ttk.Button(output_frame, text="Папка", command=self.browse_output_dir)
        self.output_dir_button.pack(side=tk.LEFT, padx=(2, 0))

        # Инициализируем состояние виджетов
        self.on_output_dir_checkbox_change()

        # === Чёрный список ===
        blacklist_frame = ttk.LabelFrame(self.root, text="Чёрный список URL", height=60)
        blacklist_frame.pack(fill=tk.X, padx=5, pady=2)
        blacklist_frame.pack_propagate(False)

        # Многострочное поле для чёрного списка
        self.blacklist_text = scrolledtext.ScrolledText(blacklist_frame, height=3)
        self.blacklist_text.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)

        # === Область с прокруткой для ссылок (увеличиваем высоту) ===
        links_frame = ttk.LabelFrame(self.root, text="Найденные ссылки", height=100) # Увеличили высоту
        links_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        links_frame.pack_propagate(False) # Не меняем размер по содержимому

        self.links_display = scrolledtext.ScrolledText(links_frame, state=tk.DISABLED, height=6) # Увеличили высоту
        self.links_display.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)

        # === Кнопки внизу ===
        self.process_button = ttk.Button(button_frame, text="Обработать", command=self.process_document)
        self.process_button.pack(side=tk.LEFT, padx=2)

        self.open_folder_button = ttk.Button(button_frame, text="Открыть папку", command=self.open_output_folder, state=tk.DISABLED)
        self.open_folder_button.pack(side=tk.LEFT, padx=2)

        # === Растягивание ===
        top_frame.columnconfigure(1, weight=1)
        output_frame.columnconfigure(1, weight=1)
        self.root.columnconfigure(0, weight=1)
        # dnd_frame (если есть) не растягивается
        # blacklist_frame не растягивается
        self.root.rowconfigure(4, weight=1) # links_frame

        # === ПРИМЕНЕНИЕ СОХРАНЁННЫХ НАСТРОЕК ===
        self.blacklist_text.insert("1.0", self.config.get("blacklist", ""))
        self.output_dir_path.set(self.config.get("output_dir", ""))
        self.use_custom_output_dir.set(self.config.get("use_custom_output_dir", False))

    def on_output_dir_checkbox_change(self):
        """Обновляет состояние виджетов ввода пути сохранения в зависимости от галочки."""
        if self.use_custom_output_dir.get():
            # Галочка включена: разблокируем поле и кнопку
            self.output_dir_entry.config(state='normal')
            self.output_dir_button.config(state='normal')
        else:
            # Галочка выключена: блокируем поле и кнопку
            self.output_dir_entry.config(state='disabled')
            self.output_dir_button.config(state='disabled')

    def on_drop(self, event):
        path = self.root.tk.splitlist(event.data)[0]  # Берём первый файл
        if path.lower().endswith('.docx'):
            self.input_file_path.set(path)
            self.set_output_dir_from_input() # НОВОЕ
        else:
            messagebox.showerror("Ошибка", "Файл должен быть .docx")

    def browse_input_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите .docx файл",
            filetypes=(("Word файлы", "*.docx"), ("Все файлы", "*.*"))
        )
        if file_path:
            self.input_file_path.set(file_path)
            self.set_output_dir_from_input() # НОВОЕ

    def browse_output_dir(self):
        dir_path = filedialog.askdirectory(title="Выберите папку для сохранения")
        if dir_path:
            self.output_dir_path.set(dir_path)

    def set_output_dir_from_input(self):
        """Устанавливает путь сохранения в папку исходного файла, если галочка выключена."""
        if not self.use_custom_output_dir.get():
            input_path = self.input_file_path.get()
            if input_path:
                output_dir = os.path.dirname(input_path)
                self.output_dir_path.set(output_dir)

    def process_document(self):
        input_path = self.input_file_path.get()
        output_dir = self.output_dir_path.get()

        if not input_path or not os.path.exists(input_path):
            messagebox.showerror("Ошибка", "Пожалуйста, укажите существующий входной файл.")
            return

        if not output_dir:
            messagebox.showerror("Ошибка", "Пожалуйста, укажите папку для сохранения.")
            return

        # Обновляем чёрный список
        blacklist_text = self.blacklist_text.get("1.0", tk.END).strip()
        blacklist_urls = set(u.strip() for u in blacklist_text.splitlines() if u.strip())
        NORMALIZED_BLACKLIST = {self.normalize_url(u) for u in blacklist_urls}

        # Загружаем документ
        try:
            doc = Document(input_path)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл: {e}")
            return

        # Извлекаем ссылки
        urls_ordered = self.process_document_links(doc, NORMALIZED_BLACKLIST)

        if not urls_ordered:
            messagebox.showinfo("Информация", "Подходящих ссылок не найдено.")
            self.update_links_display([])
            doc.save(os.path.join(output_dir, os.path.basename(input_path)))
            messagebox.showinfo("Успех", "Файл сохранён без изменений.")
            # Активируем кнопку "Открыть папку"
            self.open_folder_button.config(state='normal')
            # Сохраняем конфиг
            self.save_config()
            return

        # Показываем ссылки
        self.update_links_display(urls_ordered)

        # Добавляем приложение
        self.add_appendix_with_qr(doc, urls_ordered)

        # Сохраняем
        base, ext = os.path.splitext(os.path.basename(input_path))
        output_path = os.path.join(output_dir, f"{base}_с_приложением{ext}")
        try:
            doc.save(output_path)
            messagebox.showinfo("Успех", f"Документ сохранён: {output_path}")
            # Активируем кнопку "Открыть папку"
            self.open_folder_button.config(state='normal')
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл: {e}")
            # Не активируем кнопку, если не сохранили
            self.open_folder_button.config(state='disabled')

        # Сохраняем конфиг
        self.save_config()

    def open_output_folder(self):
        """Открывает папку сохранения в проводнике."""
        output_dir = self.output_dir_path.get().strip() # Получаем значение из переменной
        # Проверяем, что путь не пустой и является директорией
        if output_dir and os.path.isdir(output_dir):
            import subprocess
            try:
                if os.name == 'nt':  # Windows
                    # Используем os.startfile, это более надёжно для Windows
                    os.startfile(output_dir)
                elif os.name == 'posix':  # macOS, Linux
                    subprocess.run(['open' if sys.platform == 'darwin' else 'xdg-open', output_dir])
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось открыть папку: {e}")
        else:
            # Показываем предупреждение, если папка не указана или не существует
            messagebox.showwarning("Предупреждение", f"Папка сохранения не указана или не существует.\nПуть: '{output_dir}'")

    def normalize_url(self, url):
        parsed = urlparse(url)
        netloc = parsed.netloc.lower()
        path = parsed.path.rstrip('/')
        return urlunparse((parsed.scheme.lower(), netloc, path, '', '', ''))

    def is_valid_url(self, text):
        try:
            result = urlparse(text)
            return all([result.scheme in ('http', 'https'), result.netloc])
        except Exception:
            return False

    def url_in_blacklist(self, url, normalized_blacklist):
        return self.normalize_url(url) in normalized_blacklist

    def process_document_links(self, doc, normalized_blacklist):
        urls_ordered = []
        url_to_number = {}

        def process_paragraph(paragraph):
            p_element = paragraph._element
            child_elements = p_element.getchildren()

            new_elements = []
            for child in child_elements:
                tag = child.tag
                if tag == qn('w:hyperlink'):
                    r_id = child.get(qn('r:id'))
                    if r_id and paragraph.part.rels:
                        url = paragraph.part.rels[r_id].target_ref
                        if not self.is_valid_url(url) or self.url_in_blacklist(url, normalized_blacklist):
                            new_elements.append(child)
                            continue

                        if url not in url_to_number:
                            urls_ordered.append(url)
                            url_to_number[url] = len(urls_ordered)

                        ref_number = url_to_number[url]

                        new_elements.append(child)
                        ref_run = OxmlElement('w:r')
                        ref_t = OxmlElement('w:t')
                        ref_t.text = f' [{ref_number}]'
                        ref_run.append(ref_t)
                        new_elements.append(ref_run)
                    else:
                        new_elements.append(child)
                elif tag == qn('w:r'):
                    text_elements = child.xpath('.//w:t/text()')
                    if text_elements:
                        full_text = "".join(text_elements)
                        url_pattern = re.compile(r'https?://[^\s<>"{}|\\^`[\]]+')
                        found_urls = url_pattern.findall(full_text)

                        if not found_urls:
                            new_elements.append(child)
                            continue

                        new_runs = []
                        last_end = 0
                        for match in url_pattern.finditer(full_text):
                            start, end = match.span()
                            url = match.group()

                            if not self.is_valid_url(url) or self.url_in_blacklist(url, normalized_blacklist):
                                continue

                            before_url = full_text[last_end:start]
                            if before_url:
                                before_run = OxmlElement('w:r')
                                before_t = OxmlElement('w:t')
                                before_t.text = before_url
                                before_run.append(before_t)
                                new_runs.append(before_run)

                            url_run = OxmlElement('w:r')
                            url_t = OxmlElement('w:t')
                            url_t.text = url
                            url_run.append(url_t)
                            new_runs.append(url_run)

                            if url not in url_to_number:
                                urls_ordered.append(url)
                                url_to_number[url] = len(urls_ordered)

                            ref_number = url_to_number[url]

                            ref_run = OxmlElement('w:r')
                            ref_t = OxmlElement('w:t')
                            ref_t.text = f' [{ref_number}]'
                            ref_run.append(ref_t)
                            new_runs.append(ref_run)

                            last_end = end

                        after_url = full_text[last_end:]
                        if after_url:
                            after_run = OxmlElement('w:r')
                            after_t = OxmlElement('w:t')
                            after_t.text = after_url
                            after_run.append(after_t)
                            new_runs.append(after_run)

                        new_elements.extend(new_runs)
                    else:
                        new_elements.append(child)
                else:
                    new_elements.append(child)

            p_element.clear()
            for el in new_elements:
                p_element.append(el)

        for para in doc.paragraphs:
            process_paragraph(para)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        process_paragraph(para)

        return urls_ordered

    def generate_qr_code(self, url, size=300):
        qr = qrcode.QRCode(
            version=1,
            error_correction=qrcode.constants.ERROR_CORRECT_L,
            box_size=10,
            border=4,
        )
        qr.add_data(url)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white")
        img = img.resize((size, size))
        return img

    def add_appendix_with_qr(self, doc, urls):
        from docx.shared import Pt
        from docx.oxml.shared import OxmlElement, qn

        doc.add_page_break()

        heading_paragraph = doc.add_paragraph()
        heading_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = heading_paragraph.add_run('Приложение 1')
        run.font.size = Pt(14)

        for i, url in enumerate(urls, start=1):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT

            p.add_run(f'{i}. ')

            hyperlink = OxmlElement('w:hyperlink')
            r_id = p.part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
            hyperlink.set(qn('r:id'), r_id)

            link_run = OxmlElement('w:r')
            link_text = OxmlElement('w:t')
            link_text.text = url
            link_run.append(link_text)

            rPr = OxmlElement('w:rPr')
            rStyle = OxmlElement('w:rStyle')
            rStyle.set(qn('w:val'), 'Hyperlink')
            rPr.append(rStyle)
            link_run.insert(0, rPr)

            hyperlink.append(link_run)
            p._element.append(hyperlink)

            qr_img = self.generate_qr_code(url)
            with NamedTemporaryFile(suffix='.png', delete=False) as tmp_file:
                qr_img.save(tmp_file.name)
                tmp_path = tmp_file.name

            paragraph = doc.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.add_run()
            run.add_picture(tmp_path, width=Inches(1.5))

            os.unlink(tmp_path)
            doc.add_paragraph()

    def update_links_display(self, urls):
        self.links_display.config(state=tk.NORMAL)
        self.links_display.delete(1.0, tk.END)
        for i, url in enumerate(urls, 1):
            self.links_display.insert(tk.END, f"[{i}] {url}\n")
        self.links_display.config(state=tk.DISABLED)

    def on_closing(self):
        self.save_config()
        self.root.destroy()

# === ОСНОВНОЙ ЗАПУСК ===
if __name__ == '__main__':
    if HAS_DND:
        # Если tkinterdnd2 установлен, создаём окно как TkinterDnD.Tk()
        root = TkinterDnD.Tk()
        app = QRGeneratorApp(root)

    else:
        # Если tkinterdnd2 не установлен, создаём обычное окно tk.Tk()
        root = tk.Tk()
        app = QRGeneratorApp(root)

    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    root.mainloop()
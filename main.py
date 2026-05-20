import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import shutil


class Appendix:
    """Класс для хранения информации о приложении"""

    def __init__(self, title, text, pages=1):
        self.title = title
        self.text = text
        self.pages = pages


class LetterGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Генератор писем с приложениями - Лабораторная №2")
        self.root.geometry("800x800")

        self.appendices = []  # Список приложений

        self.setup_ui()

    def setup_ui(self):
        # Основной контейнер
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # ===== Основные поля (как в ЛР1) =====
        row = 0

        ttk.Label(main_frame, text="Должность адресата ({TO_POSITION}):", font=('Arial', 10, 'bold')).grid(row=row,
                                                                                                           column=0,
                                                                                                           sticky=tk.W,
                                                                                                           pady=5)
        self.entry_position = ttk.Entry(main_frame, width=50)
        self.entry_position.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_position.insert(0, "Старосте")
        row += 1

        ttk.Label(main_frame, text="Организация ({TO_COMPANY}):", font=('Arial', 10, 'bold')).grid(row=row, column=0,
                                                                                                   sticky=tk.W, pady=5)
        self.entry_company = ttk.Entry(main_frame, width=50)
        self.entry_company.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_company.insert(0, 'ООО "Станкин"')
        row += 1

        ttk.Label(main_frame, text="ФИО адресата ({TO_NAME}):", font=('Arial', 10, 'bold')).grid(row=row, column=0,
                                                                                                 sticky=tk.W, pady=5)
        self.entry_name = ttk.Entry(main_frame, width=50)
        self.entry_name.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_name.insert(0, "Петрову Петру Викторовичу")
        row += 1

        ttk.Label(main_frame, text="Тема письма ({SUBJECT}):", font=('Arial', 10, 'bold')).grid(row=row, column=0,
                                                                                                sticky=tk.W, pady=5)
        self.entry_subject = ttk.Entry(main_frame, width=50)
        self.entry_subject.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_subject.insert(0, "О Лабе")
        row += 1

        ttk.Label(main_frame, text="Текст письма ({LETTER_BODY}):", font=('Arial', 10, 'bold')).grid(row=row, column=0,
                                                                                                     sticky=tk.W,
                                                                                                     pady=5)
        self.text_body = scrolledtext.ScrolledText(main_frame, height=6, width=60)
        self.text_body.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.text_body.insert("1.0", "Хочу сдать лабораторные на пятёрку")
        row += 1

        ttk.Label(main_frame, text="Должность отправителя ({ROLE}):", font=('Arial', 10, 'bold')).grid(row=row,
                                                                                                       column=0,
                                                                                                       sticky=tk.W,
                                                                                                       pady=5)
        self.entry_role = ttk.Entry(main_frame, width=50)
        self.entry_role.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_role.insert(0, "Разработчик")
        row += 1

        ttk.Label(main_frame, text="ФИО студента ({STUDENT_NAME}):", font=('Arial', 10, 'bold')).grid(row=row, column=0,
                                                                                                      sticky=tk.W,
                                                                                                      pady=5)
        self.entry_student = ttk.Entry(main_frame, width=50)
        self.entry_student.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=5)
        self.entry_student.insert(0, "Иванов Роман Валерьевич")
        row += 1

        # ===== Секция приложений =====
        ttk.Separator(main_frame, orient='horizontal').grid(row=row, column=0, columnspan=2, sticky=(tk.W, tk.E),
                                                            pady=10)
        row += 1

        ttk.Label(main_frame, text="ПРИЛОЖЕНИЯ К ПИСЬМУ", font=('Arial', 12, 'bold')).grid(row=row, column=0,
                                                                                           columnspan=2, pady=10)
        row += 1

        # Рамка для списка приложений
        self.appendices_frame = ttk.LabelFrame(main_frame, text="Список приложений", padding="5")
        self.appendices_frame.grid(row=row, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=5)

        # Таблица приложений (Treeview)
        columns = ("№", "Название", "Страниц")
        self.tree = ttk.Treeview(self.appendices_frame, columns=columns, show="headings", height=4)
        self.tree.heading("№", text="№")
        self.tree.heading("Название", text="Название приложения")
        self.tree.heading("Страниц", text="Кол-во страниц")
        self.tree.column("№", width=50)
        self.tree.column("Название", width=300)
        self.tree.column("Страниц", width=100)
        self.tree.pack(fill=tk.X, pady=5)

        # Кнопки управления приложениями
        btn_frame = ttk.Frame(self.appendices_frame)
        btn_frame.pack(fill=tk.X, pady=5)

        ttk.Button(btn_frame, text="Добавить приложение", command=self.add_appendix).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Удалить выбранное", command=self.remove_appendix).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Редактировать", command=self.edit_appendix).pack(side=tk.LEFT, padx=5)

        row += 1

        # ===== Кнопки генерации и очистки =====
        btn_generate = ttk.Button(main_frame, text="Сгенерировать письмо", command=self.generate_letter)
        btn_generate.grid(row=row, column=0, columnspan=2, pady=20)
        row += 1

        ttk.Button(main_frame, text="Очистить все поля", command=self.clear_all).grid(row=row, column=0, columnspan=2)

        # Информация о плейсхолдерах
        info_text = "Плейсхолдеры: {TO_POSITION} | {TO_COMPANY} | {TO_NAME} | {SUBJECT} | {LETTER_BODY} | {ROLE} | {STUDENT_NAME} | {APPENDICES_LIST}"
        ttk.Label(main_frame, text=info_text, foreground="gray", font=('Arial', 8)).grid(row=row + 1, column=0,
                                                                                         columnspan=2, pady=10)

    def add_appendix(self):
        """Открывает окно для добавления приложения"""
        dialog = tk.Toplevel(self.root)
        dialog.title("Добавить приложение")
        dialog.geometry("500x400")
        dialog.grab_set()

        ttk.Label(dialog, text="Заголовок приложения:", font=('Arial', 10, 'bold')).pack(pady=5)
        title_entry = ttk.Entry(dialog, width=60)
        title_entry.pack(pady=5)

        ttk.Label(dialog, text="Количество страниц:", font=('Arial', 10, 'bold')).pack(pady=5)
        pages_entry = ttk.Entry(dialog, width=10)
        pages_entry.insert(0, "1")
        pages_entry.pack(pady=5)

        ttk.Label(dialog, text="Текст приложения:", font=('Arial', 10, 'bold')).pack(pady=5)
        text_widget = scrolledtext.ScrolledText(dialog, height=10, width=60)
        text_widget.pack(pady=5, fill=tk.BOTH, expand=True)

        def save():
            title = title_entry.get().strip()
            text = text_widget.get("1.0", tk.END).strip()
            pages = int(pages_entry.get()) if pages_entry.get().isdigit() else 1

            if not title:
                messagebox.showwarning("Ошибка", "Введите заголовок приложения")
                return

            self.appendices.append(Appendix(title, text, pages))
            self.update_appendices_list()
            dialog.destroy()

        ttk.Button(dialog, text="Сохранить", command=save).pack(pady=10)

    def remove_appendix(self):
        """Удаляет выбранное приложение"""
        selected = self.tree.selection()
        if selected:
            index = int(self.tree.item(selected[0])['values'][0]) - 1
            self.appendices.pop(index)
            self.update_appendices_list()

    def edit_appendix(self):
        """Редактирует выбранное приложение"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Ошибка", "Выберите приложение для редактирования")
            return

        index = int(self.tree.item(selected[0])['values'][0]) - 1
        app = self.appendices[index]

        dialog = tk.Toplevel(self.root)
        dialog.title("Редактировать приложение")
        dialog.geometry("500x400")
        dialog.grab_set()

        ttk.Label(dialog, text="Заголовок приложения:").pack(pady=5)
        title_entry = ttk.Entry(dialog, width=60)
        title_entry.insert(0, app.title)
        title_entry.pack(pady=5)

        ttk.Label(dialog, text="Количество страниц:").pack(pady=5)
        pages_entry = ttk.Entry(dialog, width=10)
        pages_entry.insert(0, str(app.pages))
        pages_entry.pack(pady=5)

        ttk.Label(dialog, text="Текст приложения:").pack(pady=5)
        text_widget = scrolledtext.ScrolledText(dialog, height=10, width=60)
        text_widget.insert("1.0", app.text)
        text_widget.pack(pady=5, fill=tk.BOTH, expand=True)

        def save():
            app.title = title_entry.get().strip()
            app.text = text_widget.get("1.0", tk.END).strip()
            app.pages = int(pages_entry.get()) if pages_entry.get().isdigit() else 1
            self.update_appendices_list()
            dialog.destroy()

        ttk.Button(dialog, text="Сохранить", command=save).pack(pady=10)

    def update_appendices_list(self):
        """Обновляет отображение списка приложений"""
        for item in self.tree.get_children():
            self.tree.delete(item)

        for i, app in enumerate(self.appendices, 1):
            self.tree.insert("", "end", values=(i, app.title, f"{app.pages} л."))

    def generate_appendix_section(self, doc):
        """Генерирует страницы приложений в документе"""
        if not self.appendices:
            return

        # Добавляем разделитель
        doc.add_paragraph()

        # Заголовок "Приложения"
        header = doc.add_paragraph()
        header.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = header.add_run("ПРИЛОЖЕНИЯ")
        run.bold = True
        run.font.size = Pt(14)

        # Генерируем каждое приложение
        for i, app in enumerate(self.appendices, 1):
            doc.add_page_break()

            # Номер приложения (справа)
            num_paragraph = doc.add_paragraph()
            num_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            app_text = "Приложение" if len(self.appendices) == 1 else f"Приложение {i}"
            num_paragraph.add_run(app_text)

            # Заголовок (по центру)
            title_paragraph = doc.add_paragraph()
            title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title_run = title_paragraph.add_run(app.title)
            title_run.bold = True
            title_run.font.size = Pt(12)

            # Текст приложения
            doc.add_paragraph(app.text)

    def generate_appendix_list(self):
        """Формирует текст списка приложений для вставки в письмо"""
        if not self.appendices:
            return ""

        text = "\n\nПриложение"
        if len(self.appendices) > 1:
            text += "я"
        text += ":\n"

        for i, app in enumerate(self.appendices, 1):
            text += f"{i}. {app.title}"
            if app.pages > 0:
                text += f" на {app.pages} л."
            text += "\n"

        return text

    def replace_placeholders(self, doc_path, save_path, replacements):
        """Заменяет плейсхолдеры в документе"""
        doc = Document(doc_path)

        # Замена в параграфах
        for paragraph in doc.paragraphs:
            for key, value in replacements.items():
                if key in paragraph.text:
                    paragraph.text = paragraph.text.replace(key, value)

        # Замена в таблицах
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for key, value in replacements.items():
                        if key in cell.text:
                            cell.text = cell.text.replace(key, value)

        doc.save(save_path)
        return doc

    def generate_letter(self):
        """Главная функция генерации письма"""
        # Собираем данные
        replacements = {
            "{TO_POSITION}": self.entry_position.get(),
            "{TO_COMPANY}": self.entry_company.get(),
            "{TO_NAME}": self.entry_name.get(),
            "{SUBJECT}": self.entry_subject.get(),
            "{LETTER_BODY}": self.text_body.get("1.0", tk.END).strip(),
            "{ROLE}": self.entry_role.get(),
            "{STUDENT_NAME}": self.entry_student.get(),
            "{APPENDICES_LIST}": self.generate_appendix_list()  # Добавляем список приложений
        }

        # Проверка заполнения
        required_fields = ["{TO_POSITION}", "{TO_COMPANY}", "{TO_NAME}", "{SUBJECT}", "{LETTER_BODY}", "{ROLE}",
                           "{STUDENT_NAME}"]
        if not all(replacements[field] for field in required_fields):
            messagebox.showwarning("Ошибка", "Заполните все основные поля!")
            return

        # Проверка шаблона
        template_path = "template.docx"
        if not os.path.exists(template_path):
            messagebox.showerror("Ошибка", f"Файл {template_path} не найден!")
            return

        # Создаём временный файл с заменой плейсхолдеров
        temp_path = "temp_letter.docx"
        output_path = f"letter_{replacements['{TO_NAME}'].replace(' ', '_')}.docx"

        try:
            shutil.copy(template_path, temp_path)
            doc = self.replace_placeholders(temp_path, temp_path, replacements)

            # Добавляем страницы приложений
            self.generate_appendix_section(doc)

            # Сохраняем финальный документ
            doc.save(output_path)
            os.remove(temp_path)

            messagebox.showinfo("Успех!", f"Письмо с приложениями создано!\nФайл: {output_path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать документ:\n{str(e)}")

    def clear_all(self):
        """Очищает все поля"""
        self.entry_position.delete(0, tk.END)
        self.entry_company.delete(0, tk.END)
        self.entry_name.delete(0, tk.END)
        self.entry_subject.delete(0, tk.END)
        self.text_body.delete("1.0", tk.END)
        self.entry_role.delete(0, tk.END)
        self.entry_student.delete(0, tk.END)
        self.appendices.clear()
        self.update_appendices_list()


if __name__ == "__main__":
    root = tk.Tk()
    app = LetterGeneratorApp(root)
    root.mainloop()
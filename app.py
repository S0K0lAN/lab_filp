import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def generate_docx():
    # --- БЛОК 1: ВАЛИДАЦИЯ ДАННЫХ ---
    required_fields = [
        (entry_doc_num, "Номер документа"),
        (entry_doc_date, "Дата документа"),
        (entry_debtor_org, "Организация дебитора"),
        (entry_debtor_ceo, "ФИО руководителя дебитора"),
        (entry_salutation, "Имя-Отчество для обращения"),
        (entry_debt_amount, "Сумма задолженности")
    ]
    
    for entry, field_name in required_fields:
        if not entry.get().strip():
            messagebox.showwarning(
                "Ошибка валидации", 
                f"Поле '{field_name}' является обязательным для заполнения!"
            )
            entry.focus_set()
            return

    template_path = os.path.join(os.path.dirname(__file__), "template.docx")
    if not os.path.exists(template_path):
        messagebox.showerror("Ошибка", "Файл шаблона 'template.docx' не найден в папке проекта!")
        return

    # --- БЛОК 2: СБОР ДАННЫХ И СОХРАНЕНИЕ ---
    save_path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        filetypes=[("Документ Word", "*.docx")],
        initialfile=f"Уведомление_{entry_doc_num.get().replace('/', '_')}.docx"
    )
    if not save_path:
        return

    try:
        # Извлекаем приложения из таблицы
        apps_data = []
        for item in apps_tree.get_children():
            values = apps_tree.item(item, 'values')
            apps_data.append({'title': values[0], 'text': values[1], 'pages': values[2]})

        # Формируем текст перечня приложений
        apps_list_text = ""
        if apps_data:
            apps_list_text = "\nПриложение:\n"
            for i, app in enumerate(apps_data, 1):
                apps_list_text += f"{i}. {app['title']} на {app['pages']} л.\n"

        # Полный словарь подстановок (включая банк и очистку метки подписи)
        replacements = {
            "{BANK_PHONE}": "(095) 228 09 78",
            "{BANK_FAX}": "228 09 79",
            "[ Подпись ]": "            ",  # Заменяем на пробелы, чтобы было место для подписи ручкой
            "[подпись]": "            ",
            "{DOC_DATE}": entry_doc_date.get().strip(),
            "{DOC_NUM}": entry_doc_num.get().strip(),
            "{DEBTOR_ORG}": entry_debtor_org.get().strip(),
            "{DEBTOR_CEO_FIO}": entry_debtor_ceo.get().strip(),
            "{DEBTOR_FAX}": entry_debtor_fax.get().strip(),
            "{SALUTATION}": entry_salutation.get().strip(),
            "{COURT_DATE}": entry_court_date.get().strip(),
            "{DEBT_AMOUNT}": entry_debt_amount.get().strip(),
            "{CONTRACT_DATE}": entry_contract_date.get().strip(),
            "{CONTRACT_NUM}": entry_contract_num.get().strip(),
            "{DEADLINE_DATE}": entry_deadline_date.get().strip(),
            "{TRUSTEE_FIO}": entry_trustee_fio.get().strip(),
            "{EXEC_FIO}": entry_exec_fio.get().strip(),
            "{EXEC_PHONE}": entry_exec_phone.get().strip(),
            "{APPS_LIST}": apps_list_text
        }

        doc = Document(template_path)

        # Замена в основном тексте
        for paragraph in doc.paragraphs:
            for key, value in replacements.items():
                if key in paragraph.text:
                    paragraph.text = paragraph.text.replace(key, value)

        # Добавление страниц приложений в конец
        total_apps = len(apps_data)
        for i, app in enumerate(apps_data, 1):
            doc.add_page_break()
            
            p_app_num = doc.add_paragraph()
            p_app_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            app_label = "Приложение" if total_apps == 1 else f"Приложение {i}"
            p_app_num.add_run(app_label).font.name = 'Times New Roman'
            
            p_app_title = doc.add_paragraph()
            p_app_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_app_title.paragraph_format.space_before = Pt(12)
            p_app_title.paragraph_format.space_after = Pt(12)
            run_title = p_app_title.add_run(app['title'])
            run_title.bold = True
            run_title.font.name = 'Times New Roman'
            run_title.font.size = Pt(14)
            
            p_app_text = doc.add_paragraph()
            p_app_text.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p_app_text.paragraph_format.first_line_indent = Inches(0.5)
            p_app_text.add_run(app['text']).font.name = 'Times New Roman'

        doc.save(save_path)
        messagebox.showinfo("Успех", "Документ успешно сгенерирован!")

    except Exception as e:
        messagebox.showerror("Ошибка", f"Критическая ошибка: {str(e)}")

# --- Управление списком приложений ---
def add_app_item():
    title = entry_app_title.get().strip()
    text = entry_app_text.get().strip()
    pages = entry_app_pages.get().strip()
    
    if not title or not text or not pages:
        messagebox.showwarning("Валидация приложения", "Заполните все поля добавляемого приложения!")
        return
    apps_tree.insert("", "end", values=(title, text, pages))
    entry_app_title.delete(0, tk.END)
    entry_app_text.delete(0, tk.END)

def delete_app_item():
    selected = apps_tree.selection()
    if not selected:
        return
    for item in selected:
        apps_tree.delete(item)

# --- ИНТЕРФЕЙС ---
root = tk.Tk()
root.title("Панель автоматизации документооборота — АКБ ИНЕКСБАНК")
root.geometry("1050x700")
root.resizable(False, False)

main_container = ttk.Frame(root, padding="15")
main_container.pack(fill="both", expand=True)

left_side = ttk.Frame(main_container)
left_side.pack(side="left", fill="both", expand=True, padx=(0, 10))

right_side = ttk.Frame(main_container)
right_side.pack(side="right", fill="both", expand=True, padx=(10, 0))

# 1. ОТПРАВИТЕЛЬ
frame_sender = ttk.LabelFrame(left_side, text=" 1. Информация об Отправителе (Банк) ", padding="10")
frame_sender.pack(fill="x", pady=(0, 10))

ttk.Label(frame_sender, text="Конкурсный управляющий * :").grid(row=0, column=0, sticky="w", pady=2)
entry_trustee_fio = ttk.Entry(frame_sender, width=35)
entry_trustee_fio.insert(0, "А.В. Ростовцев")
entry_trustee_fio.grid(row=0, column=1, sticky="ew", pady=2)

ttk.Label(frame_sender, text="Исполнитель письма:").grid(row=1, column=0, sticky="w", pady=2)
entry_exec_fio = ttk.Entry(frame_sender, width=35)
entry_exec_fio.insert(0, "Сокурова Нина Георгиевна")
entry_exec_fio.grid(row=1, column=1, sticky="ew", pady=2)

ttk.Label(frame_sender, text="Телефон исполнителя:").grid(row=1, column=2, sticky="w", pady=2, padx=(10,0))
entry_exec_phone = ttk.Entry(frame_sender, width=15)
entry_exec_phone.insert(0, "228 09 81")
entry_exec_phone.grid(row=1, column=3, sticky="w", pady=2)

# 2. ПОЛУЧАТЕЛЬ
frame_recipient = ttk.LabelFrame(left_side, text=" 2. Информация о Получателе (Дебитор) ", padding="10")
frame_recipient.pack(fill="x", pady=(0, 10))

ttk.Label(frame_recipient, text="Организация * :").grid(row=0, column=0, sticky="w", pady=2)
entry_debtor_org = ttk.Entry(frame_recipient)
entry_debtor_org.insert(0, "ООО \"Художественная школа имени Репина\"")
entry_debtor_org.grid(row=0, column=1, columnspan=3, sticky="ew", pady=2)

ttk.Label(frame_recipient, text="Руководитель (дат.п.) * :").grid(row=1, column=0, sticky="w", pady=2)
entry_debtor_ceo = ttk.Entry(frame_recipient, width=25)
entry_debtor_ceo.insert(0, "И.К. Стрешневу")
entry_debtor_ceo.grid(row=1, column=1, sticky="ew", pady=2)

ttk.Label(frame_recipient, text="Факс:").grid(row=1, column=2, sticky="w", pady=2, padx=(10,0))
entry_debtor_fax = ttk.Entry(frame_recipient, width=20)
entry_debtor_fax.insert(0, "238 15 29")
entry_debtor_fax.grid(row=1, column=3, sticky="ew", pady=2)

# 3. ПАРАМЕТРЫ ПИСЬМА
frame_letter = ttk.LabelFrame(left_side, text=" 3. Параметры основного тела письма ", padding="10")
frame_letter.pack(fill="both", expand=True)

ttk.Label(frame_letter, text="Номер письма * :").grid(row=0, column=0, sticky="w", pady=2)
entry_doc_num = ttk.Entry(frame_letter, width=15)
entry_doc_num.insert(0, "1 - 5 /29")
entry_doc_num.grid(row=0, column=1, sticky="w", pady=2)

ttk.Label(frame_letter, text="Дата письма * :").grid(row=0, column=2, sticky="w", pady=2, padx=(10,0))
entry_doc_date = ttk.Entry(frame_letter, width=15)
entry_doc_date.insert(0, "28.05.2026")
entry_doc_date.grid(row=0, column=3, sticky="w", pady=2)

ttk.Label(frame_letter, text="Обращение (ФИО) * :").grid(row=1, column=0, sticky="w", pady=2)
entry_salutation = ttk.Entry(frame_letter)
entry_salutation.insert(0, "Игорь Корнеевич")
entry_salutation.grid(row=1, column=1, columnspan=3, sticky="ew", pady=2)

ttk.Label(frame_letter, text="Дата решения суда:").grid(row=2, column=0, sticky="w", pady=2)
entry_court_date = ttk.Entry(frame_letter)
entry_court_date.insert(0, "15.04.2026")
entry_court_date.grid(row=2, column=1, sticky="ew", pady=2)

ttk.Label(frame_letter, text="Срок ответа до:").grid(row=2, column=2, sticky="w", pady=2, padx=(10,0))
entry_deadline_date = ttk.Entry(frame_letter)
entry_deadline_date.insert(0, "15.06.2026")
entry_deadline_date.grid(row=2, column=3, sticky="ew", pady=2)

ttk.Label(frame_letter, text="№ кр. договора:").grid(row=3, column=0, sticky="w", pady=2)
entry_contract_num = ttk.Entry(frame_letter)
entry_contract_num.insert(0, "284-КД - 99")
entry_contract_num.grid(row=3, column=1, sticky="ew", pady=2)

ttk.Label(frame_letter, text="Дата договора:").grid(row=3, column=2, sticky="w", pady=2, padx=(10,0))
entry_contract_date = ttk.Entry(frame_letter)
entry_contract_date.insert(0, "01.09.1999")
entry_contract_date.grid(row=3, column=3, sticky="ew", pady=2)

ttk.Label(frame_letter, text="Сумма долга * :").grid(row=4, column=0, sticky="w", pady=2)
entry_debt_amount = ttk.Entry(frame_letter)
entry_debt_amount.insert(0, "500 000 (Пятьсот тысяч)")
entry_debt_amount.grid(row=4, column=1, columnspan=3, sticky="ew", pady=2)

# 4. ПРИЛОЖЕНИЯ
frame_apps = ttk.LabelFrame(right_side, text=" 4. Управление приложениями к документу ", padding="10")
frame_apps.pack(fill="both", expand=True)

ttk.Label(frame_apps, text="Заголовок приложения:").pack(anchor="w", pady=(2,0))
entry_app_title = ttk.Entry(frame_apps)
entry_app_title.pack(fill="x", pady=2)

ttk.Label(frame_apps, text="Текст (содержимое) приложения:").pack(anchor="w", pady=(5,0))
entry_app_text = ttk.Entry(frame_apps)
entry_app_text.pack(fill="x", pady=2)

ttk.Label(frame_apps, text="Количество листов:").pack(anchor="w", pady=(5,0))
entry_app_pages = ttk.Spinbox(frame_apps, from_=1, to=100, width=8)
entry_app_pages.set(1)
entry_app_pages.pack(anchor="w", pady=2)

btn_app_frame = ttk.Frame(frame_apps)
btn_app_frame.pack(fill="x", pady=10)
ttk.Button(btn_app_frame, text="Добавить приложение", command=add_app_item).pack(side="left", padx=2, expand=True, fill="x")
ttk.Button(btn_app_frame, text="Удалить выбранное", command=delete_app_item).pack(side="left", padx=2, expand=True, fill="x")

apps_tree = ttk.Treeview(frame_apps, columns=("title", "text", "pages"), show="headings", height=10)
apps_tree.heading("title", text="Заголовок")
apps_tree.heading("text", text="Текст контента")
apps_tree.heading("pages", text="Листы")
apps_tree.column("title", width=120)
apps_tree.column("text", width=180)
apps_tree.column("pages", width=50, anchor="center")
apps_tree.pack(fill="both", expand=True, pady=5)

# ФИНАЛЬНАЯ КНОПКА
btn_generate = tk.Button(
    root, 
    text="✓ Проверить данные и сформировать документ DOCX", 
    bg="#27ae60", 
    fg="white", 
    font=("Arial", 12, "bold"), 
    bd=0, 
    height=2,
    command=generate_docx
)
btn_generate.pack(fill="x", side="bottom", padx=15, pady=15)

for frame in [frame_sender, frame_recipient, frame_letter]:
    frame.columnconfigure(1, weight=1)
    frame.columnconfigure(3, weight=1)

root.mainloop()
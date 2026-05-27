import os
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_blank_template():
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)

    # Шапка
    p_bank = doc.add_paragraph()
    p_bank.add_run("АКБ \"ИНЕКСБАНК\"\n").bold = True
    p_bank.add_run("ул. Лубянка, 10, стр. 2, Москва, 120440\nТел: {BANK_PHONE}, Факс: {BANK_FAX}")

    # Кому
    p_rec = doc.add_paragraph()
    p_rec.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_rec.add_run("Генеральному директору\n{DEBTOR_ORG}\n{DEBTOR_CEO_FIO}\nФакс: {DEBTOR_FAX}")

    # Номер
    p_num = doc.add_paragraph()
    p_num.add_run("{DOC_DATE} № {DOC_NUM}\nНа № ______ от ______")

    # Обращение
    p_salut = doc.add_paragraph()
    p_salut.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph().add_run("Уважаемый {SALUTATION}!").bold = True

    # Текст письма
    p_body1 = doc.add_paragraph()
    p_body1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body1.paragraph_format.first_line_indent = Inches(0.5)
    p_body1.add_run("Сообщаем Вам, что {COURT_DATE} Арбитражным судом г. Москвы АКБ \"Инексбанк\" признан банкротом. Открыто конкурсное производство. {DEBTOR_ORG} является дебитором \"Инексбанка\" с суммой задолженности {DEBT_AMOUNT} руб. по кредитному договору от {CONTRACT_DATE} № {CONTRACT_NUM}.")

    p_body2 = doc.add_paragraph()
    p_body2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_body2.paragraph_format.first_line_indent = Inches(0.5)
    p_body2.add_run("Прошу Вас письменно известить нас о сроках погашения долга до {DEADLINE_DATE}. В случае отказа мы будем вынуждены обратиться в судебные органы о принудительном взыскании задолженности.")

    # ПЛЕЙСХОЛДЕР ДЛЯ ПЕРЕЧНЯ ПРИЛОЖЕНИЙ (Новое требование ЛР)
    p_apps = doc.add_paragraph()
    p_apps.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_apps.add_run("{APPS_LIST}") # Программа вставит сюда список или пустоту

    # Подпись
    p_sign = doc.add_paragraph()
    p_sign.paragraph_format.space_before = Pt(20)
    p_sign.add_run("Конкурсный управляющий\t\t\t[ Подпись ]\t\t\t{TRUSTEE_FIO}")

    # Исполнитель
    p_exec = doc.add_paragraph()
    p_exec.paragraph_format.space_before = Pt(30)
    run_exec = p_exec.add_run("Исполнитель: {EXEC_FIO}\nТелефон: {EXEC_PHONE}")
    run_exec.font.size = Pt(10)

    doc.save("template.docx")
    print("Шаблон template.docx успешно обновлен.")

if __name__ == "__main__":
    create_blank_template()
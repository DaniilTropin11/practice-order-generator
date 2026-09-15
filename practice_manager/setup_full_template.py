import os
import docx

src = "4ЮБ-311УГ-ДО.docx"
if not os.path.exists(src):
    src = "templates/order_template.docx"

doc = docx.Document(src)

# 1. Размечаем параграфы приказа
for p in doc.paragraphs:
    txt = p.text
    if "№ Сз-302-Ю" in txt and "27.03.2026" in txt:
        p.text = "{{ order_date }}\t\t\t\t\t\t\t\t\t\t№ {{ order_number }}"
    elif "В соответствии с учебным планом" in txt:
        p.text = "В соответствии с учебным планом и календарным учебным графиком на {{ academic_year }} учебный год, "
    elif "Направить обучающихся" in txt:
        p.text = (
            "Направить обучающихся {{ course }} курса {{ study_form }} "
            "{{ faculty }}, группы {{ group_code }} образовательной программы "
            "{{ specialty }}, направленность (профиль): {{ profile }} "
            "для прохождения практической подготовки при реализации компонента образовательной программы "
            "«{{ practice_name }}» с {{ start_date }} г. по {{ end_date }} г."
        )
    elif "Утвердить места прохождения" in txt:
        p.text = (
            "Утвердить места прохождения практической подготовки и руководителей практики от "
            "{{ department_gen }} АНОО ВО Центросоюза РФ «Сибирский университет потребительской кооперации» "
            "согласно приложению."
        )
    elif "Основание:" in txt:
        p.text = "Основание: {{ memo_basis }}, договоры с организациями (учреждениями, предприятиями)."
    elif "Ректор" in txt and "Бакайтис" in txt:
        p.text = "Ректор\t\t\t\t\t\t\t\t\t\t{{ rector_name }}"
    elif "И.о. Проректора по учебной работе" in txt:
        p.text = "И.о. Проректора по учебной работе\t\t\t\t\t\t{{ prorector_edu }}"
    elif "Проректор по молодежной политике" in txt:
        p.text = "Проректор по молодежной политике\t\t\t\t\t{{ prorector_youth }}"
    elif "- декан юридического факультета" in txt or "К.В. Давыдов" in txt:
        p.text = " - {{ decan_title }}\t\t\t                               {{ decan_name }}"
    elif "Деканат юридического факультета" in txt:
        p.text = "Деканат ({{ faculty }})\t"
    elif "Кафедра уголовного права, процесса и криминалистики" in txt:
        p.text = "{{ department_nom }}"
    elif "Приложение к приказу" in txt:
        p.text = "Приложение к приказу от {{ order_date }} № {{ order_number }}"

# 2. Очищаем таблицу студентов, сохраняя форматирование первой строки
if len(doc.tables) > 1:
    table = doc.tables[1]
    while len(table.rows) > 2:
        table._tbl.remove(table.rows[-1]._tr)

    if len(table.rows) > 1:
        for c in table.rows[1].cells:
            c.text = ""

os.makedirs("templates", exist_ok=True)
doc.save("templates/order_template.docx")
print("Универсальный шаблон успешно создан: templates/order_template.docx!")
import os
import docx

# Берем исходный файл приказа
src = "templates/order_template.docx"
if not os.path.exists(src):
    src = "order_template.docx"

doc = docx.Document(src)

# Размечаем переменные в тексте
for p in doc.paragraphs:
    if "№ Сз-302-Ю" in p.text and "27.03.2026" in p.text:
        p.text = "{{ order_date }}\t\t\t\t\t\t\t\t\t\t№ {{ order_number }}"
    elif "В соответствии с учебным планом" in p.text:
        p.text = "В соответствии с учебным планом и календарным учебным графиком на {{ academic_year }} учебный год, "
    elif "Направить обучающихся" in p.text:
        p.text = (
            "Направить обучающихся {{ course }} курса {{ study_form }} "
            "{{ faculty }}, группы {{ group_code }} образовательной программы "
            "{{ specialty }} для прохождения практической подготовки при реализации компонента "
            "образовательной программы «{{ practice_name }}» с {{ dates_text }}."
        )
    elif "Утвердить места прохождения" in p.text:
        p.text = (
            "Утвердить места прохождения практической подготовки и руководителей практики от "
            "{{ department }} АНОО ВО Центросоюза РФ «Сибирский университет потребительской кооперации» "
            "согласно приложению."
        )
    elif "Основание:" in p.text:
        p.text = "Основание: {{ memo_basis }}, договоры с организациями (учреждениями, предприятиями)."
    elif "Приложение к приказу" in p.text:
        p.text = "Приложение к приказу от {{ order_date }} № {{ order_number }}"

os.makedirs("templates", exist_ok=True)
doc.save("templates/order_template.docx")
print("Идеальный шаблон сохранен в templates/order_template.docx!")
import os
import shutil
from copy import deepcopy
import docx
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from fastapi import FastAPI, File, Form, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from excel_parser import parse_memo_excel

app = FastAPI(title="Генератор приказов СибУПК")

os.makedirs("uploads", exist_ok=True)
os.makedirs("generated", exist_ok=True)

def set_run_font(run, font_name="Times New Roman", size_pt=14, bold=False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold

def set_paragraph_formatted(paragraph, text, font_name="Times New Roman", size_pt=14, bold=False, align=None):
    paragraph.text = text
    if align is not None:
        paragraph.alignment = align
    for r in paragraph.runs:
        set_run_font(r, font_name, size_pt, bold)

def build_order_docx(template_path: str, output_path: str, data: dict):
    doc = docx.Document(template_path)

    # 1. Дата и номер приказа
    p_num = doc.paragraphs[3]
    p_num.paragraph_format.tab_stops.clear_all()
    p_num.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    set_paragraph_formatted(p_num, f"{data['order_date']}\t№ {data['order_number']}", size_pt=14)

    # 2. Преамбула (учебный год)
    p_year = doc.paragraphs[9]
    set_paragraph_formatted(p_year, f"В соответствии с учебным планом и календарным учебным графиком на {data['academic_year']} учебный год, ", size_pt=14)

    # 3. Пункт 1 приказа
    dates_str = data['dates_text'].strip()
    if not dates_str.endswith("г.") and not dates_str.endswith("г"):
        dates_str += " г."

    p_p1 = doc.paragraphs[13]
    text_p1 = (
        f"Направить обучающихся {data['course']} курса {data['study_form']} "
        f"{data['faculty']}, группы {data['group_code']} образовательной программы "
        f"{data['specialty']}, направленность (профиль): {data['profile']} "
        f"для прохождения практической подготовки при реализации компонента образовательной программы "
        f"«{data['practice_name']}» {dates_str}"
    )
    set_paragraph_formatted(p_p1, text_p1, size_pt=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

    # 4. Пункт 2 приказа
    p_p2 = doc.paragraphs[14]
    text_p2 = (
        f"Утвердить места прохождения практической подготовки и руководителей практики от "
        f"{data['department_gen']}  АНОО ВО Центросоюза РФ «Сибирский университет потребительской кооперации» "
        f"согласно приложению."
    )
    set_paragraph_formatted(p_p2, text_p2, size_pt=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

    # 5. Основание (без номера и даты служебки)
    p_basis = doc.paragraphs[17]
    text_basis = f"Основание: служебная записка заведующего {data['department_gen']}, договоры с организациями (учреждениями, предприятиями)."
    set_paragraph_formatted(p_basis, text_basis, size_pt=14, align=WD_ALIGN_PARAGRAPH.JUSTIFY)

    # 6. Ректор
    p_rec = doc.paragraphs[22]
    p_rec.paragraph_format.tab_stops.clear_all()
    p_rec.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    set_paragraph_formatted(p_rec, f"Ректор\t{data['rector_name']}", size_pt=14)

    # --- ЛИСТ СОГЛАСОВАНИЯ ---
    # Блок «Проект вносит»
    p_submit = doc.paragraphs[24]
    set_paragraph_formatted(p_submit, "Проект вносит: Т.С. Федосова, начальник центра - руководитель отдела практической подготовки и содействия трудоустройству центра карьеры", size_pt=14)

    # Блок «СОГЛАСОВАНО»
    # И.о. Проректора по учебной работе (Ю.Ю. Миллер)
    p_edu = doc.paragraphs[38]
    p_edu.paragraph_format.tab_stops.clear_all()
    p_edu.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    set_paragraph_formatted(p_edu, f"И.о. Проректора по учебной работе\t{data['prorector_edu']}", size_pt=14)

    # Проректор по молодёжной политике (Е.А. Вовк)
    p_youth = doc.paragraphs[41]
    p_youth.paragraph_format.tab_stops.clear_all()
    p_youth.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    set_paragraph_formatted(p_youth, f"Проректор по молодёжной политике\t{data['prorector_youth']}", size_pt=14)

    # Проректор по направлению - декан факультета
    p_dec_1 = doc.paragraphs[44]
    set_paragraph_formatted(p_dec_1, data['prorector_faculty_title_1'], size_pt=14)

    p_dec_2 = doc.paragraphs[45]
    p_dec_2.paragraph_format.tab_stops.clear_all()
    p_dec_2.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)
    set_paragraph_formatted(p_dec_2, f"{data['prorector_faculty_title_2']}\t{data['prorector_faculty_name']}", size_pt=14)

    # Очищаем старую подпись Федосовой внизу блока согласования (абзацы 48, 49, 50)
    for p_idx in [48, 49, 50]:
        doc.paragraphs[p_idx].text = ""

    # Реестр рассылки
    p_rec_dec = doc.paragraphs[64]
    set_paragraph_formatted(p_rec_dec, f"{data['decanat_name']}\t", size_pt=14)

    p_rec_dep = doc.paragraphs[65]
    set_paragraph_formatted(p_rec_dep, data['department_nom'], size_pt=14)

    # Шапка приложения
    p_app = doc.paragraphs[68]
    set_paragraph_formatted(p_app, f"Приложение к приказу от {data['order_date']} № {data['order_number']}", size_pt=13.5)

    # Таблица студентов (приложение)
    if len(doc.tables) > 1:
        table = doc.tables[1]
        sample_tr = deepcopy(table.rows[1]._tr)

        while len(table.rows) > 1:
            table._tbl.remove(table.rows[-1]._tr)

        for idx, st in enumerate(data["students"], start=1):
            new_tr = deepcopy(sample_tr)
            table._tbl.append(new_tr)
            row = table.rows[-1]

            def fill_cell(cell, txt, align=WD_ALIGN_PARAGRAPH.LEFT):
                cell.text = str(txt)
                p = cell.paragraphs[0]
                p.alignment = align
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.0
                for r in p.runs:
                    set_run_font(r, font_name="Times New Roman", size_pt=11)

            fill_cell(row.cells[0], idx, align=WD_ALIGN_PARAGRAPH.CENTER)
            fill_cell(row.cells[1], st.get("full_name", ""))
            fill_cell(row.cells[2], st.get("record_book", ""), align=WD_ALIGN_PARAGRAPH.CENTER)
            fill_cell(row.cells[3], st.get("place", ""))
            fill_cell(row.cells[4], st.get("supervisor", ""))

    doc.save(output_path)

@app.get("/", response_class=HTMLResponse)
def home():
    return """
    <!DOCTYPE html>
    <html>
    <head>
        <title>Генератор приказов СибУПК</title>
        <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css">
    </head>
    <body class="container py-5" style="max-width: 850px;">
        <h2 class="mb-3">Генерация приказа по служебной записке</h2>
        <p class="text-muted">Загрузите служебную записку (Excel). Сервис сформирует официальный приказ Word с актуальным листом согласования.</p>
        
        <div class="card p-4 shadow-sm border-0 bg-light">
            <form action="/preview-memo" method="post" enctype="multipart/form-data">
                <div class="mb-3">
                    <label class="form-label fw-bold">Файл служебной записки (.xls или .xlsx):</label>
                    <input class="form-control" type="file" name="file" required accept=".xls,.xlsx">
                </div>
                <button type="submit" class="btn btn-primary w-100 py-2">Загрузить и проверить реквизиты →</button>
            </form>
        </div>
    </body>
    </html>
    """

LAST_PARSED_DATA = {}

@app.post("/preview-memo", response_class=HTMLResponse)
async def preview_memo(file: UploadFile = File(...)):
    global LAST_PARSED_DATA
    upload_path = os.path.join("uploads", file.filename)
    with open(upload_path, "wb") as buf:
        shutil.copyfileobj(file.file, buf)

    data = parse_memo_excel(upload_path)
    LAST_PARSED_DATA = data

    selected_key = "econ"
    fac_low = data.get("faculty", "").lower()
    if "торгов" in fac_low or "технолог" in fac_low:
        selected_key = "trade"
    elif "юрид" in fac_low:
        selected_key = "law"

    return f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Проверка реквизитов приказа</title>
        <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css">
        <script>
            const facultyDict = {{
                "trade": {{
                    "faculty": "торгово-технологического факультета",
                    "title1": "Проректор по торгово-технологическому образованию",
                    "title2": " - декан торгово-технологического факультета",
                    "name": "Ю.Ю. Миллер",
                    "decanat": "Деканат торгово-технологического факультета"
                }},
                "econ": {{
                    "faculty": "факультета экономики и управления",
                    "title1": "Проректор по экономическому образованию",
                    "title2": " - декан факультета экономики и управления",
                    "name": "О.А. Чистякова",
                    "decanat": "Деканат факультета экономики и управления"
                }},
                "law": {{
                    "faculty": "юридического факультета",
                    "title1": "Проректор по юридическому образованию",
                    "title2": " - декан юридического факультета",
                    "name": "К.В. Давыдов",
                    "decanat": "Деканат юридического факультета"
                }}
            }};

            function onFacultySelectChange() {{
                const select = document.getElementById("faculty_select");
                const item = facultyDict[select.value];
                if (item) {{
                    document.getElementById("faculty_input").value = item.faculty;
                    document.getElementById("title1_input").value = item.title1;
                    document.getElementById("title2_input").value = item.title2;
                    document.getElementById("name_input").value = item.name;
                    document.getElementById("decanat_input").value = item.decanat;
                }}
            }}
        </script>
    </head>
    <body class="container py-4" style="max-width: 900px;">
        <h3>Реквизиты приказа</h3>
        <p class="text-muted">Проверьте распознанные поля. При необходимости их можно скорректировать перед формированием документа.</p>
        
        <form action="/generate-final-order" method="post" class="card p-4 shadow-sm">
            <div class="row g-3 mb-3">
                <div class="col-md-4">
                    <label class="form-label fw-bold">Номер приказа:</label>
                    <input class="form-control" type="text" name="order_number" value="Сз-302-Ю" required>
                </div>
                <div class="col-md-4">
                    <label class="form-label fw-bold">Дата приказа:</label>
                    <input class="form-control" type="text" name="order_date" value="27.03.2026" required>
                </div>
                <div class="col-md-4">
                    <label class="form-label fw-bold">Учебный год:</label>
                    <input class="form-control" type="text" name="academic_year" value="{data['academic_year']}">
                </div>
            </div>

            <!-- ВЫБОР ФАКУЛЬТЕТА -->
            <div class="card p-3 mb-3 bg-light border-primary">
                <label class="form-label fw-bold text-primary">Факультет и курирующий проректор-декан:</label>
                <select id="faculty_select" class="form-select border-primary" onchange="onFacultySelectChange()">
                    <option value="trade" {"selected" if selected_key == "trade" else ""}>Торгово-технологический факультет (Ю.Ю. Миллер)</option>
                    <option value="econ" {"selected" if selected_key == "econ" else ""}>Факультет экономики и управления (О.А. Чистякова)</option>
                    <option value="law" {"selected" if selected_key == "law" else ""}>Юридический факультет (К.В. Давыдов)</option>
                </select>
            </div>

            <div class="row g-3 mb-3">
                <div class="col-md-4">
                    <label class="form-label fw-bold">Группа:</label>
                    <input class="form-control" type="text" name="group_code" value="{data['group_code']}">
                </div>
                <div class="col-md-2">
                    <label class="form-label fw-bold">Курс:</label>
                    <input class="form-control" type="text" name="course" value="{data['course']}">
                </div>
                <div class="col-md-6">
                    <label class="form-label fw-bold">Факультет (в родительном падеже):</label>
                    <input id="faculty_input" class="form-control" type="text" name="faculty" value="{data['faculty']}">
                </div>
            </div>

            <div class="mb-3">
                <label class="form-label fw-bold">Форма обучения:</label>
                <input class="form-control" type="text" name="study_form" value="{data['study_form']}">
            </div>

            <div class="row g-3 mb-3">
                <div class="col-md-6">
                    <label class="form-label fw-bold">Специальность:</label>
                    <input class="form-control" type="text" name="specialty" value="{data['specialty']}">
                </div>
                <div class="col-md-6">
                    <label class="form-label fw-bold">Профиль:</label>
                    <input class="form-control" type="text" name="profile" value="{data['profile']}">
                </div>
            </div>

            <div class="row g-3 mb-3">
                <div class="col-md-5">
                    <label class="form-label fw-bold">Вид практики:</label>
                    <input class="form-control" type="text" name="practice_name" value="{data['practice_name']}">
                </div>
                <div class="col-md-7">
                    <label class="form-label fw-bold">Сроки практики:</label>
                    <input class="form-control" type="text" name="dates_text" value="{data['dates_text']}">
                </div>
            </div>

            <div class="mb-3">
                <label class="form-label fw-bold">Кафедра:</label>
                <input class="form-control" type="text" name="department_gen" value="{data['department_gen']}">
                <input type="hidden" name="department_nom" value="{data['department_nom']}">
                <input type="hidden" id="decanat_input" name="decanat_name" value="{data['decanat_name']}">
            </div>

            <hr>
            <h5 class="mt-2">Согласующие лица (проректоры и декан)</h5>
            <div class="row g-3 mb-3">
                <div class="col-md-7">
                    <label class="form-label small fw-bold">Должность проректора-декана:</label>
                    <input id="title1_input" class="form-control form-control-sm" type="text" name="prorector_faculty_title_1" value="{data['prorector_faculty_title_1']}">
                    <input id="title2_input" class="form-control form-control-sm mt-1" type="text" name="prorector_faculty_title_2" value="{data['prorector_faculty_title_2']}">
                </div>
                <div class="col-md-5">
                    <label class="form-label small fw-bold">ФИО проректора-декана:</label>
                    <input id="name_input" class="form-control form-control-sm" type="text" name="prorector_faculty_name" value="{data['prorector_faculty_name']}">
                </div>
            </div>

            <div class="row g-3 mb-3">
                <div class="col-md-4">
                    <label class="form-label small">Ректор:</label>
                    <input class="form-control form-control-sm" type="text" name="rector_name" value="В.И. Бакайтис">
                </div>
                <div class="col-md-4">
                    <label class="form-label small">И.о. Проректора по уч. работе:</label>
                    <input class="form-control form-control-sm" type="text" name="prorector_edu" value="Ю.Ю. Миллер">
                </div>
                <div class="col-md-4">
                    <label class="form-label small">Проректор по молодёжной политике:</label>
                    <input class="form-control form-control-sm" type="text" name="prorector_youth" value="Е.А. Вовк">
                </div>
            </div>

            <div class="alert alert-success py-2">
                Студентов в приложении: <strong>{len(data['students'])}</strong> чел.
            </div>

            <button type="submit" class="btn btn-success w-100 py-2 fs-5">📥 Скачать готовый Приказ Word (.docx)</button>
        </form>
    </body>
    </html>
    """

@app.post("/generate-final-order")
def generate_final_order(
    order_number: str = Form(...),
    order_date: str = Form(...),
    academic_year: str = Form(...),
    group_code: str = Form(...),
    course: str = Form(...),
    faculty: str = Form(...),
    study_form: str = Form(...),
    specialty: str = Form(...),
    profile: str = Form(...),
    practice_name: str = Form(...),
    dates_text: str = Form(...),
    department_gen: str = Form(...),
    department_nom: str = Form(...),
    decanat_name: str = Form(...),
    prorector_faculty_title_1: str = Form(...),
    prorector_faculty_title_2: str = Form(...),
    prorector_faculty_name: str = Form(...),
    rector_name: str = Form(...),
    prorector_edu: str = Form(...),
    prorector_youth: str = Form(...)
):
    global LAST_PARSED_DATA
    students = LAST_PARSED_DATA.get("students", [])

    data = {
        "order_number": order_number,
        "order_date": order_date,
        "academic_year": academic_year,
        "group_code": group_code,
        "course": course,
        "faculty": faculty,
        "study_form": study_form,
        "specialty": specialty,
        "profile": profile,
        "practice_name": practice_name,
        "dates_text": dates_text,
        "department_gen": department_gen,
        "department_nom": department_nom,
        "decanat_name": decanat_name,
        "prorector_faculty_title_1": prorector_faculty_title_1,
        "prorector_faculty_title_2": prorector_faculty_title_2,
        "prorector_faculty_name": prorector_faculty_name,
        "rector_name": rector_name,
        "prorector_edu": prorector_edu,
        "prorector_youth": prorector_youth,
        "students": students
    }

    out_file = os.path.join("generated", f"Приказ_{group_code}.docx")
    
    template_file = "4ЮБ-311УГ-ДО.docx"
    if not os.path.exists(template_file):
        template_file = "templates/order_template.docx"

    build_order_docx(template_file, out_file, data)

    return FileResponse(
        out_file,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=f"Приказ_{group_code}.docx"
    )
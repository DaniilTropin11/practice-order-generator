import json
import os
import re
import shutil
import tempfile
import uuid
from html import escape as html_escape
from copy import deepcopy
from datetime import datetime
import docx
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from fastapi import FastAPI, File, Form, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, StreamingResponse
from excel_parser import parse_memo_excel
from applications_checker import ReconciliationError, build_excel, reconcile, render_report
from personnel_config import load_personnel

PERSONNEL = load_personnel()

app = FastAPI(title="Генератор приказов СибУПК")
APPLICATION_REPORTS = {}

os.makedirs("uploads", exist_ok=True)
os.makedirs("generated", exist_ok=True)


def set_run_font(run, font_name="Times New Roman", size_pt=14, bold=False, italic=False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic


def set_paragraph_formatted(
    paragraph,
    text,
    font_name="Times New Roman",
    size_pt=14,
    bold=False,
    italic=False,
    align=None,
    first_line_indent=None
):
    paragraph.text = text
    if align is not None:
        paragraph.alignment = align
    if first_line_indent is not None:
        paragraph.paragraph_format.first_line_indent = first_line_indent
    for r in paragraph.runs:
        set_run_font(r, font_name, size_pt, bold, italic)


def clear_paragraph_numbering(paragraph):
    """Удаляет встроенную автонумерацию Word (w:numPr) и сбрасывает табуляции списка."""
    paragraph.paragraph_format.tab_stops.clear_all()
    pPr = paragraph._p.get_or_add_pPr()
    numPr = pPr.find(qn('w:numPr'))
    if numPr is not None:
        pPr.remove(numPr)
    paragraph.paragraph_format.left_indent = Inches(0)


def remove_table_borders(table):
    """Делает границы вспомогательной таблицы согласующих полностью невидимыми."""
    tblPr = table._tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        tblBorders.append(border)
    tblPr.append(tblBorders)


def build_order_docx(template_path: str, output_path: str, data: dict):
    doc = docx.Document(template_path)

    # 1. Дата и номер приказа (ищем метки {{ order_date }} / {{ order_number }} и убираем лишние }})
    for idx, p in enumerate(doc.paragraphs[:12]):
        txt = p.text.strip()
        if "order_date" in txt or "order_number" in txt or ("№" in txt and "Приложение" not in txt):
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Inches(6.3), WD_TAB_ALIGNMENT.RIGHT)
            set_paragraph_formatted(p, f"{data['order_date']}\t№ {data['order_number']}", size_pt=14)
            # Зачищаем случайные остатки плейсхолдеров (например, "}}") в соседнем абзаце снизу
            if idx + 1 < len(doc.paragraphs) and doc.paragraphs[idx + 1].text.strip() in ["}}", "{{", "}}}"]:
                doc.paragraphs[idx + 1].text = ""
            break

    # 2. Преамбула (учебный год) — красная строка 1.25 см и перенос "на" на следующую строку
    for p in doc.paragraphs:
        if "В соответствии с учебным планом" in p.text:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Inches(0.492)

            r1 = p.add_run("В соответствии с учебным планом и календарным учебным графиком")
            set_run_font(r1, font_name="Times New Roman", size_pt=14, bold=False, italic=False)
            r1.add_break()

            r2 = p.add_run(f"на {data['academic_year']} учебный год, ")
            set_run_font(r2, font_name="Times New Roman", size_pt=14, bold=False, italic=False)
            break

    # 3. Пункт 1 приказа
    dates_str = data['dates_text'].strip()
    dates_str = re.sub(r'(\d{2}\.\d{2}\.\d{4})(?:\s*г\.?|\s*года)?', r'\1 г.', dates_str)
    dates_str = re.sub(r'\s*[-–—]\s*', ' по ', dates_str)
    dates_str = re.sub(r'\s+', ' ', dates_str).strip()

    for p in doc.paragraphs:
        if "Направить обучающихся" in p.text:
            p.text = ""
            clear_paragraph_numbering(p)
            p.paragraph_format.first_line_indent = Inches(0.492)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            parts_p1 = [
                (
                    f"1. Направить обучающихся {data['course']} курса {data['study_form']} "
                    f"{data['faculty']}, группы {data['group_code']} образовательной программы ",
                    False
                ),
                (f"{data['specialty']}", True),
                (", направленность (профиль): ", False),
                (f"{data['profile']}", True),
                (
                    f" для прохождения практической подготовки при реализации компонента образовательной программы "
                    f"«{data['practice_name']}» {dates_str}",
                    False
                )
            ]

            for text_part, is_italic in parts_p1:
                r = p.add_run(text_part)
                set_run_font(r, font_name="Times New Roman", size_pt=14, bold=False, italic=is_italic)
            break

    # 4. Пункт 2 приказа
    for p in doc.paragraphs:
        if "Утвердить места прохождения" in p.text:
            clear_paragraph_numbering(p)
            text_p2 = (
                f"2. Утвердить места прохождения практической подготовки и руководителей практики от "
                f"{data['department_gen']} АНОО ВО Центросоюза РФ «Сибирский университет потребительской кооперации» "
                f"согласно приложению."
            )
            set_paragraph_formatted(
                p,
                text_p2,
                size_pt=14,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_indent=Inches(0.492)
            )
            break

    # 5. Основание
    for p in doc.paragraphs:
        if "Основание:" in p.text:
            text_basis = f"Основание: служебная записка заведующего {data['department_gen']}, договоры с организациями (учреждениями, предприятиями)."
            set_paragraph_formatted(
                p,
                text_basis,
                size_pt=14,
                align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                first_line_indent=Inches(0.492)
            )
            break

    # 6. Ректор
    rector_idx = 22
    for idx, p in enumerate(doc.paragraphs):
        if p.text.strip().startswith("Ректор"):
            rector_idx = idx
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(Inches(6.3), WD_TAB_ALIGNMENT.RIGHT)
            set_paragraph_formatted(p, f"Ректор\t{data['rector_name']}", size_pt=14)
            break

    # --- УСТРАНЕНИЕ ЛИШНИХ РАЗРЫВОВ СТРАНИЦ ПОСЛЕ РЕКТОРА ---
    for idx, p in enumerate(doc.paragraphs):
        if idx <= rector_idx:
            continue
        for br in p._p.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)
        p.paragraph_format.page_break_before = False

    # --- ЛИСТ СОГЛАСОВАНИЯ (СТРАНИЦА 2) ---
    for idx, p in enumerate(doc.paragraphs):
        if "Проект вносит:" in p.text:
            p.paragraph_format.page_break_before = True
            set_paragraph_formatted(
                p,
                f"Проект вносит: {PERSONNEL['initiator_name']}, {PERSONNEL['initiator_title']}",
                size_pt=14
            )
            break

    # Находим границы блока подписей (между "СОГЛАСОВАНО:" и "Реестр рассылки:")
    sogl_idx = None
    reestr_idx = None
    for idx, p in enumerate(doc.paragraphs):
        if "СОГЛАСОВАНО:" in p.text:
            sogl_idx = idx
        elif "Реестр рассылки:" in p.text:
            reestr_idx = idx
            break

    if sogl_idx is not None and reestr_idx is not None:
        # Очищаем все старые абзацы между СОГЛАСОВАНО и Реестром рассылки
        for idx in range(sogl_idx + 1, reestr_idx):
            doc.paragraphs[idx].text = ""
            doc.paragraphs[idx].paragraph_format.space_before = Pt(0)
            doc.paragraphs[idx].paragraph_format.space_after = Pt(0)
            doc.paragraphs[idx].paragraph_format.line_spacing = 0.5

        # Таблица из 2 строк и 2 колонок:
        # 1-я строка — должности, 2-я строка — ФИО (чтобы фамилии всегда стояли строго на одной линии)
        target_p = doc.paragraphs[sogl_idx + 2]
        table_sign = doc.add_table(rows=2, cols=2)
        remove_table_borders(table_sign)
        table_sign.autofit = False
        target_p._p.addprevious(table_sign._tbl)

        # Строка 1: Должности
        row_titles = table_sign.rows[0]
        cell_tl = row_titles.cells[0]
        cell_tr = row_titles.cells[1]
        cell_tl.width = Inches(3.3)
        cell_tr.width = Inches(3.0)

        p_l1 = cell_tl.paragraphs[0]
        p_l1.paragraph_format.space_before = Pt(0)
        p_l1.paragraph_format.space_after = Pt(0)
        p_l1.paragraph_format.line_spacing = 1.0
        set_paragraph_formatted(p_l1, data['prorector_faculty_title_1'], size_pt=14)

        p_l2 = cell_tl.add_paragraph()
        p_l2.paragraph_format.space_before = Pt(0)
        p_l2.paragraph_format.space_after = Pt(0)
        p_l2.paragraph_format.line_spacing = 1.0
        set_paragraph_formatted(p_l2, data['prorector_faculty_title_2'], size_pt=14)

        p_r1 = cell_tr.paragraphs[0]
        p_r1.paragraph_format.space_before = Pt(0)
        p_r1.paragraph_format.space_after = Pt(0)
        p_r1.paragraph_format.line_spacing = 1.0
        set_paragraph_formatted(p_r1, "Проректор по молодёжной политике", size_pt=14)

        # Строка 2: ФИО строго на одном уровне
        row_names = table_sign.rows[1]
        cell_nl = row_names.cells[0]
        cell_nr = row_names.cells[1]
        cell_nl.width = Inches(3.3)
        cell_nr.width = Inches(3.0)

        p_nl = cell_nl.paragraphs[0]
        p_nl.paragraph_format.space_before = Pt(8)
        p_nl.paragraph_format.space_after = Pt(0)
        p_nl.paragraph_format.line_spacing = 1.0
        set_paragraph_formatted(p_nl, data['prorector_faculty_name'], size_pt=14, align=WD_ALIGN_PARAGRAPH.RIGHT)

        p_nr = cell_nr.paragraphs[0]
        p_nr.paragraph_format.space_before = Pt(8)
        p_nr.paragraph_format.space_after = Pt(0)
        p_nr.paragraph_format.line_spacing = 1.0
        set_paragraph_formatted(p_nr, data['prorector_youth'], size_pt=14, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Реестр рассылки
    if reestr_idx is not None:
        for idx in range(reestr_idx + 1, min(reestr_idx + 8, len(doc.paragraphs))):
            t = doc.paragraphs[idx].text.strip()
            if "Деканат" in t or "{{ decanat_name }}" in t:
                set_paragraph_formatted(doc.paragraphs[idx], data['decanat_name'], size_pt=14)
            elif "{{ department_nom }}" in t or (t.startswith("Кафедра") and "Основание" not in t):
                set_paragraph_formatted(doc.paragraphs[idx], data['department_nom'], size_pt=14)

    # Шапка приложения — ровно один разрыв страницы перед ней
    start_search = reestr_idx if reestr_idx is not None else 60
    for p in doc.paragraphs[start_search:]:
        txt = p.text.strip()
        if "Приложение к приказу" in txt or "order_date" in txt:
            p.paragraph_format.page_break_before = True
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(12)
            set_paragraph_formatted(
                p,
                f"Приложение к приказу от {data['order_date']} № {data['order_number']}",
                size_pt=14,
                align=WD_ALIGN_PARAGRAPH.RIGHT
            )
            break

    # Таблица студентов (приложение) — строго 12 pt
    if len(doc.tables) > 1:
        table = doc.tables[-1]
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
                    set_run_font(r, font_name="Times New Roman", size_pt=12)

            fill_cell(row.cells[0], idx, align=WD_ALIGN_PARAGRAPH.CENTER)
            fill_cell(row.cells[1], st.get("full_name", ""))
            fill_cell(row.cells[2], st.get("record_book", ""), align=WD_ALIGN_PARAGRAPH.CENTER)
            fill_cell(row.cells[3], st.get("place", ""))
            fill_cell(row.cells[4], st.get("supervisor", ""))

    doc.save(output_path)


COMMON_CSS = """
    :root {
        --sib-burgundy: #8B1E2D;
        --sib-burgundy-hover: #721824;
        --sib-bg: #F4F6F9;
    }
    body {
        background-color: var(--sib-bg);
        font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
        color: #2D3748;
    }
    .header-bar {
        background: linear-gradient(135deg, var(--sib-burgundy) 0%, #5E141E 100%);
        color: #fff;
        padding: 1.8rem 0;
        margin-bottom: 2rem;
        box-shadow: 0 4px 12px rgba(0,0,0,0.08);
    }
    .card-custom {
        background: #fff;
        border-radius: 12px;
        border: 1px solid #E2E8F0;
        box-shadow: 0 4px 6px -1px rgba(0,0,0,0.04);
        margin-bottom: 1.5rem;
    }
    .card-header-custom {
        font-weight: 600;
        font-size: 1.05rem;
        color: var(--sib-burgundy);
        border-bottom: 2px solid #F1F5F9;
        padding: 0.9rem 1.25rem;
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }
    .dropzone {
        border: 2px dashed #CBD5E1;
        border-radius: 12px;
        padding: 3rem 1.5rem;
        text-align: center;
        background: #FAFAFA;
        cursor: pointer;
        transition: all 0.2s ease-in-out;
    }
    .dropzone:hover, .dropzone.dragover {
        border-color: var(--sib-burgundy);
        background: #FFF5F5;
    }
    .btn-sib {
        background-color: var(--sib-burgundy);
        color: #fff;
        border: none;
        font-weight: 600;
        padding: 0.75rem 1.5rem;
        border-radius: 8px;
        transition: background-color 0.2s;
    }
    .btn-sib:hover {
        background-color: var(--sib-burgundy-hover);
        color: #fff;
    }
    .badge-count {
        background-color: #E2E8F0;
        color: #334155;
        font-weight: 600;
        padding: 0.35rem 0.65rem;
        border-radius: 6px;
    }
"""


@app.get("/", response_class=HTMLResponse)
def home():
    return f"""
    <!DOCTYPE html>
    <html lang="ru">
    <head>
        <meta charset="UTF-8">
        <title>СибУПК | Генератор приказов на практику</title>
        <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css">
        <style>{COMMON_CSS}</style>
    </head>
    <body>
        <div class="header-bar text-center">
            <h2 class="fw-bold mb-1">Центр карьеры СибУПК</h2>
            <p class="mb-0 text-white-50">Автоматизированное формирование официальных приказов на практическую подготовку</p>
        </div>

        <div class="container" style="max-width: 780px;">
            <div class="card-custom p-4">
                <form id="uploadForm" action="/preview-memo" method="post" enctype="multipart/form-data">
                    <div id="dropzoneArea" class="dropzone mb-3">
                        <div class="mb-3">
                            <svg width="52" height="52" viewBox="0 0 24 24" fill="none" stroke="var(--sib-burgundy)" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round">
                                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
                                <polyline points="14 2 14 8 20 8"></polyline>
                                <line x1="12" y1="18" x2="12" y2="12"></line>
                                <line x1="9" y1="15" x2="15" y2="15"></line>
                            </svg>
                        </div>
                        <h5 class="fw-bold text-dark mb-1">Перетащите служебную записку сюда</h5>
                        <p class="text-muted small mb-2">или нажмите для выбора файла на диске</p>
                        <span class="badge bg-light text-secondary border">Форматы: .xls, .xlsx</span>
                        <div id="fileName" class="mt-3 fw-bold text-primary" style="display:none;"></div>
                        <input type="file" id="fileInput" name="file" accept=".xls,.xlsx" required style="display:none;">
                    </div>
                    
                    <button type="submit" id="submitBtn" class="btn btn-sib w-100 py-2 fs-6 shadow-sm">
                        Обработать служебную записку →
                    </button>
                </form>
                <div class="text-center mt-3">
                    <a href="/applications" class="btn btn-outline-secondary w-100">Сверка заявок на практику →</a>
                </div>
            </div>
            
            <div class="text-center text-muted small mt-4">
                <div>Сибирский университет потребительской кооперации • 2026</div>
                <div class="mt-1 text-secondary" style="font-size: 0.82rem;">
                    Developed by <span class="fw-semibold text-dark">Daniil Tropin</span> 
                    • <a href="https://t.me/daniiltropin" target="_blank" class="text-decoration-none fw-semibold" style="color: var(--sib-burgundy);">@daniiltropin</a>
                </div>
            </div>
        </div>

        <script>
            const dropzone = document.getElementById('dropzoneArea');
            const fileInput = document.getElementById('fileInput');
            const fileName = document.getElementById('fileName');

            dropzone.addEventListener('click', () => fileInput.click());

            dropzone.addEventListener('dragover', (e) => {{
                e.preventDefault();
                dropzone.classList.add('dragover');
            }});

            dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));

            dropzone.addEventListener('drop', (e) => {{
                e.preventDefault();
                dropzone.classList.remove('dragover');
                if (e.dataTransfer.files.length) {{
                    fileInput.files = e.dataTransfer.files;
                    showFileName(e.dataTransfer.files[0].name);
                }}
            }});

            fileInput.addEventListener('change', () => {{
                if (fileInput.files.length) {{
                    showFileName(fileInput.files[0].name);
                }}
            }});

            function showFileName(name) {{
                fileName.innerText = "📄 Выбран файл: " + name;
                fileName.style.display = 'block';
            }}
        </script>
    </body>
    </html>
    """


@app.get("/applications", response_class=HTMLResponse)
def applications_home():
    return """<!DOCTYPE html>
    <html lang="ru"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1">
        <title>СибУПК | Сверка заявок</title>
        <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css">
        <style>
            body { background: #f4f6fa; color: #1f2937; }
            .header-bar { background: linear-gradient(135deg,#8B1E2D,#5E141E); color:white; padding:22px 0; }
            .card-custom { background:#fff; border:1px solid #dfe5ec; border-radius:12px; box-shadow:0 3px 12px #17203312; }
            .btn-sib { background:#8B1E2D; color:#fff; border:0; }
            .btn-sib:hover { background:#5E141E; color:#fff; }
            .upload-box { border:2px dashed #cbd5e1; border-radius:10px; padding:22px; background:#fafbfc; }
        </style></head><body>
        <div class="header-bar"><div class="container d-flex justify-content-between align-items-center" style="max-width:900px">
            <div><h2 class="fw-bold mb-1">Сверка заявок на практику</h2><p class="mb-0 text-white-50">Аналитика по группам и организациям</p></div>
            <a href="/" class="btn btn-outline-light">← Генерация приказов</a>
        </div></div>
        <main class="container py-4" style="max-width:760px">
            <div class="card-custom p-4">
                <p class="text-muted">Загрузите актуальный список потока из 1С и выгрузку заявок. Сверка выполняется по ФИО; фактическая группа берётся из списка 1С.</p>
                <form action="/applications/report" method="post" enctype="multipart/form-data">
                    <div class="mb-3"><label class="form-label fw-semibold">Список студентов из 1С (.xls или .xlsx)</label>
                        <input class="form-control" type="file" name="students_file" accept=".xls,.xlsx" required></div>
                    <div class="mb-3"><label class="form-label fw-semibold">Выгрузка заявок (.xls или .xlsx)</label>
                        <input class="form-control" type="file" name="applications_file" accept=".xls,.xlsx" required></div>
                    <button class="btn btn-sib w-100 py-2 fw-semibold" type="submit">Сформировать аналитический отчёт</button>
                </form>
            </div>
            <p class="small text-muted text-center mt-3">Группа из заявки сравнивается с группой 1С. Ошибочно выбранная группа подсвечивается, а студент учитывается в фактической группе.</p>
        </main></body></html>"""


@app.post("/applications/report", response_class=HTMLResponse)
async def applications_report(students_file: UploadFile = File(...), applications_file: UploadFile = File(...)):
    temporary_paths = []
    try:
        inputs = []
        for upload in (students_file, applications_file):
            extension = os.path.splitext(upload.filename or "")[1].lower()
            if extension not in {".xls", ".xlsx"}:
                raise ReconciliationError("Поддерживаются только файлы .xls и .xlsx.")
            handle = tempfile.NamedTemporaryFile(delete=False, suffix=extension, dir="uploads")
            temporary_paths.append(handle.name)
            handle.write(await upload.read())
            handle.close()
            inputs.append(handle.name)

        title = os.path.splitext(os.path.basename(applications_file.filename or "Отчёт по заявкам"))[0]
        report = reconcile(inputs[0], inputs[1], practice_name=title)
        report_id = uuid.uuid4().hex
        APPLICATION_REPORTS[report_id] = report
        while len(APPLICATION_REPORTS) > 10:
            APPLICATION_REPORTS.pop(next(iter(APPLICATION_REPORTS)))
        return HTMLResponse(render_report(report, report_id))
    except ReconciliationError as exc:
        message = html_escape(str(exc))
        return HTMLResponse(
            f"<!doctype html><html lang='ru'><meta charset='utf-8'><title>Ошибка сверки</title>"
            f"<body style='font:16px Arial;max-width:720px;margin:60px auto;padding:24px'>"
            f"<h2>Не удалось сформировать отчёт</h2><p>{message}</p><a href='/applications'>Вернуться к загрузке файлов</a></body></html>",
            status_code=400,
        )
    finally:
        for path in temporary_paths:
            try:
                os.remove(path)
            except OSError:
                pass


@app.get("/applications/export/{report_id}.xlsx")
def applications_export_excel(report_id: str):
    report = APPLICATION_REPORTS.get(report_id)
    if report is None:
        return HTMLResponse("Отчёт устарел. Сформируйте его заново.", status_code=404)
    output = build_excel(report)
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="practice_applications_report.xlsx"'},
    )


LAST_PARSED_DATA = {}


@app.post("/preview-memo", response_class=HTMLResponse)
async def preview_memo(file: UploadFile = File(...)):
    global LAST_PARSED_DATA
    upload_path = os.path.join("uploads", file.filename)
    with open(upload_path, "wb") as buf:
        shutil.copyfileobj(file.file, buf)

    data = parse_memo_excel(upload_path)
    LAST_PARSED_DATA = data

    selected_key = "law"
    fac_low = data.get("faculty", "").lower()
    if "торгов" in fac_low or "технолог" in fac_low:
        selected_key = "trade"
    elif "эконом" in fac_low or "управлен" in fac_low or "менедж" in fac_low:
        selected_key = "econ"

    students_rows = ""
    for idx, st in enumerate(data.get("students", []), start=1):
        students_rows += f"""
        <tr>
            <td class="text-center text-muted">{idx}</td>
            <td class="fw-semibold">{st.get('full_name')}</td>
            <td class="text-center">{st.get('record_book')}</td>
            <td>{st.get('supervisor') or '—'}</td>
        </tr>
        """

    return f"""
    <!DOCTYPE html>
    <html lang="ru">
    <head>
        <meta charset="UTF-8">
        <title>СибУПК | Проверка реквизитов приказа</title>
        <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css">
        <style>
            {COMMON_CSS}
            .form-label {{ font-size: 0.88rem; font-weight: 600; color: #475569; margin-bottom: 0.35rem; }}
            .form-control, .form-select {{ border-radius: 7px; border-color: #CBD5E1; font-size: 0.93rem; }}
            .form-control:focus, .form-select:focus {{ border-color: var(--sib-burgundy); box-shadow: 0 0 0 0.2rem rgba(139,30,45,0.15); }}
        </style>
        <script>
            const facultyDict = {{
                "trade": {{
                    "faculty": "торгово-технологического факультета",
                    "title1": "Проректор по торгово-технологическому образованию",
                    "title2": " - декан торгово-технологического факультета",
                    "name": {json.dumps(PERSONNEL['faculty_names']['trade'], ensure_ascii=False)},
                    "decanat": "Деканат торгово-технологического факультета"
                }},
                "econ": {{
                    "faculty": "факультета экономики и управления",
                    "title1": "Проректор по экономическому образованию",
                    "title2": " - декан факультета экономики и управления",
                    "name": {json.dumps(PERSONNEL['faculty_names']['econ'], ensure_ascii=False)},
                    "decanat": "Деканат факультета экономики и управления"
                }},
                "law": {{
                    "faculty": "юридического факультета",
                    "title1": "Проректор по юридическому образованию",
                    "title2": " - декан юридического факультета",
                    "name": {json.dumps(PERSONNEL['faculty_names']['law'], ensure_ascii=False)},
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

            function onFormSubmit() {{
                const btn = document.getElementById("downloadBtn");
                btn.innerHTML = '<span class="spinner-border spinner-border-sm me-2" role="status"></span> Формирование документа Word...';
                btn.classList.add("disabled");
            }}
        </script>
    </head>
    <body>
        <div class="header-bar py-3 mb-4">
            <div class="container d-flex justify-content-between align-items-center" style="max-width: 960px;">
                <h4 class="fw-bold mb-0 text-white">Проверка реквизитов проекта приказа</h4>
                <a href="/" class="btn btn-sm btn-outline-light">← Загрузить другой файл</a>
            </div>
        </div>

        <div class="container pb-5" style="max-width: 960px;">
            <form action="/generate-final-order" method="post" onsubmit="onFormSubmit()">
                
                <!-- БЛОК 1: РЕКВИЗИТЫ ПРИКАЗА -->
                <div class="card-custom">
                    <div class="card-header-custom">
                        📋 Реквизиты документа
                    </div>
                    <div class="p-3">
                        <div class="row g-3">
                            <div class="col-md-4">
                                <label class="form-label">Номер приказа</label>
                                <input class="form-control" type="text" name="order_number" value="Сз-302-Ю" required>
                            </div>
                            <div class="col-md-4">
                                <label class="form-label">Дата приказа</label>
                                <input class="form-control" type="text" name="order_date" value="27.03.2026" required>
                            </div>
                            <div class="col-md-4">
                                <label class="form-label">Учебный год</label>
                                <input class="form-control" type="text" name="academic_year" value="{data['academic_year']}">
                            </div>
                        </div>
                    </div>
                </div>

                <!-- БЛОК 2: ОБРАЗОВАТЕЛЬНАЯ ПРОГРАММА -->
                <div class="card-custom">
                    <div class="card-header-custom">
                        🎓 Данные группы и образовательной программы
                    </div>
                    <div class="p-3">
                        <div class="row g-3 mb-3">
                            <div class="col-md-3">
                                <label class="form-label">Шифр группы</label>
                                <input class="form-control fw-bold" type="text" name="group_code" value="{data['group_code']}">
                            </div>
                            <div class="col-md-2">
                                <label class="form-label">Курс</label>
                                <input class="form-control text-center" type="text" name="course" value="{data['course']}">
                            </div>
                            <div class="col-md-7">
                                <label class="form-label">Факультет (в родительном падеже)</label>
                                <input id="faculty_input" class="form-control" type="text" name="faculty" value="{data['faculty']}">
                            </div>
                        </div>

                        <div class="mb-3">
                            <label class="form-label">Форма обучения</label>
                            <input class="form-control" type="text" name="study_form" value="{data['study_form']}">
                        </div>

                        <div class="row g-3">
                            <div class="col-md-6">
                                <label class="form-label">Специальность / Направление</label>
                                <input class="form-control" type="text" name="specialty" value="{data['specialty']}">
                            </div>
                            <div class="col-md-6">
                                <label class="form-label">Направленность (профиль)</label>
                                <input class="form-control" type="text" name="profile" value="{data['profile']}">
                            </div>
                        </div>
                    </div>
                </div>

                <!-- БЛОК 3: ПАРАМЕТРЫ ПРАКТИКИ -->
                <div class="card-custom">
                    <div class="card-header-custom">
                        📅 Практическая подготовка
                    </div>
                    <div class="p-3">
                        <div class="row g-3 mb-3">
                            <div class="col-md-5">
                                <label class="form-label">Вид (компонент) практики</label>
                                <input class="form-control" type="text" name="practice_name" value="{data['practice_name']}">
                            </div>
                            <div class="col-md-7">
                                <label class="form-label">Сроки проведения практики</label>
                                <input class="form-control" type="text" name="dates_text" value="{data['dates_text']}">
                            </div>
                        </div>

                        <div>
                            <label class="form-label">Выпускающая кафедра</label>
                            <input class="form-control" type="text" name="department_gen" value="{data['department_gen']}">
                            <input type="hidden" name="department_nom" value="{data['department_nom']}">
                            <input type="hidden" id="decanat_input" name="decanat_name" value="{data['decanat_name']}">
                        </div>
                    </div>
                </div>

                <!-- БЛОК 4: ЛИСТ СОГЛАСОВАНИЯ -->
                <div class="card-custom">
                    <div class="card-header-custom justify-content-between">
                        <span>✍️ Лист согласования</span>
                        <span class="badge bg-light text-muted border">Автоматический подбор</span>
                    </div>
                    <div class="p-3">
                        <div class="p-3 mb-3 rounded-3" style="background-color: #FFF5F5; border: 1px solid #FED7D7;">
                            <label class="form-label fw-bold text-danger mb-1">Курирующий проректор-декан (выбор факультета):</label>
                            <select id="faculty_select" class="form-select border-danger fw-semibold" onchange="onFacultySelectChange()">
                                <option value="trade" {"selected" if selected_key == "trade" else ""}>Торгово-технологический факультет ({PERSONNEL['faculty_names']['trade']})</option>
                                <option value="econ" {"selected" if selected_key == "econ" else ""}>Факультет экономики и управления ({PERSONNEL['faculty_names']['econ']})</option>
                                <option value="law" {"selected" if selected_key == "law" else ""}>Юридический факультет ({PERSONNEL['faculty_names']['law']})</option>
                            </select>
                        </div>

                        <div class="row g-3 mb-3">
                            <div class="col-md-7">
                                <label class="form-label">Должность проректора-декана (2 строки):</label>
                                <input id="title1_input" class="form-control form-control-sm mb-1" type="text" name="prorector_faculty_title_1" value="{data['prorector_faculty_title_1']}">
                                <input id="title2_input" class="form-control form-control-sm" type="text" name="prorector_faculty_title_2" value="{data['prorector_faculty_title_2']}">
                            </div>
                            <div class="col-md-5">
                                <label class="form-label">ФИО проректора-декана:</label>
                                <input id="name_input" class="form-control form-control-sm" type="text" name="prorector_faculty_name" value="{data['prorector_faculty_name']}">
                            </div>
                        </div>

                        <div class="row g-3">
                            <div class="col-md-6">
                                <label class="form-label small text-muted">Ректор</label>
                                <input class="form-control form-control-sm" type="text" name="rector_name" value="{PERSONNEL['rector_name']}">
                            </div>
                            <div class="col-md-6">
                                <label class="form-label small text-muted">Проректор по молодёжной политике</label>
                                <input class="form-control form-control-sm" type="text" name="prorector_youth" value="{PERSONNEL['prorector_youth_name']}">
                            </div>
                        </div>
                    </div>
                </div>

                <!-- БЛОК 5: СПИСОК СТУДЕНТОВ -->
                <div class="card-custom">
                    <div class="card-header-custom justify-content-between" style="cursor: pointer;" data-bs-toggle="collapse" data-bs-target="#studentsTable">
                        <span>👥 Список студентов в приложении</span>
                        <span class="badge badge-count">{len(data.get('students', []))} человек (нажмите для просмотра)</span>
                    </div>
                    <div id="studentsTable" class="collapse">
                        <div class="table-responsive p-3">
                            <table class="table table-sm table-hover align-middle mb-0" style="font-size: 0.9rem;">
                                <thead class="table-light">
                                    <tr>
                                        <th class="text-center" style="width: 50px;">№</th>
                                        <th>ФИО студента</th>
                                        <th class="text-center" style="width: 170px;">Шифр</th>
                                        <th>Руководитель практики</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {students_rows}
                                </tbody>
                            </table>
                        </div>
                    </div>
                </div>

                <!-- КНОПКА СКАЧИВАНИЯ -->
                <div class="d-grid gap-2 pt-2">
                    <button id="downloadBtn" type="submit" class="btn btn-success py-3 fs-5 fw-bold shadow">
                        📥 Сформировать и скачать Приказ Word (.docx)
                    </button>
                </div>
            </form>
        </div>

        <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/js/bootstrap.bundle.min.js"></script>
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
        "prorector_youth": prorector_youth,
        "students": students
    }

    out_file = os.path.join("generated", f"Приказ_{group_code}.docx")

    template_file = "templates/order_template.docx"
    if not os.path.exists(template_file):
        template_file = "templates/order_template.docx"

    build_order_docx(template_file, out_file, data)

    return FileResponse(
        out_file,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=f"Приказ_{group_code}.docx"
    )

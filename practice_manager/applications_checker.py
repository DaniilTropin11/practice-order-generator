"""Application reconciliation and report generation for practice cohorts."""

from __future__ import annotations

import html
import json
import os
import re
from collections import defaultdict
from datetime import datetime
from io import BytesIO

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PLACE_NAMES_PATH = os.path.join(BASE_DIR, "organization_names.json")

FAMILY_LABELS = {
    "mvd": "МВД России",
    "nsk": "МВД России",
    "lmvd": "МВД России",
    "fssp": "ФССП России",
    "uvo": "Вневедомственная охрана Росгвардии",
    "soc": "Социальные организации",
    "fns": "ФНС России",
    "meria": "Мэрия Новосибирска",
    "sud": "Районные суды",
    "arbourt": "Арбитражный суд",
    "rosreestr": "Росреестр",
    "fsin": "ФСИН России",
    "voenkom": "Военный комиссариат",
}


class ReconciliationError(ValueError):
    """An input workbook does not contain the columns needed for reconciliation."""


def load_place_names():
    try:
        with open(PLACE_NAMES_PATH, "r", encoding="utf-8-sig") as source:
            return json.load(source)
    except (OSError, json.JSONDecodeError):
        return {}


def normalize_fio(value):
    text = str(value or "").strip().lower().replace("ё", "е")
    words = re.findall(r"[a-zа-я0-9]+", text)
    return " ".join(sorted(words))


def normalize_group(value):
    text = str(value or "").strip().upper().replace("Ё", "Е")
    text = re.sub(r"[‐‑‒–—−﹘－]", "-", text)
    text = re.sub(r"\s*-\s*", "-", text)
    text = re.sub(r"\s+", "", text)
    text = re.sub(r"^([А-ЯA-Z]+)-?(\d.*)$", r"\1-\2", text)
    return text


def _norm_header(value):
    return re.sub(r"[^a-zа-я0-9]+", "", str(value or "").lower().replace("ё", "е"))


def _cell_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def _header_kind(value):
    text = _norm_header(value)
    if "фио" in text or ("фамилия" in text and "имя" in text):
        return "fio"
    if "групп" in text:
        return "group"
    if "выбранноеместо" in text or "местопрактик" in text or "организац" in text:
        return "place"
    if "статус" in text:
        return "status"
    if "email" in text or "почт" in text:
        return "email"
    if "timestamp" in text or "время" in text or "дата" in text:
        return "timestamp"
    return None


def _find_header(raw, required, max_rows=35):
    for row_index in range(min(max_rows, len(raw))):
        columns = {}
        for column_index, value in enumerate(raw.iloc[row_index].tolist()):
            kind = _header_kind(value)
            if kind and kind not in columns:
                columns[kind] = column_index
        if required.issubset(columns):
            return row_index, columns
    return None, None


def _load_frame(path, sheet_name=None):
    try:
        return pd.read_excel(path, sheet_name=sheet_name, header=None, dtype=object)
    except Exception as exc:
        raise ReconciliationError(
            "Не удалось прочитать файл. Проверьте формат .xls/.xlsx и наличие поддержки .xls (xlrd)."
        ) from exc


def _read_students(path):
    try:
        book = pd.ExcelFile(path)
    except Exception as exc:
        raise ReconciliationError("Не удалось открыть список студентов из 1С.") from exc

    for sheet in book.sheet_names:
        raw = _load_frame(path, sheet)
        header_row, columns = _find_header(raw, {"fio", "group"})
        if header_row is None:
            continue

        students = []
        for _, row in raw.iloc[header_row + 1 :].iterrows():
            values = row.tolist()
            fio = _cell_text(values[columns["fio"]] if columns["fio"] < len(values) else "")
            group = _cell_text(values[columns["group"]] if columns["group"] < len(values) else "")
            fio_key = normalize_fio(fio)
            if not fio_key:
                continue
            students.append({"fio": fio, "fio_key": fio_key, "group": group, "group_key": normalize_group(group)})
        if students:
            return students

    raise ReconciliationError(
        "В файле 1С не найдены заголовки ФИО и группы. Убедитесь, что в таблице есть колонки «ФИО» и «Учебная группа»/«Группа»."
    )


def _read_applications(path):
    try:
        book = pd.ExcelFile(path)
    except Exception as exc:
        raise ReconciliationError("Не удалось открыть выгрузку заявок.") from exc

    sheet = next((name for name in book.sheet_names if name.strip().casefold() == "заявки"), book.sheet_names[0])
    raw = _load_frame(path, sheet)
    header_row, columns = _find_header(raw, {"fio", "group", "place"})
    if header_row is None:
        raise ReconciliationError(
            "В выгрузке заявок не найдены колонки ФИО, Группа и Выбранное место."
        )

    applications = []
    for _, row in raw.iloc[header_row + 1 :].iterrows():
        values = row.tolist()
        fio = _cell_text(values[columns["fio"]] if columns["fio"] < len(values) else "")
        if not normalize_fio(fio):
            continue
        group = _cell_text(values[columns["group"]] if columns["group"] < len(values) else "")
        place = _cell_text(values[columns["place"]] if columns["place"] < len(values) else "")
        applications.append({"fio": fio, "fio_key": normalize_fio(fio), "group": group, "group_key": normalize_group(group), "place_code": place})
    return applications


def _place_info(code, place_names):
    key = str(code or "").strip()
    name = place_names.get(key)
    prefix = key.rsplit("_", 1)[0].lower() if "_" in key else ""
    family = FAMILY_LABELS.get(prefix, f"Другие организации ({prefix})" if prefix else "Другие организации")
    return {"code": key or "—", "name": name or (f"Неизвестный код: {key}" if key else "Место не указано"), "family": family, "unknown": bool(key and not name)}


def reconcile(student_path, applications_path, practice_name=None):
    students = _read_students(student_path)
    applications = _read_applications(applications_path)
    place_names = load_place_names()

    groups = defaultdict(list)
    by_name = defaultdict(list)
    for index, student in enumerate(students):
        student["index"] = index
        groups[student["group_key"]].append(student)
        by_name[student["fio_key"]].append(student)

    submitted_ids = set()
    matched_apps = []
    issues = []
    for application in applications:
        candidates = by_name.get(application["fio_key"], [])
        student = None
        if application["group_key"]:
            same_group = [item for item in candidates if item["group_key"] == application["group_key"]]
            if len(same_group) == 1:
                student = same_group[0]
            elif len(candidates) == 1:
                student = candidates[0]
        elif len(candidates) == 1:
            student = candidates[0]

        place = _place_info(application["place_code"], place_names)
        row = {**application, **place, "actual_group": student["group"] if student else "", "matched": bool(student), "group_error": False, "group_missing": not bool(application["group"])}

        if student:
            if student["index"] in submitted_ids:
                row["duplicate"] = True
                row["group_error"] = application["group_key"] != student["group_key"]
                row["issue"] = "Повторная заявка для студента"
                issues.append(row.copy())
            else:
                submitted_ids.add(student["index"])
                row["duplicate"] = False
                row["group_error"] = bool(application["group_key"] and application["group_key"] != student["group_key"])
                if row["group_error"]:
                    row["issue"] = f"Выбрана группа «{application['group'] or '—'}», фактическая группа «{student['group']}»"
                    issues.append(row.copy())
                if row["group_missing"]:
                    row["issue"] = "Группа не указана"
                    issues.append(row.copy())
                if place["unknown"]:
                    row["issue"] = f"Код организации требует обновления справочника: {place['code']}"
                    issues.append(row.copy())
                matched_apps.append(row)
        else:
            row["duplicate"] = False
            row["issue"] = "ФИО не найдено в списке 1С" if not candidates else "Неоднозначное совпадение ФИО"
            issues.append(row.copy())
            matched_apps.append(row)

    group_rows = []
    for group_key in sorted(groups):
        members = groups[group_key]
        submitted = sum(1 for item in members if item["index"] in submitted_ids)
        total = len(members)
        group_rows.append({"group": members[0]["group"] or "Группа не указана", "total": total, "submitted": submitted, "not_submitted": total - submitted, "submitted_pct": round(submitted * 100 / total, 1) if total else 0, "not_submitted_pct": round((total - submitted) * 100 / total, 1) if total else 0})

    not_submitted = [item for item in students if item["index"] not in submitted_ids]
    organization_totals = defaultdict(lambda: {"count": 0, "places": defaultdict(int)})
    for row in matched_apps:
        if not row["matched"] or row.get("duplicate"):
            continue
        organization_totals[row["family"]]["count"] += 1
        organization_totals[row["family"]]["places"][row["name"]] += 1
    organizations = []
    for family, data in sorted(organization_totals.items(), key=lambda item: (-item[1]["count"], item[0])):
        organizations.append({"family": family, "count": data["count"], "places": [{"name": name, "count": count} for name, count in sorted(data["places"].items(), key=lambda item: (-item[1], item[0]))]})

    return {
        "practice_name": practice_name or os.path.splitext(os.path.basename(applications_path))[0],
        "generated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "groups": group_rows,
        "total": len(students),
        "submitted": len(submitted_ids),
        "not_submitted": len(not_submitted),
        "submitted_pct": round(len(submitted_ids) * 100 / len(students), 1) if students else 0,
        "not_submitted_pct": round(len(not_submitted) * 100 / len(students), 1) if students else 0,
        "applications": matched_apps,
        "not_submitted_students": not_submitted,
        "organizations": organizations,
        "issues": issues,
    }


def _esc(value):
    return html.escape(str(value if value is not None else ""), quote=True)


def render_report(report, report_id):
    group_rows = "".join(
        f"<tr><td>{_esc(row['group'])}</td><td>{row['total']}</td><td>{row['submitted']}</td><td>{row['submitted_pct']:.1f}%</td><td>{row['not_submitted']}</td><td>{row['not_submitted_pct']:.1f}%</td></tr>"
        for row in report["groups"]
    )
    organization_rows = "".join(
        f"<tr class='family'><td>{_esc(org['family'])}</td><td>{org['count']}</td></tr>" + "".join(
            f"<tr><td class='ps-4'>{_esc(place['name'])}</td><td>{place['count']}</td></tr>" for place in org["places"]
        )
        for org in report["organizations"]
    ) or "<tr><td colspan='2'>Заявок с выбранным местом нет</td></tr>"
    applications = "".join(
        f"<tr class={'table-warning' if row['group_error'] or row['group_missing'] or row.get('unknown') else ''}><td>{_esc(row['actual_group'] or 'Не найден в 1С')}</td><td>{_esc(row['fio'])}</td><td>{_esc(row['family'])}</td><td>{_esc(row['name'])}</td><td>{_esc(row['group'] or 'Группа не указана')}</td><td>{_esc(row['issue'] if row.get('issue') else '—')}</td></tr>"
        for row in report["applications"]
    )
    missing = "".join(f"<tr><td>{_esc(row['group'])}</td><td>{_esc(row['fio'])}</td></tr>" for row in report["not_submitted_students"])
    issues = "".join(
        f"<tr><td>{_esc(row.get('actual_group') or row.get('group') or '—')}</td><td>{_esc(row['fio'])}</td><td>{_esc(row.get('issue',''))}</td><td>{_esc(row.get('code',''))}</td></tr>"
        for row in report["issues"]
    ) or "<tr><td colspan='4'>Ошибок и предупреждений нет</td></tr>"

    return f"""<!doctype html><html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>Сверка заявок | {_esc(report['practice_name'])}</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css"><style>
body{{background:#f4f6fa;color:#1f2937}} .top{{background:#741b28;color:white;padding:18px 0}} .card{{border:0;box-shadow:0 2px 10px #18223012;margin-bottom:18px}} .metric{{font-size:1.55rem;font-weight:700;color:#741b28}} .family td{{font-weight:700;background:#f8e9eb}} .table{{font-size:.92rem}} .section-title{{color:#741b28;font-weight:700}} @media print{{body{{background:white;font-size:10pt}} .no-print{{display:none!important}} .card{{box-shadow:none;border:1px solid #ddd;break-inside:avoid}} .table{{font-size:8pt}} h2{{font-size:18pt}} h4{{font-size:13pt}} .table-responsive{{overflow:visible}} .container{{max-width:none!important}}}}
</style></head><body><header class="top no-print"><div class="container d-flex justify-content-between align-items-center"><div><strong>Центр карьеры СибУПК</strong><div class="small opacity-75">Аналитика заявок на практику</div></div><div><a class="btn btn-outline-light btn-sm me-2" href="/">Генерация приказов</a><a class="btn btn-light btn-sm me-2" href="/applications">Новая сверка</a><button class="btn btn-light btn-sm" onclick="window.print()">Сохранить в PDF / печать</button><a class="btn btn-light btn-sm ms-2" href="/applications/export/{_esc(report_id)}.xlsx">Скачать Excel</a></div></div></header>
<main class="container py-4"><div class="d-flex justify-content-between align-items-start mb-3"><div><h2 class="mb-1">Отчёт по заявкам</h2><div class="text-muted">{_esc(report['practice_name'])} · сформирован {_esc(report['generated_at'])}</div></div><div class="no-print"><button class="btn btn-outline-secondary" onclick="window.print()">PDF / печать</button></div></div>
<div class="row g-3 mb-3"><div class="col-6 col-lg-3"><div class="card p-3"><div class="text-muted">Студентов в потоке</div><div class="metric">{report['total']}</div></div></div><div class="col-6 col-lg-3"><div class="card p-3"><div class="text-muted">Подали заявки</div><div class="metric">{report['submitted']} <small>({report['submitted_pct']:.1f}%)</small></div></div></div><div class="col-6 col-lg-3"><div class="card p-3"><div class="text-muted">Не подали</div><div class="metric">{report['not_submitted']} <small>({report['not_submitted_pct']:.1f}%)</small></div></div></div><div class="col-6 col-lg-3"><div class="card p-3"><div class="text-muted">Ошибки и замечания</div><div class="metric">{len(report['issues'])}</div></div></div></div>
<section class="card p-3"><h4 class="section-title">Сводка по группам</h4><div class="table-responsive"><table class="table table-striped table-bordered align-middle"><thead><tr><th>Группа</th><th>Всего</th><th>Подали</th><th>% подали</th><th>Не подали</th><th>% не подали</th></tr></thead><tbody>{group_rows}<tr class="fw-bold"><td>Весь поток</td><td>{report['total']}</td><td>{report['submitted']}</td><td>{report['submitted_pct']:.1f}%</td><td>{report['not_submitted']}</td><td>{report['not_submitted_pct']:.1f}%</td></tr></tbody></table></div></section>
<section class="card p-3"><h4 class="section-title">Распределение по организациям</h4><div class="table-responsive"><table class="table table-bordered"><thead><tr><th>Организация / подразделение</th><th>Студентов</th></tr></thead><tbody>{organization_rows}</tbody></table></div></section>
<section class="card p-3"><h4 class="section-title">Подали заявки</h4><div class="table-responsive"><table class="table table-sm table-striped table-bordered"><thead><tr><th>Фактическая группа</th><th>ФИО</th><th>Семейство</th><th>Организация</th><th>Выбранная группа</th><th>Замечание</th></tr></thead><tbody>{applications or '<tr><td colspan="6">Нет заявок</td></tr>'}</tbody></table></div></section>
<section class="card p-3"><h4 class="section-title">Не подали заявки</h4><div class="table-responsive"><table class="table table-sm table-striped table-bordered"><thead><tr><th>Группа</th><th>ФИО</th></tr></thead><tbody>{missing or '<tr><td colspan="2">Все студенты подали заявки</td></tr>'}</tbody></table></div></section>
<section class="card p-3"><h4 class="section-title">Ошибки и замечания</h4><div class="table-responsive"><table class="table table-sm table-bordered"><thead><tr><th>Фактическая/указанная группа</th><th>ФИО</th><th>Описание</th><th>Код</th></tr></thead><tbody>{issues}</tbody></table></div></section>
<p class="small text-muted">Проценты рассчитаны от количества студентов в соответствующей группе 1С. Ошибочно указанная группа не меняет фактическую группу студента.</p></main></body></html>"""


def build_excel(report):
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Сводка"
    summary.append(["Отчёт по заявкам на практику", report["practice_name"]])
    summary.append(["Дата формирования", report["generated_at"]])
    summary.append([])
    summary.append(["Группа", "Всего", "Подали", "% подали", "Не подали", "% не подали"])
    for row in report["groups"]:
        summary.append([row["group"], row["total"], row["submitted"], row["submitted_pct"] / 100, row["not_submitted"], row["not_submitted_pct"] / 100])
    summary.append(["Весь поток", report["total"], report["submitted"], report["submitted_pct"] / 100, report["not_submitted"], report["not_submitted_pct"] / 100])
    summary.append([])
    summary.append(["Организация / подразделение", "Студентов"])
    for organization in report["organizations"]:
        summary.append([organization["family"], organization["count"]])
        for place in organization["places"]:
            summary.append(["  " + place["name"], place["count"]])

    submitted = workbook.create_sheet("Подали")
    submitted.append(["Фактическая группа", "ФИО", "Семейство организаций", "Организация / подразделение", "Код", "Группа в заявке", "Замечание"])
    for row in report["applications"]:
        if row["matched"]:
            note = row.get("issue", "")
            submitted.append([row["actual_group"], row["fio"], row["family"], row["name"], row["code"], row["group"] or "Группа не указана", note])

    missing = workbook.create_sheet("Не подали")
    missing.append(["Группа", "ФИО"])
    for row in report["not_submitted_students"]:
        missing.append([row["group"], row["fio"]])

    errors = workbook.create_sheet("Ошибки")
    errors.append(["Фактическая группа", "ФИО из заявки", "Группа в заявке", "Место", "Код", "Описание"])
    for row in report["issues"]:
        errors.append([row.get("actual_group", ""), row.get("fio", ""), row.get("group", ""), row.get("name", ""), row.get("code", ""), row.get("issue", "")])

    header_fill = PatternFill("solid", fgColor="8B1E2D")
    for sheet in workbook.worksheets:
        sheet.freeze_panes = "A5" if sheet.title == "Сводка" else "A2"
        sheet.auto_filter.ref = sheet.dimensions if sheet.max_row > 1 else "A1:A1"
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
        header_row = 4 if sheet.title == "Сводка" else 1
        if sheet.title == "Сводка":
            for cell in sheet[4]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = header_fill
            for cell in sheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = header_fill
            for row_index in range(5, 5 + len(report["groups"]) + 1):
                sheet.cell(row_index, 4).number_format = "0.0%"
                sheet.cell(row_index, 6).number_format = "0.0%"
        for column_cells in sheet.columns:
            max_length = min(max((len(str(cell.value or "")) for cell in column_cells), default=8), 52)
            sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = max(12, max_length + 2)
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output

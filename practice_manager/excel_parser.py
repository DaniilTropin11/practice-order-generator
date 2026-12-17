import re
import pandas as pd
from personnel_config import load_personnel

def parse_memo_excel(file_path: str) -> dict:
    personnel = load_personnel()
    df = pd.read_excel(file_path, header=None)

    # 1. Поиск преамбулы (основного абзаца)
    preamble = ""
    for r in range(4, min(16, len(df))):
        val = " ".join([str(v) for v in df.iloc[r].dropna().values])
        if "В соответствии" in val or "прошу направить" in val:
            preamble = val
            break

    # Учебный год
    m_year = re.search(r"на\s+(\d{4}/\d{4})\s+учебный", preamble)
    academic_year = m_year.group(1) if m_year else "2026/2027"

    # Кафедра (учитываем запятые внутри названия кафедры)
    m_dep = re.search(r"направить\s+на\s+(кафедру\s+.*?)\s+для\s+прохождения", preamble, re.IGNORECASE)
    if m_dep:
        dep_raw = m_dep.group(1).strip()
        dep_gen = "кафедры " + dep_raw[8:] if dep_raw.lower().startswith("кафедру") else dep_raw
        dep_nom = "Кафедра " + dep_raw[8:] if dep_raw.lower().startswith("кафедру") else dep_raw
    else:
        # Резервный поиск по ячейкам шапки
        dep_gen = "кафедры педагогики, психологии и социологии"
        dep_nom = "Кафедра педагогики, психологии и социологии"
        for r in range(min(5, len(df))):
            val = " ".join([str(v) for v in df.iloc[r].dropna().values])
            if "кафедр" in val.lower():
                clean_val = val.replace("\n", " ").strip()
                dep_gen = "кафедры " + clean_val[8:] if clean_val.lower().startswith("кафедра") else clean_val
                dep_nom = clean_val.capitalize()
                break

    # Специальность и профиль
    m_spec = re.search(r"программы\s+([0-9]{2}\.[0-9]{2}\.[0-9]{2}\s+[^,\n]+?),\s*направленность\s*\((?:профиль)?\):\s*([^«\n]+?)\s*«", preamble)
    if m_spec:
        specialty = m_spec.group(1).strip()
        profile = m_spec.group(2).strip()
    else:
        specialty = "44.03.02 Психолого-педагогическое образование"
        profile = "Психология и педагогика в социальной сфере"

    # Вид практики
    m_prac = re.search(r"«([^»]+)»", preamble)
    practice_name = m_prac.group(1).strip() if m_prac else "Технологическая практика"

    # Курс
    m_course = re.search(r"обучающихся\s+(\d+)\s+курса", preamble)
    course = m_course.group(1) if m_course else "2"

    # Форма обучения и Факультет
    m_form = re.search(r"курса\s+(.+?)\s+([а-яА-ЯёЁ\-]+ского\s+факультета)", preamble)
    if m_form:
        study_form = m_form.group(1).strip()
        if study_form.count("дистанционных") > 1:
            study_form = "заочной формы обучения (с применением дистанционных образовательных технологий)"
        faculty = m_form.group(2).strip()
    else:
        study_form = "заочной формы обучения (с применением дистанционных образовательных технологий)"
        faculty = "торгово-технологического факультета"

    # Группа
    m_grp = re.search(r"группы\s+([0-9а-яА-Яa-zA-Z\-_]+)", preamble)
    group_code = m_grp.group(1).strip() if m_grp else "DEMO-GROUP-01"

    # Сроки проведения практики (поддерживает и 1 период, и список через запятую)
    m_dates = re.search(r"группы\s+[0-9а-яА-Яa-zA-Z\-_]+\s+(с\s+\d{2}\.\d{2}\.\d{4}.*?)\s+и\s+назначить", preamble)
    if m_dates:
        dates_text = m_dates.group(1).strip()
    else:
        # Резервный поиск
        m_simple_dates = re.search(r"(с\s*\d{2}\.\d{2}\.\d{4}\s*(?:по|-)\s*\d{2}\.\d{2}\.\d{4})", preamble)
        dates_text = m_simple_dates.group(1) if m_simple_dates else "с 01.09.2026 г. по 10.06.2027 г."

    # 2. Список студентов
    start_row = 14
    for r in range(10, min(22, len(df))):
        val = " ".join([str(v) for v in df.iloc[r].dropna().values])
        if "ФИО" in val and "Шифр" in val:
            start_row = r + 1
            break

    students = []
    for r in range(start_row, len(df)):
        row = df.iloc[r]
        val_first = str(row[1]) if len(row) > 1 else ""
        if pd.isna(row[1]) or any(w in val_first for w in ["Заведующий", "СОГЛАСОВАНО", "И.о."]):
            break

        name = str(row[2]).strip() if len(row) > 2 and not pd.isna(row[2]) else ""
        code = str(row[3]).strip() if len(row) > 3 and not pd.isna(row[3]) else ""
        sup = str(row[4]).strip() if len(row) > 4 and not pd.isna(row[4]) else ""

        if name and code and name.lower() != "фио":
            students.append({
                "full_name": name,
                "record_book": code,
                "place": "",
                "supervisor": sup
            })

    # Определение проректора-декана по факультету
    fac_lower = faculty.lower()
    if "торгов" in fac_lower or "технолог" in fac_lower:
        prorector_faculty_title_1 = "Проректор по торгово-технологическому образованию"
        prorector_faculty_title_2 = " - декан торгово-технологического факультета"
        prorector_faculty_name = personnel['faculty_names']['trade']
        decanat_name = "Деканат торгово-технологического факультета"
    elif "эконом" in fac_lower or "управлен" in fac_lower:
        prorector_faculty_title_1 = "Проректор по экономическому образованию"
        prorector_faculty_title_2 = " - декан факультета экономики и управления"
        prorector_faculty_name = personnel['faculty_names']['econ']
        decanat_name = "Деканат факультета экономики и управления"
    else:
        prorector_faculty_title_1 = "Проректор по юридическому образованию"
        prorector_faculty_title_2 = " - декан юридического факультета"
        prorector_faculty_name = personnel['faculty_names']['law']
        decanat_name = "Деканат юридического факультета"

    return {
        "academic_year": academic_year,
        "department_gen": dep_gen,
        "department_nom": dep_nom,
        "specialty": specialty,
        "profile": profile,
        "practice_name": practice_name,
        "course": course,
        "study_form": study_form,
        "faculty": faculty,
        "group_code": group_code,
        "dates_text": dates_text,
        "prorector_faculty_title_1": prorector_faculty_title_1,
        "prorector_faculty_title_2": prorector_faculty_title_2,
        "prorector_faculty_name": prorector_faculty_name,
        "decanat_name": decanat_name,
        "students": students
    }
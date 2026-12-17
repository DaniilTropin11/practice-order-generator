import docx
from copy import deepcopy

def generate_order(template_path: str, output_path: str, data: dict):
    doc = docx.Document(template_path)
    
    mapping = {
        "{{ order.date }}": data["order"]["date"],
        "{{ order.number }}": data["order"]["number"],
        "{{ practice.academic_year }}": data["practice"]["academic_year"],
        "{{ practice.name }}": data["practice"]["name"],
        "{{ practice.start_date }}": data["practice"]["start_date"],
        "{{ practice.end_date }}": data["practice"]["end_date"],
        "{{ group.course }}": str(data["group"]["course"]),
        "{{ group.study_form }}": data["group"]["study_form"],
        "{{ group.faculty }}": data["group"]["faculty"],
        "{{ group.code }}": data["group"]["code"],
        "{{ group.specialty_code }}": data["group"]["specialty_code"],
        "{{ group.specialty_name }}": data["group"]["specialty_name"],
        "{{ group.profile }}": data["group"]["profile"],
        "{{ group.department }}": data["group"]["department"],
        "{{ memo.reference }}": data["memo"]["reference"],
    }
    
    # 1. Замена переменных в тексте
    for p in doc.paragraphs:
        for placeholder, val in mapping.items():
            if placeholder in p.text:
                p.text = p.text.replace(placeholder, str(val))
                
    # 2. Заполнение таблицы студентов
    if len(doc.tables) > 1:
        table = doc.tables[1]
        template_row = table.rows[1] if len(table.rows) > 1 else None
        
        if template_row:
            for idx, st in enumerate(data["students"], start=1):
                if idx == 1:
                    row = template_row
                else:
                    new_tr = deepcopy(template_row._tr)
                    table._tbl.append(new_tr)
                    row = table.rows[-1]
                    
                row.cells[0].text = str(idx)
                row.cells[1].text = st.get("full_name", "")
                row.cells[2].text = st.get("record_book", "")
                row.cells[3].text = st.get("place", "")
                row.cells[4].text = st.get("supervisor", "")
                
    doc.save(output_path)
    return output_path
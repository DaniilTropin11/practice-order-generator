import sqlite3

def get_db():
    conn = sqlite3.connect("chronology.db")
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cur = conn.cursor()
    
    # Таблица групп
    cur.execute('''
    CREATE TABLE IF NOT EXISTS groups (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT UNIQUE,
        faculty TEXT,
        specialty_code TEXT,
        specialty_name TEXT,
        profile TEXT,
        course INTEGER,
        study_form TEXT,
        department TEXT
    )''')
    
    # Таблица практик (хронология)
    cur.execute('''
    CREATE TABLE IF NOT EXISTS group_practices (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        group_id INTEGER,
        practice_name TEXT,
        start_date TEXT,
        end_date TEXT,
        academic_year TEXT,
        memo_number TEXT DEFAULT 'б/н',
        memo_date TEXT,
        order_number TEXT,
        order_date TEXT,
        status TEXT DEFAULT 'Запланирована',
        FOREIGN KEY(group_id) REFERENCES groups(id)
    )''')
    
    # Таблица студентов
    cur.execute('''
    CREATE TABLE IF NOT EXISTS students (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        group_id INTEGER,
        full_name TEXT,
        record_book TEXT,
        FOREIGN KEY(group_id) REFERENCES groups(id)
    )''')
    
    # Добавим тестовую группу 4ЮБ-311-УГ-ДО (если её ещё нет)
    cur.execute("SELECT id FROM groups WHERE code = '4ЮБ-311-УГ-ДО'")
    if not cur.fetchone():
        cur.execute('''
        INSERT INTO groups (code, faculty, specialty_code, specialty_name, profile, course, study_form, department)
        VALUES ('4ЮБ-311-УГ-ДО', 'юридического факультета', '40.03.01', 'Юриспруденция', 'Уголовно-правовая', 4, 'заочной формы обучения (с применением дистанционных образовательных технологий)', 'уголовного права, процесса и криминалистики')
        ''')
        group_id = cur.lastrowid
        
        # Добавим практику из графика
        cur.execute('''
        INSERT INTO group_practices (group_id, practice_name, start_date, end_date, academic_year, status)
        VALUES (?, 'Преддипломная практика', '02.10.2026', '29.10.2026', '2026/2027', 'Запланирована')
        ''', (group_id,))
        
        # Добавим тестовых студентов
        test_students = [
            ("АБРАМУК Анастасия Сергеевна", "ЮБ-З-13-23-001"),
            ("АВДЕЕВА Виктория Викторовна", "ЮБ-З-20-23-009"),
            ("АВДЮКОВА Марина Алексеевна", "ЮБ-З-09-23-050")
        ]
        for name, rbook in test_students:
            cur.execute("INSERT INTO students (group_id, full_name, record_book) VALUES (?, ?, ?)", (group_id, name, rbook))
            
    conn.commit()
    conn.close()

if __name__ == "__main__":
    init_db()
    print("База данных успешно создана и заполнена тестовыми данными!")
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
    
    # Добавим тестовую группу DEMO-GROUP-01 (если её ещё нет)
    cur.execute("SELECT id FROM groups WHERE code = 'DEMO-GROUP-01'")
    if not cur.fetchone():
        cur.execute('''
        INSERT INTO groups (code, faculty, specialty_code, specialty_name, profile, course, study_form, department)
        VALUES ('DEMO-GROUP-01', 'юридического факультета', '40.03.01', 'Юриспруденция', 'Уголовно-правовая', 4, 'заочной формы обучения (с применением дистанционных образовательных технологий)', 'уголовного права, процесса и криминалистики')
        ''')
        group_id = cur.lastrowid
        
        # Добавим практику из графика
        cur.execute('''
        INSERT INTO group_practices (group_id, practice_name, start_date, end_date, academic_year, status)
        VALUES (?, 'Преддипломная практика', '02.10.2026', '29.10.2026', '2026/2027', 'Запланирована')
        ''', (group_id,))
        
        # Добавим тестовых студентов
        test_students = [
            ("Тестовый Студент Один", "DEMO-0001"),
            ("Тестовый Студент Два", "DEMO-0002"),
            ("Тестовый Студент Три", "DEMO-0003")
        ]
        for name, rbook in test_students:
            cur.execute("INSERT INTO students (group_id, full_name, record_book) VALUES (?, ?, ?)", (group_id, name, rbook))
            
    conn.commit()
    conn.close()

if __name__ == "__main__":
    init_db()
    print("База данных успешно создана и заполнена тестовыми данными!")
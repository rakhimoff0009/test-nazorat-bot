"""
Ma'lumotlar bazasi bilan ishlash uchun barcha funksiyalar shu yerda.
SQLite ishlatilmoqda — alohida server o'rnatish shart emas, fayl sifatida saqlanadi.
"""
import sqlite3
from datetime import date, datetime

DB_NAME = "school_bot.db"


def get_conn():
    conn = sqlite3.connect(DB_NAME, timeout=30, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Bot birinchi marta ishga tushganda jadvallarni yaratadi."""
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("PRAGMA journal_mode=WAL;")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS students (
        user_id INTEGER PRIMARY KEY,
        group_number TEXT NOT NULL,
        full_name TEXT NOT NULL,
        passport TEXT NOT NULL,
        registered_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS tests (
        test_id INTEGER PRIMARY KEY AUTOINCREMENT,
        group_number TEXT NOT NULL,
        test_date TEXT NOT NULL,
        test_type TEXT NOT NULL DEFAULT 'yakuniy',
        title TEXT NOT NULL,
        subject TEXT DEFAULT '',
        start_time TEXT DEFAULT '00:00',
        end_time TEXT DEFAULT '23:59',
        start_date TEXT DEFAULT '',
        end_date TEXT DEFAULT '',
        is_active INTEGER DEFAULT 1,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # Eski bazalarda yangi ustunlar bo'lmasa, qo'shamiz
    for col, default in [
        ("start_time", "'00:00'"),
        ("end_time", "'23:59'"),
        ("start_date", "''"),
        ("end_date", "''"),
        ("subject", "''"),
        ("test_type", "'yakuniy'"),
    ]:
        try:
            cur.execute(f"SELECT {col} FROM tests LIMIT 1")
        except sqlite3.Error:
            cur.execute(f"ALTER TABLE tests ADD COLUMN {col} TEXT DEFAULT {default}")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS questions (
        question_id INTEGER PRIMARY KEY AUTOINCREMENT,
        test_id INTEGER NOT NULL,
        question_text TEXT NOT NULL,
        option_a TEXT NOT NULL,
        option_b TEXT NOT NULL,
        option_c TEXT NOT NULL,
        option_d TEXT NOT NULL,
        correct_option TEXT NOT NULL,
        FOREIGN KEY(test_id) REFERENCES tests(test_id)
    )
    """)

    cur.execute("""
    CREATE TABLE IF NOT EXISTS results (
        result_id INTEGER PRIMARY KEY AUTOINCREMENT,
        test_id INTEGER NOT NULL,
        user_id INTEGER NOT NULL,
        correct_count INTEGER NOT NULL,
        total_count INTEGER NOT NULL,
        finished_at TEXT DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(test_id, user_id)
    )
    """)

    conn.commit()
    conn.close()


# ─────────────── O'QUVCHI FUNKSIYALARI ───────────────

def is_registered(user_id: int) -> bool:
    conn = get_conn()
    row = conn.execute("SELECT 1 FROM students WHERE user_id = ?", (user_id,)).fetchone()
    conn.close()
    return row is not None


def register_student(user_id: int, group_number: str, full_name: str, passport: str):
    conn = get_conn()
    conn.execute(
        "INSERT OR REPLACE INTO students (user_id, group_number, full_name, passport) VALUES (?, ?, ?, ?)",
        (user_id, group_number, full_name, passport),
    )
    conn.commit()
    conn.close()


def get_student(user_id: int):
    conn = get_conn()
    row = conn.execute("SELECT * FROM students WHERE user_id = ?", (user_id,)).fetchone()
    conn.close()
    return row


def get_students_by_group(group_number: str):
    """Guruh o'quvchilarini qaytaradi — bildirishnoma yuborish uchun."""
    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM students WHERE group_number = ?", (group_number,)
    ).fetchall()
    conn.close()
    return rows


def get_student_results(user_id: int):
    conn = get_conn()
    rows = conn.execute(
        """SELECT r.*, t.title, t.group_number, t.test_date, t.subject
           FROM results r
           JOIN tests t ON r.test_id = t.test_id
           WHERE r.user_id = ?
           ORDER BY r.finished_at DESC""",
        (user_id,),
    ).fetchall()
    conn.close()
    return rows


def get_student_stats(user_id: int):
    rows = get_student_results(user_id)
    if not rows:
        return {"tests_taken": 0, "avg_percent": 0, "best_percent": 0, "last_percent": 0}
    percents = [round((r["correct_count"] / r["total_count"]) * 100) for r in rows]
    return {
        "tests_taken": len(rows),
        "avg_percent": round(sum(percents) / len(percents)),
        "best_percent": max(percents),
        "last_percent": percents[0],
    }


def get_group_stats(group_name: str):
    conn = get_conn()
    rows = conn.execute(
        """SELECT r.correct_count, r.total_count, s.full_name
           FROM results r
           JOIN students s ON r.user_id = s.user_id
           WHERE s.group_number = ?""",
        (group_name,),
    ).fetchall()
    students_count = len(conn.execute(
        "SELECT 1 FROM students WHERE group_number = ?", (group_name,)
    ).fetchall())
    conn.close()
    if not rows:
        return {"total_students": students_count, "avg_percent": 0,
                "best_percent": 0, "worst_percent": 0, "not_done": students_count}
    percents = [round((r["correct_count"] / r["total_count"]) * 100) for r in rows]
    return {
        "total_students": students_count,
        "avg_percent": round(sum(percents) / len(percents)),
        "best_percent": max(percents),
        "worst_percent": min(percents),
        "not_done": max(0, students_count - len(rows)),
    }


# ─────────────── TEST FUNKSIYALARI ───────────────

def create_test(
    group_number: str,
    title: str,
    subject: str = "",
    test_type: str = "yakuniy",
    start_date: str = "",
    end_date: str = "",
    start_time: str = "00:00",
    end_time: str = "23:59",
) -> int:
    # Eski kod bilan moslik uchun test_date ham saqlaymiz
    test_date = start_date if start_date else date.today().isoformat()
    conn = get_conn()
    cur = conn.execute(
        """INSERT INTO tests
           (group_number, test_date, test_type, title, subject, start_date, end_date, start_time, end_time)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (group_number, test_date, test_type, title, subject,
         start_date, end_date, start_time, end_time),
    )
    conn.commit()
    test_id = cur.lastrowid
    conn.close()
    return test_id


def add_question(test_id: int, question_text: str, a: str, b: str, c: str, d: str, correct: str):
    conn = get_conn()
    conn.execute(
        """INSERT INTO questions
           (test_id, question_text, option_a, option_b, option_c, option_d, correct_option)
           VALUES (?, ?, ?, ?, ?, ?, ?)""",
        (test_id, question_text, a, b, c, d, correct.upper()),
    )
    conn.commit()
    conn.close()


def get_questions(test_id: int):
    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM questions WHERE test_id = ? ORDER BY question_id", (test_id,)
    ).fetchall()
    conn.close()
    return rows


def get_active_test_for_group(group_number: str, test_date: str = None, current_datetime: datetime = None):
    """Guruh uchun hozirgi vaqtda faol bo'lgan bitta testni qaytaradi."""
    if current_datetime is None:
        current_datetime = datetime.now()

    now_date = current_datetime.strftime("%Y-%m-%d")
    now_time = current_datetime.strftime("%H:%M")

    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM tests WHERE group_number = ? AND is_active = 1 ORDER BY created_at DESC",
        (group_number,),
    ).fetchall()
    conn.close()

    for row in rows:
        s_date = (row["start_date"] or row["test_date"] or "").strip()
        e_date = (row["end_date"] or row["test_date"] or "").strip()
        s_time = (row["start_time"] or "00:00").strip()
        e_time = (row["end_time"] or "23:59").strip()

        # Vaqt oralig'ini tekshirish
        start_dt = f"{s_date} {s_time}" if s_date else f"0000-00-00 {s_time}"
        end_dt = f"{e_date} {e_time}" if e_date else f"9999-12-31 {e_time}"
        now_dt = f"{now_date} {now_time}"

        if start_dt <= now_dt <= end_dt:
            return row
    return None


def get_active_tests_list_for_group(group_number: str, current_datetime: datetime = None):
    """O'quvchi uchun faol testlar ro'yxatini qaytaradi (topshiriqlar bo'limi)."""
    if current_datetime is None:
        current_datetime = datetime.now()

    now_date = current_datetime.strftime("%Y-%m-%d")
    now_time = current_datetime.strftime("%H:%M")
    now_dt = f"{now_date} {now_time}"

    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM tests WHERE group_number = ? AND is_active = 1 ORDER BY created_at DESC",
        (group_number,),
    ).fetchall()
    conn.close()

    active = []
    for row in rows:
        s_date = (row["start_date"] or row["test_date"] or "").strip()
        e_date = (row["end_date"] or row["test_date"] or "").strip()
        s_time = (row["start_time"] or "00:00").strip()
        e_time = (row["end_time"] or "23:59").strip()

        start_dt = f"{s_date} {s_time}" if s_date else f"0000-00-00 {s_time}"
        end_dt = f"{e_date} {e_time}" if e_date else f"9999-12-31 {e_time}"

        if start_dt <= now_dt <= end_dt:
            active.append(row)

    return active


def get_all_recent_tests(limit: int = 15):
    """Admin uchun oxirgi testlar ro'yxati."""
    conn = get_conn()
    rows = conn.execute(
        "SELECT * FROM tests ORDER BY created_at DESC LIMIT ?", (limit,)
    ).fetchall()
    conn.close()
    return rows


def get_test(test_id: int):
    conn = get_conn()
    row = conn.execute("SELECT * FROM tests WHERE test_id = ?", (test_id,)).fetchone()
    conn.close()
    return row


def get_test_result_count(test_id: int) -> int:
    conn = get_conn()
    row = conn.execute(
        "SELECT COUNT(*) as cnt FROM results WHERE test_id = ?", (test_id,)
    ).fetchone()
    conn.close()
    return row["cnt"] if row else 0


def has_taken_test(test_id: int, user_id: int) -> bool:
    conn = get_conn()
    row = conn.execute(
        "SELECT 1 FROM results WHERE test_id = ? AND user_id = ?", (test_id, user_id)
    ).fetchone()
    conn.close()
    return row is not None


def save_result(test_id: int, user_id: int, correct_count: int, total_count: int):
    conn = get_conn()
    conn.execute(
        "INSERT OR REPLACE INTO results (test_id, user_id, correct_count, total_count) VALUES (?, ?, ?, ?)",
        (test_id, user_id, correct_count, total_count),
    )
    conn.commit()
    conn.close()


def get_results_for_test(test_id: int):
    conn = get_conn()
    rows = conn.execute(
        """SELECT r.*, s.full_name, s.group_number, s.passport
           FROM results r JOIN students s ON r.user_id = s.user_id
           WHERE r.test_id = ? ORDER BY r.correct_count DESC""",
        (test_id,),
    ).fetchall()
    conn.close()
    return rows


def get_leaderboard_for_test(test_id: int, limit: int = 5):
    """Test bo'yicha eng yaxshi 5 o'quvchi."""
    conn = get_conn()
    rows = conn.execute(
        """SELECT r.correct_count, r.total_count, s.full_name
           FROM results r JOIN students s ON r.user_id = s.user_id
           WHERE r.test_id = ?
           ORDER BY r.correct_count DESC LIMIT ?""",
        (test_id, limit),
    ).fetchall()
    conn.close()
    return rows


def deactivate_test(test_id: int):
    conn = get_conn()
    conn.execute("UPDATE tests SET is_active = 0 WHERE test_id = ?", (test_id,))
    conn.commit()
    conn.close()


def get_students_count(group_number: str = None) -> int:
    conn = get_conn()
    if group_number:
        row = conn.execute(
            "SELECT COUNT(*) as cnt FROM students WHERE group_number = ?", (group_number,)
        ).fetchone()
    else:
        row = conn.execute("SELECT COUNT(*) as cnt FROM students").fetchone()
    conn.close()
    return row["cnt"] if row else 0

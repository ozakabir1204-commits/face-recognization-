import sqlite3

DB_PATH = "faces.db"

def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    cur.execute("""
    CREATE TABLE IF NOT EXISTS people (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        student_class TEXT,
        dob TEXT,              -- YYYY-MM-DD
        phone TEXT,
        email TEXT,
        notes TEXT,
        image_path TEXT,       -- stored file path
        encoding BLOB NOT NULL -- 128-d face embedding stored as bytes
    )
    """)

    cur.execute("CREATE INDEX IF NOT EXISTS idx_people_name ON people(name)")
    conn.commit()
    conn.close()
    print(f"✅ Database initialized at {DB_PATH}")

if __name__ == "__main__":
    init_db()

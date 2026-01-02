# enroll.py — AOIT Face Attendance (Nice GUI + Permanent Header Banner + No Duplicate Students)
# ------------------------------------------------------------------------------------------
# ✅ Permanent header image banner (NAF / AOIT)
# ✅ Clean compact GUI (3 columns)
# ✅ Live camera preview + auto attendance
# ✅ No blinking name box (overlay cache)
# ✅ Students table + Today Present table
# ✅ Import roster CSV (Excel) + Export today's attendance CSV (Excel)
# ✅ SQLite database
# ✅ Prevent duplicate students (UNIQUE key)
#
# INSTALL:
#   pip install opencv-python face_recognition pillow
#
# IMPORTANT (Header Image):
#   Put your banner image in the SAME folder as this file and name it:
#       header.png
#   (You can also set HEADER_IMAGE_PATH below.)
#
# CSV Import format (header required):
#   Name,DOB,Class/Section,Advisory,ImagePath
#   John Doe,01/15/2010,2nd period,Oza,/path/to/john.jpg
#
# Notes:
# - Attendance prevents duplicates per (student_id, date).
# - Student duplicates prevented by UNIQUE(name, dob, student_class, advisory).
# - Existing old duplicates can be cleaned with "Tools > Cleanup Duplicates" button in app.

import os
import time
import csv
import hashlib
import sqlite3
import pickle
import threading
from datetime import datetime, date
from dataclasses import dataclass
from typing import Optional, List, Tuple

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import cv2
import face_recognition
from PIL import Image, ImageTk


APP_TITLE = "AOIT Face Attendance"
DB_FILE = "attendance.db"
CAPTURE_DIR = "captures"

# Put your provided banner image as header.png in same folder as this file
HEADER_IMAGE_PATH = "header.png"   # change if you want another filename
HEADER_HEIGHT_PX = 90              # banner height in UI

# Face recognition settings (performance vs accuracy)
FACE_TOLERANCE = 0.45
FRAME_EVERY_N = 2
DETECT_SCALE = 0.25
COOLDOWN_SECONDS = 10

# Overlay cache so name/box doesn't blink
OVERLAY_HOLD_SECONDS = 0.8

# Camera update interval (ms)
UI_FRAME_MS = 40


# ------------------------- DATA TYPES -------------------------
@dataclass
class Student:
    id: int
    name: str
    dob: str
    student_class: str
    advisory: str
    image_path: str
    image_hash: str
    encoding: Optional[object]


# ------------------------- UTILS -------------------------
def app_now() -> datetime:
    return datetime.now()


def today_str() -> str:
    return date.today().isoformat()  # YYYY-MM-DD


def ensure_dirs() -> None:
    os.makedirs(CAPTURE_DIR, exist_ok=True)


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def serialize_encoding(enc) -> bytes:
    return pickle.dumps(enc)


def deserialize_encoding(blob: Optional[bytes]):
    if not blob:
        return None
    try:
        return pickle.loads(blob)
    except Exception:
        return None


# ------------------------- DB -------------------------
def db_connect() -> sqlite3.Connection:
    con = sqlite3.connect(DB_FILE)
    con.execute("PRAGMA journal_mode=WAL;")
    con.execute("PRAGMA foreign_keys=ON;")
    return con


def db_init() -> None:
    con = db_connect()
    cur = con.cursor()

    # Students table: ID is primary key; UNIQUE prevents duplicates
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            dob TEXT NOT NULL,
            student_class TEXT NOT NULL,
            advisory TEXT NOT NULL,
            image_path TEXT DEFAULT '',
            image_hash TEXT DEFAULT '',
            encoding BLOB,
            created_at TEXT NOT NULL,
            UNIQUE(name, dob, student_class, advisory)
        );
        """
    )

    # Attendance table: one check-in per student per date
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            date TEXT NOT NULL,
            time TEXT NOT NULL,
            ts TEXT NOT NULL,
            FOREIGN KEY(student_id) REFERENCES students(id) ON DELETE CASCADE,
            UNIQUE(student_id, date)
        );
        """
    )

    con.commit()
    con.close()


def db_cleanup_duplicates_keep_latest() -> int:
    """Remove duplicate students based on UNIQUE columns, keep latest (max id). Returns deleted rows count."""
    con = db_connect()
    cur = con.cursor()

    # Count duplicates before
    cur.execute("""
        SELECT COUNT(*) FROM students
        WHERE id NOT IN (
          SELECT MAX(id) FROM students GROUP BY name, dob, student_class, advisory
        );
    """)
    to_delete = int(cur.fetchone()[0])

    # Delete older duplicates (keep latest id per group)
    cur.execute("""
        DELETE FROM students
        WHERE id NOT IN (
          SELECT MAX(id) FROM students GROUP BY name, dob, student_class, advisory
        );
    """)
    con.commit()
    con.close()
    return to_delete


def db_load_students() -> List[Student]:
    con = db_connect()
    cur = con.cursor()
    cur.execute(
        """
        SELECT id, name, dob, student_class, advisory,
               COALESCE(image_path,''), COALESCE(image_hash,''), encoding
        FROM students
        ORDER BY id DESC
        """
    )
    rows = cur.fetchall()
    con.close()

    out: List[Student] = []
    for r in rows:
        out.append(
            Student(
                id=r[0],
                name=r[1],
                dob=r[2],
                student_class=r[3],
                advisory=r[4],
                image_path=r[5] or "",
                image_hash=r[6] or "",
                encoding=deserialize_encoding(r[7]),
            )
        )
    return out


def db_get_student_id(name: str, dob: str, cls: str, adv: str) -> Optional[int]:
    con = db_connect()
    cur = con.cursor()
    cur.execute(
        """
        SELECT id FROM students
        WHERE name=? AND dob=? AND student_class=? AND advisory=?
        """,
        (name, dob, cls, adv),
    )
    row = cur.fetchone()
    con.close()
    return int(row[0]) if row else None


def db_add_student(name, dob, cls, adv, image_path, image_hash, enc) -> Tuple[int, bool]:
    """
    Returns (student_id, created_new).
    If student already exists, returns existing id and created_new=False.
    """
    con = db_connect()
    cur = con.cursor()
    try:
        cur.execute(
            """
            INSERT INTO students (name, dob, student_class, advisory, image_path, image_hash, encoding, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                name.strip().lower(),
                dob.strip(),
                cls.strip(),
                adv.strip().lower(),
                image_path or "",
                image_hash or "",
                serialize_encoding(enc) if enc is not None else None,
                app_now().isoformat(timespec="seconds"),
            ),
        )
        con.commit()
        return int(cur.lastrowid), True
    except sqlite3.IntegrityError:
        # Duplicate → fetch existing
        cur.execute(
            """
            SELECT id FROM students
            WHERE name=? AND dob=? AND student_class=? AND advisory=?
            """,
            (name.strip().lower(), dob.strip(), cls.strip(), adv.strip().lower()),
        )
        row = cur.fetchone()
        if row:
            return int(row[0]), False
        raise
    finally:
        con.close()


def db_update_student(student_id, name, dob, cls, adv, image_path, image_hash, enc) -> None:
    con = db_connect()
    cur = con.cursor()
    try:
        cur.execute(
            """
            UPDATE students
            SET name=?, dob=?, student_class=?, advisory=?, image_path=?, image_hash=?, encoding=?
            WHERE id=?
            """,
            (
                name.strip().lower(),
                dob.strip(),
                cls.strip(),
                adv.strip().lower(),
                image_path or "",
                image_hash or "",
                serialize_encoding(enc) if enc is not None else None,
                int(student_id),
            ),
        )
        con.commit()
    except sqlite3.IntegrityError:
        raise ValueError("Update would create a duplicate student (same Name + DOB + Class + Advisory).")
    finally:
        con.close()


def db_delete_student(student_id: int) -> None:
    con = db_connect()
    cur = con.cursor()
    cur.execute("DELETE FROM students WHERE id=?", (int(student_id),))
    con.commit()
    con.close()


def db_mark_present(student_id: int) -> bool:
    """True if inserted new attendance for today, False if already present."""
    con = db_connect()
    cur = con.cursor()
    now = app_now()
    d = today_str()
    t = now.strftime("%H:%M:%S")
    ts = now.isoformat(timespec="seconds")

    try:
        cur.execute(
            "INSERT INTO attendance (student_id, date, time, ts) VALUES (?, ?, ?, ?)",
            (int(student_id), d, t, ts),
        )
        con.commit()
        return True
    except sqlite3.IntegrityError:
        return False
    finally:
        con.close()


def db_load_today_present() -> List[Tuple[int, str, str, str, str]]:
    con = db_connect()
    cur = con.cursor()
    cur.execute(
        """
        SELECT s.id, s.name, s.student_class, s.advisory, a.ts
        FROM attendance a
        JOIN students s ON s.id = a.student_id
        WHERE a.date = ?
        ORDER BY a.id DESC
        """,
        (today_str(),),
    )
    rows = cur.fetchall()
    con.close()
    return rows


# ------------------------- FACE ENCODING -------------------------
def face_encoding_from_image_path(path: str):
    img = face_recognition.load_image_file(path)
    locs = face_recognition.face_locations(img, model="hog")
    if len(locs) != 1:
        raise ValueError(f"Expected 1 face, found {len(locs)} in image.")
    return face_recognition.face_encodings(img, known_face_locations=locs)[0]


def face_encoding_from_bgr_frame(frame_bgr):
    rgb = cv2.cvtColor(frame_bgr, cv2.COLOR_BGR2RGB)
    locs = face_recognition.face_locations(rgb, model="hog")
    if len(locs) != 1:
        raise ValueError(f"Expected 1 face, found {len(locs)} in captured frame.")
    return face_recognition.face_encodings(rgb, known_face_locations=locs)[0]


# ------------------------- CAMERA THREAD -------------------------
class CameraThread(threading.Thread):
    def __init__(self, cam_index: int = 0):
        super().__init__(daemon=True)
        self.cam_index = cam_index
        self.cap = None
        self.running = False
        self.lock = threading.Lock()
        self.latest_frame = None

    def run(self):
        self.running = True
        self.cap = cv2.VideoCapture(self.cam_index)

        # Try to set good default resolution
        try:
            self.cap.set(cv2.CAP_PROP_FRAME_WIDTH, 1280)
            self.cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 720)
        except Exception:
            pass

        while self.running:
            if not self.cap or not self.cap.isOpened():
                time.sleep(0.2)
                continue

            ok, frame = self.cap.read()
            if ok and frame is not None:
                with self.lock:
                    self.latest_frame = frame
            else:
                time.sleep(0.05)

        if self.cap:
            try:
                self.cap.release()
            except Exception:
                pass

    def get_frame(self):
        with self.lock:
            return None if self.latest_frame is None else self.latest_frame.copy()

    def stop(self):
        self.running = False


# ------------------------- APP -------------------------
class AttendanceApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1300x720")
        self.minsize(1180, 650)

        ensure_dirs()
        db_init()

        self.students: List[Student] = []
        self.known_ids: List[int] = []
        self.known_names: List[str] = []
        self.known_encodings: List[object] = []

        self.last_seen_ts_by_id = {}
        self.frame_count = 0

        self.selected_image_path = ""
        self.preview_photo = None

        # overlay cache to prevent blinking
        self.last_detections = []  # (left, top, right, bottom, name, ts_epoch)
        self.overlay_hold_seconds = OVERLAY_HOLD_SECONDS

        # Header image refs
        self.header_photo = None
        self.header_original = None

        # Camera
        self.cam = CameraThread(cam_index=0)
        self.cam.start()

        self._style()
        self._build_ui()

        self.refresh_all()
        self.after(UI_FRAME_MS, self._update_camera_preview)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- UI Style ----------------
    def _style(self):
        style = ttk.Style()
        if "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure(".", font=("Segoe UI", 10))
        style.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        style.configure("Treeview", rowheight=26)
        style.configure("TButton", padding=(10, 6))
        style.configure("TEntry", padding=(6, 4))

    # ---------------- Header Image ----------------
    def _load_header_image(self):
        if not os.path.exists(HEADER_IMAGE_PATH):
            return False
        try:
            img = Image.open(HEADER_IMAGE_PATH).convert("RGBA")
            self.header_original = img
            return True
        except Exception:
            return False

    def _render_header_image(self, width: int):
        if self.header_original is None:
            return
        # keep aspect ratio, fit to width, fixed height
        img = self.header_original.copy()
        target_h = HEADER_HEIGHT_PX
        # compute target width based on requested width
        # we'll resize to exact width x target_h by fitting and then center-crop
        img = img.resize((int(img.width * (target_h / img.height)), target_h), Image.LANCZOS)

        # If resized image smaller than available width, pad with background
        if img.width < width:
            bg = Image.new("RGBA", (width, target_h), (235, 235, 235, 255))
            x = (width - img.width) // 2
            bg.paste(img, (x, 0), img)
            img = bg
        else:
            # crop center to width
            left = (img.width - width) // 2
            img = img.crop((left, 0, left + width, target_h))

        self.header_photo = ImageTk.PhotoImage(img)
        self.header_label.configure(image=self.header_photo)

    # ---------------- Build UI ----------------
    def _build_ui(self):
        outer = ttk.Frame(self, padding=10)
        outer.pack(fill="both", expand=True)

        # Header row (image + title fallback)
        header_wrap = ttk.Frame(outer)
        header_wrap.pack(fill="x", pady=(0, 8))

        self.header_label = ttk.Label(header_wrap)
        self.header_label.pack(fill="x")

        loaded = self._load_header_image()
        if not loaded:
            # Fallback if header.png not found
            self.header_label.configure(
                text="UNITED CHARTER HIGH SCHOOL — AOIT — BE FUTURE READY",
                anchor="center",
                font=("Segoe UI", 16, "bold"),
            )
        else:
            # Render once now; update again on resize
            self._render_header_image(width=1200)

        # Re-render header image when window resizes
        def on_resize(_evt):
            if self.header_original is None:
                return
            # Use header label width
            w = self.header_label.winfo_width()
            if w > 200:
                self._render_header_image(width=w)

        self.bind("<Configure>", on_resize)

        # Menu
        menubar = tk.Menu(self)
        tools = tk.Menu(menubar, tearoff=0)
        tools.add_command(label="Cleanup Duplicates (Keep Latest)", command=self._cleanup_duplicates)
        tools.add_separator()
        tools.add_command(label="Exit", command=self._on_close)
        menubar.add_cascade(label="Tools", menu=tools)
        self.config(menu=menubar)

        # Main layout
        main = ttk.PanedWindow(outer, orient=tk.HORIZONTAL)
        main.pack(fill="both", expand=True)

        # LEFT column
        left = ttk.Frame(main, padding=(0, 0, 10, 0))
        main.add(left, weight=1)

        form = ttk.LabelFrame(left, text="Student Form", padding=10)
        form.pack(fill="x")

        form.columnconfigure(1, weight=1)
        self.name_var = tk.StringVar()
        self.dob_var = tk.StringVar()
        self.class_var = tk.StringVar()
        self.adv_var = tk.StringVar()

        def row(r, label, var):
            ttk.Label(form, text=label).grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(form, textvariable=var).grid(row=r, column=1, sticky="ew", pady=4)

        row(0, "Name *", self.name_var)
        row(1, "DOB (MM/DD/YYYY) *", self.dob_var)
        row(2, "Class/Section *", self.class_var)
        row(3, "Advisory *", self.adv_var)

        ttk.Separator(form).grid(row=4, column=0, columnspan=2, sticky="ew", pady=8)

        ttk.Button(form, text="Choose Photo File (optional)", command=self._choose_photo).grid(
            row=5, column=0, columnspan=2, sticky="ew"
        )
        self.photo_label_var = tk.StringVar(value="No photo selected (auto capture if empty)")
        ttk.Label(form, textvariable=self.photo_label_var, wraplength=260).grid(
            row=6, column=0, columnspan=2, sticky="w", pady=(6, 0)
        )

        ttk.Separator(form).grid(row=7, column=0, columnspan=2, sticky="ew", pady=10)

        btns = ttk.Frame(form)
        btns.grid(row=8, column=0, columnspan=2, sticky="ew")
        btns.columnconfigure(0, weight=1)
        btns.columnconfigure(1, weight=1)

        ttk.Button(btns, text="ADD / ENROLL", command=self._enroll_student).grid(row=0, column=0, sticky="ew", padx=(0, 6))
        ttk.Button(btns, text="UPDATE", command=self._update_student).grid(row=0, column=1, sticky="ew")

        ttk.Button(btns, text="DELETE", command=self._delete_student).grid(row=1, column=0, sticky="ew", padx=(0, 6), pady=(6, 0))
        ttk.Button(btns, text="CLEAR", command=self._clear_form).grid(row=1, column=1, sticky="ew", pady=(6, 0))

        roster = ttk.LabelFrame(left, text="Roster / Excel", padding=10)
        roster.pack(fill="x", pady=(10, 0))

        ttk.Button(roster, text="Import Roster CSV", command=self._import_roster).pack(fill="x", pady=4)
        ttk.Button(roster, text="Export Today Attendance", command=self._export_today).pack(fill="x", pady=4)

        # MIDDLE column
        mid = ttk.Frame(main, padding=(10, 0, 10, 0))
        main.add(mid, weight=2)

        top_mid = ttk.Frame(mid)
        top_mid.pack(fill="x", pady=(0, 6))
        ttk.Label(top_mid, text="Students", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Button(top_mid, text="Refresh", command=self.refresh_all).pack(side="right")

        self.students_tree = ttk.Treeview(mid, columns=("id", "name", "dob", "class", "adv"), show="headings")
        for col, text, w in [
            ("id", "ID", 60),
            ("name", "Name", 180),
            ("dob", "DOB", 120),
            ("class", "Class", 160),
            ("adv", "Advisory", 160),
        ]:
            self.students_tree.heading(col, text=text)
            self.students_tree.column(col, width=w, anchor="w", stretch=True)

        s_scroll = ttk.Scrollbar(mid, orient="vertical", command=self.students_tree.yview)
        self.students_tree.configure(yscrollcommand=s_scroll.set)

        self.students_tree.pack(side="left", fill="both", expand=True)
        s_scroll.pack(side="right", fill="y")
        self.students_tree.bind("<<TreeviewSelect>>", self._on_select_student)

        # RIGHT column
        right = ttk.Frame(main, padding=(10, 0, 0, 0))
        main.add(right, weight=2)

        present = ttk.LabelFrame(right, text="Today Present", padding=10)
        present.pack(fill="x")

        self.today_label_var = tk.StringVar(value=f"Date: {today_str()}")
        ttk.Label(present, textvariable=self.today_label_var).pack(anchor="w", pady=(0, 6))

        self.present_tree = ttk.Treeview(present, columns=("id", "name", "class", "adv", "checkin"), show="headings", height=6)
        for col, text, w in [
            ("id", "ID", 60),
            ("name", "Name", 170),
            ("class", "Class", 150),
            ("adv", "Advisory", 150),
            ("checkin", "Check-in", 170),
        ]:
            self.present_tree.heading(col, text=text)
            self.present_tree.column(col, width=w, anchor="w", stretch=True)
        self.present_tree.pack(fill="x")

        cam_box = ttk.LabelFrame(right, text="Live Camera Preview (Auto Attendance)", padding=10)
        cam_box.pack(fill="both", expand=True, pady=(10, 0))

        self.preview_label = ttk.Label(cam_box)
        self.preview_label.pack(fill="both", expand=True)

    # ---------------- Form helpers ----------------
    def _get_required_fields(self):
        name = self.name_var.get().strip()
        dob = self.dob_var.get().strip()
        cls = self.class_var.get().strip()
        adv = self.adv_var.get().strip()
        if not name or not dob or not cls or not adv:
            raise ValueError("Please fill Name, DOB, Class/Section, Advisory.")
        return name, dob, cls, adv

    def _clear_form(self):
        self.name_var.set("")
        self.dob_var.set("")
        self.class_var.set("")
        self.adv_var.set("")
        self.selected_image_path = ""
        self.photo_label_var.set("No photo selected (auto capture if empty)")
        self.students_tree.selection_remove(self.students_tree.selection())

    def _choose_photo(self):
        path = filedialog.askopenfilename(
            title="Choose student photo",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp"), ("All files", "*.*")],
        )
        if path:
            self.selected_image_path = path
            self.photo_label_var.set(os.path.basename(path))

    # ---------------- Refresh ----------------
    def refresh_all(self):
        self.students = db_load_students()

        self.known_ids = []
        self.known_names = []
        self.known_encodings = []

        for s in self.students:
            if s.encoding is not None:
                self.known_ids.append(s.id)
                self.known_names.append(s.name)
                self.known_encodings.append(s.encoding)

        self.students_tree.delete(*self.students_tree.get_children())
        for s in self.students:
            self.students_tree.insert("", "end", values=(s.id, s.name, s.dob, s.student_class, s.advisory))

        self._refresh_present()
        self.today_label_var.set(f"Date: {today_str()}")

    def _refresh_present(self):
        rows = db_load_today_present()
        self.present_tree.delete(*self.present_tree.get_children())
        for sid, name, cls, adv, ts in rows:
            try:
                dt = datetime.fromisoformat(ts)
                checkin = dt.strftime("%Y-%m-%d %H:%M:%S")
            except Exception:
                checkin = ts
            self.present_tree.insert("", "end", values=(sid, name, cls, adv, checkin))

    def _on_select_student(self, _evt):
        sel = self.students_tree.selection()
        if not sel:
            return
        vals = self.students_tree.item(sel[0], "values")
        if not vals:
            return
        sid = int(vals[0])

        self.name_var.set(str(vals[1]))
        self.dob_var.set(str(vals[2]))
        self.class_var.set(str(vals[3]))
        self.adv_var.set(str(vals[4]))

        self.selected_image_path = ""
        self.photo_label_var.set("No photo selected (auto capture if empty)")

        for s in self.students:
            if s.id == sid and s.image_path:
                self.photo_label_var.set(os.path.basename(s.image_path))
                break

    # ---------------- Duplicate cleanup ----------------
    def _cleanup_duplicates(self):
        deleted = db_cleanup_duplicates_keep_latest()
        self.refresh_all()
        messagebox.showinfo("Cleanup Complete", f"Removed {deleted} duplicate student record(s).")

    # ---------------- Actions ----------------
    def _enroll_student(self):
        try:
            name, dob, cls, adv = self._get_required_fields()
        except Exception as e:
            messagebox.showerror("Missing Fields", str(e))
            return

        try:
            # Get encoding + image info
            if self.selected_image_path:
                img_hash = sha256_file(self.selected_image_path)
                enc = face_encoding_from_image_path(self.selected_image_path)
                img_path_store = self.selected_image_path
            else:
                frame = self.cam.get_frame()
                if frame is None:
                    raise ValueError("No camera frame available. Choose a photo or connect camera.")
                enc = face_encoding_from_bgr_frame(frame)
                ts = app_now().strftime("%Y%m%d_%H%M%S")
                filename = f"{name.replace(' ', '_')}_{ts}.jpg"
                img_path_store = os.path.join(CAPTURE_DIR, filename)
                ok = cv2.imwrite(img_path_store, frame)
                if ok:
                    with open(img_path_store, "rb") as f:
                        img_hash = sha256_bytes(f.read())
                else:
                    img_path_store, img_hash = "", ""

            sid, created = db_add_student(name, dob, cls, adv, img_path_store, img_hash, enc)

            self.refresh_all()
            self._select_student_in_tree(sid)

            if created:
                messagebox.showinfo("Enrolled", f"Student enrolled successfully. ID = {sid}")
            else:
                messagebox.showinfo("Already Exists", f"Student already exists. Using existing ID = {sid}\nUse UPDATE if you want to change photo/details.")

        except Exception as e:
            messagebox.showerror("Enroll Failed", str(e))

    def _update_student(self):
        sel = self.students_tree.selection()
        if not sel:
            messagebox.showinfo("Update", "Select a student first.")
            return

        sid = int(self.students_tree.item(sel[0])["values"][0])

        try:
            name, dob, cls, adv = self._get_required_fields()
        except Exception as e:
            messagebox.showerror("Missing Fields", str(e))
            return

        try:
            prev = next((s for s in self.students if s.id == sid), None)
            prev_enc = prev.encoding if prev else None
            prev_img = prev.image_path if prev else ""
            prev_hash = prev.image_hash if prev else ""

            if self.selected_image_path:
                img_hash = sha256_file(self.selected_image_path)
                enc = face_encoding_from_image_path(self.selected_image_path)
                img_path_store = self.selected_image_path
            else:
                img_path_store, img_hash, enc = prev_img, prev_hash, prev_enc

            db_update_student(sid, name, dob, cls, adv, img_path_store, img_hash, enc)

            self.refresh_all()
            self._select_student_in_tree(sid)
            messagebox.showinfo("Updated", f"Student updated. ID = {sid}")

        except Exception as e:
            messagebox.showerror("Update Failed", str(e))

    def _delete_student(self):
        sel = self.students_tree.selection()
        if not sel:
            messagebox.showinfo("Delete", "Select a student first.")
            return
        vals = self.students_tree.item(sel[0], "values")
        sid = int(vals[0])
        name = str(vals[1])

        if not messagebox.askyesno("Confirm", f"Delete '{name}' (ID {sid})?"):
            return
        try:
            db_delete_student(sid)
            self.refresh_all()
            self._clear_form()
        except Exception as e:
            messagebox.showerror("Delete Failed", str(e))

    def _import_roster(self):
        path = filedialog.askopenfilename(
            title="Import roster CSV",
            filetypes=[("CSV", "*.csv"), ("All files", "*.*")],
        )
        if not path:
            return

        added, already, errors = 0, 0, 0
        err_lines = []

        try:
            with open(path, "r", newline="", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                required = {"Name", "DOB", "Class/Section", "Advisory"}
                if not required.issubset(set(reader.fieldnames or [])):
                    raise ValueError("CSV headers must include: Name, DOB, Class/Section, Advisory (ImagePath optional).")

                for i, row in enumerate(reader, start=2):
                    try:
                        name = (row.get("Name") or "").strip()
                        dob = (row.get("DOB") or "").strip()
                        cls = (row.get("Class/Section") or "").strip()
                        adv = (row.get("Advisory") or "").strip()
                        imgp = (row.get("ImagePath") or "").strip()

                        if not name or not dob or not cls or not adv:
                            raise ValueError("Missing required field(s).")

                        enc = None
                        img_hash = ""
                        img_path_store = ""

                        if imgp and os.path.exists(imgp):
                            img_path_store = imgp
                            img_hash = sha256_file(imgp)
                            enc = face_encoding_from_image_path(imgp)

                        sid, created = db_add_student(name, dob, cls, adv, img_path_store, img_hash, enc)
                        if created:
                            added += 1
                        else:
                            already += 1

                    except Exception as e:
                        errors += 1
                        err_lines.append(f"Line {i}: {e}")

            self.refresh_all()
            msg = f"Imported NEW: {added}\nAlready existed: {already}"
            if errors:
                msg += f"\nErrors: {errors}\n\nFirst 10 issues:\n" + "\n".join(err_lines[:10])
            messagebox.showinfo("Import Complete", msg)

        except Exception as e:
            messagebox.showerror("Import Failed", str(e))

    def _export_today(self):
        rows = db_load_today_present()
        if not rows:
            messagebox.showinfo("Export", "No attendance to export for today.")
            return

        default_name = f"attendance_{today_str()}.csv"
        path = filedialog.asksaveasfilename(
            title="Save attendance CSV",
            defaultextension=".csv",
            initialfile=default_name,
            filetypes=[("CSV", "*.csv")],
        )
        if not path:
            return

        try:
            with open(path, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(["ID", "Name", "Class", "Advisory", "Check-in Date", "Check-in Time", "Timestamp"])
                for sid, name, cls, adv, ts in rows:
                    dt = datetime.fromisoformat(ts)
                    w.writerow([sid, name, cls, adv, dt.date().isoformat(), dt.strftime("%H:%M:%S"), ts])

            messagebox.showinfo("Export Complete", f"Saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Export Failed", str(e))

    def _select_student_in_tree(self, sid: int):
        for iid in self.students_tree.get_children():
            vals = self.students_tree.item(iid, "values")
            if vals and int(vals[0]) == int(sid):
                self.students_tree.selection_set(iid)
                self.students_tree.see(iid)
                return

    # ---------------- Camera loop + stable overlay ----------------
    def _update_camera_preview(self):
        frame = self.cam.get_frame()
        if frame is not None:
            self.frame_count += 1

            # Heavy recognition every N frames
            if self.frame_count % FRAME_EVERY_N == 0:
                self._update_detections_and_attendance(frame)

            # Always draw cached overlay -> no blinking
            frame = self._draw_overlay(frame)

            rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
            img = Image.fromarray(rgb)

            w = self.preview_label.winfo_width()
            h = self.preview_label.winfo_height()
            if w > 50 and h > 50:
                img.thumbnail((w, h))

            self.preview_photo = ImageTk.PhotoImage(img)
            self.preview_label.configure(image=self.preview_photo)

        self.after(UI_FRAME_MS, self._update_camera_preview)

    def _draw_overlay(self, frame_bgr):
        now = time.time()
        # keep only recent detections
        self.last_detections = [
            d for d in self.last_detections
            if (now - d[5]) <= self.overlay_hold_seconds
        ]

        for left, top, right, bottom, name, _ts in self.last_detections:
            cv2.rectangle(frame_bgr, (left, top), (right, bottom), (255, 255, 255), 2)
            cv2.rectangle(frame_bgr, (left, bottom - 26), (right, bottom), (255, 255, 255), cv2.FILLED)
            cv2.putText(frame_bgr, name, (left + 6, bottom - 7),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 0, 0), 2)
        return frame_bgr

    def _update_detections_and_attendance(self, frame_bgr):
        if not self.known_encodings:
            self.last_detections = []
            return

        small = cv2.resize(frame_bgr, (0, 0), fx=DETECT_SCALE, fy=DETECT_SCALE)
        rgb_small = cv2.cvtColor(small, cv2.COLOR_BGR2RGB)

        face_locations = face_recognition.face_locations(rgb_small, model="hog")
        face_encodings = face_recognition.face_encodings(rgb_small, face_locations)

        now_epoch = time.time()
        new_dets = []

        for (top, right, bottom, left), enc in zip(face_locations, face_encodings):
            matches = face_recognition.compare_faces(self.known_encodings, enc, tolerance=FACE_TOLERANCE)

            name = "Unknown"
            sid = None

            if True in matches:
                distances = face_recognition.face_distance(self.known_encodings, enc)
                best_idx = int(distances.argmin())
                if matches[best_idx]:
                    sid = self.known_ids[best_idx]
                    name = self.known_names[best_idx]

            # scale back to original frame size
            top_o = int(top / DETECT_SCALE)
            right_o = int(right / DETECT_SCALE)
            bottom_o = int(bottom / DETECT_SCALE)
            left_o = int(left / DETECT_SCALE)

            new_dets.append((left_o, top_o, right_o, bottom_o, name, now_epoch))

            # Auto-attendance (cooldown)
            if sid is not None:
                last = self.last_seen_ts_by_id.get(sid, 0)
                if now_epoch - last >= COOLDOWN_SECONDS:
                    if db_mark_present(sid):
                        self._refresh_present()
                    self.last_seen_ts_by_id[sid] = now_epoch

        self.last_detections = new_dets

    # ---------------- Close ----------------
    def _on_close(self):
        try:
            self.cam.stop()
        except Exception:
            pass
        self.destroy()


def main():
    AttendanceApp().mainloop()


if __name__ == "__main__":
    main()

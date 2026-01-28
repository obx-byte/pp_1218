import glob
import os
import socket
import sys
import tempfile
from datetime import datetime, time
from py_compile import main

import cv2
import psycopg2
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill
from PySide6.QtCore import (
    QDate,
    QElapsedTimer,
    QEvent,
    QPropertyAnimation,
    Qt,
    QThread,
    QTimer,
    Signal,
)
from PySide6.QtGui import QColor, QImage, QPainter, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDateEdit,
    QDialog,
    QFileDialog,
    QGraphicsPixmapItem,
    QGraphicsScene,
    QGraphicsView,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListView,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

IMAGE_DIR = r"C:\Users\Admin\Documents\dist\images"
RENAMED_DIR = r"C:\Users\Admin\Documents\dist\renamed_images"
os.makedirs(RENAMED_DIR, exist_ok=True)


# ===================Helper Function============
def clean_text(s):
    if s is None:
        return ""
    return s.replace("\x00", "").strip()


# ================= DB CONFIG =================


DB = dict(
    dbname="camera_inspection",
    user="postgres",
    password="1234",
    host="localhost",
    port=5432,
)
TABLE = "camera_inspection"
last_data = None


def compress_image_bytes(img_bytes, max_size=(160, 120), quality=45):
    import cv2
    import numpy as np

    if len(img_bytes) < 50000:  # already small
        return img_bytes

    arr = np.frombuffer(img_bytes, dtype=np.uint8)
    img = cv2.imdecode(arr, cv2.IMREAD_COLOR)

    if img is None:
        return img_bytes

    h, w = img.shape[:2]
    scale = min(max_size[0] / w, max_size[1] / h, 1.0)
    img = cv2.resize(img, (int(w * scale), int(h * scale)))

    _, buf = cv2.imencode(".jpg", img, [cv2.IMWRITE_JPEG_QUALITY, quality])
    return buf.tobytes()


class LoadingOverlay(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)

        self.setStyleSheet("background:rgba(0,0,0,120);")
        self.setAttribute(Qt.WA_TransparentForMouseEvents)

        label = QLabel("Loading...")
        label.setStyleSheet("color:white;font-size:22px;font-weight:bold;")
        label.setAlignment(Qt.AlignCenter)

        layout = QVBoxLayout(self)
        layout.addStretch()
        layout.addWidget(label)
        layout.addStretch()

        self.hide()

    def show_overlay(self, parent):
        self.setParent(parent)
        self.resize(parent.size())
        self.show()
        self.raise_()
        QApplication.processEvents()


class ZoomableImageView(QGraphicsView):
    def __init__(self, pixmap, parent=None):
        super().__init__(parent)

        self.scene = QGraphicsScene(self)
        self.setScene(self.scene)

        self.item = QGraphicsPixmapItem(pixmap)
        self.scene.addItem(self.item)

        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)

        self.setDragMode(QGraphicsView.ScrollHandDrag)
        self.setTransformationAnchor(QGraphicsView.AnchorUnderMouse)
        self.setResizeAnchor(QGraphicsView.AnchorUnderMouse)

        #  AUTO ZOOM ON LOAD
        self.fitInView(self.item, Qt.KeepAspectRatio)

    def resizeEvent(self, event):
        """Auto zoom when dialog/view is resized"""
        super().resizeEvent(event)
        self.fitInView(self.item, Qt.KeepAspectRatio)

    def wheelEvent(self, event):
        if event.angleDelta().y() > 0:
            self.scale(1.25, 1.25)
        else:
            self.scale(0.8, 0.8)


class SaveRecordThread(QThread):
    finished = Signal(bool, str)

    def __init__(self, data, status, img, front, back):
        super().__init__()
        self.data = data
        self.status = status
        self.img = img
        self.front = front
        self.back = back

    def run(self):
        try:
            save_record(self.data, self.status, self.img, self.front, self.back)
            self.finished.emit(True, "Saved")
        except Exception as e:
            self.finished.emit(False, str(e))


# ================= SOCKET THREAD (ADDED) =================
class FHVSocketThread(QThread):
    data_received = Signal(str)
    invalid_detected = Signal()

    def __init__(self, host="172.21.2.11", port=9876):
        super().__init__()
        self.blocked = False

        self.host = host
        self.last_invalid_ts = 0
        self.port = port
        self.running = True
        self.waiting_for_user = False
        self.server = None
        self.conn = None

    def run(self):

        try:
            self._create_server()
            self.conn, addr = self.server.accept()
            self._configure_conn(self.conn)
            self._handle_client(self.conn)
        except Exception as e:
            print("Socket error:", e)

    # ---------------- INTERNAL ----------------

    def _create_server(self):
        self.server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.server.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self.server.bind((self.host, self.port))
        self.server.listen(1)
        print(" Socket server ready")

    def _configure_conn(self, conn):
        conn.settimeout(2.0)
        conn.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)
        conn.setsockopt(socket.SOL_SOCKET, socket.SO_KEEPALIVE, 1)

    def _handle_client(self, conn):

        while self.running:
            if self.blocked:
                self.msleep(50)
                continue

            try:
                if self.waiting_for_user:
                    self.msleep(20)
                    continue

                # Poll camera
                conn.sendall(b"M\r\n")

                data = conn.recv(4096)
                if not data:
                    raise ConnectionResetError("Camera disconnected")

                msg = data.decode("ascii", errors="ignore").strip()
                msg = msg.replace("\x00", "")

                if msg.startswith("OK") or msg in ("ER", "0", "", "READY", "PASS"):
                    print("IGNORED SOCKET MSG:", msg)
                    continue

                print(msg)
                print(len(msg))
                # STRICT FORMAT CHECK
                if msg:
                    print(" VALID DATA:", msg)
                    self.waiting_for_user = True
                    self.data_received.emit(msg)

                else:
                    #  Length < 22 or wrong start → Gear not in position

                    if self.waiting_for_user or self.blocked:
                        continue

                    now = time.time()
                    if now - self.last_invalid_ts > 2:  # debounce 2 sec
                        self.last_invalid_ts = now
                        self.invalid_detected.emit()

            except socket.timeout:
                continue

            except Exception as e:
                print(" Connection lost:", e)
                self._close_conn()
                break

    def _close_conn(self):
        try:
            if self.conn:
                self.conn.close()
        except:
            pass
        self.conn = None

    # ---------------- CONTROL ----------------

    def pause(self):
        print(" Socket paused")
        self.waiting_for_user = True
        self.blocked = True

    def resume(self):
        print(" Socket resumed")
        self.waiting_for_user = False
        self.blocked = False

    def stop(self):
        print(" Socket stopped")
        self.running = False
        self._close_conn()
        try:
            self.server.close()
        except:
            pass


# ================= DB INIT =================
def batch_serial_exists(batch, serial):
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()
    cur.execute(
        f"""
        SELECT 1
        FROM {TABLE}
        WHERE unique_no = %s AND serial_no = %s
        LIMIT 1
        """,
        (batch, serial.upper()),
    )
    exists = cur.fetchone() is not None
    cur.close()
    conn.close()
    return exists


def init_db():
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()
    cur.execute(
        f"""
        CREATE TABLE IF NOT EXISTS {TABLE} (
            id SERIAL PRIMARY KEY,
            employee_id TEXT,
            work_order TEXT,
            charge_no TEXT,
            serial_no TEXT,
            part_no TEXT,
            unique_no TEXT,
            status TEXT,
            time TIMESTAMP,
            image BYTEA,
            front_image BYTEA,
            back_image BYTEA
        )
    """
    )
    # Create backup table
    cur.execute(
        f"""
        CREATE TABLE IF NOT EXISTS camera_inspection_backup
        (LIKE {TABLE} INCLUDING ALL)
        """
    )

    # Add deleted_time column if not exists
    cur.execute(
        """
        SELECT column_name
        FROM information_schema.columns
        WHERE table_name = 'camera_inspection_backup'
        AND column_name = 'deleted_time'
    """
    )

    if not cur.fetchone():
        cur.execute(
            """
            ALTER TABLE camera_inspection_backup
            ADD COLUMN deleted_time TIMESTAMP
        """
        )

    conn.commit()
    cur.close()
    conn.close()


def backup_and_delete_record(batch, serial):
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()

    try:
        cur.execute(
            f"""
            INSERT INTO camera_inspection_backup
            SELECT *, NOW()
            FROM {TABLE}
            WHERE unique_no = %s AND serial_no = %s
            RETURNING id
            """,
            (batch, serial),
        )

        copied = cur.fetchone()
        if not copied:
            conn.rollback()
            return False, "Record not found"

        cur.execute(
            f"""
            DELETE FROM {TABLE}
            WHERE unique_no = %s AND serial_no = %s
            """,
            (batch, serial),
        )

        conn.commit()
        return True, "Deleted with date & time saved"

    finally:
        cur.close()
        conn.close()


# ================= DB SAVE =================
def save_record(data, status, img_bytes, front_img, back_img):
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()
    cur.execute(
        f"""
        INSERT INTO {TABLE}
        (employee_id, work_order, charge_no, serial_no,
         part_no, unique_no, status, time, image, front_image, back_image)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
    """,
        (
            data["emp"],
            data["wo"],
            data["charge"],
            data["serial"],
            data["part"],
            data["unique"],
            status,
            datetime.now(),
            psycopg2.Binary(img_bytes),
            psycopg2.Binary(front_img),
            psycopg2.Binary(back_img),
        ),
    )
    conn.commit()
    cur.close()
    conn.close()


# ================= DB FETCH =================
def fetch_report(
    from_dt, to_dt, status, unique_no=None, limit=None, offset=None, serial_prefix="ALL"
):

    conn = psycopg2.connect(**DB)
    cur = conn.cursor()

    q = f"""
        SELECT employee_id, work_order, charge_no,
               serial_no, part_no, unique_no,
               image, front_image, back_image, status, time
        FROM {TABLE}
        WHERE time BETWEEN %s AND %s
    """
    params = [from_dt, to_dt]

    # STATUS FILTER
    if status != "ALL":
        q += " AND status = %s"
        params.append(status)

    # BATCH SEARCH FILTER
    if unique_no:
        q += " AND unique_no ILIKE %s"
        params.append(f"%{unique_no}%")

    # SERIAL PREFIX FILTER (A25, B25, etc.)
    if serial_prefix != "ALL":
        q += " AND UPPER(serial_no) LIKE %s"
        params.append(f"{serial_prefix.upper()}%")

    # KEEP TIME ORDER ONLY
    q += " ORDER BY time DESC"

    # PAGINATION
    if limit is not None:
        q += " LIMIT %s OFFSET %s"
        params.extend([limit, offset])

    cur.execute(q, params)
    rows = cur.fetchall()

    # -------- COUNT QUERY --------
    count_q = f"""
        SELECT COUNT(*)
        FROM {TABLE}
        WHERE time BETWEEN %s AND %s
    """
    count_params = [from_dt, to_dt]

    if status != "ALL":
        count_q += " AND status = %s"
        count_params.append(status)

    if unique_no:
        count_q += " AND unique_no ILIKE %s"
        count_params.append(f"%{unique_no}%")

    if serial_prefix != "ALL":
        count_q += " AND serial_no ILIKE %s"
        count_params.append(f"{serial_prefix}%")

    cur.execute(count_q, count_params)
    total = cur.fetchone()[0]

    cur.close()
    conn.close()

    return rows, total


def count_export_rows(from_dt, to_dt, status, unique_no=None, serial_prefix="ALL"):
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()

    q = f"SELECT COUNT(*) FROM {TABLE} WHERE time BETWEEN %s AND %s"
    params = [from_dt, to_dt]

    if status != "ALL":
        q += " AND status=%s"
        params.append(status)

    if unique_no:
        q += " AND unique_no ILIKE %s"
        params.append(f"%{unique_no}%")

    if serial_prefix != "ALL":
        q += " AND UPPER(serial_no) LIKE %s"
        params.append(f"{serial_prefix.upper()}%")

    cur.execute(q, params)
    total = cur.fetchone()[0]

    cur.close()
    conn.close()
    return total


def stream_report(
    from_dt, to_dt, status, unique_no=None, serial_prefix="ALL", batch_size=500
):
    conn = psycopg2.connect(**DB)
    cur = conn.cursor(name="huge_export")

    q = f"""
        SELECT employee_id, work_order, charge_no,
               serial_no, part_no, unique_no,
               image, front_image, back_image, status, time
        FROM {TABLE}
        WHERE time BETWEEN %s AND %s
    """

    params = [from_dt, to_dt]

    if status != "ALL":
        q += " AND status=%s"
        params.append(status)

    if unique_no:
        q += " AND unique_no ILIKE %s"
        params.append(f"%{unique_no}%")

    if serial_prefix != "ALL":
        q += " AND UPPER(serial_no) LIKE %s"
        params.append(f"{serial_prefix.upper()}%")

    q += " ORDER BY time DESC"

    cur.execute(q, params)

    while True:
        rows = cur.fetchmany(batch_size)
        if not rows:
            break
        yield rows

    cur.close()
    conn.close()


def get_home_counts():
    conn = psycopg2.connect(**DB)
    cur = conn.cursor()

    # Total counts
    cur.execute(
        f"""
        SELECT
            COUNT(*) AS total,
            COUNT(*) FILTER (WHERE status='OK') AS ok_count,
            COUNT(*) FILTER (WHERE status='NOT_OK') AS not_ok_count
        FROM {TABLE}
    """
    )
    total, ok_cnt, not_ok_cnt = cur.fetchone()

    # Today count
    today_start = datetime.combine(datetime.today().date(), time.min)
    today_end = datetime.combine(datetime.today().date(), time.max)

    cur.execute(
        f"""
        SELECT COUNT(*)
        FROM {TABLE}
        WHERE time BETWEEN %s AND %s
    """,
        (today_start, today_end),
    )
    today_cnt = cur.fetchone()[0]

    cur.close()
    conn.close()

    return (total or 0, ok_cnt or 0, not_ok_cnt or 0, today_cnt or 0)


class TextToast(QWidget):
    def __init__(self, text, parent=None):
        super().__init__(parent)
        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground)

        label = QLabel(text)
        label.setStyleSheet(
            """
            QLabel {
                background:#b71c1c;
                color:white;
                padding:12px 22px;
                border-radius:10px;
                font-size:14px;
                font-weight:bold;
            }
        """
        )

        layout = QVBoxLayout(self)
        layout.addWidget(label)
        self.adjustSize()

        QTimer.singleShot(2500, self.close)

    def show_bottom(self):
        if self.parent():
            parent_rect = self.parent().geometry()
            self.move(
                parent_rect.x() + (parent_rect.width() - self.width()) // 2,
                parent_rect.y() + parent_rect.height() - self.height() - 30,
            )
        self.show()


class GreenToast(TextToast):
    def __init__(self, text, parent=None):
        super().__init__(text, parent)
        self.findChild(QLabel).setStyleSheet(
            """
            QLabel {
                background:#2e7d32;
                color:white;
                padding:12px 22px;
                border-radius:10px;
                font-size:14px;
                font-weight:bold;
            }
            """
        )


class ImageToast(QWidget):
    def __init__(self, pixmap, parent=None):
        super().__init__(parent)

        self.setWindowFlags(Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground)

        frame = QLabel(self)
        frame.setStyleSheet(
            """
            QLabel {
                background: #222;
                border-radius: 10px;
                padding: 8px;
            }
        """
        )

        frame.setPixmap(pixmap.scaled(220, 140, Qt.KeepAspectRatio))
        frame.setAlignment(Qt.AlignCenter)

        lay = QVBoxLayout(self)
        lay.addWidget(frame)

        self.adjustSize()

        # Auto close
        QTimer.singleShot(2500, self.close)

    def show_at_bottom_right(self):
        screen = QApplication.primaryScreen().availableGeometry()
        self.move(
            screen.right() - self.width() - 20, screen.bottom() - self.height() - 20
        )
        self.show()


# ================= HOME =================
class Home(QWidget):
    def __init__(self):
        super().__init__()

        self.setStyleSheet(
            """
        QWidget {
            background: #f4f6f9;
            font-family: Segoe UI;
        }
        QLabel {
            color: #333;
        }
        """
        )

        self.main = QVBoxLayout(self)
        self.main.setContentsMargins(30, 30, 30, 30)
        self.main.setSpacing(20)

        title = QLabel("Home")
        title.setStyleSheet("font-size:22px;font-weight:bold;")
        self.main.addWidget(title)

        # ---- Cards ----
        self.cards = QHBoxLayout()
        self.cards.setSpacing(20)
        self.main.addLayout(self.cards)

        self.total_lbl = self._card("TOTAL INSPECTIONS", "#1e88e5")
        self.ok_lbl = self._card("OK COUNT", "#2e7d32")
        self.nok_lbl = self._card("NOT OK COUNT", "#c62828")
        self.today_lbl = self._card("TODAY INSPECTIONS", "#6a1b9a")

        self.main.addStretch()

        self.refresh()  # initial load

    def _card(self, title, color):
        w = QWidget()
        w.setStyleSheet("background:white;border-radius:8px;")
        v = QVBoxLayout(w)
        v.setContentsMargins(20, 20, 20, 20)

        t = QLabel(title)
        t.setStyleSheet("color:#777;font-size:13px;")

        val = QLabel("0")
        val.setStyleSheet(f"font-size:22px;font-weight:bold;color:{color};")

        v.addWidget(t)
        v.addWidget(val)

        self.cards.addWidget(w)
        return val

    def refresh(self):
        total, ok_cnt, not_ok_cnt, today_cnt = get_home_counts()
        self.total_lbl.setText(str(total))
        self.ok_lbl.setText(str(ok_cnt))
        self.nok_lbl.setText(str(not_ok_cnt))
        self.today_lbl.setText(str(today_cnt))

    def showEvent(self, event):
        super().showEvent(event)


# ================= OPERATOR =================
class Operator(QWidget):
    record_saved = Signal()
    EMP_LEN = 10
    WO_LEN = 10

    def retry_scan(self):
        print("Retry scan clicked")

        # Reset inputs to neutral state
        for _, le, _ in self.inputs.values():
            le.blockSignals(True)
            le.clear()
            le.setStyleSheet("background:white;color:black;border:1px solid #999;")
            le.blockSignals(False)

        self.duplicate_detected = False
        self.camera_paused = False

        # Reset batch/serial color state
        self.reset_batch_serial_style()

        # Resume socket ONLY
        if self.socket_thread:
            self.socket_thread.resume()

        TextToast("Waiting for gear in position", self).show_bottom()

    def on_capture_clicked(self):
        # SAME AS ENTER KEY
        self.on_enter_key()

    def __init__(self):
        super().__init__()
        self.camera_paused = False
        self.inspection_active = False
        self.duplicate_detected = False
        self.front_received = False
        self.back_received = False

        # ---- Dark UI, clean inputs ----
        self.setStyleSheet(
            """
        QWidget { background:#121212; }
        QLabel { color:#ddd; background:transparent; }
        QLineEdit {
            background:transparent;
            color:black;
            border:1px solid #555;
            padding:6px;
            font-size:13px;
        }
        """
        )

        self.cap = None
        self.frame = None
        self.socket_thread = None

        # ---- Top bar with refresh ----
        self.btn_refresh = QPushButton("🔄 New User")
        self.btn_refresh.setStyleSheet(
            "background:#6c757d;color:white;font-weight:bold;padding:6px 16px;"
        )
        self.btn_refresh.clicked.connect(self.reset_all)

        self.btn_retry = QPushButton("▶ Retry Scan")
        self.btn_retry.setStyleSheet(
            "background:#0277bd;color:white;font-weight:bold;padding:6px 16px;"
        )
        self.btn_retry.clicked.connect(self.retry_scan)

        top = QHBoxLayout()
        top.addStretch()
        top.addWidget(self.btn_retry)  # 👈 new button
        top.addWidget(self.btn_refresh)

        # ---- Employee & Work Order ----

        self.emp = QLineEdit(placeholderText="Employee ID")
        self.wo = QLineEdit(placeholderText="Work Order")

        normal = """
        QLineEdit {
            background:white;
            color:black;
            border:1px solid #999;
        }
        """
        self.emp.setStyleSheet(normal)
        self.wo.setStyleSheet(normal)

        self.emp.returnPressed.connect(self.emp_done)
        self.wo.returnPressed.connect(self.wo_done)
        self.emp.show()
        self.wo.hide()
        self.emp.setFocus()

        # ---- 4 fields ----
        self.fields = {
            "charge": ("Charge no", 14),
            "unique": ("Batch no", 4),
            "Vendor Code": ("Vendor code", 8),
            "serial": ("Part no", 3),
        }

        self.inputs = {}
        grid = QGridLayout()
        for i in range(4):
            grid.setColumnStretch(i, 1)

        grid.setHorizontalSpacing(12)
        grid.setVerticalSpacing(4)

        col = 0
        for key, (label, ln) in self.fields.items():
            lbl = QLabel(label)
            lbl.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            lbl.setStyleSheet("font-size:20px;color:black;")

            le = QLineEdit()

            le.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            le.setMaxLength(ln)
            le.setReadOnly(False)

            if key == "serial":
                le.textChanged.connect(lambda _, k=key: self.force_serial_uppercase(k))
            else:
                le.textChanged.connect(lambda _, k=key: self.validate_field(k))

            lbl.hide()
            le.hide()

            grid.addWidget(lbl, 0, col)
            grid.addWidget(le, 1, col)
            self.inputs[key] = (lbl, le, ln)
            col += 1

        # ---- Camera ----
        self.preview = QLabel("Camera OFF")
        self.preview.setAlignment(Qt.AlignCenter)
        self.preview.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.preview.setStyleSheet("background:black;color:white;")

        self.preview_dialog = None

        self.timer = QTimer(self)
        self.timer.timeout.connect(self.update_frame)

        # ---- MAIN LAYOUT ----
        lay = QVBoxLayout(self)
        lay.addLayout(top)
        lay.addWidget(self.emp)
        lay.addWidget(self.wo)
        lay.addLayout(grid)
        lay.addWidget(self.preview)
        # ---- Capture Button ----
        self.btn_capture = QPushButton(" CAPTURE")
        self.btn_capture.setFixedHeight(45)
        self.btn_capture.setStyleSheet(
            """
            QPushButton {
                background:#ff9800;
                color:black;
                font-size:16px;
                font-weight:bold;
                border-radius:6px;
            }
            QPushButton:hover {
                background:#f57c00;
            }
        """
        )

        self.btn_capture.clicked.connect(self.on_capture_clicked)

        lay.addWidget(self.btn_capture)

    def force_serial_uppercase(self, key):
        lbl, le, ln = self.inputs[key]

        text = le.text()
        upper = text.upper()

        if text != upper:
            le.blockSignals(True)
            le.setText(upper)
            le.blockSignals(False)

        self.validate_field(key)

    def make_scaled_image(self, img_bytes, title):
        title_lbl = QLabel(title)
        title_lbl.setAlignment(Qt.AlignCenter)
        title_lbl.setStyleSheet("font-weight:bold;font-size:14px;color:white;")

        img_lbl = QLabel()
        img_lbl.setAlignment(Qt.AlignCenter)
        img_lbl.setStyleSheet("background:#111;border-radius:6px;")

        img_lbl.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        img_lbl.setScaledContents(True)

        if img_bytes:
            pix = QPixmap()
            pix.loadFromData(bytes(img_bytes))
            img_lbl.setPixmap(pix)
        else:
            img_lbl.setText("No Image")
            img_lbl.setStyleSheet("color:white;background:#333;")

        lay = QVBoxLayout()
        lay.setSpacing(8)
        lay.addWidget(title_lbl)
        lay.addWidget(img_lbl, alignment=Qt.AlignCenter)

        w = QWidget()
        w.setLayout(lay)
        return w

    def mark_all_green(self):
        for _, le, _ in self.inputs.values():
            le.setStyleSheet("background:#1b5e20;color:white;border:2px solid #2ecc71;")

    def mark_all_red(self):
        for _, le, _ in self.inputs.values():
            le.setStyleSheet("background:#7f0000;color:white;border:2px solid #ff4d4d;")

    def try_capture(self):
        print("ENTER PRESSED")

        if self.frame is None:
            print(" Camera frame not ready")
            return

        if not self.all_fields_valid():
            print(" Fields invalid")
            return

        print(" CAPTURE TRIGGERED")
        self.capture()

    def show_ok_notok_dialog(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("Inspection Result")

        #  TABLET SIZE (AUTO)
        screen = QApplication.primaryScreen().availableGeometry()
        dlg.resize(min(1000, screen.width() - 100), min(650, screen.height() - 100))
        dlg.setSizeGripEnabled(True)

        main = QVBoxLayout(dlg)

        # ---------- IMAGE GRID ----------
        grid = QGridLayout()
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(2, 1)
        grid.setColumnStretch(3, 1)

        grid.setSpacing(8)
        grid.setContentsMargins(10, 10, 10, 10)

        grid.addWidget(self.make_scaled_image(self.captured_img, "Color Image"), 0, 0)
        grid.addWidget(self.make_scaled_image(self.front_img, "Front MPI"), 0, 1)
        grid.addWidget(self.make_scaled_image(self.back_img, "Back MPI"), 0, 2)

        main.addLayout(grid)

        # ---------- BUTTONS ----------
        btn_layout = QHBoxLayout()
        btn_layout.addStretch()

        btn_ok = QPushButton("OK")
        btn_ng = QPushButton("NOT OK")


        btn_ok.setStyleSheet(
            "background:#2e7d32;color:white;font-size:15px;font-weight:bold;"
        )
        btn_ng.setStyleSheet(
            "background:#c62828;color:white;font-size:15px;font-weight:bold;"
        )

        btn_ok.clicked.connect(lambda: self.final_save("OK", dlg))
        btn_ng.clicked.connect(lambda: self.final_save("NOT_OK", dlg))

        btn_layout.addWidget(btn_ok)
        btn_layout.addSpacing(20)
        btn_layout.addWidget(btn_ng)
        btn_layout.addStretch()

        main.addSpacing(10)
        main.addLayout(btn_layout)

        dlg.exec()

    def highlight_batch_serial_red(self):
        self.inputs["unique"][1].setStyleSheet(
            "background:#7f0000;color:white;border:2px solid #ff4d4d;"
        )
        self.inputs["serial"][1].setStyleSheet(
            "background:#7f0000;color:white;border:2px solid #ff4d4d;"
        )

    def reset_batch_serial_style(self):
        self.inputs["unique"][1].setStyleSheet(
            "background:white;color:black;border:1px solid #999;"
        )
        self.inputs["serial"][1].setStyleSheet(
            "background:white;color:black;border:1px solid #999;"
        )

    def final_save(self, status, dlg):
        dlg.close()

        # READ DATA
        data = {
            "emp": clean_text(self.emp.text()),
            "wo": clean_text(self.wo.text()),
            "charge": clean_text(self.inputs["charge"][1].text()),
            "serial": clean_text(self.inputs["serial"][1].text()).upper(),
            "part": clean_text(self.inputs["Vendor Code"][1].text()),
            "unique": clean_text(self.inputs["unique"][1].text()),
        }

        # COPY IMAGES
        captured_img = self.captured_img
        front_img = self.front_img
        back_img = self.back_img

        # ✅ CLEAR UI IMMEDIATELY
        for _, le, _ in self.inputs.values():
            le.blockSignals(True)
            le.clear()
            le.setStyleSheet("background:white;color:black;border:1px solid #999;")
            le.blockSignals(False)

        TextToast(f"{status} saving...", self).show_bottom()

        # Resume socket immediately
        if self.socket_thread:
            self.socket_thread.resume()

        self.duplicate_detected = False

        # ✅ START BACKGROUND SAVE THREAD
        self.save_thread = SaveRecordThread(
            data,
            status,
            captured_img,
            front_img,
            back_img,
        )

        self.save_thread.finished.connect(self.on_save_finished)
        self.save_thread.start()

        # Clear memory after starting thread
        self.captured_img = None
        self.front_img = None
        self.back_img = None

    def on_save_finished(self, success, msg):
        if success:
            GreenToast("Saved successfully", self).show_bottom()
            self.record_saved.emit()
        else:
            TextToast(f"Save failed: {msg}", self).show_bottom()

    def retry_folder_check(self):
        exts = ("bmp", "jpg", "png")

        front_path = None
        back_path = None

        for ext in exts:
            p1 = os.path.join(IMAGE_DIR, f"1.{ext}")
            p2 = os.path.join(IMAGE_DIR, f"2.{ext}")

            if os.path.exists(p1):
                front_path = p1
            if os.path.exists(p2):
                back_path = p2

        # -------- FRONT IMAGE DETECTED --------
        if front_path and not self.front_received:
            self.front_received = True
            GreenToast("Front image done", self).show_bottom()

        # -------- BACK IMAGE DETECTED --------
        if back_path and not self.back_received:
            self.back_received = True
            GreenToast("Back image done", self).show_bottom()

        # wait until BOTH are received
        if not self.front_received or not self.back_received:
            return

        batch = self.pending_batch
        serial = self.pending_serial

        ext = os.path.splitext(front_path)[1]

        front_dst = os.path.join(RENAMED_DIR, f"{batch}-{serial}-01{ext}")
        back_dst = os.path.join(RENAMED_DIR, f"{batch}-{serial}-02{ext}")

        try:
            os.replace(front_path, front_dst)
            os.replace(back_path, back_dst)
        except Exception as e:
            print("File move error:", e)
            return

        # stop polling
        self.folder_timer.stop()

        # load images
        with open(front_dst, "rb") as f:
            self.front_img = f.read()

        with open(back_dst, "rb") as f:
            self.back_img = f.read()

        # reset flags for next cycle
        self.front_received = False
        self.back_received = False

        print("DEBUG: Front & Back images processed")

        self.show_ok_notok_dialog()

    def on_enter_key(self):
        if self.duplicate_detected:
            TextToast(
                "Duplicate batch not allowed. Scan other gear", self
            ).show_bottom()
            return

        if not self.all_fields_valid():
            TextToast("Invalid input", self).show_bottom()
            return

        # ---- 1. CAPTURE CAMERA IMAGE ----
        frame = self.grab_latest_frame()
        if frame is None:
            TextToast("Camera not ready", self).show_bottom()
            return

        _, buf = cv2.imencode(".jpg", frame)
        self.captured_img = buf.tobytes()

        # ---- 2. CHECK FOLDER FOR MPI IMAGES ----
        batch = self.inputs["unique"][1].text()
        serial = self.inputs["serial"][1].text()

        # store pending batch/serial
        self.pending_batch = batch
        self.pending_serial = serial

        # start folder polling
        self.folder_timer = QTimer(self)
        self.folder_timer.timeout.connect(self.retry_folder_check)
        self.folder_timer.start(200)  # check every 1 second

        TextToast("Waiting for MPI images", self).show_bottom()

    RENAMED_DIR = r"C:\Users\Admin\Documents\dist\renamed_images"
    os.makedirs(RENAMED_DIR, exist_ok=True)

    def check_folder_and_decide(self, batch, serial):
        # EXPECTED FILE NAMES:
        # 1100100-01.bmp
        # 1100100-02.bmp

        front_path = os.path.join(IMAGE_DIR, f"{batch}{serial}-01.jpg")
        back_path = os.path.join(IMAGE_DIR, f"{batch}{serial}-02.jpg")

        print("DEBUG: checking", front_path, back_path)

        if not os.path.exists(front_path) or not os.path.exists(back_path):
            TextToast("Waiting for MPI images (01 / 02)", self).show_bottom()
            return

        # LOAD MPI IMAGES
        with open(front_path, "rb") as f:
            self.front_img = f.read()

        with open(back_path, "rb") as f:
            self.back_img = f.read()

        print("DEBUG: MPI images found")

        # ASK OK / NOT OK
        self.show_ok_notok_dialog()

    def grab_latest_frame(self):
        if not self.cap or not self.cap.isOpened():
            return None

        # grab 2 frames to flush camera buffer
        self.cap.grab()
        ret, frame = self.cap.read()
        if not ret:
            return None
        return frame

    def on_socket_data(self, msg):
        import re

        msg = msg.strip().replace("\x00", "")

        # ---------- IGNORE JUNK SOCKET DATA ----------
        IGNORE_SET = {"OK", "ER", "READY", "PASS", "0", ""}
        if msg.upper() in IGNORE_SET:
            print("IGNORED SOCKET MSG:", msg)
            return

        # ---------- CLEAN MESSAGE ----------
        msg = re.sub(r"[^A-Za-z0-9]", "", msg)

        if len(msg) < 3:
            print("INVALID DATA:", msg)
            return

        # ---------- SPLIT LOGIC ----------
        part_no = msg[-3:].upper()  # FORCE UPPERCASE PART NO
        batch_code = msg[:-3]  # Batch = remaining

        print("Socket parsed → Batch:", batch_code, "Part:", part_no)

        charge = "A7152693506002"
        vendor_code = "16099680"

        # ---------- WAIT IF WO SCREEN ----------
        if self.wo.isVisible():
            return

        # ---------- SHOW INPUTS ----------
        if self.wo.isHidden():
            self.wo_done()

        # ---------- FILL INPUTS ----------
        self.inputs["charge"][1].setText(charge)
        self.inputs["unique"][1].setText(batch_code)
        self.inputs["serial"][1].setText(part_no)
        self.inputs["Vendor Code"][1].setText(vendor_code)

        self.inputs["unique"][1].setFocus()

        # ---------- DUPLICATE CHECK ----------
        if batch_serial_exists(batch_code, part_no):
            self.duplicate_detected = True
            self.highlight_batch_serial_red()

            TextToast(
                f"Duplicate detected : Batch {batch_code} / Serial {part_no}", self
            ).show_bottom()

            if self.socket_thread:
                self.socket_thread.pause()
            return

        self.duplicate_detected = False

        # Pause socket after valid scan
        if self.socket_thread:
            self.socket_thread.pause()

    def bind_enter_keys(self):
        for _, le, _ in self.inputs.values():
            le.returnPressed.connect(self.on_enter_key, Qt.UniqueConnection)

    def clear_and_resume(self):
        for _, le, _ in self.inputs.values():
            le.clear()
            le.setStyleSheet(
                "background:transparent;color:white;border:1px solid #555;"
            )

        print(" Camera resumed")
        self.camera_paused = False

        if self.socket_thread:
            self.socket_thread.resume()

    def reset_input_colors(self):
        for _, le, _ in self.inputs.values():
            le.setStyleSheet("background:white;color:black;border:1px solid #999;")

    # ---------- FLOW ----------
    def emp_done(self):
        if self.emp.text().strip():
            self.emp.hide()
            self.wo.show()
            self.wo.setFocus()

    def on_invalid_gear(self):
        # Show only after work order entered
        if self.wo.isHidden():
            TextToast("Gear not detected or number not in position", self).show_bottom()

    def on_enter(self):
        print("Operator screen entered")

        if self.socket_thread is None:
            self.socket_thread = FHVSocketThread()
            self.socket_thread.data_received.connect(self.on_socket_data)
            self.socket_thread.invalid_detected.connect(self.on_invalid_gear)

            self.socket_thread.start()
        else:
            self.socket_thread.resume()

    def wo_done(self):
        if not self.wo.text().strip():
            return

        # ✅ Hide Employee + Work Order
        self.emp.hide()
        self.wo.hide()

        # ✅ Show ALL input labels + fields
        for lbl, le, _ in self.inputs.values():
            lbl.show()
            le.show()

        # ✅ Bind Enter key
        self.bind_enter_keys()

        # ✅ Start camera
        self.start_camera()

        # ✅ Focus Batch field
        self.inputs["unique"][1].setFocus()

    def validate_field(self, key):
        _, le, ln = self.inputs[key]
        text = le.text().strip()

        batch_le = self.inputs["unique"][1]
        serial_le = self.inputs["serial"][1]

        batch = batch_le.text().strip()
        serial = serial_le.text().strip()

        # EMPTY → WHITE
        if not text:
            le.setStyleSheet("background:white;color:black;border:1px solid #999;")

            if key in ("unique", "serial"):
                batch_le.setStyleSheet(
                    "background:white;color:black;border:1px solid #999;"
                )
                serial_le.setStyleSheet(
                    "background:white;color:black;border:1px solid #999;"
                )

            return

        # WRONG LENGTH → YELLOW WARNING
        if len(text) != ln:
            warn_style = "background:#fff59d;color:black;border:2px solid #fbc02d;"
            le.setStyleSheet(warn_style)

            if key in ("unique", "serial"):
                batch_le.setStyleSheet(warn_style)
                serial_le.setStyleSheet(warn_style)

            return

        # BOTH READY → DUPLICATE CHECK
        if len(batch) == 4 and len(serial) == 3:
            if batch_serial_exists(batch, serial):
                self.duplicate_detected = True

                red = "background:#7f0000;color:white;border:2px solid #ff4d4d;"
                batch_le.setStyleSheet(red)
                serial_le.setStyleSheet(red)

                TextToast(
                    f"Duplicate Batch {batch} + Serial {serial}", self
                ).show_bottom()
                return
            else:
                self.duplicate_detected = False

        # VALID → GREEN
        green = "background:#1b5e20;color:white;border:2px solid #2ecc71;"
        le.setStyleSheet(green)

        if len(batch) == 4 and len(serial) == 3:
            batch_le.setStyleSheet(green)
            serial_le.setStyleSheet(green)

    # ---------- CAMERA ----------
    def start_camera(self):
        self.camera_paused = False

        if self.cap is None:
            self.cap = cv2.VideoCapture(0, cv2.CAP_DSHOW)
            if not self.cap.isOpened():
                self.preview.setText("Camera not available")
                return
        self.timer.start(20)

    def stop_camera(self):
        self.timer.stop()
        if self.cap:
            self.cap.release()
            self.cap = None
        self.preview.setText("Camera OFF")

    def update_frame(self):
        if not self.cap or self.camera_paused:
            return  #  camera frozen

        ret, frame = self.cap.read()
        if not ret:
            return

        self.frame = frame
        rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        h, w, ch = rgb.shape
        self.preview.setPixmap(
            QPixmap.fromImage(QImage(rgb.data, w, h, ch * w, QImage.Format_RGB888))
        )

    # ---------- RESET ----------
    def reset_all(self):
        # Stop camera first
        self.stop_camera()

        # Clear Employee & Work Order
        self.emp.clear()
        self.wo.clear()

        # Show Employee again
        self.emp.show()
        self.wo.hide()

        # Reset flags
        self.duplicate_detected = False
        self.camera_paused = False
        self.front_received = False
        self.back_received = False

        # Hide and reset input fields
        for lbl, le, _ in self.inputs.values():
            lbl.hide()
            le.hide()
            le.clear()
            le.setStyleSheet("background:white;color:black;border:1px solid #999;")

        # Reset batch/serial highlight
        self.reset_batch_serial_style()

        # Focus Employee
        self.emp.setFocus()

        # ✅ RESTART SOCKET THREAD
        if self.socket_thread:
            print(" Restarting socket for new user")
            self.socket_thread.resume()

        TextToast("New user ready — Scan next gear", self).show_bottom()


    def all_fields_valid(self):
        for _, le, ln in self.inputs.values():
            if len(le.text()) != ln:
                return False
        return True

    def on_leave(self):
        print("Leaving Operator screen")

        if self.socket_thread:
            self.socket_thread.pause()


class HugeExcelExportThread(QThread):
    progress = Signal(int)
    done = Signal(str)
    error = Signal(str)

    def __init__(
        self, from_dt, to_dt, status, unique_text, serial_prefix, path, total_rows
    ):

        super().__init__()
        self.serial_prefix = serial_prefix
        self.from_dt = from_dt
        self.to_dt = to_dt
        self.status = status
        self.unique_text = unique_text
        self.path = path
        self.total_rows = max(total_rows, 1)

    def run(self):
        try:
            import tempfile

            from openpyxl import Workbook
            from openpyxl.drawing.image import Image as XLImage

            wb = Workbook(write_only=False)
            ws = wb.active
            ws.title = "Inspection Report"

            headers = [
                "Employee ID",
                "Work Order",
                "Charge No",
                "Serial No",
                "Vendor Code",
                "Batch No",
                "Status",
                "Date",
                "Time",
                "Color Image",
                "Front Image",
                "Back Image",
            ]
            ws.append(headers)

            row_no = 2
            exported = 0

            for chunk in stream_report(
                self.from_dt,
                self.to_dt,
                self.status,
                self.unique_text,
                self.serial_prefix,
                batch_size=800,
            ):

                for r in chunk:
                    exported += 1

                    ws.append(
                        [
                            r[0],
                            r[1],
                            r[2],
                            r[3],
                            r[4],
                            r[5],
                            r[9],
                            r[10].strftime("%Y-%m-%d") if r[10] else "",
                            r[10].strftime("%H:%M:%S") if r[10] else "",
                            "",
                            "",
                            "",
                        ]
                    )

                    def add_thumb(img_bytes, col):
                        if not img_bytes:
                            return
                        thumb = compress_image_bytes(img_bytes)
                        if not thumb:
                            return

                        with tempfile.NamedTemporaryFile(
                            delete=False, suffix=".jpg"
                        ) as tmp:
                            tmp.write(thumb)
                            tmp_path = tmp.name

                        img = XLImage(tmp_path)
                        img.width = 110
                        img.height = 75
                        ws.add_image(img, f"{col}{row_no}")

                    add_thumb(r[6], "J")
                    add_thumb(r[7], "K")
                    add_thumb(r[8], "L")

                    ws.row_dimensions[row_no].height = 75
                    row_no += 1

                    percent = int((exported / self.total_rows) * 100)
                    self.progress.emit(percent)

            wb.save(self.path)
            self.done.emit(self.path)

        except Exception as e:
            import traceback

            traceback.print_exc()
            self.error.emit(str(e))


class ExportToast(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)

        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Tool | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground)

        self.label = QLabel("Exporting... 0 rows | 0.0s")
        self.label.setStyleSheet(
            """
            QLabel {
                background:#1565c0;
                color:white;
                padding:12px 18px;
                border-radius:12px;
                font-size:14px;
                font-weight:bold;
            }
        """
        )

        layout = QVBoxLayout(self)
        layout.addWidget(self.label)

        self.adjustSize()

    def show_top_right(self):
        if self.parent():
            parent_rect = self.parent().geometry()

            x = parent_rect.right() - self.width() - 20
            y = parent_rect.top() + 20

            self.move(x, y)

        self.show()

    def update_text(self, text):
        self.label.setText(text)
        self.adjustSize()


# ================= REPORT =================
class Report(QWidget):
    def __init__(self):
        super().__init__()
        main = QVBoxLayout(self)

        # ---------- HEADER ----------
        header = QHBoxLayout()
        left = QHBoxLayout()

        self.from_dt = QDateEdit(calendarPopup=True)

        self.from_dt.setDate(QDate.currentDate().addDays(-30))
        self.last_prefix_load_time = 0
        self.prefix_cache_seconds = 30
        self.prefix_dirty = True  # mark dirty when new data added

        self.to_dt = QDateEdit(calendarPopup=True)
        self.to_dt.setDate(QDate.currentDate())

        self.status = QComboBox()
        self.status.addItems(["ALL", "OK", "NOT_OK"])

        #  debounce timer
        self.search_timer = QTimer(self)
        self.search_timer.setSingleShot(True)
        self.search_timer.timeout.connect(self.reset_and_load)

        left.addWidget(QLabel("From"))
        left.addWidget(self.from_dt)
        left.addWidget(QLabel("To"))
        left.addWidget(self.to_dt)
        left.addWidget(QLabel("Status"))
        left.addWidget(self.status)
        left.addWidget(QLabel("Batch Number"))
        self.search_unique = QLineEdit()
        left.addWidget(self.search_unique)
        left.addWidget(QLabel("Serial Starts With"))
        self.serial_prefix = QComboBox()
        self.serial_prefix.addItem("ALL")
        left.addWidget(self.serial_prefix)
        self.status.setView(QListView())
        self.serial_prefix.setView(QListView())

        self.status.view().setVerticalScrollMode(QListView.ScrollPerPixel)
        self.serial_prefix.view().setVerticalScrollMode(QListView.ScrollPerPixel)

        right = QHBoxLayout()
        self.btn_excel = QPushButton("Export Excel")
        self.btn_delete = QPushButton("🗑️")
        self.btn_delete.setStyleSheet(
            "background:#d32f2f;color:white;font-weight:bold;padding:6px 18px;"
        )

        right.addWidget(self.btn_delete)

        self.btn_excel.setStyleSheet(
            "background:#28a745;color:white;font-weight:bold;padding:6px 18px;"
        )
        right.addStretch()
        right.addWidget(self.btn_excel)

        header.addLayout(left)
        header.addStretch()
        header.addLayout(right)
        main.addLayout(header)

        # ---------- PAGINATION ----------
        pager = QHBoxLayout()
        self.btn_prev = QPushButton("⬅ Previous")
        self.btn_next = QPushButton("Next ➡")
        self.page_lbl = QLabel("Page 1")

        pager.addStretch()
        pager.addWidget(self.btn_prev)
        pager.addWidget(self.page_lbl)
        pager.addWidget(self.btn_next)
        pager.addStretch()

        main.addLayout(pager)

        self.page_size = 5
        self.current_page = 1
        self.total_rows = 0

        # ---------- TABLE ----------
        self.table = QTableWidget(0, 12)
        self.table.setMouseTracking(True)
        self.table.viewport().installEventFilter(self)

        self.table.setStyleSheet(
            """
                QTableWidget {
                    background: white;
                    border: none;
                    font-size: 13px;
                }
                QHeaderView::section {
                    background: #f5f5f5;
                    padding: 8px;
                    border: none;
                    font-weight: bold;
                }
                QTableWidget::item {
                    padding: 6px;
                }
                QTableWidget::item:selected {
                    background: #e3f2fd;
                    color: black;
                }
                """
        )

        self.table.setHorizontalHeaderLabels(
            [
                "Employee ID",
                "Work Order",
                "Charge No",
                "Serial No",
                "Vendor Code",
                "Part No",
                "Image",
                "Front Image",
                "Back Image",
                "Status",
                "Date",
                "Time",
            ]
        )

        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setStretchLastSection(True)

        self.table.verticalHeader().setVisible(False)

        from PySide6.QtWidgets import QAbstractItemView

        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)

        main.addWidget(self.table)
        self.no_data_label = QLabel("No data found")
        self.no_data_label.setAlignment(Qt.AlignCenter)
        self.no_data_label.setStyleSheet("font-size:18px;color:#999;padding:20px;")
        self.no_data_label.hide()
        main.addWidget(self.no_data_label)

        # ---------- SIGNALS ----------
        self.from_dt.dateChanged.connect(self.on_filter_changed)
        self.serial_prefix.activated.connect(self.on_filter_changed)

        self.to_dt.dateChanged.connect(self.on_filter_changed)
        self.status.activated.connect(self.on_filter_changed)

        self.search_unique.textChanged.connect(self.on_search_text_changed)

        self.btn_prev.clicked.connect(self.prev_page)
        self.btn_next.clicked.connect(self.next_page)
        self.btn_excel.clicked.connect(self.export_excel)
        self.btn_delete.clicked.connect(self.open_delete_dialog)

        self.load()
        self.load_serial_prefixes()
        self.status.showPopup = lambda: self.show_popup_smooth(self.status)
        self.serial_prefix.showPopup = lambda: self.show_popup_smooth(
            self.serial_prefix
        )

    def smooth_dropdown(self, combo):
        popup = combo.view().window()
        popup.setWindowOpacity(0)

        self.dropdown_anim = QPropertyAnimation(popup, b"windowOpacity")
        self.dropdown_anim.setDuration(120)
        self.dropdown_anim.setStartValue(0)
        self.dropdown_anim.setEndValue(1)
        self.dropdown_anim.start()

    def show_popup_smooth(self, combo):
        QComboBox.showPopup(combo)
        self.smooth_dropdown(combo)

    def open_delete_dialog(self):
        dlg = QDialog(self)
        dlg.setWindowTitle("Delete Record")
        dlg.resize(420, 220)

        layout = QVBoxLayout(dlg)

        batch_input = QLineEdit()
        batch_input.setPlaceholderText("Batch Number")

        serial_input = QLineEdit()
        serial_input.setPlaceholderText("Serial Number")

        btn_delete = QPushButton("DELETE")
        btn_delete.setStyleSheet(
            "background:#c62828;color:white;font-weight:bold;padding:10px;"
        )
        serial_input.textChanged.connect(
            lambda: serial_input.setText(serial_input.text().upper())
        )

        layout.addWidget(QLabel("Batch No"))
        layout.addWidget(batch_input)

        layout.addWidget(QLabel("Serial No"))
        layout.addWidget(serial_input)

        layout.addSpacing(10)
        layout.addWidget(btn_delete)

        def confirm_delete():
            batch = batch_input.text().strip()
            serial = serial_input.text().strip()

            if not batch or not serial:
                TextToast("Enter Batch & Serial", self).show_bottom()
                return

            success, msg = backup_and_delete_record(batch, serial.upper())

            if success:
                TextToast(
                    f"Deleted & Backed Up: {batch} / {serial}", self
                ).show_bottom()
                dlg.close()
                self.load()
            else:
                TextToast(f"No Record {msg}", self).show_bottom()

        btn_delete.clicked.connect(confirm_delete)

        dlg.exec()

    def load_serial_prefixes(self, force=False):
        import time

        now = time.time()

        # Use cache if not expired and no new data
        if not force and not self.prefix_dirty:
            if now - self.last_prefix_load_time < self.prefix_cache_seconds:
                print("Prefix cache hit — skipping DB")
                return

        print("Loading serial prefixes from DB...")

        conn = psycopg2.connect(**DB)
        cur = conn.cursor()

        # FAST prefix query
        cur.execute(
            f"""
            SELECT DISTINCT UPPER(LEFT(serial_no, 1))
            FROM {TABLE}
            WHERE serial_no IS NOT NULL
            AND serial_no <> ''
            AND LEFT(serial_no, 1) ~* '[A-Z]'
            ORDER BY UPPER(LEFT(serial_no, 1))
            """
        )

        rows = cur.fetchall()

        self.serial_prefix.clear()
        self.serial_prefix.addItem("ALL")

        for (prefix,) in rows:
            if prefix:
                self.serial_prefix.addItem(prefix)

        cur.close()
        conn.close()

        self.last_prefix_load_time = now
        self.prefix_dirty = False

    def on_search_text_changed(self, text):
        # restart debounce timer on each key press
        self.search_timer.start(400)  # milliseconds

    def on_filter_changed(self, *args):
        # debounce all filters
        self.search_timer.start(400)

    def show_three_image_dialog(self, color_img, front_img, back_img):
        dlg = QDialog(self)
        dlg.setWindowTitle("Inspection Images")
        dlg.resize(900, 500)

        main_layout = QHBoxLayout(dlg)

        def make_view(img_bytes, title):
            if not img_bytes:
                lbl = QLabel("No Image")
                lbl.setAlignment(Qt.AlignCenter)
                return lbl

            pix = QPixmap()
            pix.loadFromData(bytes(img_bytes))

            view = ZoomableImageView(pix)
            view.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)


            vbox = QVBoxLayout()
            title_lbl = QLabel(title)
            title_lbl.setAlignment(Qt.AlignCenter)
            title_lbl.setStyleSheet("font-weight:bold;")

            vbox.addWidget(title_lbl)
            vbox.addWidget(view)

            w = QWidget()
            w.setLayout(vbox)
            return w

        main_layout.addWidget(make_view(color_img, "Color Image"))
        main_layout.addWidget(make_view(front_img, "Front MPI"))
        main_layout.addWidget(make_view(back_img, "Back MPI"))

        dlg.exec()

    def show_single_image_dialog(self, img_bytes, title):
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        dlg.setMinimumSize(300, 300)


        pix = QPixmap()
        pix.loadFromData(bytes(img_bytes))

        view = ZoomableImageView(pix)
        view.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)


        lay = QVBoxLayout(dlg)
        title_lbl = QLabel(title)
        title_lbl.setAlignment(Qt.AlignCenter)
        title_lbl.setStyleSheet("font-weight:bold;font-size:16px;")

        lay.addWidget(title_lbl)
        lay.addWidget(view)

        dlg.exec()

    # ---------- LOAD ----------

    def eventFilter(self, obj, event):
        if not hasattr(self, "table") or self.table is None:
            return False

        if obj == self.table.viewport() and event.type() == QEvent.MouseMove:
            pos = event.position().toPoint()
            index = self.table.indexAt(pos)

            if index.isValid():
                hover_row = index.row()

                for r in range(self.table.rowCount()):
                    for c in range(self.table.columnCount()):
                        item = self.table.item(r, c)
                        if item:
                            # restore original row color
                            if hasattr(item, "_orig_color"):
                                item.setBackground(item._orig_color)

                            # hover highlight
                            if r == hover_row:
                                item.setBackground(QColor("#e3f2fd"))

        return super().eventFilter(obj, event)

    def load(self):
        self.table.setRowCount(0)

        f = datetime.combine(self.from_dt.date().toPython(), time.min)
        t = datetime.combine(self.to_dt.date().toPython(), time.max)
        unique_text = self.search_unique.text().strip()
        offset = (self.current_page - 1) * self.page_size

        rows, self.total_rows = fetch_report(
            f,
            t,
            self.status.currentText(),
            unique_text,
            self.page_size,
            offset,
            self.serial_prefix.currentText(),
        )

        # ✅ NO DATA CASE
        if not rows:
            self.table.hide()
            self.no_data_label.show()
            self.page_lbl.setText("Page 0 / 0")

            TextToast("No data found for selected filters", self).show_bottom()

            return
        else:
            self.table.show()
            self.no_data_label.hide()

        search_text = self.search_unique.text().strip().lower()

        for r in rows:
            row = self.table.rowCount()
            self.table.insertRow(row)
            self.table.setRowHeight(row, 140)

            is_ok = r[9] == "OK"
            row_bg = QColor("#e8f5e9") if is_ok else QColor("#ffebee")

            # TEXT COLUMNS
            for c in range(6):
                text = str(r[c])
                item = QTableWidgetItem(text)

                item.setBackground(row_bg)
                item._orig_color = row_bg

                # Highlight search match
                if search_text and search_text in text.lower():
                    item.setBackground(QColor("#fff59d"))

                self.table.setItem(row, c, item)

            # STATUS BADGE
            status_lbl = QLabel(r[9])
            status_lbl.setAlignment(Qt.AlignCenter)

            status_lbl.setStyleSheet(
                """
                QLabel {
                    background:%s;
                    color:white;
                    padding:4px 14px;
                    border-radius:12px;
                    font-weight:bold;
                }
                """
                % ("#2e7d32" if is_ok else "#c62828")
            )

            self.table.setCellWidget(row, 9, status_lbl)

            # DATE & TIME
            if r[10]:
                date_item = QTableWidgetItem(r[10].strftime("%Y-%m-%d"))
                time_item = QTableWidgetItem(r[10].strftime("%H:%M:%S"))

                date_item.setBackground(row_bg)
                time_item.setBackground(row_bg)

                date_item._orig_color = row_bg
                time_item._orig_color = row_bg

                self.table.setItem(row, 10, date_item)
                self.table.setItem(row, 11, time_item)

            # IMAGES
            self._set_image(row, 6, r[6])
            self._set_image(row, 7, r[7])
            self._set_image(row, 8, r[8])
        from PySide6.QtCore import QPropertyAnimation
        from PySide6.QtWidgets import QGraphicsOpacityEffect

        self.fade_effect = QGraphicsOpacityEffect(self.table)
        self.table.setGraphicsEffect(self.fade_effect)

        self.fade_anim = QPropertyAnimation(self.fade_effect, b"opacity")
        self.fade_anim.setDuration(300)
        self.fade_anim.setStartValue(0)
        self.fade_anim.setEndValue(1)
        self.fade_anim.start()

        total_pages = max(1, (self.total_rows + self.page_size - 1) // self.page_size)
        self.page_lbl.setText(f"Page {self.current_page} / {total_pages}")

        self.btn_prev.setEnabled(self.current_page > 1)
        self.btn_next.setEnabled(self.current_page < total_pages)

    def reset_and_load(self):
        self.current_page = 1
        self.load()

    def next_page(self):
        self.current_page += 1
        self.load()

    def prev_page(self):
        if self.current_page > 1:
            self.current_page -= 1
            self.load()

    def show_image_dialog_pixmap(self, pix):
        dlg = QDialog(self)
        dlg.setWindowTitle("Image View")
        dlg.resize(700, 700)

        lbl = QLabel(alignment=Qt.AlignCenter)
        lbl.setPixmap(pix.scaled(680, 680, Qt.KeepAspectRatio))

        lay = QVBoxLayout(dlg)
        lay.addWidget(lbl)
        dlg.exec()

    def _set_image(self, row, col, img):
        if not img:
            return

        pix = QPixmap()

        thumb = compress_image_bytes(img)
        pix.loadFromData(bytes(thumb if thumb else img))

        lbl = QLabel()
        lbl.setAlignment(Qt.AlignCenter)
        lbl.setPixmap(pix.scaled(90, 60, Qt.KeepAspectRatio))
        lbl.setCursor(Qt.PointingHandCursor)

        title_map = {
            6: "Color Image",
            7: "Front MPI",
            8: "Back MPI",
        }
        title = title_map.get(col, "Image")

        def open_single_image(event, img_bytes=img, t=title):
            self.show_single_image_dialog(img_bytes, t)

        lbl.mousePressEvent = open_single_image
        self.table.setCellWidget(row, col, lbl)

    def export_excel(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Excel", "", "Excel Files (*.xlsx)"
        )
        if not path:
            return

        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"

        f = datetime.combine(self.from_dt.date().toPython(), time.min)
        t = datetime.combine(self.to_dt.date().toPython(), time.max)
        unique_text = self.search_unique.text().strip()

        # Start timer
        self.export_timer = QElapsedTimer()
        self.export_timer.start()

        # Show floating toast
        self.export_toast = ExportToast(self)
        self.export_toast.show_top_right()

        # Start export thread
        total_rows = count_export_rows(
            f,
            t,
            self.status.currentText(),
            unique_text,
            self.serial_prefix.currentText(),
        )

        self.export_thread = HugeExcelExportThread(
            f,
            t,
            self.status.currentText(),
            unique_text,
            self.serial_prefix.currentText(),  # ✅ pass prefix here
            path,
            total_rows,
        )

        self.export_thread.progress.connect(self.on_export_progress)
        self.export_thread.done.connect(self.on_export_finished)
        self.export_thread.error.connect(self.on_export_error)

        self.export_thread.start()

    def on_export_progress(self, percent):
        secs = self.export_timer.elapsed() / 1000
        self.export_toast.update_text(f"Exporting... {percent}% | {secs:.1f}s")

    def on_export_finished(self, path):
        self.export_toast.close()
        TextToast("Excel export completed successfully", self).show_bottom()

    def on_export_error(self, msg):
        print("EXPORT ERROR:", msg)
        self.export_toast.close()
        TextToast(f"Export failed: {msg}", self).show_bottom()

    def show_image_dialog(self, img_bytes):
        dlg = QDialog(self)
        dlg.setWindowTitle("Image View")


        pix = QPixmap()
        pix.loadFromData(bytes(img_bytes))

        lbl = QLabel(alignment=Qt.AlignCenter)
        lbl.setPixmap(pix.scaled(560, 560, Qt.KeepAspectRatio))

        lay = QVBoxLayout(dlg)
        lay.addWidget(lbl)

        dlg.exec()


# ================= MAIN =================
class Main(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Camera Inspection System")
        self.setMinimumSize(600, 400)
        self.resize(1200, 800)

        self.loading = LoadingOverlay(self)


        nav = QHBoxLayout()
        self.stack = QStackedWidget()

        # ---- Pages ----
        self.home = Home()
        self.operator = Operator()
        self.report = Report()

        # ---- Add pages to stack (CRITICAL) ----
        self.stack.addWidget(self.home)
        self.stack.addWidget(self.operator)
        self.stack.addWidget(self.report)

        # ---- Navigation buttons (NO UI change) ----
        btn_home = QPushButton("Home")
        btn_operator = QPushButton("Operator")
        btn_report = QPushButton("Report")

        btn_home.clicked.connect(self.go_home)
        btn_operator.clicked.connect(self.go_operator)
        btn_report.clicked.connect(self.go_report)

        nav.addWidget(btn_home)
        nav.addWidget(btn_operator)
        nav.addWidget(btn_report)
        nav.addStretch()

        # ---- Refresh connections ----
        self.operator.record_saved.connect(
            lambda: setattr(self.report, "prefix_dirty", True)
        )
        self.operator.record_saved.connect(self.report.load)
        self.operator.record_saved.connect(self.home.refresh)
        self.report.btn_delete.clicked.connect(self.home.refresh)

        # ---- Layout ----
        lay = QVBoxLayout(self)
        lay.addLayout(nav)
        lay.addWidget(self.stack)
        lay.setStretch(0, 0)  # navbar small
        lay.setStretch(1, 1)  # content grows


        # ---- Default page ----
        self.stack.setCurrentWidget(self.home)

    def show_loading(self):
        self.loading.show_overlay(self)

    def hide_loading(self):
        self.loading.hide()

    def go_home(self):
        self.show_loading()
        self.operator.on_leave()
        self.stack.setCurrentWidget(self.home)
        self.home.refresh()
        self.hide_loading()

    def go_operator(self):
        self.show_loading()
        self.stack.setCurrentWidget(self.operator)
        self.operator.on_enter()
        self.hide_loading()

    def go_report(self):
        self.show_loading()
        self.operator.on_leave()
        self.stack.setCurrentWidget(self.report)

        self.report.load_serial_prefixes()
        self.report.load()

        self.hide_loading()

    def closeEvent(self, event):
        if self.operator.socket_thread:
            print("Stopping socket thread")
            self.operator.socket_thread.stop()
            self.operator.socket_thread.wait()
        event.accept()


# ================= RUN =================
if __name__ == "__main__":
    init_db()
    app = QApplication(sys.argv)
    w = Main()
    w.show()
    sys.exit(app.exec())

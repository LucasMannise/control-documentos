import sys
import sqlite3
import shutil
import os
from pathlib import Path
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from PySide6.QtWidgets import QDialogButtonBox

from PySide6.QtCore import Qt, QDate, QUrl
from PySide6.QtGui import QPixmap, QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QMainWindow,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QFormLayout,
    QLabel,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QMessageBox,
    QDialog,
    QLineEdit,
    QDateEdit,
    QCheckBox,
    QScrollArea,
    QFrame,
    QGridLayout,
    QSizePolicy,
    QFileDialog,
    QListWidget,
    QHeaderView,
    QListWidgetItem,
)

# -------------------- DB --------------------
APP_NAME = "ControlDocumentos"
APP_VERSION = "1.0.0"

def appdata_dir() -> Path:
    base = Path(os.environ.get("APPDATA", str(Path.home())))
    p = base / APP_NAME
    p.mkdir(parents=True, exist_ok=True)
    return p

DB_PATH = appdata_dir() / "app.db"
UPLOADS_DIR = appdata_dir() / "uploads"
UPLOADS_DIR.mkdir(parents=True, exist_ok=True)

ICONS_DIR = Path(__file__).resolve().parent / "icons"
ICON_DOC_MISSING = str(ICONS_DIR / "doc_missing.png")



def get_conn():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row  # ✅ acceso por nombre
    return conn


def init_db():
    with get_conn() as conn:
        # ✅ Creamos con TODAS las columnas (si ya existe, no pisa)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS estudiantes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                nacimiento TEXT NOT NULL,
                tel_madre TEXT,
                tel_padre TEXT,
                tel_otro TEXT,

                aptitud_vence TEXT,
                cedula_vence TEXT,
                vacunas_vence TEXT,

                estado TEXT NOT NULL,

                doc_aptitud TEXT DEFAULT '',
                doc_cedula TEXT DEFAULT '',
                doc_vacunas TEXT DEFAULT '',

                avisado_aptitud INTEGER DEFAULT 0,
                avisado_cedula INTEGER DEFAULT 0,
                avisado_vacunas INTEGER DEFAULT 0,

                permiso_imagen INTEGER DEFAULT 0,
                retiro_solo INTEGER DEFAULT 0,
                comedor_desayuno INTEGER DEFAULT 0,
                comedor_almuerzo INTEGER DEFAULT 0,
                comedor_merienda INTEGER DEFAULT 0
            )
        """)
        conn.commit()

        # ---- Migración: agregar columnas si no existen ----
        cur = conn.cursor()
        cur.execute("PRAGMA table_info(estudiantes)")
        cols = {row[1] for row in cur.fetchall()}  # row[1] = nombre columna

        def add_col(nombre_col, tipo="TEXT", default=None):
            sql = f"ALTER TABLE estudiantes ADD COLUMN {nombre_col} {tipo}"
            if default is not None:
                sql += f" DEFAULT {default}"
            conn.execute(sql)
            conn.commit()

        # Docs adjuntos (faltaban en tu CREATE inicial)
        if "doc_aptitud" not in cols:
            add_col("doc_aptitud", "TEXT", "''")
        if "doc_cedula" not in cols:
            add_col("doc_cedula", "TEXT", "''")
        if "doc_vacunas" not in cols:
            add_col("doc_vacunas", "TEXT", "''")

        # Avisados
        if "avisado_aptitud" not in cols:
            add_col("avisado_aptitud", "INTEGER", 0)
        if "avisado_cedula" not in cols:
            add_col("avisado_cedula", "INTEGER", 0)
        if "avisado_vacunas" not in cols:
            add_col("avisado_vacunas", "INTEGER", 0)

        # Permisos y comedor
        if "permiso_imagen" not in cols:
            add_col("permiso_imagen", "INTEGER", 0)
        if "retiro_solo" not in cols:
            add_col("retiro_solo", "INTEGER", 0)
        if "comedor_desayuno" not in cols:
            add_col("comedor_desayuno", "INTEGER", 0)
        if "comedor_almuerzo" not in cols:
            add_col("comedor_almuerzo", "INTEGER", 0)
        if "comedor_merienda" not in cols:
            add_col("comedor_merienda", "INTEGER", 0)


def db_insert_estudiante(d: dict) -> int:
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO estudiantes (
                nombre, nacimiento, tel_madre, tel_padre, tel_otro,
                aptitud_vence, cedula_vence, vacunas_vence, estado,
                doc_aptitud, doc_cedula, doc_vacunas,
                permiso_imagen, retiro_solo, comedor_desayuno, comedor_almuerzo, comedor_merienda
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            d["nombre"], d["nacimiento"],
            d.get("tel_madre", ""), d.get("tel_padre", ""), d.get("tel_otro", ""),
            d.get("aptitud", ""), d.get("cedula", ""), d.get("vacunas", ""), d.get("estado", "✅ Completo"),
            d.get("doc_aptitud", ""), d.get("doc_cedula", ""), d.get("doc_vacunas", ""),
            int(d.get("permiso_imagen", 0) or 0),
            int(d.get("retiro_solo", 0) or 0),
            int(d.get("comedor_desayuno", 0) or 0),
            int(d.get("comedor_almuerzo", 0) or 0),
            int(d.get("comedor_merienda", 0) or 0),
        ))
        conn.commit()
        return cur.lastrowid


def db_list_estudiantes():
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT
                id, nombre, nacimiento, tel_madre, tel_padre, tel_otro,
                aptitud_vence, cedula_vence, vacunas_vence, estado,
                doc_aptitud, doc_cedula, doc_vacunas,
                avisado_aptitud, avisado_cedula, avisado_vacunas,
                permiso_imagen, retiro_solo, comedor_desayuno, comedor_almuerzo, comedor_merienda
            FROM estudiantes
            ORDER BY nombre COLLATE NOCASE
        """)
        return cur.fetchall()


def db_delete_estudiante(estudiante_id: int):
    with get_conn() as conn:
        conn.execute("DELETE FROM estudiantes WHERE id = ?", (estudiante_id,))
        conn.commit()


def db_get_estudiante(estudiante_id: int):
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("""
            SELECT
                id, nombre, nacimiento, tel_madre, tel_padre, tel_otro,
                aptitud_vence, cedula_vence, vacunas_vence, estado,
                doc_aptitud, doc_cedula, doc_vacunas,
                permiso_imagen, retiro_solo, comedor_desayuno, comedor_almuerzo, comedor_merienda
            FROM estudiantes
            WHERE id = ?
        """, (estudiante_id,))
        return cur.fetchone()


def db_set_avisado(estudiante_id: int, campo: str, valor: int):
    if campo not in {"avisado_aptitud", "avisado_cedula", "avisado_vacunas"}:
        return
    with get_conn() as conn:
        conn.execute(f"UPDATE estudiantes SET {campo} = ? WHERE id = ?", (int(valor), int(estudiante_id)))
        conn.commit()


def db_update_estudiante(estudiante_id: int, d: dict):
    with get_conn() as conn:
        conn.execute("""
            UPDATE estudiantes
            SET nombre = ?,
                nacimiento = ?,
                tel_madre = ?,
                tel_padre = ?,
                tel_otro = ?,
                aptitud_vence = ?,
                cedula_vence = ?,
                vacunas_vence = ?,
                estado = ?,
                doc_aptitud = ?,
                doc_cedula = ?,
                doc_vacunas = ?,
                permiso_imagen = ?,
                retiro_solo = ?,
                comedor_desayuno = ?,
                comedor_almuerzo = ?,
                comedor_merienda = ?
            WHERE id = ?
        """, (
            d["nombre"], d["nacimiento"],
            d.get("tel_madre", ""), d.get("tel_padre", ""), d.get("tel_otro", ""),
            d.get("aptitud", ""), d.get("cedula", ""), d.get("vacunas", ""),
            d.get("estado", "✅ Completo"),
            d.get("doc_aptitud", ""), d.get("doc_cedula", ""), d.get("doc_vacunas", ""),
            int(d.get("permiso_imagen", 0) or 0),
            int(d.get("retiro_solo", 0) or 0),
            int(d.get("comedor_desayuno", 0) or 0),
            int(d.get("comedor_almuerzo", 0) or 0),
            int(d.get("comedor_merienda", 0) or 0),
            int(estudiante_id)
        ))
        conn.commit()


# -------------------- UI helpers --------------------
def qdate_to_str(qd: QDate) -> str:
    return qd.toString("yyyy-MM-dd")


def parse_date_yyyy_mm_dd(s: str):
    if not s:
        return None
    d = QDate.fromString(s, "yyyy-MM-dd")
    return d if d.isValid() else None


def dias_hasta(fecha_str: str):
    d = parse_date_yyyy_mm_dd(fecha_str)
    if not d:
        return None
    hoy = QDate.currentDate()
    return hoy.daysTo(d)


ALERTA_DIAS = 21  # 3 semanas


def fmt_fecha_ddmmyyyy(fecha_str: str) -> str:
    """Convierte yyyy-MM-dd -> dd/MM/yyyy para mostrar."""
    if not fecha_str:
        return ""
    qd = QDate.fromString(fecha_str, "yyyy-MM-dd")
    return qd.toString("dd/MM/yyyy") if qd.isValid() else fecha_str


def edad_desde_nacimiento(nacimiento_str: str):
    d = parse_date_yyyy_mm_dd(nacimiento_str)
    if not d:
        return None
    hoy = QDate.currentDate()
    edad = hoy.year() - d.year()
    if (hoy.month(), hoy.day()) < (d.month(), d.day()):
        edad -= 1
    return edad


EXPORT_COLUMNS = [
    # key, header, getter(row_dict)
    ("id", "ID", lambda r: r["id"]),
    ("nombre", "Nombre", lambda r: r["nombre"]),
    ("nacimiento", "Nacimiento", lambda r: fmt_fecha_ddmmyyyy(r["nacimiento"]) if r["nacimiento"] else ""),
    ("edad", "Edad", lambda r: edad_desde_nacimiento(r["nacimiento"]) if r["nacimiento"] else ""),

    ("tel_madre", "Tel. madre", lambda r: r["tel_madre"]),
    ("tel_padre", "Tel. padre", lambda r: r["tel_padre"]),
    ("tel_otro", "Tel. otro", lambda r: r["tel_otro"]),

    ("aptitud_vence", "Aptitud física (vence)", lambda r: fmt_fecha_ddmmyyyy(r["aptitud_vence"]) if r["aptitud_vence"] else ""),
    ("cedula_vence", "Cédula (vence)", lambda r: fmt_fecha_ddmmyyyy(r["cedula_vence"]) if r["cedula_vence"] else ""),
    ("vacunas_vence", "Carné vacunas (vence)", lambda r: fmt_fecha_ddmmyyyy(r["vacunas_vence"]) if r["vacunas_vence"] else ""),
    ("estado", "Estado", lambda r: r["estado"]),

    ("permiso_imagen", "Permiso de imagen", lambda r: "Sí" if r["permiso_imagen"] else "No"),
    ("retiro_solo", "Retiro solo", lambda r: "Sí" if r["retiro_solo"] else "No"),

    ("comedor_desayuno", "Comedor: desayuno", lambda r: "Sí" if r["comedor_desayuno"] else "No"),
    ("comedor_almuerzo", "Comedor: almuerzo", lambda r: "Sí" if r["comedor_almuerzo"] else "No"),
    ("comedor_merienda", "Comedor: merienda", lambda r: "Sí" if r["comedor_merienda"] else "No"),
]


# -------------------- Dialogo --------------------
class DialogoEstudiante(QDialog):
    def __init__(self, parent=None, datos_iniciales=None, estudiante_id=None):
        super().__init__(parent)
        self.setWindowTitle("Agregar estudiante" if not estudiante_id else "Editar estudiante")
        self.setModal(True)
        self.resize(600, 560)

        self.estudiante_id = estudiante_id

        self.doc_aptitud = (datos_iniciales or {}).get("doc_aptitud", "") if datos_iniciales else ""
        self.doc_cedula = (datos_iniciales or {}).get("doc_cedula", "") if datos_iniciales else ""
        self.doc_vacunas = (datos_iniciales or {}).get("doc_vacunas", "") if datos_iniciales else ""

        layout = QVBoxLayout(self)

        # ---- Scroll para el contenido ----
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)

        contenido = QWidget()
        contenido_layout = QVBoxLayout(contenido)
        contenido_layout.setContentsMargins(0, 0, 0, 0)
        contenido_layout.setSpacing(10)

        scroll.setWidget(contenido)
        layout.addWidget(scroll, 1)

        form = QFormLayout()
        self.nombre = QLineEdit()
        self.nombre.setPlaceholderText("Ej: Juan Pérez")

        self.nacimiento = QDateEdit()
        self.nacimiento.setCalendarPopup(True)
        self.nacimiento.setDisplayFormat("yyyy-MM-dd")
        self.nacimiento.setDate(QDate.currentDate().addYears(-12))

        self.tel_madre = QLineEdit()
        self.tel_madre.setPlaceholderText("Opcional")
        self.tel_padre = QLineEdit()
        self.tel_padre.setPlaceholderText("Opcional")
        self.tel_otro = QLineEdit()
        self.tel_otro.setPlaceholderText("Opcional (abuela/tutor/etc.)")

        hoy = QDate.currentDate()

        self.vence_aptitud = QDateEdit()
        self.vence_aptitud.setCalendarPopup(True)
        self.vence_aptitud.setDisplayFormat("yyyy-MM-dd")
        self.vence_aptitud.setDate(hoy.addMonths(6))

        self.vence_cedula = QDateEdit()
        self.vence_cedula.setCalendarPopup(True)
        self.vence_cedula.setDisplayFormat("yyyy-MM-dd")
        self.vence_cedula.setDate(hoy.addYears(3))

        self.vence_vacunas = QDateEdit()
        self.vence_vacunas.setCalendarPopup(True)
        self.vence_vacunas.setDisplayFormat("yyyy-MM-dd")
        self.vence_vacunas.setDate(hoy.addYears(1))

        self.falta_aptitud = QCheckBox("Falta Aptitud física")
        self.falta_cedula = QCheckBox("Falta Cédula")
        self.falta_vacunas = QCheckBox("Falta Carné de vacunas")

        form.addRow("Nombre completo *", self.nombre)
        form.addRow("Fecha de nacimiento", self.nacimiento)
        form.addRow("Tel. madre", self.tel_madre)
        form.addRow("Tel. padre", self.tel_padre)
        form.addRow("Tel. otro contacto", self.tel_otro)
        form.addRow("Aptitud física (vence)", self.vence_aptitud)
        form.addRow("Cédula (vence)", self.vence_cedula)
        form.addRow("Carné vacunas (vence)", self.vence_vacunas)

        contenido_layout.addLayout(form)

        # ---- Permisos y comedor ----
        contenido_layout.addSpacing(8)
        contenido_layout.addWidget(QLabel("Permisos y comedor:"))

        self.permiso_imagen = QCheckBox("Permiso de imagen")
        self.retiro_solo = QCheckBox("Autorizado a retirarse solo")

        self.comedor_desayuno = QCheckBox("Comedor: desayuno")
        self.comedor_almuerzo = QCheckBox("Comedor: almuerzo")
        self.comedor_merienda = QCheckBox("Comedor: merienda")

        contenido_layout.addWidget(self.permiso_imagen)
        contenido_layout.addWidget(self.retiro_solo)
        contenido_layout.addWidget(self.comedor_desayuno)
        contenido_layout.addWidget(self.comedor_almuerzo)
        contenido_layout.addWidget(self.comedor_merienda)

        contenido_layout.addWidget(QLabel("Documentación faltante (si corresponde):"))
        contenido_layout.addWidget(self.falta_aptitud)
        contenido_layout.addWidget(self.falta_cedula)
        contenido_layout.addWidget(self.falta_vacunas)

        contenido_layout.addWidget(QLabel("Documentos adjuntos:"))

        # --- fila aptitud
        fila_docs1 = QHBoxLayout()
        self.btn_adj_aptitud = QPushButton("Adjuntar Aptitud física")
        self.btn_ver_aptitud = QPushButton("Ver")
        self.btn_quitar_aptitud = QPushButton("Quitar")

        fila_docs1.addWidget(self.btn_adj_aptitud)
        fila_docs1.addWidget(self.btn_ver_aptitud)
        fila_docs1.addWidget(self.btn_quitar_aptitud)

        self.btn_adj_aptitud.clicked.connect(lambda: self.adjuntar_archivo("aptitud"))
        self.btn_ver_aptitud.clicked.connect(lambda: self.ver_archivo(self.doc_aptitud))
        self.btn_quitar_aptitud.clicked.connect(lambda: self.quitar_archivo("aptitud"))

        contenido_layout.addLayout(fila_docs1)

        # --- fila cedula
        fila_docs2 = QHBoxLayout()
        self.btn_adj_cedula = QPushButton("Adjuntar Cédula")
        self.btn_ver_cedula = QPushButton("Ver")
        self.btn_quitar_cedula = QPushButton("Quitar")

        fila_docs2.addWidget(self.btn_adj_cedula)
        fila_docs2.addWidget(self.btn_ver_cedula)
        fila_docs2.addWidget(self.btn_quitar_cedula)

        self.btn_adj_cedula.clicked.connect(lambda: self.adjuntar_archivo("cedula"))
        self.btn_ver_cedula.clicked.connect(lambda: self.ver_archivo(self.doc_cedula))
        self.btn_quitar_cedula.clicked.connect(lambda: self.quitar_archivo("cedula"))

        contenido_layout.addLayout(fila_docs2)

        # --- fila vacunas
        fila_docs3 = QHBoxLayout()
        self.btn_adj_vacunas = QPushButton("Adjuntar Carné de vacunas")
        self.btn_ver_vacunas = QPushButton("Ver")
        self.btn_quitar_vacunas = QPushButton("Quitar")

        fila_docs3.addWidget(self.btn_adj_vacunas)
        fila_docs3.addWidget(self.btn_ver_vacunas)
        fila_docs3.addWidget(self.btn_quitar_vacunas)

        self.btn_adj_vacunas.clicked.connect(lambda: self.adjuntar_archivo("vacunas"))
        self.btn_ver_vacunas.clicked.connect(lambda: self.ver_archivo(self.doc_vacunas))
        self.btn_quitar_vacunas.clicked.connect(lambda: self.quitar_archivo("vacunas"))

        contenido_layout.addLayout(fila_docs3)

        # --- botones abajo (fuera del scroll)
        botones = QHBoxLayout()
        botones.addStretch()
        self.btn_cancelar = QPushButton("Cancelar")
        self.btn_guardar = QPushButton("Guardar")
        self.btn_cancelar.clicked.connect(self.reject)
        self.btn_guardar.clicked.connect(self.validar_y_guardar)
        botones.addWidget(self.btn_cancelar)
        botones.addWidget(self.btn_guardar)
        layout.addLayout(botones)

        # Precargar datos si vienen (modo editar)
        if datos_iniciales:
            self.nombre.setText(datos_iniciales.get("nombre", ""))

            qd = QDate.fromString(datos_iniciales.get("nacimiento", ""), "yyyy-MM-dd")
            if qd.isValid():
                self.nacimiento.setDate(qd)

            self.tel_madre.setText(datos_iniciales.get("tel_madre", "") or "")
            self.tel_padre.setText(datos_iniciales.get("tel_padre", "") or "")
            self.tel_otro.setText(datos_iniciales.get("tel_otro", "") or "")

            apt = (datos_iniciales.get("aptitud", "") or "").strip()
            ced = (datos_iniciales.get("cedula", "") or "").strip()
            vac = (datos_iniciales.get("vacunas", "") or "").strip()

            # ---- Precarga permisos y comedor ----
            self.permiso_imagen.setChecked(int(datos_iniciales.get("permiso_imagen", 0) or 0) == 1)
            self.retiro_solo.setChecked(int(datos_iniciales.get("retiro_solo", 0) or 0) == 1)
            self.comedor_desayuno.setChecked(int(datos_iniciales.get("comedor_desayuno", 0) or 0) == 1)
            self.comedor_almuerzo.setChecked(int(datos_iniciales.get("comedor_almuerzo", 0) or 0) == 1)
            self.comedor_merienda.setChecked(int(datos_iniciales.get("comedor_merienda", 0) or 0) == 1)

            if apt:
                q = QDate.fromString(apt, "yyyy-MM-dd")
                if q.isValid():
                    self.vence_aptitud.setDate(q)
            else:
                self.falta_aptitud.setChecked(True)

            if ced:
                q = QDate.fromString(ced, "yyyy-MM-dd")
                if q.isValid():
                    self.vence_cedula.setDate(q)
            else:
                self.falta_cedula.setChecked(True)

            if vac:
                q = QDate.fromString(vac, "yyyy-MM-dd")
                if q.isValid():
                    self.vence_vacunas.setDate(q)
            else:
                self.falta_vacunas.setChecked(True)

        self.datos = None

        self.btn_ver_aptitud.setEnabled(bool(self.doc_aptitud))
        self.btn_ver_cedula.setEnabled(bool(self.doc_cedula))
        self.btn_ver_vacunas.setEnabled(bool(self.doc_vacunas))

    def validar_y_guardar(self):
        nombre = self.nombre.text().strip()
        if not nombre:
            QMessageBox.warning(self, "Falta información", "El nombre completo es obligatorio.")
            return

        aptitud = "" if self.falta_aptitud.isChecked() else qdate_to_str(self.vence_aptitud.date())
        cedula = "" if self.falta_cedula.isChecked() else qdate_to_str(self.vence_cedula.date())
        vacunas = "" if self.falta_vacunas.isChecked() else qdate_to_str(self.vence_vacunas.date())

        estado = self.calcular_estado(aptitud, cedula, vacunas)

        self.datos = {
            "nombre": nombre,
            "nacimiento": qdate_to_str(self.nacimiento.date()),
            "tel_madre": self.tel_madre.text().strip(),
            "tel_padre": self.tel_padre.text().strip(),
            "tel_otro": self.tel_otro.text().strip(),
            "aptitud": aptitud,
            "cedula": cedula,
            "vacunas": vacunas,
            "estado": estado,
            "doc_aptitud": getattr(self, "doc_aptitud", ""),
            "doc_cedula": getattr(self, "doc_cedula", ""),
            "doc_vacunas": getattr(self, "doc_vacunas", ""),
            "permiso_imagen": 1 if self.permiso_imagen.isChecked() else 0,
            "retiro_solo": 1 if self.retiro_solo.isChecked() else 0,
            "comedor_desayuno": 1 if self.comedor_desayuno.isChecked() else 0,
            "comedor_almuerzo": 1 if self.comedor_almuerzo.isChecked() else 0,
            "comedor_merienda": 1 if self.comedor_merienda.isChecked() else 0,
        }
        self.accept()

    def calcular_estado(self, aptitud: str, cedula: str, vacunas: str) -> str:
        faltantes = []
        if not aptitud:
            faltantes.append("Aptitud")
        if not cedula:
            faltantes.append("Cédula")
        if not vacunas:
            faltantes.append("Vacunas")

        if faltantes:
            return "⚠️ Falta: " + ", ".join(faltantes)
        return "✅ Completo"

    def adjuntar_archivo(self, tipo: str):
        if not self.estudiante_id:
            QMessageBox.information(
                self,
                "Adjuntar",
                "Primero guardá el estudiante y luego adjuntá desde Editar."
            )
            return

        archivo, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar archivo",
            "",
            "Imágenes o PDF (*.png *.jpg *.jpeg *.pdf);;Todos (*.*)"
        )
        if not archivo:
            return

        src = Path(archivo)
        dest_dir = UPLOADS_DIR / str(self.estudiante_id)
        dest_dir.mkdir(parents=True, exist_ok=True)

        # borrar anteriores del mismo tipo
        for old in dest_dir.glob(f"{tipo}.*"):
            try:
                old.unlink()
            except Exception:
                pass

        dest = dest_dir / f"{tipo}{src.suffix.lower()}"
        shutil.copy2(src, dest)

        ruta = str(dest)
        if tipo == "aptitud":
            self.doc_aptitud = ruta
            self.btn_ver_aptitud.setEnabled(True)
        elif tipo == "cedula":
            self.doc_cedula = ruta
            self.btn_ver_cedula.setEnabled(True)
        elif tipo == "vacunas":
            self.doc_vacunas = ruta
            self.btn_ver_vacunas.setEnabled(True)

        QMessageBox.information(self, "Adjuntar", "Archivo adjuntado correctamente.")

    def quitar_archivo(self, tipo: str):
        if not self.estudiante_id:
            QMessageBox.information(self, "Quitar", "Primero guardá el estudiante y luego quitá desde Editar.")
            return

        resp = QMessageBox.question(self, "Quitar documento", "¿Seguro que querés eliminar el documento adjunto?")
        if resp != QMessageBox.Yes:
            return

        dest_dir = Path("data") / "uploads" / str(self.estudiante_id)

        borrado = False
        if dest_dir.exists():
            for old in dest_dir.glob(f"{tipo}.*"):
                try:
                    old.unlink()
                    borrado = True
                except Exception:
                    pass

        # limpiar ruta en memoria y UI
        if tipo == "aptitud":
            self.doc_aptitud = ""
            self.btn_ver_aptitud.setEnabled(False)
        elif tipo == "cedula":
            self.doc_cedula = ""
            self.btn_ver_cedula.setEnabled(False)
        elif tipo == "vacunas":
            self.doc_vacunas = ""
            self.btn_ver_vacunas.setEnabled(False)

        QMessageBox.information(self, "Quitar", "Documento eliminado." if borrado else "No había documento para eliminar.")

    def ver_archivo(self, ruta: str):
        if not ruta:
            QMessageBox.warning(self, "Ver", "No hay archivo adjunto.")
            return

        p = Path(ruta)
        if not p.exists():
            QMessageBox.warning(self, "Ver", "El archivo no existe (quizás se movió o borró).")
            return

        if p.suffix.lower() in [".png", ".jpg", ".jpeg"]:
            dlg = QDialog(self)
            dlg.setWindowTitle("Vista previa")
            dlg.resize(800, 600)
            lay = QVBoxLayout(dlg)
            lbl = QLabel()
            lbl.setAlignment(Qt.AlignCenter)
            pix = QPixmap(str(p))
            lbl.setPixmap(pix.scaled(780, 560, Qt.KeepAspectRatio, Qt.SmoothTransformation))
            lay.addWidget(lbl)
            dlg.exec()
            return

        QDesktopServices.openUrl(QUrl.fromLocalFile(str(p)))


class DialogoExportar(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Exportar a Excel")
        self.resize(520, 520)

        layout = QVBoxLayout(self)

        info = QLabel("Marcá los estudiantes que querés exportar:")
        info.setStyleSheet("font-weight:600;")
        layout.addWidget(info)

        self.lista = QListWidget()
        layout.addWidget(self.lista, 1)

        # Cargar estudiantes
        self.items_por_id = {}
        for fila in db_list_estudiantes():
            eid = fila[0]
            nombre = fila[1]

            it = QListWidgetItem(nombre)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked)
            it.setData(Qt.UserRole, eid)

            self.lista.addItem(it)
            self.items_por_id[eid] = it

        # Botones rápidos
        fila_acciones = QHBoxLayout()
        btn_todos = QPushButton("Marcar todos")
        btn_ninguno = QPushButton("Desmarcar todos")
        btn_todos.clicked.connect(self.marcar_todos)
        btn_ninguno.clicked.connect(self.desmarcar_todos)
        fila_acciones.addWidget(btn_todos)
        fila_acciones.addWidget(btn_ninguno)
        fila_acciones.addStretch()
        layout.addLayout(fila_acciones)

        # Botones finales
        fila_final = QHBoxLayout()
        fila_final.addStretch()
        self.btn_cancelar = QPushButton("Cancelar")
        self.btn_exportar = QPushButton("Exportar Excel")
        self.btn_exportar.setProperty("variant", "secondary")

        self.btn_cancelar.clicked.connect(self.reject)
        self.btn_exportar.clicked.connect(self.accept)

        fila_final.addWidget(self.btn_cancelar)
        fila_final.addWidget(self.btn_exportar)
        layout.addLayout(fila_final)

    def marcar_todos(self):
        for i in range(self.lista.count()):
            self.lista.item(i).setCheckState(Qt.Checked)

    def desmarcar_todos(self):
        for i in range(self.lista.count()):
            self.lista.item(i).setCheckState(Qt.Unchecked)

    def ids_seleccionados(self):
        ids = []
        for i in range(self.lista.count()):
            it = self.lista.item(i)
            if it.checkState() == Qt.Checked:
                ids.append(int(it.data(Qt.UserRole)))
        return ids

class DialogoExportarExcel(QDialog):
    """
    Devuelve:
      - ids_seleccionados: list[int]
      - columnas_seleccionadas: list[str] (keys de EXPORT_COLUMNS)
    """
    def __init__(self, parent=None, estudiantes=None, columnas_default=None):
        super().__init__(parent)
        self.setWindowTitle("Exportar a Excel")
        self.resize(560, 520)

        self.ids_seleccionados = []
        self.columnas_seleccionadas = []

        estudiantes = estudiantes or []
        columnas_default = set(columnas_default or [])

        root = QVBoxLayout(self)

        # -------- Estudiantes --------
        root.addWidget(QLabel("Seleccioná estudiantes:"))

        self.lista_estudiantes = QListWidget()
        self.lista_estudiantes.setSelectionMode(QListWidget.NoSelection)

        for (eid, nombre) in estudiantes:
            it = QListWidgetItem(nombre)
            it.setData(Qt.UserRole, eid)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked)  # por defecto: todos
            self.lista_estudiantes.addItem(it)

        root.addWidget(self.lista_estudiantes, 1)

        fila_est = QHBoxLayout()
        btn_todos = QPushButton("Marcar todos")
        btn_ninguno = QPushButton("Desmarcar todos")
        fila_est.addWidget(btn_todos)
        fila_est.addWidget(btn_ninguno)
        fila_est.addStretch()
        root.addLayout(fila_est)

        def set_all_students(state: Qt.CheckState):
            for i in range(self.lista_estudiantes.count()):
                self.lista_estudiantes.item(i).setCheckState(state)

        btn_todos.clicked.connect(lambda: set_all_students(Qt.Checked))
        btn_ninguno.clicked.connect(lambda: set_all_students(Qt.Unchecked))

        # -------- Columnas --------
        root.addSpacing(8)
        root.addWidget(QLabel("Seleccioná qué información exportar:"))

        self.lista_columnas = QListWidget()
        self.lista_columnas.setSelectionMode(QListWidget.NoSelection)

        for key, header, _getter in EXPORT_COLUMNS:
            it = QListWidgetItem(header)
            it.setData(Qt.UserRole, key)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)

            # Defaults razonables si no pasás columnas_default
            if columnas_default:
                it.setCheckState(Qt.Checked if key in columnas_default else Qt.Unchecked)
            else:
                # Por defecto: lo principal
                it.setCheckState(Qt.Checked if key in {
                    "nombre", "nacimiento", "tel_madre",
                    "aptitud_vence", "cedula_vence", "vacunas_vence", "estado"
                } else Qt.Unchecked)

            self.lista_columnas.addItem(it)

        root.addWidget(self.lista_columnas, 1)

        fila_col = QHBoxLayout()
        btn_col_todas = QPushButton("Marcar todas")
        btn_col_ninguna = QPushButton("Desmarcar todas")
        fila_col.addWidget(btn_col_todas)
        fila_col.addWidget(btn_col_ninguna)
        fila_col.addStretch()
        root.addLayout(fila_col)

        def set_all_cols(state: Qt.CheckState):
            for i in range(self.lista_columnas.count()):
                self.lista_columnas.item(i).setCheckState(state)

        btn_col_todas.clicked.connect(lambda: set_all_cols(Qt.Checked))
        btn_col_ninguna.clicked.connect(lambda: set_all_cols(Qt.Unchecked))

        # -------- Botones OK/Cancel --------
        bb = QDialogButtonBox(QDialogButtonBox.Cancel | QDialogButtonBox.Ok)
        bb.button(QDialogButtonBox.Ok).setText("Exportar")
        bb.button(QDialogButtonBox.Cancel).setText("Cancelar")
        bb.accepted.connect(self._on_accept)
        bb.rejected.connect(self.reject)
        root.addWidget(bb)

    def _on_accept(self):
        ids = []
        for i in range(self.lista_estudiantes.count()):
            it = self.lista_estudiantes.item(i)
            if it.checkState() == Qt.Checked:
                ids.append(int(it.data(Qt.UserRole)))

        cols = []
        for i in range(self.lista_columnas.count()):
            it = self.lista_columnas.item(i)
            if it.checkState() == Qt.Checked:
                cols.append(str(it.data(Qt.UserRole)))

        if not ids:
            QMessageBox.warning(self, "Exportar", "Seleccioná al menos un estudiante.")
            return

        if not cols:
            QMessageBox.warning(self, "Exportar", "Seleccioná al menos una columna para exportar.")
            return

        self.ids_seleccionados = ids
        self.columnas_seleccionadas = cols
        self.accept()


class TarjetaEstudiante(QWidget):
    def __init__(self, datos: dict, on_edit=None, on_delete=None, on_select=None, parent=None):
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

        self.setMaximumWidth(420)
        self.setMinimumWidth(0)

        self.on_select = on_select
        self.datos = datos
        self.on_edit = on_edit
        self.on_delete = on_delete

        self.setStyleSheet("""
            QWidget#Card, QWidget#Card * { background: transparent; }

            QWidget#Card {
                background: white;
                border: 1px solid #e5e7eb;
                border-radius: 14px;
            }

            QWidget#Card[selected=true] {
                border: 2px solid #2563eb;
                background: #eff6ff;
            }

            QLabel#Nombre {
                font-size: 15pt;
                font-weight: 800;
                color: #111827;
            }
            QLabel#Sub { color: #6b7280; }
            QLabel#BadgeDanger {
                background: #fee2e2;
                color: #b91c1c;
                padding: 6px 10px;
                border-radius: 10px;
                font-weight: 700;
            }
            QLabel#BadgeOk {
                background: #dcfce7;
                color: #166534;
                padding: 6px 10px;
                border-radius: 10px;
                font-weight: 700;
            }
            QLabel#Chip {
                background: #e5e7eb;
                color: #111827;
                padding: 4px 10px;
                border-radius: 999px;
                font-weight: 700;
            }
            QPushButton {
                background: transparent;
                border: none;
                padding: 6px;
                border-radius: 10px;
            }
            QPushButton:hover { background: #f3f4f6; }
        """)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)

        card = QWidget()
        card.setObjectName("Card")
        card.setFixedHeight(320)
        card.setAttribute(Qt.WA_StyledBackground, True)

        self._card_widget = card
        self._card_widget.setProperty("selected", False)

        card_l = QVBoxLayout(card)
        card_l.setContentsMargins(16, 16, 16, 16)
        card_l.setSpacing(10)

        top = QHBoxLayout()
        left = QVBoxLayout()
        left.setSpacing(10)

        nombre = QLabel(datos.get("nombre", ""))
        nombre.setObjectName("Nombre")
        nombre.setWordWrap(False)
        nombre.setMinimumHeight(28)
        nombre.setContentsMargins(0, 0, 0, 6)

        nac = datos.get("nacimiento", "")
        qd = QDate.fromString(nac, "yyyy-MM-dd")
        nac_fmt = qd.toString("dd/MM/yyyy") if qd.isValid() else "—"

        edad = edad_desde_nacimiento(nac)
        nac_txt = f"Nacimiento: {nac_fmt}" if edad is None else f"Nacimiento: {nac_fmt}  •  Edad: {edad} años"

        sub = QLabel(nac_txt)
        sub.setObjectName("Sub")

        left.addWidget(nombre)
        left.addWidget(sub)

        top.addLayout(left)
        top.addStretch()

        btn_edit = QPushButton("✏️")
        btn_del = QPushButton("🗑️")
        btn_edit.setToolTip("Editar estudiante")
        btn_del.setToolTip("Eliminar estudiante")

        if self.on_edit:
            btn_edit.clicked.connect(lambda: self.on_edit(datos["id"]))
        if self.on_delete:
            btn_del.clicked.connect(lambda: self.on_delete(datos["id"]))

        top.addWidget(btn_edit)
        top.addWidget(btn_del)
        card_l.addLayout(top)

        # faltantes
        faltantes = []
        if (datos.get("aptitud_vence", "") or "") == "":
            faltantes.append("Aptitud física")
        if (datos.get("cedula_vence", "") or "") == "":
            faltantes.append("Cédula")
        if (datos.get("vacunas_vence", "") or "") == "":
            faltantes.append("Carné de vacunas")

        if faltantes:
            falt = QLabel("⚠️ Documentos faltantes: " + ", ".join(faltantes))
            falt.setObjectName("BadgeDanger")
            falt.setWordWrap(True)
            card_l.addWidget(falt)
        else:
            ok = QLabel("✅ Documentación completa")
            ok.setObjectName("BadgeOk")
            card_l.addWidget(ok)

        # contactos
        tel_padre = datos.get("tel_padre", "")
        tel_madre = datos.get("tel_madre", "")
        tel_otro = datos.get("tel_otro", "")

        if tel_padre:
            card_l.addWidget(QLabel(f"📞 Padre: {tel_padre}"))
        if tel_madre:
            card_l.addWidget(QLabel(f"📞 Madre: {tel_madre}"))
        if tel_otro:
            card_l.addWidget(QLabel(f"📞 Otro: {tel_otro}"))

        card_l.addSpacing(2)

        def fila_doc(nombre_doc: str, fecha_str: str, ruta_doc: str):
            fila = QFrame()
            fila.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            fila.setMinimumHeight(56)

            row = QHBoxLayout(fila)
            row.setContentsMargins(6, 6, 6, 6)
            row.setSpacing(10)

            fecha_txt = fmt_fecha_ddmmyyyy(fecha_str) if fecha_str else "—"
            lbl = QLabel(f"{nombre_doc}:\n{fecha_txt}")
            lbl.setWordWrap(True)
            lbl.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            row.addWidget(lbl)
            row.addStretch()

            chip = QLabel()
            chip.setObjectName("Chip")
            chip.setAlignment(Qt.AlignCenter)
            chip.setFixedSize(92, 26)

            if not fecha_str:
                chip.setText("Falta")
                chip.setStyleSheet("background:#fde2e2; color:#9b1c1c; border-radius:13px; font-weight:700;")
            else:
                d = dias_hasta(fecha_str)
                if d is None:
                    chip.setText("—")
                    chip.setStyleSheet("background:#e5e7eb; color:#111827; border-radius:13px; font-weight:700;")
                elif d < 0:
                    chip.setText("Vencido")
                    chip.setStyleSheet("background:#fde2e2; color:#9b1c1c; border-radius:13px; font-weight:700;")
                elif d <= 14:
                    chip.setText("Por vencer")
                    chip.setStyleSheet("background:#fef3c7; color:#92400e; border-radius:13px; font-weight:700;")
                else:
                    chip.setText("Vigente")
                    chip.setStyleSheet("background:#dcfce7; color:#166534; border-radius:13px; font-weight:700;")

            row.addWidget(chip, 0, Qt.AlignVCenter)

            if ruta_doc:
                btn_ver = QPushButton("👁 Ver")
                btn_ver.setCursor(Qt.PointingHandCursor)
                btn_ver.setFixedHeight(26)
                btn_ver.setMinimumWidth(64)
                btn_ver.clicked.connect(lambda _, r=ruta_doc: self.abrir_archivo(r))
                row.addWidget(btn_ver, 0, Qt.AlignVCenter)
            else:
                icon_lbl = QLabel()
                pix = QPixmap(ICON_DOC_MISSING)
                if not pix.isNull():
                    icon_lbl.setPixmap(pix.scaled(22, 22, Qt.KeepAspectRatio, Qt.SmoothTransformation))
                icon_lbl.setToolTip("Documento no adjunto")
                icon_lbl.setAlignment(Qt.AlignCenter)
                icon_lbl.setFixedSize(28, 26)
                row.addWidget(icon_lbl, 0, Qt.AlignVCenter)

            card_l.addWidget(fila)

        fila_doc("Cédula", datos.get("cedula_vence", ""), datos.get("doc_cedula", ""))
        fila_doc("Aptitud física", datos.get("aptitud_vence", ""), datos.get("doc_aptitud", ""))
        fila_doc("Carné de vacunas", datos.get("vacunas_vence", ""), datos.get("doc_vacunas", ""))

        card_l.addStretch(1)
        root.addWidget(card)

    def set_selected(self, selected: bool):
        self._card_widget.setProperty("selected", selected)
        st = self._card_widget.style()
        st.unpolish(self._card_widget)
        st.polish(self._card_widget)
        self._card_widget.update()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self.on_select:
            self.on_select(self)
        super().mousePressEvent(event)

    def abrir_archivo(self, ruta: str):
        if not ruta:
            QMessageBox.information(self, "Documento", "No hay documento adjunto.")
            return

        p = Path(ruta)
        if not p.exists():
            QMessageBox.warning(self, "Documento", "El archivo no existe (quizás se movió o borró).")
            return

        if p.suffix.lower() in [".png", ".jpg", ".jpeg"]:
            dlg = QDialog(self)
            dlg.setWindowTitle("Vista previa")
            dlg.resize(800, 600)
            lay = QVBoxLayout(dlg)
            lbl = QLabel()
            lbl.setAlignment(Qt.AlignCenter)
            pix = QPixmap(str(p))
            lbl.setPixmap(pix.scaled(780, 560, Qt.KeepAspectRatio, Qt.SmoothTransformation))
            lay.addWidget(lbl)
            dlg.exec()
            return

        QDesktopServices.openUrl(QUrl.fromLocalFile(str(p)))


# -------------------- Main window --------------------
class VentanaPrincipal(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Control de documentación de estudiantes")
        self.resize(1100, 650)

        self.card_seleccionada_id = None
        self.card_seleccionada_widget = None

        central = QWidget()
        self.setCentralWidget(central)

        layout_principal = QVBoxLayout(central)
        layout_principal.setContentsMargins(16, 16, 16, 16)
        layout_principal.setSpacing(12)

        header = QWidget()
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(0, 0, 0, 6)

        titulo = QLabel("Control de documentación de estudiantes")
        titulo.setObjectName("Title")

        subtitulo = QLabel("Gestioná vencimientos, faltantes y adjuntos en un solo lugar.")
        subtitulo.setStyleSheet("color:#6b7280;")

        header_layout.addWidget(titulo)
        header_layout.addWidget(subtitulo)
        layout_principal.addWidget(header)

        layout_botones = QHBoxLayout()

        # --- Búsqueda ---
        self.filtro = ""

        self.busqueda = QLineEdit()
        self.busqueda.setPlaceholderText("🔎 Buscar estudiante...")
        self.busqueda.setClearButtonEnabled(True)
        self.busqueda.setMinimumHeight(36)
        self.busqueda.textChanged.connect(self.aplicar_filtro)
        self.busqueda.setObjectName("SearchBox")

        self.btn_toggle_vista = QPushButton("🧩 Vista: Tabla")
        self.btn_toggle_vista.setProperty("variant", "secondary")
        self.btn_toggle_vista.setMinimumHeight(28)
        layout_botones.addWidget(self.btn_toggle_vista)
        layout_botones.addWidget(self.busqueda)

        self.btn_agregar = QPushButton("➕ Agregar estudiante")
        self.btn_editar = QPushButton("✏️ Editar")
        self.btn_eliminar = QPushButton("🗑️ Eliminar")
        self.btn_exportar = QPushButton("📤 Exportar Excel")

        layout_botones.addWidget(self.btn_agregar)
        layout_botones.addWidget(self.btn_editar)
        layout_botones.addWidget(self.btn_eliminar)
        layout_botones.addWidget(self.btn_exportar)

        self.btn_agregar.setMinimumHeight(28)
        self.btn_editar.setMinimumHeight(28)
        self.btn_eliminar.setMinimumHeight(28)
        self.btn_exportar.setMinimumHeight(28)

        layout_botones.addStretch()
        layout_principal.addLayout(layout_botones)

        self.btn_editar.setProperty("variant", "secondary")
        self.btn_eliminar.setProperty("variant", "danger")

        self.modo_cards = False
        self.btn_toggle_vista.clicked.connect(self.toggle_vista)

        # ---- Tabla ----
        self.tabla = QTableWidget(0, 6)
        self.tabla.setHorizontalHeaderLabels([
            "Nombre completo",
            "Fecha de nacimiento",
            "Aptitud física (vence)",
            "Cédula (vence)",
            "Carné de vacunas (vence)",
            "Estado",
        ])

        hh = self.tabla.horizontalHeader()
        hh.setSectionResizeMode(0, QHeaderView.Stretch)
        hh.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        hh.setSectionResizeMode(5, QHeaderView.ResizeToContents)
        hh.setMinimumSectionSize(120)

        self.tabla.setSelectionBehavior(QTableWidget.SelectRows)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)
        self.tabla.horizontalHeader().setStretchLastSection(True)

        self.card_tabla = QWidget()
        self.card_tabla.setObjectName("CardTabla")

        card_layout = QVBoxLayout(self.card_tabla)
        card_layout.setContentsMargins(12, 12, 12, 12)
        card_layout.addWidget(self.tabla)
        layout_principal.addWidget(self.card_tabla, 1)

        # ---- Alertas (Pendientes + Avisados en 2 columnas) ----
        self.contenedor_alertas = QWidget()
        layout_alertas = QGridLayout(self.contenedor_alertas)
        layout_alertas.setContentsMargins(0, 0, 0, 0)
        layout_alertas.setHorizontalSpacing(16)
        layout_alertas.setVerticalSpacing(6)

        self.alertas_titulo = QLabel(f"Alertas pendientes (vence en {ALERTA_DIAS} días o menos / vencidos):")
        self.alertas_titulo.setStyleSheet("font-weight: 600; padding: 6px;")

        self.lista_alertas = QListWidget()
        self.lista_alertas.setMaximumHeight(160)

        self.avisados_titulo = QLabel("Avisados (ya se notificó a la familia):")
        self.avisados_titulo.setStyleSheet("font-weight: 600; padding: 6px;")

        self.lista_avisados = QListWidget()
        self.lista_avisados.setMaximumHeight(160)

        layout_alertas.addWidget(self.alertas_titulo, 0, 0)
        layout_alertas.addWidget(self.avisados_titulo, 0, 1)
        layout_alertas.addWidget(self.lista_alertas, 1, 0)
        layout_alertas.addWidget(self.lista_avisados, 1, 1)
        layout_alertas.setColumnStretch(0, 1)
        layout_alertas.setColumnStretch(1, 1)

        layout_principal.addWidget(self.contenedor_alertas, 0)

        # --- Fila de acciones de alertas ---
        self.fila_acciones_alertas = QHBoxLayout()

        self.btn_marcar_avisado = QPushButton("✅ Marcar como avisado")
        self.btn_marcar_avisado.setProperty("variant", "secondary")
        self.btn_marcar_avisado.setMinimumHeight(28)
        self.btn_marcar_avisado.clicked.connect(self.marcar_alerta_como_avisada)

        self.btn_volver_pendiente = QPushButton("↩️ Volver a pendientes")
        self.btn_volver_pendiente.setProperty("variant", "secondary")
        self.btn_volver_pendiente.setMinimumHeight(28)
        self.btn_volver_pendiente.clicked.connect(self.volver_alerta_a_pendiente)

        self.btn_copiar = QPushButton("📋 Copiar mensaje para WhatsApp")
        self.btn_copiar.setProperty("variant", "secondary")
        self.btn_copiar.setMinimumHeight(28)
        self.btn_copiar.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
        self.btn_copiar.clicked.connect(self.copiar_mensaje_alerta)

        self.fila_acciones_alertas.addWidget(self.btn_copiar)
        self.fila_acciones_alertas.addWidget(self.btn_marcar_avisado)
        self.fila_acciones_alertas.addWidget(self.btn_volver_pendiente)
        self.fila_acciones_alertas.addStretch()

        layout_principal.addLayout(self.fila_acciones_alertas)

        # ----- Vista TARJETAS (scroll) -----
        self.scroll_cards = QScrollArea()
        self.scroll_cards.setWidgetResizable(True)
        self.scroll_cards.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.scroll_cards.setFrameShape(QFrame.NoFrame)
        self.scroll_cards.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        self.cards_container = QWidget()
        self.cards_container.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

        self.cards_layout = QGridLayout(self.cards_container)
        self.cards_layout.setContentsMargins(12, 12, 12, 12)
        self.cards_layout.setHorizontalSpacing(16)
        self.cards_layout.setVerticalSpacing(16)
        self.cards_layout.setAlignment(Qt.AlignTop | Qt.AlignLeft)

        for c in range(3):
            self.cards_layout.setColumnStretch(c, 1)

        self.scroll_cards.setWidget(self.cards_container)
        layout_principal.addWidget(self.scroll_cards, 1)

        # Por defecto, mostramos la tabla y ocultamos tarjetas
        self.scroll_cards.hide()

        # Conexiones
        self.btn_agregar.clicked.connect(self.agregar_estudiante)
        self.btn_eliminar.clicked.connect(self.eliminar_estudiante)
        self.btn_editar.clicked.connect(self.editar_proximamente)
        self.btn_exportar.clicked.connect(self.exportar_excel)


        # Cargar desde DB
        self.recargar_tabla_desde_db()
        self.recargar_cards_desde_db()
        self.actualizar_alertas()

    def marcar_alerta_como_avisada(self):
        item = self.lista_alertas.currentItem()
        if not item or not item.data(Qt.UserRole):
            QMessageBox.information(self, "Avisado", "Seleccioná una alerta pendiente.")
            return

        data = item.data(Qt.UserRole) or {}
        entradas = data.get("entradas", [])
        if not entradas:
            QMessageBox.information(self, "Avisado", "Seleccioná una alerta pendiente.")
            return

        for e in entradas:
            campo = {
                "Aptitud física": "avisado_aptitud",
                "Cédula": "avisado_cedula",
                "Carné de vacunas": "avisado_vacunas",
            }.get(e.get("doc"))

            if campo:
                db_set_avisado(int(e["eid"]), campo, 1)

        self.actualizar_alertas()

    def volver_alerta_a_pendiente(self):
        item = self.lista_avisados.currentItem()
        if not item or not item.data(Qt.UserRole):
            QMessageBox.information(self, "Pendiente", "Seleccioná un aviso en la lista de avisados.")
            return

        data = item.data(Qt.UserRole) or {}
        entradas = data.get("entradas", [])
        if not entradas:
            QMessageBox.information(self, "Pendiente", "Seleccioná un aviso en la lista de avisados.")
            return

        for e in entradas:
            campo = {
                "Aptitud física": "avisado_aptitud",
                "Cédula": "avisado_cedula",
                "Carné de vacunas": "avisado_vacunas",
            }.get(e.get("doc"))

            if campo:
                db_set_avisado(int(e["eid"]), campo, 0)

        self.actualizar_alertas()

    def showEvent(self, event):
        super().showEvent(event)
        self.tabla.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)

    def seleccionar_card(self, card_widget):
        prev = self.card_seleccionada_widget
        if prev is not None and prev is not card_widget:
            try:
                prev.set_selected(False)
            except RuntimeError:
                pass

        self.card_seleccionada_widget = card_widget
        self.card_seleccionada_id = card_widget.datos["id"]
        card_widget.set_selected(True)

    def recargar_tabla_desde_db(self):
        self.tabla.setRowCount(0)

        filas = db_list_estudiantes()
        for r in filas:
            nombre = (r["nombre"] or "")
            if self.filtro and self.filtro not in nombre.lower():
                continue

            eid = int(r["id"])
            nac = r["nacimiento"] or ""
            aptitud = r["aptitud_vence"] or ""
            cedula = r["cedula_vence"] or ""
            vacunas = r["vacunas_vence"] or ""
            estado = r["estado"] or ""

            fila = self.tabla.rowCount()
            self.tabla.insertRow(fila)

            item_nombre = QTableWidgetItem(nombre)
            item_nombre.setData(Qt.UserRole, eid)

            self.tabla.setItem(fila, 0, item_nombre)
            self.tabla.setItem(fila, 1, QTableWidgetItem(fmt_fecha_ddmmyyyy(nac) if nac else ""))
            self.tabla.setItem(fila, 2, QTableWidgetItem(fmt_fecha_ddmmyyyy(aptitud) if aptitud else ""))
            self.tabla.setItem(fila, 3, QTableWidgetItem(fmt_fecha_ddmmyyyy(cedula) if cedula else ""))
            self.tabla.setItem(fila, 4, QTableWidgetItem(fmt_fecha_ddmmyyyy(vacunas) if vacunas else ""))
            self.tabla.setItem(fila, 5, QTableWidgetItem(estado))

        # ✅ alertas una sola vez
        self.actualizar_alertas()

    def editar_por_id(self, eid: int):
        self.editar_proximamente_por_id(eid)

    def eliminar_por_id(self, eid: int):
        resp = QMessageBox.question(self, "Eliminar", "¿Seguro que querés eliminar este estudiante?")
        if resp != QMessageBox.Yes:
            return

        db_delete_estudiante(eid)
        self.recargar_tabla_desde_db()
        self.recargar_cards_desde_db()
        self.actualizar_alertas()

    def toggle_vista(self):
        self.modo_cards = not self.modo_cards
        if self.modo_cards:
            self.btn_toggle_vista.setText("🧩 Vista: Tarjetas")
            self.card_tabla.hide()
            self.scroll_cards.show()

            # en tarjetas ocultamos todo el bloque de alertas/acciones
            self.contenedor_alertas.hide()
            self.btn_copiar.hide()
            self.btn_marcar_avisado.hide()
            self.btn_volver_pendiente.hide()

            self.recargar_cards_desde_db()
        else:
            self.btn_toggle_vista.setText("🧩 Vista: Tabla")
            self.scroll_cards.hide()
            self.card_tabla.show()

            self.contenedor_alertas.show()
            self.btn_copiar.show()
            self.btn_marcar_avisado.show()
            self.btn_volver_pendiente.show()

            self.recargar_tabla_desde_db()

    def aplicar_filtro(self, texto: str):
        self.filtro = (texto or "").strip().lower()
        self.recargar_tabla_desde_db()
        if getattr(self, "modo_cards", False):
            self.recargar_cards_desde_db()

    def recargar_cards_desde_db(self):
        self.card_seleccionada_id = None
        self.card_seleccionada_widget = None

        while self.cards_layout.count():
            item = self.cards_layout.takeAt(0)
            w = item.widget()
            if w:
                w.deleteLater()

        filas = db_list_estudiantes()

        # filtro
        filas_filtradas = []
        for r in filas:
            nombre = (r["nombre"] or "")
            if self.filtro and self.filtro not in nombre.lower():
                continue
            filas_filtradas.append(r)

        if not filas_filtradas:
            msg = QLabel("📭 No hay estudiantes aún.\nPresioná “Agregar estudiante” para comenzar.")
            msg.setAlignment(Qt.AlignCenter)
            msg.setStyleSheet("color:#6b7280; font-size:14px;")
            self.cards_layout.addWidget(msg, 1, 0, 1, 3, Qt.AlignCenter)
            for c in range(3):
                self.cards_layout.setColumnStretch(c, 1)
            return

        viewport_w = self.scroll_cards.viewport().width()
        sb_w = self.scroll_cards.verticalScrollBar().sizeHint().width()
        usable = viewport_w - sb_w

        m = self.cards_layout.contentsMargins()
        spacing = self.cards_layout.horizontalSpacing()
        usable = usable - m.left() - m.right()

        min_card_w = 320
        cols = max(1, min(3, (usable + spacing) // (min_card_w + spacing)))
        cols = int(cols)

        for i, r in enumerate(filas_filtradas):
            datos = {
                "id": int(r["id"]),
                "nombre": r["nombre"] or "",
                "nacimiento": r["nacimiento"] or "",
                "tel_madre": r["tel_madre"] or "",
                "tel_padre": r["tel_padre"] or "",
                "tel_otro": r["tel_otro"] or "",
                "aptitud_vence": r["aptitud_vence"] or "",
                "cedula_vence": r["cedula_vence"] or "",
                "vacunas_vence": r["vacunas_vence"] or "",
                "doc_aptitud": r["doc_aptitud"] or "",
                "doc_cedula": r["doc_cedula"] or "",
                "doc_vacunas": r["doc_vacunas"] or "",
            }

            card = TarjetaEstudiante(
                datos,
                on_edit=self.editar_por_id,
                on_delete=self.eliminar_por_id,
                on_select=self.seleccionar_card
            )
            card.setMaximumWidth(340)
            card.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

            row = i // cols
            col = i % cols
            self.cards_layout.addWidget(card, row, col)

        self.cards_layout.setRowStretch((len(filas_filtradas) // cols) + 1, 1)

    def actualizar_alertas(self):
        self.lista_alertas.clear()
        self.lista_avisados.clear()

        pendientes = {}
        avisados = {}

        campo_por_doc = {
            "Aptitud física": "avisado_aptitud",
            "Cédula": "avisado_cedula",
            "Carné de vacunas": "avisado_vacunas",
        }

        filas = db_list_estudiantes()
        for r in filas:
            nombre = r["nombre"] or ""
            eid = int(r["id"])

            avisado_map = {
                "avisado_aptitud": int(r["avisado_aptitud"] or 0),
                "avisado_cedula": int(r["avisado_cedula"] or 0),
                "avisado_vacunas": int(r["avisado_vacunas"] or 0),
            }

            docs = [
                ("Aptitud física", r["aptitud_vence"] or ""),
                ("Cédula", r["cedula_vence"] or ""),
                ("Carné de vacunas", r["vacunas_vence"] or ""),
            ]

            for doc_nombre, fecha_str in docs:
                if not fecha_str:
                    continue

                d = dias_hasta(fecha_str)
                if d is None:
                    continue

                if not (d < 0 or d <= ALERTA_DIAS):
                    continue

                entry = {"eid": eid, "doc": doc_nombre, "fecha": fecha_str, "dias": d}
                campo = campo_por_doc[doc_nombre]
                if avisado_map.get(campo, 0) == 1:
                    avisados.setdefault(nombre, []).append(entry)
                else:
                    pendientes.setdefault(nombre, []).append(entry)

        # Pendientes
        if not pendientes:
            self.lista_alertas.addItem(f"✅ Sin alertas pendientes por vencimiento en los próximos {ALERTA_DIAS} días.")
        else:
            for nombre in sorted(pendientes.keys(), key=str.lower):
                entradas = pendientes[nombre]
                icono = "⛔" if any(e["dias"] < 0 for e in entradas) else "⚠️"

                partes = []
                for e in entradas:
                    fecha_mostrar = fmt_fecha_ddmmyyyy(e["fecha"])
                    if e["dias"] < 0:
                        partes.append(f'{e["doc"]} vencido (venció: {fecha_mostrar})')
                    else:
                        partes.append(f'{e["doc"]} vence en {e["dias"]} día(s) ({fecha_mostrar})')

                texto = f"{icono} {nombre} — " + " | ".join(partes)
                item = QListWidgetItem(texto)
                item.setData(Qt.UserRole, {"nombre": nombre, "entradas": entradas})
                self.lista_alertas.addItem(item)

        # Avisados
        if not avisados:
            self.lista_avisados.addItem("ℹ️ No hay avisos marcados todavía.")
        else:
            for nombre in sorted(avisados.keys(), key=str.lower):
                entradas = avisados[nombre]
                partes = []
                for e in entradas:
                    fecha_mostrar = fmt_fecha_ddmmyyyy(e["fecha"])
                    if e["dias"] < 0:
                        partes.append(f'{e["doc"]} vencido (venció: {fecha_mostrar})')
                    else:
                        partes.append(f'{e["doc"]} vence en {e["dias"]} día(s) ({fecha_mostrar})')

                texto = f"✅ {nombre} — " + " | ".join(partes)
                item = QListWidgetItem(texto)
                item.setData(Qt.UserRole, {"nombre": nombre, "entradas": entradas})
                self.lista_avisados.addItem(item)

    def exportar_excel(self):
        # 1) Listar estudiantes desde DB (id, nombre)
        filas = db_list_estudiantes()
        estudiantes = [(f[0], f[1]) for f in filas]  # (id, nombre)

        if not estudiantes:
            QMessageBox.information(self, "Exportar", "No hay estudiantes para exportar.")
            return

        dlg = DialogoExportarExcel(self, estudiantes=estudiantes)
        if dlg.exec() != QDialog.Accepted:
            return

        ids_sel = set(dlg.ids_seleccionados)
        cols_sel = dlg.columnas_seleccionadas  # keys

        # 2) Pedir ruta de guardado
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar Excel",
            "estudiantes.xlsx",
            "Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"

        # 3) Armar “row_dict” por estudiante seleccionado
        # db_list_estudiantes devuelve: (id, nombre, nacimiento, tel_madre, tel_padre, tel_otro,
        #  aptitud, cedula, vac, estado, doc_apt, doc_ced, doc_vac,
        #  avisado_apt, avisado_ced, avisado_vac,
        #  permiso_imagen, retiro_solo, comedor_desayuno, comedor_almuerzo, comedor_merienda)
        rows = []
        for f in filas:
            eid = int(f[0])
            if eid not in ids_sel:
                continue

            row = {
                "id": eid,
                "nombre": f[1] or "",
                "nacimiento": f[2] or "",
                "tel_madre": f[3] or "",
                "tel_padre": f[4] or "",
                "tel_otro": f[5] or "",
                "aptitud_vence": f[6] or "",
                "cedula_vence": f[7] or "",
                "vacunas_vence": f[8] or "",
                "estado": f[9] or "",
                "permiso_imagen": int(f[16] or 0),
                "retiro_solo": int(f[17] or 0),
                "comedor_desayuno": int(f[18] or 0),
                "comedor_almuerzo": int(f[19] or 0),
                "comedor_merienda": int(f[20] or 0),
            }
            rows.append(row)

        # 4) Construir columnas elegidas
        col_map = {k: (h, g) for (k, h, g) in EXPORT_COLUMNS}
        headers = [col_map[k][0] for k in cols_sel]
        getters = [col_map[k][1] for k in cols_sel]

        # 5) Escribir Excel
        wb = Workbook()
        ws = wb.active
        ws.title = "Estudiantes"

        ws.append(headers)
        for r in rows:
            ws.append([getter(r) for getter in getters])

        # Auto ancho simple
        for col in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(col)].width = max(14, min(40, len(headers[col-1]) + 6))

        try:
            wb.save(path)
        except Exception as e:
            QMessageBox.critical(self, "Exportar", f"No pude guardar el archivo:\n{e}")
            return

        QMessageBox.information(self, "Exportar", "Excel exportado correctamente ✅")



    def copiar_mensaje_alerta(self):
        item = self.lista_alertas.currentItem()
        if not item:
            QMessageBox.warning(self, "Copiar", "Seleccioná una alerta primero.")
            return

        if item.text().startswith("✅"):
            QMessageBox.information(self, "Copiar", "No hay alertas para copiar.")
            return

        data = item.data(Qt.UserRole) or {}
        nombre = data.get("nombre", "")
        entradas = data.get("entradas", [])
        if not entradas:
            QMessageBox.warning(self, "Copiar", "No pude leer los datos de la alerta.")
            return

        lineas_docs = []
        for e in entradas:
            doc = e["doc"]
            dias = e["dias"]
            fecha_fmt = fmt_fecha_ddmmyyyy(e["fecha"])

            if dias < 0:
                lineas_docs.append(
                    f'Les informo que el documento "{doc}" ha VENCIDO hace {abs(dias)} día(s).\n\n'
                    f'📅 Fecha de vencimiento: {fecha_fmt}\n'
                )
            else:
                lineas_docs.append(
                    f'Les informo que el documento "{doc}" vence en {dias} día(s).\n\n'
                    f'📅 Fecha de vencimiento: {fecha_fmt}\n'
                )

        bloque_docs = "\n\n".join(s.strip() for s in lineas_docs)

        n = len(entradas)
        if n == 1:
            cierre = (
                "Por favor, gestionar la renovación de este documento a la brevedad y enviarlo al maestro "
                "para que pueda adjuntarlo a sus documentos.\n"
                "¡Muchas gracias!\n"
                "Saludos cordiales."
            )
        else:
            cierre = (
                "Por favor, gestionar la renovación de estos documentos a la brevedad y enviarlos al maestro "
                "para que pueda adjuntarlos a sus documentos.\n"
                "¡Muchas gracias!\n"
                "Saludos cordiales."
            )

        mensaje = (
            "📋 ALERTA DE DOCUMENTACIÓN\n\n"
            f"Estimados padres de {nombre},\n\n"
            f"{bloque_docs}\n\n"
            f"{cierre}"
        )

        QApplication.clipboard().setText(mensaje)
        QMessageBox.information(self, "Copiar", "Mensaje copiado. Pegalo en WhatsApp.")

    def agregar_estudiante(self):
        dlg = DialogoEstudiante(self)
        if dlg.exec() == QDialog.Accepted and dlg.datos:
            db_insert_estudiante(dlg.datos)
            self.recargar_tabla_desde_db()
            if self.modo_cards:
                self.recargar_cards_desde_db()
            self.actualizar_alertas()

    def eliminar_estudiante(self):
        if self.modo_cards:
            if not self.card_seleccionada_id:
                QMessageBox.warning(self, "Eliminar", "Seleccioná una tarjeta primero.")
                return
            self.eliminar_por_id(self.card_seleccionada_id)
            self.card_seleccionada_id = None
            self.card_seleccionada_widget = None
        else:
            fila = self.obtener_fila_seleccionada()
            if fila is None:
                return
            eid = self.obtener_id_de_fila(fila)
            self.eliminar_por_id(eid)

    def editar_proximamente(self):
        if self.modo_cards:
            if not self.card_seleccionada_id:
                QMessageBox.warning(self, "Editar", "Seleccioná una tarjeta primero.")
                return
            self.editar_por_id(self.card_seleccionada_id)
        else:
            fila = self.obtener_fila_seleccionada()
            if fila is None:
                return
            eid = self.obtener_id_de_fila(fila)
            self.editar_por_id(eid)

    def editar_proximamente_por_id(self, eid: int):
        r = db_get_estudiante(eid)
        if not r:
            return

        datos_iniciales = {
            "nombre": r["nombre"] or "",
            "nacimiento": r["nacimiento"] or "",
            "tel_madre": r["tel_madre"] or "",
            "tel_padre": r["tel_padre"] or "",
            "tel_otro": r["tel_otro"] or "",
            "aptitud": r["aptitud_vence"] or "",
            "cedula": r["cedula_vence"] or "",
            "vacunas": r["vacunas_vence"] or "",
            "doc_aptitud": r["doc_aptitud"] or "",
            "doc_cedula": r["doc_cedula"] or "",
            "doc_vacunas": r["doc_vacunas"] or "",
            "permiso_imagen": int(r["permiso_imagen"] or 0),
            "retiro_solo": int(r["retiro_solo"] or 0),
            "comedor_desayuno": int(r["comedor_desayuno"] or 0),
            "comedor_almuerzo": int(r["comedor_almuerzo"] or 0),
            "comedor_merienda": int(r["comedor_merienda"] or 0),
        }

        dlg = DialogoEstudiante(self, datos_iniciales=datos_iniciales, estudiante_id=eid)
        if dlg.exec() == QDialog.Accepted and dlg.datos:
            db_update_estudiante(eid, dlg.datos)
            self.recargar_tabla_desde_db()
            self.recargar_cards_desde_db()
            self.actualizar_alertas()
            self.card_seleccionada_id = None
            self.card_seleccionada_widget = None

    def obtener_fila_seleccionada(self):
        filas = self.tabla.selectionModel().selectedRows()
        if not filas:
            QMessageBox.warning(self, "Atención", "Seleccioná un estudiante en la tabla.")
            return None
        return filas[0].row()

    def obtener_id_de_fila(self, fila: int) -> int:
        item_nombre = self.tabla.item(fila, 0)
        return int(item_nombre.data(Qt.UserRole))


def main():
    app = QApplication(sys.argv)
    init_db()

    try:
        with open("style.qss", "r", encoding="utf-8") as f:
            qss = f.read()
        app.setStyleSheet(qss)
    except Exception as e:
        print("No pude cargar style.qss:", e)

    ventana = VentanaPrincipal()
    ventana.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()


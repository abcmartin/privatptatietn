#!/usr/bin/env python3
"""
PraxisPrivat – Minimal Viable Desktop App (macOS/Windows/Linux)
Fokus: Patientenverwaltung (leicht), Privatrezept DIN A6 (PDF), DSGVO‑freundliche Offline‑Nutzung
Framework: PySide6 (Qt), SQLite (lokal), ReportLab (PDF)
Autor: Dr. med. Martin Jütz (Entwurf durch Co‑Editor)
Lizenz: GPLv3 (anpassbar)
"""

import os
import sys
import sqlite3
from datetime import datetime
from pathlib import Path

from PySide6 import QtCore, QtGui, QtWidgets
from reportlab.lib.pagesizes import A6, A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors

# DOCX-Export (optional)
try:
    from docx import Document
    from docx.shared import Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

APP_NAME = "PraxisPrivat"
DATA_DIR = Path.home() / ".praxisprivat"
DB_PATH = DATA_DIR / "praxisprivat.db"
EXPORT_DIR = DATA_DIR / "export"

# -----------------------------
# Datenbank: minimales Schema
# -----------------------------
SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS patient (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  last_name TEXT NOT NULL,
  first_name TEXT NOT NULL,
  dob TEXT NOT NULL,
  street TEXT,
  zip TEXT,
  city TEXT,
  phone TEXT,
  is_favorite BOOLEAN DEFAULT 0,
  created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS prescription (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  patient_id INTEGER NOT NULL,
  drug_name TEXT NOT NULL,
  dosage TEXT,
  pzn TEXT,
  quantity TEXT,
  directions TEXT,
  issue_date TEXT NOT NULL,
  FOREIGN KEY(patient_id) REFERENCES patient(id)
);

CREATE TABLE IF NOT EXISTS goa_invoice (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  patient_id INTEGER NOT NULL,
  invoice_number TEXT NOT NULL UNIQUE,
  invoice_date TEXT NOT NULL,
  due_date TEXT NOT NULL,
  total_amount REAL NOT NULL,
  status TEXT NOT NULL DEFAULT 'offen',
  notes TEXT,
  created_at TEXT NOT NULL,
  FOREIGN KEY(patient_id) REFERENCES patient(id)
);

CREATE TABLE IF NOT EXISTS goa_item (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  invoice_id INTEGER NOT NULL,
  goa_number TEXT NOT NULL,
  description TEXT NOT NULL,
  quantity INTEGER NOT NULL DEFAULT 1,
  unit_price REAL NOT NULL,
  total_price REAL NOT NULL,
  FOREIGN KEY(invoice_id) REFERENCES goa_invoice(id)
);

CREATE TABLE IF NOT EXISTS medical_letter (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  patient_id INTEGER NOT NULL,
  letter_number TEXT NOT NULL,
  letter_date TEXT NOT NULL,
  recipient TEXT NOT NULL,
  subject TEXT NOT NULL,
  content TEXT NOT NULL,
  created_at TEXT NOT NULL,
  FOREIGN KEY(patient_id) REFERENCES patient(id)
);

CREATE TABLE IF NOT EXISTS prescription_template (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL,
  drug_name TEXT NOT NULL,
  dosage TEXT,
  pzn TEXT,
  quantity TEXT,
  directions TEXT,
  is_favorite BOOLEAN DEFAULT 0,
  created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS practice (
  id INTEGER PRIMARY KEY CHECK (id=1),
  doctor_name TEXT,
  specialty TEXT,
  address TEXT,
  phone TEXT,
  email TEXT,
  website TEXT,
  logo_path TEXT,
  footer_text TEXT
);
INSERT OR IGNORE INTO practice (id, doctor_name, specialty, address, phone, email, website, logo_path, footer_text)
VALUES (1, 'Dr. med. Martin Jütz', 'Allgemeinmedizin (Privatpraxis)', 'Schönhauser Allee 163, 10435 Berlin', '030 56534007', '', '', '', '');

-- Standard-Rezept-Vorlagen
INSERT OR IGNORE INTO prescription_template (name, drug_name, dosage, pzn, quantity, directions, is_favorite, created_at)
VALUES 
('Ibuprofen 400mg', 'Ibuprofen', '400mg', '12345678', '20 Stück', '3x täglich 1 Tablette', 1, datetime('now')),
('Paracetamol 500mg', 'Paracetamol', '500mg', '87654321', '20 Stück', '3-4x täglich 1-2 Tabletten', 1, datetime('now')),
('Aspirin 100mg', 'Acetylsalicylsäure', '100mg', '11223344', '30 Stück', '1x täglich 1 Tablette', 0, datetime('now')),
('Omeprazol 20mg', 'Omeprazol', '20mg', '55667788', '28 Stück', '1x täglich morgens nüchtern', 1, datetime('now')),
('Loratadin 10mg', 'Loratadin', '10mg', '99887766', '20 Stück', '1x täglich 1 Tablette', 0, datetime('now'));
"""


def init_storage():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.executescript(SCHEMA_SQL)
    con.commit()
    con.close()


# ---------------------------------
# Hilfen: PDF (Privatrezept DIN A6)
# ---------------------------------

def render_privat_rezept(pdf_path: Path, practice: dict, patient: dict, rx: dict):
    c = canvas.Canvas(str(pdf_path), pagesize=A6)
    width, height = A6
    margin = 10 * mm
    y = height - margin

    def draw_line(ypos):
        c.line(margin, ypos, width - margin, ypos)

    c.setTitle(f"Privatrezept – {patient['last_name']}, {patient['first_name']}")

    # Kopf – Praxisdaten
    c.setFont("Helvetica-Bold", 10)
    c.drawString(margin, y, practice.get("doctor_name", ""))
    y -= 12
    c.setFont("Helvetica", 9)
    c.drawString(margin, y, practice.get("specialty", ""))
    y -= 12
    c.drawString(margin, y, practice.get("address", ""))
    y -= 12
    c.drawString(margin, y, f"Tel.: {practice.get('phone', '')}")
    if practice.get("email"):
        y -= 12
        c.drawString(margin, y, f"E-Mail: {practice.get('email', '')}")
    if practice.get("website"):
        y -= 12
        c.drawString(margin, y, f"Web: {practice.get('website', '')}")
    y -= 16
    draw_line(y)
    y -= 14

    # Patient
    c.setFont("Helvetica-Bold", 10)
    c.drawString(margin, y, "Patient")
    y -= 12
    c.setFont("Helvetica", 9)
    c.drawString(margin, y, f"{patient['last_name']}, {patient['first_name']}  ·  Geb.: {patient['dob']}")
    y -= 12
    addr = ", ".join(filter(None, [patient.get('street',''), f"{patient.get('zip','')} {patient.get('city','')}"]))
    if addr.strip():
        c.drawString(margin, y, addr)
        y -= 12
    y -= 4
    draw_line(y)
    y -= 14

    # Medikament
    c.setFont("Helvetica-Bold", 10)
    c.drawString(margin, y, "Verordnung (Privatrezept)")
    y -= 12
    c.setFont("Helvetica", 9)
    c.drawString(margin, y, f"Arzneimittel: {rx['drug_name']}")
    y -= 12
    if rx.get('dosage'):
        c.drawString(margin, y, f"Stärke/Dos.: {rx['dosage']}")
        y -= 12
    if rx.get('pzn'):
        c.drawString(margin, y, f"PZN: {rx['pzn']}")
        y -= 12
    if rx.get('quantity'):
        c.drawString(margin, y, f"Menge: {rx['quantity']}")
        y -= 12
    if rx.get('directions'):
        c.drawString(margin, y, f"Dosieranweisung: {rx['directions']}")
        y -= 14

    # Fuß – Datum/Unterschrift
    draw_line(30*mm)
    c.setFont("Helvetica", 9)
    c.drawString(margin, 26*mm, f"Ausstellungsdatum: {rx['issue_date']}")
    c.drawString(margin, 20*mm, "Unterschrift Ärztin/Arzt:")
    c.line(margin, 18*mm, width - margin, 18*mm)

    # Hinweis
    c.setFont("Helvetica-Oblique", 7)
    c.drawString(margin, 12*mm, "Privatrezept – nur zur privaten Abrechnung. Gültig i. d. R. 3 Monate.")
    
    # Fußzeile (falls definiert)
    if practice.get("footer_text"):
        c.setFont("Helvetica", 6)
        c.drawString(margin, 6*mm, practice.get("footer_text", ""))

    c.showPage()
    c.save()


def render_goa_invoice(pdf_path: Path, practice: dict, patient: dict, invoice: dict, items: list):
    """GOÄ-Rechnung als PDF erstellen (A4)"""
    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4)
    styles = getSampleStyleSheet()
    story = []
    
    # Titel
    title = Paragraph(f"<b>GOÄ-Rechnung Nr. {invoice['invoice_number']}</b>", styles['Title'])
    story.append(title)
    story.append(Spacer(1, 12))
    
    # Praxis-Daten
    practice_data = [
        [practice.get("doctor_name", ""), f"Rechnungsdatum: {invoice['invoice_date']}"],
        [practice.get("specialty", ""), f"Fälligkeitsdatum: {invoice['due_date']}"],
        [practice.get("address", ""), f"Status: {invoice['status'].title()}"],
        [f"Tel.: {practice.get('phone', '')}", ""]
    ]
    
    if practice.get("email"):
        practice_data.append([f"E-Mail: {practice.get('email', '')}", ""])
    
    practice_table = Table(practice_data, colWidths=[200, 200])
    practice_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
    ]))
    story.append(practice_table)
    story.append(Spacer(1, 20))
    
    # Patient-Daten
    patient_data = [
        ["Rechnungsempfänger:", f"{patient['last_name']}, {patient['first_name']}"],
        ["Geburtsdatum:", patient['dob']],
        ["Adresse:", f"{patient.get('street', '')} {patient.get('zip', '')} {patient.get('city', '')}"],
        ["Telefon:", patient.get('phone', '')]
    ]
    
    patient_table = Table(patient_data, colWidths=[120, 280])
    patient_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
    ]))
    story.append(patient_table)
    story.append(Spacer(1, 20))
    
    # GOÄ-Positionen
    story.append(Paragraph("<b>Leistungen nach GOÄ:</b>", styles['Heading2']))
    story.append(Spacer(1, 10))
    
    # Tabellenkopf
    table_data = [["GOÄ-Nr.", "Beschreibung", "Menge", "Einzelpreis", "Gesamtpreis"]]
    
    # GOÄ-Items
    for item in items:
        table_data.append([
            item['goa_number'],
            item['description'],
            str(item['quantity']),
            f"{item['unit_price']:.2f} €",
            f"{item['total_price']:.2f} €"
        ])
    
    # Gesamtsumme
    table_data.append(["", "", "", "<b>Gesamtsumme:</b>", f"<b>{invoice['total_amount']:.2f} €</b>"])
    
    goa_table = Table(table_data, colWidths=[80, 200, 60, 80, 80])
    goa_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (1, 0), (1, -1), 'LEFT'),
        ('ALIGN', (3, 0), (-1, -1), 'RIGHT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -2), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
    ]))
    story.append(goa_table)
    story.append(Spacer(1, 20))
    
    # Zahlungsinformationen
    story.append(Paragraph("<b>Zahlungsinformationen:</b>", styles['Heading3']))
    story.append(Paragraph(f"Bitte überweisen Sie den Rechnungsbetrag von <b>{invoice['total_amount']:.2f} €</b> bis zum {invoice['due_date']} auf unser Konto.", styles['Normal']))
    story.append(Spacer(1, 20))
    
    # Notizen
    if invoice.get('notes'):
        story.append(Paragraph("<b>Bemerkungen:</b>", styles['Heading3']))
        story.append(Paragraph(invoice['notes'], styles['Normal']))
    
    # Fußzeile
    if practice.get("footer_text"):
        story.append(Spacer(1, 30))
        story.append(Paragraph(practice['footer_text'], styles['Normal']))
    
    doc.build(story)


def render_medical_letter_docx(docx_path: Path, practice: dict, patient: dict, letter: dict):
    """Arztbrief als DOCX erstellen"""
    if not DOCX_AVAILABLE:
        raise ImportError("python-docx ist nicht installiert. Installieren Sie es mit: pip install python-docx")
    
    doc = Document()
    
    # Kopfzeile
    header = doc.sections[0].header
    header_para = header.paragraphs[0]
    header_para.text = f"{practice.get('doctor_name', '')}\n{practice.get('specialty', '')}\n{practice.get('address', '')}"
    if practice.get('phone'):
        header_para.text += f"\nTel.: {practice.get('phone')}"
    if practice.get('email'):
        header_para.text += f"\nE-Mail: {practice.get('email')}"
    
    # Briefkopf
    doc.add_heading(f'Arztbrief Nr. {letter["letter_number"]}', level=1)
    
    # Datum und Empfänger
    date_para = doc.add_paragraph()
    date_para.add_run(f"Datum: {letter['letter_date']}").bold = True
    
    recipient_para = doc.add_paragraph()
    recipient_para.add_run(f"An: {letter['recipient']}").bold = True
    
    # Betreff
    subject_para = doc.add_paragraph()
    subject_para.add_run(f"Betreff: {letter['subject']}").bold = True
    
    # Patientendaten
    doc.add_heading('Patientendaten', level=2)
    patient_table = doc.add_table(rows=4, cols=2)
    patient_table.style = 'Table Grid'
    
    patient_data = [
        ["Name:", f"{patient['last_name']}, {patient['first_name']}"],
        ["Geburtsdatum:", patient['dob']],
        ["Adresse:", f"{patient.get('street', '')} {patient.get('zip', '')} {patient.get('city', '')}"],
        ["Telefon:", patient.get('phone', '')]
    ]
    
    for i, (label, value) in enumerate(patient_data):
        patient_table.cell(i, 0).text = label
        patient_table.cell(i, 1).text = value
        patient_table.cell(i, 0).paragraphs[0].runs[0].bold = True
    
    # Briefinhalt
    doc.add_heading('Briefinhalt', level=2)
    content_para = doc.add_paragraph(letter['content'])
    
    # Fußzeile
    if practice.get('footer_text'):
        doc.add_paragraph()
        footer_para = doc.add_paragraph(practice['footer_text'])
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Unterschrift
    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()
    signature_para = doc.add_paragraph(f"_________________________\n{practice.get('doctor_name', '')}")
    signature_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    doc.save(str(docx_path))


# -----------------------------
# GUI: Hauptfenster
# -----------------------------
class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"{APP_NAME} – Praxisverwaltung (MVP)")
        self.resize(980, 640)
        self.con = sqlite3.connect(DB_PATH)
        self._setup_ui()
        self._load_patients()
        self._load_templates()

    def _setup_ui(self):
        # Menüleiste
        menubar = self.menuBar()
        
        # Datei-Menü
        file_menu = menubar.addMenu("Datei")
        export_csv_action = file_menu.addAction("Patienten exportieren (CSV)...")
        import_csv_action = file_menu.addAction("Patienten importieren (CSV)...")
        export_csv_action.triggered.connect(self._export_patients_csv)
        import_csv_action.triggered.connect(self._import_patients_csv)
        
        # Einstellungen-Menü
        settings_menu = menubar.addMenu("Einstellungen")
        settings_action = settings_menu.addAction("Praxis-Einstellungen...")
        settings_action.triggered.connect(self._open_practice_settings)
        
        # Zentrales Widget
        cw = QtWidgets.QWidget()
        self.setCentralWidget(cw)
        layout = QtWidgets.QHBoxLayout(cw)

        # Linke Seite: Patiententabelle
        left = QtWidgets.QVBoxLayout()
        left.addWidget(QtWidgets.QLabel("Patienten"))
        
        # Suchfeld
        search_layout = QtWidgets.QHBoxLayout()
        self.ed_search = QtWidgets.QLineEdit()
        self.ed_search.setPlaceholderText("Patient suchen...")
        self.btn_clear_search = QtWidgets.QPushButton("✕")
        self.btn_clear_search.setMaximumWidth(30)
        self.btn_clear_search.setToolTip("Suche löschen")
        search_layout.addWidget(self.ed_search)
        search_layout.addWidget(self.btn_clear_search)
        left.addLayout(search_layout)
        
        # Filter-Buttons
        filter_layout = QtWidgets.QHBoxLayout()
        self.btn_filter_all = QtWidgets.QPushButton("Alle")
        self.btn_filter_all.setCheckable(True)
        self.btn_filter_all.setChecked(True)
        self.btn_filter_favorites = QtWidgets.QPushButton("Favoriten")
        self.btn_filter_favorites.setCheckable(True)
        filter_layout.addWidget(self.btn_filter_all)
        filter_layout.addWidget(self.btn_filter_favorites)
        filter_layout.addStretch()
        left.addLayout(filter_layout)
        
        self.table = QtWidgets.QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["ID", "Name", "Vorname", "Geb.", "Telefon"])
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        left.addWidget(self.table)

        btn_box = QtWidgets.QHBoxLayout()
        self.btn_add = QtWidgets.QPushButton("Neuer Patient")
        self.btn_del = QtWidgets.QPushButton("Löschen")
        self.btn_toggle_favorite = QtWidgets.QPushButton("⭐ Favorit")
        self.btn_goa = QtWidgets.QPushButton("GOÄ-Rechnung")
        self.btn_letter = QtWidgets.QPushButton("Arztbrief")
        btn_box.addWidget(self.btn_add)
        btn_box.addWidget(self.btn_del)
        btn_box.addWidget(self.btn_toggle_favorite)
        btn_box.addWidget(self.btn_goa)
        btn_box.addWidget(self.btn_letter)
        left.addLayout(btn_box)

        # Rechte Seite: Rezeptformular
        right = QtWidgets.QFormLayout()
        right.addRow(QtWidgets.QLabel("Privatrezept (DIN A6)"))
        
        # Vorlagen-Auswahl
        template_layout = QtWidgets.QHBoxLayout()
        self.cb_template = QtWidgets.QComboBox()
        self.cb_template.setPlaceholderText("Vorlage auswählen...")
        self.btn_load_template = QtWidgets.QPushButton("Laden")
        self.btn_manage_templates = QtWidgets.QPushButton("Verwalten")
        template_layout.addWidget(self.cb_template)
        template_layout.addWidget(self.btn_load_template)
        template_layout.addWidget(self.btn_manage_templates)
        right.addRow("Vorlage", template_layout)
        
        self.ed_drug = QtWidgets.QLineEdit()
        self.ed_dosage = QtWidgets.QLineEdit()
        self.ed_pzn = QtWidgets.QLineEdit()
        self.ed_qty = QtWidgets.QLineEdit()
        self.ed_dirs = QtWidgets.QLineEdit()
        self.ed_issue = QtWidgets.QDateEdit(QtCore.QDate.currentDate())
        self.ed_issue.setCalendarPopup(True)

        right.addRow("Arzneimittel", self.ed_drug)
        right.addRow("Stärke/Dos.", self.ed_dosage)
        right.addRow("PZN", self.ed_pzn)
        right.addRow("Menge", self.ed_qty)
        right.addRow("Dosieranweisung", self.ed_dirs)
        right.addRow("Ausstellungsdatum", self.ed_issue)

        self.btn_export = QtWidgets.QPushButton("PDF erstellen …")
        right.addRow(self.btn_export)

        layout.addLayout(left, 2)
        layout.addLayout(right, 1)

        # Statusbar
        self.status = QtWidgets.QStatusBar()
        self.setStatusBar(self.status)

        # Verbindungen
        self.btn_add.clicked.connect(self._add_patient_dialog)
        self.btn_del.clicked.connect(self._delete_selected_patient)
        self.btn_toggle_favorite.clicked.connect(self._toggle_patient_favorite)
        self.btn_goa.clicked.connect(self._create_goa_invoice)
        self.btn_letter.clicked.connect(self._create_medical_letter)
        self.btn_load_template.clicked.connect(self._load_template)
        self.btn_manage_templates.clicked.connect(self._manage_templates)
        self.btn_export.clicked.connect(self._export_pdf)
        
        # Suche & Filter
        self.ed_search.textChanged.connect(self._filter_patients)
        self.btn_clear_search.clicked.connect(self._clear_search)
        self.btn_filter_all.clicked.connect(self._filter_all_patients)
        self.btn_filter_favorites.clicked.connect(self._filter_favorite_patients)

    # Datenoperationen
    def _load_patients(self, search_text="", filter_type="all"):
        cur = self.con.cursor()
        
        if filter_type == "favorites":
            if search_text:
                cur.execute("SELECT id, last_name, first_name, dob, phone, is_favorite FROM patient WHERE is_favorite=1 AND (last_name LIKE ? OR first_name LIKE ? OR phone LIKE ?) ORDER BY last_name ASC", 
                           (f"%{search_text}%", f"%{search_text}%", f"%{search_text}%"))
            else:
                cur.execute("SELECT id, last_name, first_name, dob, phone, is_favorite FROM patient WHERE is_favorite=1 ORDER BY last_name ASC")
        else:  # all
            if search_text:
                cur.execute("SELECT id, last_name, first_name, dob, phone, is_favorite FROM patient WHERE last_name LIKE ? OR first_name LIKE ? OR phone LIKE ? ORDER BY last_name ASC", 
                           (f"%{search_text}%", f"%{search_text}%", f"%{search_text}%"))
            else:
                cur.execute("SELECT id, last_name, first_name, dob, phone, is_favorite FROM patient ORDER BY last_name ASC")
        
        rows = cur.fetchall()
        self.table.setRowCount(0)
        for r in rows:
            row = self.table.rowCount()
            self.table.insertRow(row)
            for col, val in enumerate(r):
                if col == 5:  # is_favorite Spalte
                    continue  # Überspringen, da nicht in Tabelle angezeigt
                item = QtWidgets.QTableWidgetItem(str(val))
                if col == 0:
                    item.setFlags(item.flags() ^ QtCore.Qt.ItemIsEditable)
                self.table.setItem(row, col, item)
    
    def _filter_patients(self):
        search_text = self.ed_search.text()
        filter_type = "favorites" if self.btn_filter_favorites.isChecked() else "all"
        self._load_patients(search_text, filter_type)
    
    def _clear_search(self):
        self.ed_search.clear()
        self._filter_patients()
    
    def _filter_all_patients(self):
        self.btn_filter_favorites.setChecked(False)
        self._filter_patients()
    
    def _filter_favorite_patients(self):
        self.btn_filter_all.setChecked(False)
        self._filter_patients()

    def _toggle_patient_favorite(self):
        row = self.table.currentRow()
        if row < 0:
            QtWidgets.QMessageBox.warning(self, "Auswahl fehlt", "Bitte zuerst einen Patienten auswählen.")
            return
        
        pid = int(self.table.item(row, 0).text())
        cur = self.con.cursor()
        cur.execute("SELECT is_favorite FROM patient WHERE id=?", (pid,))
        is_favorite = cur.fetchone()[0]
        
        cur.execute("UPDATE patient SET is_favorite=? WHERE id=?", (not is_favorite, pid))
        self.con.commit()
        
        # Button-Text aktualisieren
        self.btn_toggle_favorite.setText("⭐ Favorit" if not is_favorite else "⭐ Entfernen")
        
        # Liste aktualisieren
        self._filter_patients()
        self.status.showMessage("Favorit-Status geändert", 2000)

    def _add_patient_dialog(self):
        dlg = PatientDialog(self.con, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self._load_patients()
            self.status.showMessage("Patient gespeichert", 3000)

    def _delete_selected_patient(self):
        row = self.table.currentRow()
        if row < 0:
            return
        pid = int(self.table.item(row, 0).text())
        m = QtWidgets.QMessageBox.question(self, "Löschen bestätigen", f"Patient #{pid} wirklich löschen?")
        if m == QtWidgets.QMessageBox.Yes:
            cur = self.con.cursor()
            cur.execute("DELETE FROM patient WHERE id=?", (pid,))
            self.con.commit()
            self._load_patients()
            self.status.showMessage("Patient gelöscht", 3000)

    def _export_pdf(self):
        row = self.table.currentRow()
        if row < 0:
            QtWidgets.QMessageBox.warning(self, "Auswahl fehlt", "Bitte zuerst einen Patienten auswählen.")
            return
        pid = int(self.table.item(row, 0).text())
        cur = self.con.cursor()
        cur.execute("SELECT last_name, first_name, dob, street, zip, city, phone FROM patient WHERE id=?", (pid,))
        p = cur.fetchone()
        patient = {
            "last_name": p[0], "first_name": p[1], "dob": p[2],
            "street": p[3] or "", "zip": p[4] or "", "city": p[5] or "", "phone": p[6] or ""
        }
        cur.execute("SELECT doctor_name, specialty, address, phone, email, website, logo_path, footer_text FROM practice WHERE id=1")
        pr = cur.fetchone()
        practice = {
            "doctor_name": pr[0], "specialty": pr[1], "address": pr[2], "phone": pr[3],
            "email": pr[4] or "", "website": pr[5] or "", "logo_path": pr[6] or "", "footer_text": pr[7] or ""
        }

        rx = {
            "drug_name": self.ed_drug.text().strip(),
            "dosage": self.ed_dosage.text().strip(),
            "pzn": self.ed_pzn.text().strip(),
            "quantity": self.ed_qty.text().strip(),
            "directions": self.ed_dirs.text().strip(),
            "issue_date": self.ed_issue.date().toString("dd.MM.yyyy"),
        }
        if not rx["drug_name"]:
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld fehlt", "Bitte Arzneimittel eintragen.")
            return

        fname = f"Privatrezept_{patient['last_name']}_{patient['first_name']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        out_path = EXPORT_DIR / fname
        try:
            render_privat_rezept(out_path, practice, patient, rx)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Fehler beim PDF‑Export", str(e))
            return

        # Speicherung in DB (Verordnungsjournal)
        cur.execute(
            "INSERT INTO prescription (patient_id, drug_name, dosage, pzn, quantity, directions, issue_date)"
            " VALUES (?, ?, ?, ?, ?, ?, ?)",
            (pid, rx["drug_name"], rx["dosage"], rx["pzn"], rx["quantity"], rx["directions"], rx["issue_date"]) )
        self.con.commit()

        self.status.showMessage(f"PDF exportiert: {out_path}", 5000)
        QtWidgets.QMessageBox.information(self, "PDF erstellt", f"Gespeichert unter:\n{out_path}")

    def _open_practice_settings(self):
        dlg = PracticeSettingsDialog(self.con, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self.status.showMessage("Praxis-Einstellungen gespeichert", 3000)

    def _create_goa_invoice(self):
        row = self.table.currentRow()
        if row < 0:
            QtWidgets.QMessageBox.warning(self, "Auswahl fehlt", "Bitte zuerst einen Patienten auswählen.")
            return
        
        pid = int(self.table.item(row, 0).text())
        dlg = GOAInvoiceDialog(self.con, pid, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self.status.showMessage("GOÄ-Rechnung erstellt", 3000)

    def _create_medical_letter(self):
        row = self.table.currentRow()
        if row < 0:
            QtWidgets.QMessageBox.warning(self, "Auswahl fehlt", "Bitte zuerst einen Patienten auswählen.")
            return
        
        pid = int(self.table.item(row, 0).text())
        dlg = MedicalLetterDialog(self.con, pid, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self.status.showMessage("Arztbrief erstellt", 3000)

    def _load_templates(self):
        """Rezept-Vorlagen in ComboBox laden"""
        cur = self.con.cursor()
        cur.execute("SELECT id, name, is_favorite FROM prescription_template ORDER BY is_favorite DESC, name ASC")
        templates = cur.fetchall()
        
        self.cb_template.clear()
        self.cb_template.addItem("", None)  # Leere Auswahl
        
        for template_id, name, is_favorite in templates:
            display_name = f"⭐ {name}" if is_favorite else name
            self.cb_template.addItem(display_name, template_id)

    def _load_template(self):
        """Ausgewählte Vorlage in das Formular laden"""
        template_id = self.cb_template.currentData()
        if not template_id:
            return
        
        cur = self.con.cursor()
        cur.execute("SELECT drug_name, dosage, pzn, quantity, directions FROM prescription_template WHERE id=?", (template_id,))
        template = cur.fetchone()
        
        if template:
            self.ed_drug.setText(template[0] or "")
            self.ed_dosage.setText(template[1] or "")
            self.ed_pzn.setText(template[2] or "")
            self.ed_qty.setText(template[3] or "")
            self.ed_dirs.setText(template[4] or "")
            self.status.showMessage("Vorlage geladen", 2000)

    def _manage_templates(self):
        """Vorlagen-Verwaltungsdialog öffnen"""
        dlg = TemplateManagerDialog(self.con, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self._load_templates()
            self.status.showMessage("Vorlagen aktualisiert", 2000)

    def _export_patients_csv(self):
        """Patienten als CSV exportieren"""
        file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Patienten exportieren", f"patienten_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            "CSV-Dateien (*.csv)"
        )
        
        if not file_path:
            return
        
        try:
            import csv
            cur = self.con.cursor()
            cur.execute("SELECT last_name, first_name, dob, street, zip, city, phone, is_favorite, created_at FROM patient ORDER BY last_name ASC")
            patients = cur.fetchall()
            
            with open(file_path, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.writer(csvfile, delimiter=';')
                writer.writerow(['Nachname', 'Vorname', 'Geburtsdatum', 'Straße', 'PLZ', 'Ort', 'Telefon', 'Favorit', 'Erstellt'])
                
                for patient in patients:
                    writer.writerow([
                        patient[0], patient[1], patient[2], patient[3] or '',
                        patient[4] or '', patient[5] or '', patient[6] or '',
                        'Ja' if patient[7] else 'Nein', patient[8]
                    ])
            
            QtWidgets.QMessageBox.information(self, "Export erfolgreich", f"Patienten exportiert nach:\n{file_path}")
            self.status.showMessage("CSV-Export erfolgreich", 3000)
            
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Export-Fehler", f"Fehler beim CSV-Export:\n{str(e)}")

    def _import_patients_csv(self):
        """Patienten aus CSV importieren"""
        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self, "Patienten importieren", "", "CSV-Dateien (*.csv)"
        )
        
        if not file_path:
            return
        
        try:
            import csv
            cur = self.con.cursor()
            imported_count = 0
            error_count = 0
            
            with open(file_path, 'r', newline='', encoding='utf-8') as csvfile:
                reader = csv.reader(csvfile, delimiter=';')
                header = next(reader, None)  # Header überspringen
                
                for row_num, row in enumerate(reader, start=2):
                    try:
                        if len(row) < 3:  # Mindestens Nachname, Vorname, Geburtsdatum
                            continue
                        
                        last_name = row[0].strip()
                        first_name = row[1].strip()
                        dob = row[2].strip()
                        
                        if not last_name or not first_name or not dob:
                            continue
                        
                        street = row[3].strip() if len(row) > 3 else ''
                        zip_code = row[4].strip() if len(row) > 4 else ''
                        city = row[5].strip() if len(row) > 5 else ''
                        phone = row[6].strip() if len(row) > 6 else ''
                        is_favorite = row[7].strip().lower() in ['ja', 'yes', '1', 'true'] if len(row) > 7 else False
                        
                        # Prüfen ob Patient bereits existiert
                        cur.execute("SELECT id FROM patient WHERE last_name=? AND first_name=? AND dob=?", 
                                  (last_name, first_name, dob))
                        if cur.fetchone():
                            continue  # Patient bereits vorhanden
                        
                        # Patient einfügen
                        cur.execute(
                            "INSERT INTO patient (last_name, first_name, dob, street, zip, city, phone, is_favorite, created_at)"
                            " VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                            (last_name, first_name, dob, street, zip_code, city, phone, is_favorite, datetime.now().isoformat())
                        )
                        imported_count += 1
                        
                    except Exception as e:
                        error_count += 1
                        print(f"Fehler in Zeile {row_num}: {e}")
                        continue
            
            self.con.commit()
            self._load_patients()
            
            message = f"Import abgeschlossen:\n{imported_count} Patienten importiert"
            if error_count > 0:
                message += f"\n{error_count} Zeilen übersprungen (Fehler)"
            
            QtWidgets.QMessageBox.information(self, "Import erfolgreich", message)
            self.status.showMessage(f"CSV-Import: {imported_count} Patienten", 5000)
            
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Import-Fehler", f"Fehler beim CSV-Import:\n{str(e)}")


class PatientDialog(QtWidgets.QDialog):
    def __init__(self, con, parent=None):
        super().__init__(parent)
        self.con = con
        self.setWindowTitle("Patient aufnehmen")
        self.setModal(True)
        form = QtWidgets.QFormLayout(self)

        self.ed_last = QtWidgets.QLineEdit()
        self.ed_first = QtWidgets.QLineEdit()
        self.ed_dob = QtWidgets.QDateEdit(QtCore.QDate(1990,1,1))
        self.ed_dob.setCalendarPopup(True)
        self.ed_street = QtWidgets.QLineEdit()
        self.ed_zip = QtWidgets.QLineEdit()
        self.ed_city = QtWidgets.QLineEdit()
        self.ed_phone = QtWidgets.QLineEdit()

        form.addRow("Nachname", self.ed_last)
        form.addRow("Vorname", self.ed_first)
        form.addRow("Geburtsdatum", self.ed_dob)
        form.addRow("Straße", self.ed_street)
        form.addRow("PLZ", self.ed_zip)
        form.addRow("Ort", self.ed_city)
        form.addRow("Telefon", self.ed_phone)

        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        form.addRow(btns)

    def _save(self):
        last = self.ed_last.text().strip()
        first = self.ed_first.text().strip()
        dob = self.ed_dob.date().toString("dd.MM.yyyy")
        if not last or not first:
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Vor‑ und Nachname eintragen.")
            return
        cur = self.con.cursor()
        cur.execute(
            "INSERT INTO patient (last_name, first_name, dob, street, zip, city, phone, created_at)"
            " VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (last, first, dob, self.ed_street.text().strip(), self.ed_zip.text().strip(),
             self.ed_city.text().strip(), self.ed_phone.text().strip(), datetime.now().isoformat())
        )
        self.con.commit()
        self.accept()


class PracticeSettingsDialog(QtWidgets.QDialog):
    def __init__(self, con, parent=None):
        super().__init__(parent)
        self.con = con
        self.setWindowTitle("Praxis-Einstellungen")
        self.setModal(True)
        self.resize(500, 400)
        
        layout = QtWidgets.QVBoxLayout(self)
        
        # Formular
        form = QtWidgets.QFormLayout()
        
        self.ed_doctor = QtWidgets.QLineEdit()
        self.ed_specialty = QtWidgets.QLineEdit()
        self.ed_address = QtWidgets.QTextEdit()
        self.ed_address.setMaximumHeight(80)
        self.ed_phone = QtWidgets.QLineEdit()
        self.ed_email = QtWidgets.QLineEdit()
        self.ed_website = QtWidgets.QLineEdit()
        self.ed_footer = QtWidgets.QTextEdit()
        self.ed_footer.setMaximumHeight(60)
        
        # Logo-Auswahl
        logo_layout = QtWidgets.QHBoxLayout()
        self.ed_logo = QtWidgets.QLineEdit()
        self.ed_logo.setReadOnly(True)
        self.btn_logo = QtWidgets.QPushButton("Logo auswählen...")
        self.btn_logo.clicked.connect(self._select_logo)
        logo_layout.addWidget(self.ed_logo)
        logo_layout.addWidget(self.btn_logo)
        
        form.addRow("Arzt/Ärztin", self.ed_doctor)
        form.addRow("Fachrichtung", self.ed_specialty)
        form.addRow("Adresse", self.ed_address)
        form.addRow("Telefon", self.ed_phone)
        form.addRow("E-Mail", self.ed_email)
        form.addRow("Website", self.ed_website)
        form.addRow("Logo", logo_layout)
        form.addRow("Fußzeile", self.ed_footer)
        
        layout.addLayout(form)
        
        # Buttons
        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)
        
        self._load_data()
    
    def _load_data(self):
        cur = self.con.cursor()
        cur.execute("SELECT doctor_name, specialty, address, phone, email, website, logo_path, footer_text FROM practice WHERE id=1")
        data = cur.fetchone()
        if data:
            self.ed_doctor.setText(data[0] or "")
            self.ed_specialty.setText(data[1] or "")
            self.ed_address.setPlainText(data[2] or "")
            self.ed_phone.setText(data[3] or "")
            self.ed_email.setText(data[4] or "")
            self.ed_website.setText(data[5] or "")
            self.ed_logo.setText(data[6] or "")
            self.ed_footer.setPlainText(data[7] or "")
    
    def _select_logo(self):
        file_path, _ = QtWidgets.QFileDialog.getOpenFileName(
            self, "Logo auswählen", "", "Bilddateien (*.png *.jpg *.jpeg *.gif *.bmp)"
        )
        if file_path:
            self.ed_logo.setText(file_path)
    
    def _save(self):
        cur = self.con.cursor()
        cur.execute(
            "UPDATE practice SET doctor_name=?, specialty=?, address=?, phone=?, email=?, website=?, logo_path=?, footer_text=? WHERE id=1",
            (
                self.ed_doctor.text().strip(),
                self.ed_specialty.text().strip(),
                self.ed_address.toPlainText().strip(),
                self.ed_phone.text().strip(),
                self.ed_email.text().strip(),
                self.ed_website.text().strip(),
                self.ed_logo.text().strip(),
                self.ed_footer.toPlainText().strip()
            )
        )
        self.con.commit()
        self.accept()


class GOAInvoiceDialog(QtWidgets.QDialog):
    def __init__(self, con, patient_id, parent=None):
        super().__init__(parent)
        self.con = con
        self.patient_id = patient_id
        self.setWindowTitle("GOÄ-Rechnung erstellen")
        self.setModal(True)
        self.resize(700, 500)
        
        layout = QtWidgets.QVBoxLayout(self)
        
        # Rechnungsdaten
        form = QtWidgets.QFormLayout()
        
        self.ed_invoice_number = QtWidgets.QLineEdit()
        self.ed_invoice_number.setText(f"GOÄ-{datetime.now().strftime('%Y%m%d-%H%M%S')}")
        self.ed_invoice_date = QtWidgets.QDateEdit(QtCore.QDate.currentDate())
        self.ed_invoice_date.setCalendarPopup(True)
        self.ed_due_date = QtWidgets.QDateEdit(QtCore.QDate.currentDate().addDays(14))
        self.ed_due_date.setCalendarPopup(True)
        self.ed_status = QtWidgets.QComboBox()
        self.ed_status.addItems(["offen", "bezahlt", "überfällig", "storniert"])
        self.ed_notes = QtWidgets.QTextEdit()
        self.ed_notes.setMaximumHeight(80)
        
        form.addRow("Rechnungsnummer", self.ed_invoice_number)
        form.addRow("Rechnungsdatum", self.ed_invoice_date)
        form.addRow("Fälligkeitsdatum", self.ed_due_date)
        form.addRow("Status", self.ed_status)
        form.addRow("Notizen", self.ed_notes)
        
        layout.addLayout(form)
        
        # GOÄ-Positionen
        layout.addWidget(QtWidgets.QLabel("GOÄ-Positionen:"))
        
        # Tabelle für GOÄ-Items
        self.items_table = QtWidgets.QTableWidget(0, 5)
        self.items_table.setHorizontalHeaderLabels(["GOÄ-Nr.", "Beschreibung", "Menge", "Einzelpreis", "Gesamtpreis"])
        self.items_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        layout.addWidget(self.items_table)
        
        # Buttons für GOÄ-Items
        items_btn_layout = QtWidgets.QHBoxLayout()
        self.btn_add_item = QtWidgets.QPushButton("Position hinzufügen")
        self.btn_remove_item = QtWidgets.QPushButton("Position entfernen")
        items_btn_layout.addWidget(self.btn_add_item)
        items_btn_layout.addWidget(self.btn_remove_item)
        items_btn_layout.addStretch()
        layout.addLayout(items_btn_layout)
        
        # Gesamtsumme
        self.lbl_total = QtWidgets.QLabel("Gesamtsumme: 0,00 €")
        self.lbl_total.setStyleSheet("font-weight: bold; font-size: 14px;")
        layout.addWidget(self.lbl_total)
        
        # Dialog-Buttons
        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)
        
        # Verbindungen
        self.btn_add_item.clicked.connect(self._add_item)
        self.btn_remove_item.clicked.connect(self._remove_item)
        self.items_table.itemChanged.connect(self._update_totals)
        
        self._add_item()  # Erste Zeile hinzufügen
    
    def _add_item(self):
        row = self.items_table.rowCount()
        self.items_table.insertRow(row)
        
        # GOÄ-Nummer
        goa_edit = QtWidgets.QLineEdit()
        goa_edit.setPlaceholderText("z.B. 1")
        self.items_table.setCellWidget(row, 0, goa_edit)
        
        # Beschreibung
        desc_edit = QtWidgets.QLineEdit()
        desc_edit.setPlaceholderText("z.B. Beratung")
        self.items_table.setCellWidget(row, 1, desc_edit)
        
        # Menge
        qty_edit = QtWidgets.QSpinBox()
        qty_edit.setMinimum(1)
        qty_edit.setMaximum(999)
        qty_edit.setValue(1)
        self.items_table.setCellWidget(row, 2, qty_edit)
        
        # Einzelpreis
        price_edit = QtWidgets.QDoubleSpinBox()
        price_edit.setMinimum(0.0)
        price_edit.setMaximum(9999.99)
        price_edit.setDecimals(2)
        price_edit.setSuffix(" €")
        self.items_table.setCellWidget(row, 3, price_edit)
        
        # Gesamtpreis (berechnet)
        total_label = QtWidgets.QLabel("0,00 €")
        total_label.setAlignment(QtCore.Qt.AlignCenter)
        self.items_table.setCellWidget(row, 4, total_label)
        
        # Verbindungen für automatische Berechnung
        qty_edit.valueChanged.connect(self._update_row_total)
        price_edit.valueChanged.connect(self._update_row_total)
    
    def _remove_item(self):
        row = self.items_table.currentRow()
        if row >= 0:
            self.items_table.removeRow(row)
            self._update_totals()
    
    def _update_row_total(self):
        sender = self.sender()
        row = self.items_table.currentRow()
        if row >= 0:
            qty_widget = self.items_table.cellWidget(row, 2)
            price_widget = self.items_table.cellWidget(row, 3)
            total_widget = self.items_table.cellWidget(row, 4)
            
            if qty_widget and price_widget and total_widget:
                total = qty_widget.value() * price_widget.value()
                total_widget.setText(f"{total:.2f} €")
                self._update_totals()
    
    def _update_totals(self):
        total = 0.0
        for row in range(self.items_table.rowCount()):
            total_widget = self.items_table.cellWidget(row, 4)
            if total_widget:
                total_text = total_widget.text().replace(" €", "").replace(",", ".")
                try:
                    total += float(total_text)
                except ValueError:
                    pass
        
        self.lbl_total.setText(f"Gesamtsumme: {total:.2f} €")
    
    def _save(self):
        if not self.ed_invoice_number.text().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Rechnungsnummer eingeben.")
            return
        
        # GOÄ-Items sammeln
        items = []
        total_amount = 0.0
        
        for row in range(self.items_table.rowCount()):
            goa_widget = self.items_table.cellWidget(row, 0)
            desc_widget = self.items_table.cellWidget(row, 1)
            qty_widget = self.items_table.cellWidget(row, 2)
            price_widget = self.items_table.cellWidget(row, 3)
            
            if (goa_widget and desc_widget and qty_widget and price_widget and
                goa_widget.text().strip() and desc_widget.text().strip()):
                
                goa_number = goa_widget.text().strip()
                description = desc_widget.text().strip()
                quantity = qty_widget.value()
                unit_price = price_widget.value()
                total_price = quantity * unit_price
                
                items.append({
                    'goa_number': goa_number,
                    'description': description,
                    'quantity': quantity,
                    'unit_price': unit_price,
                    'total_price': total_price
                })
                
                total_amount += total_price
        
        if not items:
            QtWidgets.QMessageBox.warning(self, "Keine Positionen", "Bitte mindestens eine GOÄ-Position hinzufügen.")
            return
        
        # Rechnung in DB speichern
        cur = self.con.cursor()
        invoice_data = {
            'patient_id': self.patient_id,
            'invoice_number': self.ed_invoice_number.text().strip(),
            'invoice_date': self.ed_invoice_date.date().toString("dd.MM.yyyy"),
            'due_date': self.ed_due_date.date().toString("dd.MM.yyyy"),
            'total_amount': total_amount,
            'status': self.ed_status.currentText(),
            'notes': self.ed_notes.toPlainText().strip(),
            'created_at': datetime.now().isoformat()
        }
        
        cur.execute(
            "INSERT INTO goa_invoice (patient_id, invoice_number, invoice_date, due_date, total_amount, status, notes, created_at)"
            " VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (invoice_data['patient_id'], invoice_data['invoice_number'], invoice_data['invoice_date'],
             invoice_data['due_date'], invoice_data['total_amount'], invoice_data['status'],
             invoice_data['notes'], invoice_data['created_at'])
        )
        
        invoice_id = cur.lastrowid
        
        # GOÄ-Items speichern
        for item in items:
            cur.execute(
                "INSERT INTO goa_item (invoice_id, goa_number, description, quantity, unit_price, total_price)"
                " VALUES (?, ?, ?, ?, ?, ?)",
                (invoice_id, item['goa_number'], item['description'], item['quantity'],
                 item['unit_price'], item['total_price'])
            )
        
        self.con.commit()
        self.accept()


class MedicalLetterDialog(QtWidgets.QDialog):
    def __init__(self, con, patient_id, parent=None):
        super().__init__(parent)
        self.con = con
        self.patient_id = patient_id
        self.setWindowTitle("Arztbrief erstellen")
        self.setModal(True)
        self.resize(600, 500)
        
        layout = QtWidgets.QVBoxLayout(self)
        
        # Formular
        form = QtWidgets.QFormLayout()
        
        self.ed_letter_number = QtWidgets.QLineEdit()
        self.ed_letter_number.setText(f"AB-{datetime.now().strftime('%Y%m%d-%H%M%S')}")
        self.ed_letter_date = QtWidgets.QDateEdit(QtCore.QDate.currentDate())
        self.ed_letter_date.setCalendarPopup(True)
        self.ed_recipient = QtWidgets.QLineEdit()
        self.ed_recipient.setPlaceholderText("z.B. Dr. med. Max Mustermann, Facharzt für Innere Medizin")
        self.ed_subject = QtWidgets.QLineEdit()
        self.ed_subject.setPlaceholderText("z.B. Überweisung zur weiteren Abklärung")
        
        form.addRow("Briefnummer", self.ed_letter_number)
        form.addRow("Datum", self.ed_letter_date)
        form.addRow("Empfänger", self.ed_recipient)
        form.addRow("Betreff", self.ed_subject)
        
        layout.addLayout(form)
        
        # Briefinhalt
        layout.addWidget(QtWidgets.QLabel("Briefinhalt:"))
        self.ed_content = QtWidgets.QTextEdit()
        self.ed_content.setPlaceholderText("Hier den Briefinhalt eingeben...")
        layout.addWidget(self.ed_content)
        
        # Export-Buttons
        export_layout = QtWidgets.QHBoxLayout()
        self.btn_export_docx = QtWidgets.QPushButton("DOCX exportieren")
        self.btn_export_docx.setEnabled(DOCX_AVAILABLE)
        if not DOCX_AVAILABLE:
            self.btn_export_docx.setToolTip("python-docx nicht installiert. Installieren Sie es mit: pip install python-docx")
        export_layout.addWidget(self.btn_export_docx)
        export_layout.addStretch()
        layout.addLayout(export_layout)
        
        # Dialog-Buttons
        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)
        
        # Verbindungen
        self.btn_export_docx.clicked.connect(self._export_docx)
    
    def _export_docx(self):
        if not self._validate_form():
            return
        
        # Patientendaten laden
        cur = self.con.cursor()
        cur.execute("SELECT last_name, first_name, dob, street, zip, city, phone FROM patient WHERE id=?", (self.patient_id,))
        p = cur.fetchone()
        patient = {
            "last_name": p[0], "first_name": p[1], "dob": p[2],
            "street": p[3] or "", "zip": p[4] or "", "city": p[5] or "", "phone": p[6] or ""
        }
        
        # Praxisdaten laden
        cur.execute("SELECT doctor_name, specialty, address, phone, email, website, logo_path, footer_text FROM practice WHERE id=1")
        pr = cur.fetchone()
        practice = {
            "doctor_name": pr[0], "specialty": pr[1], "address": pr[2], "phone": pr[3],
            "email": pr[4] or "", "website": pr[5] or "", "logo_path": pr[6] or "", "footer_text": pr[7] or ""
        }
        
        # Briefdaten
        letter = {
            "letter_number": self.ed_letter_number.text().strip(),
            "letter_date": self.ed_letter_date.date().toString("dd.MM.yyyy"),
            "recipient": self.ed_recipient.text().strip(),
            "subject": self.ed_subject.text().strip(),
            "content": self.ed_content.toPlainText().strip()
        }
        
        # DOCX-Datei erstellen
        fname = f"Arztbrief_{patient['last_name']}_{patient['first_name']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        out_path = EXPORT_DIR / fname
        
        try:
            render_medical_letter_docx(out_path, practice, patient, letter)
            QtWidgets.QMessageBox.information(self, "DOCX erstellt", f"Arztbrief gespeichert unter:\n{out_path}")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Fehler beim DOCX-Export", str(e))
    
    def _validate_form(self):
        if not self.ed_letter_number.text().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Briefnummer eingeben.")
            return False
        if not self.ed_recipient.text().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Empfänger eingeben.")
            return False
        if not self.ed_subject.text().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Betreff eingeben.")
            return False
        if not self.ed_content.toPlainText().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Briefinhalt eingeben.")
            return False
        return True
    
    def _save(self):
        if not self._validate_form():
            return
        
        # Brief in DB speichern
        cur = self.con.cursor()
        cur.execute(
            "INSERT INTO medical_letter (patient_id, letter_number, letter_date, recipient, subject, content, created_at)"
            " VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                self.patient_id,
                self.ed_letter_number.text().strip(),
                self.ed_letter_date.date().toString("dd.MM.yyyy"),
                self.ed_recipient.text().strip(),
                self.ed_subject.text().strip(),
                self.ed_content.toPlainText().strip(),
                datetime.now().isoformat()
            )
        )
        self.con.commit()
        self.accept()


class TemplateManagerDialog(QtWidgets.QDialog):
    def __init__(self, con, parent=None):
        super().__init__(parent)
        self.con = con
        self.setWindowTitle("Rezept-Vorlagen verwalten")
        self.setModal(True)
        self.resize(800, 500)
        
        layout = QtWidgets.QVBoxLayout(self)
        
        # Tabelle für Vorlagen
        self.table = QtWidgets.QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["ID", "Name", "Arzneimittel", "Dosierung", "PZN", "Favorit"])
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        layout.addWidget(self.table)
        
        # Buttons
        btn_layout = QtWidgets.QHBoxLayout()
        self.btn_add = QtWidgets.QPushButton("Neue Vorlage")
        self.btn_edit = QtWidgets.QPushButton("Bearbeiten")
        self.btn_delete = QtWidgets.QPushButton("Löschen")
        self.btn_toggle_favorite = QtWidgets.QPushButton("Favorit umschalten")
        btn_layout.addWidget(self.btn_add)
        btn_layout.addWidget(self.btn_edit)
        btn_layout.addWidget(self.btn_delete)
        btn_layout.addWidget(self.btn_toggle_favorite)
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        
        # Dialog-Buttons
        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Close)
        btns.rejected.connect(self.accept)
        layout.addWidget(btns)
        
        # Verbindungen
        self.btn_add.clicked.connect(self._add_template)
        self.btn_edit.clicked.connect(self._edit_template)
        self.btn_delete.clicked.connect(self._delete_template)
        self.btn_toggle_favorite.clicked.connect(self._toggle_favorite)
        
        self._load_templates()
    
    def _load_templates(self):
        """Vorlagen in Tabelle laden"""
        cur = self.con.cursor()
        cur.execute("SELECT id, name, drug_name, dosage, pzn, is_favorite FROM prescription_template ORDER BY is_favorite DESC, name ASC")
        templates = cur.fetchall()
        
        self.table.setRowCount(0)
        for template in templates:
            row = self.table.rowCount()
            self.table.insertRow(row)
            
            # ID
            id_item = QtWidgets.QTableWidgetItem(str(template[0]))
            id_item.setFlags(id_item.flags() ^ QtCore.Qt.ItemIsEditable)
            self.table.setItem(row, 0, id_item)
            
            # Name
            self.table.setItem(row, 1, QtWidgets.QTableWidgetItem(template[1]))
            
            # Arzneimittel
            self.table.setItem(row, 2, QtWidgets.QTableWidgetItem(template[2]))
            
            # Dosierung
            self.table.setItem(row, 3, QtWidgets.QTableWidgetItem(template[3] or ""))
            
            # PZN
            self.table.setItem(row, 4, QtWidgets.QTableWidgetItem(template[4] or ""))
            
            # Favorit
            favorite_item = QtWidgets.QTableWidgetItem("⭐" if template[5] else "")
            favorite_item.setTextAlignment(QtCore.Qt.AlignCenter)
            self.table.setItem(row, 5, favorite_item)
    
    def _add_template(self):
        dlg = TemplateEditDialog(self.con, self)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self._load_templates()
    
    def _edit_template(self):
        row = self.table.currentRow()
        if row < 0:
            return
        
        template_id = int(self.table.item(row, 0).text())
        dlg = TemplateEditDialog(self.con, self, template_id)
        if dlg.exec() == QtWidgets.QDialog.Accepted:
            self._load_templates()
    
    def _delete_template(self):
        row = self.table.currentRow()
        if row < 0:
            return
        
        template_id = int(self.table.item(row, 0).text())
        template_name = self.table.item(row, 1).text()
        
        reply = QtWidgets.QMessageBox.question(
            self, "Löschen bestätigen", 
            f"Vorlage '{template_name}' wirklich löschen?",
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No
        )
        
        if reply == QtWidgets.QMessageBox.Yes:
            cur = self.con.cursor()
            cur.execute("DELETE FROM prescription_template WHERE id=?", (template_id,))
            self.con.commit()
            self._load_templates()
    
    def _toggle_favorite(self):
        row = self.table.currentRow()
        if row < 0:
            return
        
        template_id = int(self.table.item(row, 0).text())
        is_favorite = self.table.item(row, 5).text() == "⭐"
        
        cur = self.con.cursor()
        cur.execute("UPDATE prescription_template SET is_favorite=? WHERE id=?", (not is_favorite, template_id))
        self.con.commit()
        self._load_templates()


class TemplateEditDialog(QtWidgets.QDialog):
    def __init__(self, con, parent=None, template_id=None):
        super().__init__(parent)
        self.con = con
        self.template_id = template_id
        self.setWindowTitle("Vorlage bearbeiten" if template_id else "Neue Vorlage")
        self.setModal(True)
        self.resize(400, 300)
        
        layout = QtWidgets.QVBoxLayout(self)
        form = QtWidgets.QFormLayout()
        
        self.ed_name = QtWidgets.QLineEdit()
        self.ed_drug = QtWidgets.QLineEdit()
        self.ed_dosage = QtWidgets.QLineEdit()
        self.ed_pzn = QtWidgets.QLineEdit()
        self.ed_quantity = QtWidgets.QLineEdit()
        self.ed_directions = QtWidgets.QLineEdit()
        self.cb_favorite = QtWidgets.QCheckBox("Als Favorit markieren")
        
        form.addRow("Name", self.ed_name)
        form.addRow("Arzneimittel", self.ed_drug)
        form.addRow("Dosierung", self.ed_dosage)
        form.addRow("PZN", self.ed_pzn)
        form.addRow("Menge", self.ed_quantity)
        form.addRow("Dosieranweisung", self.ed_directions)
        form.addRow("", self.cb_favorite)
        
        layout.addLayout(form)
        
        # Dialog-Buttons
        btns = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        btns.accepted.connect(self._save)
        btns.rejected.connect(self.reject)
        layout.addWidget(btns)
        
        if template_id:
            self._load_template()
    
    def _load_template(self):
        cur = self.con.cursor()
        cur.execute("SELECT name, drug_name, dosage, pzn, quantity, directions, is_favorite FROM prescription_template WHERE id=?", (self.template_id,))
        template = cur.fetchone()
        
        if template:
            self.ed_name.setText(template[0])
            self.ed_drug.setText(template[1])
            self.ed_dosage.setText(template[2] or "")
            self.ed_pzn.setText(template[3] or "")
            self.ed_quantity.setText(template[4] or "")
            self.ed_directions.setText(template[5] or "")
            self.cb_favorite.setChecked(bool(template[6]))
    
    def _save(self):
        if not self.ed_name.text().strip() or not self.ed_drug.text().strip():
            QtWidgets.QMessageBox.warning(self, "Pflichtfeld", "Bitte Name und Arzneimittel eingeben.")
            return
        
        cur = self.con.cursor()
        
        if self.template_id:
            # Update
            cur.execute(
                "UPDATE prescription_template SET name=?, drug_name=?, dosage=?, pzn=?, quantity=?, directions=?, is_favorite=? WHERE id=?",
                (self.ed_name.text().strip(), self.ed_drug.text().strip(), self.ed_dosage.text().strip(),
                 self.ed_pzn.text().strip(), self.ed_quantity.text().strip(), self.ed_directions.text().strip(),
                 self.cb_favorite.isChecked(), self.template_id)
            )
        else:
            # Insert
            cur.execute(
                "INSERT INTO prescription_template (name, drug_name, dosage, pzn, quantity, directions, is_favorite, created_at)"
                " VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (self.ed_name.text().strip(), self.ed_drug.text().strip(), self.ed_dosage.text().strip(),
                 self.ed_pzn.text().strip(), self.ed_quantity.text().strip(), self.ed_directions.text().strip(),
                 self.cb_favorite.isChecked(), datetime.now().isoformat())
            )
        
        self.con.commit()
        self.accept()


def main():
    init_storage()
    app = QtWidgets.QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    w = MainWindow()
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()


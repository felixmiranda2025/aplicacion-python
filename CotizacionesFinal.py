import sqlite3
import datetime
import os
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import tempfile

# ReportLab para PDF profesional
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch, cm
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                 TableStyle, HRFlowable, KeepTogether, Image)
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT

# ─────────────────────────── PALETA DE COLORES ───────────────────────────────
AZUL_OSCURO   = "#0D2B55"
AZUL_MEDIO    = "#1A4A8A"
AZUL_CLARO    = "#2E6DB4"
AZUL_SUAVE    = "#D6E4F7"
BLANCO        = "#FFFFFF"
GRIS_CLARO    = "#F4F6FA"
GRIS_TEXTO    = "#4A4A4A"
VERDE_OK      = "#27AE60"
ROJO_ERR      = "#C0392B"
NARANJA_WARN  = "#E67E22"

# ── Datos de contacto VEF ──
VEF_TELEFONO  = "+52 (722) 115-7792"
VEF_CORREO    = "soporte.ventas@vef-automatizacion.com"
VEF_NOMBRE    = "VEF Automatización"

DB_NAME   = "automatizacion.db"

def _detectar_logo():
    base = os.path.dirname(os.path.abspath(__file__))
    for nombre in ("logo.png", "logo.PNG", "logo.jpg", "logo.JPG",
                   "logo.jpeg", "logo.JPEG", "logo.bmp", "logo.BMP"):
        p = os.path.join(base, nombre)
        if os.path.isfile(p):
            return p
    return ""

LOGO_PATH = _detectar_logo()

# ──────────────────────── BASE DE DATOS ──────────────────────────────────────
def crear_tablas():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.executescript('''
        CREATE TABLE IF NOT EXISTS clientes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            contacto TEXT,
            direccion TEXT,
            telefono TEXT,
            email TEXT
        );
        CREATE TABLE IF NOT EXISTS proveedores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            contacto TEXT,
            direccion TEXT,
            telefono TEXT,
            email TEXT,
            rfc TEXT,
            condiciones_pago TEXT
        );
        CREATE TABLE IF NOT EXISTS ordenes_proveedor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            proveedor_id INTEGER,
            numero_op TEXT UNIQUE,
            fecha_emision TEXT DEFAULT CURRENT_DATE,
            fecha_entrega TEXT,
            condiciones_pago TEXT,
            lugar_entrega TEXT,
            notas TEXT,
            total REAL DEFAULT 0,
            moneda TEXT DEFAULT 'USD',
            estatus TEXT DEFAULT 'borrador',
            cotizacion_ref_pdf TEXT,
            FOREIGN KEY (proveedor_id) REFERENCES proveedores(id)
        );
        CREATE TABLE IF NOT EXISTS items_orden_proveedor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orden_id INTEGER,
            descripcion TEXT,
            cantidad INTEGER,
            precio_unitario REAL,
            total REAL,
            FOREIGN KEY (orden_id) REFERENCES ordenes_proveedor(id)
        );
        CREATE TABLE IF NOT EXISTS seguimientos_oc (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orden_id INTEGER,
            fecha TEXT DEFAULT CURRENT_TIMESTAMP,
            tipo TEXT,
            notas TEXT,
            proxima_accion TEXT,
            FOREIGN KEY (orden_id) REFERENCES ordenes_proveedor(id)
        );
        CREATE TABLE IF NOT EXISTS proyectos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            cliente_id INTEGER,
            responsable TEXT DEFAULT "VEF Automatización",
            fecha_creacion TEXT DEFAULT CURRENT_DATE,
            estatus TEXT DEFAULT "activo",
            FOREIGN KEY (cliente_id) REFERENCES clientes(id)
        );
        CREATE TABLE IF NOT EXISTS cotizaciones (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            proyecto_id INTEGER,
            numero_cotizacion TEXT UNIQUE,
            fecha_emision TEXT DEFAULT CURRENT_DATE,
            validez_hasta TEXT,
            alcance_tecnico TEXT,
            notas_importantes TEXT,
            comentarios_generales TEXT,
            servicio_postventa TEXT,
            condiciones_entrega TEXT,
            condiciones_pago TEXT,
            garantia TEXT,
            responsabilidad TEXT,
            validez TEXT,
            fuerza_mayor TEXT,
            ley_aplicable TEXT,
            firmas TEXT,
            total REAL,
            moneda TEXT DEFAULT 'USD',
            estatus TEXT DEFAULT "borrador",
            FOREIGN KEY (proyecto_id) REFERENCES proyectos(id)
        );
        CREATE TABLE IF NOT EXISTS items_cotizacion (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cotizacion_id INTEGER,
            descripcion TEXT,
            cantidad INTEGER,
            precio_unitario REAL,
            total REAL,
            FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
        );
        CREATE TABLE IF NOT EXISTS seguimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cotizacion_id INTEGER,
            fecha TEXT DEFAULT CURRENT_TIMESTAMP,
            tipo TEXT,
            notas TEXT,
            proxima_accion TEXT,
            FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
        );
        CREATE TABLE IF NOT EXISTS ordenes_compra (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cotizacion_id INTEGER UNIQUE,
            numero_oc TEXT,
            fecha TEXT DEFAULT CURRENT_DATE,
            archivo TEXT,
            FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
        );
        CREATE TABLE IF NOT EXISTS facturas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cotizacion_id INTEGER,
            numero_factura TEXT,
            fecha_emision TEXT DEFAULT CURRENT_DATE,
            monto REAL,
            estatus_pago TEXT DEFAULT "pendiente",
            archivo TEXT,
            FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
        );
        CREATE TABLE IF NOT EXISTS pagos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            factura_id INTEGER,
            fecha TEXT DEFAULT CURRENT_DATE,
            monto REAL,
            metodo TEXT,
            FOREIGN KEY (factura_id) REFERENCES facturas(id)
        );
    ''')
    conn.commit()
    conn.close()
    _migrar_db()


def _migrar_db():
    conn = sqlite3.connect(DB_NAME)
    cur  = conn.cursor()

    def add_col(table, column, col_type="TEXT"):
        try:
            cur.execute(f"ALTER TABLE {table} ADD COLUMN {column} {col_type}")
            conn.commit()
        except sqlite3.OperationalError:
            pass

    add_col("proveedores", "direccion",        "TEXT")
    add_col("proveedores", "rfc",              "TEXT")
    add_col("proveedores", "condiciones_pago", "TEXT")
    add_col("cotizaciones",        "moneda", "TEXT DEFAULT 'USD'")
    add_col("ordenes_compra", "archivo", "TEXT")
    add_col("facturas",       "archivo", "TEXT")
    # MEJORA 1: columna para PDF de cotización adjunto en OC proveedor
    add_col("ordenes_proveedor", "cotizacion_ref_pdf", "TEXT")
    add_col("ordenes_proveedor", "moneda", "TEXT DEFAULT 'USD'")

    cur.executescript('''
        CREATE TABLE IF NOT EXISTS ordenes_proveedor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            proveedor_id INTEGER,
            numero_op TEXT UNIQUE,
            fecha_emision TEXT DEFAULT CURRENT_DATE,
            fecha_entrega TEXT,
            condiciones_pago TEXT,
            lugar_entrega TEXT,
            notas TEXT,
            total REAL DEFAULT 0,
            estatus TEXT DEFAULT "borrador",
            cotizacion_ref_pdf TEXT,
            FOREIGN KEY (proveedor_id) REFERENCES proveedores(id)
        );
        CREATE TABLE IF NOT EXISTS items_orden_proveedor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orden_id INTEGER,
            descripcion TEXT,
            cantidad INTEGER,
            precio_unitario REAL,
            total REAL,
            FOREIGN KEY (orden_id) REFERENCES ordenes_proveedor(id)
        );
        CREATE TABLE IF NOT EXISTS seguimientos_oc (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            orden_id INTEGER,
            fecha TEXT DEFAULT CURRENT_TIMESTAMP,
            tipo TEXT,
            notas TEXT,
            proxima_accion TEXT,
            FOREIGN KEY (orden_id) REFERENCES ordenes_proveedor(id)
        );
    ''')
    conn.commit()
    conn.close()


class Database:
    def __init__(self):
        self.conn = None
        self.cursor = None

    def connect(self):
        self.conn = sqlite3.connect(DB_NAME)
        self.cursor = self.conn.cursor()

    def close(self):
        if self.conn:
            self.conn.close()

    def commit(self):
        if self.conn:
            self.conn.commit()

    def execute(self, sql, params=()):
        self.cursor.execute(sql, params)
        return self.cursor

    def fetchall(self):
        return self.cursor.fetchall()

    def fetchone(self):
        return self.cursor.fetchone()

    def lastrowid(self):
        return self.cursor.lastrowid


# ──────────────────────── GENERADOR PDF PROFESIONAL ──────────────────────────
def _pie_vef(story, styles_dict, RL_AZUL_MED):
    """
    MEJORA 2: Agrega bloque de pie de página con datos de contacto VEF.
    """
    s_footer = styles_dict['footer']
    s_contact = styles_dict['contact']

    story.append(Spacer(1, 14))
    story.append(HRFlowable(width="100%", thickness=1, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    # Tabla de contacto con diseño visual
    contact_data = [[
        Paragraph(
            f"<b>{VEF_NOMBRE}</b><br/>"
            f"📞 {VEF_TELEFONO}   ✉  {VEF_CORREO}",
            s_contact
        )
    ]]
    ct = Table(contact_data, colWidths=[17.6*cm])
    ct.setStyle(TableStyle([
        ('BACKGROUND',    (0,0),(-1,-1), colors.HexColor("#0D2B55")),
        ('TOPPADDING',    (0,0),(-1,-1), 8),
        ('BOTTOMPADDING', (0,0),(-1,-1), 8),
        ('LEFTPADDING',   (0,0),(-1,-1), 12),
        ('RIGHTPADDING',  (0,0),(-1,-1), 12),
        ('ALIGN',         (0,0),(-1,-1), 'CENTER'),
    ]))
    story.append(ct)
    story.append(Spacer(1, 4))
    story.append(Paragraph(
        f"Generado el {datetime.date.today().strftime('%d/%m/%Y')} · {VEF_NOMBRE}",
        s_footer))


def generar_pdf_cotizacion(cotizacion_id, pdf_path):
    db = Database()
    db.connect()

    db.execute('''
        SELECT c.id, c.numero_cotizacion, c.fecha_emision, c.validez_hasta,
               c.alcance_tecnico, c.notas_importantes, c.comentarios_generales,
               c.servicio_postventa, c.condiciones_entrega, c.condiciones_pago,
               c.garantia, c.responsabilidad, c.total, c.estatus,
               p.nombre AS proyecto,
               cl.nombre AS cliente, cl.contacto, cl.direccion, cl.email, cl.telefono,
               COALESCE(c.moneda, 'USD') AS moneda,
               c.validez, c.fuerza_mayor, c.ley_aplicable
        FROM cotizaciones c
        JOIN proyectos p ON c.proyecto_id = p.id
        JOIN clientes cl ON p.cliente_id = cl.id
        WHERE c.id = ?
    ''', (cotizacion_id,))
    cab = db.fetchone()

    if not cab:
        db.close()
        raise ValueError("Cotización no encontrada")

    db.execute('''
        SELECT descripcion, cantidad, precio_unitario, total
        FROM items_cotizacion WHERE cotizacion_id = ?
    ''', (cotizacion_id,))
    items = db.fetchall()
    db.close()

    doc = SimpleDocTemplate(
        pdf_path, pagesize=A4,
        rightMargin=1.8*cm, leftMargin=1.8*cm,
        topMargin=2*cm, bottomMargin=2*cm
    )

    RL_AZUL      = colors.HexColor("#0D2B55")
    RL_AZUL_MED  = colors.HexColor("#1A4A8A")
    RL_AZUL_SUV  = colors.HexColor("#D6E4F7")
    RL_GRIS      = colors.HexColor("#F4F6FA")
    RL_GRIS_BORD = colors.HexColor("#CCCCCC")
    RL_BLANCO    = colors.white

    styles = getSampleStyleSheet()

    def pstyle(name, parent='Normal', **kw):
        return ParagraphStyle(name, parent=styles[parent], **kw)

    s_titulo    = pstyle('Titulo',   fontSize=22, textColor=RL_BLANCO,
                          alignment=TA_CENTER, fontName='Helvetica-Bold', spaceAfter=4)
    s_subtitulo = pstyle('Sub',      fontSize=10, textColor=RL_BLANCO,
                          alignment=TA_CENTER, fontName='Helvetica', spaceAfter=2)
    s_section   = pstyle('Section',  fontSize=11, textColor=RL_AZUL,
                          fontName='Helvetica-Bold', spaceBefore=10, spaceAfter=4)
    s_body      = pstyle('Body',     fontSize=9,  textColor=colors.HexColor("#333333"),
                          fontName='Helvetica', spaceAfter=3, leading=13)
    s_bold      = pstyle('Bold',     fontSize=9,  textColor=colors.HexColor("#333333"),
                          fontName='Helvetica-Bold')
    s_total     = pstyle('Total',    fontSize=13, textColor=RL_BLANCO,
                          fontName='Helvetica-Bold', alignment=TA_RIGHT)
    s_footer    = pstyle('Footer',   fontSize=8,  textColor=colors.grey,
                          alignment=TA_CENTER)
    # MEJORA 2: estilo para datos de contacto VEF en pie
    s_contact   = pstyle('Contact',  fontSize=9,  textColor=RL_BLANCO,
                          fontName='Helvetica-Bold', alignment=TA_CENTER)

    styles_dict = {'footer': s_footer, 'contact': s_contact}

    story = []

    texto_cot_col = [
        [Paragraph("COTIZACIÓN COMERCIAL", s_titulo)],
        [Paragraph(f"No. {cab[1]}  |  Fecha: {cab[2]}  |  Válida hasta: {cab[3] or 'N/A'}", s_subtitulo)],
        [Paragraph(f"Proyecto: {cab[14]}", s_subtitulo)],
    ]

    logo_disponible = bool(LOGO_PATH and os.path.isfile(LOGO_PATH))

    if logo_disponible:
        try:
            logo_img = Image(LOGO_PATH)
            max_w, max_h = 5*cm, 3*cm
            ratio = min(max_w / logo_img.imageWidth, max_h / logo_img.imageHeight)
            logo_img.drawWidth  = logo_img.imageWidth  * ratio
            logo_img.drawHeight = logo_img.imageHeight * ratio
            inner = Table(texto_cot_col, colWidths=[11.8*cm])
            inner.setStyle(TableStyle([
                ('BACKGROUND',    (0,0), (-1,-1), RL_AZUL),
                ('TOPPADDING',    (0,0), (-1,-1), 6),
                ('BOTTOMPADDING', (0,0), (-1,-1), 6),
                ('LEFTPADDING',   (0,0), (-1,-1), 0),
            ]))
            header_data = [[logo_img, inner]]
            col_w = [5.4*cm, 12.2*cm]
            tbl_style = TableStyle([
                ('BACKGROUND',    (0,0), (0,-1), RL_BLANCO),
                ('ALIGN',         (0,0), (0,-1), 'CENTER'),
                ('VALIGN',        (0,0), (0,-1), 'MIDDLE'),
                ('BACKGROUND',    (1,0), (1,-1), RL_AZUL),
                ('TOPPADDING',    (0,0), (-1,-1), 10),
                ('BOTTOMPADDING', (0,0), (-1,-1), 10),
                ('LEFTPADDING',   (0,0), (0,-1), 8),
                ('LEFTPADDING',   (1,0), (1,-1), 14),
                ('RIGHTPADDING',  (0,0), (-1,-1), 8),
                ('BOX',           (0,0), (-1,-1), 0, RL_AZUL),
            ])
            header_table = Table(header_data, colWidths=col_w)
            header_table.setStyle(tbl_style)
        except Exception:
            logo_disponible = False

    if not logo_disponible:
        header_table = Table(texto_cot_col, colWidths=[17.6*cm])
        header_table.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), RL_AZUL),
            ('TOPPADDING',    (0,0), (-1,-1), 10),
            ('BOTTOMPADDING', (0,0), (-1,-1), 10),
            ('LEFTPADDING',   (0,0), (-1,-1), 14),
            ('RIGHTPADDING',  (0,0), (-1,-1), 14),
        ]))

    story.append(header_table)
    story.append(Spacer(1, 14))

    story.append(Paragraph("Información del Cliente", s_section))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    cliente_data = [
        [Paragraph("<b>Empresa:</b>",   s_body), Paragraph(cab[15] or "—", s_body),
         Paragraph("<b>Contacto:</b>",  s_body), Paragraph(cab[16] or "—", s_body)],
        [Paragraph("<b>Dirección:</b>", s_body), Paragraph(cab[17] or "—", s_body),
         Paragraph("<b>Email:</b>",     s_body), Paragraph(cab[18] or "—", s_body)],
        [Paragraph("<b>Teléfono:</b>",  s_body), Paragraph(cab[19] or "—", s_body),
         Paragraph("",                 s_body), Paragraph("",              s_body)],
    ]
    cl_table = Table(cliente_data, colWidths=[3*cm, 5.8*cm, 3*cm, 5.8*cm])
    cl_table.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,-1), RL_GRIS),
        ('BOX',           (0,0), (-1,-1), 0.5, RL_GRIS_BORD),
        ('INNERGRID',     (0,0), (-1,-1), 0.3, RL_GRIS_BORD),
        ('TOPPADDING',    (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
        ('LEFTPADDING',   (0,0), (-1,-1), 6),
        ('RIGHTPADDING',  (0,0), (-1,-1), 6),
    ]))
    story.append(cl_table)
    story.append(Spacer(1, 12))

    if cab[4]:
        story.append(Paragraph("Alcance Técnico", s_section))
        story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
        story.append(Spacer(1, 4))
        story.append(Paragraph(cab[4].replace('\n', '<br/>'), s_body))
        story.append(Spacer(1, 10))

    moneda_cot = cab[20] if len(cab) > 20 else "USD"
    sym_cot    = "$" if moneda_cot == "USD" else "MX$"

    story.append(Paragraph("Detalle de Partidas / Precios", s_section))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    item_header = [
        Paragraph("<b>Descripción</b>", s_bold),
        Paragraph("<b>Cant.</b>",       s_bold),
        Paragraph("<b>P. Unitario</b>", s_bold),
        Paragraph(f"<b>Total {moneda_cot}</b>", s_bold),
    ]
    item_rows = [item_header]
    subtotal = 0
    for i, it in enumerate(items):
        item_rows.append([
            Paragraph(str(it[0]), s_body),
            Paragraph(str(it[1]), s_body),
            Paragraph(f"{sym_cot}{it[2]:,.2f}", s_body),
            Paragraph(f"{sym_cot}{it[3]:,.2f}", s_body),
        ])
        subtotal += it[3]

    if not items:
        item_rows.append([Paragraph("Sin partidas registradas", s_body), "", "", ""])

    items_table = Table(item_rows, colWidths=[9.6*cm, 2*cm, 3*cm, 3*cm])
    row_colors = [('BACKGROUND', (0, 0), (-1, 0), RL_AZUL_MED),
                  ('TEXTCOLOR',  (0, 0), (-1, 0), RL_BLANCO),
                  ('FONTNAME',   (0, 0), (-1, 0), 'Helvetica-Bold'),
                  ('BOX',        (0, 0), (-1,-1), 0.5, RL_GRIS_BORD),
                  ('INNERGRID',  (0, 0), (-1,-1), 0.3, RL_GRIS_BORD),
                  ('TOPPADDING', (0, 0), (-1,-1), 5),
                  ('BOTTOMPADDING',(0,0),(-1,-1), 5),
                  ('LEFTPADDING', (0,0), (-1,-1), 6),
                  ('ALIGN',      (1, 1), (-1,-1), 'CENTER'),
                  ('ALIGN',      (2, 1), (-1,-1), 'RIGHT'),
                  ('ALIGN',      (3, 1), (-1,-1), 'RIGHT'),]
    for i in range(1, len(item_rows)):
        c = RL_AZUL_SUV if i % 2 == 1 else RL_BLANCO
        row_colors.append(('BACKGROUND', (0, i), (-1, i), c))
    items_table.setStyle(TableStyle(row_colors))
    story.append(items_table)
    story.append(Spacer(1, 6))

    total_val = cab[12] or subtotal
    total_data = [[Paragraph(f"TOTAL GENERAL:  {sym_cot}{total_val:,.2f} {moneda_cot}", s_total)]]
    total_table = Table(total_data, colWidths=[17.6*cm])
    total_table.setStyle(TableStyle([
        ('BACKGROUND',   (0,0),(-1,-1), RL_AZUL),
        ('TOPPADDING',   (0,0),(-1,-1), 10),
        ('BOTTOMPADDING',(0,0),(-1,-1), 10),
        ('RIGHTPADDING', (0,0),(-1,-1), 14),
    ]))
    story.append(total_table)
    story.append(Spacer(1, 14))

    condiciones = [
        ("Condiciones de Entrega y Pago", cab[8]),
        ("Garantía y Responsabilidad",    cab[10]),
        ("Servicio Postventa",            cab[7]),
        ("Notas Importantes",             cab[5]),
        ("Comentarios Generales",         cab[6]),
        ("Validez",                        cab[21] if len(cab) > 21 else None),
        ("Fuerza Mayor",                   cab[22] if len(cab) > 22 else None),
        ("Ley Aplicable y Jurisdicción",   cab[23] if len(cab) > 23 else None),
    ]
    cond_rows = []
    for titulo, valor in condiciones:
        if valor and str(valor).strip():
            cond_rows.append([
                Paragraph(titulo, s_bold),
                Paragraph(str(valor).replace('\n', '<br/>'), s_body)
            ])

    if cond_rows:
        story.append(Paragraph("Términos y Condiciones", s_section))
        story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
        story.append(Spacer(1, 6))
        cond_table = Table(cond_rows, colWidths=[4.8*cm, 12.8*cm])
        cond_table.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (0,-1), RL_AZUL_SUV),
            ('BOX',           (0,0), (-1,-1), 0.5, RL_GRIS_BORD),
            ('INNERGRID',     (0,0), (-1,-1), 0.3, RL_GRIS_BORD),
            ('TOPPADDING',    (0,0), (-1,-1), 6),
            ('BOTTOMPADDING', (0,0), (-1,-1), 6),
            ('LEFTPADDING',   (0,0), (-1,-1), 7),
            ('VALIGN',        (0,0), (-1,-1), 'TOP'),
        ]))
        story.append(cond_table)

    # MEJORA 2: pie de página con datos VEF
    _pie_vef(story, styles_dict, RL_AZUL_MED)

    page_w, page_h = A4

    def _draw_watermark(canvas_obj, doc_obj):
        if not (LOGO_PATH and os.path.isfile(LOGO_PATH)):
            return
        try:
            from reportlab.lib.utils import ImageReader
            canvas_obj.saveState()
            img_reader = ImageReader(LOGO_PATH)
            iw, ih = img_reader.getSize()
            max_wm = 12 * cm
            scale  = min(max_wm / iw, max_wm / ih)
            wm_w   = iw * scale
            wm_h   = ih * scale
            x = (page_w - wm_w) / 2
            y = (page_h - wm_h) / 2
            canvas_obj.setFillAlpha(0.12)
            canvas_obj.setStrokeAlpha(0.12)
            canvas_obj.drawImage(
                img_reader, x, y,
                width=wm_w, height=wm_h,
                preserveAspectRatio=True,
                mask='auto'
            )
            canvas_obj.restoreState()
        except Exception:
            pass

    doc.build(story,
              onFirstPage=_draw_watermark,
              onLaterPages=_draw_watermark)


# ──────────────────────── TEMA VISUAL AZUL ───────────────────────────────────
def aplicar_tema(app):
    style = ttk.Style()
    style.theme_use("clam")

    style.configure("TNotebook",           background=AZUL_OSCURO, borderwidth=0)
    style.configure("TNotebook.Tab",
                    background=AZUL_MEDIO, foreground=BLANCO,
                    padding=[16, 6], font=('Helvetica', 10, 'bold'))
    style.map("TNotebook.Tab",
              background=[("selected", AZUL_CLARO), ("active", AZUL_CLARO)],
              foreground=[("selected", BLANCO)])

    style.configure("TFrame",      background=GRIS_CLARO)
    style.configure("TLabelframe", background=GRIS_CLARO,
                    relief="flat", bordercolor=AZUL_MEDIO, labelmargins=6)
    style.configure("TLabelframe.Label",
                    foreground=AZUL_OSCURO, background=GRIS_CLARO,
                    font=('Helvetica', 10, 'bold'))

    style.configure("TLabel",      background=GRIS_CLARO, foreground=GRIS_TEXTO,
                    font=('Helvetica', 9))
    style.configure("TEntry",      fieldbackground=BLANCO, foreground=GRIS_TEXTO,
                    padding=4)

    style.configure("Primary.TButton",
                    background=AZUL_MEDIO, foreground=BLANCO,
                    font=('Helvetica', 9, 'bold'), padding=[10, 5],
                    relief="flat", borderwidth=0)
    style.map("Primary.TButton",
              background=[("active", AZUL_CLARO), ("pressed", AZUL_OSCURO)])

    style.configure("TButton",
                    background=AZUL_SUAVE, foreground=AZUL_OSCURO,
                    font=('Helvetica', 9), padding=[8, 4],
                    relief="flat", borderwidth=0)
    style.map("TButton",
              background=[("active", "#B8D0EE"), ("pressed", AZUL_SUAVE)])

    style.configure("Treeview",
                    background=BLANCO, foreground=GRIS_TEXTO,
                    rowheight=26, fieldbackground=BLANCO,
                    font=('Helvetica', 9))
    style.configure("Treeview.Heading",
                    background=AZUL_OSCURO, foreground=BLANCO,
                    font=('Helvetica', 9, 'bold'), relief="flat")
    style.map("Treeview",
              background=[("selected", AZUL_CLARO)],
              foreground=[("selected", BLANCO)])
    style.map("Treeview.Heading",
              background=[("active", AZUL_CLARO)])

    style.configure("TCombobox", fieldbackground=BLANCO, padding=4)
    style.configure("TScrollbar",
                    background=AZUL_SUAVE, troughcolor=GRIS_CLARO,
                    arrowcolor=AZUL_MEDIO, borderwidth=0)

    app.configure(bg=AZUL_OSCURO)


# ──────────────────────── WIDGETS HELPERS ────────────────────────────────────
def make_button(parent, text, command, primary=False, **kw):
    style = "Primary.TButton" if primary else "TButton"
    btn = ttk.Button(parent, text=text, command=command, style=style, **kw)
    return btn


def make_treeview(parent, columns, headings, widths, height=12):
    frame = ttk.Frame(parent)
    tree = ttk.Treeview(frame, columns=columns, show='headings', height=height)
    for col, heading, width in zip(columns, headings, widths):
        tree.heading(col, text=heading)
        tree.column(col, width=width, anchor=tk.CENTER if width < 100 else tk.W)
    sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    sb.pack(side=tk.RIGHT, fill=tk.Y)
    frame.pack(fill=tk.BOTH, expand=True)
    return tree


# ──────────────────────── WIDGET BARRA DE CONTACTO VEF ───────────────────────
def make_contact_bar(parent):
    """
    MEJORA 2: Barra de contacto VEF Automatización con diseño visual.
    Se coloca en la parte inferior de la ventana principal.
    """
    bar = tk.Frame(parent, bg=AZUL_OSCURO, pady=4)

    # Icono + Teléfono
    tk.Label(bar, text="📞", bg=AZUL_OSCURO, fg=BLANCO,
             font=('Helvetica', 11)).pack(side=tk.LEFT, padx=(14, 2))
    tk.Label(bar, text=VEF_TELEFONO,
             bg=AZUL_OSCURO, fg="#90E0FF",
             font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT, padx=(0, 18))

    # Separador
    tk.Label(bar, text="│", bg=AZUL_OSCURO, fg="#4A6A9A",
             font=('Helvetica', 12)).pack(side=tk.LEFT, padx=4)

    # Icono + Correo
    tk.Label(bar, text="✉", bg=AZUL_OSCURO, fg=BLANCO,
             font=('Helvetica', 11)).pack(side=tk.LEFT, padx=(10, 2))
    tk.Label(bar, text=VEF_CORREO,
             bg=AZUL_OSCURO, fg="#90E0FF",
             font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT, padx=(0, 18))

    # Separador
    tk.Label(bar, text="│", bg=AZUL_OSCURO, fg="#4A6A9A",
             font=('Helvetica', 12)).pack(side=tk.LEFT, padx=4)

    # Nombre empresa centrado al fondo
    tk.Label(bar, text=f"● {VEF_NOMBRE}",
             bg=AZUL_OSCURO, fg="#AAAACC",
             font=('Helvetica', 9)).pack(side=tk.RIGHT, padx=14)

    return bar


# ──────────────────────── APLICACIÓN PRINCIPAL ───────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Cotizaciones Profesional")
        self.geometry("1280x760")
        self.minsize(1100, 650)

        crear_tablas()
        aplicar_tema(self)

        header = tk.Frame(self, bg=AZUL_OSCURO, height=54)
        header.pack(side=tk.TOP, fill=tk.X)
        tk.Label(header, text="  ● SISTEMA DE COTIZACIONES",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 15, 'bold')).pack(side=tk.LEFT, pady=12)

        tk.Button(header, text="🖼  Seleccionar Logo",
                  bg=AZUL_MEDIO, fg=BLANCO, relief="flat",
                  font=('Helvetica', 9), cursor="hand2",
                  activebackground=AZUL_CLARO, activeforeground=BLANCO,
                  command=self._seleccionar_logo).pack(side=tk.RIGHT, padx=10, pady=8)

        self.lbl_logo = tk.Label(header, text="Sin logo",
                                  bg=AZUL_OSCURO, fg="#90B8E0",
                                  font=('Helvetica', 8))
        self.lbl_logo.pack(side=tk.RIGHT, pady=12, padx=4)
        if LOGO_PATH:
            self.lbl_logo.config(text=f"✔ {os.path.basename(LOGO_PATH)}")

        tk.Label(header, text="VEF Automatización  ",
                 bg=AZUL_OSCURO, fg="#90B8E0",
                 font=('Helvetica', 9)).pack(side=tk.RIGHT, pady=12)

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=0, pady=0)

        self.clientes_page    = ClientesPage(self.notebook, self)
        self.proveedores_page = ProveedoresPage(self.notebook, self)
        self.proyectos_page   = ProyectosPage(self.notebook, self)
        self.cotizaciones_page = CotizacionesPage(self.notebook, self)
        self.ordenes_page     = OrdenesFacturasPage(self.notebook, self)
        self.ordenes_prov_page = OrdenesProveedorPage(self.notebook, self)
        self.consultas_page   = ConsultasPage(self.notebook, self)

        for page, label in [
            (self.clientes_page,      "👤  Clientes"),
            (self.proveedores_page,   "🏭  Proveedores"),
            (self.proyectos_page,     "📁  Proyectos"),
            (self.cotizaciones_page,  "📄  Cotizaciones"),
            (self.ordenes_page,       "🧾  Órdenes y Facturas"),
            (self.ordenes_prov_page,  "📦  OC Proveedores"),
            (self.consultas_page,     "🔍  Consultas"),
        ]:
            self.notebook.add(page, text=label)

        # MEJORA 2: Barra de estado / contacto en la parte inferior
        self.status_bar = tk.Label(
            self, text="  ✔  Sistema listo",
            bg=AZUL_OSCURO, fg="#90E0A0",
            font=('Helvetica', 9), anchor=tk.W, pady=4)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

        # Barra de contacto justo encima de la barra de estado
        contact_bar = make_contact_bar(self)
        contact_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def set_status(self, text, ok=True):
        color = "#90E0A0" if ok else "#E09090"
        icon  = "✔" if ok else "✖"
        self.status_bar.config(text=f"  {icon}  {text}", fg=color)

    def _seleccionar_logo(self):
        global LOGO_PATH
        path = filedialog.askopenfilename(
            title="Seleccionar logo para las cotizaciones",
            filetypes=[
                ("Imágenes", "*.png *.jpg *.jpeg *.gif *.bmp"),
                ("PNG", "*.png"), ("JPEG", "*.jpg *.jpeg"),
            ]
        )
        if path:
            LOGO_PATH = path
            nombre = os.path.basename(path)
            self.lbl_logo.config(text=f"✔ {nombre}")
            self.set_status(f"Logo cargado: {nombre}")


# ──────────────────────── PÁGINA CLIENTES ────────────────────────────────────
class ClientesPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self.selected_id = None
        self.configure(style="TFrame")
        self._build()
        self.refresh_list()

    def _build(self):
        self.configure(padding=12)

        form = ttk.LabelFrame(self, text="Datos del Cliente", padding=14)
        form.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        fields = [("Nombre *", "entry_nombre"), ("Contacto", "entry_contacto"),
                  ("Dirección", "entry_direccion"), ("Teléfono", "entry_telefono"),
                  ("Email", "entry_email")]
        for i, (lbl, attr) in enumerate(fields):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky=tk.W, pady=5)
            e = ttk.Entry(form, width=32)
            e.grid(row=i, column=1, pady=5, padx=(8, 0))
            setattr(self, attr, e)

        btn_row = ttk.Frame(form)
        btn_row.grid(row=len(fields), column=0, columnspan=2, pady=14)
        make_button(btn_row, "💾  Guardar",  self.guardar_cliente,  primary=True).pack(side=tk.LEFT, padx=4)
        make_button(btn_row, "➕  Nuevo",    self.limpiar).pack(side=tk.LEFT, padx=4)
        make_button(btn_row, "🗑  Eliminar", self.eliminar_cliente).pack(side=tk.LEFT, padx=4)

        lst = ttk.LabelFrame(self, text="Clientes Registrados", padding=10)
        lst.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        self.tree = make_treeview(lst,
            columns=('id','nombre','contacto','direccion','telefono','email'),
            headings=('ID','Nombre','Contacto','Dirección','Teléfono','Email'),
            widths=(45, 160, 120, 150, 100, 160))
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute("SELECT id,nombre,contacto,direccion,telefono,email FROM clientes ORDER BY nombre")
        for row in self.db.fetchall():
            self.tree.insert('', tk.END, values=row)
        self.db.close()

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        self.selected_id = v[0]
        for attr, val in zip(
            ['entry_nombre','entry_contacto','entry_direccion','entry_telefono','entry_email'],
            v[1:]):
            w = getattr(self, attr)
            w.delete(0, tk.END)
            w.insert(0, val or '')

    def limpiar(self):
        for a in ['entry_nombre','entry_contacto','entry_direccion','entry_telefono','entry_email']:
            getattr(self, a).delete(0, tk.END)
        self.selected_id = None

    def guardar_cliente(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre:
            messagebox.showerror("Campo requerido", "El nombre del cliente es obligatorio.")
            return
        data = (nombre, self.entry_contacto.get().strip(),
                self.entry_direccion.get().strip(),
                self.entry_telefono.get().strip(),
                self.entry_email.get().strip())
        self.db.connect()
        if self.selected_id:
            self.db.execute(
                'UPDATE clientes SET nombre=?,contacto=?,direccion=?,telefono=?,email=? WHERE id=?',
                data + (self.selected_id,))
        else:
            self.db.execute(
                'INSERT INTO clientes(nombre,contacto,direccion,telefono,email) VALUES(?,?,?,?,?)', data)
        self.db.commit(); self.db.close()
        self.limpiar(); self.refresh_list()
        self.app.set_status("Cliente guardado correctamente")

    def eliminar_cliente(self):
        if not self.selected_id:
            messagebox.showwarning("Sin selección", "Seleccione un cliente de la lista.")
            return
        if messagebox.askyesno("Confirmar eliminación", "¿Eliminar este cliente? Esta acción no puede deshacerse."):
            self.db.connect()
            self.db.execute("DELETE FROM clientes WHERE id=?", (self.selected_id,))
            self.db.commit(); self.db.close()
            self.limpiar(); self.refresh_list()
            self.app.set_status("Cliente eliminado", ok=False)


# ──────────────────────── PÁGINA PROYECTOS ───────────────────────────────────
class ProyectosPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self.selected_id   = None
        self.clientes_list = []
        self._build()
        self.refresh_list()

    def _build(self):
        self.configure(padding=12)
        form = ttk.LabelFrame(self, text="Datos del Proyecto", padding=14)
        form.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(form, text="Nombre *").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.entry_nombre = ttk.Entry(form, width=50)
        self.entry_nombre.grid(row=0, column=1, pady=5, padx=8)

        ttk.Label(form, text="Cliente *").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.combo_cliente = ttk.Combobox(form, state="readonly", width=47)
        self.combo_cliente.grid(row=1, column=1, pady=5, padx=8)
        self._cargar_clientes()

        ttk.Label(form, text="Responsable").grid(row=2, column=0, sticky=tk.W, pady=5)
        self.entry_resp = ttk.Entry(form, width=50)
        self.entry_resp.insert(0, "VEF Automatización")
        self.entry_resp.grid(row=2, column=1, pady=5, padx=8)

        bf = ttk.Frame(form)
        bf.grid(row=3, column=0, columnspan=2, pady=12)
        make_button(bf, "💾  Guardar",      self.guardar,      primary=True).pack(side=tk.LEFT, padx=4)
        make_button(bf, "➕  Nuevo",        self.limpiar).pack(side=tk.LEFT, padx=4)
        make_button(bf, "🔒  Cerrar Proyecto", self.cerrar).pack(side=tk.LEFT, padx=4)
        make_button(bf, "🔄  Recargar Clientes", self._cargar_clientes).pack(side=tk.LEFT, padx=4)

        lst = ttk.LabelFrame(self, text="Proyectos", padding=10)
        lst.pack(fill=tk.BOTH, expand=True)
        self.tree = make_treeview(lst,
            columns=('id','nombre','cliente','resp','fecha','estatus'),
            headings=('ID','Nombre','Cliente','Responsable','Fecha','Estatus'),
            widths=(50,180,160,130,100,90))
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

    def _cargar_clientes(self):
        self.db.connect()
        self.db.execute("SELECT id,nombre FROM clientes ORDER BY nombre")
        self.clientes_list = self.db.fetchall()
        self.db.close()
        self.combo_cliente['values'] = [f"{r[0]} – {r[1]}" for r in self.clientes_list]

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT p.id,p.nombre,c.nombre,p.responsable,p.fecha_creacion,p.estatus
            FROM proyectos p JOIN clientes c ON p.cliente_id=c.id ORDER BY p.id DESC
        ''')
        for row in self.db.fetchall():
            tag = 'cerrado' if row[5] == 'cerrado' else ''
            self.tree.insert('', tk.END, values=row, tags=(tag,))
        self.tree.tag_configure('cerrado', foreground='#999999')
        self.db.close()

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        self.selected_id = v[0]
        self.entry_nombre.delete(0, tk.END); self.entry_nombre.insert(0, v[1])
        for i,(cid,cnm) in enumerate(self.clientes_list):
            if cnm == v[2]: self.combo_cliente.current(i); break
        self.entry_resp.delete(0, tk.END); self.entry_resp.insert(0, v[3] or '')

    def limpiar(self):
        self.entry_nombre.delete(0, tk.END)
        self.combo_cliente.set('')
        self.entry_resp.delete(0, tk.END); self.entry_resp.insert(0, "VEF Automatización")
        self.selected_id = None

    def guardar(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre:
            messagebox.showerror("Campo requerido", "El nombre del proyecto es obligatorio.")
            return
        cs = self.combo_cliente.get()
        if not cs:
            messagebox.showerror("Campo requerido", "Seleccione un cliente.")
            return
        cid = int(cs.split(' – ')[0])
        resp = self.entry_resp.get().strip() or "VEF Automatización"
        self.db.connect()
        if self.selected_id:
            self.db.execute('UPDATE proyectos SET nombre=?,cliente_id=?,responsable=? WHERE id=?',
                            (nombre, cid, resp, self.selected_id))
        else:
            self.db.execute('INSERT INTO proyectos(nombre,cliente_id,responsable) VALUES(?,?,?)',
                            (nombre, cid, resp))
        self.db.commit(); self.db.close()
        self.limpiar(); self.refresh_list()
        self.app.set_status("Proyecto guardado")

    def cerrar(self):
        if not self.selected_id:
            messagebox.showwarning("Sin selección", "Seleccione un proyecto.")
            return
        if messagebox.askyesno("Confirmar", "¿Marcar este proyecto como cerrado?"):
            self.db.connect()
            self.db.execute("UPDATE proyectos SET estatus='cerrado' WHERE id=?", (self.selected_id,))
            self.db.commit(); self.db.close()
            self.limpiar(); self.refresh_list()
            self.app.set_status("Proyecto cerrado", ok=False)


# ──────────────────────── PÁGINA COTIZACIONES ────────────────────────────────
class CotizacionesPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self.selected_cotizacion_id = None
        self._build()
        self.refresh_list()

    def _build(self):
        self.configure(padding=12)

        lst = ttk.LabelFrame(self, text="Cotizaciones", padding=8)
        lst.pack(fill=tk.BOTH, expand=True)
        self.tree = make_treeview(lst,
            columns=('id','numero','proyecto','cliente','fecha','total','moneda','estatus'),
            headings=('ID','Número','Proyecto','Cliente','Fecha','Total','Moneda','Estatus'),
            widths=(45,120,150,150,90,100,65,90), height=13)
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

        bf = ttk.Frame(self)
        bf.pack(fill=tk.X, pady=8)
        btns = [
            ("➕  Nueva",          self.nueva_cotizacion,      True),
            ("✏️  Modificar",       self.modificar_cotizacion,  True),
            ("🔍  Ver Detalle",     self.ver_detalle,           False),
            ("🔄  Cambiar Estatus", self.cambiar_estatus,       False),
            ("📝  Seguimiento",     self.agregar_seguimiento,   False),
            ("📄  Generar PDF",     self.generar_pdf,           True),
            ("✉️  Enviar Correo",   self.enviar_correo,         False),
            ("🗑  Eliminar",        self.eliminar_cotizacion,   False),
        ]
        for txt, cmd, prim in btns:
            make_button(bf, txt, cmd, primary=prim).pack(side=tk.LEFT, padx=4)

        res = ttk.LabelFrame(self, text="Resumen rápido", padding=8)
        res.pack(fill=tk.X)
        self.detalle_text = scrolledtext.ScrolledText(
            res, height=6, state='disabled',
            bg="#EEF4FC", fg=GRIS_TEXTO, font=('Helvetica', 9),
            relief="flat", borderwidth=0)
        self.detalle_text.pack(fill=tk.X)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT c.id, c.numero_cotizacion, p.nombre, cl.nombre,
                   c.fecha_emision, c.total, COALESCE(c.moneda,'USD'), c.estatus
            FROM cotizaciones c
            JOIN proyectos p  ON c.proyecto_id  = p.id
            JOIN clientes  cl ON p.cliente_id   = cl.id
            ORDER BY c.id DESC
        ''')
        palette = {
            'aceptada': '#d4edda', 'rechazada': '#f8d7da',
            'enviada':  '#fff3cd', 'facturada': '#cce5ff',
            'cerrada':  '#e2e3e5', 'borrador':  '#f8f9fa',
        }
        for row in self.db.fetchall():
            tag    = row[7]
            moneda = row[6]
            sym    = "$" if moneda == "USD" else "MX$"
            self.tree.insert('', tk.END, values=(
                row[0], row[1], row[2], row[3], row[4],
                f"{sym}{row[5]:,.2f}" if row[5] else f"{sym}0.00",
                moneda, row[7]
            ), tags=(tag,))
        for tag, bg in palette.items():
            self.tree.tag_configure(tag, background=bg)
        self.db.close()

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        self.selected_cotizacion_id = v[0]
        self._mostrar_resumen(v[0])

    def _mostrar_resumen(self, cid):
        self.db.connect()
        self.db.execute('''
            SELECT c.numero_cotizacion, p.nombre, cl.nombre,
                   c.fecha_emision, c.total, c.estatus, c.alcance_tecnico
            FROM cotizaciones c
            JOIN proyectos p  ON c.proyecto_id = p.id
            JOIN clientes  cl ON p.cliente_id  = cl.id
            WHERE c.id = ?
        ''', (cid,))
        r = self.db.fetchone()
        self.db.close()
        if not r: return
        txt = (f"Número:  {r[0]}    Proyecto: {r[1]}    Cliente: {r[2]}\n"
               f"Fecha:   {r[3]}    Total: ${r[4]:,.2f} USD    Estatus: {r[5].upper()}\n\n"
               f"Alcance técnico:\n{(r[6] or 'No especificado')[:300]}")
        self.detalle_text.config(state='normal')
        self.detalle_text.delete(1.0, tk.END)
        self.detalle_text.insert(1.0, txt)
        self.detalle_text.config(state='disabled')

    def nueva_cotizacion(self):
        NuevaCotizacionDialog(self)

    def ver_detalle(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        DetalleCotizacionDialog(self, self.selected_cotizacion_id)

    def cambiar_estatus(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        CambiarEstatusDialog(self, self.selected_cotizacion_id)

    def agregar_seguimiento(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        SeguimientoDialog(self, self.selected_cotizacion_id)

    def generar_pdf(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        self.db.connect()
        self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?",
                        (self.selected_cotizacion_id,))
        row = self.db.fetchone()
        self.db.close()
        num = row[0].replace('/', '-') if row else f"cot_{self.selected_cotizacion_id}"

        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("Archivo PDF", "*.pdf")],
            initialfile=f"Cotizacion_{num}.pdf",
            title="Guardar cotización como PDF"
        )
        if not filename:
            return
        try:
            generar_pdf_cotizacion(self.selected_cotizacion_id, filename)
            messagebox.showinfo("PDF generado",
                                f"El PDF se guardó correctamente en:\n{filename}")
            self.app.set_status(f"PDF generado: {os.path.basename(filename)}")
        except Exception as e:
            messagebox.showerror("Error al generar PDF", str(e))
            self.app.set_status("Error al generar PDF", ok=False)

    def enviar_correo(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        cid = self.selected_cotizacion_id
        tmp = os.path.join(tempfile.gettempdir(), f"cotizacion_{cid}.pdf")
        try:
            generar_pdf_cotizacion(cid, tmp)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el PDF temporal:\n{e}")
            return

        num = self._get_numero(cid)
        self.db.connect()
        self.db.execute('''
            SELECT cl.email, cl.nombre, cl.contacto
            FROM cotizaciones c
            JOIN proyectos p  ON c.proyecto_id = p.id
            JOIN clientes  cl ON p.cliente_id  = cl.id
            WHERE c.id = ?
        ''', (cid,))
        row = self.db.fetchone()
        self.db.close()
        email_cliente    = row[0] if row else ""
        nombre_cliente   = row[1] if row else ""
        contacto_cliente = row[2] if row else ""
        CorreoDialog(self, cid, tmp, num, email_cliente, nombre_cliente, contacto_cliente)

    def modificar_cotizacion(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización para modificar.")
            return
        EditarCotizacionDialog(self, self.selected_cotizacion_id)

    def eliminar_cotizacion(self):
        if not self.selected_cotizacion_id:
            messagebox.showwarning("Sin selección", "Seleccione una cotización.")
            return
        self.db.connect()
        self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?",
                        (self.selected_cotizacion_id,))
        r = self.db.fetchone()
        self.db.close()
        num = r[0] if r else str(self.selected_cotizacion_id)
        if not messagebox.askyesno("Confirmar eliminación",
                                   f"¿Eliminar la cotización {num}?\n\n"
                                   "También se eliminarán sus partidas y seguimientos.\n"
                                   "Esta acción NO puede deshacerse."):
            return
        self.db.connect()
        self.db.execute("DELETE FROM items_cotizacion  WHERE cotizacion_id=?",
                        (self.selected_cotizacion_id,))
        self.db.execute("DELETE FROM seguimientos      WHERE cotizacion_id=?",
                        (self.selected_cotizacion_id,))
        self.db.execute("DELETE FROM cotizaciones      WHERE id=?",
                        (self.selected_cotizacion_id,))
        self.db.commit(); self.db.close()
        self.selected_cotizacion_id = None
        self.refresh_list()
        self.app.set_status(f"Cotización {num} eliminada", ok=False)

    def _get_numero(self, cid):
        self.db.connect()
        self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?", (cid,))
        r = self.db.fetchone()
        self.db.close()
        return r[0] if r else str(cid)


# ──────────────────────── DIÁLOGO CORREO (ZOHO MAIL) ────────────────────────
class CorreoDialog(tk.Toplevel):
    def __init__(self, parent, cid, pdf_path, numero,
                 email_cliente="", nombre_cliente="", contacto_cliente=""):
        super().__init__(parent)
        self.pdf_path = pdf_path
        self.title("Enviar Cotización — Zoho Mail")
        self.geometry("560x600")
        self.configure(bg=GRIS_CLARO)
        self.resizable(True, True)
        self.minsize(520, 560)
        self._build(numero, email_cliente, nombre_cliente, contacto_cliente)

    def _build(self, numero, email_cliente, nombre_cliente, contacto_cliente):
        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(side=tk.TOP, fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text="  ✉  Enviar por Zoho Mail",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 11, 'bold')).pack(side=tk.LEFT, pady=10)

        outer = tk.Frame(self, bg=GRIS_CLARO)
        outer.pack(fill=tk.BOTH, expand=True)

        canvas_scroll = tk.Canvas(outer, bg=GRIS_CLARO, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas_scroll.yview)
        canvas_scroll.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas_scroll.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        frame = ttk.Frame(canvas_scroll, padding=16)
        frame_id = canvas_scroll.create_window((0, 0), window=frame, anchor="nw")
        frame.bind("<Configure>",
                   lambda e: canvas_scroll.configure(
                       scrollregion=canvas_scroll.bbox("all")))
        canvas_scroll.bind("<Configure>",
                           lambda e: canvas_scroll.itemconfig(
                               frame_id, width=e.width))

        def _on_wheel(event):
            canvas_scroll.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas_scroll.bind_all("<MouseWheel>", _on_wheel)

        row = 0

        if nombre_cliente:
            info_txt = f"Cliente: {nombre_cliente}"
            if contacto_cliente:
                info_txt += f"  |  Contacto: {contacto_cliente}"
            ttk.Label(frame, text=info_txt,
                      foreground=AZUL_MEDIO,
                      font=('Helvetica', 9, 'italic')).grid(
                row=row, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))
        row += 1

        ttk.Label(frame, text="─── Cuenta Zoho Mail (remitente) ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')).grid(
            row=row, column=0, columnspan=2, sticky=tk.W, pady=(4, 6))
        row += 1

        REMITENTE_FIJO = "soporte.ventas@vef-automatizacion.com"
        PASSWORD_FIJO  = "Brabata2323!"

        for lbl, attr, default, es_pass in [
            ("Correo remitente:", "entry_from", REMITENTE_FIJO, False),
            ("Contraseña:",       "entry_pass", PASSWORD_FIJO,  True),
        ]:
            ttk.Label(frame, text=lbl).grid(row=row, column=0, sticky=tk.W, pady=5)
            show = '*' if es_pass else ''
            e = ttk.Entry(frame, width=40, show=show)
            e.insert(0, default)
            e.config(state='readonly')
            e.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
            setattr(self, attr, e)
            row += 1

        ttk.Label(frame, text="✔ Cuenta configurada: VEF Automatización",
                  foreground=VERDE_OK,
                  font=('Helvetica', 8)).grid(
            row=row, column=1, sticky=tk.W, padx=8)
        row += 1

        ttk.Label(frame, text="Servidor SMTP:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.combo_smtp = ttk.Combobox(frame, state="readonly", width=37, values=[
            "smtp.zoho.com  (puerto 587 – TLS)",
            "smtp.zoho.com  (puerto 465 – SSL)",
            "smtp.zoho.eu   (puerto 587 – TLS)",
            "smtp.zoho.eu   (puerto 465 – SSL)",
        ])
        self.combo_smtp.current(0)
        self.combo_smtp.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
        row += 1

        ttk.Label(frame, text="─── Destinatario ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')).grid(
            row=row, column=0, columnspan=2, sticky=tk.W, pady=(10, 6))
        row += 1

        ttk.Label(frame, text="Para *:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_to = ttk.Entry(frame, width=40)
        self.entry_to.insert(0, email_cliente or "")
        self.entry_to.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
        row += 1

        if email_cliente:
            ttk.Label(frame, text="✔ Email obtenido del registro del cliente",
                      foreground=VERDE_OK,
                      font=('Helvetica', 8)).grid(
                row=row, column=1, sticky=tk.W, padx=8)
        else:
            ttk.Label(frame, text="⚠ Este cliente no tiene email registrado",
                      foreground=NARANJA_WARN,
                      font=('Helvetica', 8)).grid(
                row=row, column=1, sticky=tk.W, padx=8)
        row += 1

        ttk.Label(frame, text="CC (opcional):").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_cc = ttk.Entry(frame, width=40)
        self.entry_cc.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
        row += 1

        ttk.Label(frame, text="Asunto *:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_asunto = ttk.Entry(frame, width=40)
        self.entry_asunto.insert(0, f"Cotización {numero}")
        self.entry_asunto.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
        row += 1

        ttk.Label(frame, text="Mensaje:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_msg = scrolledtext.ScrolledText(
            frame, height=6, width=38, font=('Helvetica', 9))
        contacto_str = contacto_cliente or "estimado/a cliente"
        self.text_msg.insert('1.0',
            f"Estimado/a {contacto_str},\n\n"
            f"Adjunto a este correo encontrará la cotización {numero} elaborada "
            f"especialmente para su proyecto.\n\n"
            f"Quedamos a sus órdenes para cualquier consulta o aclaración.\n\n"
            f"Atentamente,\n{VEF_NOMBRE}\n"
            f"Tel: {VEF_TELEFONO}\n"
            f"Correo: {VEF_CORREO}")
        self.text_msg.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
        row += 1

        ttk.Separator(frame, orient='horizontal').grid(
            row=row, column=0, columnspan=2, sticky=tk.EW, pady=10)
        row += 1

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=row, column=0, columnspan=2, pady=(4, 16))

        tk.Button(
            btn_frame,
            text="  ✉   ENVIAR COTIZACIÓN   ",
            command=self._enviar,
            bg=AZUL_MEDIO, fg=BLANCO,
            font=('Helvetica', 11, 'bold'),
            relief="flat", cursor="hand2",
            activebackground=AZUL_CLARO,
            activeforeground=BLANCO,
            padx=18, pady=10
        ).pack(side=tk.LEFT, padx=8)

        tk.Button(
            btn_frame,
            text="✖  Cancelar",
            command=self.destroy,
            bg=GRIS_CLARO, fg=GRIS_TEXTO,
            font=('Helvetica', 9),
            relief="flat", cursor="hand2",
            activebackground="#E0E0E0",
            padx=10, pady=10
        ).pack(side=tk.LEFT, padx=4)

    def _enviar(self):
        self.entry_from.config(state='normal')
        self.entry_pass.config(state='normal')
        remitente = self.entry_from.get().strip()
        password  = self.entry_pass.get().strip()
        self.entry_from.config(state='readonly')
        self.entry_pass.config(state='readonly')
        dest      = self.entry_to.get().strip()
        cc        = self.entry_cc.get().strip()
        asunto    = self.entry_asunto.get().strip()
        mensaje   = self.text_msg.get('1.0', tk.END).strip()
        smtp_sel  = self.combo_smtp.get()

        if not all([remitente, password, dest, asunto]):
            messagebox.showerror("Campos incompletos",
                                 "Correo remitente, contraseña, destinatario y asunto son obligatorios.")
            return

        if "465" in smtp_sel:
            smtp_host = smtp_sel.split()[0]
            smtp_port = 465
            use_ssl   = True
        else:
            smtp_host = smtp_sel.split()[0]
            smtp_port = 587
            use_ssl   = False

        try:
            msg = MIMEMultipart()
            msg['From']    = remitente
            msg['To']      = dest
            msg['Subject'] = asunto
            if cc:
                msg['Cc'] = cc
            msg.attach(MIMEText(mensaje, 'plain', 'utf-8'))

            with open(self.pdf_path, "rb") as f:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition',
                                f'attachment; filename="{os.path.basename(self.pdf_path)}"')
                msg.attach(part)

            recipients = [dest] + ([cc] if cc else [])

            if use_ssl:
                import ssl
                context = ssl.create_default_context()
                with smtplib.SMTP_SSL(smtp_host, smtp_port, context=context) as server:
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())
            else:
                with smtplib.SMTP(smtp_host, smtp_port) as server:
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())

            messagebox.showinfo("✔ Correo enviado",
                                f"Correo enviado correctamente a:\n{dest}"
                                + (f"\nCC: {cc}" if cc else ""))
            self.destroy()
        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error de autenticación",
                                 "Usuario o contraseña incorrectos.\n\n"
                                 "Consejo Zoho: activa la verificación en 2 pasos y genera\n"
                                 "una 'Contraseña de aplicación' en Seguridad de tu cuenta.")
        except smtplib.SMTPException as e:
            messagebox.showerror("Error SMTP", str(e))
        except Exception as e:
            messagebox.showerror("Error inesperado", str(e))


# ──────────────────────── DIÁLOGOS COTIZACIÓN ────────────────────────────────
class NuevaCotizacionDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Nueva Cotización")
        self.geometry("860x720")
        self.configure(bg=GRIS_CLARO)
        self.db    = Database()
        self.items = []
        self.proyectos = self._load_proyectos()
        self._build()

    def _load_proyectos(self):
        self.db.connect()
        self.db.execute('''
            SELECT p.id, p.nombre, c.nombre FROM proyectos p
            JOIN clientes c ON p.cliente_id=c.id WHERE p.estatus='activo' ORDER BY p.nombre
        ''')
        r = self.db.fetchall(); self.db.close(); return r

    def _build(self):
        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="  Nueva Cotización", bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 12, 'bold')).pack(side=tk.LEFT, pady=10)

        canvas = tk.Canvas(self, bg=GRIS_CLARO, highlightthickness=0)
        sb     = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.scroll_frame = ttk.Frame(canvas)
        self.scroll_frame.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=self.scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        f = self.scroll_frame
        pad = dict(pady=5, padx=8)

        ttk.Label(f, text="Proyecto *").grid(row=0, column=0, sticky=tk.W, **pad)
        self.combo_proyecto = ttk.Combobox(f, state="readonly", width=55)
        self.combo_proyecto['values'] = [f"{p[0]} – {p[1]}  (Cliente: {p[2]})" for p in self.proyectos]
        self.combo_proyecto.grid(row=0, column=1, **pad)

        ttk.Label(f, text="Moneda *").grid(row=1, column=0, sticky=tk.W, **pad)
        moneda_frame = ttk.Frame(f)
        moneda_frame.grid(row=1, column=1, sticky=tk.W, **pad)
        self.moneda_var = tk.StringVar(value="USD")
        tk.Radiobutton(moneda_frame, text="USD  (Dólares)",   variable=self.moneda_var,
                       value="USD",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'),
                       activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT, padx=(0,20))
        tk.Radiobutton(moneda_frame, text="MXN  (Pesos MXN)", variable=self.moneda_var,
                       value="MXN",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'),
                       activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT)

        DEFAULTS = {
            "text_comentarios": (
                "• La propuesta se basa en la información proporcionada por el cliente.\n"
                "• Cualquier modificación solicitada deberá notificarse por escrito y podrá "
                "implicar ajustes en costo y tiempo.\n"
                "• El servicio debe prestarse en instalaciones seguras y con personal capacitado."
            ),
            "text_postventa": (
                "Servicios adicionales como mantenimiento, modernización, reubicación, "
                "repuestos o reparaciones pueden solicitarse bajo contrato independiente."
            ),
            "text_entrega": (
                "• Entrega: [Plazo estimado] días hábiles tras recibir pedido confirmado "
                "y detalles técnicos.\n"
                "• Pago:\n"
                "   • 50% anticipo tras confirmación de pedido.\n"
                "   • 50% contra entrega.\n"
                "   • Plazo máximo: 30 días después de facturación."
            ),
            "text_garantia": (
                "• Periodo de garantía: 12 meses a partir de la instalación o inicio de producción.\n"
                "• Incluye reparación o reemplazo en caso de defectos atribuibles al servicio.\n"
                "• Responsabilidad máxima: hasta el valor del contrato.\n"
                "• No se cubren daños indirectos (pérdida de producción, beneficios, etc.).\n"
                "• Se excluye responsabilidad por uso indebido, mantenimiento deficiente "
                "o modificaciones no autorizadas."
            ),
            "text_validez": (
                "La presente cotización es válida por 1 mes a partir de la fecha de emisión."
            ),
            "text_fuerza": (
                "Cualquiera de las partes podrá suspender obligaciones contractuales en caso "
                "de circunstancias fuera de su control (conflictos, pandemias, desastres "
                "naturales, etc.). Si la suspensión excede 6 meses, cualquiera de las partes "
                "podrá rescindir el contrato."
            ),
            "text_ley": (
                "Se aplicarán las leyes de los Estados Unidos Mexicanos. El tribunal competente "
                "será el de la sede del proveedor, salvo acuerdo distinto."
            ),
        }

        all_fields = [
            ("Alcance Técnico *",        "text_alcance",     5),
            ("Notas Importantes",        "text_notas",       3),
            ("Comentarios Generales",    "text_comentarios", 4),
            ("Servicio Postventa",       "text_postventa",   3),
            ("Condic. Entrega y Pago",   "text_entrega",     4),
            ("Garantía",                 "text_garantia",    5),
            ("Validez",                  "text_validez",     2),
            ("Fuerza Mayor",             "text_fuerza",      3),
            ("Ley Aplicable",            "text_ley",         2),
        ]
        for i, (lbl, attr, h) in enumerate(all_fields, 2):
            ttk.Label(f, text=lbl).grid(row=i, column=0, sticky=tk.NW, **pad)
            w = scrolledtext.ScrolledText(f, width=65, height=h, font=('Helvetica', 9))
            if attr in DEFAULTS:
                w.insert('1.0', DEFAULTS[attr])
            w.grid(row=i, column=1, **pad)
            setattr(self, attr, w)

        base_row = len(all_fields) + 2

        items_lf = ttk.LabelFrame(f, text="Partidas / Items de la Cotización", padding=8)
        items_lf.grid(row=base_row, column=0, columnspan=2, sticky=tk.EW, **pad)
        self.tree_items = make_treeview(items_lf,
            columns=('desc','cant','pu','total'),
            headings=('Descripción','Cantidad','P. Unitario','Total'),
            widths=(340, 70, 120, 120), height=5)

        ibf = ttk.Frame(f)
        ibf.grid(row=base_row+1, column=0, columnspan=2, pady=4)
        make_button(ibf, "➕ Agregar Partida",  self.agregar_item,  primary=True).pack(side=tk.LEFT, padx=4)
        make_button(ibf, "🗑 Eliminar Partida", self.eliminar_item).pack(side=tk.LEFT, padx=4)

        self.lbl_total = ttk.Label(f, text="Total:  $0.00 USD",
                                    font=('Helvetica', 13, 'bold'),
                                    foreground=AZUL_OSCURO)
        self.lbl_total.grid(row=base_row+2, column=0, columnspan=2, pady=10)

        bf = ttk.Frame(f)
        bf.grid(row=base_row+3, column=0, columnspan=2, pady=12)
        make_button(bf, "💾  Guardar Cotización", self.guardar, primary=True).pack(side=tk.LEFT, padx=6)
        make_button(bf, "✖  Cancelar",            self.destroy).pack(side=tk.LEFT, padx=6)

    def agregar_item(self):
        ItemDialog(self)

    def eliminar_item(self):
        sel = self.tree_items.selection()
        if not sel: return
        v = self.tree_items.item(sel[0])['values']
        for it in self.items:
            if (str(it[0]) == str(v[0]) and str(it[1]) == str(v[1])):
                self.items.remove(it); break
        self.tree_items.delete(sel[0])
        self._recalc()

    def adicionar_item(self, desc, cant, pu, total):
        moneda = self.moneda_var.get()
        sym = "$" if moneda == "USD" else "MX$"
        self.items.append((desc, cant, pu, total))
        self.tree_items.insert('', tk.END,
            values=(desc, cant, f"{sym}{pu:,.2f}", f"{sym}{total:,.2f}"))
        self._recalc()

    def _recalc(self):
        total  = sum(i[3] for i in self.items)
        moneda = self.moneda_var.get()
        sym    = "$" if moneda == "USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")
        for row_id in self.tree_items.get_children():
            v = self.tree_items.item(row_id)['values']
            try:
                pu_val  = float(str(v[2]).replace('MX$','').replace('$','').replace(',',''))
                tot_val = float(str(v[3]).replace('MX$','').replace('$','').replace(',',''))
                self.tree_items.item(row_id, values=(
                    v[0], v[1], f"{sym}{pu_val:,.2f}", f"{sym}{tot_val:,.2f}"))
            except Exception:
                pass

    def guardar(self):
        ps = self.combo_proyecto.get()
        if not ps:
            messagebox.showerror("Campo requerido", "Seleccione un proyecto."); return
        pid = int(ps.split(' – ')[0])
        alcance = self.text_alcance.get('1.0', tk.END).strip()
        if not alcance:
            messagebox.showerror("Campo requerido", "El alcance técnico es obligatorio."); return

        moneda    = self.moneda_var.get()
        hoy       = datetime.date.today()
        fecha_str = hoy.strftime("%Y%m%d")
        self.db.connect()
        self.db.execute("SELECT COUNT(*) FROM cotizaciones WHERE numero_cotizacion LIKE ?",
                        (f"%{fecha_str}%",))
        count  = self.db.fetchone()[0] + 1
        numero  = f"COT-{fecha_str}-{count:03d}"
        validez = (hoy + datetime.timedelta(days=30)).isoformat()

        def txt(attr):
            return getattr(self, attr).get('1.0', tk.END).strip()

        self.db.execute('''
            INSERT INTO cotizaciones (
                proyecto_id, numero_cotizacion, validez_hasta,
                alcance_tecnico, notas_importantes, comentarios_generales,
                servicio_postventa, condiciones_entrega, condiciones_pago,
                garantia, responsabilidad, validez, fuerza_mayor, ley_aplicable,
                total, moneda, estatus
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        ''', (
            pid, numero, validez,
            alcance,
            txt('text_notas'),
            txt('text_comentarios'),
            txt('text_postventa'),
            txt('text_entrega'),
            "",
            txt('text_garantia'),
            "",
            txt('text_validez'),
            txt('text_fuerza'),
            txt('text_ley'),
            sum(i[3] for i in self.items), moneda, 'borrador'
        ))
        cid = self.db.lastrowid()
        for it in self.items:
            self.db.execute('''
                INSERT INTO items_cotizacion
                    (cotizacion_id, descripcion, cantidad, precio_unitario, total)
                VALUES (?,?,?,?,?)
            ''', (cid, it[0], it[1], it[2], it[3]))
        self.db.commit(); self.db.close()
        messagebox.showinfo("Cotización creada",
                            f"Cotización {numero} guardada en {moneda} (ID {cid}).")
        self.parent.refresh_list()
        self.destroy()


class ItemDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Agregar Partida")
        self.geometry("520x220")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=AZUL_MEDIO, height=36)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="  Agregar Partida / Item", bg=AZUL_MEDIO, fg=BLANCO,
                 font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT, pady=8)

        f = ttk.Frame(self, padding=14)
        f.pack(fill=tk.BOTH, expand=True)

        ttk.Label(f, text="Descripción *").grid(row=0, column=0, sticky=tk.W, pady=6)
        self.entry_desc = ttk.Entry(f, width=48)
        self.entry_desc.grid(row=0, column=1, pady=6, padx=8)

        ttk.Label(f, text="Cantidad *").grid(row=1, column=0, sticky=tk.W, pady=6)
        self.entry_cant = ttk.Entry(f, width=20)
        self.entry_cant.grid(row=1, column=1, sticky=tk.W, pady=6, padx=8)

        ttk.Label(f, text="Precio Unitario *").grid(row=2, column=0, sticky=tk.W, pady=6)
        self.entry_pu = ttk.Entry(f, width=20)
        self.entry_pu.grid(row=2, column=1, sticky=tk.W, pady=6, padx=8)

        bf = ttk.Frame(f)
        bf.grid(row=3, column=0, columnspan=2, pady=12)
        make_button(bf, "✔  Aceptar",  self._aceptar, primary=True).pack(side=tk.LEFT, padx=6)
        make_button(bf, "✖  Cancelar", self.destroy).pack(side=tk.LEFT, padx=6)

    def _aceptar(self):
        desc = self.entry_desc.get().strip()
        if not desc:
            messagebox.showerror("Requerido", "La descripción es obligatoria."); return
        try:
            cant = int(self.entry_cant.get().strip())
            pu   = float(self.entry_pu.get().strip())
            if cant <= 0 or pu <= 0: raise ValueError
        except ValueError:
            messagebox.showerror("Valor inválido", "Cantidad y precio deben ser números positivos."); return
        self.parent.adicionar_item(desc, cant, pu, cant * pu)
        self.destroy()


class DetalleCotizacionDialog(tk.Toplevel):
    def __init__(self, parent, cid):
        super().__init__(parent)
        self.title("Detalle de Cotización")
        self.geometry("860x620")
        self.configure(bg=GRIS_CLARO)
        db = Database()
        db.connect()
        db.execute('''
            SELECT c.*, p.nombre, cl.nombre, cl.contacto, cl.direccion
            FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id
            JOIN clientes cl ON p.cliente_id=cl.id WHERE c.id=?
        ''', (cid,))
        row = db.fetchone()
        if not row: self.destroy(); return

        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text=f"  Cotización: {row[2]}", bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 12, 'bold')).pack(side=tk.LEFT, pady=10)

        txt = scrolledtext.ScrolledText(self, wrap=tk.WORD, font=('Courier', 9),
                                         bg="#EEF4FC", relief="flat")
        txt.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)

        content = f"""
{'─'*80}
  COTIZACIÓN No. {row[2]}
  Fecha: {row[3]}   ·   Válida hasta: {row[4] or 'N/A'}
  Proyecto: {row[19]}   ·   Cliente: {row[20]}
  Contacto: {row[21]}   ·   Dirección: {row[22]}
{'─'*80}

ALCANCE TÉCNICO:
{row[5] or '—'}

NOTAS IMPORTANTES:
{row[6] or '—'}

COMENTARIOS GENERALES:
{row[7] or '—'}

SERVICIO POSTVENTA:
{row[8] or '—'}

CONDICIONES DE ENTREGA : {row[9] or '—'}
CONDICIONES DE PAGO    : {row[10] or '—'}
GARANTÍA               : {row[11] or '—'}
RESPONSABILIDAD        : {row[12] or '—'}

TOTAL   : ${row[17]:,.2f} USD
ESTATUS : {row[18].upper()}
{'─'*80}
"""
        db.execute("SELECT descripcion,cantidad,precio_unitario,total FROM items_cotizacion WHERE cotizacion_id=?", (cid,))
        items = db.fetchall()
        db.close()

        if items:
            content += f"\n{'Descripción':<44} {'Cant':>5}  {'P.Unit':>12}  {'Total':>12}\n"
            content += "─"*80 + "\n"
            for it in items:
                content += f"{str(it[0])[:43]:<44} {it[1]:>5}  ${it[2]:>11,.2f}  ${it[3]:>11,.2f}\n"

        txt.insert(tk.END, content)
        txt.config(state='disabled')


class CambiarEstatusDialog(tk.Toplevel):
    def __init__(self, parent, cid):
        super().__init__(parent)
        self.parent = parent; self.cid = cid
        self.title("Cambiar Estatus")
        self.geometry("320x180")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)

        ttk.Label(self, text="Seleccione el nuevo estatus:",
                  font=('Helvetica', 10)).pack(pady=(20, 8))
        self.combo = ttk.Combobox(self, state='readonly', width=30,
            values=['borrador','enviada','aceptada','rechazada','facturada','cerrada'])
        self.combo.pack(pady=6)
        make_button(self, "✔  Actualizar", self._actualizar, primary=True).pack(pady=14)

    def _actualizar(self):
        val = self.combo.get()
        if not val: return
        db = Database(); db.connect()
        db.execute("UPDATE cotizaciones SET estatus=? WHERE id=?", (val, self.cid))
        db.commit(); db.close()
        messagebox.showinfo("Actualizado", f"Estatus cambiado a '{val}'.")
        self.parent.refresh_list(); self.destroy()


class SeguimientoDialog(tk.Toplevel):
    def __init__(self, parent, cid):
        super().__init__(parent)
        self.cid = cid
        self.title("Registro de Seguimiento")
        self.geometry("440x320")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)

        ttk.Label(self, text="Tipo de contacto:").pack(pady=(18,4))
        self.combo = ttk.Combobox(self, state='readonly', width=30,
                                   values=['llamada','correo','reunión','whatsapp'])
        self.combo.pack(pady=4)

        ttk.Label(self, text="Notas:").pack(pady=(10,4))
        self.text_notas = scrolledtext.ScrolledText(self, height=5, font=('Helvetica', 9))
        self.text_notas.pack(padx=14, fill=tk.X)

        ttk.Label(self, text="Próxima acción:").pack(pady=(10,4))
        self.entry_prox = ttk.Entry(self, width=44)
        self.entry_prox.pack(pady=4)

        make_button(self, "💾  Guardar", self._guardar, primary=True).pack(pady=14)

    def _guardar(self):
        tipo = self.combo.get()
        if not tipo: messagebox.showerror("Requerido", "Seleccione el tipo."); return
        db = Database(); db.connect()
        db.execute("INSERT INTO seguimientos(cotizacion_id,tipo,notas,proxima_accion) VALUES(?,?,?,?)",
                   (self.cid, tipo, self.text_notas.get('1.0',tk.END).strip(),
                    self.entry_prox.get().strip()))
        db.commit(); db.close()
        messagebox.showinfo("Guardado", "Seguimiento registrado correctamente.")
        self.destroy()


# ──────────────────────── PÁGINA ÓRDENES Y FACTURAS ──────────────────────────
class OrdenesFacturasPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self._build()
        self.refresh_oc()
        self.refresh_facturas()

    def _build(self):
        self.configure(padding=10)
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True)

        self.oc_frame = ttk.Frame(nb, padding=8)
        nb.add(self.oc_frame, text="📦  Órdenes de Compra")
        self.fact_frame = ttk.Frame(nb, padding=8)
        nb.add(self.fact_frame, text="🧾  Facturas")

        self.tree_oc = make_treeview(self.oc_frame,
            ('id','num_oc','cotizacion','fecha','archivo'),
            ('ID','Número OC','Cotización','Fecha','Archivo'),
            (55,130,190,100,180))
        bf = ttk.Frame(self.oc_frame); bf.pack(fill=tk.X, pady=6)
        make_button(bf, "➕  Registrar OC",    self.registrar_oc,    primary=True).pack(side=tk.LEFT, padx=4)
        make_button(bf, "📎  Adjuntar Archivo", self.adjuntar_oc).pack(side=tk.LEFT, padx=4)
        make_button(bf, "📂  Abrir Archivo",    self.abrir_oc).pack(side=tk.LEFT, padx=4)

        self.tree_fact = make_treeview(self.fact_frame,
            ('id','num_fact','cotizacion','monto','estatus','archivo'),
            ('ID','Número Factura','Cotización','Monto','Estatus Pago','Archivo'),
            (50,130,170,110,90,180))
        bf2 = ttk.Frame(self.fact_frame); bf2.pack(fill=tk.X, pady=6)
        make_button(bf2, "➕  Registrar Factura",  self.registrar_factura, primary=True).pack(side=tk.LEFT, padx=4)
        make_button(bf2, "💳  Registrar Pago",     self.registrar_pago).pack(side=tk.LEFT, padx=4)
        make_button(bf2, "📎  Adjuntar Archivo",   self.adjuntar_factura).pack(side=tk.LEFT, padx=4)
        make_button(bf2, "📂  Abrir Archivo",      self.abrir_factura).pack(side=tk.LEFT, padx=4)

    def refresh_oc(self):
        for r in self.tree_oc.get_children(): self.tree_oc.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT oc.id, oc.numero_oc, c.numero_cotizacion, oc.fecha,
                   COALESCE(oc.archivo,'')
            FROM ordenes_compra oc JOIN cotizaciones c ON oc.cotizacion_id=c.id
            ORDER BY oc.id DESC
        ''')
        for row in self.db.fetchall():
            arch = os.path.basename(row[4]) if row[4] else "—"
            self.tree_oc.insert('', tk.END, values=(row[0],row[1],row[2],row[3],arch))
        self.db.close()

    def refresh_facturas(self):
        for r in self.tree_fact.get_children(): self.tree_fact.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT f.id, f.numero_factura, c.numero_cotizacion,
                   f.monto, f.estatus_pago, COALESCE(f.archivo,''),
                   COALESCE(c.moneda,'USD')
            FROM facturas f JOIN cotizaciones c ON f.cotizacion_id=c.id
            ORDER BY f.id DESC
        ''')
        for row in self.db.fetchall():
            tag  = 'pagada' if row[4] == 'pagada' else 'pendiente'
            mon  = row[6]
            sym  = "$" if mon == "USD" else "MX$"
            arch = os.path.basename(row[5]) if row[5] else "—"
            self.tree_fact.insert('', tk.END,
                values=(row[0], row[1], row[2],
                        f"{sym}{row[3]:,.2f}" if row[3] else f"{sym}0.00",
                        row[4], arch),
                tags=(tag,))
        self.tree_fact.tag_configure('pagada',   background='#d4edda')
        self.tree_fact.tag_configure('pendiente',background='#fff3cd')
        self.db.close()

    def _simple_dialog(self, title, fields, callback):
        dlg = tk.Toplevel(self)
        dlg.title(title); dlg.configure(bg=GRIS_CLARO)
        dlg.geometry("420x" + str(100 + len(fields)*55))
        dlg.resizable(False, False)
        entries = {}
        for i, (lbl, key, default) in enumerate(fields):
            ttk.Label(dlg, text=lbl).pack(pady=(10 if i==0 else 4, 2))
            e = ttk.Entry(dlg, width=44); e.insert(0, default); e.pack()
            entries[key] = e
        make_button(dlg, "💾  Guardar",
                    lambda: callback(entries, dlg), primary=True).pack(pady=14)

    def _get_selected_oc_id(self):
        sel = self.tree_oc.selection()
        if not sel: return None
        return self.tree_oc.item(sel[0])['values'][0]

    def _get_selected_fact_id(self):
        sel = self.tree_fact.selection()
        if not sel: return None
        return self.tree_fact.item(sel[0])['values'][0]

    def adjuntar_oc(self):
        oid = self._get_selected_oc_id()
        if not oid:
            messagebox.showwarning("Sin selección", "Seleccione una OC primero."); return
        path = filedialog.askopenfilename(
            title="Adjuntar archivo a la OC",
            filetypes=[("Todos", "*.*"), ("PDF","*.pdf"),
                       ("Excel","*.xlsx *.xls"), ("Imagen","*.png *.jpg")])
        if not path: return
        db = Database(); db.connect()
        db.execute("UPDATE ordenes_compra SET archivo=? WHERE id=?", (path, oid))
        db.commit(); db.close()
        self.refresh_oc()
        self.app.set_status(f"Archivo adjunto: {os.path.basename(path)}")

    def abrir_oc(self):
        oid = self._get_selected_oc_id()
        if not oid:
            messagebox.showwarning("Sin selección", "Seleccione una OC."); return
        db = Database(); db.connect()
        db.execute("SELECT archivo FROM ordenes_compra WHERE id=?", (oid,))
        r = db.fetchone(); db.close()
        if not r or not r[0]:
            messagebox.showinfo("Sin archivo", "Esta OC no tiene archivo adjunto."); return
        if not os.path.isfile(r[0]):
            messagebox.showerror("No encontrado", f"Archivo no encontrado:\n{r[0]}"); return
        os.startfile(r[0]) if os.name == 'nt' else os.system(f'xdg-open "{r[0]}"')

    def adjuntar_factura(self):
        fid = self._get_selected_fact_id()
        if not fid:
            messagebox.showwarning("Sin selección", "Seleccione una factura primero."); return
        path = filedialog.askopenfilename(
            title="Adjuntar archivo a la Factura",
            filetypes=[("Todos", "*.*"), ("PDF","*.pdf"),
                       ("Excel","*.xlsx *.xls"), ("XML","*.xml")])
        if not path: return
        db = Database(); db.connect()
        db.execute("UPDATE facturas SET archivo=? WHERE id=?", (path, fid))
        db.commit(); db.close()
        self.refresh_facturas()
        self.app.set_status(f"Archivo adjunto: {os.path.basename(path)}")

    def abrir_factura(self):
        fid = self._get_selected_fact_id()
        if not fid:
            messagebox.showwarning("Sin selección", "Seleccione una factura."); return
        db = Database(); db.connect()
        db.execute("SELECT archivo FROM facturas WHERE id=?", (fid,))
        r = db.fetchone(); db.close()
        if not r or not r[0]:
            messagebox.showinfo("Sin archivo", "Esta factura no tiene archivo adjunto."); return
        if not os.path.isfile(r[0]):
            messagebox.showerror("No encontrado", f"Archivo no encontrado:\n{r[0]}"); return
        os.startfile(r[0]) if os.name == 'nt' else os.system(f'xdg-open "{r[0]}"')

    def registrar_oc(self):
        def save(entries, dlg):
            cot_id_s = entries['cot_id'].get().strip()
            num_oc   = entries['num_oc'].get().strip()
            if not cot_id_s or not num_oc:
                messagebox.showerror("Requerido", "Complete todos los campos."); return
            try: cot_id = int(cot_id_s)
            except: messagebox.showerror("Error", "ID debe ser número."); return
            db = Database(); db.connect()
            db.execute("SELECT id FROM cotizaciones WHERE id=?", (cot_id,))
            if not db.fetchone():
                messagebox.showerror("No encontrada", "Cotización no encontrada."); db.close(); return
            try:
                db.execute("INSERT INTO ordenes_compra(cotizacion_id,numero_oc) VALUES(?,?)", (cot_id, num_oc))
                db.commit()
            except sqlite3.IntegrityError:
                messagebox.showerror("Duplicado", "Ya existe una OC para esta cotización.")
                db.close(); return
            db.close()
            messagebox.showinfo("Guardado", "Orden de compra registrada.")
            self.refresh_oc(); dlg.destroy()

        self._simple_dialog("Registrar OC",
            [("ID de Cotización:", "cot_id", ""), ("Número de OC:", "num_oc", "")], save)

    def registrar_factura(self):
        def save(entries, dlg):
            cot_id_s = entries['cot_id'].get().strip()
            num_fact = entries['num_fact'].get().strip()
            if not cot_id_s or not num_fact:
                messagebox.showerror("Requerido", "Complete los campos obligatorios."); return
            try: cot_id = int(cot_id_s)
            except: messagebox.showerror("Error", "ID debe ser número."); return
            monto_s = entries['monto'].get().strip()
            db = Database(); db.connect()
            if monto_s:
                try: monto = float(monto_s)
                except: messagebox.showerror("Error", "Monto inválido."); db.close(); return
            else:
                db.execute("SELECT total FROM cotizaciones WHERE id=?", (cot_id,))
                r = db.fetchone()
                if not r: messagebox.showerror("No encontrada","Cotización no existe."); db.close(); return
                monto = r[0]
            db.execute("INSERT INTO facturas(cotizacion_id,numero_factura,monto) VALUES(?,?,?)",
                       (cot_id, num_fact, monto))
            db.commit(); db.close()
            messagebox.showinfo("Guardado", "Factura registrada.")
            self.refresh_facturas(); dlg.destroy()

        self._simple_dialog("Registrar Factura", [
            ("ID de Cotización:", "cot_id", ""),
            ("Número de Factura (SAT):", "num_fact", ""),
            ("Monto (vacío = total cot.):", "monto", ""),
        ], save)

    def registrar_pago(self):
        def save(entries, dlg):
            fid_s   = entries['fact_id'].get().strip()
            monto_s = entries['monto'].get().strip()
            metodo  = entries['metodo'].get().strip()
            if not fid_s or not monto_s or not metodo:
                messagebox.showerror("Requerido", "Complete todos los campos."); return
            try: fid = int(fid_s); monto = float(monto_s)
            except: messagebox.showerror("Error", "ID y monto deben ser números."); return
            db = Database(); db.connect()
            db.execute("INSERT INTO pagos(factura_id,monto,metodo) VALUES(?,?,?)", (fid, monto, metodo))
            db.execute("SELECT SUM(monto) FROM pagos WHERE factura_id=?", (fid,))
            total_pag = db.fetchone()[0] or 0
            db.execute("SELECT monto FROM facturas WHERE id=?", (fid,))
            r = db.fetchone()
            if r and total_pag >= r[0] - 0.01:
                db.execute("UPDATE facturas SET estatus_pago='pagada' WHERE id=?", (fid,))
            db.commit(); db.close()
            messagebox.showinfo("Guardado", "Pago registrado.")
            self.refresh_facturas(); dlg.destroy()

        self._simple_dialog("Registrar Pago", [
            ("ID de Factura:", "fact_id", ""),
            ("Monto:",         "monto",   ""),
            ("Método de pago:", "metodo", "Transferencia"),
        ], save)


# ──────────────────────── PÁGINA CONSULTAS ───────────────────────────────────
class ConsultasPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self._build()

    def _build(self):
        self.configure(padding=14)

        ttk.Label(self, text="Panel de Consultas y Reportes",
                  font=('Helvetica', 14, 'bold'),
                  foreground=AZUL_OSCURO).pack(pady=(20, 6))

        cards_frame = ttk.Frame(self)
        cards_frame.pack(pady=10)

        for txt, cmd in [
            ("📊  Resumen de cotizaciones",  self._resumen_cotizaciones),
            ("💰  Facturas pendientes",       self._facturas_pendientes),
            ("📁  Proyectos activos",         self._proyectos_activos),
        ]:
            make_button(cards_frame, txt, cmd, primary=True).pack(side=tk.LEFT, padx=8)

        self.result_text = scrolledtext.ScrolledText(
            self, height=22, font=('Courier', 9),
            bg="#EEF4FC", relief="flat")
        self.result_text.pack(fill=tk.BOTH, expand=True, pady=10)

    def _show(self, content):
        self.result_text.config(state='normal')
        self.result_text.delete('1.0', tk.END)
        self.result_text.insert('1.0', content)
        self.result_text.config(state='disabled')

    def _resumen_cotizaciones(self):
        self.db.connect()
        self.db.execute('''
            SELECT c.estatus, COUNT(*), SUM(c.total)
            FROM cotizaciones c GROUP BY c.estatus
        ''')
        rows = self.db.fetchall()
        self.db.execute('''
            SELECT c.numero_cotizacion, cl.nombre, c.total, c.estatus, c.fecha_emision
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id=p.id
            JOIN clientes cl ON p.cliente_id=cl.id
            ORDER BY c.id DESC LIMIT 10
        ''')
        detalle = self.db.fetchall()
        self.db.close()

        txt = "─"*70 + "\n  RESUMEN DE COTIZACIONES\n" + "─"*70 + "\n\n"
        txt += f"{'Estatus':<15} {'Cantidad':>8}  {'Total USD':>16}\n"
        txt += "─"*45 + "\n"
        for r in rows:
            txt += f"{str(r[0]):<15} {r[1]:>8}  ${r[2]:>15,.2f}\n"
        txt += "\n" + "─"*70 + "\n  ÚLTIMAS 10 COTIZACIONES\n" + "─"*70 + "\n"
        txt += f"\n{'Número':<20} {'Cliente':<22} {'Total':>12}  {'Estatus':<12} {'Fecha'}\n"
        txt += "─"*80 + "\n"
        for r in detalle:
            txt += f"{str(r[0]):<20} {str(r[1])[:21]:<22} ${r[2]:>11,.2f}  {str(r[3]):<12} {r[4]}\n"
        self._show(txt)

    def _facturas_pendientes(self):
        self.db.connect()
        self.db.execute('''
            SELECT f.numero_factura, c.numero_cotizacion, f.monto, f.estatus_pago, f.fecha_emision
            FROM facturas f JOIN cotizaciones c ON f.cotizacion_id=c.id
            WHERE f.estatus_pago='pendiente' ORDER BY f.id DESC
        ''')
        rows = self.db.fetchall()
        self.db.close()
        txt = "─"*70 + "\n  FACTURAS PENDIENTES DE PAGO\n" + "─"*70 + "\n\n"
        if rows:
            txt += f"{'Factura':<18} {'Cotización':<18} {'Monto':>14}  {'Estatus':<12} {'Fecha'}\n"
            txt += "─"*80 + "\n"
            for r in rows:
                txt += f"{str(r[0]):<18} {str(r[1]):<18} ${r[2]:>13,.2f}  {r[3]:<12} {r[4]}\n"
        else:
            txt += "  No hay facturas pendientes.\n"
        self._show(txt)

    def _proyectos_activos(self):
        self.db.connect()
        self.db.execute('''
            SELECT p.nombre, c.nombre, p.responsable, p.fecha_creacion
            FROM proyectos p JOIN clientes c ON p.cliente_id=c.id
            WHERE p.estatus='activo' ORDER BY p.nombre
        ''')
        rows = self.db.fetchall()
        self.db.close()
        txt = "─"*70 + "\n  PROYECTOS ACTIVOS\n" + "─"*70 + "\n\n"
        txt += f"{'Proyecto':<30} {'Cliente':<25} {'Responsable':<20} {'Fecha'}\n"
        txt += "─"*80 + "\n"
        for r in rows:
            txt += f"{str(r[0])[:29]:<30} {str(r[1])[:24]:<25} {str(r[2])[:19]:<20} {r[3]}\n"
        self._show(txt)


# ──────────────────────── PÁGINA PROVEEDORES ─────────────────────────────────
class ProveedoresPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self.selected_id = None
        self.configure(padding=12)
        self._build()
        self.refresh_list()

    def _build(self):
        form = ttk.LabelFrame(self, text="Datos del Proveedor", padding=14)
        form.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))

        fields = [
            ("Nombre *",           "entry_nombre"),
            ("Contacto",           "entry_contacto"),
            ("Dirección",          "entry_direccion"),
            ("Teléfono",           "entry_telefono"),
            ("Email",              "entry_email"),
            ("RFC",                "entry_rfc"),
            ("Condiciones de Pago","entry_condpago"),
        ]
        for i, (lbl, attr) in enumerate(fields):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky=tk.W, pady=5)
            e = ttk.Entry(form, width=32)
            e.grid(row=i, column=1, pady=5, padx=(8, 0))
            setattr(self, attr, e)

        btn_row = ttk.Frame(form)
        btn_row.grid(row=len(fields), column=0, columnspan=2, pady=14)
        make_button(btn_row, "💾  Guardar",  self.guardar,  primary=True).pack(side=tk.LEFT, padx=4)
        make_button(btn_row, "➕  Nuevo",    self.limpiar).pack(side=tk.LEFT, padx=4)
        make_button(btn_row, "🗑  Eliminar", self.eliminar).pack(side=tk.LEFT, padx=4)

        lst = ttk.LabelFrame(self, text="Proveedores Registrados", padding=10)
        lst.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        self.tree = make_treeview(lst,
            columns=('id','nombre','contacto','telefono','email','rfc','condpago'),
            headings=('ID','Nombre','Contacto','Teléfono','Email','RFC','Cond. Pago'),
            widths=(40, 155, 120, 90, 155, 90, 130))
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute(
            "SELECT id,nombre,contacto,telefono,email,rfc,condiciones_pago FROM proveedores ORDER BY nombre")
        for row in self.db.fetchall():
            self.tree.insert('', tk.END, values=row)
        self.db.close()

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        self.selected_id = v[0]
        for attr, val in zip(
            ['entry_nombre','entry_contacto','entry_telefono',
             'entry_email','entry_rfc','entry_condpago'],
            v[1:]):
            w = getattr(self, attr)
            w.delete(0, tk.END)
            w.insert(0, val or '')

    def limpiar(self):
        for a in ['entry_nombre','entry_contacto','entry_direccion',
                  'entry_telefono','entry_email','entry_rfc','entry_condpago']:
            getattr(self, a).delete(0, tk.END)
        self.selected_id = None

    def guardar(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre:
            messagebox.showerror("Campo requerido", "El nombre es obligatorio."); return
        data = (nombre,
                self.entry_contacto.get().strip(),
                self.entry_direccion.get().strip(),
                self.entry_telefono.get().strip(),
                self.entry_email.get().strip(),
                self.entry_rfc.get().strip(),
                self.entry_condpago.get().strip())
        self.db.connect()
        if self.selected_id:
            self.db.execute(
                'UPDATE proveedores SET nombre=?,contacto=?,direccion=?,telefono=?,email=?,rfc=?,condiciones_pago=? WHERE id=?',
                data + (self.selected_id,))
        else:
            self.db.execute(
                'INSERT INTO proveedores(nombre,contacto,direccion,telefono,email,rfc,condiciones_pago) VALUES(?,?,?,?,?,?,?)',
                data)
        self.db.commit(); self.db.close()
        self.limpiar(); self.refresh_list()
        self.app.set_status("Proveedor guardado")

    def eliminar(self):
        if not self.selected_id:
            messagebox.showwarning("Sin selección", "Seleccione un proveedor."); return
        if messagebox.askyesno("Confirmar", "¿Eliminar este proveedor?"):
            self.db.connect()
            self.db.execute("DELETE FROM proveedores WHERE id=?", (self.selected_id,))
            self.db.commit(); self.db.close()
            self.limpiar(); self.refresh_list()
            self.app.set_status("Proveedor eliminado", ok=False)


# ──────────────────── GENERADOR PDF ORDEN DE COMPRA ──────────────────────────
def generar_pdf_orden_proveedor(orden_id, pdf_path):
    db = Database(); db.connect()
    db.execute('''
        SELECT op.id, op.numero_op, op.fecha_emision, op.fecha_entrega,
               op.condiciones_pago, op.lugar_entrega, op.notas, op.total, op.estatus,
               p.nombre, p.contacto, p.direccion, p.email, p.telefono, p.rfc,
               COALESCE(op.moneda, 'USD') AS moneda
        FROM ordenes_proveedor op
        JOIN proveedores p ON op.proveedor_id = p.id
        WHERE op.id = ?
    ''', (orden_id,))
    cab = db.fetchone()
    if not cab:
        db.close(); raise ValueError("Orden no encontrada")

    db.execute('''
        SELECT descripcion, cantidad, precio_unitario, total
        FROM items_orden_proveedor WHERE orden_id = ?
    ''', (orden_id,))
    items = db.fetchall()
    db.close()

    RL_AZUL      = colors.HexColor("#0D2B55")
    RL_AZUL_MED  = colors.HexColor("#1A4A8A")
    RL_AZUL_SUV  = colors.HexColor("#D6E4F7")
    RL_GRIS      = colors.HexColor("#F4F6FA")
    RL_GRIS_BORD = colors.HexColor("#CCCCCC")
    RL_BLANCO    = colors.white
    page_w, page_h = A4

    doc = SimpleDocTemplate(pdf_path, pagesize=A4,
        rightMargin=1.8*cm, leftMargin=1.8*cm,
        topMargin=2*cm, bottomMargin=2*cm)

    styles = getSampleStyleSheet()
    def ps(name, parent='Normal', **kw):
        return ParagraphStyle(name + '_op', parent=styles[parent], **kw)

    s_titulo  = ps('T',  fontSize=20, textColor=RL_BLANCO,
                   alignment=TA_CENTER, fontName='Helvetica-Bold')
    s_sub     = ps('S',  fontSize=9,  textColor=RL_BLANCO,
                   alignment=TA_CENTER, fontName='Helvetica')
    s_sec     = ps('Se', fontSize=11, textColor=RL_AZUL,
                   fontName='Helvetica-Bold', spaceBefore=10, spaceAfter=4)
    s_body    = ps('B',  fontSize=9,  textColor=colors.HexColor('#333333'),
                   fontName='Helvetica', leading=13)
    s_bold    = ps('Bo', fontSize=9,  textColor=colors.HexColor('#333333'),
                   fontName='Helvetica-Bold')
    s_total   = ps('To', fontSize=13, textColor=RL_BLANCO,
                   fontName='Helvetica-Bold', alignment=TA_RIGHT)
    s_footer  = ps('F',  fontSize=8,  textColor=colors.grey, alignment=TA_CENTER)
    # MEJORA 2: estilo contacto para pie
    s_contact = ps('Co', fontSize=9,  textColor=RL_BLANCO,
                   fontName='Helvetica-Bold', alignment=TA_CENTER)

    styles_dict = {'footer': s_footer, 'contact': s_contact}

    story = []

    # ── Encabezado ──
    hdr_rows = [
        [Paragraph("ORDEN DE COMPRA", s_titulo)],
        [Paragraph(f"No. {cab[1]}  |  Fecha emisión: {cab[2]}  |  Entrega estimada: {cab[3] or 'Por definir'}", s_sub)],
    ]
    logo_disp = bool(LOGO_PATH and os.path.isfile(LOGO_PATH))
    if logo_disp:
        try:
            logo_img = Image(LOGO_PATH)
            max_w, max_h = 5*cm, 3*cm
            ratio = min(max_w/logo_img.imageWidth, max_h/logo_img.imageHeight)
            logo_img.drawWidth  = logo_img.imageWidth  * ratio
            logo_img.drawHeight = logo_img.imageHeight * ratio
            inner = Table(hdr_rows, colWidths=[11.8*cm])
            inner.setStyle(TableStyle([
                ('BACKGROUND', (0,0),(-1,-1), RL_AZUL),
                ('TOPPADDING', (0,0),(-1,-1), 6),
                ('BOTTOMPADDING',(0,0),(-1,-1),6),
            ]))
            ht = Table([[logo_img, inner]], colWidths=[5.4*cm, 12.2*cm])
            ht.setStyle(TableStyle([
                ('BACKGROUND', (0,0),(0,-1), RL_BLANCO),
                ('BACKGROUND', (1,0),(1,-1), RL_AZUL),
                ('ALIGN',      (0,0),(0,-1), 'CENTER'),
                ('VALIGN',     (0,0),(0,-1), 'MIDDLE'),
                ('TOPPADDING', (0,0),(-1,-1), 10),
                ('BOTTOMPADDING',(0,0),(-1,-1),10),
            ]))
        except Exception:
            logo_disp = False
    if not logo_disp:
        ht = Table(hdr_rows, colWidths=[17.6*cm])
        ht.setStyle(TableStyle([
            ('BACKGROUND', (0,0),(-1,-1), RL_AZUL),
            ('TOPPADDING', (0,0),(-1,-1), 10),
            ('BOTTOMPADDING',(0,0),(-1,-1),10),
            ('LEFTPADDING', (0,0),(-1,-1), 14),
        ]))
    story.append(ht); story.append(Spacer(1, 14))

    # ── Datos Proveedor ──
    story.append(Paragraph("Datos del Proveedor", s_sec))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))
    prov_data = [
        [Paragraph("<b>Proveedor:</b>", s_body), Paragraph(cab[9]  or "—", s_body),
         Paragraph("<b>Contacto:</b>",  s_body), Paragraph(cab[10] or "—", s_body)],
        [Paragraph("<b>Dirección:</b>", s_body), Paragraph(cab[11] or "—", s_body),
         Paragraph("<b>Email:</b>",     s_body), Paragraph(cab[12] or "—", s_body)],
        [Paragraph("<b>Teléfono:</b>",  s_body), Paragraph(cab[13] or "—", s_body),
         Paragraph("<b>RFC:</b>",       s_body), Paragraph(cab[14] or "—", s_body)],
    ]
    pt = Table(prov_data, colWidths=[3*cm, 5.8*cm, 3*cm, 5.8*cm])
    pt.setStyle(TableStyle([
        ('BACKGROUND', (0,0),(-1,-1), RL_GRIS),
        ('BOX',        (0,0),(-1,-1), 0.5, RL_GRIS_BORD),
        ('INNERGRID',  (0,0),(-1,-1), 0.3, RL_GRIS_BORD),
        ('TOPPADDING', (0,0),(-1,-1), 5),
        ('BOTTOMPADDING',(0,0),(-1,-1),5),
        ('LEFTPADDING', (0,0),(-1,-1), 6),
    ]))
    story.append(pt); story.append(Spacer(1, 10))

    # ── Condiciones ──
    story.append(Paragraph("Condiciones de la Orden", s_sec))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))
    cond_data = [
        [Paragraph("<b>Condiciones de Pago:</b>", s_body),
         Paragraph(cab[4] or "—", s_body),
         Paragraph("<b>Lugar de Entrega:</b>", s_body),
         Paragraph(cab[5] or "—", s_body)],
    ]
    ct = Table(cond_data, colWidths=[4*cm, 4.8*cm, 4*cm, 4.8*cm])
    ct.setStyle(TableStyle([
        ('BACKGROUND', (0,0),(-1,-1), RL_GRIS),
        ('BOX',        (0,0),(-1,-1), 0.5, RL_GRIS_BORD),
        ('INNERGRID',  (0,0),(-1,-1), 0.3, RL_GRIS_BORD),
        ('TOPPADDING', (0,0),(-1,-1), 5),
        ('BOTTOMPADDING',(0,0),(-1,-1),5),
        ('LEFTPADDING', (0,0),(-1,-1), 6),
    ]))
    story.append(ct); story.append(Spacer(1, 10))

    # ── Tabla items ──
    moneda_oc = cab[15] if len(cab) > 15 else "USD"
    sym_oc    = "$" if moneda_oc == "USD" else "MX$"

    story.append(Paragraph("Partidas / Materiales Solicitados", s_sec))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    item_rows = [[
        Paragraph("<b>Descripción</b>", s_bold),
        Paragraph("<b>Cant.</b>",       s_bold),
        Paragraph("<b>P. Unitario</b>", s_bold),
        Paragraph(f"<b>Total {moneda_oc}</b>", s_bold),
    ]]
    subtotal = 0
    for i, it in enumerate(items):
        item_rows.append([
            Paragraph(str(it[0]), s_body),
            Paragraph(str(it[1]), s_body),
            Paragraph(f"{sym_oc}{it[2]:,.2f}", s_body),
            Paragraph(f"{sym_oc}{it[3]:,.2f}", s_body),
        ])
        subtotal += it[3]
    if not items:
        item_rows.append([Paragraph("Sin partidas registradas", s_body),"","",""])

    it_tbl = Table(item_rows, colWidths=[9.6*cm, 2*cm, 3*cm, 3*cm])
    rc = [('BACKGROUND',(0,0),(-1,0), RL_AZUL_MED),
          ('TEXTCOLOR', (0,0),(-1,0), RL_BLANCO),
          ('FONTNAME',  (0,0),(-1,0), 'Helvetica-Bold'),
          ('BOX',       (0,0),(-1,-1),0.5, RL_GRIS_BORD),
          ('INNERGRID', (0,0),(-1,-1),0.3, RL_GRIS_BORD),
          ('TOPPADDING',(0,0),(-1,-1),5),
          ('BOTTOMPADDING',(0,0),(-1,-1),5),
          ('LEFTPADDING',(0,0),(-1,-1),6),
          ('ALIGN',     (1,1),(-1,-1),'CENTER'),
          ('ALIGN',     (2,1),(-1,-1),'RIGHT'),
          ('ALIGN',     (3,1),(-1,-1),'RIGHT')]
    for i in range(1, len(item_rows)):
        rc.append(('BACKGROUND',(0,i),(-1,i),
                   RL_AZUL_SUV if i%2==1 else RL_BLANCO))
    it_tbl.setStyle(TableStyle(rc))
    story.append(it_tbl); story.append(Spacer(1, 6))

    # ── Total ──
    total_val = cab[7] or subtotal
    tot = Table([[Paragraph(f"TOTAL ORDEN:  {sym_oc}{total_val:,.2f} {moneda_oc}", s_total)]],
                colWidths=[17.6*cm])
    tot.setStyle(TableStyle([
        ('BACKGROUND',    (0,0),(-1,-1), RL_AZUL),
        ('TOPPADDING',    (0,0),(-1,-1), 10),
        ('BOTTOMPADDING', (0,0),(-1,-1), 10),
        ('RIGHTPADDING',  (0,0),(-1,-1), 14),
    ]))
    story.append(tot); story.append(Spacer(1, 12))

    # ── Notas ──
    if cab[6] and cab[6].strip():
        story.append(Paragraph("Notas / Observaciones", s_sec))
        story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
        story.append(Spacer(1, 4))
        story.append(Paragraph(cab[6].replace('\n', '<br/>'), s_body))
        story.append(Spacer(1, 10))

    # ── Firmas ──
    story.append(Spacer(1, 20))
    firma_data = [
        [Paragraph("_______________________________", s_body),
         Paragraph("_______________________________", s_body)],
        [Paragraph(f"Autorizado por: {VEF_NOMBRE}", s_bold),
         Paragraph(f"Proveedor: {cab[9]}", s_bold)],
    ]
    ft = Table(firma_data, colWidths=[8.8*cm, 8.8*cm])
    ft.setStyle(TableStyle([
        ('ALIGN',   (0,0),(-1,-1), 'CENTER'),
        ('TOPPADDING',(0,0),(-1,-1), 4),
    ]))
    story.append(ft)

    # MEJORA 2: pie VEF con teléfono y correo
    _pie_vef(story, styles_dict, RL_AZUL_MED)

    def _wm(cv, doc_obj):
        if not (LOGO_PATH and os.path.isfile(LOGO_PATH)): return
        try:
            from reportlab.lib.utils import ImageReader
            cv.saveState()
            ir = ImageReader(LOGO_PATH)
            iw, ih = ir.getSize()
            scale = min(12*cm/iw, 12*cm/ih)
            ww, wh = iw*scale, ih*scale
            cv.setFillAlpha(0.12); cv.setStrokeAlpha(0.12)
            cv.drawImage(ir, (page_w-ww)/2, (page_h-wh)/2,
                         width=ww, height=wh,
                         preserveAspectRatio=True, mask='auto')
            cv.restoreState()
        except Exception: pass

    doc.build(story, onFirstPage=_wm, onLaterPages=_wm)


# ──────────────────────── PÁGINA OC PROVEEDORES ──────────────────────────────
class OrdenesProveedorPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db  = Database()
        self.selected_orden_id = None
        self.configure(padding=10)
        self._build()
        self.refresh_list()

    def _build(self):
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True)

        self.lista_frame = ttk.Frame(nb, padding=8)
        nb.add(self.lista_frame, text="📋  Órdenes de Compra")
        self._build_lista()

        self.seg_frame = ttk.Frame(nb, padding=8)
        nb.add(self.seg_frame, text="📝  Seguimientos")
        self._build_seguimientos()

    def _build_lista(self):
        lst = ttk.LabelFrame(self.lista_frame, text="Órdenes a Proveedores", padding=6)
        lst.pack(fill=tk.BOTH, expand=True)
        self.tree = make_treeview(lst,
            columns=('id','numero','proveedor','fecha','entrega','total','moneda','estatus','cot_pdf'),
            headings=('ID','Número OP','Proveedor','Emisión','Entrega Est.','Total','Mon.','Estatus','PDF Cot.'),
            widths=(40,110,160,85,85,85,50,80,90), height=11)
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

        bf = ttk.Frame(self.lista_frame)
        bf.pack(fill=tk.X, pady=6)
        btns = [
            ("➕  Nueva OC",              self.nueva_oc,              True),
            ("🔍  Ver Detalle",            self.ver_detalle,           False),
            ("🔄  Cambiar Estatus",        self.cambiar_estatus,       False),
            ("📝  Agregar Seguimiento",    self.agregar_seguimiento,   False),
            # MEJORA 1: botones para PDF cotización adjunto
            ("📎  Adjuntar PDF Cot.",      self.adjuntar_cotizacion_pdf, False),
            ("📂  Abrir PDF Cot.",         self.abrir_cotizacion_pdf,  False),
            ("📄  Generar PDF OC",         self.generar_pdf,           True),
            ("✉️  Enviar a Proveedor",      self.enviar_correo,         False),
        ]
        for txt, cmd, prim in btns:
            make_button(bf, txt, cmd, primary=prim).pack(side=tk.LEFT, padx=3)

        res = ttk.LabelFrame(self.lista_frame, text="Detalle rápido", padding=6)
        res.pack(fill=tk.X, pady=(4,0))
        self.detalle_text = scrolledtext.ScrolledText(
            res, height=5, state='disabled',
            bg="#EEF4FC", fg=GRIS_TEXTO, font=('Helvetica', 9), relief="flat")
        self.detalle_text.pack(fill=tk.X)

    def _build_seguimientos(self):
        lst = ttk.LabelFrame(self.seg_frame, text="Historial de Seguimientos", padding=6)
        lst.pack(fill=tk.BOTH, expand=True)
        self.tree_seg = make_treeview(lst,
            columns=('id','orden','fecha','tipo','notas','proxima'),
            headings=('ID','Orden','Fecha','Tipo','Notas','Próxima Acción'),
            widths=(45,110,130,80,280,180), height=16)
        bf = ttk.Frame(self.seg_frame)
        bf.pack(fill=tk.X, pady=6)
        make_button(bf, "🔄  Actualizar", self.refresh_seguimientos).pack(side=tk.LEFT, padx=4)
        self.refresh_seguimientos()

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT op.id, op.numero_op, p.nombre, op.fecha_emision,
                   op.fecha_entrega, op.total, COALESCE(op.moneda,'USD'),
                   op.estatus, COALESCE(op.cotizacion_ref_pdf,'')
            FROM ordenes_proveedor op
            JOIN proveedores p ON op.proveedor_id = p.id
            ORDER BY op.id DESC
        ''')
        palette = {
            'aprobada': '#d4edda', 'cancelada': '#f8d7da',
            'enviada':  '#fff3cd', 'recibida':  '#cce5ff',
            'cerrada':  '#e2e3e5', 'borrador':  '#f8f9fa',
        }
        for row in self.db.fetchall():
            tag     = row[7]
            # Indicador del PDF adjunto de cotización
            cot_pdf = "📎 " + os.path.basename(row[8]) if row[8] else "—"
            self.tree.insert('', tk.END, values=(
                row[0], row[1], row[2], row[3], row[4] or "—",
                f"${row[5]:,.2f}" if row[5] else "$0.00",
                row[6], row[7], cot_pdf
            ), tags=(tag,))
        for tag, bg in palette.items():
            self.tree.tag_configure(tag, background=bg)
        self.db.close()

    def refresh_seguimientos(self):
        for r in self.tree_seg.get_children(): self.tree_seg.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT s.id, op.numero_op, s.fecha, s.tipo, s.notas, s.proxima_accion
            FROM seguimientos_oc s
            JOIN ordenes_proveedor op ON s.orden_id = op.id
            ORDER BY s.id DESC
        ''')
        for row in self.db.fetchall():
            self.tree_seg.insert('', tk.END, values=row)
        self.db.close()

    def _on_select(self, _):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        self.selected_orden_id = v[0]
        self._mostrar_resumen(v[0])

    def _mostrar_resumen(self, oid):
        self.db.connect()
        self.db.execute('''
            SELECT op.numero_op, p.nombre, p.contacto, op.fecha_emision,
                   op.fecha_entrega, op.total, op.estatus, op.condiciones_pago,
                   COALESCE(op.cotizacion_ref_pdf,'')
            FROM ordenes_proveedor op
            JOIN proveedores p ON op.proveedor_id = p.id
            WHERE op.id = ?
        ''', (oid,))
        r = self.db.fetchone()
        self.db.close()
        if not r: return
        cot_pdf_info = f"PDF Cot. adjunto: {os.path.basename(r[8])}" if r[8] else "Sin PDF de cotización adjunto"
        txt = (f"Orden:  {r[0]}    Proveedor: {r[1]}    Contacto: {r[2]}\n"
               f"Emisión: {r[3]}    Entrega: {r[4] or 'N/D'}    "
               f"Total: ${r[5]:,.2f} USD    Estatus: {r[6].upper()}\n"
               f"Cond. Pago: {r[7] or '—'}    {cot_pdf_info}")
        self.detalle_text.config(state='normal')
        self.detalle_text.delete(1.0, tk.END)
        self.detalle_text.insert(1.0, txt)
        self.detalle_text.config(state='disabled')

    def nueva_oc(self):
        NuevaOrdenProveedorDialog(self)

    def ver_detalle(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        DetalleOrdenProveedorDialog(self, self.selected_orden_id)

    def cambiar_estatus(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        CambiarEstatusOCDialog(self, self.selected_orden_id)

    def agregar_seguimiento(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        SeguimientoOCDialog(self, self.selected_orden_id)

    # ── MEJORA 1: Adjuntar PDF de cotización ─────────────────────────────────
    def adjuntar_cotizacion_pdf(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden primero.")
            return
        path = filedialog.askopenfilename(
            title="Seleccionar PDF de cotización de referencia",
            filetypes=[("PDF", "*.pdf"), ("Todos los archivos", "*.*")]
        )
        if not path:
            return
        db = Database(); db.connect()
        db.execute(
            "UPDATE ordenes_proveedor SET cotizacion_ref_pdf=? WHERE id=?",
            (path, self.selected_orden_id)
        )
        db.commit(); db.close()
        self.refresh_list()
        self.app.set_status(f"PDF cotización adjunto: {os.path.basename(path)}")
        messagebox.showinfo(
            "PDF adjunto",
            f"PDF de cotización adjunto correctamente:\n{os.path.basename(path)}\n\n"
            "Este archivo se incluirá como adjunto al enviar la OC por correo."
        )

    def abrir_cotizacion_pdf(self):
        """Abre el PDF de cotización adjunto a la OC."""
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        db = Database(); db.connect()
        db.execute("SELECT cotizacion_ref_pdf FROM ordenes_proveedor WHERE id=?",
                   (self.selected_orden_id,))
        r = db.fetchone(); db.close()
        if not r or not r[0]:
            messagebox.showinfo("Sin PDF", "Esta OC no tiene PDF de cotización adjunto."); return
        if not os.path.isfile(r[0]):
            messagebox.showerror("No encontrado",
                                 f"El archivo no se encontró:\n{r[0]}\n\n"
                                 "Es posible que haya sido movido o eliminado."); return
        if os.name == 'nt':
            os.startfile(r[0])
        else:
            os.system(f'xdg-open "{r[0]}"')

    def generar_pdf(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        self.db.connect()
        self.db.execute("SELECT numero_op FROM ordenes_proveedor WHERE id=?",
                        (self.selected_orden_id,))
        row = self.db.fetchone()
        self.db.close()
        num = (row[0] or str(self.selected_orden_id)).replace('/', '-')
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("Archivo PDF", "*.pdf")],
            initialfile=f"OrdenCompra_{num}.pdf",
            title="Guardar Orden de Compra como PDF"
        )
        if not filename: return
        try:
            generar_pdf_orden_proveedor(self.selected_orden_id, filename)
            messagebox.showinfo("PDF generado", f"PDF guardado en:\n{filename}")
            self.app.set_status(f"PDF OC generado: {os.path.basename(filename)}")
        except Exception as e:
            messagebox.showerror("Error al generar PDF", str(e))
            self.app.set_status("Error al generar PDF OC", ok=False)

    def enviar_correo(self):
        if not self.selected_orden_id:
            messagebox.showwarning("Sin selección", "Seleccione una orden."); return
        oid = self.selected_orden_id
        tmp = os.path.join(tempfile.gettempdir(), f"orden_proveedor_{oid}.pdf")
        try:
            generar_pdf_orden_proveedor(oid, tmp)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el PDF:\n{e}"); return

        # MEJORA 1: recuperar el PDF de cotización adjunto
        self.db.connect()
        self.db.execute('''
            SELECT op.numero_op, p.email, p.nombre, p.contacto,
                   COALESCE(op.cotizacion_ref_pdf,'')
            FROM ordenes_proveedor op
            JOIN proveedores p ON op.proveedor_id = p.id
            WHERE op.id = ?
        ''', (oid,))
        row = self.db.fetchone()
        self.db.close()
        num          = row[0] if row else str(oid)
        email        = row[1] if row else ""
        nombre       = row[2] if row else ""
        contacto     = row[3] if row else ""
        cot_pdf_path = row[4] if row else ""

        CorreoOrdenProveedorDialog(
            self, oid, tmp, num, email, nombre, contacto,
            cot_pdf_path=cot_pdf_path   # MEJORA 1: pasar PDF cotización
        )


# ──────────────────── DIÁLOGO NUEVA ORDEN PROVEEDOR ──────────────────────────
class NuevaOrdenProveedorDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Nueva Orden de Compra a Proveedor")
        self.geometry("860x720")
        self.configure(bg=GRIS_CLARO)
        self.db    = Database()
        self.items = []
        self.proveedores = self._load_proveedores()
        self._build()

    def _load_proveedores(self):
        self.db.connect()
        self.db.execute("SELECT id,nombre,contacto,condiciones_pago FROM proveedores ORDER BY nombre")
        r = self.db.fetchall(); self.db.close(); return r

    def _build(self):
        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="  Nueva Orden de Compra — Proveedor",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 12, 'bold')).pack(side=tk.LEFT, pady=10)

        canvas = tk.Canvas(self, bg=GRIS_CLARO, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        self.sf = ttk.Frame(canvas)
        self.sf.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=self.sf, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        f = self.sf
        pad = dict(pady=5, padx=8)

        ttk.Label(f, text="Proveedor *").grid(row=0, column=0, sticky=tk.W, **pad)
        self.combo_prov = ttk.Combobox(f, state="readonly", width=60)
        self.combo_prov['values'] = [f"{p[0]} – {p[1]}" for p in self.proveedores]
        self.combo_prov.grid(row=0, column=1, **pad)
        self.combo_prov.bind("<<ComboboxSelected>>", self._on_prov_select)

        ttk.Label(f, text="Moneda *").grid(row=1, column=0, sticky=tk.W, **pad)
        mon_frame = ttk.Frame(f)
        mon_frame.grid(row=1, column=1, sticky=tk.W, **pad)
        self.moneda_var = tk.StringVar(value="USD")
        tk.Radiobutton(mon_frame, text="USD  (Dólares)",   variable=self.moneda_var,
                       value="USD",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'),
                       activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT, padx=(0,20))
        tk.Radiobutton(mon_frame, text="MXN  (Pesos MXN)", variable=self.moneda_var,
                       value="MXN",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'),
                       activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT)

        entries_def = [
            ("Fecha Entrega Estimada",  "entry_entrega",   datetime.date.today().strftime("%Y-%m-%d")),
            ("Condiciones de Pago",     "entry_pago",      ""),
            ("Lugar de Entrega",        "entry_lugar",     "Planta VEF Automatización"),
        ]
        for i, (lbl, attr, default) in enumerate(entries_def, 2):
            ttk.Label(f, text=lbl).grid(row=i, column=0, sticky=tk.W, **pad)
            e = ttk.Entry(f, width=60)
            e.insert(0, default)
            e.grid(row=i, column=1, **pad)
            setattr(self, attr, e)

        ttk.Label(f, text="(se carga del proveedor)",
                  foreground=AZUL_MEDIO,
                  font=('Helvetica', 8)).grid(row=3, column=1, sticky=tk.W, padx=12)

        ttk.Label(f, text="Notas / Observaciones").grid(row=5, column=0, sticky=tk.NW, **pad)
        self.text_notas = scrolledtext.ScrolledText(f, width=60, height=3,
                                                    font=('Helvetica', 9))
        self.text_notas.grid(row=5, column=1, **pad)

        # MEJORA 1: Adjuntar PDF de cotización al crear la OC
        ttk.Label(f, text="PDF Cotización (ref.)").grid(row=6, column=0, sticky=tk.W, **pad)
        cot_frame = ttk.Frame(f)
        cot_frame.grid(row=6, column=1, sticky=tk.W, **pad)
        self.lbl_cot_pdf = ttk.Label(cot_frame, text="Sin PDF adjunto",
                                      foreground="#888888", font=('Helvetica', 8, 'italic'))
        self.lbl_cot_pdf.pack(side=tk.LEFT)
        self.cot_pdf_path = ""
        make_button(cot_frame, "📎  Seleccionar PDF",
                    self._seleccionar_cot_pdf).pack(side=tk.LEFT, padx=(10, 0))
        make_button(cot_frame, "✖  Quitar",
                    self._quitar_cot_pdf).pack(side=tk.LEFT, padx=4)

        # Items
        items_lf = ttk.LabelFrame(f, text="Partidas / Materiales", padding=8)
        items_lf.grid(row=7, column=0, columnspan=2, sticky=tk.EW, **pad)
        self.tree_items = make_treeview(items_lf,
            columns=('desc','cant','pu','total'),
            headings=('Descripción','Cantidad','P. Unitario','Total'),
            widths=(340,70,120,120), height=5)

        ibf = ttk.Frame(f)
        ibf.grid(row=8, column=0, columnspan=2, pady=4)
        make_button(ibf, "➕ Agregar Partida",  self.agregar_item,  primary=True).pack(side=tk.LEFT, padx=4)
        make_button(ibf, "🗑 Eliminar Partida", self.eliminar_item).pack(side=tk.LEFT, padx=4)

        self.lbl_total = ttk.Label(f, text="Total:  $0.00 USD",
                                    font=('Helvetica', 13, 'bold'),
                                    foreground=AZUL_OSCURO)
        self.lbl_total.grid(row=9, column=0, columnspan=2, pady=10)

        bf = ttk.Frame(f)
        bf.grid(row=10, column=0, columnspan=2, pady=12)
        make_button(bf, "💾  Guardar Orden", self.guardar, primary=True).pack(side=tk.LEFT, padx=6)
        make_button(bf, "✖  Cancelar",       self.destroy).pack(side=tk.LEFT, padx=6)

    def _seleccionar_cot_pdf(self):
        """MEJORA 1: Selecciona el PDF de cotización de referencia."""
        path = filedialog.askopenfilename(
            title="Seleccionar PDF de cotización de referencia",
            filetypes=[("PDF", "*.pdf"), ("Todos", "*.*")]
        )
        if path:
            self.cot_pdf_path = path
            nombre = os.path.basename(path)
            self.lbl_cot_pdf.config(
                text=f"📎 {nombre}",
                foreground=VERDE_OK
            )

    def _quitar_cot_pdf(self):
        """Elimina la referencia al PDF de cotización."""
        self.cot_pdf_path = ""
        self.lbl_cot_pdf.config(text="Sin PDF adjunto", foreground="#888888")

    def _on_prov_select(self, _):
        ps = self.combo_prov.get()
        if not ps: return
        prov_id = int(ps.split(' – ')[0])
        prov = next((p for p in self.proveedores if p[0] == prov_id), None)
        if prov and prov[3]:
            self.entry_pago.delete(0, tk.END)
            self.entry_pago.insert(0, prov[3])

    def agregar_item(self):
        ItemOrdenDialog(self)

    def eliminar_item(self):
        sel = self.tree_items.selection()
        if not sel: return
        v = self.tree_items.item(sel[0])['values']
        for it in self.items:
            if str(it[0]) == str(v[0]):
                self.items.remove(it); break
        self.tree_items.delete(sel[0])
        self._recalc()

    def adicionar_item(self, desc, cant, pu, total):
        moneda = self.moneda_var.get()
        sym = "$" if moneda == "USD" else "MX$"
        self.items.append((desc, cant, pu, total))
        self.tree_items.insert('', tk.END,
            values=(desc, cant, f"{sym}{pu:,.2f}", f"{sym}{total:,.2f}"))
        self._recalc()

    def _recalc(self):
        total  = sum(i[3] for i in self.items)
        moneda = self.moneda_var.get()
        sym    = "$" if moneda == "USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")
        for row_id in self.tree_items.get_children():
            v = self.tree_items.item(row_id)['values']
            try:
                pu_val  = float(str(v[2]).replace('MX$','').replace('$','').replace(',',''))
                tot_val = float(str(v[3]).replace('MX$','').replace('$','').replace(',',''))
                self.tree_items.item(row_id, values=(
                    v[0], v[1], f"{sym}{pu_val:,.2f}", f"{sym}{tot_val:,.2f}"))
            except Exception:
                pass

    def guardar(self):
        ps = self.combo_prov.get()
        if not ps:
            messagebox.showerror("Campo requerido", "Seleccione un proveedor."); return
        prov_id = int(ps.split(' – ')[0])
        moneda  = self.moneda_var.get()

        hoy = datetime.date.today()
        fecha_str = hoy.strftime("%Y%m%d")
        self.db.connect()
        self.db.execute(
            "SELECT COUNT(*) FROM ordenes_proveedor WHERE numero_op LIKE ?",
            (f"%{fecha_str}%",))
        count = self.db.fetchone()[0] + 1
        numero = f"OCP-{fecha_str}-{count:03d}"
        total  = sum(i[3] for i in self.items)

        self.db.execute('''
            INSERT INTO ordenes_proveedor(
                proveedor_id, numero_op, fecha_entrega,
                condiciones_pago, lugar_entrega, notas, total, moneda, estatus,
                cotizacion_ref_pdf
            ) VALUES(?,?,?,?,?,?,?,?,'borrador',?)
        ''', (
            prov_id, numero,
            self.entry_entrega.get().strip(),
            self.entry_pago.get().strip(),
            self.entry_lugar.get().strip(),
            self.text_notas.get('1.0', tk.END).strip(),
            total, moneda,
            self.cot_pdf_path or None
        ))
        oid = self.db.lastrowid()
        for it in self.items:
            self.db.execute('''
                INSERT INTO items_orden_proveedor(orden_id,descripcion,cantidad,precio_unitario,total)
                VALUES(?,?,?,?,?)
            ''', (oid, it[0], it[1], it[2], it[3]))
        self.db.commit(); self.db.close()

        cot_msg = f"\n\nPDF de cotización adjunto: {os.path.basename(self.cot_pdf_path)}" \
                  if self.cot_pdf_path else ""
        messagebox.showinfo("Orden creada",
                            f"Orden {numero} guardada en {moneda} (ID {oid}).{cot_msg}")
        self.parent.refresh_list()
        self.destroy()


class ItemOrdenDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Agregar Partida")
        self.geometry("520x220")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)

        hdr = tk.Frame(self, bg=AZUL_MEDIO, height=36)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="  Agregar Partida / Material",
                 bg=AZUL_MEDIO, fg=BLANCO,
                 font=('Helvetica', 10, 'bold')).pack(side=tk.LEFT, pady=8)

        f = ttk.Frame(self, padding=14); f.pack(fill=tk.BOTH, expand=True)
        ttk.Label(f, text="Descripción *").grid(row=0, column=0, sticky=tk.W, pady=6)
        self.entry_desc = ttk.Entry(f, width=48)
        self.entry_desc.grid(row=0, column=1, pady=6, padx=8)
        ttk.Label(f, text="Cantidad *").grid(row=1, column=0, sticky=tk.W, pady=6)
        self.entry_cant = ttk.Entry(f, width=20)
        self.entry_cant.grid(row=1, column=1, sticky=tk.W, pady=6, padx=8)
        ttk.Label(f, text="Precio Unitario *").grid(row=2, column=0, sticky=tk.W, pady=6)
        self.entry_pu = ttk.Entry(f, width=20)
        self.entry_pu.grid(row=2, column=1, sticky=tk.W, pady=6, padx=8)

        bf = ttk.Frame(f); bf.grid(row=3, column=0, columnspan=2, pady=12)
        make_button(bf, "✔  Aceptar",  self._aceptar, primary=True).pack(side=tk.LEFT, padx=6)
        make_button(bf, "✖  Cancelar", self.destroy).pack(side=tk.LEFT, padx=6)

    def _aceptar(self):
        desc = self.entry_desc.get().strip()
        if not desc:
            messagebox.showerror("Requerido", "Descripción obligatoria."); return
        try:
            cant = int(self.entry_cant.get().strip())
            pu   = float(self.entry_pu.get().strip())
            if cant <= 0 or pu <= 0: raise ValueError
        except ValueError:
            messagebox.showerror("Valor inválido", "Cantidad y precio deben ser números positivos."); return
        self.parent.adicionar_item(desc, cant, pu, cant*pu)
        self.destroy()


class DetalleOrdenProveedorDialog(tk.Toplevel):
    def __init__(self, parent, oid):
        super().__init__(parent)
        self.title("Detalle Orden de Compra")
        self.geometry("860x600")
        self.configure(bg=GRIS_CLARO)
        db = Database(); db.connect()
        db.execute('''
            SELECT op.*, p.nombre, p.contacto, p.direccion, p.email, p.rfc
            FROM ordenes_proveedor op
            JOIN proveedores p ON op.proveedor_id = p.id
            WHERE op.id = ?
        ''', (oid,))
        row = db.fetchone()
        if not row: self.destroy(); return

        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text=f"  Orden: {row[2]}",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 12, 'bold')).pack(side=tk.LEFT, pady=10)

        txt = scrolledtext.ScrolledText(self, wrap=tk.WORD, font=('Courier', 9),
                                         bg="#EEF4FC", relief="flat")
        txt.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)

        # Obtener índice de cotizacion_ref_pdf (columna 11 si existe)
        cot_pdf = ""
        try: cot_pdf = row[11] or ""
        except: pass

        prov_nombre  = ""
        prov_contact = ""
        prov_dir     = ""
        prov_email   = ""
        prov_rfc     = ""
        try:
            prov_nombre  = row[12] or ""
            prov_contact = row[13] or ""
            prov_dir     = row[14] or ""
            prov_email   = row[15] or ""
            prov_rfc     = row[16] or ""
        except IndexError:
            pass

        content = f"""
{'─'*80}
  ORDEN DE COMPRA No. {row[2]}
  Fecha Emisión: {row[3]}   ·   Entrega Estimada: {row[4] or 'N/D'}
  Proveedor: {prov_nombre}   ·   Contacto: {prov_contact}
  Dirección: {prov_dir}   ·   Email: {prov_email}   ·   RFC: {prov_rfc}
{'─'*80}
  Condiciones de Pago : {row[5] or '—'}
  Lugar de Entrega    : {row[6] or '—'}
  Notas               : {row[7] or '—'}
  TOTAL               : ${row[8]:,.2f} USD
  ESTATUS             : {row[9].upper()}
  PDF Cotización ref. : {os.path.basename(cot_pdf) if cot_pdf else '—'}
{'─'*80}
"""
        db.execute("SELECT descripcion,cantidad,precio_unitario,total FROM items_orden_proveedor WHERE orden_id=?", (oid,))
        items = db.fetchall(); db.close()
        if items:
            content += f"\n{'Descripción':<44} {'Cant':>5}  {'P.Unit':>12}  {'Total':>12}\n"
            content += "─"*80 + "\n"
            for it in items:
                content += f"{str(it[0])[:43]:<44} {it[1]:>5}  ${it[2]:>11,.2f}  ${it[3]:>11,.2f}\n"
        txt.insert(tk.END, content)
        txt.config(state='disabled')


class CambiarEstatusOCDialog(tk.Toplevel):
    def __init__(self, parent, oid):
        super().__init__(parent)
        self.parent = parent; self.oid = oid
        self.title("Cambiar Estatus OC")
        self.geometry("320x180")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)
        ttk.Label(self, text="Nuevo estatus de la orden:",
                  font=('Helvetica', 10)).pack(pady=(20, 8))
        self.combo = ttk.Combobox(self, state='readonly', width=30,
            values=['borrador','enviada','aprobada','recibida','cancelada','cerrada'])
        self.combo.pack(pady=6)
        make_button(self, "✔  Actualizar", self._actualizar, primary=True).pack(pady=14)

    def _actualizar(self):
        val = self.combo.get()
        if not val: return
        db = Database(); db.connect()
        db.execute("UPDATE ordenes_proveedor SET estatus=? WHERE id=?", (val, self.oid))
        db.commit(); db.close()
        messagebox.showinfo("Actualizado", f"Estatus cambiado a '{val}'.")
        self.parent.refresh_list(); self.destroy()


class SeguimientoOCDialog(tk.Toplevel):
    def __init__(self, parent, oid):
        super().__init__(parent)
        self.parent = parent; self.oid = oid
        self.title("Registro de Seguimiento — OC Proveedor")
        self.geometry("440x320")
        self.configure(bg=GRIS_CLARO)
        self.resizable(False, False)

        ttk.Label(self, text="Tipo de contacto:").pack(pady=(18, 4))
        self.combo = ttk.Combobox(self, state='readonly', width=30,
                                   values=['llamada','correo','reunión','whatsapp','visita'])
        self.combo.pack(pady=4)
        ttk.Label(self, text="Notas:").pack(pady=(10, 4))
        self.text_notas = scrolledtext.ScrolledText(self, height=5, font=('Helvetica', 9))
        self.text_notas.pack(padx=14, fill=tk.X)
        ttk.Label(self, text="Próxima acción:").pack(pady=(10, 4))
        self.entry_prox = ttk.Entry(self, width=44)
        self.entry_prox.pack(pady=4)
        make_button(self, "💾  Guardar", self._guardar, primary=True).pack(pady=14)

    def _guardar(self):
        tipo = self.combo.get()
        if not tipo:
            messagebox.showerror("Requerido", "Seleccione el tipo."); return
        db = Database(); db.connect()
        db.execute(
            "INSERT INTO seguimientos_oc(orden_id,tipo,notas,proxima_accion) VALUES(?,?,?,?)",
            (self.oid, tipo,
             self.text_notas.get('1.0', tk.END).strip(),
             self.entry_prox.get().strip()))
        db.commit(); db.close()
        messagebox.showinfo("Guardado", "Seguimiento registrado.")
        self.parent.refresh_seguimientos()
        self.destroy()


# ── MEJORA 1: Correo OC Proveedor con PDF cotización adjunto ──────────────────
class CorreoOrdenProveedorDialog(tk.Toplevel):
    def __init__(self, parent, oid, pdf_path, numero,
                 email_prov="", nombre_prov="", contacto_prov="",
                 cot_pdf_path=""):   # MEJORA 1: nuevo parámetro
        super().__init__(parent)
        self.pdf_path     = pdf_path
        self.cot_pdf_path = cot_pdf_path   # PDF cotización de referencia
        self.title("Enviar Orden de Compra — Zoho Mail")
        self.geometry("580x640")
        self.configure(bg=GRIS_CLARO)
        self.resizable(True, True)
        self.minsize(540, 580)
        self._build(numero, email_prov, nombre_prov, contacto_prov)

    def _build(self, numero, email_prov, nombre_prov, contacto_prov):
        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(side=tk.TOP, fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text="  ✉  Enviar Orden de Compra — Zoho Mail",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 11, 'bold')).pack(side=tk.LEFT, pady=10)

        outer = tk.Frame(self, bg=GRIS_CLARO)
        outer.pack(fill=tk.BOTH, expand=True)
        cv = tk.Canvas(outer, bg=GRIS_CLARO, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        frame = ttk.Frame(cv, padding=16)
        fid = cv.create_window((0,0), window=frame, anchor="nw")
        frame.bind("<Configure>",
                   lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>",
                lambda e: cv.itemconfig(fid, width=e.width))
        cv.bind_all("<MouseWheel>",
                    lambda e: cv.yview_scroll(int(-1*(e.delta/120)), "units"))

        row = 0
        if nombre_prov:
            ttk.Label(frame,
                      text=f"Proveedor: {nombre_prov}" + (f"  |  Contacto: {contacto_prov}" if contacto_prov else ""),
                      foreground=AZUL_MEDIO,
                      font=('Helvetica', 9, 'italic')).grid(
                row=row, column=0, columnspan=2, sticky=tk.W, pady=(0,8))
        row += 1

        # MEJORA 1: indicador del PDF de cotización adjunto
        if self.cot_pdf_path and os.path.isfile(self.cot_pdf_path):
            cot_info = f"📎 PDF cotización adjunto: {os.path.basename(self.cot_pdf_path)}"
            cot_color = VERDE_OK
        elif self.cot_pdf_path:
            cot_info  = f"⚠ PDF cotización no encontrado: {os.path.basename(self.cot_pdf_path)}"
            cot_color = NARANJA_WARN
        else:
            cot_info  = "ℹ Sin PDF de cotización adjunto"
            cot_color = "#888888"

        ttk.Label(frame, text=cot_info, foreground=cot_color,
                  font=('Helvetica', 8, 'italic')).grid(
            row=row, column=0, columnspan=2, sticky=tk.W, pady=(0,6))
        row += 1

        # Remitente fijo
        ttk.Label(frame, text="─── Remitente (VEF Automatización) ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')).grid(
            row=row, column=0, columnspan=2, sticky=tk.W, pady=(4,6))
        row += 1

        REMITENTE_FIJO = "soporte.ventas@vef-automatizacion.com"
        PASSWORD_FIJO  = "Brabata2323!"
        for lbl, attr, default, es_pass in [
            ("Correo remitente:", "entry_from", REMITENTE_FIJO, False),
            ("Contraseña:",       "entry_pass", PASSWORD_FIJO,  True),
        ]:
            ttk.Label(frame, text=lbl).grid(row=row, column=0, sticky=tk.W, pady=5)
            e = ttk.Entry(frame, width=40, show='*' if es_pass else '')
            e.insert(0, default); e.config(state='readonly')
            e.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
            setattr(self, attr, e); row += 1

        ttk.Label(frame, text="✔ Cuenta configurada: VEF Automatización",
                  foreground=VERDE_OK,
                  font=('Helvetica', 8)).grid(
            row=row, column=1, sticky=tk.W, padx=8); row += 1

        ttk.Label(frame, text="Servidor SMTP:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.combo_smtp = ttk.Combobox(frame, state="readonly", width=37, values=[
            "smtp.zoho.com  (puerto 587 – TLS)",
            "smtp.zoho.com  (puerto 465 – SSL)",
            "smtp.zoho.eu   (puerto 587 – TLS)",
            "smtp.zoho.eu   (puerto 465 – SSL)",
        ])
        self.combo_smtp.current(0)
        self.combo_smtp.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame, text="─── Destinatario (Proveedor) ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')).grid(
            row=row, column=0, columnspan=2, sticky=tk.W, pady=(10,6)); row += 1

        ttk.Label(frame, text="Para *:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_to = ttk.Entry(frame, width=40)
        self.entry_to.insert(0, email_prov or "")
        self.entry_to.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame,
                  text="✔ Email obtenido del registro del proveedor" if email_prov
                       else "⚠ Este proveedor no tiene email registrado",
                  foreground=VERDE_OK if email_prov else NARANJA_WARN,
                  font=('Helvetica', 8)).grid(
            row=row, column=1, sticky=tk.W, padx=8); row += 1

        ttk.Label(frame, text="CC (opcional):").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_cc = ttk.Entry(frame, width=40)
        self.entry_cc.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame, text="Asunto *:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_asunto = ttk.Entry(frame, width=40)
        self.entry_asunto.insert(0, f"Orden de Compra {numero} — {VEF_NOMBRE}")
        self.entry_asunto.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame, text="Mensaje:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_msg = scrolledtext.ScrolledText(
            frame, height=7, width=38, font=('Helvetica', 9))
        contacto_str = contacto_prov or nombre_prov or "estimado proveedor"
        adj_cot = (f"\n\nAdjunto también encontrará el PDF de la cotización de referencia: "
                   f"{os.path.basename(self.cot_pdf_path)}.") \
                  if (self.cot_pdf_path and os.path.isfile(self.cot_pdf_path)) else ""
        self.text_msg.insert('1.0',
            f"Estimado/a {contacto_str},\n\n"
            f"Por medio del presente adjuntamos la Orden de Compra {numero} "
            f"emitida por {VEF_NOMBRE}.{adj_cot}\n\n"
            f"Le pedimos confirmar la recepción y disponibilidad de los materiales "
            f"indicados en el documento adjunto.\n\n"
            f"Quedamos en espera de su confirmación.\n\n"
            f"Atentamente,\n{VEF_NOMBRE}\n"
            f"Tel: {VEF_TELEFONO}\n"
            f"Correo: {VEF_CORREO}")
        self.text_msg.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Separator(frame, orient='horizontal').grid(
            row=row, column=0, columnspan=2, sticky=tk.EW, pady=10); row += 1

        btn_frame = ttk.Frame(frame)
        btn_frame.grid(row=row, column=0, columnspan=2, pady=(4, 16))
        tk.Button(btn_frame,
                  text="  ✉   ENVIAR ORDEN DE COMPRA   ",
                  command=self._enviar,
                  bg=AZUL_MEDIO, fg=BLANCO,
                  font=('Helvetica', 11, 'bold'),
                  relief="flat", cursor="hand2",
                  activebackground=AZUL_CLARO,
                  activeforeground=BLANCO,
                  padx=18, pady=10).pack(side=tk.LEFT, padx=8)
        tk.Button(btn_frame,
                  text="✖  Cancelar",
                  command=self.destroy,
                  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                  font=('Helvetica', 9),
                  relief="flat", cursor="hand2",
                  activebackground="#E0E0E0",
                  padx=10, pady=10).pack(side=tk.LEFT, padx=4)

    def _enviar(self):
        self.entry_from.config(state='normal')
        self.entry_pass.config(state='normal')
        remitente = self.entry_from.get().strip()
        password  = self.entry_pass.get().strip()
        self.entry_from.config(state='readonly')
        self.entry_pass.config(state='readonly')

        dest    = self.entry_to.get().strip()
        cc      = self.entry_cc.get().strip()
        asunto  = self.entry_asunto.get().strip()
        mensaje = self.text_msg.get('1.0', tk.END).strip()
        smtp_sel= self.combo_smtp.get()

        if not all([remitente, password, dest, asunto]):
            messagebox.showerror("Campos incompletos",
                                 "Destinatario y asunto son obligatorios."); return

        use_ssl   = "465" in smtp_sel
        smtp_host = smtp_sel.split()[0]
        smtp_port = 465 if use_ssl else 587

        try:
            msg = MIMEMultipart()
            msg['From']    = remitente
            msg['To']      = dest
            msg['Subject'] = asunto
            if cc: msg['Cc'] = cc
            msg.attach(MIMEText(mensaje, 'plain', 'utf-8'))

            # Adjunto 1: PDF de la Orden de Compra
            with open(self.pdf_path, "rb") as f:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition',
                                f'attachment; filename="{os.path.basename(self.pdf_path)}"')
                msg.attach(part)

            # MEJORA 1: Adjunto 2 — PDF de cotización de referencia (si existe)
            if self.cot_pdf_path and os.path.isfile(self.cot_pdf_path):
                with open(self.cot_pdf_path, "rb") as f:
                    part2 = MIMEBase('application', 'octet-stream')
                    part2.set_payload(f.read())
                    encoders.encode_base64(part2)
                    part2.add_header('Content-Disposition',
                                     f'attachment; filename="Cotizacion_{os.path.basename(self.cot_pdf_path)}"')
                    msg.attach(part2)

            recipients = [dest] + ([cc] if cc else [])
            if use_ssl:
                import ssl
                ctx = ssl.create_default_context()
                with smtplib.SMTP_SSL(smtp_host, smtp_port, context=ctx) as server:
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())
            else:
                with smtplib.SMTP(smtp_host, smtp_port) as server:
                    server.ehlo(); server.starttls(); server.ehlo()
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())

            adj_info = ""
            if self.cot_pdf_path and os.path.isfile(self.cot_pdf_path):
                adj_info = f"\n📎 + PDF cotización: {os.path.basename(self.cot_pdf_path)}"
            messagebox.showinfo("✔ Correo enviado",
                                f"Orden enviada correctamente a:\n{dest}"
                                + (f"\nCC: {cc}" if cc else "")
                                + adj_info)
            self.destroy()
        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error de autenticación",
                                 "Verifica usuario y contraseña Zoho.")
        except Exception as e:
            messagebox.showerror("Error al enviar", str(e))


# ──────────────────── DIÁLOGO EDITAR COTIZACIÓN ──────────────────────────────
class EditarCotizacionDialog(tk.Toplevel):
    def __init__(self, parent, cot_id):
        super().__init__(parent)
        self.parent  = parent
        self.cot_id  = cot_id
        self.db      = Database()
        self.items   = []
        self.title("Modificar Cotización")
        self.geometry("880x760")
        self.configure(bg=GRIS_CLARO)
        self._load_data()
        self._build()
        self._populate()

    def _load_data(self):
        self.db.connect()
        self.db.execute('''
            SELECT c.id, c.numero_cotizacion, c.fecha_emision, c.validez_hasta,
                   c.alcance_tecnico, c.notas_importantes, c.comentarios_generales,
                   c.servicio_postventa, c.condiciones_entrega, c.condiciones_pago,
                   c.garantia, c.responsabilidad, c.total, c.estatus,
                   COALESCE(c.moneda,'USD'), c.validez, c.fuerza_mayor, c.ley_aplicable,
                   c.proyecto_id,
                   p.nombre AS proy_nombre, cl.nombre AS cli_nombre
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id  = cl.id
            WHERE c.id = ?
        ''', (self.cot_id,))
        self.data = self.db.fetchone()

        self.db.execute('''
            SELECT id, descripcion, cantidad, precio_unitario, total
            FROM items_cotizacion WHERE cotizacion_id = ? ORDER BY id
        ''', (self.cot_id,))
        self.items_db = self.db.fetchall()

        self.db.execute('''
            SELECT p.id, p.nombre, cl.nombre FROM proyectos p
            JOIN clientes cl ON p.cliente_id = cl.id ORDER BY p.nombre
        ''')
        self.proyectos = self.db.fetchall()
        self.db.close()

        for it in self.items_db:
            self.items.append((it[1], it[2], it[3], it[4]))

    def _build(self):
        hdr = tk.Frame(self, bg=AZUL_MEDIO, height=44)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(
            hdr,
            text=f"  ✏️  Modificar Cotización  —  {self.data[1]}",
            bg=AZUL_MEDIO, fg=BLANCO,
            font=('Helvetica', 12, 'bold')).pack(side=tk.LEFT, pady=10)

        outer = tk.Frame(self, bg=GRIS_CLARO)
        outer.pack(fill=tk.BOTH, expand=True)
        cv = tk.Canvas(outer, bg=GRIS_CLARO, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        f = ttk.Frame(cv, padding=14)
        fid = cv.create_window((0, 0), window=f, anchor="nw")
        f.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfig(fid, width=e.width))
        cv.bind_all("<MouseWheel>",
                    lambda e: cv.yview_scroll(int(-1*(e.delta/120)), "units"))
        self.sf = f
        pad = dict(pady=5, padx=8)

        ttk.Label(f, text="Proyecto *").grid(row=0, column=0, sticky=tk.W, **pad)
        self.combo_proyecto = ttk.Combobox(f, state="readonly", width=60)
        self.combo_proyecto['values'] = [
            f"{p[0]} – {p[1]}  (Cliente: {p[2]})" for p in self.proyectos]
        self.combo_proyecto.grid(row=0, column=1, **pad)

        ttk.Label(f, text="Moneda *").grid(row=1, column=0, sticky=tk.W, **pad)
        mf = ttk.Frame(f); mf.grid(row=1, column=1, sticky=tk.W, **pad)
        self.moneda_var = tk.StringVar(value="USD")
        tk.Radiobutton(mf, text="USD  (Dólares)",   variable=self.moneda_var,
                       value="USD",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'), activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT, padx=(0, 20))
        tk.Radiobutton(mf, text="MXN  (Pesos MXN)", variable=self.moneda_var,
                       value="MXN",  bg=GRIS_CLARO, fg=GRIS_TEXTO,
                       font=('Helvetica', 10, 'bold'), activebackground=GRIS_CLARO,
                       command=self._recalc).pack(side=tk.LEFT)

        text_fields = [
            ("Alcance Técnico *",       "text_alcance",     5),
            ("Notas Importantes",       "text_notas",       3),
            ("Comentarios Generales",   "text_comentarios", 4),
            ("Servicio Postventa",      "text_postventa",   3),
            ("Condic. Entrega y Pago",  "text_entrega",     4),
            ("Garantía",                "text_garantia",    5),
            ("Validez",                 "text_validez",     2),
            ("Fuerza Mayor",            "text_fuerza",      3),
            ("Ley Aplicable",           "text_ley",         2),
        ]
        for i, (lbl, attr, h) in enumerate(text_fields, 2):
            ttk.Label(f, text=lbl).grid(row=i, column=0, sticky=tk.NW, **pad)
            w = scrolledtext.ScrolledText(f, width=65, height=h, font=('Helvetica', 9))
            w.grid(row=i, column=1, **pad)
            setattr(self, attr, w)

        base = len(text_fields) + 2

        items_lf = ttk.LabelFrame(f, text="Partidas / Items", padding=8)
        items_lf.grid(row=base, column=0, columnspan=2, sticky=tk.EW, **pad)
        self.tree_items = make_treeview(items_lf,
            columns=('desc','cant','pu','total'),
            headings=('Descripción','Cantidad','P. Unitario','Total'),
            widths=(340, 70, 120, 120), height=5)

        ibf = ttk.Frame(f)
        ibf.grid(row=base+1, column=0, columnspan=2, pady=4)
        make_button(ibf, "➕ Agregar Partida",  self._agregar_item,  primary=True).pack(side=tk.LEFT, padx=4)
        make_button(ibf, "🗑 Eliminar Partida", self._eliminar_item).pack(side=tk.LEFT, padx=4)

        self.lbl_total = ttk.Label(f, text="Total:  $0.00 USD",
                                    font=('Helvetica', 13, 'bold'),
                                    foreground=AZUL_OSCURO)
        self.lbl_total.grid(row=base+2, column=0, columnspan=2, pady=10)

        bf = ttk.Frame(f)
        bf.grid(row=base+3, column=0, columnspan=2, pady=14)
        make_button(bf, "💾  Guardar Cambios", self._guardar, primary=True).pack(side=tk.LEFT, padx=6)
        make_button(bf, "✖  Cancelar",         self.destroy).pack(side=tk.LEFT, padx=6)

    def _populate(self):
        d = self.data
        for idx, p in enumerate(self.proyectos):
            if p[0] == d[18]:
                self.combo_proyecto.current(idx)
                break

        self.moneda_var.set(d[14] or "USD")

        mapping = [
            ("text_alcance",     d[4]),
            ("text_notas",       d[5]),
            ("text_comentarios", d[6]),
            ("text_postventa",   d[7]),
            ("text_entrega",     d[8]),
            ("text_garantia",    d[10]),
            ("text_validez",     d[15]),
            ("text_fuerza",      d[16]),
            ("text_ley",         d[17]),
        ]
        for attr, val in mapping:
            w = getattr(self, attr)
            w.delete('1.0', tk.END)
            if val: w.insert('1.0', val)

        moneda = d[14] or "USD"
        sym = "$" if moneda == "USD" else "MX$"
        for it in self.items:
            self.tree_items.insert('', tk.END,
                values=(it[0], it[1],
                        f"{sym}{it[2]:,.2f}",
                        f"{sym}{it[3]:,.2f}"))
        self._recalc()

    def _agregar_item(self):
        ItemDialog(self)

    def adicionar_item(self, desc, cant, pu, total):
        moneda = self.moneda_var.get()
        sym = "$" if moneda == "USD" else "MX$"
        self.items.append((desc, cant, pu, total))
        self.tree_items.insert('', tk.END,
            values=(desc, cant, f"{sym}{pu:,.2f}", f"{sym}{total:,.2f}"))
        self._recalc()

    def _eliminar_item(self):
        sel = self.tree_items.selection()
        if not sel: return
        v = self.tree_items.item(sel[0])['values']
        for it in self.items:
            if str(it[0]) == str(v[0]):
                self.items.remove(it); break
        self.tree_items.delete(sel[0])
        self._recalc()

    def _recalc(self):
        total  = sum(i[3] for i in self.items)
        moneda = self.moneda_var.get()
        sym    = "$" if moneda == "USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")
        for row_id in self.tree_items.get_children():
            v = self.tree_items.item(row_id)['values']
            try:
                pu_v  = float(str(v[2]).replace('MX$','').replace('$','').replace(',',''))
                tot_v = float(str(v[3]).replace('MX$','').replace('$','').replace(',',''))
                self.tree_items.item(row_id, values=(
                    v[0], v[1], f"{sym}{pu_v:,.2f}", f"{sym}{tot_v:,.2f}"))
            except Exception:
                pass

    def _guardar(self):
        ps = self.combo_proyecto.get()
        if not ps:
            messagebox.showerror("Campo requerido", "Seleccione un proyecto."); return
        pid    = int(ps.split(' – ')[0])
        moneda = self.moneda_var.get()

        def txt(attr):
            return getattr(self, attr).get('1.0', tk.END).strip()

        alcance = txt('text_alcance')
        if not alcance:
            messagebox.showerror("Campo requerido", "El alcance técnico es obligatorio."); return

        total = sum(i[3] for i in self.items)

        self.db.connect()
        self.db.execute('''
            UPDATE cotizaciones SET
                proyecto_id           = ?,
                alcance_tecnico       = ?,
                notas_importantes     = ?,
                comentarios_generales = ?,
                servicio_postventa    = ?,
                condiciones_entrega   = ?,
                garantia              = ?,
                validez               = ?,
                fuerza_mayor          = ?,
                ley_aplicable         = ?,
                total  = ?,
                moneda = ?
            WHERE id = ?
        ''', (
            pid,
            alcance,
            txt('text_notas'),
            txt('text_comentarios'),
            txt('text_postventa'),
            txt('text_entrega'),
            txt('text_garantia'),
            txt('text_validez'),
            txt('text_fuerza'),
            txt('text_ley'),
            total, moneda,
            self.cot_id
        ))

        self.db.execute("DELETE FROM items_cotizacion WHERE cotizacion_id = ?",
                        (self.cot_id,))
        for it in self.items:
            self.db.execute('''
                INSERT INTO items_cotizacion
                    (cotizacion_id, descripcion, cantidad, precio_unitario, total)
                VALUES (?, ?, ?, ?, ?)
            ''', (self.cot_id, it[0], it[1], it[2], it[3]))

        self.db.commit(); self.db.close()
        messagebox.showinfo("✔ Guardado",
                            f"Cotización {self.data[1]} actualizada correctamente.")
        self.parent.refresh_list()
        self.destroy()


# ──────────────────────── MAIN ───────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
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
from reportlab.lib.enums import TA_CENTER, TA_RIGHT, TA_LEFT, TA_JUSTIFY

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
        CREATE TABLE IF NOT EXISTS reportes_servicio (
            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
            numero_reporte      TEXT UNIQUE,
            fecha               TEXT,
            hora_inicio         TEXT,
            hora_termino        TEXT,
            empresa             TEXT,
            contacto            TEXT,
            telefono_cliente    TEXT,
            correo_cliente      TEXT,
            direccion           TEXT,
            tipo_equipo         TEXT,
            marca               TEXT,
            modelo              TEXT,
            numero_serie        TEXT,
            ubicacion_fisica    TEXT,
            srv_preventivo      INTEGER DEFAULT 0,
            srv_correctivo      INTEGER DEFAULT 0,
            srv_instalacion     INTEGER DEFAULT 0,
            srv_garantia        INTEGER DEFAULT 0,
            srv_diagnostico     INTEGER DEFAULT 0,
            srv_retiro          INTEGER DEFAULT 0,
            descripcion_problema TEXT,
            trabajos_realizados  TEXT,
            observaciones        TEXT,
            est_finalizado      INTEGER DEFAULT 0,
            est_pendiente       INTEGER DEFAULT 0,
            est_no_procede      INTEGER DEFAULT 0,
            est_autorizacion    INTEGER DEFAULT 0,
            nombre_tecnico      TEXT,
            subtotal            REAL DEFAULT 0,
            iva                 REAL DEFAULT 0,
            total               REAL DEFAULT 0,
            created_at          TEXT DEFAULT (datetime('now','localtime'))
        );
        CREATE TABLE IF NOT EXISTS rst_materiales (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            reporte_id      INTEGER NOT NULL,
            cantidad        REAL,
            descripcion     TEXT,
            numero_parte    TEXT,
            precio_unit     REAL,
            total           REAL,
            FOREIGN KEY (reporte_id) REFERENCES reportes_servicio(id)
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
    add_col("ordenes_compra", "archivo",          "TEXT")
    add_col("ordenes_compra", "archivo_oc",        "TEXT")
    add_col("ordenes_compra", "archivo_factura",   "TEXT")
    add_col("facturas",       "archivo",           "TEXT")
    add_col("facturas",       "archivo_factura_pdf","TEXT")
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
        CREATE TABLE IF NOT EXISTS reportes_servicio (
            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
            numero_reporte      TEXT UNIQUE,
            fecha               TEXT,
            hora_inicio         TEXT,
            hora_termino        TEXT,
            empresa             TEXT,
            contacto            TEXT,
            telefono_cliente    TEXT,
            correo_cliente      TEXT,
            direccion           TEXT,
            tipo_equipo         TEXT,
            marca               TEXT,
            modelo              TEXT,
            numero_serie        TEXT,
            ubicacion_fisica    TEXT,
            srv_preventivo      INTEGER DEFAULT 0,
            srv_correctivo      INTEGER DEFAULT 0,
            srv_instalacion     INTEGER DEFAULT 0,
            srv_garantia        INTEGER DEFAULT 0,
            srv_diagnostico     INTEGER DEFAULT 0,
            srv_retiro          INTEGER DEFAULT 0,
            descripcion_problema TEXT,
            trabajos_realizados  TEXT,
            observaciones        TEXT,
            est_finalizado      INTEGER DEFAULT 0,
            est_pendiente       INTEGER DEFAULT 0,
            est_no_procede      INTEGER DEFAULT 0,
            est_autorizacion    INTEGER DEFAULT 0,
            nombre_tecnico      TEXT,
            subtotal            REAL DEFAULT 0,
            iva                 REAL DEFAULT 0,
            total               REAL DEFAULT 0,
            created_at          TEXT DEFAULT (datetime('now','localtime'))
        );
        CREATE TABLE IF NOT EXISTS rst_materiales (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            reporte_id      INTEGER NOT NULL,
            cantidad        REAL,
            descripcion     TEXT,
            numero_parte    TEXT,
            precio_unit     REAL,
            total           REAL,
            FOREIGN KEY (reporte_id) REFERENCES reportes_servicio(id)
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
    s_footer  = styles_dict['footer']
    s_contact = styles_dict['contact']
    story.append(Spacer(1, 14))
    story.append(HRFlowable(width="100%", thickness=1, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))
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

    doc = SimpleDocTemplate(pdf_path, pagesize=A4,
        rightMargin=1.8*cm, leftMargin=1.8*cm,
        topMargin=2*cm, bottomMargin=2*cm)

    RL_AZUL      = colors.HexColor("#0D2B55")
    RL_AZUL_MED  = colors.HexColor("#1A4A8A")
    RL_AZUL_SUV  = colors.HexColor("#D6E4F7")
    RL_GRIS      = colors.HexColor("#F4F6FA")
    RL_GRIS_BORD = colors.HexColor("#CCCCCC")
    RL_BLANCO    = colors.white

    styles = getSampleStyleSheet()
    def pstyle(name, parent='Normal', **kw):
        return ParagraphStyle(name, parent=styles[parent], **kw)

    s_titulo    = pstyle('Titulo',  fontSize=22, textColor=RL_BLANCO, alignment=TA_CENTER, fontName='Helvetica-Bold', spaceAfter=4)
    s_subtitulo = pstyle('Sub',     fontSize=10, textColor=RL_BLANCO, alignment=TA_CENTER, fontName='Helvetica', spaceAfter=2)
    s_section   = pstyle('Section', fontSize=11, textColor=RL_AZUL,   fontName='Helvetica-Bold', spaceBefore=10, spaceAfter=4)
    s_body      = pstyle('Body',    fontSize=9,  textColor=colors.HexColor("#333333"), fontName='Helvetica', spaceAfter=3, leading=13)
    s_bold      = pstyle('Bold',    fontSize=9,  textColor=colors.HexColor("#333333"), fontName='Helvetica-Bold')
    s_total     = pstyle('Total',   fontSize=13, textColor=RL_BLANCO, fontName='Helvetica-Bold', alignment=TA_RIGHT)
    s_footer    = pstyle('Footer',  fontSize=8,  textColor=colors.grey, alignment=TA_CENTER)
    s_contact   = pstyle('Contact', fontSize=9,  textColor=RL_BLANCO, fontName='Helvetica-Bold', alignment=TA_CENTER)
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
            inner.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),('LEFTPADDING',(0,0),(-1,-1),0)]))
            header_data = [[logo_img, inner]]
            col_w = [5.4*cm, 12.2*cm]
            tbl_style = TableStyle([('BACKGROUND',(0,0),(0,-1),RL_BLANCO),('ALIGN',(0,0),(0,-1),'CENTER'),('VALIGN',(0,0),(0,-1),'MIDDLE'),('BACKGROUND',(1,0),(1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),('LEFTPADDING',(0,0),(0,-1),8),('LEFTPADDING',(1,0),(1,-1),14),('RIGHTPADDING',(0,0),(-1,-1),8),('BOX',(0,0),(-1,-1),0,RL_AZUL)])
            header_table = Table(header_data, colWidths=col_w)
            header_table.setStyle(tbl_style)
        except Exception:
            logo_disponible = False
    if not logo_disponible:
        header_table = Table(texto_cot_col, colWidths=[17.6*cm])
        header_table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),('LEFTPADDING',(0,0),(-1,-1),14),('RIGHTPADDING',(0,0),(-1,-1),14)]))

    story.append(header_table)
    story.append(Spacer(1, 14))
    story.append(Paragraph("Información del Cliente", s_section))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    cliente_data = [
        [Paragraph("<b>Empresa:</b>",s_body),Paragraph(cab[15] or "—",s_body),Paragraph("<b>Contacto:</b>",s_body),Paragraph(cab[16] or "—",s_body)],
        [Paragraph("<b>Dirección:</b>",s_body),Paragraph(cab[17] or "—",s_body),Paragraph("<b>Email:</b>",s_body),Paragraph(cab[18] or "—",s_body)],
        [Paragraph("<b>Teléfono:</b>",s_body),Paragraph(cab[19] or "—",s_body),Paragraph("",s_body),Paragraph("",s_body)],
    ]
    cl_table = Table(cliente_data, colWidths=[3*cm,5.8*cm,3*cm,5.8*cm])
    cl_table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_GRIS),('BOX',(0,0),(-1,-1),0.5,RL_GRIS_BORD),('INNERGRID',(0,0),(-1,-1),0.3,RL_GRIS_BORD),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6)]))
    story.append(cl_table)
    story.append(Spacer(1, 12))

    if cab[4]:
        story.append(Paragraph("Alcance Técnico", s_section))
        story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
        story.append(Spacer(1, 4))
        story.append(Paragraph(cab[4].replace('\n','<br/>'), s_body))
        story.append(Spacer(1, 10))

    moneda_cot = cab[20] if len(cab) > 20 else "USD"
    sym_cot    = "$" if moneda_cot == "USD" else "MX$"

    story.append(Paragraph("Detalle de Partidas / Precios", s_section))
    story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
    story.append(Spacer(1, 6))

    item_header = [Paragraph("<b>Descripción</b>",s_bold),Paragraph("<b>Cant.</b>",s_bold),Paragraph("<b>P. Unitario</b>",s_bold),Paragraph(f"<b>Total {moneda_cot}</b>",s_bold)]
    item_rows = [item_header]
    subtotal = 0
    for it in items:
        item_rows.append([Paragraph(str(it[0]),s_body),Paragraph(str(it[1]),s_body),Paragraph(f"{sym_cot}{it[2]:,.2f}",s_body),Paragraph(f"{sym_cot}{it[3]:,.2f}",s_body)])
        subtotal += it[3]
    if not items:
        item_rows.append([Paragraph("Sin partidas registradas",s_body),"","",""])

    items_table = Table(item_rows, colWidths=[9.6*cm,2*cm,3*cm,3*cm])
    row_colors = [('BACKGROUND',(0,0),(-1,0),RL_AZUL_MED),('TEXTCOLOR',(0,0),(-1,0),RL_BLANCO),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('BOX',(0,0),(-1,-1),0.5,RL_GRIS_BORD),('INNERGRID',(0,0),(-1,-1),0.3,RL_GRIS_BORD),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),6),('ALIGN',(1,1),(-1,-1),'CENTER'),('ALIGN',(2,1),(-1,-1),'RIGHT'),('ALIGN',(3,1),(-1,-1),'RIGHT')]
    for i in range(1, len(item_rows)):
        row_colors.append(('BACKGROUND',(0,i),(-1,i),RL_AZUL_SUV if i%2==1 else RL_BLANCO))
    items_table.setStyle(TableStyle(row_colors))
    story.append(items_table)
    story.append(Spacer(1, 6))

    total_val = cab[12] or subtotal
    total_data = [[Paragraph(f"TOTAL GENERAL:  {sym_cot}{total_val:,.2f} {moneda_cot}", s_total)]]
    total_table = Table(total_data, colWidths=[17.6*cm])
    total_table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),14)]))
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
            cond_rows.append([Paragraph(titulo,s_bold),Paragraph(str(valor).replace('\n','<br/>'),s_body)])
    if cond_rows:
        story.append(Paragraph("Términos y Condiciones", s_section))
        story.append(HRFlowable(width="100%", thickness=1.5, color=RL_AZUL_MED))
        story.append(Spacer(1, 6))
        cond_table = Table(cond_rows, colWidths=[4.8*cm,12.8*cm])
        cond_table.setStyle(TableStyle([('BACKGROUND',(0,0),(0,-1),RL_AZUL_SUV),('BOX',(0,0),(-1,-1),0.5,RL_GRIS_BORD),('INNERGRID',(0,0),(-1,-1),0.3,RL_GRIS_BORD),('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6),('LEFTPADDING',(0,0),(-1,-1),7),('VALIGN',(0,0),(-1,-1),'TOP')]))
        story.append(cond_table)

    _pie_vef(story, styles_dict, RL_AZUL_MED)
    page_w, page_h = A4

    def _draw_watermark(canvas_obj, doc_obj):
        if not (LOGO_PATH and os.path.isfile(LOGO_PATH)): return
        try:
            from reportlab.lib.utils import ImageReader
            canvas_obj.saveState()
            img_reader = ImageReader(LOGO_PATH)
            iw, ih = img_reader.getSize()
            max_wm = 12*cm
            scale  = min(max_wm/iw, max_wm/ih)
            wm_w, wm_h = iw*scale, ih*scale
            canvas_obj.setFillAlpha(0.12); canvas_obj.setStrokeAlpha(0.12)
            canvas_obj.drawImage(img_reader,(page_w-wm_w)/2,(page_h-wm_h)/2,width=wm_w,height=wm_h,preserveAspectRatio=True,mask='auto')
            canvas_obj.restoreState()
        except Exception: pass

    doc.build(story, onFirstPage=_draw_watermark, onLaterPages=_draw_watermark)


# ──────────────────────── TEMA VISUAL AZUL ───────────────────────────────────
def aplicar_tema(app):
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("TNotebook",       background=AZUL_OSCURO, borderwidth=0)
    style.configure("TNotebook.Tab",   background=AZUL_MEDIO, foreground=BLANCO, padding=[16,6], font=('Helvetica',10,'bold'))
    style.map("TNotebook.Tab",         background=[("selected",AZUL_CLARO),("active",AZUL_CLARO)], foreground=[("selected",BLANCO)])
    style.configure("TFrame",          background=GRIS_CLARO)
    style.configure("TLabelframe",     background=GRIS_CLARO, relief="flat", bordercolor=AZUL_MEDIO, labelmargins=6)
    style.configure("TLabelframe.Label", foreground=AZUL_OSCURO, background=GRIS_CLARO, font=('Helvetica',10,'bold'))
    style.configure("TLabel",          background=GRIS_CLARO, foreground=GRIS_TEXTO, font=('Helvetica',9))
    style.configure("TEntry",          fieldbackground=BLANCO, foreground=GRIS_TEXTO, padding=4)
    style.configure("Primary.TButton", background=AZUL_MEDIO, foreground=BLANCO, font=('Helvetica',9,'bold'), padding=[10,5], relief="flat", borderwidth=0)
    style.map("Primary.TButton",       background=[("active",AZUL_CLARO),("pressed",AZUL_OSCURO)])
    style.configure("TButton",         background=AZUL_SUAVE, foreground=AZUL_OSCURO, font=('Helvetica',9), padding=[8,4], relief="flat", borderwidth=0)
    style.map("TButton",               background=[("active","#B8D0EE"),("pressed",AZUL_SUAVE)])
    style.configure("Treeview",        background=BLANCO, foreground=GRIS_TEXTO, rowheight=26, fieldbackground=BLANCO, font=('Helvetica',9))
    style.configure("Treeview.Heading",background=AZUL_OSCURO, foreground=BLANCO, font=('Helvetica',9,'bold'), relief="flat")
    style.map("Treeview",              background=[("selected",AZUL_CLARO)], foreground=[("selected",BLANCO)])
    style.map("Treeview.Heading",      background=[("active",AZUL_CLARO)])
    style.configure("TCombobox",       fieldbackground=BLANCO, padding=4)
    style.configure("TScrollbar",      background=AZUL_SUAVE, troughcolor=GRIS_CLARO, arrowcolor=AZUL_MEDIO, borderwidth=0)
    app.configure(bg=AZUL_OSCURO)


def make_button(parent, text, command, primary=False, **kw):
    style = "Primary.TButton" if primary else "TButton"
    return ttk.Button(parent, text=text, command=command, style=style, **kw)


def make_treeview(parent, columns, headings, widths, height=12):
    frame = ttk.Frame(parent)
    tree  = ttk.Treeview(frame, columns=columns, show='headings', height=height)
    for col, heading, width in zip(columns, headings, widths):
        tree.heading(col, text=heading)
        tree.column(col, width=width, anchor=tk.CENTER if width < 100 else tk.W)
    sb = ttk.Scrollbar(frame, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    sb.pack(side=tk.RIGHT, fill=tk.Y)
    frame.pack(fill=tk.BOTH, expand=True)
    return tree


def make_contact_bar(parent):
    bar = tk.Frame(parent, bg=AZUL_OSCURO, pady=4)
    tk.Label(bar, text="📞", bg=AZUL_OSCURO, fg=BLANCO, font=('Helvetica',11)).pack(side=tk.LEFT, padx=(14,2))
    tk.Label(bar, text=VEF_TELEFONO, bg=AZUL_OSCURO, fg="#90E0FF", font=('Helvetica',10,'bold')).pack(side=tk.LEFT, padx=(0,18))
    tk.Label(bar, text="│", bg=AZUL_OSCURO, fg="#4A6A9A", font=('Helvetica',12)).pack(side=tk.LEFT, padx=4)
    tk.Label(bar, text="✉", bg=AZUL_OSCURO, fg=BLANCO, font=('Helvetica',11)).pack(side=tk.LEFT, padx=(10,2))
    tk.Label(bar, text=VEF_CORREO, bg=AZUL_OSCURO, fg="#90E0FF", font=('Helvetica',10,'bold')).pack(side=tk.LEFT, padx=(0,18))
    tk.Label(bar, text="│", bg=AZUL_OSCURO, fg="#4A6A9A", font=('Helvetica',12)).pack(side=tk.LEFT, padx=4)
    tk.Label(bar, text=f"● {VEF_NOMBRE}", bg=AZUL_OSCURO, fg="#AAAACC", font=('Helvetica',9)).pack(side=tk.RIGHT, padx=14)
    return bar


# ════════════════════════════════════════════════════════════════════════════════
#  PÁGINA REPORTE DE SERVICIO TÉCNICO (RST)
# ════════════════════════════════════════════════════════════════════════════════
class ReporteServicioPage(ttk.Frame):
    """Pestaña completa de Reporte de Servicio Técnico."""

    def __init__(self, parent, app):
        super().__init__(parent)
        self.app         = app
        self._materiales = []
        self._reporte_id = None
        self._clientes   = []   # lista de tuplas (id, nombre, contacto, tel, email, dir)
        self._build_ui()
        self._nuevo_numero()
        self._cargar_clientes()

    # ──────────────────────── UI PRINCIPAL ───────────────────────────────────
    def _build_ui(self):
        # Barra superior
        bar = tk.Frame(self, bg=AZUL_OSCURO, pady=6)
        bar.pack(fill="x")
        botones = [
            ("🆕  Nuevo",        self._nuevo,          AZUL_CLARO),
            ("💾  Guardar",      self._guardar,         VERDE_OK),
            ("✏️  Modificar",    self._modificar,       "#2980B9"),
            ("🖨️  Generar PDF",  self._generar_pdf,    AZUL_MEDIO),
            ("✉️  Enviar Correo", self._enviar_correo,  "#8E44AD"),
            ("📂  Historial",    self._ver_historial,   "#555555"),
        ]
        for txt, cmd, bg in botones:
            tk.Button(bar, text=txt, command=cmd,
                      bg=bg, fg=BLANCO, font=("Segoe UI",10,"bold"),
                      padx=12, pady=4, relief="flat", cursor="hand2",
                      activebackground=AZUL_CLARO, activeforeground=BLANCO
                      ).pack(side="left", padx=5)

        # Canvas con scroll
        canvas = tk.Canvas(self, highlightthickness=0, bg=GRIS_CLARO)
        vsb    = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self.form = tk.Frame(canvas, bg=GRIS_CLARO, padx=18, pady=10)
        win_id = canvas.create_window((0,0), window=self.form, anchor="nw")

        def _on_configure(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(win_id, width=e.width)

        self.form.bind("<Configure>", _on_configure)
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win_id, width=e.width))
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(-1*(e.delta//120),"units"))

        self._build_form()

    def _sec(self, texto):
        fr = tk.Frame(self.form, bg=AZUL_OSCURO, pady=5)
        fr.pack(fill="x", pady=(14, 4))
        tk.Label(fr, text=texto, font=("Segoe UI",11,"bold"),
                 bg=AZUL_OSCURO, fg=BLANCO, padx=12).pack(anchor="w")

    def _row(self, parent, label, var=None, readonly=False):
        r = tk.Frame(parent, bg=GRIS_CLARO)
        r.pack(fill="x", pady=2)
        tk.Label(r, text=label, font=("Segoe UI",9), bg=GRIS_CLARO,
                 fg=GRIS_TEXTO, width=24, anchor="w").pack(side="left")
        if var is not None:
            state = "readonly" if readonly else "normal"
            e = ttk.Entry(r, textvariable=var, font=("Segoe UI",9), state=state)
            e.pack(side="left", fill="x", expand=True, padx=(0,10))
            return e
        return r

    def _txt(self, height=5):
        t = scrolledtext.ScrolledText(
            self.form, height=height, font=("Segoe UI",9), wrap="word",
            relief="flat", bd=1, highlightthickness=1,
            highlightcolor=AZUL_CLARO, highlightbackground="#cccccc")
        t.pack(fill="x", padx=4, pady=4)
        return t

    # ──────────────────────── CLIENTES ───────────────────────────────────────
    def _cargar_clientes(self):
        """Carga la lista de clientes registrados en el sistema."""
        conn = sqlite3.connect(DB_NAME)
        cur  = conn.cursor()
        cur.execute("SELECT id,nombre,contacto,telefono,email,direccion FROM clientes ORDER BY nombre")
        self._clientes = cur.fetchall()
        conn.close()
        # Actualizar valores del combobox
        nombres = [f"{c[0]} — {c[1]}" for c in self._clientes]
        if hasattr(self, 'combo_cliente'):
            self.combo_cliente['values'] = nombres

    def _on_cliente_select(self, event=None):
        """Autocompleta los campos del cliente al seleccionar del combo."""
        sel = self.combo_cliente.get()
        if not sel:
            return
        try:
            cid = int(sel.split(" — ")[0])
        except (ValueError, IndexError):
            return
        cliente = next((c for c in self._clientes if c[0] == cid), None)
        if not cliente:
            return
        # id, nombre, contacto, telefono, email, direccion
        self.v_empresa.set(cliente[1]  or "")
        self.v_contacto.set(cliente[2] or "")
        self.v_tel_cli.set(cliente[3]  or "")
        self.v_correo.set(cliente[4]   or "")
        self.v_direccion.set(cliente[5] or "")

    def _build_form(self):
        # ── ENCABEZADO ───────────────────────────────────────────────────────
        self._sec("📋  ENCABEZADO DEL REPORTE")
        ef = tk.Frame(self.form, bg=GRIS_CLARO); ef.pack(fill="x")
        self.v_num     = tk.StringVar()
        self.v_fecha   = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        self.v_hinicio = tk.StringVar(value=datetime.datetime.now().strftime("%H:%M"))
        self.v_hterm   = tk.StringVar()
        self._row(ef, "No. de Reporte:", self.v_num,     readonly=True)
        self._row(ef, "Fecha:",           self.v_fecha)
        self._row(ef, "Hora de Inicio:",  self.v_hinicio)
        self._row(ef, "Hora de Término:", self.v_hterm)

        # ── 1. CLIENTE ───────────────────────────────────────────────────────
        self._sec("1.  DATOS DEL CLIENTE")

        # ── Selector de cliente registrado ───────────────────────────────────
        sel_frame = tk.Frame(self.form, bg=AZUL_SUAVE, padx=10, pady=8,
                             relief="flat", bd=1)
        sel_frame.pack(fill="x", pady=(0, 6))
        tk.Label(sel_frame, text="🔎  Buscar cliente registrado:",
                 font=("Segoe UI", 9, "bold"), bg=AZUL_SUAVE,
                 fg=AZUL_OSCURO).pack(side="left", padx=(0, 8))
        self.combo_cliente = ttk.Combobox(sel_frame, state="readonly",
                                           font=("Segoe UI", 9), width=45)
        self.combo_cliente.pack(side="left", padx=(0, 6))
        self.combo_cliente.bind("<<ComboboxSelected>>", self._on_cliente_select)
        tk.Button(sel_frame, text="🔄 Recargar clientes",
                  font=("Segoe UI", 8), bg=AZUL_MEDIO, fg=BLANCO,
                  relief="flat", cursor="hand2", padx=6,
                  command=self._cargar_clientes).pack(side="left", padx=4)
        tk.Label(sel_frame,
                 text="(Selecciona un cliente para autocompletar los datos)",
                 font=("Segoe UI", 8, "italic"), bg=AZUL_SUAVE,
                 fg="#555").pack(side="left", padx=8)

        cf = tk.Frame(self.form, bg=GRIS_CLARO); cf.pack(fill="x")
        self.v_empresa   = tk.StringVar()
        self.v_contacto  = tk.StringVar()
        self.v_tel_cli   = tk.StringVar()
        self.v_correo    = tk.StringVar()
        self.v_direccion = tk.StringVar()
        self._row(cf, "Empresa / Cliente:",      self.v_empresa)
        self._row(cf, "Contacto:",               self.v_contacto)
        self._row(cf, "Teléfono:",               self.v_tel_cli)
        self._row(cf, "Correo Electrónico:",     self.v_correo)
        self._row(cf, "Dirección del Servicio:", self.v_direccion)

        # ── 2. EQUIPO ────────────────────────────────────────────────────────
        self._sec("2.  DATOS DEL EQUIPO")
        eqf = tk.Frame(self.form, bg=GRIS_CLARO); eqf.pack(fill="x")
        self.v_tipo_eq = tk.StringVar()
        self.v_marca   = tk.StringVar()
        self.v_modelo  = tk.StringVar()
        self.v_serie   = tk.StringVar()
        self.v_ubic    = tk.StringVar()
        self._row(eqf, "Tipo de Equipo:",   self.v_tipo_eq)
        self._row(eqf, "Marca:",            self.v_marca)
        self._row(eqf, "Modelo:",           self.v_modelo)
        self._row(eqf, "Número de Serie:",  self.v_serie)
        self._row(eqf, "Ubicación Física:", self.v_ubic)

        # ── 3. TIPO DE SERVICIO ──────────────────────────────────────────────
        self._sec("3.  TIPO DE SERVICIO")
        tsf = tk.Frame(self.form, bg=GRIS_CLARO, pady=4); tsf.pack(fill="x")
        self.v_srv = {}
        for key, label in [
            ("preventivo",  "🔧  Preventivo (Mantenimiento programado)"),
            ("correctivo",  "🔨  Correctivo (Reparación por falla)"),
            ("instalacion", "⚙️   Instalación / Configuración"),
            ("garantia",    "🛡️   Garantía"),
            ("diagnostico", "🔍  Diagnóstico / Consultoría"),
            ("retiro",      "📦  Retiro / Entrega de Equipo"),
        ]:
            var = tk.IntVar()
            self.v_srv[key] = var
            tk.Checkbutton(tsf, text=label, variable=var,
                           font=("Segoe UI",10), bg=GRIS_CLARO,
                           activebackground=AZUL_SUAVE).pack(anchor="w", padx=24, pady=2)

        # ── 4. DESCRIPCIÓN DEL PROBLEMA ──────────────────────────────────────
        self._sec("4.  DESCRIPCIÓN DEL PROBLEMA  (Reportado por el Cliente)")
        self.txt_problema = self._txt(5)

        # ── 5. TRABAJOS REALIZADOS ───────────────────────────────────────────
        self._sec("5.  TRABAJOS REALIZADOS / DIAGNÓSTICO")
        self.txt_trabajos = self._txt(7)

        # ── 6. OBSERVACIONES ─────────────────────────────────────────────────
        self._sec("6.  OBSERVACIONES Y RECOMENDACIONES")
        self.txt_obs = self._txt(4)

        # ── 7. ESTATUS FINAL ─────────────────────────────────────────────────
        self._sec("7.  ESTATUS FINAL DEL SERVICIO")
        self.v_est = tk.StringVar(value="finalizado")
        estf = tk.Frame(self.form, bg=GRIS_CLARO, pady=4); estf.pack(fill="x")
        for val, label in [
            ("finalizado",   "✅  Finalizado / Resuelto (El equipo funciona con normalidad)"),
            ("pendiente",    "⏳  Pendiente de refacción (Se espera pieza para terminar)"),
            ("no_procede",   "❌  No procede / Fuera de servicio"),
            ("autorizacion", "📝  Requiere autorización (Se necesita presupuesto aprobado)"),
        ]:
            tk.Radiobutton(estf, text=label, variable=self.v_est, value=val,
                           font=("Segoe UI",10), bg=GRIS_CLARO,
                           activebackground=AZUL_SUAVE).pack(anchor="w", padx=24, pady=2)

        # ── 8. MATERIALES ────────────────────────────────────────────────────
        self._sec("8.  MATERIALES Y REFACCIONES UTILIZADAS")
        self._build_materiales()

        # ── 9. TÉCNICO ───────────────────────────────────────────────────────
        self._sec("9.  TÉCNICO RESPONSABLE")
        tf = tk.Frame(self.form, bg=GRIS_CLARO); tf.pack(fill="x")
        self.v_tecnico = tk.StringVar()
        self._row(tf, "Nombre del Técnico:", self.v_tecnico)

    # ──────────────────────── TABLA MATERIALES ───────────────────────────────
    def _build_materiales(self):
        inp = tk.Frame(self.form, bg=GRIS_CLARO, pady=4)
        inp.pack(fill="x")
        S = ("Segoe UI",9)
        self._mat_entries = []
        for lbl, w in [("Cant.", 6), ("Descripción", 28), ("No. Parte", 14), ("Precio Unit.", 10)]:
            tk.Label(inp, text=lbl, font=S, bg=GRIS_CLARO, fg=GRIS_TEXTO).pack(side="left", padx=(8,1))
            e = ttk.Entry(inp, font=S, width=w)
            e.pack(side="left", padx=(0,4))
            self._mat_entries.append(e)
        tk.Button(inp, text="➕ Agregar", font=S, bg=AZUL_CLARO, fg=BLANCO,
                  relief="flat", padx=8, cursor="hand2",
                  command=self._agregar_material).pack(side="left", padx=6)

        cols = ("cant","desc","parte","precio","total")
        hdrs = ("Cant.","Descripción","No. Parte","Precio Unit.","Total")
        widths = (55,220,120,90,90)
        self.tree_mat = ttk.Treeview(self.form, columns=cols, show="headings",
                                      height=6, selectmode="browse")
        for c, h, w in zip(cols, hdrs, widths):
            self.tree_mat.heading(c, text=h)
            self.tree_mat.column(c, width=w, anchor="center")
        self.tree_mat.pack(fill="x", padx=4)

        bf = tk.Frame(self.form, bg=GRIS_CLARO); bf.pack(fill="x", pady=4)
        tk.Button(bf, text="🗑  Eliminar seleccionado", font=("Segoe UI",9),
                  bg=ROJO_ERR, fg=BLANCO, relief="flat", padx=8, cursor="hand2",
                  command=self._eliminar_material).pack(side="left", padx=4)

        tf = tk.Frame(self.form, bg=GRIS_CLARO); tf.pack(anchor="e", padx=10)
        SB = ("Segoe UI",10,"bold")
        self.lbl_sub = tk.Label(tf, text="Subtotal:    $0.00", font=SB, bg=GRIS_CLARO, fg=GRIS_TEXTO)
        self.lbl_sub.grid(row=0, column=0, sticky="e", padx=10, pady=1)
        self.lbl_iva = tk.Label(tf, text="IVA (16%):   $0.00", font=SB, bg=GRIS_CLARO, fg=GRIS_TEXTO)
        self.lbl_iva.grid(row=1, column=0, sticky="e", padx=10, pady=1)
        self.lbl_tot = tk.Label(tf, text="TOTAL:       $0.00",
                                font=("Segoe UI",11,"bold"), bg=GRIS_CLARO, fg=AZUL_OSCURO)
        self.lbl_tot.grid(row=2, column=0, sticky="e", padx=10, pady=1)

    def _agregar_material(self):
        cant_s, desc, parte, precio_s = [e.get().strip() for e in self._mat_entries]
        if not cant_s or not desc:
            messagebox.showwarning("Dato faltante", "Ingresa al menos Cantidad y Descripción.")
            return
        try:
            cant   = float(cant_s.replace(",","."))
            precio = float(precio_s.replace(",",".").replace("$","")) if precio_s else 0.0
        except ValueError:
            messagebox.showerror("Formato incorrecto", "Cantidad y Precio deben ser números.")
            return
        total = cant * precio
        self._materiales.append(dict(cant=cant, desc=desc, parte=parte, precio=precio, total=total))
        self.tree_mat.insert("","end", values=(f"{cant:g}", desc, parte, f"${precio:,.2f}", f"${total:,.2f}"))
        for e in self._mat_entries: e.delete(0,"end")
        self._recalcular()

    def _eliminar_material(self):
        sel = self.tree_mat.selection()
        if not sel: return
        idx = self.tree_mat.index(sel[0])
        self.tree_mat.delete(sel[0])
        self._materiales.pop(idx)
        self._recalcular()

    def _recalcular(self):
        sub = sum(m["total"] for m in self._materiales)
        iva = sub * 0.16
        tot = sub + iva
        self.lbl_sub.config(text=f"Subtotal:    ${sub:,.2f}")
        self.lbl_iva.config(text=f"IVA (16%):   ${iva:,.2f}")
        self.lbl_tot.config(text=f"TOTAL:       ${tot:,.2f}")
        return sub, iva, tot

    # ──────────────────────── ACCIONES ───────────────────────────────────────
    def _nuevo_numero(self):
        conn = sqlite3.connect(DB_NAME)
        cur  = conn.cursor()
        anio = datetime.date.today().year
        cur.execute("SELECT COUNT(*) FROM reportes_servicio WHERE numero_reporte LIKE ?",
                    (f"RST-{anio}-%",))
        n = cur.fetchone()[0] + 1
        conn.close()
        self.v_num.set(f"RST-{anio}-{n:04d}")

    def _nuevo(self):
        if not messagebox.askyesno("Nuevo Reporte",
                                   "¿Descartar cambios y abrir un reporte en blanco?"):
            return
        self._reporte_id = None
        self._nuevo_numero()
        self.v_fecha.set(datetime.date.today().strftime("%d/%m/%Y"))
        self.v_hinicio.set(datetime.datetime.now().strftime("%H:%M"))
        self.v_hterm.set("")
        for v in [self.v_empresa, self.v_contacto, self.v_tel_cli, self.v_correo,
                  self.v_direccion, self.v_tipo_eq, self.v_marca, self.v_modelo,
                  self.v_serie, self.v_ubic, self.v_tecnico]:
            v.set("")
        for v in self.v_srv.values(): v.set(0)
        for t in [self.txt_problema, self.txt_trabajos, self.txt_obs]:
            t.delete("1.0","end")
        self.v_est.set("finalizado")
        self._materiales.clear()
        for item in self.tree_mat.get_children(): self.tree_mat.delete(item)
        self._recalcular()

    def _guardar(self):
        num = self.v_num.get().strip()
        if not num:
            messagebox.showwarning("Campo requerido", "El número de reporte está vacío.")
            return
        sub, iva, tot = self._recalcular()
        datos = dict(
            numero_reporte   = num,
            fecha            = self.v_fecha.get(),
            hora_inicio      = self.v_hinicio.get(),
            hora_termino     = self.v_hterm.get(),
            empresa          = self.v_empresa.get(),
            contacto         = self.v_contacto.get(),
            telefono_cliente = self.v_tel_cli.get(),
            correo_cliente   = self.v_correo.get(),
            direccion        = self.v_direccion.get(),
            tipo_equipo      = self.v_tipo_eq.get(),
            marca            = self.v_marca.get(),
            modelo           = self.v_modelo.get(),
            numero_serie     = self.v_serie.get(),
            ubicacion_fisica = self.v_ubic.get(),
            srv_preventivo   = self.v_srv["preventivo"].get(),
            srv_correctivo   = self.v_srv["correctivo"].get(),
            srv_instalacion  = self.v_srv["instalacion"].get(),
            srv_garantia     = self.v_srv["garantia"].get(),
            srv_diagnostico  = self.v_srv["diagnostico"].get(),
            srv_retiro       = self.v_srv["retiro"].get(),
            descripcion_problema = self.txt_problema.get("1.0","end").strip(),
            trabajos_realizados  = self.txt_trabajos.get("1.0","end").strip(),
            observaciones        = self.txt_obs.get("1.0","end").strip(),
            est_finalizado   = 1 if self.v_est.get()=="finalizado"   else 0,
            est_pendiente    = 1 if self.v_est.get()=="pendiente"    else 0,
            est_no_procede   = 1 if self.v_est.get()=="no_procede"   else 0,
            est_autorizacion = 1 if self.v_est.get()=="autorizacion" else 0,
            nombre_tecnico   = self.v_tecnico.get(),
            subtotal=sub, iva=iva, total=tot,
        )
        conn = sqlite3.connect(DB_NAME)
        cur  = conn.cursor()
        try:
            if self._reporte_id:
                cols_sql = ", ".join(f"{k}=:{k}" for k in datos)
                datos["id"] = self._reporte_id
                cur.execute(f"UPDATE reportes_servicio SET {cols_sql} WHERE id=:id", datos)
                rid = self._reporte_id
            else:
                cols_sql = ", ".join(datos.keys())
                ph       = ", ".join(f":{k}" for k in datos.keys())
                cur.execute(f"INSERT INTO reportes_servicio ({cols_sql}) VALUES ({ph})", datos)
                rid = cur.lastrowid
                self._reporte_id = rid

            cur.execute("DELETE FROM rst_materiales WHERE reporte_id=?", (rid,))
            for m in self._materiales:
                cur.execute(
                    "INSERT INTO rst_materiales (reporte_id,cantidad,descripcion,numero_parte,precio_unit,total) VALUES (?,?,?,?,?,?)",
                    (rid, m["cant"], m["desc"], m["parte"], m["precio"], m["total"]))
            conn.commit()
            self.app.set_status(f"Reporte {num} guardado correctamente ✅")
            messagebox.showinfo("Guardado", f"Reporte {num} guardado correctamente ✅")
        except sqlite3.IntegrityError:
            messagebox.showerror("Error",
                "Ya existe un reporte con ese número.\nUsa 'Nuevo' para crear uno diferente.")
        except Exception as exc:
            messagebox.showerror("Error al guardar", str(exc))
        finally:
            conn.close()

    # ──────────────────────── PDF RST ────────────────────────────────────────
    def _generar_pdf(self):
        if not self._reporte_id:
            if not messagebox.askyesno("Sin guardar",
                    "El reporte no está guardado.\n¿Guardar y generar PDF ahora?"):
                return
            self._guardar()
            if not self._reporte_id:
                return

        num = self.v_num.get()
        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("Archivo PDF","*.pdf")],
            initialfile=f"{num.replace('-','_')}.pdf",
            title="Guardar Reporte de Servicio como PDF"
        )
        if not filename:
            return
        try:
            self._build_pdf(filename)
            self.app.set_status(f"PDF generado: {os.path.basename(filename)}")
            messagebox.showinfo("PDF generado", f"Archivo guardado en:\n{filename}")
        except Exception as exc:
            messagebox.showerror("Error al generar PDF", str(exc))

    def _build_pdf(self, dest_path):
        doc = SimpleDocTemplate(dest_path, pagesize=letter,
            leftMargin=1.8*cm, rightMargin=1.8*cm,
            topMargin=2*cm,    bottomMargin=2*cm)

        RL_AZ   = colors.HexColor(AZUL_OSCURO)
        RL_AM   = colors.HexColor(AZUL_MEDIO)
        RL_AS   = colors.HexColor(AZUL_SUAVE)
        RL_GT   = colors.HexColor(GRIS_TEXTO)
        RL_GC   = colors.HexColor(GRIS_CLARO)
        RL_GB   = colors.HexColor("#CCCCCC")
        RL_BL   = colors.white

        W = doc.width
        styles = getSampleStyleSheet()

        def ps(name, **kw):
            return ParagraphStyle(name, parent=styles['Normal'], **kw)

        sTitle  = ps("rTitle",  fontName="Helvetica-Bold",  fontSize=14, textColor=RL_BL,  alignment=TA_CENTER, spaceAfter=2)
        sSub    = ps("rSub",    fontName="Helvetica",        fontSize=9,  textColor=RL_BL,  alignment=TA_CENTER, spaceAfter=2)
        sSec    = ps("rSec",    fontName="Helvetica-Bold",   fontSize=10, textColor=RL_BL,  leading=16, leftIndent=6)
        sLabel  = ps("rLabel",  fontName="Helvetica-Bold",   fontSize=9,  textColor=RL_AZ)
        sVal    = ps("rVal",    fontName="Helvetica",         fontSize=9,  textColor=RL_GT,  leading=13)
        sBody   = ps("rBody",   fontName="Helvetica",         fontSize=9,  textColor=RL_GT,  leading=14, spaceAfter=4)
        sFirm   = ps("rFirm",   fontName="Helvetica",         fontSize=8,  textColor=RL_GT,  alignment=TA_CENTER, leading=14)
        sFooter = ps("rFoot",   fontName="Helvetica-Oblique", fontSize=8,  textColor=colors.grey, alignment=TA_CENTER, spaceBefore=4)
        sCont   = ps("rCont",   fontName="Helvetica-Bold",    fontSize=9,  textColor=RL_BL,  alignment=TA_CENTER)
        styles_dict = {"footer": sFooter, "contact": sCont}

        story = []

        # ── CABECERA ─────────────────────────────────────────────────────────
        hdr_txt = [
            [Paragraph("REPORTE DE SERVICIO TÉCNICO", sTitle)],
            [Paragraph(f"{VEF_NOMBRE}  ·  Tel: {VEF_TELEFONO}  ·  {VEF_CORREO}", sSub)],
        ]
        folio_txt = [
            [Paragraph(f"<b>No.:</b> {self.v_num.get()}", sLabel)],
            [Paragraph(f"<b>Fecha:</b> {self.v_fecha.get()}", sLabel)],
            [Paragraph(f"<b>Inicio:</b> {self.v_hinicio.get()}  "
                       f"<b>Fin:</b> {self.v_hterm.get() or '—'}", sLabel)],
        ]
        logo_ok = bool(LOGO_PATH and os.path.isfile(LOGO_PATH))
        if logo_ok:
            try:
                li = Image(LOGO_PATH)
                sc = min(4*cm/li.imageWidth, 2.2*cm/li.imageHeight)
                li.drawWidth = li.imageWidth*sc; li.drawHeight = li.imageHeight*sc
                inner = Table(hdr_txt, colWidths=[10*cm])
                inner.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZ),('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6)]))
                folio_t = Table(folio_txt, colWidths=[4.5*cm])
                folio_t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AS),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),8)]))
                hdr_t = Table([[li, inner, folio_t]], colWidths=[4.2*cm,10*cm,4.5*cm])
                hdr_t.setStyle(TableStyle([('BACKGROUND',(0,0),(0,-1),RL_BL),('BACKGROUND',(1,0),(1,-1),RL_AZ),('BACKGROUND',(2,0),(2,-1),RL_AS),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('ALIGN',(0,0),(0,-1),'CENTER'),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),('LEFTPADDING',(1,0),(1,-1),12)]))
            except Exception:
                logo_ok = False

        if not logo_ok:
            folio_t = Table(folio_txt, colWidths=[4.5*cm])
            folio_t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AS),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),8)]))
            inner = Table(hdr_txt, colWidths=[W-4.5*cm])
            inner.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZ),('TOPPADDING',(0,0),(-1,-1),8),('BOTTOMPADDING',(0,0),(-1,-1),8),('LEFTPADDING',(0,0),(-1,-1),12)]))
            hdr_t = Table([[inner, folio_t]], colWidths=[W-4.5*cm, 4.5*cm])
            hdr_t.setStyle(TableStyle([('VALIGN',(0,0),(-1,-1),'MIDDLE')]))

        story.append(hdr_t)
        story.append(Spacer(1, 0.3*cm))

        # ── Helper sección ────────────────────────────────────────────────────
        def sec(txt):
            story.append(Spacer(1, 0.2*cm))
            t = Table([[Paragraph(txt, sSec)]], colWidths=[W])
            t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AM),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)]))
            story.append(t)
            story.append(Spacer(1, 0.15*cm))

        def kv(pairs, ncols=2):
            rows, row_ = [], []
            for lbl, val in pairs:
                row_ += [Paragraph(f"<b>{lbl}</b>", sLabel), Paragraph(val or "—", sVal)]
                if len(row_) == ncols*2:
                    rows.append(row_); row_ = []
            if row_:
                while len(row_) < ncols*2: row_ += [Paragraph("",sLabel), Paragraph("",sVal)]
                rows.append(row_)
            cw = [W/(ncols*2)]*ncols*2
            t = Table(rows, colWidths=cw)
            t.setStyle(TableStyle([('GRID',(0,0),(-1,-1),0.3,RL_GB),('ROWBACKGROUNDS',(0,0),(-1,-1),[RL_BL,RL_AS]),('LEFTPADDING',(0,0),(-1,-1),6),('RIGHTPADDING',(0,0),(-1,-1),6),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4),('VALIGN',(0,0),(-1,-1),'TOP')]))
            story.append(t)

        def txt_box(contenido):
            t = Table([[Paragraph((contenido or "—").replace("\n","<br/>"), sBody)]], colWidths=[W])
            t.setStyle(TableStyle([('BOX',(0,0),(-1,-1),0.3,RL_GB),('LEFTPADDING',(0,0),(-1,-1),8),('RIGHTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6)]))
            story.append(t)

        # ── 1. CLIENTE ───────────────────────────────────────────────────────
        sec("1.  DATOS DEL CLIENTE")
        kv([("Empresa / Cliente:", self.v_empresa.get()),   ("Contacto:",         self.v_contacto.get()),
            ("Teléfono:",          self.v_tel_cli.get()),   ("Correo Electrónico:", self.v_correo.get())])
        t = Table([[Paragraph("<b>Dirección del Servicio:</b>", sLabel), Paragraph(self.v_direccion.get() or "—", sVal)]],
                  colWidths=[W*0.25, W*0.75])
        t.setStyle(TableStyle([('GRID',(0,0),(-1,-1),0.3,RL_GB),('LEFTPADDING',(0,0),(-1,-1),6),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)]))
        story.append(t)

        # ── 2. EQUIPO ────────────────────────────────────────────────────────
        sec("2.  DATOS DEL EQUIPO")
        kv([("Tipo de Equipo:",   self.v_tipo_eq.get()), ("Marca:",            self.v_marca.get()),
            ("Modelo:",           self.v_modelo.get()),  ("Número de Serie:",  self.v_serie.get()),
            ("Ubicación Física:", self.v_ubic.get()),    ("","")], ncols=2)

        # ── 3. TIPO DE SERVICIO ──────────────────────────────────────────────
        sec("3.  TIPO DE SERVICIO")
        mapa = {"preventivo":"Preventivo","correctivo":"Correctivo","instalacion":"Instalación / Configuración",
                "garantia":"Garantía","diagnostico":"Diagnóstico / Consultoría","retiro":"Retiro / Entrega de Equipo"}
        marcados = {v for k, v in mapa.items() if self.v_srv[k].get()}
        sdata, erow = [], []
        for s in mapa.values():
            erow.append(Paragraph(f"{'☑' if s in marcados else '☐'}  {s}", sVal))
            if len(erow) == 3: sdata.append(erow); erow = []
        if erow:
            while len(erow) < 3: erow.append(Paragraph("", sVal))
            sdata.append(erow)
        st = Table(sdata, colWidths=[W/3]*3)
        st.setStyle(TableStyle([('GRID',(0,0),(-1,-1),0.3,RL_GB),('LEFTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
        story.append(st)

        # ── 4-6 TEXTOS ───────────────────────────────────────────────────────
        for num_s, titulo, contenido in [
            ("4.", "DESCRIPCIÓN DEL PROBLEMA  (Reportado por el Cliente)", self.txt_problema.get("1.0","end").strip()),
            ("5.", "TRABAJOS REALIZADOS / DIAGNÓSTICO",                    self.txt_trabajos.get("1.0","end").strip()),
            ("6.", "OBSERVACIONES Y RECOMENDACIONES",                      self.txt_obs.get("1.0","end").strip()),
        ]:
            sec(f"{num_s}  {titulo}")
            txt_box(contenido)

        # ── 7. ESTATUS ───────────────────────────────────────────────────────
        sec("7.  ESTATUS FINAL DEL SERVICIO")
        est_map = {"finalizado":"✅  Finalizado / Resuelto","pendiente":"⏳  Pendiente de refacción",
                   "no_procede":"❌  No procede / Fuera de servicio","autorizacion":"📝  Requiere autorización"}
        est_actual = self.v_est.get()
        edata, erow = [], []
        for k, lbl in est_map.items():
            erow.append(Paragraph(f"{'☑' if k==est_actual else '☐'}  {lbl}", sVal))
            if len(erow) == 2: edata.append(erow); erow = []
        if erow: erow.append(Paragraph("",sVal)); edata.append(erow)
        et = Table(edata, colWidths=[W/2,W/2])
        et.setStyle(TableStyle([('GRID',(0,0),(-1,-1),0.3,RL_GB),('LEFTPADDING',(0,0),(-1,-1),8),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5)]))
        story.append(et)

        # ── 8. MATERIALES ────────────────────────────────────────────────────
        sec("8.  MATERIALES Y REFACCIONES UTILIZADAS")
        sHdr = ps("mHdr", fontName="Helvetica-Bold", fontSize=9, textColor=RL_BL, alignment=TA_CENTER)
        mhdr = [Paragraph(h, sHdr) for h in ("Cant.","Descripción","No. Parte","Precio Unit.","Total")]
        mrows = [mhdr]
        for m in self._materiales:
            mrows.append([Paragraph(f"{m['cant']:g}",sVal), Paragraph(m["desc"],sVal),
                          Paragraph(m["parte"] or "—",sVal), Paragraph(f"${m['precio']:,.2f}",sVal),
                          Paragraph(f"${m['total']:,.2f}",sVal)])
        sub, iva, tot = self._recalcular()
        E = Paragraph("", sVal)
        sTotL = ps("tl", fontName="Helvetica-Bold", fontSize=10, textColor=RL_AZ)
        sTotV = ps("tv", fontName="Helvetica-Bold", fontSize=10, textColor=RL_AZ)
        mrows += [
            [E, E, E, Paragraph("<b>Subtotal:</b>",sLabel), Paragraph(f"${sub:,.2f}",sVal)],
            [E, E, E, Paragraph("<b>IVA (16%):</b>",sLabel), Paragraph(f"${iva:,.2f}",sVal)],
            [E, E, E, Paragraph("TOTAL MATERIAL:", sTotL),   Paragraph(f"${tot:,.2f}", sTotV)],
        ]
        cw = [W*p for p in (.07,.38,.20,.17,.18)]
        mt = Table(mrows, colWidths=cw)
        mt.setStyle(TableStyle([
            ('BACKGROUND',(0,0),(-1,0),RL_AM), ('TEXTCOLOR',(0,0),(-1,0),RL_BL),
            ('GRID',(0,0),(-1,-1),0.3,RL_GB),
            ('ROWBACKGROUNDS',(0,1),(-1,-4),[RL_BL,RL_AS]),
            ('ALIGN',(0,0),(-1,-1),'CENTER'), ('ALIGN',(1,1),(1,-1),'LEFT'),
            ('LEFTPADDING',(0,0),(-1,-1),5), ('TOPPADDING',(0,0),(-1,-1),4),
            ('BOTTOMPADDING',(0,0),(-1,-1),4),
        ]))
        story.append(mt)

        # ── 9. FIRMAS ────────────────────────────────────────────────────────
        sec("9.  FIRMAS DE CONFORMIDAD")
        nota = ps("nota_f", fontName="Helvetica-Oblique", fontSize=8, textColor=RL_GT, alignment=TA_CENTER)
        story.append(Spacer(1, 0.2*cm))
        story.append(Paragraph(
            "Al firmar este documento, el cliente acepta que los servicios y/o materiales "
            "descritos han sido realizados y recibidos a su entera satisfacción.", nota))
        story.append(Spacer(1, 0.3*cm))

        lin = "_" * 36
        tecnico = self.v_tecnico.get() or lin
        firma_data = [[
            Paragraph(
                f"<b>Entregó (Técnico Responsable):</b><br/><br/>"
                f"Nombre: {tecnico}<br/><br/><br/>"
                f"Firma: {lin}<br/><br/>"
                f"Fecha: {self.v_fecha.get()}", sFirm),
            Paragraph(
                f"<b>Recibió (Cliente / Autoriza):</b><br/><br/>"
                f"Nombre: {lin}<br/><br/><br/>"
                f"Firma: {lin}<br/><br/>"
                f"Fecha: {lin}", sFirm),
        ]]
        ft = Table(firma_data, colWidths=[W/2, W/2])
        ft.setStyle(TableStyle([
            ('BOX',(0,0),(-1,-1),0.6,RL_AM), ('INNERGRID',(0,0),(-1,-1),0.6,RL_AM),
            ('VALIGN',(0,0),(-1,-1),'TOP'),
            ('TOPPADDING',(0,0),(-1,-1),14), ('BOTTOMPADDING',(0,0),(-1,-1),24),
            ('LEFTPADDING',(0,0),(-1,-1),14), ('RIGHTPADDING',(0,0),(-1,-1),14),
        ]))
        story.append(ft)

        # ── PIE ──────────────────────────────────────────────────────────────
        _pie_vef(story, styles_dict, RL_AM)
        story.append(Paragraph(
            "Nota: Este documento funge como comprobante de recepción del equipo "
            "y de los trabajos realizados.", sFooter))

        # ── MARCA DE AGUA ─────────────────────────────────────────────────────
        pw, ph = letter
        def _wm(cv, doc_obj):
            if not (LOGO_PATH and os.path.isfile(LOGO_PATH)): return
            try:
                from reportlab.lib.utils import ImageReader
                cv.saveState()
                ir = ImageReader(LOGO_PATH)
                iw, ih = ir.getSize()
                sc = min(12*cm/iw, 12*cm/ih)
                cv.setFillAlpha(0.10); cv.setStrokeAlpha(0.10)
                cv.drawImage(ir,(pw-iw*sc)/2,(ph-ih*sc)/2,width=iw*sc,height=ih*sc,
                             preserveAspectRatio=True,mask='auto')
                cv.restoreState()
            except Exception: pass

        doc.build(story, onFirstPage=_wm, onLaterPages=_wm)

    # ──────────────────────── HISTORIAL ──────────────────────────────────────
    def _ver_historial(self):
        win = tk.Toplevel(self)
        win.title("Historial de Reportes de Servicio Técnico")
        win.geometry("920x500")
        win.configure(bg=GRIS_CLARO)

        hdr = tk.Frame(win, bg=AZUL_OSCURO, height=40)
        hdr.pack(fill="x")
        tk.Label(hdr, text="  📋  Historial de Reportes RST",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=("Segoe UI",11,"bold")).pack(side="left", pady=8)

        cols = ("num","fecha","empresa","equipo","estatus","total")
        hdrs = ("No. Reporte","Fecha","Cliente","Equipo","Estatus","Total")
        tree = ttk.Treeview(win, columns=cols, show="headings", selectmode="browse")
        for c, h, w in zip(cols, hdrs, [130,90,200,160,110,90]):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor="w" if w>100 else "center")
        vsb = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)

        conn = sqlite3.connect(DB_NAME)
        cur  = conn.cursor()
        cur.execute("""
            SELECT numero_reporte, fecha, empresa,
                   tipo_equipo||' '||COALESCE(marca,'') as equipo,
                   CASE WHEN est_finalizado=1   THEN '✅ Finalizado'
                        WHEN est_pendiente=1    THEN '⏳ Pendiente'
                        WHEN est_no_procede=1   THEN '❌ No procede'
                        WHEN est_autorizacion=1 THEN '📝 Autorización'
                        ELSE '—' END as estatus,
                   total
            FROM reportes_servicio ORDER BY id DESC
        """)
        for r in cur.fetchall():
            tree.insert("","end", values=(
                r[0], r[1], r[2], r[3], r[4],
                f"${r[5]:,.2f}" if r[5] else "$0.00"))
        conn.close()

        # Color por estatus
        tree.tag_configure("fin", background="#d4edda")
        tree.tag_configure("pen", background="#fff3cd")
        tree.tag_configure("nop", background="#f8d7da")
        tree.tag_configure("aut", background="#cce5ff")

        def _cargar(event=None):
            sel = tree.selection()
            if not sel: return
            num = tree.item(sel[0])["values"][0]
            win.destroy()
            self._cargar_reporte(num)

        tree.bind("<Double-1>", _cargar)
        bf = tk.Frame(win, bg=GRIS_CLARO, pady=6); bf.pack(fill="x")
        tk.Button(bf, text="📂  Cargar seleccionado", font=("Segoe UI",10),
                  bg=AZUL_CLARO, fg=BLANCO, relief="flat", padx=12, cursor="hand2",
                  command=_cargar).pack(side="left", padx=8)
        tk.Button(bf, text="✖  Cerrar", font=("Segoe UI",9),
                  bg="#555", fg=BLANCO, relief="flat", padx=8, cursor="hand2",
                  command=win.destroy).pack(side="left")

    def _cargar_reporte(self, numero):
        conn = sqlite3.connect(DB_NAME)
        cur  = conn.cursor()
        cur.execute("SELECT * FROM reportes_servicio WHERE numero_reporte=?", (numero,))
        row = cur.fetchone()
        if not row:
            messagebox.showerror("No encontrado", f"No se encontró el reporte {numero}")
            conn.close(); return

        cols = [d[0] for d in cur.description]
        d = dict(zip(cols, row))
        self._reporte_id = d["id"]

        self.v_num.set(d["numero_reporte"])
        self.v_fecha.set(d["fecha"] or "")
        self.v_hinicio.set(d["hora_inicio"] or "")
        self.v_hterm.set(d["hora_termino"] or "")
        self.v_empresa.set(d["empresa"] or "")
        self.v_contacto.set(d["contacto"] or "")
        self.v_tel_cli.set(d["telefono_cliente"] or "")
        self.v_correo.set(d["correo_cliente"] or "")
        self.v_direccion.set(d["direccion"] or "")
        self.v_tipo_eq.set(d["tipo_equipo"] or "")
        self.v_marca.set(d["marca"] or "")
        self.v_modelo.set(d["modelo"] or "")
        self.v_serie.set(d["numero_serie"] or "")
        self.v_ubic.set(d["ubicacion_fisica"] or "")
        for k in ("preventivo","correctivo","instalacion","garantia","diagnostico","retiro"):
            self.v_srv[k].set(d.get(f"srv_{k}", 0))
        for txt_w, key in [(self.txt_problema,"descripcion_problema"),
                           (self.txt_trabajos,"trabajos_realizados"),
                           (self.txt_obs,"observaciones")]:
            txt_w.delete("1.0","end")
            txt_w.insert("1.0", d.get(key) or "")
        for k in ("finalizado","pendiente","no_procede","autorizacion"):
            if d.get(f"est_{k}"):
                self.v_est.set(k); break
        self.v_tecnico.set(d.get("nombre_tecnico") or "")

        self._materiales.clear()
        for item in self.tree_mat.get_children(): self.tree_mat.delete(item)
        cur.execute("SELECT cantidad,descripcion,numero_parte,precio_unit,total FROM rst_materiales WHERE reporte_id=?", (d["id"],))
        for r in cur.fetchall():
            m = dict(cant=r[0], desc=r[1], parte=r[2], precio=r[3], total=r[4])
            self._materiales.append(m)
            self.tree_mat.insert("","end", values=(f"{r[0]:g}", r[1], r[2] or "—", f"${r[3]:,.2f}", f"${r[4]:,.2f}"))
        conn.close()
        self._recalcular()

    # ──────────────────────── MODIFICAR ──────────────────────────────────────
    def _modificar(self):
        """Abre ventana para editar datos del reporte actual (ya guardado)."""
        if not self._reporte_id:
            messagebox.showwarning("Sin reporte",
                "Primero guarda el reporte o carga uno del historial.")
            return
        # Simplemente habilita todos los campos para edición y hace guardar al terminar
        if not messagebox.askyesno("Modificar Reporte",
                f"¿Deseas modificar el reporte {self.v_num.get()}?\n\n"
                "Podrás editar todos los campos y luego presiona '💾 Guardar'."):
            return
        messagebox.showinfo("Modo edición",
            "✏️  Reporte en modo edición.\n\n"
            "Realiza los cambios necesarios y presiona '💾 Guardar' para confirmar.")

    # ──────────────────────── ENVIAR CORREO ──────────────────────────────────
    def _enviar_correo(self):
        """Abre el diálogo Zoho Mail para enviar el RST al cliente (igual que cotizaciones)."""
        if not self._reporte_id:
            if not messagebox.askyesno("Sin guardar",
                    "El reporte no está guardado.\n¿Guardar y continuar con el envío?"):
                return
            self._guardar()
            if not self._reporte_id:
                return

        # Generar PDF temporal para adjuntar
        num_r   = self.v_num.get()
        tmp_pdf = os.path.join(tempfile.gettempdir(),
                               f"{num_r.replace('-','_')}.pdf")
        try:
            self._build_pdf(tmp_pdf)
        except Exception as e:
            messagebox.showerror("Error PDF", f"No se pudo generar el PDF:\n{e}")
            return

        RSTCorreoDialog(
            self,
            pdf_path      = tmp_pdf,
            numero        = num_r,
            email_cliente = self.v_correo.get().strip(),
            empresa       = self.v_empresa.get().strip(),
            contacto      = self.v_contacto.get().strip(),
        )


# ════════════════════════════════════════════════════════════════════════════════
#  DIÁLOGO ZOHO MAIL — REPORTE DE SERVICIO TÉCNICO
# ════════════════════════════════════════════════════════════════════════════════
class RSTCorreoDialog(tk.Toplevel):
    """Ventana de envío por Zoho Mail, idéntica a CorreoDialog pero para RST."""

    REMITENTE_FIJO = "soporte.ventas@vef-automatizacion.com"
    PASSWORD_FIJO  = "Brabata2323!"

    def __init__(self, parent, pdf_path, numero, email_cliente="",
                 empresa="", contacto=""):
        super().__init__(parent)
        self.pdf_path = pdf_path
        self.title("Enviar Reporte RST — Zoho Mail")
        self.geometry("560x620")
        self.configure(bg=GRIS_CLARO)
        self.resizable(True, True)
        self.minsize(520, 560)
        self.grab_set()
        self._build(numero, email_cliente, empresa, contacto)

    def _build(self, numero, email_cliente, empresa, contacto):
        # ── Encabezado ───────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=AZUL_OSCURO, height=44)
        hdr.pack(side=tk.TOP, fill=tk.X); hdr.pack_propagate(False)
        tk.Label(hdr, text="  ✉  Enviar Reporte RST por Zoho Mail",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica', 11, 'bold')).pack(side=tk.LEFT, pady=10)

        # ── Canvas con scroll ────────────────────────────────────────────────
        outer = tk.Frame(self, bg=GRIS_CLARO); outer.pack(fill=tk.BOTH, expand=True)
        cv  = tk.Canvas(outer, bg=GRIS_CLARO, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y); cv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        frame = ttk.Frame(cv, padding=16)
        fid = cv.create_window((0, 0), window=frame, anchor="nw")
        frame.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>", lambda e: cv.itemconfig(fid, width=e.width))
        cv.bind_all("<MouseWheel>", lambda e: cv.yview_scroll(int(-1*(e.delta/120)), "units"))

        row = 0

        # Info cliente
        if empresa:
            ttk.Label(frame,
                      text=f"Cliente: {empresa}" + (f"  |  Contacto: {contacto}" if contacto else ""),
                      foreground=AZUL_MEDIO,
                      font=('Helvetica', 9, 'italic')
                      ).grid(row=row, column=0, columnspan=2, sticky=tk.W, pady=(0, 8))
        row += 1

        # ── Cuenta remitente ─────────────────────────────────────────────────
        ttk.Label(frame, text="─── Cuenta Zoho Mail (remitente) ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')
                  ).grid(row=row, column=0, columnspan=2, sticky=tk.W, pady=(4, 6))
        row += 1

        for lbl_txt, attr, default, es_pass in [
            ("Correo remitente:", "entry_from", self.REMITENTE_FIJO, False),
            ("Contraseña:",       "entry_pass", self.PASSWORD_FIJO,  True),
        ]:
            ttk.Label(frame, text=lbl_txt).grid(row=row, column=0, sticky=tk.W, pady=5)
            e = ttk.Entry(frame, width=40, show='*' if es_pass else '')
            e.insert(0, default); e.config(state='readonly')
            e.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W)
            setattr(self, attr, e); row += 1

        ttk.Label(frame, text="✔ Cuenta configurada: VEF Automatización",
                  foreground=VERDE_OK,
                  font=('Helvetica', 8)
                  ).grid(row=row, column=1, sticky=tk.W, padx=8); row += 1

        # Servidor SMTP
        ttk.Label(frame, text="Servidor SMTP:"
                  ).grid(row=row, column=0, sticky=tk.W, pady=5)
        self.combo_smtp = ttk.Combobox(frame, state="readonly", width=37, values=[
            "smtp.zoho.com  (puerto 587 – TLS)",
            "smtp.zoho.com  (puerto 465 – SSL)",
            "smtp.zoho.eu   (puerto 587 – TLS)",
            "smtp.zoho.eu   (puerto 465 – SSL)",
        ])
        self.combo_smtp.current(0)
        self.combo_smtp.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        # ── Destinatario ─────────────────────────────────────────────────────
        ttk.Label(frame, text="─── Destinatario ───",
                  foreground=AZUL_OSCURO,
                  font=('Helvetica', 9, 'bold')
                  ).grid(row=row, column=0, columnspan=2, sticky=tk.W, pady=(10, 6)); row += 1

        ttk.Label(frame, text="Para *:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_to = ttk.Entry(frame, width=40)
        self.entry_to.insert(0, email_cliente or "")
        self.entry_to.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame,
                  text="✔ Email obtenido del registro del cliente" if email_cliente
                       else "⚠ Este cliente no tiene email registrado",
                  foreground=VERDE_OK if email_cliente else NARANJA_WARN,
                  font=('Helvetica', 8)
                  ).grid(row=row, column=1, sticky=tk.W, padx=8); row += 1

        ttk.Label(frame, text="CC (opcional):"
                  ).grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_cc = ttk.Entry(frame, width=40)
        self.entry_cc.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame, text="Asunto *:"
                  ).grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_asunto = ttk.Entry(frame, width=40)
        self.entry_asunto.insert(0, f"Reporte de Servicio Técnico {numero} — {VEF_NOMBRE}")
        self.entry_asunto.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Label(frame, text="Mensaje:"
                  ).grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_msg = scrolledtext.ScrolledText(frame, height=6, width=38,
                                                   font=('Helvetica', 9))
        dest_str = contacto or empresa or "estimado/a cliente"
        self.text_msg.insert('1.0',
            f"Estimado/a {dest_str},\n\n"
            f"Adjunto a este correo encontrará el Reporte de Servicio Técnico {numero} "
            f"correspondiente al servicio realizado en sus instalaciones.\n\n"
            f"Quedamos a sus órdenes para cualquier consulta.\n\n"
            f"Atentamente,\n{VEF_NOMBRE}\nTel: {VEF_TELEFONO}\nCorreo: {VEF_CORREO}")
        self.text_msg.grid(row=row, column=1, pady=5, padx=8, sticky=tk.W); row += 1

        ttk.Separator(frame, orient='horizontal'
                      ).grid(row=row, column=0, columnspan=2, sticky=tk.EW, pady=10); row += 1

        # ── Botones ───────────────────────────────────────────────────────────
        bf = ttk.Frame(frame); bf.grid(row=row, column=0, columnspan=2, pady=(4, 16))
        tk.Button(bf, text="  ✉   ENVIAR REPORTE   ",
                  command=self._enviar,
                  bg=AZUL_MEDIO, fg=BLANCO,
                  font=('Helvetica', 11, 'bold'),
                  relief="flat", cursor="hand2",
                  activebackground=AZUL_CLARO, activeforeground=BLANCO,
                  padx=18, pady=10).pack(side=tk.LEFT, padx=8)
        tk.Button(bf, text="✖  Cancelar",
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
        smtp_sel = self.combo_smtp.get()

        if not all([remitente, password, dest, asunto]):
            messagebox.showerror("Campos incompletos",
                "Todos los campos marcados * son obligatorios.")
            return

        use_ssl   = "465" in smtp_sel
        smtp_host = smtp_sel.split()[0]
        smtp_port = 465 if use_ssl else 587

        try:
            msg = MIMEMultipart()
            msg['From']    = remitente
            msg['To']      = dest
            msg['Subject'] = asunto
            if cc:
                msg['Cc'] = cc
            msg.attach(MIMEText(mensaje, 'plain', 'utf-8'))

            # Adjuntar PDF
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
                ctx = ssl.create_default_context()
                with smtplib.SMTP_SSL(smtp_host, smtp_port, context=ctx) as server:
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())
            else:
                with smtplib.SMTP(smtp_host, smtp_port) as server:
                    server.ehlo(); server.starttls(); server.ehlo()
                    server.login(remitente, password)
                    server.sendmail(remitente, recipients, msg.as_bytes())

            messagebox.showinfo("✔ Correo enviado",
                f"Correo enviado correctamente a:\n{dest}" +
                (f"\nCC: {cc}" if cc else ""))
            self.destroy()

        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error de autenticación",
                "Usuario o contraseña incorrectos.")
        except Exception as e:
            messagebox.showerror("Error inesperado", str(e))


# ──────────────────────── APLICACIÓN PRINCIPAL ───────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Cotizaciones Profesional — VEF Automatización")
        self.geometry("1280x760")
        self.minsize(1100, 650)

        crear_tablas()
        aplicar_tema(self)

        header = tk.Frame(self, bg=AZUL_OSCURO, height=54)
        header.pack(side=tk.TOP, fill=tk.X)
        tk.Label(header, text="  ● SISTEMA DE COTIZACIONES  —  VEF Automatización",
                 bg=AZUL_OSCURO, fg=BLANCO,
                 font=('Helvetica',15,'bold')).pack(side=tk.LEFT, pady=12)

        tk.Button(header, text="🖼  Seleccionar Logo",
                  bg=AZUL_MEDIO, fg=BLANCO, relief="flat",
                  font=('Helvetica',9), cursor="hand2",
                  activebackground=AZUL_CLARO, activeforeground=BLANCO,
                  command=self._seleccionar_logo).pack(side=tk.RIGHT, padx=10, pady=8)

        self.lbl_logo = tk.Label(header, text="Sin logo",
                                  bg=AZUL_OSCURO, fg="#90B8E0", font=('Helvetica',8))
        self.lbl_logo.pack(side=tk.RIGHT, pady=12, padx=4)
        if LOGO_PATH:
            self.lbl_logo.config(text=f"✔ {os.path.basename(LOGO_PATH)}")

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True)

        # ── Pestañas existentes ──
        self.clientes_page     = ClientesPage(self.notebook, self)
        self.proveedores_page  = ProveedoresPage(self.notebook, self)
        self.proyectos_page    = ProyectosPage(self.notebook, self)
        self.cotizaciones_page = CotizacionesPage(self.notebook, self)
        self.ordenes_page      = OrdenesFacturasPage(self.notebook, self)
        self.ordenes_prov_page = OrdenesProveedorPage(self.notebook, self)
        self.consultas_page    = ConsultasPage(self.notebook, self)

        # ── Pestaña RST ──────────────────────────────────────────────────────
        self.rst_page = ReporteServicioPage(self.notebook, self)

        for page, label in [
            (self.clientes_page,      "👤  Clientes"),
            (self.proveedores_page,   "🏭  Proveedores"),
            (self.proyectos_page,     "📁  Proyectos"),
            (self.cotizaciones_page,  "📄  Cotizaciones"),
            (self.ordenes_page,       "🧾  Órdenes y Facturas"),
            (self.ordenes_prov_page,  "📦  OC Proveedores"),
            (self.consultas_page,     "🔍  Consultas"),
            (self.rst_page,           "🛠️  Reporte Servicio"),   # ← NUEVA PESTAÑA
        ]:
            self.notebook.add(page, text=label)

        self.status_bar = tk.Label(self, text="  ✔  Sistema listo",
                                    bg=AZUL_OSCURO, fg="#90E0A0",
                                    font=('Helvetica',9), anchor=tk.W, pady=4)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        make_contact_bar(self).pack(side=tk.BOTTOM, fill=tk.X)

    def set_status(self, text, ok=True):
        color = "#90E0A0" if ok else "#E09090"
        icon  = "✔" if ok else "✖"
        self.status_bar.config(text=f"  {icon}  {text}", fg=color)

    def _seleccionar_logo(self):
        global LOGO_PATH
        path = filedialog.askopenfilename(
            title="Seleccionar logo",
            filetypes=[("Imágenes","*.png *.jpg *.jpeg *.gif *.bmp"),("PNG","*.png"),("JPEG","*.jpg *.jpeg")])
        if path:
            LOGO_PATH = path
            self.lbl_logo.config(text=f"✔ {os.path.basename(path)}")
            self.set_status(f"Logo cargado: {os.path.basename(path)}")


# ──────────────────────── PÁGINA CLIENTES ────────────────────────────────────
class ClientesPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app; self.db = Database(); self.selected_id = None
        self.configure(style="TFrame"); self._build(); self.refresh_list()

    def _build(self):
        self.configure(padding=12)
        form = ttk.LabelFrame(self, text="Datos del Cliente", padding=14)
        form.pack(side=tk.LEFT, fill=tk.Y, padx=(0,10))
        fields = [("Nombre *","entry_nombre"),("Contacto","entry_contacto"),
                  ("Dirección","entry_direccion"),("Teléfono","entry_telefono"),("Email","entry_email")]
        for i,(lbl,attr) in enumerate(fields):
            ttk.Label(form, text=lbl).grid(row=i, column=0, sticky=tk.W, pady=5)
            e = ttk.Entry(form, width=32); e.grid(row=i, column=1, pady=5, padx=(8,0))
            setattr(self, attr, e)
        btn_row = ttk.Frame(form); btn_row.grid(row=len(fields), column=0, columnspan=2, pady=14)
        make_button(btn_row,"💾  Guardar",self.guardar_cliente,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(btn_row,"➕  Nuevo",self.limpiar).pack(side=tk.LEFT,padx=4)
        make_button(btn_row,"🗑  Eliminar",self.eliminar_cliente).pack(side=tk.LEFT,padx=4)
        lst = ttk.LabelFrame(self, text="Clientes Registrados", padding=10)
        lst.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        self.tree = make_treeview(lst,('id','nombre','contacto','direccion','telefono','email'),('ID','Nombre','Contacto','Dirección','Teléfono','Email'),(45,160,120,150,100,160))
        self.tree.bind('<<TreeviewSelect>>', self._on_select)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute("SELECT id,nombre,contacto,direccion,telefono,email FROM clientes ORDER BY nombre")
        for row in self.db.fetchall(): self.tree.insert('',tk.END,values=row)
        self.db.close()

    def _on_select(self,_):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']; self.selected_id = v[0]
        for attr,val in zip(['entry_nombre','entry_contacto','entry_direccion','entry_telefono','entry_email'],v[1:]):
            w=getattr(self,attr); w.delete(0,tk.END); w.insert(0,val or '')

    def limpiar(self):
        for a in ['entry_nombre','entry_contacto','entry_direccion','entry_telefono','entry_email']:
            getattr(self,a).delete(0,tk.END)
        self.selected_id = None

    def guardar_cliente(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre: messagebox.showerror("Campo requerido","El nombre del cliente es obligatorio."); return
        data=(nombre,self.entry_contacto.get().strip(),self.entry_direccion.get().strip(),self.entry_telefono.get().strip(),self.entry_email.get().strip())
        self.db.connect()
        if self.selected_id:
            self.db.execute('UPDATE clientes SET nombre=?,contacto=?,direccion=?,telefono=?,email=? WHERE id=?',data+(self.selected_id,))
        else:
            self.db.execute('INSERT INTO clientes(nombre,contacto,direccion,telefono,email) VALUES(?,?,?,?,?)',data)
        self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
        self.app.set_status("Cliente guardado correctamente")

    def eliminar_cliente(self):
        if not self.selected_id: messagebox.showwarning("Sin selección","Seleccione un cliente."); return
        if messagebox.askyesno("Confirmar eliminación","¿Eliminar este cliente?"):
            self.db.connect(); self.db.execute("DELETE FROM clientes WHERE id=?",(self.selected_id,))
            self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
            self.app.set_status("Cliente eliminado",ok=False)


# ──────────────────────── PÁGINA PROYECTOS ───────────────────────────────────
class ProyectosPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database()
        self.selected_id=None; self.clientes_list=[]; self._build(); self.refresh_list()

    def _build(self):
        self.configure(padding=12)
        form=ttk.LabelFrame(self,text="Datos del Proyecto",padding=14); form.pack(fill=tk.X,pady=(0,10))
        ttk.Label(form,text="Nombre *").grid(row=0,column=0,sticky=tk.W,pady=5)
        self.entry_nombre=ttk.Entry(form,width=50); self.entry_nombre.grid(row=0,column=1,pady=5,padx=8)
        ttk.Label(form,text="Cliente *").grid(row=1,column=0,sticky=tk.W,pady=5)
        self.combo_cliente=ttk.Combobox(form,state="readonly",width=47); self.combo_cliente.grid(row=1,column=1,pady=5,padx=8)
        self._cargar_clientes()
        ttk.Label(form,text="Responsable").grid(row=2,column=0,sticky=tk.W,pady=5)
        self.entry_resp=ttk.Entry(form,width=50); self.entry_resp.insert(0,"VEF Automatización"); self.entry_resp.grid(row=2,column=1,pady=5,padx=8)
        bf=ttk.Frame(form); bf.grid(row=3,column=0,columnspan=2,pady=12)
        make_button(bf,"💾  Guardar",self.guardar,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(bf,"➕  Nuevo",self.limpiar).pack(side=tk.LEFT,padx=4)
        make_button(bf,"🔒  Cerrar Proyecto",self.cerrar).pack(side=tk.LEFT,padx=4)
        make_button(bf,"🔄  Recargar Clientes",self._cargar_clientes).pack(side=tk.LEFT,padx=4)
        lst=ttk.LabelFrame(self,text="Proyectos",padding=10); lst.pack(fill=tk.BOTH,expand=True)
        self.tree=make_treeview(lst,('id','nombre','cliente','resp','fecha','estatus'),('ID','Nombre','Cliente','Responsable','Fecha','Estatus'),(50,180,160,130,100,90))
        self.tree.bind('<<TreeviewSelect>>',self._on_select)

    def _cargar_clientes(self):
        self.db.connect(); self.db.execute("SELECT id,nombre FROM clientes ORDER BY nombre")
        self.clientes_list=self.db.fetchall(); self.db.close()
        self.combo_cliente['values']=[f"{r[0]} – {r[1]}" for r in self.clientes_list]

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute('SELECT p.id,p.nombre,c.nombre,p.responsable,p.fecha_creacion,p.estatus FROM proyectos p JOIN clientes c ON p.cliente_id=c.id ORDER BY p.id DESC')
        for row in self.db.fetchall():
            self.tree.insert('',tk.END,values=row,tags=('cerrado',) if row[5]=='cerrado' else ())
        self.tree.tag_configure('cerrado',foreground='#999999'); self.db.close()

    def _on_select(self,_):
        sel=self.tree.selection()
        if not sel: return
        v=self.tree.item(sel[0])['values']; self.selected_id=v[0]
        self.entry_nombre.delete(0,tk.END); self.entry_nombre.insert(0,v[1])
        for i,(cid,cnm) in enumerate(self.clientes_list):
            if cnm==v[2]: self.combo_cliente.current(i); break
        self.entry_resp.delete(0,tk.END); self.entry_resp.insert(0,v[3] or '')

    def limpiar(self):
        self.entry_nombre.delete(0,tk.END); self.combo_cliente.set('')
        self.entry_resp.delete(0,tk.END); self.entry_resp.insert(0,"VEF Automatización"); self.selected_id=None

    def guardar(self):
        nombre=self.entry_nombre.get().strip()
        if not nombre: messagebox.showerror("Campo requerido","El nombre del proyecto es obligatorio."); return
        cs=self.combo_cliente.get()
        if not cs: messagebox.showerror("Campo requerido","Seleccione un cliente."); return
        cid=int(cs.split(' – ')[0]); resp=self.entry_resp.get().strip() or "VEF Automatización"
        self.db.connect()
        if self.selected_id:
            self.db.execute('UPDATE proyectos SET nombre=?,cliente_id=?,responsable=? WHERE id=?',(nombre,cid,resp,self.selected_id))
        else:
            self.db.execute('INSERT INTO proyectos(nombre,cliente_id,responsable) VALUES(?,?,?)',(nombre,cid,resp))
        self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
        self.app.set_status("Proyecto guardado")

    def cerrar(self):
        if not self.selected_id: messagebox.showwarning("Sin selección","Seleccione un proyecto."); return
        if messagebox.askyesno("Confirmar","¿Marcar este proyecto como cerrado?"):
            self.db.connect(); self.db.execute("UPDATE proyectos SET estatus='cerrado' WHERE id=?",(self.selected_id,))
            self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
            self.app.set_status("Proyecto cerrado",ok=False)


# ──────────────────────── PÁGINA COTIZACIONES ────────────────────────────────
class CotizacionesPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database()
        self.selected_cotizacion_id=None; self._build(); self.refresh_list()

    def _build(self):
        self.configure(padding=12)
        lst=ttk.LabelFrame(self,text="Cotizaciones",padding=8); lst.pack(fill=tk.BOTH,expand=True)
        self.tree=make_treeview(lst,('id','numero','proyecto','cliente','fecha','total','moneda','estatus'),('ID','Número','Proyecto','Cliente','Fecha','Total','Moneda','Estatus'),(45,120,150,150,90,100,65,90),height=13)
        self.tree.bind('<<TreeviewSelect>>',self._on_select)
        bf=ttk.Frame(self); bf.pack(fill=tk.X,pady=8)
        for txt,cmd,prim in [("➕  Nueva",self.nueva_cotizacion,True),("✏️  Modificar",self.modificar_cotizacion,True),("🔍  Ver Detalle",self.ver_detalle,False),("🔄  Cambiar Estatus",self.cambiar_estatus,False),("📝  Seguimiento",self.agregar_seguimiento,False),("📄  Generar PDF",self.generar_pdf,True),("✉️  Enviar Correo",self.enviar_correo,False),("🗑  Eliminar",self.eliminar_cotizacion,False)]:
            make_button(bf,txt,cmd,primary=prim).pack(side=tk.LEFT,padx=4)
        res=ttk.LabelFrame(self,text="Resumen rápido",padding=8); res.pack(fill=tk.X)
        self.detalle_text=scrolledtext.ScrolledText(res,height=6,state='disabled',bg="#EEF4FC",fg=GRIS_TEXTO,font=('Helvetica',9),relief="flat",borderwidth=0)
        self.detalle_text.pack(fill=tk.X)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect()
        self.db.execute('SELECT c.id,c.numero_cotizacion,p.nombre,cl.nombre,c.fecha_emision,c.total,COALESCE(c.moneda,"USD"),c.estatus FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id ORDER BY c.id DESC')
        palette={'aceptada':'#d4edda','rechazada':'#f8d7da','enviada':'#fff3cd','facturada':'#cce5ff','cerrada':'#e2e3e5','borrador':'#f8f9fa'}
        for row in self.db.fetchall():
            sym="$" if row[6]=="USD" else "MX$"
            self.tree.insert('',tk.END,values=(row[0],row[1],row[2],row[3],row[4],f"{sym}{row[5]:,.2f}" if row[5] else f"{sym}0.00",row[6],row[7]),tags=(row[7],))
        for tag,bg in palette.items(): self.tree.tag_configure(tag,background=bg)
        self.db.close()

    def _on_select(self,_):
        sel=self.tree.selection()
        if not sel: return
        v=self.tree.item(sel[0])['values']; self.selected_cotizacion_id=v[0]; self._mostrar_resumen(v[0])

    def _mostrar_resumen(self,cid):
        self.db.connect()
        self.db.execute('SELECT c.numero_cotizacion,p.nombre,cl.nombre,c.fecha_emision,c.total,c.estatus,c.alcance_tecnico FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id WHERE c.id=?',(cid,))
        r=self.db.fetchone(); self.db.close()
        if not r: return
        txt=f"Número:  {r[0]}    Proyecto: {r[1]}    Cliente: {r[2]}\nFecha:   {r[3]}    Total: ${r[4]:,.2f} USD    Estatus: {r[5].upper()}\n\nAlcance técnico:\n{(r[6] or 'No especificado')[:300]}"
        self.detalle_text.config(state='normal'); self.detalle_text.delete(1.0,tk.END)
        self.detalle_text.insert(1.0,txt); self.detalle_text.config(state='disabled')

    def nueva_cotizacion(self): NuevaCotizacionDialog(self)
    def ver_detalle(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        DetalleCotizacionDialog(self,self.selected_cotizacion_id)
    def cambiar_estatus(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        CambiarEstatusDialog(self,self.selected_cotizacion_id)
    def agregar_seguimiento(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        SeguimientoDialog(self,self.selected_cotizacion_id)

    def generar_pdf(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        self.db.connect(); self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?",(self.selected_cotizacion_id,))
        row=self.db.fetchone(); self.db.close()
        num=(row[0].replace('/','- ') if row else f"cot_{self.selected_cotizacion_id}")
        filename=filedialog.asksaveasfilename(defaultextension=".pdf",filetypes=[("Archivo PDF","*.pdf")],initialfile=f"Cotizacion_{num}.pdf",title="Guardar cotización como PDF")
        if not filename: return
        try:
            generar_pdf_cotizacion(self.selected_cotizacion_id,filename)
            messagebox.showinfo("PDF generado",f"El PDF se guardó en:\n{filename}")
            self.app.set_status(f"PDF generado: {os.path.basename(filename)}")
        except Exception as e:
            messagebox.showerror("Error al generar PDF",str(e)); self.app.set_status("Error al generar PDF",ok=False)

    def enviar_correo(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        cid=self.selected_cotizacion_id; tmp=os.path.join(tempfile.gettempdir(),f"cotizacion_{cid}.pdf")
        try: generar_pdf_cotizacion(cid,tmp)
        except Exception as e: messagebox.showerror("Error",f"No se pudo generar el PDF:\n{e}"); return
        num=self._get_numero(cid)
        self.db.connect(); self.db.execute('SELECT cl.email,cl.nombre,cl.contacto FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id WHERE c.id=?',(cid,))
        row=self.db.fetchone(); self.db.close()
        CorreoDialog(self,cid,tmp,num,row[0] if row else "",row[1] if row else "",row[2] if row else "")

    def modificar_cotizacion(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización para modificar."); return
        EditarCotizacionDialog(self,self.selected_cotizacion_id)

    def eliminar_cotizacion(self):
        if not self.selected_cotizacion_id: messagebox.showwarning("Sin selección","Seleccione una cotización."); return
        self.db.connect(); self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?",(self.selected_cotizacion_id,))
        r=self.db.fetchone(); self.db.close(); num=r[0] if r else str(self.selected_cotizacion_id)
        if not messagebox.askyesno("Confirmar eliminación",f"¿Eliminar la cotización {num}?\n\nTambién se eliminarán sus partidas y seguimientos.\nEsta acción NO puede deshacerse."): return
        self.db.connect()
        self.db.execute("DELETE FROM items_cotizacion WHERE cotizacion_id=?",(self.selected_cotizacion_id,))
        self.db.execute("DELETE FROM seguimientos WHERE cotizacion_id=?",(self.selected_cotizacion_id,))
        self.db.execute("DELETE FROM cotizaciones WHERE id=?",(self.selected_cotizacion_id,))
        self.db.commit(); self.db.close(); self.selected_cotizacion_id=None; self.refresh_list()
        self.app.set_status(f"Cotización {num} eliminada",ok=False)

    def _get_numero(self,cid):
        self.db.connect(); self.db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?",(cid,))
        r=self.db.fetchone(); self.db.close(); return r[0] if r else str(cid)


# ──────────────────────── DIÁLOGO CORREO ─────────────────────────────────────
class CorreoDialog(tk.Toplevel):
    def __init__(self,parent,cid,pdf_path,numero,email_cliente="",nombre_cliente="",contacto_cliente=""):
        super().__init__(parent); self.pdf_path=pdf_path
        self.title("Enviar Cotización — Zoho Mail"); self.geometry("560x600")
        self.configure(bg=GRIS_CLARO); self.resizable(True,True); self.minsize(520,560)
        self._build(numero,email_cliente,nombre_cliente,contacto_cliente)

    def _build(self,numero,email_cliente,nombre_cliente,contacto_cliente):
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(side=tk.TOP,fill=tk.X); hdr.pack_propagate(False)
        tk.Label(hdr,text="  ✉  Enviar por Zoho Mail",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',11,'bold')).pack(side=tk.LEFT,pady=10)
        outer=tk.Frame(self,bg=GRIS_CLARO); outer.pack(fill=tk.BOTH,expand=True)
        cv=tk.Canvas(outer,bg=GRIS_CLARO,highlightthickness=0); vsb=ttk.Scrollbar(outer,orient="vertical",command=cv.yview)
        cv.configure(yscrollcommand=vsb.set); vsb.pack(side=tk.RIGHT,fill=tk.Y); cv.pack(side=tk.LEFT,fill=tk.BOTH,expand=True)
        frame=ttk.Frame(cv,padding=16); fid=cv.create_window((0,0),window=frame,anchor="nw")
        frame.bind("<Configure>",lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>",lambda e: cv.itemconfig(fid,width=e.width))
        cv.bind_all("<MouseWheel>",lambda e: cv.yview_scroll(int(-1*(e.delta/120)),"units"))
        row=0
        if nombre_cliente:
            ttk.Label(frame,text=f"Cliente: {nombre_cliente}"+(f"  |  Contacto: {contacto_cliente}" if contacto_cliente else ""),foreground=AZUL_MEDIO,font=('Helvetica',9,'italic')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(0,8))
        row+=1
        ttk.Label(frame,text="─── Cuenta Zoho Mail (remitente) ───",foreground=AZUL_OSCURO,font=('Helvetica',9,'bold')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(4,6)); row+=1
        REMITENTE_FIJO="soporte.ventas@vef-automatizacion.com"; PASSWORD_FIJO="Brabata2323!"
        for lbl,attr,default,es_pass in [("Correo remitente:","entry_from",REMITENTE_FIJO,False),("Contraseña:","entry_pass",PASSWORD_FIJO,True)]:
            ttk.Label(frame,text=lbl).grid(row=row,column=0,sticky=tk.W,pady=5)
            e=ttk.Entry(frame,width=40,show='*' if es_pass else ''); e.insert(0,default); e.config(state='readonly')
            e.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); setattr(self,attr,e); row+=1
        ttk.Label(frame,text="✔ Cuenta configurada: VEF Automatización",foreground=VERDE_OK,font=('Helvetica',8)).grid(row=row,column=1,sticky=tk.W,padx=8); row+=1
        ttk.Label(frame,text="Servidor SMTP:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.combo_smtp=ttk.Combobox(frame,state="readonly",width=37,values=["smtp.zoho.com  (puerto 587 – TLS)","smtp.zoho.com  (puerto 465 – SSL)","smtp.zoho.eu   (puerto 587 – TLS)","smtp.zoho.eu   (puerto 465 – SSL)"])
        self.combo_smtp.current(0); self.combo_smtp.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="─── Destinatario ───",foreground=AZUL_OSCURO,font=('Helvetica',9,'bold')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(10,6)); row+=1
        ttk.Label(frame,text="Para *:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_to=ttk.Entry(frame,width=40); self.entry_to.insert(0,email_cliente or "")
        self.entry_to.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="✔ Email obtenido del registro del cliente" if email_cliente else "⚠ Este cliente no tiene email registrado",foreground=VERDE_OK if email_cliente else NARANJA_WARN,font=('Helvetica',8)).grid(row=row,column=1,sticky=tk.W,padx=8); row+=1
        ttk.Label(frame,text="CC (opcional):").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_cc=ttk.Entry(frame,width=40); self.entry_cc.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="Asunto *:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_asunto=ttk.Entry(frame,width=40); self.entry_asunto.insert(0,f"Cotización {numero}")
        self.entry_asunto.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="Mensaje:").grid(row=row,column=0,sticky=tk.NW,pady=5)
        self.text_msg=scrolledtext.ScrolledText(frame,height=6,width=38,font=('Helvetica',9))
        contacto_str=contacto_cliente or "estimado/a cliente"
        self.text_msg.insert('1.0',f"Estimado/a {contacto_str},\n\nAdjunto a este correo encontrará la cotización {numero} elaborada especialmente para su proyecto.\n\nQuedamos a sus órdenes para cualquier consulta.\n\nAtentamente,\n{VEF_NOMBRE}\nTel: {VEF_TELEFONO}\nCorreo: {VEF_CORREO}")
        self.text_msg.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Separator(frame,orient='horizontal').grid(row=row,column=0,columnspan=2,sticky=tk.EW,pady=10); row+=1
        bf=ttk.Frame(frame); bf.grid(row=row,column=0,columnspan=2,pady=(4,16))
        tk.Button(bf,text="  ✉   ENVIAR COTIZACIÓN   ",command=self._enviar,bg=AZUL_MEDIO,fg=BLANCO,font=('Helvetica',11,'bold'),relief="flat",cursor="hand2",activebackground=AZUL_CLARO,activeforeground=BLANCO,padx=18,pady=10).pack(side=tk.LEFT,padx=8)
        tk.Button(bf,text="✖  Cancelar",command=self.destroy,bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',9),relief="flat",cursor="hand2",activebackground="#E0E0E0",padx=10,pady=10).pack(side=tk.LEFT,padx=4)

    def _enviar(self):
        self.entry_from.config(state='normal'); self.entry_pass.config(state='normal')
        remitente=self.entry_from.get().strip(); password=self.entry_pass.get().strip()
        self.entry_from.config(state='readonly'); self.entry_pass.config(state='readonly')
        dest=self.entry_to.get().strip(); cc=self.entry_cc.get().strip()
        asunto=self.entry_asunto.get().strip(); mensaje=self.text_msg.get('1.0',tk.END).strip()
        smtp_sel=self.combo_smtp.get()
        if not all([remitente,password,dest,asunto]): messagebox.showerror("Campos incompletos","Todos los campos marcados * son obligatorios."); return
        use_ssl="465" in smtp_sel; smtp_host=smtp_sel.split()[0]; smtp_port=465 if use_ssl else 587
        try:
            msg=MIMEMultipart(); msg['From']=remitente; msg['To']=dest; msg['Subject']=asunto
            if cc: msg['Cc']=cc
            msg.attach(MIMEText(mensaje,'plain','utf-8'))
            with open(self.pdf_path,"rb") as f:
                part=MIMEBase('application','octet-stream'); part.set_payload(f.read())
                encoders.encode_base64(part); part.add_header('Content-Disposition',f'attachment; filename="{os.path.basename(self.pdf_path)}"')
                msg.attach(part)
            recipients=[dest]+([cc] if cc else [])
            if use_ssl:
                import ssl; ctx=ssl.create_default_context()
                with smtplib.SMTP_SSL(smtp_host,smtp_port,context=ctx) as server:
                    server.login(remitente,password); server.sendmail(remitente,recipients,msg.as_bytes())
            else:
                with smtplib.SMTP(smtp_host,smtp_port) as server:
                    server.ehlo(); server.starttls(); server.ehlo(); server.login(remitente,password)
                    server.sendmail(remitente,recipients,msg.as_bytes())
            messagebox.showinfo("✔ Correo enviado",f"Correo enviado correctamente a:\n{dest}"+(f"\nCC: {cc}" if cc else ""))
            self.destroy()
        except smtplib.SMTPAuthenticationError:
            messagebox.showerror("Error de autenticación","Usuario o contraseña incorrectos.")
        except Exception as e:
            messagebox.showerror("Error inesperado",str(e))


# ─── Diálogos cotización (NuevaCotizacionDialog, ItemDialog, etc.) ───────────
# Se mantienen idénticos al código original — incluidos a continuación:

class NuevaCotizacionDialog(tk.Toplevel):
    def __init__(self,parent):
        super().__init__(parent); self.parent=parent; self.title("Nueva Cotización")
        self.geometry("860x720"); self.configure(bg=GRIS_CLARO)
        self.db=Database(); self.items=[]; self.proyectos=self._load_proyectos(); self._build()

    def _load_proyectos(self):
        self.db.connect(); self.db.execute('SELECT p.id,p.nombre,c.nombre FROM proyectos p JOIN clientes c ON p.cliente_id=c.id WHERE p.estatus="activo" ORDER BY p.nombre')
        r=self.db.fetchall(); self.db.close(); return r

    def _build(self):
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(fill=tk.X)
        tk.Label(hdr,text="  Nueva Cotización",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',12,'bold')).pack(side=tk.LEFT,pady=10)
        canvas=tk.Canvas(self,bg=GRIS_CLARO,highlightthickness=0); sb=ttk.Scrollbar(self,orient="vertical",command=canvas.yview)
        self.scroll_frame=ttk.Frame(canvas)
        self.scroll_frame.bind("<Configure>",lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0),window=self.scroll_frame,anchor="nw"); canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT,fill=tk.BOTH,expand=True); sb.pack(side=tk.RIGHT,fill=tk.Y)
        f=self.scroll_frame; pad=dict(pady=5,padx=8)
        ttk.Label(f,text="Proyecto *").grid(row=0,column=0,sticky=tk.W,**pad)
        self.combo_proyecto=ttk.Combobox(f,state="readonly",width=55)
        self.combo_proyecto['values']=[f"{p[0]} – {p[1]}  (Cliente: {p[2]})" for p in self.proyectos]
        self.combo_proyecto.grid(row=0,column=1,**pad)
        ttk.Label(f,text="Moneda *").grid(row=1,column=0,sticky=tk.W,**pad)
        mf=ttk.Frame(f); mf.grid(row=1,column=1,sticky=tk.W,**pad)
        self.moneda_var=tk.StringVar(value="USD")
        tk.Radiobutton(mf,text="USD  (Dólares)",variable=self.moneda_var,value="USD",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT,padx=(0,20))
        tk.Radiobutton(mf,text="MXN  (Pesos MXN)",variable=self.moneda_var,value="MXN",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT)
        DEFAULTS={"text_comentarios":"• La propuesta se basa en la información proporcionada por el cliente.\n• Cualquier modificación solicitada deberá notificarse por escrito.\n• El servicio debe prestarse en instalaciones seguras.","text_postventa":"Servicios adicionales como mantenimiento, modernización, reubicación, repuestos o reparaciones pueden solicitarse bajo contrato independiente.","text_entrega":"• Entrega: [Plazo estimado] días hábiles tras recibir pedido confirmado.\n• Pago:\n   • 50% anticipo tras confirmación de pedido.\n   • 50% contra entrega.\n   • Plazo máximo: 30 días después de facturación.","text_garantia":"• Periodo de garantía: 12 meses a partir de la instalación.\n• Incluye reparación o reemplazo en caso de defectos.\n• Responsabilidad máxima: hasta el valor del contrato.","text_validez":"La presente cotización es válida por 1 mes a partir de la fecha de emisión.","text_fuerza":"Cualquiera de las partes podrá suspender obligaciones en caso de circunstancias fuera de su control.","text_ley":"Se aplicarán las leyes de los Estados Unidos Mexicanos."}
        all_fields=[("Alcance Técnico *","text_alcance",5),("Notas Importantes","text_notas",3),("Comentarios Generales","text_comentarios",4),("Servicio Postventa","text_postventa",3),("Condic. Entrega y Pago","text_entrega",4),("Garantía","text_garantia",5),("Validez","text_validez",2),("Fuerza Mayor","text_fuerza",3),("Ley Aplicable","text_ley",2)]
        for i,(lbl,attr,h) in enumerate(all_fields,2):
            ttk.Label(f,text=lbl).grid(row=i,column=0,sticky=tk.NW,**pad)
            w=scrolledtext.ScrolledText(f,width=65,height=h,font=('Helvetica',9))
            if attr in DEFAULTS: w.insert('1.0',DEFAULTS[attr])
            w.grid(row=i,column=1,**pad); setattr(self,attr,w)
        base_row=len(all_fields)+2
        items_lf=ttk.LabelFrame(f,text="Partidas / Items de la Cotización",padding=8)
        items_lf.grid(row=base_row,column=0,columnspan=2,sticky=tk.EW,**pad)
        self.tree_items=make_treeview(items_lf,('desc','cant','pu','total'),('Descripción','Cantidad','P. Unitario','Total'),(340,70,120,120),height=5)
        ibf=ttk.Frame(f); ibf.grid(row=base_row+1,column=0,columnspan=2,pady=4)
        make_button(ibf,"➕ Agregar Partida",self.agregar_item,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(ibf,"🗑 Eliminar Partida",self.eliminar_item).pack(side=tk.LEFT,padx=4)
        self.lbl_total=ttk.Label(f,text="Total:  $0.00 USD",font=('Helvetica',13,'bold'),foreground=AZUL_OSCURO)
        self.lbl_total.grid(row=base_row+2,column=0,columnspan=2,pady=10)
        bf=ttk.Frame(f); bf.grid(row=base_row+3,column=0,columnspan=2,pady=12)
        make_button(bf,"💾  Guardar Cotización",self.guardar,primary=True).pack(side=tk.LEFT,padx=6)
        make_button(bf,"✖  Cancelar",self.destroy).pack(side=tk.LEFT,padx=6)

    def agregar_item(self): ItemDialog(self)
    def eliminar_item(self):
        sel=self.tree_items.selection()
        if not sel: return
        v=self.tree_items.item(sel[0])['values']
        for it in self.items:
            if str(it[0])==str(v[0]) and str(it[1])==str(v[1]): self.items.remove(it); break
        self.tree_items.delete(sel[0]); self._recalc()

    def adicionar_item(self,desc,cant,pu,total):
        moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.items.append((desc,cant,pu,total))
        self.tree_items.insert('',tk.END,values=(desc,cant,f"{sym}{pu:,.2f}",f"{sym}{total:,.2f}")); self._recalc()

    def _recalc(self):
        total=sum(i[3] for i in self.items); moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")
        for rid in self.tree_items.get_children():
            v=self.tree_items.item(rid)['values']
            try:
                pu_v=float(str(v[2]).replace('MX$','').replace('$','').replace(',','')); tot_v=float(str(v[3]).replace('MX$','').replace('$','').replace(',',''))
                self.tree_items.item(rid,values=(v[0],v[1],f"{sym}{pu_v:,.2f}",f"{sym}{tot_v:,.2f}"))
            except: pass

    def guardar(self):
        ps=self.combo_proyecto.get()
        if not ps: messagebox.showerror("Campo requerido","Seleccione un proyecto."); return
        pid=int(ps.split(' – ')[0]); alcance=self.text_alcance.get('1.0',tk.END).strip()
        if not alcance: messagebox.showerror("Campo requerido","El alcance técnico es obligatorio."); return
        moneda=self.moneda_var.get(); hoy=datetime.date.today(); fecha_str=hoy.strftime("%Y%m%d")
        self.db.connect(); self.db.execute("SELECT COUNT(*) FROM cotizaciones WHERE numero_cotizacion LIKE ?",(f"%{fecha_str}%",))
        count=self.db.fetchone()[0]+1; numero=f"COT-{fecha_str}-{count:03d}"; validez=(hoy+datetime.timedelta(days=30)).isoformat()
        def txt(attr): return getattr(self,attr).get('1.0',tk.END).strip()
        self.db.execute('INSERT INTO cotizaciones (proyecto_id,numero_cotizacion,validez_hasta,alcance_tecnico,notas_importantes,comentarios_generales,servicio_postventa,condiciones_entrega,condiciones_pago,garantia,responsabilidad,validez,fuerza_mayor,ley_aplicable,total,moneda,estatus) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            (pid,numero,validez,alcance,txt('text_notas'),txt('text_comentarios'),txt('text_postventa'),txt('text_entrega'),"",txt('text_garantia'),"",txt('text_validez'),txt('text_fuerza'),txt('text_ley'),sum(i[3] for i in self.items),moneda,'borrador'))
        cid=self.db.lastrowid()
        for it in self.items:
            self.db.execute('INSERT INTO items_cotizacion (cotizacion_id,descripcion,cantidad,precio_unitario,total) VALUES (?,?,?,?,?)',(cid,it[0],it[1],it[2],it[3]))
        self.db.commit(); self.db.close()
        messagebox.showinfo("Cotización creada",f"Cotización {numero} guardada en {moneda} (ID {cid}).")
        self.parent.refresh_list(); self.destroy()


class ItemDialog(tk.Toplevel):
    def __init__(self,parent):
        super().__init__(parent); self.parent=parent; self.title("Agregar Partida")
        self.geometry("520x220"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        hdr=tk.Frame(self,bg=AZUL_MEDIO,height=36); hdr.pack(fill=tk.X)
        tk.Label(hdr,text="  Agregar Partida / Item",bg=AZUL_MEDIO,fg=BLANCO,font=('Helvetica',10,'bold')).pack(side=tk.LEFT,pady=8)
        f=ttk.Frame(self,padding=14); f.pack(fill=tk.BOTH,expand=True)
        ttk.Label(f,text="Descripción *").grid(row=0,column=0,sticky=tk.W,pady=6)
        self.entry_desc=ttk.Entry(f,width=48); self.entry_desc.grid(row=0,column=1,pady=6,padx=8)
        ttk.Label(f,text="Cantidad *").grid(row=1,column=0,sticky=tk.W,pady=6)
        self.entry_cant=ttk.Entry(f,width=20); self.entry_cant.grid(row=1,column=1,sticky=tk.W,pady=6,padx=8)
        ttk.Label(f,text="Precio Unitario *").grid(row=2,column=0,sticky=tk.W,pady=6)
        self.entry_pu=ttk.Entry(f,width=20); self.entry_pu.grid(row=2,column=1,sticky=tk.W,pady=6,padx=8)
        bf=ttk.Frame(f); bf.grid(row=3,column=0,columnspan=2,pady=12)
        make_button(bf,"✔  Aceptar",self._aceptar,primary=True).pack(side=tk.LEFT,padx=6)
        make_button(bf,"✖  Cancelar",self.destroy).pack(side=tk.LEFT,padx=6)

    def _aceptar(self):
        desc=self.entry_desc.get().strip()
        if not desc: messagebox.showerror("Requerido","La descripción es obligatoria."); return
        try:
            cant=int(self.entry_cant.get().strip()); pu=float(self.entry_pu.get().strip())
            if cant<=0 or pu<=0: raise ValueError
        except ValueError: messagebox.showerror("Valor inválido","Cantidad y precio deben ser números positivos."); return
        self.parent.adicionar_item(desc,cant,pu,cant*pu); self.destroy()


class DetalleCotizacionDialog(tk.Toplevel):
    def __init__(self,parent,cid):
        super().__init__(parent); self.title("Detalle de Cotización"); self.geometry("860x620"); self.configure(bg=GRIS_CLARO)
        db=Database(); db.connect()
        db.execute('SELECT c.*,p.nombre,cl.nombre,cl.contacto,cl.direccion FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id WHERE c.id=?',(cid,))
        row=db.fetchone()
        if not row: self.destroy(); return
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(fill=tk.X)
        tk.Label(hdr,text=f"  Cotización: {row[2]}",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',12,'bold')).pack(side=tk.LEFT,pady=10)
        txt=scrolledtext.ScrolledText(self,wrap=tk.WORD,font=('Courier',9),bg="#EEF4FC",relief="flat")
        txt.pack(fill=tk.BOTH,expand=True,padx=12,pady=10)
        content=f"\n{'─'*80}\n  COTIZACIÓN No. {row[2]}\n  Fecha: {row[3]}   ·   Válida hasta: {row[4] or 'N/A'}\n  Proyecto: {row[19]}   ·   Cliente: {row[20]}\n{'─'*80}\n\nALCANCE TÉCNICO:\n{row[5] or '—'}\n\nNOTAS IMPORTANTES:\n{row[6] or '—'}\n\nTOTAL   : ${row[17]:,.2f} USD\nESTATUS : {row[18].upper()}\n{'─'*80}\n"
        db.execute("SELECT descripcion,cantidad,precio_unitario,total FROM items_cotizacion WHERE cotizacion_id=?",(cid,))
        items=db.fetchall(); db.close()
        if items:
            content+=f"\n{'Descripción':<44} {'Cant':>5}  {'P.Unit':>12}  {'Total':>12}\n"+"─"*80+"\n"
            for it in items: content+=f"{str(it[0])[:43]:<44} {it[1]:>5}  ${it[2]:>11,.2f}  ${it[3]:>11,.2f}\n"
        txt.insert(tk.END,content); txt.config(state='disabled')


class CambiarEstatusDialog(tk.Toplevel):
    def __init__(self,parent,cid):
        super().__init__(parent); self.parent=parent; self.cid=cid; self.title("Cambiar Estatus")
        self.geometry("320x180"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        ttk.Label(self,text="Seleccione el nuevo estatus:",font=('Helvetica',10)).pack(pady=(20,8))
        self.combo=ttk.Combobox(self,state='readonly',width=30,values=['borrador','enviada','aceptada','rechazada','facturada','cerrada'])
        self.combo.pack(pady=6); make_button(self,"✔  Actualizar",self._actualizar,primary=True).pack(pady=14)

    def _actualizar(self):
        val=self.combo.get()
        if not val: return
        db=Database(); db.connect(); db.execute("UPDATE cotizaciones SET estatus=? WHERE id=?",(val,self.cid))
        db.commit(); db.close(); messagebox.showinfo("Actualizado",f"Estatus cambiado a '{val}'."); self.parent.refresh_list(); self.destroy()


class SeguimientoDialog(tk.Toplevel):
    def __init__(self,parent,cid):
        super().__init__(parent); self.cid=cid; self.title("Registro de Seguimiento")
        self.geometry("440x320"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        ttk.Label(self,text="Tipo de contacto:").pack(pady=(18,4))
        self.combo=ttk.Combobox(self,state='readonly',width=30,values=['llamada','correo','reunión','whatsapp']); self.combo.pack(pady=4)
        ttk.Label(self,text="Notas:").pack(pady=(10,4))
        self.text_notas=scrolledtext.ScrolledText(self,height=5,font=('Helvetica',9)); self.text_notas.pack(padx=14,fill=tk.X)
        ttk.Label(self,text="Próxima acción:").pack(pady=(10,4))
        self.entry_prox=ttk.Entry(self,width=44); self.entry_prox.pack(pady=4)
        make_button(self,"💾  Guardar",self._guardar,primary=True).pack(pady=14)

    def _guardar(self):
        tipo=self.combo.get()
        if not tipo: messagebox.showerror("Requerido","Seleccione el tipo."); return
        db=Database(); db.connect(); db.execute("INSERT INTO seguimientos(cotizacion_id,tipo,notas,proxima_accion) VALUES(?,?,?,?)",(self.cid,tipo,self.text_notas.get('1.0',tk.END).strip(),self.entry_prox.get().strip()))
        db.commit(); db.close(); messagebox.showinfo("Guardado","Seguimiento registrado correctamente."); self.destroy()


# ──────────────────────── PÁGINA ÓRDENES Y FACTURAS ──────────────────────────
class OrdenesFacturasPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database()
        self._build(); self.refresh_oc(); self.refresh_facturas()

    def _build(self):
        self.configure(padding=10); nb=ttk.Notebook(self); nb.pack(fill=tk.BOTH,expand=True)

        # ── Pestaña OC ────────────────────────────────────────────────────────
        self.oc_frame=ttk.Frame(nb,padding=8); nb.add(self.oc_frame,text="📦  Órdenes de Compra")
        self.tree_oc=make_treeview(self.oc_frame,
            ('id','num_oc','cotizacion','fecha','arch_oc','arch_fact'),
            ('ID','Número OC','Cotización','Fecha','PDF Orden de Compra','PDF Factura'),
            (45,120,180,90,180,180))
        bf=ttk.Frame(self.oc_frame); bf.pack(fill=tk.X,pady=6)
        make_button(bf,"➕  Registrar OC",self.registrar_oc,primary=True).pack(side=tk.LEFT,padx=4)

        # Separador visual
        ttk.Separator(bf,orient='vertical').pack(side=tk.LEFT,fill='y',padx=8,pady=2)

        # Botón Adjuntar OC PDF
        tk.Button(bf,text="📎  Adjuntar OC (PDF)",command=self.adjuntar_oc_pdf,
                  bg="#2980B9",fg=BLANCO,font=('Helvetica',9,'bold'),
                  relief="flat",cursor="hand2",padx=10,pady=4).pack(side=tk.LEFT,padx=3)
        tk.Button(bf,text="📂  Ver OC",command=self.abrir_oc_pdf,
                  bg=AZUL_SUAVE,fg=AZUL_OSCURO,font=('Helvetica',9),
                  relief="flat",cursor="hand2",padx=8,pady=4).pack(side=tk.LEFT,padx=2)

        ttk.Separator(bf,orient='vertical').pack(side=tk.LEFT,fill='y',padx=8,pady=2)

        # Botón Adjuntar Factura PDF (desde OC)
        tk.Button(bf,text="🧾  Adjuntar Factura (PDF)",command=self.adjuntar_factura_desde_oc,
                  bg="#27AE60",fg=BLANCO,font=('Helvetica',9,'bold'),
                  relief="flat",cursor="hand2",padx=10,pady=4).pack(side=tk.LEFT,padx=3)
        tk.Button(bf,text="📂  Ver Factura",command=self.abrir_factura_desde_oc,
                  bg=AZUL_SUAVE,fg=AZUL_OSCURO,font=('Helvetica',9),
                  relief="flat",cursor="hand2",padx=8,pady=4).pack(side=tk.LEFT,padx=2)

        # Leyenda
        tk.Label(bf,text="  ← Selecciona una fila y luego adjunta el PDF",
                 font=('Helvetica',8,'italic'),fg="#888").pack(side=tk.LEFT,padx=6)

        # ── Pestaña Facturas ──────────────────────────────────────────────────
        self.fact_frame=ttk.Frame(nb,padding=8); nb.add(self.fact_frame,text="🧾  Facturas")
        self.tree_fact=make_treeview(self.fact_frame,
            ('id','num_fact','cotizacion','monto','estatus','archivo'),
            ('ID','Número Factura','Cotización','Monto','Estatus Pago','Archivo PDF'),
            (50,130,170,110,90,200))
        bf2=ttk.Frame(self.fact_frame); bf2.pack(fill=tk.X,pady=6)
        make_button(bf2,"➕  Registrar Factura",self.registrar_factura,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(bf2,"💳  Registrar Pago",self.registrar_pago).pack(side=tk.LEFT,padx=4)

        ttk.Separator(bf2,orient='vertical').pack(side=tk.LEFT,fill='y',padx=8,pady=2)

        tk.Button(bf2,text="📎  Adjuntar Factura PDF",command=self.adjuntar_factura,
                  bg="#27AE60",fg=BLANCO,font=('Helvetica',9,'bold'),
                  relief="flat",cursor="hand2",padx=10,pady=4).pack(side=tk.LEFT,padx=3)
        tk.Button(bf2,text="📂  Abrir PDF",command=self.abrir_factura,
                  bg=AZUL_SUAVE,fg=AZUL_OSCURO,font=('Helvetica',9),
                  relief="flat",cursor="hand2",padx=8,pady=4).pack(side=tk.LEFT,padx=2)

    # ── Refresh ───────────────────────────────────────────────────────────────
    def refresh_oc(self):
        for r in self.tree_oc.get_children(): self.tree_oc.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT oc.id, oc.numero_oc, c.numero_cotizacion, oc.fecha,
                   COALESCE(oc.archivo_oc,""), COALESCE(oc.archivo_factura,"")
            FROM ordenes_compra oc
            JOIN cotizaciones c ON oc.cotizacion_id=c.id
            ORDER BY oc.id DESC
        ''')
        for row in self.db.fetchall():
            arch_oc   = ("✅ " + os.path.basename(row[4])) if row[4] else "— sin adjunto —"
            arch_fact = ("✅ " + os.path.basename(row[5])) if row[5] else "— sin adjunto —"
            self.tree_oc.insert('',tk.END,values=(row[0],row[1],row[2],row[3],arch_oc,arch_fact))
        self.db.close()

    def refresh_facturas(self):
        for r in self.tree_fact.get_children(): self.tree_fact.delete(r)
        self.db.connect()
        self.db.execute('''
            SELECT f.id,f.numero_factura,c.numero_cotizacion,f.monto,f.estatus_pago,
                   COALESCE(f.archivo,""),COALESCE(c.moneda,"USD")
            FROM facturas f JOIN cotizaciones c ON f.cotizacion_id=c.id
            ORDER BY f.id DESC
        ''')
        for row in self.db.fetchall():
            sym  = "$" if row[6]=="USD" else "MX$"
            arch = ("✅ " + os.path.basename(row[5])) if row[5] else "— sin adjunto —"
            self.tree_fact.insert('',tk.END,
                values=(row[0],row[1],row[2],
                        f"{sym}{row[3]:,.2f}" if row[3] else f"{sym}0.00",
                        row[4], arch),
                tags=(row[4],))
        self.tree_fact.tag_configure('pagada',background='#d4edda')
        self.tree_fact.tag_configure('pendiente',background='#fff3cd')
        self.db.close()

    # ── Helpers ───────────────────────────────────────────────────────────────
    def _simple_dialog(self,title,fields,callback):
        dlg=tk.Toplevel(self); dlg.title(title); dlg.configure(bg=GRIS_CLARO)
        dlg.geometry("420x"+str(100+len(fields)*55)); dlg.resizable(False,False)
        entries={}
        for i,(lbl,key,default) in enumerate(fields):
            ttk.Label(dlg,text=lbl).pack(pady=(10 if i==0 else 4,2))
            e=ttk.Entry(dlg,width=44); e.insert(0,default); e.pack(); entries[key]=e
        make_button(dlg,"💾  Guardar",lambda: callback(entries,dlg),primary=True).pack(pady=14)

    def _get_selected_oc_id(self):
        sel=self.tree_oc.selection(); return self.tree_oc.item(sel[0])['values'][0] if sel else None
    def _get_selected_fact_id(self):
        sel=self.tree_fact.selection(); return self.tree_fact.item(sel[0])['values'][0] if sel else None

    def _abrir_archivo(self, path):
        if not os.path.isfile(path):
            messagebox.showerror("No encontrado", f"Archivo no encontrado:\n{path}"); return
        if os.name == 'nt':
            os.startfile(path)
        else:
            os.system(f'xdg-open "{path}"')

    # ── Adjuntar OC PDF ───────────────────────────────────────────────────────
    def adjuntar_oc_pdf(self):
        oid = self._get_selected_oc_id()
        if not oid: messagebox.showwarning("Sin selección","Selecciona una Orden de Compra primero."); return
        path = filedialog.askopenfilename(
            title="Adjuntar PDF de la Orden de Compra",
            filetypes=[("PDF","*.pdf"),("Todos","*.*")])
        if not path: return
        db=Database(); db.connect()
        db.execute("UPDATE ordenes_compra SET archivo_oc=? WHERE id=?",(path,oid))
        db.commit(); db.close()
        self.refresh_oc()
        self.app.set_status(f"OC PDF adjunto: {os.path.basename(path)} ✅")

    def abrir_oc_pdf(self):
        oid = self._get_selected_oc_id()
        if not oid: messagebox.showwarning("Sin selección","Selecciona una OC."); return
        db=Database(); db.connect()
        db.execute("SELECT archivo_oc FROM ordenes_compra WHERE id=?",(oid,))
        r=db.fetchone(); db.close()
        if not r or not r[0]: messagebox.showinfo("Sin archivo","Esta OC no tiene PDF de orden adjunto."); return
        self._abrir_archivo(r[0])

    # ── Adjuntar Factura PDF desde pestaña OC ─────────────────────────────────
    def adjuntar_factura_desde_oc(self):
        oid = self._get_selected_oc_id()
        if not oid: messagebox.showwarning("Sin selección","Selecciona una Orden de Compra primero."); return
        path = filedialog.askopenfilename(
            title="Adjuntar PDF de Factura a esta OC",
            filetypes=[("PDF","*.pdf"),("Todos","*.*"),("XML","*.xml")])
        if not path: return
        db=Database(); db.connect()
        db.execute("UPDATE ordenes_compra SET archivo_factura=? WHERE id=?",(path,oid))
        db.commit(); db.close()
        self.refresh_oc()
        self.app.set_status(f"Factura PDF adjunta a OC: {os.path.basename(path)} ✅")

    def abrir_factura_desde_oc(self):
        oid = self._get_selected_oc_id()
        if not oid: messagebox.showwarning("Sin selección","Selecciona una OC."); return
        db=Database(); db.connect()
        db.execute("SELECT archivo_factura FROM ordenes_compra WHERE id=?",(oid,))
        r=db.fetchone(); db.close()
        if not r or not r[0]: messagebox.showinfo("Sin archivo","Esta OC no tiene PDF de factura adjunto."); return
        self._abrir_archivo(r[0])

    # ── Adjuntar Factura PDF (pestaña Facturas) ───────────────────────────────
    def adjuntar_factura(self):
        fid = self._get_selected_fact_id()
        if not fid: messagebox.showwarning("Sin selección","Selecciona una factura primero."); return
        path = filedialog.askopenfilename(
            title="Adjuntar PDF de Factura",
            filetypes=[("PDF","*.pdf"),("XML","*.xml"),("Todos","*.*")])
        if not path: return
        db=Database(); db.connect()
        db.execute("UPDATE facturas SET archivo=? WHERE id=?",(path,fid))
        db.commit(); db.close()
        self.refresh_facturas()
        self.app.set_status(f"Factura PDF adjunta: {os.path.basename(path)} ✅")

    def abrir_factura(self):
        fid = self._get_selected_fact_id()
        if not fid: messagebox.showwarning("Sin selección","Selecciona una factura."); return
        db=Database(); db.connect()
        db.execute("SELECT archivo FROM facturas WHERE id=?",(fid,))
        r=db.fetchone(); db.close()
        if not r or not r[0]: messagebox.showinfo("Sin archivo","Esta factura no tiene PDF adjunto."); return
        self._abrir_archivo(r[0])

    # ── Adjuntar OC genérico (retrocompatibilidad) ────────────────────────────
    def adjuntar_oc(self):
        self.adjuntar_oc_pdf()

    def abrir_oc(self):
        self.abrir_oc_pdf()

    # ── Registrar OC / Factura / Pago ─────────────────────────────────────────
    def registrar_oc(self):
        def save(entries,dlg):
            cot_id_s=entries['cot_id'].get().strip(); num_oc=entries['num_oc'].get().strip()
            if not cot_id_s or not num_oc: messagebox.showerror("Requerido","Complete todos los campos."); return
            try: cot_id=int(cot_id_s)
            except: messagebox.showerror("Error","ID debe ser número."); return
            db=Database(); db.connect(); db.execute("SELECT id FROM cotizaciones WHERE id=?",(cot_id,))
            if not db.fetchone(): messagebox.showerror("No encontrada","Cotización no encontrada."); db.close(); return
            try: db.execute("INSERT INTO ordenes_compra(cotizacion_id,numero_oc) VALUES(?,?)",(cot_id,num_oc)); db.commit()
            except sqlite3.IntegrityError: messagebox.showerror("Duplicado","Ya existe una OC para esta cotización."); db.close(); return
            db.close(); messagebox.showinfo("Guardado","Orden de compra registrada."); self.refresh_oc(); dlg.destroy()
        self._simple_dialog("Registrar OC",[("ID de Cotización:","cot_id",""),("Número de OC:","num_oc","")],save)

    def registrar_factura(self):
        def save(entries,dlg):
            cot_id_s=entries['cot_id'].get().strip(); num_fact=entries['num_fact'].get().strip()
            if not cot_id_s or not num_fact: messagebox.showerror("Requerido","Complete los campos obligatorios."); return
            try: cot_id=int(cot_id_s)
            except: messagebox.showerror("Error","ID debe ser número."); return
            monto_s=entries['monto'].get().strip(); db=Database(); db.connect()
            if monto_s:
                try: monto=float(monto_s)
                except: messagebox.showerror("Error","Monto inválido."); db.close(); return
            else:
                db.execute("SELECT total FROM cotizaciones WHERE id=?",(cot_id,)); r=db.fetchone()
                if not r: messagebox.showerror("No encontrada","Cotización no existe."); db.close(); return
                monto=r[0]
            db.execute("INSERT INTO facturas(cotizacion_id,numero_factura,monto) VALUES(?,?,?)",(cot_id,num_fact,monto)); db.commit(); db.close()
            messagebox.showinfo("Guardado","Factura registrada."); self.refresh_facturas(); dlg.destroy()
        self._simple_dialog("Registrar Factura",[("ID de Cotización:","cot_id",""),("Número de Factura (SAT):","num_fact",""),("Monto (vacío = total cot.):","monto","")],save)

    def registrar_pago(self):
        def save(entries,dlg):
            fid_s=entries['fact_id'].get().strip(); monto_s=entries['monto'].get().strip(); metodo=entries['metodo'].get().strip()
            if not fid_s or not monto_s or not metodo: messagebox.showerror("Requerido","Complete todos los campos."); return
            try: fid=int(fid_s); monto=float(monto_s)
            except: messagebox.showerror("Error","ID y monto deben ser números."); return
            db=Database(); db.connect(); db.execute("INSERT INTO pagos(factura_id,monto,metodo) VALUES(?,?,?)",(fid,monto,metodo))
            db.execute("SELECT SUM(monto) FROM pagos WHERE factura_id=?",(fid,)); total_pag=db.fetchone()[0] or 0
            db.execute("SELECT monto FROM facturas WHERE id=?",(fid,)); r=db.fetchone()
            if r and total_pag>=r[0]-0.01: db.execute("UPDATE facturas SET estatus_pago='pagada' WHERE id=?",(fid,))
            db.commit(); db.close(); messagebox.showinfo("Guardado","Pago registrado."); self.refresh_facturas(); dlg.destroy()
        self._simple_dialog("Registrar Pago",[("ID de Factura:","fact_id",""),("Monto:","monto",""),("Método de pago:","metodo","Transferencia")],save)


# ──────────────────────── PÁGINA CONSULTAS ───────────────────────────────────
class ConsultasPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database(); self._build()

    def _build(self):
        self.configure(padding=14)
        ttk.Label(self,text="Panel de Consultas y Reportes",font=('Helvetica',14,'bold'),foreground=AZUL_OSCURO).pack(pady=(20,6))
        cards=ttk.Frame(self); cards.pack(pady=10)
        for txt,cmd in [("📊  Resumen de cotizaciones",self._resumen_cotizaciones),("💰  Facturas pendientes",self._facturas_pendientes),("📁  Proyectos activos",self._proyectos_activos)]:
            make_button(cards,txt,cmd,primary=True).pack(side=tk.LEFT,padx=8)
        self.result_text=scrolledtext.ScrolledText(self,height=22,font=('Courier',9),bg="#EEF4FC",relief="flat")
        self.result_text.pack(fill=tk.BOTH,expand=True,pady=10)

    def _show(self,content):
        self.result_text.config(state='normal'); self.result_text.delete('1.0',tk.END)
        self.result_text.insert('1.0',content); self.result_text.config(state='disabled')

    def _resumen_cotizaciones(self):
        self.db.connect(); self.db.execute('SELECT c.estatus,COUNT(*),SUM(c.total) FROM cotizaciones c GROUP BY c.estatus')
        rows=self.db.fetchall(); self.db.execute('SELECT c.numero_cotizacion,cl.nombre,c.total,c.estatus,c.fecha_emision FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id ORDER BY c.id DESC LIMIT 10')
        detalle=self.db.fetchall(); self.db.close()
        txt="─"*70+"\n  RESUMEN DE COTIZACIONES\n"+"─"*70+"\n\n"+f"{'Estatus':<15} {'Cantidad':>8}  {'Total USD':>16}\n"+"─"*45+"\n"
        for r in rows: txt+=f"{str(r[0]):<15} {r[1]:>8}  ${r[2]:>15,.2f}\n"
        txt+="\n"+"─"*70+"\n  ÚLTIMAS 10 COTIZACIONES\n"+"─"*70+f"\n\n{'Número':<20} {'Cliente':<22} {'Total':>12}  {'Estatus':<12} {'Fecha'}\n"+"─"*80+"\n"
        for r in detalle: txt+=f"{str(r[0]):<20} {str(r[1])[:21]:<22} ${r[2]:>11,.2f}  {str(r[3]):<12} {r[4]}\n"
        self._show(txt)

    def _facturas_pendientes(self):
        self.db.connect(); self.db.execute("SELECT f.numero_factura,c.numero_cotizacion,f.monto,f.estatus_pago,f.fecha_emision FROM facturas f JOIN cotizaciones c ON f.cotizacion_id=c.id WHERE f.estatus_pago='pendiente' ORDER BY f.id DESC")
        rows=self.db.fetchall(); self.db.close()
        txt="─"*70+"\n  FACTURAS PENDIENTES DE PAGO\n"+"─"*70+"\n\n"
        if rows:
            txt+=f"{'Factura':<18} {'Cotización':<18} {'Monto':>14}  {'Estatus':<12} {'Fecha'}\n"+"─"*80+"\n"
            for r in rows: txt+=f"{str(r[0]):<18} {str(r[1]):<18} ${r[2]:>13,.2f}  {r[3]:<12} {r[4]}\n"
        else: txt+="  No hay facturas pendientes.\n"
        self._show(txt)

    def _proyectos_activos(self):
        self.db.connect(); self.db.execute("SELECT p.nombre,c.nombre,p.responsable,p.fecha_creacion FROM proyectos p JOIN clientes c ON p.cliente_id=c.id WHERE p.estatus='activo' ORDER BY p.nombre")
        rows=self.db.fetchall(); self.db.close()
        txt="─"*70+"\n  PROYECTOS ACTIVOS\n"+"─"*70+f"\n\n{'Proyecto':<30} {'Cliente':<25} {'Responsable':<20} {'Fecha'}\n"+"─"*80+"\n"
        for r in rows: txt+=f"{str(r[0])[:29]:<30} {str(r[1])[:24]:<25} {str(r[2])[:19]:<20} {r[3]}\n"
        self._show(txt)


# ──────────────────────── PÁGINA PROVEEDORES ─────────────────────────────────
class ProveedoresPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database(); self.selected_id=None
        self.configure(padding=12); self._build(); self.refresh_list()

    def _build(self):
        form=ttk.LabelFrame(self,text="Datos del Proveedor",padding=14); form.pack(side=tk.LEFT,fill=tk.Y,padx=(0,10))
        fields=[("Nombre *","entry_nombre"),("Contacto","entry_contacto"),("Dirección","entry_direccion"),("Teléfono","entry_telefono"),("Email","entry_email"),("RFC","entry_rfc"),("Condiciones de Pago","entry_condpago")]
        for i,(lbl,attr) in enumerate(fields):
            ttk.Label(form,text=lbl).grid(row=i,column=0,sticky=tk.W,pady=5)
            e=ttk.Entry(form,width=32); e.grid(row=i,column=1,pady=5,padx=(8,0)); setattr(self,attr,e)
        btn_row=ttk.Frame(form); btn_row.grid(row=len(fields),column=0,columnspan=2,pady=14)
        make_button(btn_row,"💾  Guardar",self.guardar,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(btn_row,"➕  Nuevo",self.limpiar).pack(side=tk.LEFT,padx=4)
        make_button(btn_row,"🗑  Eliminar",self.eliminar).pack(side=tk.LEFT,padx=4)
        lst=ttk.LabelFrame(self,text="Proveedores Registrados",padding=10); lst.pack(side=tk.RIGHT,fill=tk.BOTH,expand=True)
        self.tree=make_treeview(lst,('id','nombre','contacto','telefono','email','rfc','condpago'),('ID','Nombre','Contacto','Teléfono','Email','RFC','Cond. Pago'),(40,155,120,90,155,90,130))
        self.tree.bind('<<TreeviewSelect>>',self._on_select)

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect(); self.db.execute("SELECT id,nombre,contacto,telefono,email,rfc,condiciones_pago FROM proveedores ORDER BY nombre")
        for row in self.db.fetchall(): self.tree.insert('',tk.END,values=row)
        self.db.close()

    def _on_select(self,_):
        sel=self.tree.selection()
        if not sel: return
        v=self.tree.item(sel[0])['values']; self.selected_id=v[0]
        for attr,val in zip(['entry_nombre','entry_contacto','entry_telefono','entry_email','entry_rfc','entry_condpago'],v[1:]):
            w=getattr(self,attr); w.delete(0,tk.END); w.insert(0,val or '')

    def limpiar(self):
        for a in ['entry_nombre','entry_contacto','entry_direccion','entry_telefono','entry_email','entry_rfc','entry_condpago']:
            getattr(self,a).delete(0,tk.END)
        self.selected_id=None

    def guardar(self):
        nombre=self.entry_nombre.get().strip()
        if not nombre: messagebox.showerror("Campo requerido","El nombre es obligatorio."); return
        data=(nombre,self.entry_contacto.get().strip(),self.entry_direccion.get().strip(),self.entry_telefono.get().strip(),self.entry_email.get().strip(),self.entry_rfc.get().strip(),self.entry_condpago.get().strip())
        self.db.connect()
        if self.selected_id:
            self.db.execute('UPDATE proveedores SET nombre=?,contacto=?,direccion=?,telefono=?,email=?,rfc=?,condiciones_pago=? WHERE id=?',data+(self.selected_id,))
        else:
            self.db.execute('INSERT INTO proveedores(nombre,contacto,direccion,telefono,email,rfc,condiciones_pago) VALUES(?,?,?,?,?,?,?)',data)
        self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
        self.app.set_status("Proveedor guardado")

    def eliminar(self):
        if not self.selected_id: messagebox.showwarning("Sin selección","Seleccione un proveedor."); return
        if messagebox.askyesno("Confirmar","¿Eliminar este proveedor?"):
            self.db.connect(); self.db.execute("DELETE FROM proveedores WHERE id=?",(self.selected_id,))
            self.db.commit(); self.db.close(); self.limpiar(); self.refresh_list()
            self.app.set_status("Proveedor eliminado",ok=False)


# ──────────────────────── PDF ORDEN PROVEEDOR ────────────────────────────────
def generar_pdf_orden_proveedor(orden_id,pdf_path):
    db=Database(); db.connect()
    db.execute('SELECT op.id,op.numero_op,op.fecha_emision,op.fecha_entrega,op.condiciones_pago,op.lugar_entrega,op.notas,op.total,op.estatus,p.nombre,p.contacto,p.direccion,p.email,p.telefono,p.rfc,COALESCE(op.moneda,"USD") AS moneda FROM ordenes_proveedor op JOIN proveedores p ON op.proveedor_id=p.id WHERE op.id=?',(orden_id,))
    cab=db.fetchone()
    if not cab: db.close(); raise ValueError("Orden no encontrada")
    db.execute('SELECT descripcion,cantidad,precio_unitario,total FROM items_orden_proveedor WHERE orden_id=?',(orden_id,))
    items=db.fetchall(); db.close()
    RL_AZUL=colors.HexColor("#0D2B55"); RL_AZUL_MED=colors.HexColor("#1A4A8A"); RL_AZUL_SUV=colors.HexColor("#D6E4F7")
    RL_GRIS=colors.HexColor("#F4F6FA"); RL_GRIS_BORD=colors.HexColor("#CCCCCC"); RL_BLANCO=colors.white
    page_w,page_h=A4
    doc=SimpleDocTemplate(pdf_path,pagesize=A4,rightMargin=1.8*cm,leftMargin=1.8*cm,topMargin=2*cm,bottomMargin=2*cm)
    styles=getSampleStyleSheet()
    def ps(name,parent='Normal',**kw): return ParagraphStyle(name+'_op',parent=styles[parent],**kw)
    s_titulo=ps('T',fontSize=20,textColor=RL_BLANCO,alignment=TA_CENTER,fontName='Helvetica-Bold')
    s_sub=ps('S',fontSize=9,textColor=RL_BLANCO,alignment=TA_CENTER,fontName='Helvetica')
    s_sec=ps('Se',fontSize=11,textColor=RL_AZUL,fontName='Helvetica-Bold',spaceBefore=10,spaceAfter=4)
    s_body=ps('B',fontSize=9,textColor=colors.HexColor('#333333'),fontName='Helvetica',leading=13)
    s_bold=ps('Bo',fontSize=9,textColor=colors.HexColor('#333333'),fontName='Helvetica-Bold')
    s_total=ps('To',fontSize=13,textColor=RL_BLANCO,fontName='Helvetica-Bold',alignment=TA_RIGHT)
    s_footer=ps('F',fontSize=8,textColor=colors.grey,alignment=TA_CENTER)
    s_contact=ps('Co',fontSize=9,textColor=RL_BLANCO,fontName='Helvetica-Bold',alignment=TA_CENTER)
    styles_dict={'footer':s_footer,'contact':s_contact}
    story=[]
    hdr_rows=[[Paragraph("ORDEN DE COMPRA",s_titulo)],[Paragraph(f"No. {cab[1]}  |  Fecha emisión: {cab[2]}  |  Entrega estimada: {cab[3] or 'Por definir'}",s_sub)]]
    logo_disp=bool(LOGO_PATH and os.path.isfile(LOGO_PATH))
    if logo_disp:
        try:
            logo_img=Image(LOGO_PATH); max_w,max_h=5*cm,3*cm; ratio=min(max_w/logo_img.imageWidth,max_h/logo_img.imageHeight)
            logo_img.drawWidth=logo_img.imageWidth*ratio; logo_img.drawHeight=logo_img.imageHeight*ratio
            inner=Table(hdr_rows,colWidths=[11.8*cm]); inner.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),6),('BOTTOMPADDING',(0,0),(-1,-1),6)]))
            ht=Table([[logo_img,inner]],colWidths=[5.4*cm,12.2*cm]); ht.setStyle(TableStyle([('BACKGROUND',(0,0),(0,-1),RL_BLANCO),('BACKGROUND',(1,0),(1,-1),RL_AZUL),('ALIGN',(0,0),(0,-1),'CENTER'),('VALIGN',(0,0),(0,-1),'MIDDLE'),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10)]))
        except: logo_disp=False
    if not logo_disp:
        ht=Table(hdr_rows,colWidths=[17.6*cm]); ht.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),('LEFTPADDING',(0,0),(-1,-1),14)]))
    story.append(ht); story.append(Spacer(1,14))
    story.append(Paragraph("Datos del Proveedor",s_sec)); story.append(HRFlowable(width="100%",thickness=1.5,color=RL_AZUL_MED)); story.append(Spacer(1,6))
    prov_data=[[Paragraph("<b>Proveedor:</b>",s_body),Paragraph(cab[9] or "—",s_body),Paragraph("<b>Contacto:</b>",s_body),Paragraph(cab[10] or "—",s_body)],[Paragraph("<b>Dirección:</b>",s_body),Paragraph(cab[11] or "—",s_body),Paragraph("<b>Email:</b>",s_body),Paragraph(cab[12] or "—",s_body)],[Paragraph("<b>Teléfono:</b>",s_body),Paragraph(cab[13] or "—",s_body),Paragraph("<b>RFC:</b>",s_body),Paragraph(cab[14] or "—",s_body)]]
    pt=Table(prov_data,colWidths=[3*cm,5.8*cm,3*cm,5.8*cm]); pt.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_GRIS),('BOX',(0,0),(-1,-1),0.5,RL_GRIS_BORD),('INNERGRID',(0,0),(-1,-1),0.3,RL_GRIS_BORD),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),6)]))
    story.append(pt); story.append(Spacer(1,10))
    moneda_oc=cab[15] if len(cab)>15 else "USD"; sym_oc="$" if moneda_oc=="USD" else "MX$"
    story.append(Paragraph("Partidas / Materiales Solicitados",s_sec)); story.append(HRFlowable(width="100%",thickness=1.5,color=RL_AZUL_MED)); story.append(Spacer(1,6))
    item_rows=[[Paragraph("<b>Descripción</b>",s_bold),Paragraph("<b>Cant.</b>",s_bold),Paragraph("<b>P. Unitario</b>",s_bold),Paragraph(f"<b>Total {moneda_oc}</b>",s_bold)]]
    subtotal=0
    for it in items:
        item_rows.append([Paragraph(str(it[0]),s_body),Paragraph(str(it[1]),s_body),Paragraph(f"{sym_oc}{it[2]:,.2f}",s_body),Paragraph(f"{sym_oc}{it[3]:,.2f}",s_body)]); subtotal+=it[3]
    if not items: item_rows.append([Paragraph("Sin partidas registradas",s_body),"","",""])
    it_tbl=Table(item_rows,colWidths=[9.6*cm,2*cm,3*cm,3*cm])
    rc=[('BACKGROUND',(0,0),(-1,0),RL_AZUL_MED),('TEXTCOLOR',(0,0),(-1,0),RL_BLANCO),('FONTNAME',(0,0),(-1,0),'Helvetica-Bold'),('BOX',(0,0),(-1,-1),0.5,RL_GRIS_BORD),('INNERGRID',(0,0),(-1,-1),0.3,RL_GRIS_BORD),('TOPPADDING',(0,0),(-1,-1),5),('BOTTOMPADDING',(0,0),(-1,-1),5),('LEFTPADDING',(0,0),(-1,-1),6),('ALIGN',(1,1),(-1,-1),'CENTER'),('ALIGN',(2,1),(-1,-1),'RIGHT'),('ALIGN',(3,1),(-1,-1),'RIGHT')]
    for i in range(1,len(item_rows)): rc.append(('BACKGROUND',(0,i),(-1,i),RL_AZUL_SUV if i%2==1 else RL_BLANCO))
    it_tbl.setStyle(TableStyle(rc)); story.append(it_tbl); story.append(Spacer(1,6))
    total_val=cab[7] or subtotal
    tot=Table([[Paragraph(f"TOTAL ORDEN:  {sym_oc}{total_val:,.2f} {moneda_oc}",s_total)]],colWidths=[17.6*cm])
    tot.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),RL_AZUL),('TOPPADDING',(0,0),(-1,-1),10),('BOTTOMPADDING',(0,0),(-1,-1),10),('RIGHTPADDING',(0,0),(-1,-1),14)]))
    story.append(tot); story.append(Spacer(1,12))
    if cab[6] and cab[6].strip():
        story.append(Paragraph("Notas / Observaciones",s_sec)); story.append(HRFlowable(width="100%",thickness=1.5,color=RL_AZUL_MED))
        story.append(Spacer(1,4)); story.append(Paragraph(cab[6].replace('\n','<br/>'),s_body)); story.append(Spacer(1,10))
    story.append(Spacer(1,20))
    firma_data=[[Paragraph("_______________________________",s_body),Paragraph("_______________________________",s_body)],[Paragraph(f"Autorizado por: {VEF_NOMBRE}",s_bold),Paragraph(f"Proveedor: {cab[9]}",s_bold)]]
    ft=Table(firma_data,colWidths=[8.8*cm,8.8*cm]); ft.setStyle(TableStyle([('ALIGN',(0,0),(-1,-1),'CENTER'),('TOPPADDING',(0,0),(-1,-1),4)])); story.append(ft)
    _pie_vef(story,styles_dict,RL_AZUL_MED)
    def _wm(cv,doc_obj):
        if not (LOGO_PATH and os.path.isfile(LOGO_PATH)): return
        try:
            from reportlab.lib.utils import ImageReader; cv.saveState(); ir=ImageReader(LOGO_PATH); iw,ih=ir.getSize()
            scale=min(12*cm/iw,12*cm/ih); cv.setFillAlpha(0.12); cv.setStrokeAlpha(0.12)
            cv.drawImage(ir,(page_w-iw*scale)/2,(page_h-ih*scale)/2,width=iw*scale,height=ih*scale,preserveAspectRatio=True,mask='auto'); cv.restoreState()
        except: pass
    doc.build(story,onFirstPage=_wm,onLaterPages=_wm)


# ──────────────────────── PÁGINA OC PROVEEDORES ──────────────────────────────
class OrdenesProveedorPage(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self.db=Database()
        self.selected_orden_id=None; self.configure(padding=10); self._build(); self.refresh_list()

    def _build(self):
        nb=ttk.Notebook(self); nb.pack(fill=tk.BOTH,expand=True)
        self.lista_frame=ttk.Frame(nb,padding=8); nb.add(self.lista_frame,text="📋  Órdenes de Compra")
        self._build_lista()
        self.seg_frame=ttk.Frame(nb,padding=8); nb.add(self.seg_frame,text="📝  Seguimientos")
        self._build_seguimientos()

    def _build_lista(self):
        lst=ttk.LabelFrame(self.lista_frame,text="Órdenes a Proveedores",padding=6); lst.pack(fill=tk.BOTH,expand=True)
        self.tree=make_treeview(lst,('id','numero','proveedor','fecha','entrega','total','moneda','estatus','cot_pdf'),('ID','Número OP','Proveedor','Emisión','Entrega Est.','Total','Mon.','Estatus','PDF Cot.'),(40,110,160,85,85,85,50,80,90),height=11)
        self.tree.bind('<<TreeviewSelect>>',self._on_select)
        bf=ttk.Frame(self.lista_frame); bf.pack(fill=tk.X,pady=6)
        for txt,cmd,prim in [("➕  Nueva OC",self.nueva_oc,True),("🔍  Ver Detalle",self.ver_detalle,False),("🔄  Cambiar Estatus",self.cambiar_estatus,False),("📝  Agregar Seguimiento",self.agregar_seguimiento,False),("📎  Adjuntar PDF Cot.",self.adjuntar_cotizacion_pdf,False),("📂  Abrir PDF Cot.",self.abrir_cotizacion_pdf,False),("📄  Generar PDF OC",self.generar_pdf,True),("✉️  Enviar a Proveedor",self.enviar_correo,False)]:
            make_button(bf,txt,cmd,primary=prim).pack(side=tk.LEFT,padx=3)
        res=ttk.LabelFrame(self.lista_frame,text="Detalle rápido",padding=6); res.pack(fill=tk.X,pady=(4,0))
        self.detalle_text=scrolledtext.ScrolledText(res,height=5,state='disabled',bg="#EEF4FC",fg=GRIS_TEXTO,font=('Helvetica',9),relief="flat"); self.detalle_text.pack(fill=tk.X)

    def _build_seguimientos(self):
        lst=ttk.LabelFrame(self.seg_frame,text="Historial de Seguimientos",padding=6); lst.pack(fill=tk.BOTH,expand=True)
        self.tree_seg=make_treeview(lst,('id','orden','fecha','tipo','notas','proxima'),('ID','Orden','Fecha','Tipo','Notas','Próxima Acción'),(45,110,130,80,280,180),height=16)
        bf=ttk.Frame(self.seg_frame); bf.pack(fill=tk.X,pady=6)
        make_button(bf,"🔄  Actualizar",self.refresh_seguimientos).pack(side=tk.LEFT,padx=4); self.refresh_seguimientos()

    def refresh_list(self):
        for r in self.tree.get_children(): self.tree.delete(r)
        self.db.connect(); self.db.execute('SELECT op.id,op.numero_op,p.nombre,op.fecha_emision,op.fecha_entrega,op.total,COALESCE(op.moneda,"USD"),op.estatus,COALESCE(op.cotizacion_ref_pdf,"") FROM ordenes_proveedor op JOIN proveedores p ON op.proveedor_id=p.id ORDER BY op.id DESC')
        palette={'aprobada':'#d4edda','cancelada':'#f8d7da','enviada':'#fff3cd','recibida':'#cce5ff','cerrada':'#e2e3e5','borrador':'#f8f9fa'}
        for row in self.db.fetchall():
            cot_pdf="📎 "+os.path.basename(row[8]) if row[8] else "—"
            self.tree.insert('',tk.END,values=(row[0],row[1],row[2],row[3],row[4] or "—",f"${row[5]:,.2f}" if row[5] else "$0.00",row[6],row[7],cot_pdf),tags=(row[7],))
        for tag,bg in palette.items(): self.tree.tag_configure(tag,background=bg)
        self.db.close()

    def refresh_seguimientos(self):
        for r in self.tree_seg.get_children(): self.tree_seg.delete(r)
        self.db.connect(); self.db.execute('SELECT s.id,op.numero_op,s.fecha,s.tipo,s.notas,s.proxima_accion FROM seguimientos_oc s JOIN ordenes_proveedor op ON s.orden_id=op.id ORDER BY s.id DESC')
        for row in self.db.fetchall(): self.tree_seg.insert('',tk.END,values=row)
        self.db.close()

    def _on_select(self,_):
        sel=self.tree.selection()
        if not sel: return
        v=self.tree.item(sel[0])['values']; self.selected_orden_id=v[0]; self._mostrar_resumen(v[0])

    def _mostrar_resumen(self,oid):
        self.db.connect(); self.db.execute('SELECT op.numero_op,p.nombre,p.contacto,op.fecha_emision,op.fecha_entrega,op.total,op.estatus,op.condiciones_pago,COALESCE(op.cotizacion_ref_pdf,"") FROM ordenes_proveedor op JOIN proveedores p ON op.proveedor_id=p.id WHERE op.id=?',(oid,))
        r=self.db.fetchone(); self.db.close()
        if not r: return
        cot_pdf_info=f"PDF Cot.: {os.path.basename(r[8])}" if r[8] else "Sin PDF cotización"
        txt=f"Orden:  {r[0]}    Proveedor: {r[1]}    Contacto: {r[2]}\nEmisión: {r[3]}    Entrega: {r[4] or 'N/D'}    Total: ${r[5]:,.2f}    Estatus: {r[6].upper()}\nCond. Pago: {r[7] or '—'}    {cot_pdf_info}"
        self.detalle_text.config(state='normal'); self.detalle_text.delete(1.0,tk.END); self.detalle_text.insert(1.0,txt); self.detalle_text.config(state='disabled')

    def nueva_oc(self): NuevaOrdenProveedorDialog(self)
    def ver_detalle(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        DetalleOrdenProveedorDialog(self,self.selected_orden_id)
    def cambiar_estatus(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        CambiarEstatusOCDialog(self,self.selected_orden_id)
    def agregar_seguimiento(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        SeguimientoOCDialog(self,self.selected_orden_id)

    def adjuntar_cotizacion_pdf(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden primero."); return
        path=filedialog.askopenfilename(title="Seleccionar PDF de cotización de referencia",filetypes=[("PDF","*.pdf"),("Todos los archivos","*.*")])
        if not path: return
        db=Database(); db.connect(); db.execute("UPDATE ordenes_proveedor SET cotizacion_ref_pdf=? WHERE id=?",(path,self.selected_orden_id)); db.commit(); db.close()
        self.refresh_list(); self.app.set_status(f"PDF cotización adjunto: {os.path.basename(path)}")
        messagebox.showinfo("PDF adjunto",f"PDF de cotización adjunto:\n{os.path.basename(path)}")

    def abrir_cotizacion_pdf(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        db=Database(); db.connect(); db.execute("SELECT cotizacion_ref_pdf FROM ordenes_proveedor WHERE id=?",(self.selected_orden_id,)); r=db.fetchone(); db.close()
        if not r or not r[0]: messagebox.showinfo("Sin PDF","Esta OC no tiene PDF de cotización adjunto."); return
        if not os.path.isfile(r[0]): messagebox.showerror("No encontrado",f"El archivo no se encontró:\n{r[0]}"); return
        os.startfile(r[0]) if os.name=='nt' else os.system(f'xdg-open "{r[0]}"')

    def generar_pdf(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        self.db.connect(); self.db.execute("SELECT numero_op FROM ordenes_proveedor WHERE id=?",(self.selected_orden_id,)); row=self.db.fetchone(); self.db.close()
        num=(row[0] or str(self.selected_orden_id)).replace('/','- ')
        filename=filedialog.asksaveasfilename(defaultextension=".pdf",filetypes=[("Archivo PDF","*.pdf")],initialfile=f"OrdenCompra_{num}.pdf",title="Guardar Orden de Compra como PDF")
        if not filename: return
        try:
            generar_pdf_orden_proveedor(self.selected_orden_id,filename)
            messagebox.showinfo("PDF generado",f"PDF guardado en:\n{filename}"); self.app.set_status(f"PDF OC generado: {os.path.basename(filename)}")
        except Exception as e:
            messagebox.showerror("Error al generar PDF",str(e)); self.app.set_status("Error al generar PDF OC",ok=False)

    def enviar_correo(self):
        if not self.selected_orden_id: messagebox.showwarning("Sin selección","Seleccione una orden."); return
        oid=self.selected_orden_id; tmp=os.path.join(tempfile.gettempdir(),f"orden_proveedor_{oid}.pdf")
        try: generar_pdf_orden_proveedor(oid,tmp)
        except Exception as e: messagebox.showerror("Error",f"No se pudo generar el PDF:\n{e}"); return
        self.db.connect(); self.db.execute('SELECT op.numero_op,p.email,p.nombre,p.contacto,COALESCE(op.cotizacion_ref_pdf,"") FROM ordenes_proveedor op JOIN proveedores p ON op.proveedor_id=p.id WHERE op.id=?',(oid,))
        row=self.db.fetchone(); self.db.close()
        CorreoOrdenProveedorDialog(self,oid,tmp,row[0] if row else str(oid),row[1] if row else "",row[2] if row else "",row[3] if row else "",cot_pdf_path=row[4] if row else "")


# ─── Diálogos OC Proveedor ───────────────────────────────────────────────────
class NuevaOrdenProveedorDialog(tk.Toplevel):
    def __init__(self,parent):
        super().__init__(parent); self.parent=parent; self.title("Nueva Orden de Compra a Proveedor")
        self.geometry("860x720"); self.configure(bg=GRIS_CLARO); self.db=Database()
        self.items=[]; self.proveedores=self._load_proveedores(); self.cot_pdf_path=""; self._build()

    def _load_proveedores(self):
        self.db.connect(); self.db.execute("SELECT id,nombre,contacto,condiciones_pago FROM proveedores ORDER BY nombre")
        r=self.db.fetchall(); self.db.close(); return r

    def _build(self):
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(fill=tk.X)
        tk.Label(hdr,text="  Nueva Orden de Compra — Proveedor",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',12,'bold')).pack(side=tk.LEFT,pady=10)
        canvas=tk.Canvas(self,bg=GRIS_CLARO,highlightthickness=0); sb=ttk.Scrollbar(self,orient="vertical",command=canvas.yview)
        self.sf=ttk.Frame(canvas); self.sf.bind("<Configure>",lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0),window=self.sf,anchor="nw"); canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT,fill=tk.BOTH,expand=True); sb.pack(side=tk.RIGHT,fill=tk.Y)
        canvas.bind_all("<MouseWheel>",lambda e: canvas.yview_scroll(int(-1*(e.delta/120)),"units"))
        f=self.sf; pad=dict(pady=5,padx=8)
        ttk.Label(f,text="Proveedor *").grid(row=0,column=0,sticky=tk.W,**pad)
        self.combo_prov=ttk.Combobox(f,state="readonly",width=60)
        self.combo_prov['values']=[f"{p[0]} – {p[1]}" for p in self.proveedores]
        self.combo_prov.grid(row=0,column=1,**pad); self.combo_prov.bind("<<ComboboxSelected>>",self._on_prov_select)
        ttk.Label(f,text="Moneda *").grid(row=1,column=0,sticky=tk.W,**pad)
        mf=ttk.Frame(f); mf.grid(row=1,column=1,sticky=tk.W,**pad); self.moneda_var=tk.StringVar(value="USD")
        tk.Radiobutton(mf,text="USD  (Dólares)",variable=self.moneda_var,value="USD",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT,padx=(0,20))
        tk.Radiobutton(mf,text="MXN  (Pesos MXN)",variable=self.moneda_var,value="MXN",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT)
        for i,(lbl,attr,default) in enumerate([("Fecha Entrega Estimada","entry_entrega",datetime.date.today().strftime("%Y-%m-%d")),("Condiciones de Pago","entry_pago",""),("Lugar de Entrega","entry_lugar","Planta VEF Automatización")],2):
            ttk.Label(f,text=lbl).grid(row=i,column=0,sticky=tk.W,**pad)
            e=ttk.Entry(f,width=60); e.insert(0,default); e.grid(row=i,column=1,**pad); setattr(self,attr,e)
        ttk.Label(f,text="Notas / Observaciones").grid(row=5,column=0,sticky=tk.NW,**pad)
        self.text_notas=scrolledtext.ScrolledText(f,width=60,height=3,font=('Helvetica',9)); self.text_notas.grid(row=5,column=1,**pad)
        ttk.Label(f,text="PDF Cotización (ref.)").grid(row=6,column=0,sticky=tk.W,**pad)
        cot_frame=ttk.Frame(f); cot_frame.grid(row=6,column=1,sticky=tk.W,**pad)
        self.lbl_cot_pdf=ttk.Label(cot_frame,text="Sin PDF adjunto",foreground="#888888",font=('Helvetica',8,'italic')); self.lbl_cot_pdf.pack(side=tk.LEFT)
        make_button(cot_frame,"📎  Seleccionar PDF",self._seleccionar_cot_pdf).pack(side=tk.LEFT,padx=(10,0))
        make_button(cot_frame,"✖  Quitar",self._quitar_cot_pdf).pack(side=tk.LEFT,padx=4)
        items_lf=ttk.LabelFrame(f,text="Partidas / Materiales",padding=8); items_lf.grid(row=7,column=0,columnspan=2,sticky=tk.EW,**pad)
        self.tree_items=make_treeview(items_lf,('desc','cant','pu','total'),('Descripción','Cantidad','P. Unitario','Total'),(340,70,120,120),height=5)
        ibf=ttk.Frame(f); ibf.grid(row=8,column=0,columnspan=2,pady=4)
        make_button(ibf,"➕ Agregar Partida",self.agregar_item,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(ibf,"🗑 Eliminar Partida",self.eliminar_item).pack(side=tk.LEFT,padx=4)
        self.lbl_total=ttk.Label(f,text="Total:  $0.00 USD",font=('Helvetica',13,'bold'),foreground=AZUL_OSCURO); self.lbl_total.grid(row=9,column=0,columnspan=2,pady=10)
        bf=ttk.Frame(f); bf.grid(row=10,column=0,columnspan=2,pady=12)
        make_button(bf,"💾  Guardar Orden",self.guardar,primary=True).pack(side=tk.LEFT,padx=6)
        make_button(bf,"✖  Cancelar",self.destroy).pack(side=tk.LEFT,padx=6)

    def _seleccionar_cot_pdf(self):
        path=filedialog.askopenfilename(title="Seleccionar PDF de cotización",filetypes=[("PDF","*.pdf"),("Todos","*.*")])
        if path: self.cot_pdf_path=path; self.lbl_cot_pdf.config(text=f"📎 {os.path.basename(path)}",foreground=VERDE_OK)

    def _quitar_cot_pdf(self): self.cot_pdf_path=""; self.lbl_cot_pdf.config(text="Sin PDF adjunto",foreground="#888888")

    def _on_prov_select(self,_):
        ps=self.combo_prov.get()
        if not ps: return
        prov_id=int(ps.split(' – ')[0]); prov=next((p for p in self.proveedores if p[0]==prov_id),None)
        if prov and prov[3]: self.entry_pago.delete(0,tk.END); self.entry_pago.insert(0,prov[3])

    def agregar_item(self): ItemOrdenDialog(self)
    def eliminar_item(self):
        sel=self.tree_items.selection()
        if not sel: return
        v=self.tree_items.item(sel[0])['values']
        for it in self.items:
            if str(it[0])==str(v[0]): self.items.remove(it); break
        self.tree_items.delete(sel[0]); self._recalc()

    def adicionar_item(self,desc,cant,pu,total):
        moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.items.append((desc,cant,pu,total))
        self.tree_items.insert('',tk.END,values=(desc,cant,f"{sym}{pu:,.2f}",f"{sym}{total:,.2f}")); self._recalc()

    def _recalc(self):
        total=sum(i[3] for i in self.items); moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")

    def guardar(self):
        ps=self.combo_prov.get()
        if not ps: messagebox.showerror("Campo requerido","Seleccione un proveedor."); return
        prov_id=int(ps.split(' – ')[0]); moneda=self.moneda_var.get()
        hoy=datetime.date.today(); fecha_str=hoy.strftime("%Y%m%d")
        self.db.connect(); self.db.execute("SELECT COUNT(*) FROM ordenes_proveedor WHERE numero_op LIKE ?",(f"%{fecha_str}%",))
        count=self.db.fetchone()[0]+1; numero=f"OCP-{fecha_str}-{count:03d}"; total=sum(i[3] for i in self.items)
        self.db.execute('INSERT INTO ordenes_proveedor(proveedor_id,numero_op,fecha_entrega,condiciones_pago,lugar_entrega,notas,total,moneda,estatus,cotizacion_ref_pdf) VALUES(?,?,?,?,?,?,?,?,"borrador",?)',
            (prov_id,numero,self.entry_entrega.get().strip(),self.entry_pago.get().strip(),self.entry_lugar.get().strip(),self.text_notas.get('1.0',tk.END).strip(),total,moneda,self.cot_pdf_path or None))
        oid=self.db.lastrowid()
        for it in self.items: self.db.execute('INSERT INTO items_orden_proveedor(orden_id,descripcion,cantidad,precio_unitario,total) VALUES(?,?,?,?,?)',(oid,it[0],it[1],it[2],it[3]))
        self.db.commit(); self.db.close()
        messagebox.showinfo("Orden creada",f"Orden {numero} guardada en {moneda} (ID {oid})."); self.parent.refresh_list(); self.destroy()


class ItemOrdenDialog(tk.Toplevel):
    def __init__(self,parent):
        super().__init__(parent); self.parent=parent; self.title("Agregar Partida")
        self.geometry("520x220"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        hdr=tk.Frame(self,bg=AZUL_MEDIO,height=36); hdr.pack(fill=tk.X)
        tk.Label(hdr,text="  Agregar Partida / Material",bg=AZUL_MEDIO,fg=BLANCO,font=('Helvetica',10,'bold')).pack(side=tk.LEFT,pady=8)
        f=ttk.Frame(self,padding=14); f.pack(fill=tk.BOTH,expand=True)
        ttk.Label(f,text="Descripción *").grid(row=0,column=0,sticky=tk.W,pady=6)
        self.entry_desc=ttk.Entry(f,width=48); self.entry_desc.grid(row=0,column=1,pady=6,padx=8)
        ttk.Label(f,text="Cantidad *").grid(row=1,column=0,sticky=tk.W,pady=6)
        self.entry_cant=ttk.Entry(f,width=20); self.entry_cant.grid(row=1,column=1,sticky=tk.W,pady=6,padx=8)
        ttk.Label(f,text="Precio Unitario *").grid(row=2,column=0,sticky=tk.W,pady=6)
        self.entry_pu=ttk.Entry(f,width=20); self.entry_pu.grid(row=2,column=1,sticky=tk.W,pady=6,padx=8)
        bf=ttk.Frame(f); bf.grid(row=3,column=0,columnspan=2,pady=12)
        make_button(bf,"✔  Aceptar",self._aceptar,primary=True).pack(side=tk.LEFT,padx=6)
        make_button(bf,"✖  Cancelar",self.destroy).pack(side=tk.LEFT,padx=6)

    def _aceptar(self):
        desc=self.entry_desc.get().strip()
        if not desc: messagebox.showerror("Requerido","Descripción obligatoria."); return
        try:
            cant=int(self.entry_cant.get().strip()); pu=float(self.entry_pu.get().strip())
            if cant<=0 or pu<=0: raise ValueError
        except ValueError: messagebox.showerror("Valor inválido","Cantidad y precio deben ser números positivos."); return
        self.parent.adicionar_item(desc,cant,pu,cant*pu); self.destroy()


class DetalleOrdenProveedorDialog(tk.Toplevel):
    def __init__(self,parent,oid):
        super().__init__(parent); self.title("Detalle Orden de Compra"); self.geometry("860x600"); self.configure(bg=GRIS_CLARO)
        db=Database(); db.connect()
        db.execute('SELECT op.*,p.nombre,p.contacto,p.direccion,p.email,p.rfc FROM ordenes_proveedor op JOIN proveedores p ON op.proveedor_id=p.id WHERE op.id=?',(oid,))
        row=db.fetchone()
        if not row: self.destroy(); return
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(fill=tk.X)
        tk.Label(hdr,text=f"  Orden: {row[2]}",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',12,'bold')).pack(side=tk.LEFT,pady=10)
        txt=scrolledtext.ScrolledText(self,wrap=tk.WORD,font=('Courier',9),bg="#EEF4FC",relief="flat")
        txt.pack(fill=tk.BOTH,expand=True,padx=12,pady=10)
        try: cot_pdf=row[11] or ""
        except: cot_pdf=""
        try: prov_nombre=row[12] or ""; prov_contact=row[13] or ""; prov_dir=row[14] or ""; prov_email=row[15] or ""; prov_rfc=row[16] or ""
        except: prov_nombre=prov_contact=prov_dir=prov_email=prov_rfc=""
        content=f"\n{'─'*80}\n  ORDEN DE COMPRA No. {row[2]}\n  Fecha Emisión: {row[3]}   ·   Entrega Estimada: {row[4] or 'N/D'}\n  Proveedor: {prov_nombre}   ·   Contacto: {prov_contact}\n{'─'*80}\n  Condiciones de Pago : {row[5] or '—'}\n  Lugar de Entrega    : {row[6] or '—'}\n  Notas               : {row[7] or '—'}\n  TOTAL               : ${row[8]:,.2f} USD\n  ESTATUS             : {row[9].upper()}\n  PDF Cotización ref. : {os.path.basename(cot_pdf) if cot_pdf else '—'}\n{'─'*80}\n"
        db.execute("SELECT descripcion,cantidad,precio_unitario,total FROM items_orden_proveedor WHERE orden_id=?",(oid,))
        items=db.fetchall(); db.close()
        if items:
            content+=f"\n{'Descripción':<44} {'Cant':>5}  {'P.Unit':>12}  {'Total':>12}\n"+"─"*80+"\n"
            for it in items: content+=f"{str(it[0])[:43]:<44} {it[1]:>5}  ${it[2]:>11,.2f}  ${it[3]:>11,.2f}\n"
        txt.insert(tk.END,content); txt.config(state='disabled')


class CambiarEstatusOCDialog(tk.Toplevel):
    def __init__(self,parent,oid):
        super().__init__(parent); self.parent=parent; self.oid=oid; self.title("Cambiar Estatus OC")
        self.geometry("320x180"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        ttk.Label(self,text="Nuevo estatus de la orden:",font=('Helvetica',10)).pack(pady=(20,8))
        self.combo=ttk.Combobox(self,state='readonly',width=30,values=['borrador','enviada','aprobada','recibida','cancelada','cerrada']); self.combo.pack(pady=6)
        make_button(self,"✔  Actualizar",self._actualizar,primary=True).pack(pady=14)

    def _actualizar(self):
        val=self.combo.get()
        if not val: return
        db=Database(); db.connect(); db.execute("UPDATE ordenes_proveedor SET estatus=? WHERE id=?",(val,self.oid)); db.commit(); db.close()
        messagebox.showinfo("Actualizado",f"Estatus cambiado a '{val}'."); self.parent.refresh_list(); self.destroy()


class SeguimientoOCDialog(tk.Toplevel):
    def __init__(self,parent,oid):
        super().__init__(parent); self.parent=parent; self.oid=oid; self.title("Registro de Seguimiento — OC Proveedor")
        self.geometry("440x320"); self.configure(bg=GRIS_CLARO); self.resizable(False,False)
        ttk.Label(self,text="Tipo de contacto:").pack(pady=(18,4))
        self.combo=ttk.Combobox(self,state='readonly',width=30,values=['llamada','correo','reunión','whatsapp','visita']); self.combo.pack(pady=4)
        ttk.Label(self,text="Notas:").pack(pady=(10,4))
        self.text_notas=scrolledtext.ScrolledText(self,height=5,font=('Helvetica',9)); self.text_notas.pack(padx=14,fill=tk.X)
        ttk.Label(self,text="Próxima acción:").pack(pady=(10,4))
        self.entry_prox=ttk.Entry(self,width=44); self.entry_prox.pack(pady=4)
        make_button(self,"💾  Guardar",self._guardar,primary=True).pack(pady=14)

    def _guardar(self):
        tipo=self.combo.get()
        if not tipo: messagebox.showerror("Requerido","Seleccione el tipo."); return
        db=Database(); db.connect(); db.execute("INSERT INTO seguimientos_oc(orden_id,tipo,notas,proxima_accion) VALUES(?,?,?,?)",(self.oid,tipo,self.text_notas.get('1.0',tk.END).strip(),self.entry_prox.get().strip()))
        db.commit(); db.close(); messagebox.showinfo("Guardado","Seguimiento registrado."); self.parent.refresh_seguimientos(); self.destroy()


class CorreoOrdenProveedorDialog(tk.Toplevel):
    def __init__(self,parent,oid,pdf_path,numero,email_prov="",nombre_prov="",contacto_prov="",cot_pdf_path=""):
        super().__init__(parent); self.pdf_path=pdf_path; self.cot_pdf_path=cot_pdf_path
        self.title("Enviar Orden de Compra — Zoho Mail"); self.geometry("580x640")
        self.configure(bg=GRIS_CLARO); self.resizable(True,True); self.minsize(540,580)
        self._build(numero,email_prov,nombre_prov,contacto_prov)

    def _build(self,numero,email_prov,nombre_prov,contacto_prov):
        hdr=tk.Frame(self,bg=AZUL_OSCURO,height=44); hdr.pack(side=tk.TOP,fill=tk.X); hdr.pack_propagate(False)
        tk.Label(hdr,text="  ✉  Enviar Orden de Compra — Zoho Mail",bg=AZUL_OSCURO,fg=BLANCO,font=('Helvetica',11,'bold')).pack(side=tk.LEFT,pady=10)
        outer=tk.Frame(self,bg=GRIS_CLARO); outer.pack(fill=tk.BOTH,expand=True)
        cv=tk.Canvas(outer,bg=GRIS_CLARO,highlightthickness=0); vsb=ttk.Scrollbar(outer,orient="vertical",command=cv.yview)
        cv.configure(yscrollcommand=vsb.set); vsb.pack(side=tk.RIGHT,fill=tk.Y); cv.pack(side=tk.LEFT,fill=tk.BOTH,expand=True)
        frame=ttk.Frame(cv,padding=16); fid=cv.create_window((0,0),window=frame,anchor="nw")
        frame.bind("<Configure>",lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>",lambda e: cv.itemconfig(fid,width=e.width))
        cv.bind_all("<MouseWheel>",lambda e: cv.yview_scroll(int(-1*(e.delta/120)),"units"))
        row=0
        if nombre_prov:
            ttk.Label(frame,text=f"Proveedor: {nombre_prov}"+(f"  |  Contacto: {contacto_prov}" if contacto_prov else ""),foreground=AZUL_MEDIO,font=('Helvetica',9,'italic')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(0,8)); row+=1
        if self.cot_pdf_path and os.path.isfile(self.cot_pdf_path):
            cot_info=f"📎 PDF cotización adjunto: {os.path.basename(self.cot_pdf_path)}"; cot_color=VERDE_OK
        elif self.cot_pdf_path:
            cot_info=f"⚠ PDF cotización no encontrado: {os.path.basename(self.cot_pdf_path)}"; cot_color=NARANJA_WARN
        else:
            cot_info="ℹ Sin PDF de cotización adjunto"; cot_color="#888888"
        ttk.Label(frame,text=cot_info,foreground=cot_color,font=('Helvetica',8,'italic')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(0,6)); row+=1
        REMITENTE_FIJO="soporte.ventas@vef-automatizacion.com"; PASSWORD_FIJO="Brabata2323!"
        ttk.Label(frame,text="─── Remitente (VEF Automatización) ───",foreground=AZUL_OSCURO,font=('Helvetica',9,'bold')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(4,6)); row+=1
        for lbl,attr,default,es_pass in [("Correo remitente:","entry_from",REMITENTE_FIJO,False),("Contraseña:","entry_pass",PASSWORD_FIJO,True)]:
            ttk.Label(frame,text=lbl).grid(row=row,column=0,sticky=tk.W,pady=5)
            e=ttk.Entry(frame,width=40,show='*' if es_pass else ''); e.insert(0,default); e.config(state='readonly')
            e.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); setattr(self,attr,e); row+=1
        ttk.Label(frame,text="✔ Cuenta configurada: VEF Automatización",foreground=VERDE_OK,font=('Helvetica',8)).grid(row=row,column=1,sticky=tk.W,padx=8); row+=1
        ttk.Label(frame,text="Servidor SMTP:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.combo_smtp=ttk.Combobox(frame,state="readonly",width=37,values=["smtp.zoho.com  (puerto 587 – TLS)","smtp.zoho.com  (puerto 465 – SSL)","smtp.zoho.eu   (puerto 587 – TLS)","smtp.zoho.eu   (puerto 465 – SSL)"])
        self.combo_smtp.current(0); self.combo_smtp.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="─── Destinatario (Proveedor) ───",foreground=AZUL_OSCURO,font=('Helvetica',9,'bold')).grid(row=row,column=0,columnspan=2,sticky=tk.W,pady=(10,6)); row+=1
        ttk.Label(frame,text="Para *:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_to=ttk.Entry(frame,width=40); self.entry_to.insert(0,email_prov or "")
        self.entry_to.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="✔ Email obtenido del registro del proveedor" if email_prov else "⚠ Este proveedor no tiene email registrado",foreground=VERDE_OK if email_prov else NARANJA_WARN,font=('Helvetica',8)).grid(row=row,column=1,sticky=tk.W,padx=8); row+=1
        ttk.Label(frame,text="CC (opcional):").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_cc=ttk.Entry(frame,width=40); self.entry_cc.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="Asunto *:").grid(row=row,column=0,sticky=tk.W,pady=5)
        self.entry_asunto=ttk.Entry(frame,width=40); self.entry_asunto.insert(0,f"Orden de Compra {numero} — {VEF_NOMBRE}")
        self.entry_asunto.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Label(frame,text="Mensaje:").grid(row=row,column=0,sticky=tk.NW,pady=5)
        self.text_msg=scrolledtext.ScrolledText(frame,height=7,width=38,font=('Helvetica',9))
        adj_cot=(f"\n\nAdjunto también el PDF de cotización de referencia: {os.path.basename(self.cot_pdf_path)}.") if (self.cot_pdf_path and os.path.isfile(self.cot_pdf_path)) else ""
        self.text_msg.insert('1.0',f"Estimado/a {contacto_prov or nombre_prov or 'estimado proveedor'},\n\nAdjunto la Orden de Compra {numero} emitida por {VEF_NOMBRE}.{adj_cot}\n\nLe pedimos confirmar la recepción y disponibilidad de los materiales.\n\nAtentamente,\n{VEF_NOMBRE}\nTel: {VEF_TELEFONO}\nCorreo: {VEF_CORREO}")
        self.text_msg.grid(row=row,column=1,pady=5,padx=8,sticky=tk.W); row+=1
        ttk.Separator(frame,orient='horizontal').grid(row=row,column=0,columnspan=2,sticky=tk.EW,pady=10); row+=1
        bf=ttk.Frame(frame); bf.grid(row=row,column=0,columnspan=2,pady=(4,16))
        tk.Button(bf,text="  ✉   ENVIAR ORDEN DE COMPRA   ",command=self._enviar,bg=AZUL_MEDIO,fg=BLANCO,font=('Helvetica',11,'bold'),relief="flat",cursor="hand2",activebackground=AZUL_CLARO,activeforeground=BLANCO,padx=18,pady=10).pack(side=tk.LEFT,padx=8)
        tk.Button(bf,text="✖  Cancelar",command=self.destroy,bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',9),relief="flat",cursor="hand2",activebackground="#E0E0E0",padx=10,pady=10).pack(side=tk.LEFT,padx=4)

    def _enviar(self):
        self.entry_from.config(state='normal'); self.entry_pass.config(state='normal')
        remitente=self.entry_from.get().strip(); password=self.entry_pass.get().strip()
        self.entry_from.config(state='readonly'); self.entry_pass.config(state='readonly')
        dest=self.entry_to.get().strip(); cc=self.entry_cc.get().strip()
        asunto=self.entry_asunto.get().strip(); mensaje=self.text_msg.get('1.0',tk.END).strip()
        smtp_sel=self.combo_smtp.get()
        if not all([remitente,password,dest,asunto]): messagebox.showerror("Campos incompletos","Destinatario y asunto son obligatorios."); return
        use_ssl="465" in smtp_sel; smtp_host=smtp_sel.split()[0]; smtp_port=465 if use_ssl else 587
        try:
            msg=MIMEMultipart(); msg['From']=remitente; msg['To']=dest; msg['Subject']=asunto
            if cc: msg['Cc']=cc
            msg.attach(MIMEText(mensaje,'plain','utf-8'))
            with open(self.pdf_path,"rb") as f:
                part=MIMEBase('application','octet-stream'); part.set_payload(f.read()); encoders.encode_base64(part)
                part.add_header('Content-Disposition',f'attachment; filename="{os.path.basename(self.pdf_path)}"'); msg.attach(part)
            if self.cot_pdf_path and os.path.isfile(self.cot_pdf_path):
                with open(self.cot_pdf_path,"rb") as f:
                    part2=MIMEBase('application','octet-stream'); part2.set_payload(f.read()); encoders.encode_base64(part2)
                    part2.add_header('Content-Disposition',f'attachment; filename="Cotizacion_{os.path.basename(self.cot_pdf_path)}"'); msg.attach(part2)
            recipients=[dest]+([cc] if cc else [])
            if use_ssl:
                import ssl; ctx=ssl.create_default_context()
                with smtplib.SMTP_SSL(smtp_host,smtp_port,context=ctx) as server: server.login(remitente,password); server.sendmail(remitente,recipients,msg.as_bytes())
            else:
                with smtplib.SMTP(smtp_host,smtp_port) as server: server.ehlo(); server.starttls(); server.ehlo(); server.login(remitente,password); server.sendmail(remitente,recipients,msg.as_bytes())
            messagebox.showinfo("✔ Correo enviado",f"Orden enviada correctamente a:\n{dest}"+(f"\nCC: {cc}" if cc else "")); self.destroy()
        except smtplib.SMTPAuthenticationError: messagebox.showerror("Error de autenticación","Verifica usuario y contraseña Zoho.")
        except Exception as e: messagebox.showerror("Error al enviar",str(e))


# ──────────────────────── EDITAR COTIZACIÓN ──────────────────────────────────
class EditarCotizacionDialog(tk.Toplevel):
    def __init__(self,parent,cot_id):
        super().__init__(parent); self.parent=parent; self.cot_id=cot_id; self.db=Database()
        self.items=[]; self.title("Modificar Cotización"); self.geometry("880x760"); self.configure(bg=GRIS_CLARO)
        self._load_data(); self._build(); self._populate()

    def _load_data(self):
        self.db.connect()
        self.db.execute('SELECT c.id,c.numero_cotizacion,c.fecha_emision,c.validez_hasta,c.alcance_tecnico,c.notas_importantes,c.comentarios_generales,c.servicio_postventa,c.condiciones_entrega,c.condiciones_pago,c.garantia,c.responsabilidad,c.total,c.estatus,COALESCE(c.moneda,"USD"),c.validez,c.fuerza_mayor,c.ley_aplicable,c.proyecto_id,p.nombre AS proy_nombre,cl.nombre AS cli_nombre FROM cotizaciones c JOIN proyectos p ON c.proyecto_id=p.id JOIN clientes cl ON p.cliente_id=cl.id WHERE c.id=?',(self.cot_id,))
        self.data=self.db.fetchone()
        self.db.execute('SELECT id,descripcion,cantidad,precio_unitario,total FROM items_cotizacion WHERE cotizacion_id=? ORDER BY id',(self.cot_id,)); self.items_db=self.db.fetchall()
        self.db.execute('SELECT p.id,p.nombre,cl.nombre FROM proyectos p JOIN clientes cl ON p.cliente_id=cl.id ORDER BY p.nombre'); self.proyectos=self.db.fetchall()
        self.db.close()
        for it in self.items_db: self.items.append((it[1],it[2],it[3],it[4]))

    def _build(self):
        hdr=tk.Frame(self,bg=AZUL_MEDIO,height=44); hdr.pack(fill=tk.X); hdr.pack_propagate(False)
        tk.Label(hdr,text=f"  ✏️  Modificar Cotización  —  {self.data[1]}",bg=AZUL_MEDIO,fg=BLANCO,font=('Helvetica',12,'bold')).pack(side=tk.LEFT,pady=10)
        outer=tk.Frame(self,bg=GRIS_CLARO); outer.pack(fill=tk.BOTH,expand=True)
        cv=tk.Canvas(outer,bg=GRIS_CLARO,highlightthickness=0); vsb=ttk.Scrollbar(outer,orient="vertical",command=cv.yview)
        cv.configure(yscrollcommand=vsb.set); vsb.pack(side=tk.RIGHT,fill=tk.Y); cv.pack(side=tk.LEFT,fill=tk.BOTH,expand=True)
        f=ttk.Frame(cv,padding=14); fid=cv.create_window((0,0),window=f,anchor="nw")
        f.bind("<Configure>",lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.bind("<Configure>",lambda e: cv.itemconfig(fid,width=e.width))
        cv.bind_all("<MouseWheel>",lambda e: cv.yview_scroll(int(-1*(e.delta/120)),"units"))
        self.sf=f; pad=dict(pady=5,padx=8)
        ttk.Label(f,text="Proyecto *").grid(row=0,column=0,sticky=tk.W,**pad)
        self.combo_proyecto=ttk.Combobox(f,state="readonly",width=60)
        self.combo_proyecto['values']=[f"{p[0]} – {p[1]}  (Cliente: {p[2]})" for p in self.proyectos]
        self.combo_proyecto.grid(row=0,column=1,**pad)
        ttk.Label(f,text="Moneda *").grid(row=1,column=0,sticky=tk.W,**pad)
        mf=ttk.Frame(f); mf.grid(row=1,column=1,sticky=tk.W,**pad); self.moneda_var=tk.StringVar(value="USD")
        tk.Radiobutton(mf,text="USD  (Dólares)",variable=self.moneda_var,value="USD",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT,padx=(0,20))
        tk.Radiobutton(mf,text="MXN  (Pesos MXN)",variable=self.moneda_var,value="MXN",bg=GRIS_CLARO,fg=GRIS_TEXTO,font=('Helvetica',10,'bold'),activebackground=GRIS_CLARO,command=self._recalc).pack(side=tk.LEFT)
        text_fields=[("Alcance Técnico *","text_alcance",5),("Notas Importantes","text_notas",3),("Comentarios Generales","text_comentarios",4),("Servicio Postventa","text_postventa",3),("Condic. Entrega y Pago","text_entrega",4),("Garantía","text_garantia",5),("Validez","text_validez",2),("Fuerza Mayor","text_fuerza",3),("Ley Aplicable","text_ley",2)]
        for i,(lbl,attr,h) in enumerate(text_fields,2):
            ttk.Label(f,text=lbl).grid(row=i,column=0,sticky=tk.NW,**pad)
            w=scrolledtext.ScrolledText(f,width=65,height=h,font=('Helvetica',9)); w.grid(row=i,column=1,**pad); setattr(self,attr,w)
        base=len(text_fields)+2
        items_lf=ttk.LabelFrame(f,text="Partidas / Items",padding=8); items_lf.grid(row=base,column=0,columnspan=2,sticky=tk.EW,**pad)
        self.tree_items=make_treeview(items_lf,('desc','cant','pu','total'),('Descripción','Cantidad','P. Unitario','Total'),(340,70,120,120),height=5)
        ibf=ttk.Frame(f); ibf.grid(row=base+1,column=0,columnspan=2,pady=4)
        make_button(ibf,"➕ Agregar Partida",self._agregar_item,primary=True).pack(side=tk.LEFT,padx=4)
        make_button(ibf,"🗑 Eliminar Partida",self._eliminar_item).pack(side=tk.LEFT,padx=4)
        self.lbl_total=ttk.Label(f,text="Total:  $0.00 USD",font=('Helvetica',13,'bold'),foreground=AZUL_OSCURO); self.lbl_total.grid(row=base+2,column=0,columnspan=2,pady=10)
        bf=ttk.Frame(f); bf.grid(row=base+3,column=0,columnspan=2,pady=14)
        make_button(bf,"💾  Guardar Cambios",self._guardar,primary=True).pack(side=tk.LEFT,padx=6)
        make_button(bf,"✖  Cancelar",self.destroy).pack(side=tk.LEFT,padx=6)

    def _populate(self):
        d=self.data
        for idx,p in enumerate(self.proyectos):
            if p[0]==d[18]: self.combo_proyecto.current(idx); break
        self.moneda_var.set(d[14] or "USD")
        for attr,val in [("text_alcance",d[4]),("text_notas",d[5]),("text_comentarios",d[6]),("text_postventa",d[7]),("text_entrega",d[8]),("text_garantia",d[10]),("text_validez",d[15]),("text_fuerza",d[16]),("text_ley",d[17])]:
            w=getattr(self,attr); w.delete('1.0',tk.END)
            if val: w.insert('1.0',val)
        sym="$" if (d[14] or "USD")=="USD" else "MX$"
        for it in self.items: self.tree_items.insert('',tk.END,values=(it[0],it[1],f"{sym}{it[2]:,.2f}",f"{sym}{it[3]:,.2f}"))
        self._recalc()

    def _agregar_item(self): ItemDialog(self)
    def adicionar_item(self,desc,cant,pu,total):
        moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.items.append((desc,cant,pu,total)); self.tree_items.insert('',tk.END,values=(desc,cant,f"{sym}{pu:,.2f}",f"{sym}{total:,.2f}")); self._recalc()

    def _eliminar_item(self):
        sel=self.tree_items.selection()
        if not sel: return
        v=self.tree_items.item(sel[0])['values']
        for it in self.items:
            if str(it[0])==str(v[0]): self.items.remove(it); break
        self.tree_items.delete(sel[0]); self._recalc()

    def _recalc(self):
        total=sum(i[3] for i in self.items); moneda=self.moneda_var.get(); sym="$" if moneda=="USD" else "MX$"
        self.lbl_total.config(text=f"Total:  {sym}{total:,.2f} {moneda}")

    def _guardar(self):
        ps=self.combo_proyecto.get()
        if not ps: messagebox.showerror("Campo requerido","Seleccione un proyecto."); return
        pid=int(ps.split(' – ')[0]); moneda=self.moneda_var.get()
        def txt(attr): return getattr(self,attr).get('1.0',tk.END).strip()
        alcance=txt('text_alcance')
        if not alcance: messagebox.showerror("Campo requerido","El alcance técnico es obligatorio."); return
        total=sum(i[3] for i in self.items)
        self.db.connect()
        self.db.execute('UPDATE cotizaciones SET proyecto_id=?,alcance_tecnico=?,notas_importantes=?,comentarios_generales=?,servicio_postventa=?,condiciones_entrega=?,garantia=?,validez=?,fuerza_mayor=?,ley_aplicable=?,total=?,moneda=? WHERE id=?',
            (pid,alcance,txt('text_notas'),txt('text_comentarios'),txt('text_postventa'),txt('text_entrega'),txt('text_garantia'),txt('text_validez'),txt('text_fuerza'),txt('text_ley'),total,moneda,self.cot_id))
        self.db.execute("DELETE FROM items_cotizacion WHERE cotizacion_id=?",(self.cot_id,))
        for it in self.items: self.db.execute('INSERT INTO items_cotizacion (cotizacion_id,descripcion,cantidad,precio_unitario,total) VALUES(?,?,?,?,?)',(self.cot_id,it[0],it[1],it[2],it[3]))
        self.db.commit(); self.db.close()
        messagebox.showinfo("✔ Guardado",f"Cotización {self.data[1]} actualizada correctamente."); self.parent.refresh_list(); self.destroy()


# ──────────────────────── MAIN ───────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
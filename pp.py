import sqlite3
import datetime
import hashlib
import os
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import tempfile

# Intento de importar FPDF2
try:
    from fpdf import FPDF
except ImportError:
    messagebox.showerror("Error", "Debe instalar fpdf2: pip install fpdf2")
    raise

# ------------------------- CONFIGURACIÓN DE BASE DE DATOS -------------------------
DB_NAME = "automatizacion.db"

def crear_tablas():
    try:
        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        # Tabla clientes con constancia_fiscal
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS clientes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                contacto TEXT,
                direccion TEXT,
                telefono TEXT,
                email TEXT,
                constancia_fiscal TEXT
            )
        ''')
        # Tabla proveedores (opcional, pero la dejamos)
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS proveedores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                contacto TEXT,
                telefono TEXT,
                email TEXT,
                constancia_fiscal TEXT
            )
        ''')
        # Tabla proyectos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS proyectos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                cliente_id INTEGER,
                responsable TEXT DEFAULT 'Erika González',
                fecha_creacion TEXT DEFAULT CURRENT_DATE,
                estatus TEXT DEFAULT 'activo',
                FOREIGN KEY (cliente_id) REFERENCES clientes(id)
            )
        ''')
        # Tabla cotizaciones
        cursor.execute('''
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
                estatus TEXT DEFAULT 'borrador',
                FOREIGN KEY (proyecto_id) REFERENCES proyectos(id)
            )
        ''')
        # Tabla items_cotizacion
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS items_cotizacion (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cotizacion_id INTEGER,
                descripcion TEXT,
                cantidad INTEGER,
                precio_unitario REAL,
                total REAL,
                FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
            )
        ''')
        # Tabla seguimientos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS seguimientos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cotizacion_id INTEGER,
                fecha TEXT DEFAULT CURRENT_TIMESTAMP,
                tipo TEXT,
                notas TEXT,
                proxima_accion TEXT,
                FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
            )
        ''')
        # Tabla ordenes_compra
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS ordenes_compra (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cotizacion_id INTEGER UNIQUE,
                numero_oc TEXT,
                fecha TEXT DEFAULT CURRENT_DATE,
                FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
            )
        ''')
        # Tabla facturas
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS facturas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                cotizacion_id INTEGER,
                numero_factura TEXT,
                fecha_emision TEXT DEFAULT CURRENT_DATE,
                monto REAL,
                estatus_pago TEXT DEFAULT 'pendiente',
                FOREIGN KEY (cotizacion_id) REFERENCES cotizaciones(id)
            )
        ''')
        # Tabla pagos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pagos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                factura_id INTEGER,
                fecha TEXT DEFAULT CURRENT_DATE,
                monto REAL,
                metodo TEXT,
                FOREIGN KEY (factura_id) REFERENCES facturas(id)
            )
        ''')
        conn.commit()
        conn.close()
    except sqlite3.OperationalError as e:
        messagebox.showerror("Error de Base de Datos", f"No se pudo crear la base de datos: {e}\nVerifique que hay espacio en disco y permisos.")
        raise
    except Exception as e:
        messagebox.showerror("Error", f"Error inesperado: {e}")
        raise

# ------------------------- CLASE PARA MANEJAR LA BASE DE DATOS -------------------------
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

# ------------------------- CLASE PRINCIPAL DE LA APLICACIÓN -------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Cotizaciones - Automatización")
        self.geometry("1200x700")
        self.configure(bg="#f0f0f0")
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self.style.configure("Treeview", background="#ffffff", foreground="black", rowheight=25, fieldbackground="#ffffff")
        self.style.map('Treeview', background=[('selected', '#347083')])

        # Crear las tablas si no existen
        crear_tablas()

        # Crear el notebook (pestañas)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill='both', expand=True, padx=10, pady=10)

        # Crear las páginas
        self.clientes_page = ClientesPage(self.notebook, self)
        self.proyectos_page = ProyectosPage(self.notebook, self)
        self.cotizaciones_page = CotizacionesPage(self.notebook, self)
        self.ordenes_page = OrdenesFacturasPage(self.notebook, self)
        self.consultas_page = ConsultasPage(self.notebook, self)

        self.notebook.add(self.clientes_page, text="Clientes")
        self.notebook.add(self.proyectos_page, text="Proyectos")
        self.notebook.add(self.cotizaciones_page, text="Cotizaciones")
        self.notebook.add(self.ordenes_page, text="Órdenes y Facturas")
        self.notebook.add(self.consultas_page, text="Consultas")

        # Barra de estado
        self.status_bar = ttk.Label(self, text="Listo", relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def set_status(self, text):
        self.status_bar.config(text=text)

# ------------------------- PÁGINA DE CLIENTES (con constancia fiscal) -------------------------
class ClientesPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db = Database()
        self.create_widgets()
        self.refresh_list()

    def create_widgets(self):
        left_frame = ttk.LabelFrame(self, text="Datos del Cliente", padding=10)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        ttk.Label(left_frame, text="Nombre:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.entry_nombre = ttk.Entry(left_frame, width=30)
        self.entry_nombre.grid(row=0, column=1, pady=2, padx=5)

        ttk.Label(left_frame, text="Contacto:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.entry_contacto = ttk.Entry(left_frame, width=30)
        self.entry_contacto.grid(row=1, column=1, pady=2, padx=5)

        ttk.Label(left_frame, text="Dirección:").grid(row=2, column=0, sticky=tk.W, pady=2)
        self.entry_direccion = ttk.Entry(left_frame, width=30)
        self.entry_direccion.grid(row=2, column=1, pady=2, padx=5)

        ttk.Label(left_frame, text="Teléfono:").grid(row=3, column=0, sticky=tk.W, pady=2)
        self.entry_telefono = ttk.Entry(left_frame, width=30)
        self.entry_telefono.grid(row=3, column=1, pady=2, padx=5)

        ttk.Label(left_frame, text="Email:").grid(row=4, column=0, sticky=tk.W, pady=2)
        self.entry_email = ttk.Entry(left_frame, width=30)
        self.entry_email.grid(row=4, column=1, pady=2, padx=5)

        # Campo para constancia fiscal
        ttk.Label(left_frame, text="Constancia Fiscal (PDF):").grid(row=5, column=0, sticky=tk.W, pady=2)
        self.entry_constancia = ttk.Entry(left_frame, width=30)
        self.entry_constancia.grid(row=5, column=1, pady=2, padx=5)
        ttk.Button(left_frame, text="Examinar...", command=self.seleccionar_archivo).grid(row=5, column=2, padx=2)
        ttk.Button(left_frame, text="Abrir", command=self.abrir_constancia).grid(row=5, column=3, padx=2)

        btn_frame = ttk.Frame(left_frame)
        btn_frame.grid(row=6, column=0, columnspan=4, pady=10)
        ttk.Button(btn_frame, text="Guardar", command=self.guardar_cliente).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Nuevo", command=self.limpiar_formulario).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Eliminar", command=self.eliminar_cliente).pack(side=tk.LEFT, padx=5)

        right_frame = ttk.LabelFrame(self, text="Lista de Clientes", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5, pady=5)

        columns = ('id', 'nombre', 'contacto', 'telefono', 'email', 'constancia')
        self.tree = ttk.Treeview(right_frame, columns=columns, show='headings', height=15)
        self.tree.heading('id', text='ID')
        self.tree.heading('nombre', text='Nombre')
        self.tree.heading('contacto', text='Contacto')
        self.tree.heading('telefono', text='Teléfono')
        self.tree.heading('email', text='Email')
        self.tree.heading('constancia', text='Constancia')
        self.tree.column('id', width=50)
        self.tree.column('nombre', width=150)
        self.tree.column('contacto', width=120)
        self.tree.column('telefono', width=100)
        self.tree.column('email', width=150)
        self.tree.column('constancia', width=100)
        self.tree.pack(fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(right_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind('<<TreeviewSelect>>', self.on_select)

    def seleccionar_archivo(self):
        filename = filedialog.askopenfilename(filetypes=[("Archivos PDF", "*.pdf")])
        if filename:
            self.entry_constancia.delete(0, tk.END)
            self.entry_constancia.insert(0, filename)

    def abrir_constancia(self):
        path = self.entry_constancia.get()
        if path and os.path.exists(path):
            os.startfile(path)  # Abre con el visor predeterminado
        else:
            messagebox.showerror("Error", "Archivo no encontrado")

    def refresh_list(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        self.db.connect()
        self.db.execute("SELECT id, nombre, contacto, telefono, email, constancia_fiscal FROM clientes ORDER BY id")
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            const = os.path.basename(row[5]) if row[5] else ""
            self.tree.insert('', tk.END, values=(row[0], row[1], row[2], row[3], row[4], const))

    def on_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        item = self.tree.item(selected[0])
        values = item['values']
        if values:
            self.entry_nombre.delete(0, tk.END)
            self.entry_nombre.insert(0, values[1])
            self.entry_contacto.delete(0, tk.END)
            self.entry_contacto.insert(0, values[2] if values[2] else '')
            self.entry_telefono.delete(0, tk.END)
            self.entry_telefono.insert(0, values[3] if values[3] else '')
            self.entry_email.delete(0, tk.END)
            self.entry_email.insert(0, values[4] if values[4] else '')
            self.db.connect()
            self.db.execute("SELECT constancia_fiscal FROM clientes WHERE id=?", (values[0],))
            const = self.db.fetchone()[0] or ''
            self.db.close()
            self.entry_constancia.delete(0, tk.END)
            self.entry_constancia.insert(0, const)
            self.selected_id = values[0]

    def limpiar_formulario(self):
        self.entry_nombre.delete(0, tk.END)
        self.entry_contacto.delete(0, tk.END)
        self.entry_direccion.delete(0, tk.END)
        self.entry_telefono.delete(0, tk.END)
        self.entry_email.delete(0, tk.END)
        self.entry_constancia.delete(0, tk.END)
        self.selected_id = None

    def guardar_cliente(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre:
            messagebox.showerror("Error", "El nombre es obligatorio")
            return
        contacto = self.entry_contacto.get().strip()
        direccion = self.entry_direccion.get().strip()
        telefono = self.entry_telefono.get().strip()
        email = self.entry_email.get().strip()
        constancia = self.entry_constancia.get().strip()
        self.db.connect()
        if hasattr(self, 'selected_id') and self.selected_id:
            self.db.execute('''
                UPDATE clientes SET nombre=?, contacto=?, direccion=?, telefono=?, email=?, constancia_fiscal=?
                WHERE id=?
            ''', (nombre, contacto, direccion, telefono, email, constancia, self.selected_id))
        else:
            self.db.execute('''
                INSERT INTO clientes (nombre, contacto, direccion, telefono, email, constancia_fiscal)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (nombre, contacto, direccion, telefono, email, constancia))
        self.db.commit()
        self.db.close()
        self.limpiar_formulario()
        self.refresh_list()
        self.app.set_status("Cliente guardado correctamente")

    def eliminar_cliente(self):
        if not hasattr(self, 'selected_id') or not self.selected_id:
            messagebox.showerror("Error", "Seleccione un cliente de la lista")
            return
        if messagebox.askyesno("Confirmar", "¿Está seguro de eliminar este cliente?"):
            self.db.connect()
            self.db.execute("DELETE FROM clientes WHERE id=?", (self.selected_id,))
            self.db.commit()
            self.db.close()
            self.limpiar_formulario()
            self.refresh_list()
            self.app.set_status("Cliente eliminado")

# ------------------------- PÁGINA DE PROYECTOS -------------------------
class ProyectosPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db = Database()
        self.create_widgets()
        self.refresh_list()

    def create_widgets(self):
        form_frame = ttk.LabelFrame(self, text="Datos del Proyecto", padding=10)
        form_frame.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)

        ttk.Label(form_frame, text="Nombre:").grid(row=0, column=0, sticky=tk.W, pady=2)
        self.entry_nombre = ttk.Entry(form_frame, width=40)
        self.entry_nombre.grid(row=0, column=1, pady=2, padx=5)

        ttk.Label(form_frame, text="Cliente:").grid(row=1, column=0, sticky=tk.W, pady=2)
        self.combo_cliente = ttk.Combobox(form_frame, state="readonly", width=37)
        self.combo_cliente.grid(row=1, column=1, pady=2, padx=5)
        self.cargar_clientes()

        ttk.Label(form_frame, text="Responsable:").grid(row=2, column=0, sticky=tk.W, pady=2)
        self.entry_responsable = ttk.Entry(form_frame, width=40)
        self.entry_responsable.insert(0, "Erika González")
        self.entry_responsable.grid(row=2, column=1, pady=2, padx=5)

        btn_frame = ttk.Frame(form_frame)
        btn_frame.grid(row=3, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text="Guardar", command=self.guardar_proyecto).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Nuevo", command=self.limpiar_formulario).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cerrar Proyecto", command=self.cerrar_proyecto).pack(side=tk.LEFT, padx=5)

        list_frame = ttk.LabelFrame(self, text="Proyectos Activos", padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        columns = ('id', 'nombre', 'cliente', 'responsable', 'fecha', 'estatus')
        self.tree = ttk.Treeview(list_frame, columns=columns, show='headings', height=12)
        self.tree.heading('id', text='ID')
        self.tree.heading('nombre', text='Nombre')
        self.tree.heading('cliente', text='Cliente')
        self.tree.heading('responsable', text='Responsable')
        self.tree.heading('fecha', text='Fecha Creación')
        self.tree.heading('estatus', text='Estatus')
        self.tree.column('id', width=50)
        self.tree.column('nombre', width=150)
        self.tree.column('cliente', width=150)
        self.tree.column('responsable', width=120)
        self.tree.column('fecha', width=100)
        self.tree.column('estatus', width=80)
        self.tree.pack(fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind('<<TreeviewSelect>>', self.on_select)

    def cargar_clientes(self):
        self.db.connect()
        self.db.execute("SELECT id, nombre FROM clientes ORDER BY nombre")
        rows = self.db.fetchall()
        self.db.close()
        self.clientes_list = rows
        self.combo_cliente['values'] = [f"{r[0]} - {r[1]}" for r in rows]

    def refresh_list(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        self.db.connect()
        self.db.execute('''
            SELECT p.id, p.nombre, c.nombre, p.responsable, p.fecha_creacion, p.estatus
            FROM proyectos p
            JOIN clientes c ON p.cliente_id = c.id
            ORDER BY p.id DESC
        ''')
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            self.tree.insert('', tk.END, values=row)

    def on_select(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        item = self.tree.item(selected[0])
        values = item['values']
        if values:
            self.entry_nombre.delete(0, tk.END)
            self.entry_nombre.insert(0, values[1])
            cliente_nombre = values[2]
            for i, (cid, cname) in enumerate(self.clientes_list):
                if cname == cliente_nombre:
                    self.combo_cliente.current(i)
                    break
            self.entry_responsable.delete(0, tk.END)
            self.entry_responsable.insert(0, values[3] if values[3] else '')
            self.selected_id = values[0]

    def limpiar_formulario(self):
        self.entry_nombre.delete(0, tk.END)
        self.combo_cliente.set('')
        self.entry_responsable.delete(0, tk.END)
        self.entry_responsable.insert(0, "Erika González")
        if hasattr(self, 'selected_id'):
            del self.selected_id

    def guardar_proyecto(self):
        nombre = self.entry_nombre.get().strip()
        if not nombre:
            messagebox.showerror("Error", "El nombre del proyecto es obligatorio")
            return
        cliente_sel = self.combo_cliente.get()
        if not cliente_sel:
            messagebox.showerror("Error", "Seleccione un cliente")
            return
        cliente_id = int(cliente_sel.split(' - ')[0])
        responsable = self.entry_responsable.get().strip() or "Erika González"
        self.db.connect()
        if hasattr(self, 'selected_id') and self.selected_id:
            self.db.execute('''
                UPDATE proyectos SET nombre=?, cliente_id=?, responsable=? WHERE id=?
            ''', (nombre, cliente_id, responsable, self.selected_id))
        else:
            self.db.execute('''
                INSERT INTO proyectos (nombre, cliente_id, responsable) VALUES (?, ?, ?)
            ''', (nombre, cliente_id, responsable))
        self.db.commit()
        self.db.close()
        self.limpiar_formulario()
        self.refresh_list()
        self.app.set_status("Proyecto guardado")

    def cerrar_proyecto(self):
        if not hasattr(self, 'selected_id') or not self.selected_id:
            messagebox.showerror("Error", "Seleccione un proyecto")
            return
        if messagebox.askyesno("Confirmar", "¿Cerrar el proyecto seleccionado?"):
            self.db.connect()
            self.db.execute("UPDATE proyectos SET estatus='cerrado' WHERE id=?", (self.selected_id,))
            self.db.commit()
            self.db.close()
            self.limpiar_formulario()
            self.refresh_list()
            self.app.set_status("Proyecto cerrado")

# ------------------------- PÁGINA DE COTIZACIONES (con PDF y correo) -------------------------
class CotizacionesPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db = Database()
        self.create_widgets()
        self.refresh_list()

    def create_widgets(self):
        top_frame = ttk.Frame(self)
        top_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=5, pady=5)

        columns = ('id', 'numero', 'proyecto', 'cliente', 'fecha', 'total', 'estatus')
        self.tree = ttk.Treeview(top_frame, columns=columns, show='headings', height=10)
        self.tree.heading('id', text='ID')
        self.tree.heading('numero', text='Número')
        self.tree.heading('proyecto', text='Proyecto')
        self.tree.heading('cliente', text='Cliente')
        self.tree.heading('fecha', text='Fecha Emisión')
        self.tree.heading('total', text='Total (USD)')
        self.tree.heading('estatus', text='Estatus')
        self.tree.column('id', width=50)
        self.tree.column('numero', width=120)
        self.tree.column('proyecto', width=150)
        self.tree.column('cliente', width=150)
        self.tree.column('fecha', width=100)
        self.tree.column('total', width=100)
        self.tree.column('estatus', width=100)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(top_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind('<<TreeviewSelect>>', self.on_select_cotizacion)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(side=tk.TOP, fill=tk.X, padx=5, pady=5)
        ttk.Button(btn_frame, text="Nueva Cotización", command=self.nueva_cotizacion).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Ver Detalle", command=self.ver_detalle).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cambiar Estatus", command=self.cambiar_estatus).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Agregar Seguimiento", command=self.agregar_seguimiento).pack(side=tk.LEFT, padx=5)
        # Botones nuevos
        ttk.Button(btn_frame, text="Generar PDF", command=self.generar_pdf).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Enviar por Correo", command=self.enviar_correo).pack(side=tk.LEFT, padx=5)

        self.detalle_text = scrolledtext.ScrolledText(self, height=8, state='disabled')
        self.detalle_text.pack(side=tk.BOTTOM, fill=tk.BOTH, padx=5, pady=5)

    def refresh_list(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        self.db.connect()
        self.db.execute('''
            SELECT c.id, c.numero_cotizacion, p.nombre, cl.nombre, c.fecha_emision, c.total, c.estatus
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id = cl.id
            ORDER BY c.id DESC
        ''')
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            self.tree.insert('', tk.END, values=row)

    def on_select_cotizacion(self, event):
        selected = self.tree.selection()
        if not selected:
            return
        item = self.tree.item(selected[0])
        values = item['values']
        if values:
            self.selected_cotizacion_id = values[0]
            self.mostrar_resumen(values[0])

    def mostrar_resumen(self, cotizacion_id):
        self.db.connect()
        self.db.execute('''
            SELECT c.numero_cotizacion, p.nombre, cl.nombre, c.fecha_emision, c.total, c.estatus,
                   c.alcance_tecnico, c.notas_importantes
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id = cl.id
            WHERE c.id = ?
        ''', (cotizacion_id,))
        row = self.db.fetchone()
        self.db.close()
        if row:
            texto = f"Número: {row[0]}\nProyecto: {row[1]} | Cliente: {row[2]}\n"
            texto += f"Fecha: {row[3]} | Total: ${row[4]:,.2f} USD | Estatus: {row[5]}\n"
            texto += f"Alcance: {row[6][:200]}...\nNotas: {row[7][:200]}..."
            self.detalle_text.config(state='normal')
            self.detalle_text.delete(1.0, tk.END)
            self.detalle_text.insert(1.0, texto)
            self.detalle_text.config(state='disabled')

    def nueva_cotizacion(self):
        NuevaCotizacionDialog(self)

    def ver_detalle(self):
        if not hasattr(self, 'selected_cotizacion_id'):
            messagebox.showerror("Error", "Seleccione una cotización")
            return
        DetalleCotizacionDialog(self, self.selected_cotizacion_id)

    def cambiar_estatus(self):
        if not hasattr(self, 'selected_cotizacion_id'):
            messagebox.showerror("Error", "Seleccione una cotización")
            return
        CambiarEstatusDialog(self, self.selected_cotizacion_id)

    def agregar_seguimiento(self):
        if not hasattr(self, 'selected_cotizacion_id'):
            messagebox.showerror("Error", "Seleccione una cotización")
            return
        SeguimientoDialog(self, self.selected_cotizacion_id)

    # --- Nuevas funciones: PDF y correo ---
    def generar_pdf(self):
        if not hasattr(self, 'selected_cotizacion_id'):
            messagebox.showerror("Error", "Seleccione una cotización")
            return
        cotizacion_id = self.selected_cotizacion_id

        # Obtener datos completos
        db = Database()
        db.connect()
        db.execute('''
            SELECT c.*, p.nombre, cl.nombre, cl.contacto, cl.direccion, cl.email
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id = cl.id
            WHERE c.id = ?
        ''', (cotizacion_id,))
        cab = db.fetchone()
        if not cab:
            db.close()
            messagebox.showerror("Error", "No se encontró la cotización")
            return
        db.execute('''
            SELECT descripcion, cantidad, precio_unitario, total
            FROM items_cotizacion
            WHERE cotizacion_id = ?
        ''', (cotizacion_id,))
        items = db.fetchall()
        db.close()

        filename = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF files", "*.pdf")],
            initialfile=f"cotizacion_{cab[2]}.pdf"
        )
        if not filename:
            return

        # Crear PDF con FPDF
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font('Arial', 'B', 16)
        pdf.cell(0, 10, 'COTIZACIÓN', ln=True, align='C')
        pdf.ln(5)

        pdf.set_font('Arial', '', 11)
        pdf.cell(0, 6, f"Número: {cab[2]}", ln=True)
        pdf.cell(0, 6, f"Fecha: {cab[3]}", ln=True)
        pdf.cell(0, 6, f"Válida hasta: {cab[4]}", ln=True)
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Cliente:', ln=True)
        pdf.set_font('Arial', '', 11)
        pdf.cell(0, 6, f"{cab[20]}", ln=True)
        pdf.cell(0, 6, f"Contacto: {cab[21]}", ln=True)
        pdf.cell(0, 6, f"Dirección: {cab[22]}", ln=True)
        pdf.cell(0, 6, f"Email: {cab[23]}", ln=True)
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Alcance Técnico:', ln=True)
        pdf.set_font('Arial', '', 11)
        pdf.multi_cell(0, 5, cab[5] or "No especificado")
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Detalle de Precios:', ln=True)
        pdf.ln(2)

        pdf.set_font('Arial', 'B', 10)
        col_widths = [80, 20, 40, 40]
        pdf.cell(col_widths[0], 7, 'Descripción', border=1, align='C')
        pdf.cell(col_widths[1], 7, 'Cant.', border=1, align='C')
        pdf.cell(col_widths[2], 7, 'P. Unitario', border=1, align='C')
        pdf.cell(col_widths[3], 7, 'Total', border=1, align='C')
        pdf.ln()

        pdf.set_font('Arial', '', 9)
        for it in items:
            pdf.cell(col_widths[0], 6, it[0][:40], border=1)
            pdf.cell(col_widths[1], 6, str(it[1]), border=1, align='C')
            pdf.cell(col_widths[2], 6, f"${it[2]:,.2f}", border=1, align='R')
            pdf.cell(col_widths[3], 6, f"${it[3]:,.2f}", border=1, align='R')
            pdf.ln()

        pdf.ln(5)
        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, f"TOTAL: ${cab[17]:,.2f} USD", ln=True, align='R')
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 10)
        pdf.cell(0, 6, 'Condiciones de Entrega y Pago:', ln=True)
        pdf.set_font('Arial', '', 9)
        pdf.multi_cell(0, 5, cab[9] or "No especificado")
        pdf.ln(2)

        pdf.set_font('Arial', 'B', 10)
        pdf.cell(0, 6, 'Garantía:', ln=True)
        pdf.set_font('Arial', '', 9)
        pdf.multi_cell(0, 5, cab[11] or "No especificado")

        pdf.output(filename)
        messagebox.showinfo("Éxito", f"PDF guardado en {filename}")

    def enviar_correo(self):
        if not hasattr(self, 'selected_cotizacion_id'):
            messagebox.showerror("Error", "Seleccione una cotización")
            return
        cotizacion_id = self.selected_cotizacion_id
        temp_dir = tempfile.gettempdir()
        pdf_path = os.path.join(temp_dir, f"cotizacion_{cotizacion_id}.pdf")
        self._generar_pdf_en_ruta(cotizacion_id, pdf_path)

        dialog = tk.Toplevel(self)
        dialog.title("Enviar por Correo")
        dialog.geometry("400x300")

        ttk.Label(dialog, text="Destinatario:").pack(pady=5)
        entry_dest = ttk.Entry(dialog, width=50)
        entry_dest.pack(pady=5)

        ttk.Label(dialog, text="Asunto:").pack(pady=5)
        entry_asunto = ttk.Entry(dialog, width=50)
        entry_asunto.pack(pady=5)
        entry_asunto.insert(0, f"Cotización {self._obtener_numero_cotizacion(cotizacion_id)}")

        ttk.Label(dialog, text="Mensaje (opcional):").pack(pady=5)
        text_mensaje = scrolledtext.ScrolledText(dialog, height=5)
        text_mensaje.pack(pady=5, padx=10, fill=tk.BOTH, expand=True)

        def enviar():
            dest = entry_dest.get().strip()
            asunto = entry_asunto.get().strip()
            mensaje = text_mensaje.get(1.0, tk.END).strip()
            if not dest or not asunto:
                messagebox.showerror("Error", "Destinatario y asunto son obligatorios")
                return
            # Configurar SMTP (ejemplo con Gmail)
            remitente = "tu_correo@gmail.com"  # CAMBIAR
            password = "tu_contraseña"          # CAMBIAR
            try:
                msg = MIMEMultipart()
                msg['From'] = remitente
                msg['To'] = dest
                msg['Subject'] = asunto
                msg.attach(MIMEText(mensaje, 'plain'))
                with open(pdf_path, "rb") as f:
                    part = MIMEBase('application', 'octet-stream')
                    part.set_payload(f.read())
                    encoders.encode_base64(part)
                    part.add_header('Content-Disposition', f'attachment; filename="{os.path.basename(pdf_path)}"')
                    msg.attach(part)
                server = smtplib.SMTP('smtp.gmail.com', 587)
                server.starttls()
                server.login(remitente, password)
                server.send_message(msg)
                server.quit()
                messagebox.showinfo("Éxito", "Correo enviado correctamente")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo enviar el correo: {e}")

        ttk.Button(dialog, text="Enviar", command=enviar).pack(pady=10)

    def _obtener_numero_cotizacion(self, cotizacion_id):
        db = Database()
        db.connect()
        db.execute("SELECT numero_cotizacion FROM cotizaciones WHERE id=?", (cotizacion_id,))
        num = db.fetchone()[0]
        db.close()
        return num

    def _generar_pdf_en_ruta(self, cotizacion_id, pdf_path):
        db = Database()
        db.connect()
        db.execute('''
            SELECT c.*, p.nombre, cl.nombre, cl.contacto, cl.direccion, cl.email
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id = cl.id
            WHERE c.id = ?
        ''', (cotizacion_id,))
        cab = db.fetchone()
        if not cab:
            db.close()
            return
        db.execute('''
            SELECT descripcion, cantidad, precio_unitario, total
            FROM items_cotizacion
            WHERE cotizacion_id = ?
        ''', (cotizacion_id,))
        items = db.fetchall()
        db.close()

        pdf = FPDF()
        pdf.add_page()
        pdf.set_font('Arial', 'B', 16)
        pdf.cell(0, 10, 'COTIZACIÓN', ln=True, align='C')
        pdf.ln(5)

        pdf.set_font('Arial', '', 11)
        pdf.cell(0, 6, f"Número: {cab[2]}", ln=True)
        pdf.cell(0, 6, f"Fecha: {cab[3]}", ln=True)
        pdf.cell(0, 6, f"Válida hasta: {cab[4]}", ln=True)
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Cliente:', ln=True)
        pdf.set_font('Arial', '', 11)
        pdf.cell(0, 6, f"{cab[20]}", ln=True)
        pdf.cell(0, 6, f"Contacto: {cab[21]}", ln=True)
        pdf.cell(0, 6, f"Dirección: {cab[22]}", ln=True)
        pdf.cell(0, 6, f"Email: {cab[23]}", ln=True)
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Alcance Técnico:', ln=True)
        pdf.set_font('Arial', '', 11)
        pdf.multi_cell(0, 5, cab[5] or "No especificado")
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, 'Detalle de Precios:', ln=True)
        pdf.ln(2)

        pdf.set_font('Arial', 'B', 10)
        col_widths = [80, 20, 40, 40]
        pdf.cell(col_widths[0], 7, 'Descripción', border=1, align='C')
        pdf.cell(col_widths[1], 7, 'Cant.', border=1, align='C')
        pdf.cell(col_widths[2], 7, 'P. Unitario', border=1, align='C')
        pdf.cell(col_widths[3], 7, 'Total', border=1, align='C')
        pdf.ln()

        pdf.set_font('Arial', '', 9)
        for it in items:
            pdf.cell(col_widths[0], 6, it[0][:40], border=1)
            pdf.cell(col_widths[1], 6, str(it[1]), border=1, align='C')
            pdf.cell(col_widths[2], 6, f"${it[2]:,.2f}", border=1, align='R')
            pdf.cell(col_widths[3], 6, f"${it[3]:,.2f}", border=1, align='R')
            pdf.ln()

        pdf.ln(5)
        pdf.set_font('Arial', 'B', 12)
        pdf.cell(0, 8, f"TOTAL: ${cab[17]:,.2f} USD", ln=True, align='R')
        pdf.ln(5)

        pdf.set_font('Arial', 'B', 10)
        pdf.cell(0, 6, 'Condiciones de Entrega y Pago:', ln=True)
        pdf.set_font('Arial', '', 9)
        pdf.multi_cell(0, 5, cab[9] or "No especificado")
        pdf.ln(2)

        pdf.set_font('Arial', 'B', 10)
        pdf.cell(0, 6, 'Garantía:', ln=True)
        pdf.set_font('Arial', '', 9)
        pdf.multi_cell(0, 5, cab[11] or "No especificado")

        pdf.output(pdf_path)

# ------------------------- DIÁLOGOS PARA COTIZACIONES (del primer código) -------------------------
class NuevaCotizacionDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Nueva Cotización")
        self.geometry("900x700")
        self.db = Database()
        self.items = []

        self.proyectos = self.cargar_proyectos()
        self.create_widgets()

    def cargar_proyectos(self):
        self.db.connect()
        self.db.execute('''
            SELECT p.id, p.nombre, c.nombre
            FROM proyectos p
            JOIN clientes c ON p.cliente_id = c.id
            WHERE p.estatus = 'activo'
            ORDER BY p.nombre
        ''')
        rows = self.db.fetchall()
        self.db.close()
        return rows

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="Proyecto:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.combo_proyecto = ttk.Combobox(main_frame, state="readonly", width=60)
        self.combo_proyecto['values'] = [f"{p[0]} - {p[1]} (Cliente: {p[2]})" for p in self.proyectos]
        self.combo_proyecto.grid(row=0, column=1, pady=5, padx=5)

        row = 1
        ttk.Label(main_frame, text="Alcance Técnico:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_alcance = scrolledtext.ScrolledText(main_frame, width=60, height=4)
        self.text_alcance.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Notas importantes:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_notas = scrolledtext.ScrolledText(main_frame, width=60, height=4)
        self.text_notas.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Comentarios generales:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_comentarios = scrolledtext.ScrolledText(main_frame, width=60, height=4)
        self.text_comentarios.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Servicio Postventa:").grid(row=row, column=0, sticky=tk.NW, pady=5)
        self.text_postventa = scrolledtext.ScrolledText(main_frame, width=60, height=3)
        self.text_postventa.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Condiciones de Entrega:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_entrega = ttk.Entry(main_frame, width=60)
        self.entry_entrega.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Condiciones de Pago:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_pago = ttk.Entry(main_frame, width=60)
        self.entry_pago.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        ttk.Label(main_frame, text="Garantía:").grid(row=row, column=0, sticky=tk.W, pady=5)
        self.entry_garantia = ttk.Entry(main_frame, width=60)
        self.entry_garantia.grid(row=row, column=1, pady=5, padx=5)
        row += 1

        item_frame = ttk.LabelFrame(main_frame, text="Items de la Cotización")
        item_frame.grid(row=row, column=0, columnspan=2, pady=10, sticky=tk.EW)
        self.tree_items = ttk.Treeview(item_frame, columns=('desc', 'cant', 'pu', 'total'), show='headings', height=5)
        self.tree_items.heading('desc', text='Descripción')
        self.tree_items.heading('cant', text='Cantidad')
        self.tree_items.heading('pu', text='P. Unitario (USD)')
        self.tree_items.heading('total', text='Total (USD)')
        self.tree_items.column('desc', width=300)
        self.tree_items.column('cant', width=70)
        self.tree_items.column('pu', width=100)
        self.tree_items.column('total', width=100)
        self.tree_items.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scroll_items = ttk.Scrollbar(item_frame, orient=tk.VERTICAL, command=self.tree_items.yview)
        self.tree_items.configure(yscrollcommand=scroll_items.set)
        scroll_items.pack(side=tk.RIGHT, fill=tk.Y)

        btn_item_frame = ttk.Frame(main_frame)
        btn_item_frame.grid(row=row+1, column=0, columnspan=2, pady=5)
        ttk.Button(btn_item_frame, text="Agregar Item", command=self.agregar_item).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_item_frame, text="Eliminar Item", command=self.eliminar_item).pack(side=tk.LEFT, padx=5)

        self.lbl_total = ttk.Label(main_frame, text="Total: $0.00 USD", font=('Arial', 12, 'bold'))
        self.lbl_total.grid(row=row+2, column=0, columnspan=2, pady=10)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=row+3, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text="Guardar Cotización", command=self.guardar).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy).pack(side=tk.LEFT, padx=5)

    def agregar_item(self):
        ItemDialog(self)

    def eliminar_item(self):
        selected = self.tree_items.selection()
        if not selected:
            return
        item = self.tree_items.item(selected[0])
        self.items.remove(item['values'])
        self.tree_items.delete(selected[0])
        self.calcular_total()

    def adicionar_item(self, desc, cant, pu, total):
        self.items.append((desc, cant, pu, total))
        self.tree_items.insert('', tk.END, values=(desc, cant, f"${pu:,.2f}", f"${total:,.2f}"))
        self.calcular_total()

    def calcular_total(self):
        total = sum(item[3] for item in self.items)
        self.lbl_total.config(text=f"Total: ${total:,.2f} USD")

    def guardar(self):
        proyecto_sel = self.combo_proyecto.get()
        if not proyecto_sel:
            messagebox.showerror("Error", "Seleccione un proyecto")
            return
        proyecto_id = int(proyecto_sel.split(' - ')[0])

        fecha = datetime.date.today().strftime("%Y%m%d")
        self.db.connect()
        self.db.execute("SELECT COUNT(*) FROM cotizaciones WHERE numero_cotizacion LIKE ?", (f"%{fecha}%",))
        count = self.db.fetchone()[0] + 1
        numero_cot = f"COT-{fecha}-{count:03d}"
        hoy = datetime.date.today()
        validez_hasta = (hoy + datetime.timedelta(days=90)).isoformat()

        alcance = self.text_alcance.get(1.0, tk.END).strip()
        notas = self.text_notas.get(1.0, tk.END).strip()
        comentarios = self.text_comentarios.get(1.0, tk.END).strip()
        postventa = self.text_postventa.get(1.0, tk.END).strip()
        entrega = self.entry_entrega.get().strip()
        pago = self.entry_pago.get().strip()
        garantia = self.entry_garantia.get().strip()

        total_general = sum(item[3] for item in self.items)

        self.db.execute('''
            INSERT INTO cotizaciones (
                proyecto_id, numero_cotizacion, validez_hasta,
                alcance_tecnico, notas_importantes, comentarios_generales,
                servicio_postventa, condiciones_entrega, condiciones_pago,
                garantia, total, estatus
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            proyecto_id, numero_cot, validez_hasta,
            alcance, notas, comentarios,
            postventa, entrega, pago,
            garantia, total_general, 'borrador'
        ))
        cotizacion_id = self.db.lastrowid()

        for item in self.items:
            self.db.execute('''
                INSERT INTO items_cotizacion (cotizacion_id, descripcion, cantidad, precio_unitario, total)
                VALUES (?, ?, ?, ?, ?)
            ''', (cotizacion_id, item[0], item[1], item[2], item[3]))

        self.db.commit()
        self.db.close()
        messagebox.showinfo("Éxito", f"Cotización {numero_cot} creada con ID {cotizacion_id}")
        self.parent.refresh_list()
        self.destroy()

class ItemDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Agregar Item")
        self.geometry("500x200")
        self.create_widgets()

    def create_widgets(self):
        ttk.Label(self, text="Descripción:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.entry_desc = ttk.Entry(self, width=50)
        self.entry_desc.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(self, text="Cantidad:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.entry_cant = ttk.Entry(self, width=20)
        self.entry_cant.grid(row=1, column=1, sticky=tk.W, padx=5, pady=5)

        ttk.Label(self, text="Precio Unitario (USD):").grid(row=2, column=0, sticky=tk.W, padx=5, pady=5)
        self.entry_pu = ttk.Entry(self, width=20)
        self.entry_pu.grid(row=2, column=1, sticky=tk.W, padx=5, pady=5)

        btn_frame = ttk.Frame(self)
        btn_frame.grid(row=3, column=0, columnspan=2, pady=10)
        ttk.Button(btn_frame, text="Aceptar", command=self.aceptar).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cancelar", command=self.destroy).pack(side=tk.LEFT, padx=5)

    def aceptar(self):
        desc = self.entry_desc.get().strip()
        if not desc:
            messagebox.showerror("Error", "Descripción requerida")
            return
        try:
            cant = int(self.entry_cant.get().strip())
            pu = float(self.entry_pu.get().strip())
        except ValueError:
            messagebox.showerror("Error", "Cantidad y precio deben ser números")
            return
        if cant <= 0 or pu <= 0:
            messagebox.showerror("Error", "Cantidad y precio deben ser positivos")
            return
        total = cant * pu
        self.parent.adicionar_item(desc, cant, pu, total)
        self.destroy()

class DetalleCotizacionDialog(tk.Toplevel):
    def __init__(self, parent, cotizacion_id):
        super().__init__(parent)
        self.parent = parent
        self.title("Detalle de Cotización")
        self.geometry("900x600")
        self.db = Database()
        self.cotizacion_id = cotizacion_id
        self.mostrar_detalle()

    def mostrar_detalle(self):
        self.db.connect()
        self.db.execute('''
            SELECT c.*, p.nombre, cl.nombre, cl.contacto, cl.direccion
            FROM cotizaciones c
            JOIN proyectos p ON c.proyecto_id = p.id
            JOIN clientes cl ON p.cliente_id = cl.id
            WHERE c.id = ?
        ''', (self.cotizacion_id,))
        row = self.db.fetchone()
        if not row:
            messagebox.showerror("Error", "Cotización no encontrada")
            self.destroy()
            return
        text = scrolledtext.ScrolledText(self, wrap=tk.WORD, width=100, height=30)
        text.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        contenido = f"""
NÚMERO DE COTIZACIÓN: {row[2]}
FECHA DE EMISIÓN: {row[3]}
VÁLIDA HASTA: {row[4]}

PROYECTO: {row[19]}
CLIENTE: {row[20]} | CONTACTO: {row[21]} | DIRECCIÓN: {row[22]}

ALCANCE TÉCNICO:
{row[5] if row[5] else 'No especificado'}

NOTAS IMPORTANTES:
{row[6] if row[6] else 'No especificado'}

COMENTARIOS GENERALES:
{row[7] if row[7] else 'No especificado'}

SERVICIO POSTVENTA:
{row[8] if row[8] else 'No especificado'}

CONDICIONES DE ENTREGA: {row[9] if row[9] else 'No especificado'}
CONDICIONES DE PAGO: {row[10] if row[10] else 'No especificado'}
GARANTÍA: {row[11] if row[11] else 'No especificado'}
RESPONSABILIDAD: {row[12] if row[12] else 'No especificado'}
VALIDEZ: {row[13] if row[13] else 'No especificado'}
FUERZA MAYOR: {row[14] if row[14] else 'No especificado'}
LEY APLICABLE: {row[15] if row[15] else 'No especificado'}
FIRMAS: {row[16] if row[16] else 'No especificado'}

TOTAL: ${row[17]:,.2f} USD
ESTATUS: {row[18]}
"""
        text.insert(tk.END, contenido)

        self.db.execute('''
            SELECT descripcion, cantidad, precio_unitario, total
            FROM items_cotizacion
            WHERE cotizacion_id = ?
        ''', (self.cotizacion_id,))
        items = self.db.fetchall()
        if items:
            text.insert(tk.END, "\n\nÍTEMS:\n")
            text.insert(tk.END, f"{'Descripción':<40} {'Cant.':<8} {'P. Unitario':<15} {'Total':<15}\n")
            text.insert(tk.END, "-"*80 + "\n")
            for it in items:
                text.insert(tk.END, f"{it[0][:40]:<40} {it[1]:<8} ${it[2]:<14,.2f} ${it[3]:<14,.2f}\n")

        self.db.close()
        text.config(state='disabled')

class CambiarEstatusDialog(tk.Toplevel):
    def __init__(self, parent, cotizacion_id):
        super().__init__(parent)
        self.parent = parent
        self.cotizacion_id = cotizacion_id
        self.title("Cambiar Estatus")
        self.geometry("300x150")
        self.create_widgets()

    def create_widgets(self):
        ttk.Label(self, text="Nuevo estatus:").pack(pady=10)
        self.combo_estatus = ttk.Combobox(self, values=['borrador', 'enviada', 'aceptada', 'rechazada', 'facturada', 'cerrada'], state='readonly')
        self.combo_estatus.pack(pady=5)
        ttk.Button(self, text="Actualizar", command=self.actualizar).pack(pady=10)

    def actualizar(self):
        nuevo = self.combo_estatus.get()
        if not nuevo:
            return
        db = Database()
        db.connect()
        db.execute("UPDATE cotizaciones SET estatus=? WHERE id=?", (nuevo, self.cotizacion_id))
        db.commit()
        db.close()
        messagebox.showinfo("Éxito", "Estatus actualizado")
        self.parent.refresh_list()
        self.destroy()

class SeguimientoDialog(tk.Toplevel):
    def __init__(self, parent, cotizacion_id):
        super().__init__(parent)
        self.parent = parent
        self.cotizacion_id = cotizacion_id
        self.title("Agregar Seguimiento")
        self.geometry("400x300")
        self.create_widgets()

    def create_widgets(self):
        ttk.Label(self, text="Tipo:").pack(pady=5)
        self.combo_tipo = ttk.Combobox(self, values=['llamada', 'correo', 'reunion'], state='readonly')
        self.combo_tipo.pack(pady=5)

        ttk.Label(self, text="Notas:").pack(pady=5)
        self.text_notas = scrolledtext.ScrolledText(self, height=5)
        self.text_notas.pack(pady=5, padx=10, fill=tk.BOTH, expand=True)

        ttk.Label(self, text="Próxima acción:").pack(pady=5)
        self.entry_proxima = ttk.Entry(self, width=40)
        self.entry_proxima.pack(pady=5)

        ttk.Button(self, text="Guardar", command=self.guardar).pack(pady=10)

    def guardar(self):
        tipo = self.combo_tipo.get()
        notas = self.text_notas.get(1.0, tk.END).strip()
        proxima = self.entry_proxima.get().strip()
        if not tipo:
            messagebox.showerror("Error", "Seleccione tipo")
            return
        db = Database()
        db.connect()
        db.execute('''
            INSERT INTO seguimientos (cotizacion_id, tipo, notas, proxima_accion)
            VALUES (?, ?, ?, ?)
        ''', (self.cotizacion_id, tipo, notas, proxima))
        db.commit()
        db.close()
        messagebox.showinfo("Éxito", "Seguimiento registrado")
        self.destroy()

# ------------------------- PÁGINA DE ÓRDENES Y FACTURAS (del primer código) -------------------------
class OrdenesFacturasPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db = Database()
        self.create_widgets()
        self.refresh_oc()
        self.refresh_facturas()

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        self.oc_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.oc_frame, text="Órdenes de Compra")
        self.create_oc_page()

        self.facturas_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.facturas_frame, text="Facturas")
        self.create_facturas_page()

    def create_oc_page(self):
        columns = ('id', 'num_oc', 'cotizacion', 'fecha')
        self.tree_oc = ttk.Treeview(self.oc_frame, columns=columns, show='headings', height=12)
        self.tree_oc.heading('id', text='ID')
        self.tree_oc.heading('num_oc', text='Número OC')
        self.tree_oc.heading('cotizacion', text='Cotización')
        self.tree_oc.heading('fecha', text='Fecha')
        self.tree_oc.column('id', width=50)
        self.tree_oc.column('num_oc', width=150)
        self.tree_oc.column('cotizacion', width=200)
        self.tree_oc.column('fecha', width=100)
        self.tree_oc.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        scroll = ttk.Scrollbar(self.oc_frame, orient=tk.VERTICAL, command=self.tree_oc.yview)
        self.tree_oc.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(self.oc_frame)
        btn_frame.pack(fill=tk.X, padx=5, pady=5)
        ttk.Button(btn_frame, text="Registrar OC", command=self.registrar_oc).pack(side=tk.LEFT, padx=5)

    def create_facturas_page(self):
        columns = ('id', 'num_fact', 'cotizacion', 'monto', 'estatus')
        self.tree_fact = ttk.Treeview(self.facturas_frame, columns=columns, show='headings', height=12)
        self.tree_fact.heading('id', text='ID')
        self.tree_fact.heading('num_fact', text='Número Factura')
        self.tree_fact.heading('cotizacion', text='Cotización')
        self.tree_fact.heading('monto', text='Monto (USD)')
        self.tree_fact.heading('estatus', text='Estatus Pago')
        self.tree_fact.column('id', width=50)
        self.tree_fact.column('num_fact', width=150)
        self.tree_fact.column('cotizacion', width=200)
        self.tree_fact.column('monto', width=100)
        self.tree_fact.column('estatus', width=100)
        self.tree_fact.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        scroll = ttk.Scrollbar(self.facturas_frame, orient=tk.VERTICAL, command=self.tree_fact.yview)
        self.tree_fact.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(self.facturas_frame)
        btn_frame.pack(fill=tk.X, padx=5, pady=5)
        ttk.Button(btn_frame, text="Registrar Factura", command=self.registrar_factura).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Registrar Pago", command=self.registrar_pago).pack(side=tk.LEFT, padx=5)

    def refresh_oc(self):
        for row in self.tree_oc.get_children():
            self.tree_oc.delete(row)
        self.db.connect()
        self.db.execute('''
            SELECT oc.id, oc.numero_oc, c.numero_cotizacion, oc.fecha
            FROM ordenes_compra oc
            JOIN cotizaciones c ON oc.cotizacion_id = c.id
            ORDER BY oc.id DESC
        ''')
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            self.tree_oc.insert('', tk.END, values=row)

    def refresh_facturas(self):
        for row in self.tree_fact.get_children():
            self.tree_fact.delete(row)
        self.db.connect()
        self.db.execute('''
            SELECT f.id, f.numero_factura, c.numero_cotizacion, f.monto, f.estatus_pago
            FROM facturas f
            JOIN cotizaciones c ON f.cotizacion_id = c.id
            ORDER BY f.id DESC
        ''')
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            self.tree_fact.insert('', tk.END, values=row)

    def registrar_oc(self):
        dialog = tk.Toplevel(self)
        dialog.title("Registrar Orden de Compra")
        dialog.geometry("400x200")

        ttk.Label(dialog, text="ID de Cotización:").pack(pady=5)
        entry_cot = ttk.Entry(dialog)
        entry_cot.pack(pady=5)

        ttk.Label(dialog, text="Número de OC:").pack(pady=5)
        entry_oc = ttk.Entry(dialog)
        entry_oc.pack(pady=5)

        def guardar():
            cot_id = entry_cot.get().strip()
            num_oc = entry_oc.get().strip()
            if not cot_id or not num_oc:
                messagebox.showerror("Error", "Complete todos los campos")
                return
            try:
                cot_id = int(cot_id)
            except:
                messagebox.showerror("Error", "ID de cotización debe ser número")
                return
            db = Database()
            db.connect()
            db.execute("SELECT estatus FROM cotizaciones WHERE id=?", (cot_id,))
            if not db.fetchone():
                messagebox.showerror("Error", "Cotización no encontrada")
                db.close()
                return
            try:
                db.execute("INSERT INTO ordenes_compra (cotizacion_id, numero_oc) VALUES (?, ?)", (cot_id, num_oc))
                db.commit()
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", "Ya existe una OC para esta cotización")
                db.close()
                return
            db.close()
            messagebox.showinfo("Éxito", "Orden de compra registrada")
            self.refresh_oc()
            dialog.destroy()

        ttk.Button(dialog, text="Guardar", command=guardar).pack(pady=10)

    def registrar_factura(self):
        dialog = tk.Toplevel(self)
        dialog.title("Registrar Factura")
        dialog.geometry("400x250")

        ttk.Label(dialog, text="ID de Cotización:").pack(pady=5)
        entry_cot = ttk.Entry(dialog)
        entry_cot.pack(pady=5)

        ttk.Label(dialog, text="Número de Factura (SAT):").pack(pady=5)
        entry_num = ttk.Entry(dialog)
        entry_num.pack(pady=5)

        ttk.Label(dialog, text="Monto (USD) [opcional, se usará el total de la cotización si se deja vacío]:").pack(pady=5)
        entry_monto = ttk.Entry(dialog)
        entry_monto.pack(pady=5)

        def guardar():
            cot_id = entry_cot.get().strip()
            num_fact = entry_num.get().strip()
            if not cot_id or not num_fact:
                messagebox.showerror("Error", "Complete ID de cotización y número de factura")
                return
            try:
                cot_id = int(cot_id)
            except:
                messagebox.showerror("Error", "ID de cotización debe ser número")
                return
            monto_str = entry_monto.get().strip()
            if monto_str:
                try:
                    monto = float(monto_str)
                except:
                    messagebox.showerror("Error", "Monto inválido")
                    return
            else:
                db = Database()
                db.connect()
                db.execute("SELECT total FROM cotizaciones WHERE id=?", (cot_id,))
                row = db.fetchone()
                if not row:
                    messagebox.showerror("Error", "Cotización no encontrada")
                    db.close()
                    return
                monto = row[0]
                db.close()
            db = Database()
            db.connect()
            db.execute('''
                INSERT INTO facturas (cotizacion_id, numero_factura, monto)
                VALUES (?, ?, ?)
            ''', (cot_id, num_fact, monto))
            db.commit()
            db.close()
            messagebox.showinfo("Éxito", "Factura registrada")
            self.refresh_facturas()
            dialog.destroy()

        ttk.Button(dialog, text="Guardar", command=guardar).pack(pady=10)

    def registrar_pago(self):
        dialog = tk.Toplevel(self)
        dialog.title("Registrar Pago")
        dialog.geometry("400x250")

        ttk.Label(dialog, text="ID de Factura:").pack(pady=5)
        entry_fact = ttk.Entry(dialog)
        entry_fact.pack(pady=5)

        ttk.Label(dialog, text="Monto (USD):").pack(pady=5)
        entry_monto = ttk.Entry(dialog)
        entry_monto.pack(pady=5)

        ttk.Label(dialog, text="Método de pago:").pack(pady=5)
        entry_metodo = ttk.Entry(dialog)
        entry_metodo.pack(pady=5)

        def guardar():
            fact_id = entry_fact.get().strip()
            monto_str = entry_monto.get().strip()
            metodo = entry_metodo.get().strip()
            if not fact_id or not monto_str or not metodo:
                messagebox.showerror("Error", "Complete todos los campos")
                return
            try:
                fact_id = int(fact_id)
                monto = float(monto_str)
            except:
                messagebox.showerror("Error", "ID y monto deben ser números")
                return
            db = Database()
            db.connect()
            db.execute("INSERT INTO pagos (factura_id, monto, metodo) VALUES (?, ?, ?)", (fact_id, monto, metodo))
            db.execute("SELECT SUM(monto) FROM pagos WHERE factura_id=?", (fact_id,))
            total_pagado = db.fetchone()[0] or 0
            db.execute("SELECT monto FROM facturas WHERE id=?", (fact_id,))
            monto_fact = db.fetchone()[0]
            if total_pagado >= monto_fact - 0.01:
                db.execute("UPDATE facturas SET estatus_pago='pagada' WHERE id=?", (fact_id,))
            db.commit()
            db.close()
            messagebox.showinfo("Éxito", "Pago registrado")
            self.refresh_facturas()
            dialog.destroy()

        ttk.Button(dialog, text="Guardar", command=guardar).pack(pady=10)

# ------------------------- PÁGINA DE CONSULTAS (ahora funcional) -------------------------
class ConsultasPage(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.db = Database()
        self.create_widgets()
        self.cargar_datos()

    def create_widgets(self):
        # Frame para filtros
        filtro_frame = ttk.LabelFrame(self, text="Filtros", padding=10)
        filtro_frame.pack(fill=tk.X, padx=5, pady=5)

        ttk.Label(filtro_frame, text="Estatus:").grid(row=0, column=0, padx=5, pady=5)
        self.combo_estatus = ttk.Combobox(filtro_frame, values=['Todos', 'borrador', 'enviada', 'aceptada', 'rechazada', 'facturada', 'cerrada'], state='readonly')
        self.combo_estatus.set('Todos')
        self.combo_estatus.grid(row=0, column=1, padx=5, pady=5)
        ttk.Button(filtro_frame, text="Filtrar", command=self.cargar_datos).grid(row=0, column=2, padx=5, pady=5)

        # Treeview para mostrar resultados
        self.tree = ttk.Treeview(self, columns=('id', 'numero', 'cliente', 'fecha', 'total', 'estatus'), show='headings', height=15)
        self.tree.heading('id', text='ID')
        self.tree.heading('numero', text='Número')
        self.tree.heading('cliente', text='Cliente')
        self.tree.heading('fecha', text='Fecha Emisión')
        self.tree.heading('total', text='Total (USD)')
        self.tree.heading('estatus', text='Estatus')
        self.tree.column('id', width=50)
        self.tree.column('numero', width=120)
        self.tree.column('cliente', width=200)
        self.tree.column('fecha', width=100)
        self.tree.column('total', width=100)
        self.tree.column('estatus', width=100)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        scrollbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def cargar_datos(self):
        for row in self.tree.get_children():
            self.tree.delete(row)
        estatus = self.combo_estatus.get()
        self.db.connect()
        if estatus == 'Todos':
            self.db.execute('''
                SELECT c.id, c.numero_cotizacion, cl.nombre, c.fecha_emision, c.total, c.estatus
                FROM cotizaciones c
                JOIN proyectos p ON c.proyecto_id = p.id
                JOIN clientes cl ON p.cliente_id = cl.id
                ORDER BY c.id DESC
            ''')
        else:
            self.db.execute('''
                SELECT c.id, c.numero_cotizacion, cl.nombre, c.fecha_emision, c.total, c.estatus
                FROM cotizaciones c
                JOIN proyectos p ON c.proyecto_id = p.id
                JOIN clientes cl ON p.cliente_id = cl.id
                WHERE c.estatus = ?
                ORDER BY c.id DESC
            ''', (estatus,))
        rows = self.db.fetchall()
        self.db.close()
        for row in rows:
            self.tree.insert('', tk.END, values=row)

# ------------------------- INICIO DE LA APLICACIÓN -------------------------
if __name__ == "__main__":
    app = App()
    app.mainloop()
import os
import sqlite3
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

try:
    from docx import Document
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Inches, Pt, RGBColor
    DOCX_DISPONIBLE = True
except ImportError:
    DOCX_DISPONIBLE = False


DB_NAME = "herreria_nuno.db"
LOGO_NAME = "logo.png"

MESES_CORTOS_ES = {
    1: "ene",
    2: "feb",
    3: "mar",
    4: "abr",
    5: "may",
    6: "jun",
    7: "jul",
    8: "ago",
    9: "sep",
    10: "oct",
    11: "nov",
    12: "dic",
}


PALETA = {
    "verde": "#2e7d32",
    "verde_hover": "#1b5e20",
    "rojo": "#c62828",
    "rojo_hover": "#8e0000",
    "azul": "#1565c0",
    "azul_hover": "#0d47a1",
    "word": "#2b579a",
    "word_hover": "#1e3f6f",
    "neutro": "#455a64",
    "neutro_hover": "#263238",
    "texto_claro": "#ffffff",
}


def crear_boton(parent, text, command, color="neutro", width=None):
    bg = PALETA.get(color, PALETA["neutro"])
    hover = PALETA.get(f"{color}_hover", PALETA["neutro_hover"])
    kwargs = {
        "text": text,
        "command": command,
        "bg": bg,
        "fg": PALETA["texto_claro"],
        "activebackground": hover,
        "activeforeground": PALETA["texto_claro"],
        "relief": "flat",
        "bd": 0,
        "padx": 10,
        "pady": 5,
        "cursor": "hand2",
        "font": ("TkDefaultFont", 9, "bold"),
    }
    if width is not None:
        kwargs["width"] = width
    btn = tk.Button(parent, **kwargs)
    btn.bind("<Enter>", lambda _e: btn.config(bg=hover))
    btn.bind("<Leave>", lambda _e: btn.config(bg=bg))
    return btn


def _ruta_logo(logo_name=LOGO_NAME):
    if os.path.isabs(logo_name) and os.path.exists(logo_name):
        return logo_name

    bases = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        bases.append(sys._MEIPASS)
    bases.append(os.path.dirname(os.path.abspath(__file__)))
    bases.append(os.getcwd())

    for base in bases:
        candidato = os.path.join(base, logo_name)
        if os.path.exists(candidato):
            return candidato
    return None


def _fecha_corta_es(fecha_str=None):
    if fecha_str:
        try:
            dt = datetime.strptime(fecha_str[:10], "%Y-%m-%d")
        except ValueError:
            dt = datetime.now()
    else:
        dt = datetime.now()
    mes = MESES_CORTOS_ES[dt.month]
    return f"{dt.day:02d}-{mes}-{str(dt.year)[-2:]}"


def _set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_table_borders(table, color="000000", sz="6", val="single"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_table_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def exportar_presupuesto_word(datos_trabajo, fabricaciones, ruta_salida):
    if not DOCX_DISPONIBLE:
        raise RuntimeError(
            "La librería 'python-docx' no está instalada.\n"
            "Instálala con: pip install python-docx"
        )

    (
        tid, cliente, domicilio, telefono,
        f_ent, _f_sal, _est_t, costo_total, _abo, _est_p
    ) = datos_trabajo

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Arial"
    style_normal.font.size = Pt(9.5)
    style_normal.font.color.rgb = RGBColor(0, 0, 0)

    def escribir_en_celda(cell, texto, bold=False, size=9, align=WD_ALIGN_PARAGRAPH.LEFT, color_rgb=(0, 0, 0), space_after=0):
        p = cell.paragraphs[0]
        p.alignment = align
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.05
        run = p.add_run(texto)
        run.bold = bold
        run.font.name = "Arial"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(*color_rgb)
        return p

    tbl_head = doc.add_table(rows=1, cols=3)
    tbl_head.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_head.autofit = False
    _set_table_no_borders(tbl_head)

    c_logo = tbl_head.cell(0, 0)
    c_info = tbl_head.cell(0, 1)
    c_folio = tbl_head.cell(0, 2)

    c_logo.width = Inches(1.55)
    c_info.width = Inches(4.15)
    c_folio.width = Inches(1.70)

    c_logo.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_info.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c_folio.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    _set_cell_margins(c_logo, top=20, bottom=20, left=0, right=80)
    _set_cell_margins(c_info, top=20, bottom=20, left=60, right=60)
    _set_cell_margins(c_folio, top=20, bottom=20, left=60, right=0)

    ruta_logo = _ruta_logo()
    p_logo = c_logo.paragraphs[0]
    p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_logo.paragraph_format.space_before = Pt(0)
    p_logo.paragraph_format.space_after = Pt(0)
    if ruta_logo:
        p_logo.add_run().add_picture(ruta_logo, width=Inches(1.45))

    p_tit = c_info.paragraphs[0]
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tit.paragraph_format.space_after = Pt(2)
    r_tit = p_tit.add_run("HERRERIA NUÑO")
    r_tit.bold = True
    r_tit.font.name = "Arial"
    r_tit.font.size = Pt(18)
    r_tit.font.color.rgb = RGBColor(0, 0, 0)

    for linea in (
        "Libano No. 367 Col. Los Sauces C.P. 63197",
        "Tepic Nayarit",
        "TEL:(311)143-77-38, O (311)743-50-31",
    ):
        p_l = c_info.add_paragraph()
        p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_l.paragraph_format.space_before = Pt(0)
        p_l.paragraph_format.space_after = Pt(1)
        r_l = p_l.add_run(linea)
        r_l.font.name = "Arial"
        r_l.font.size = Pt(9.5)
        r_l.font.color.rgb = RGBColor(0, 0, 0)

    tbl_folio = c_folio.add_table(rows=2, cols=1)
    tbl_folio.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borders(tbl_folio, color="000000", sz="8")
    f_hdr = tbl_folio.cell(0, 0)
    f_val = tbl_folio.cell(1, 0)
    f_hdr.width = Inches(1.65)
    f_val.width = Inches(1.65)
    _set_cell_shading(f_hdr, "D9D9D9")
    _set_cell_margins(f_hdr, top=40, bottom=40, left=80, right=80)
    _set_cell_margins(f_val, top=80, bottom=80, left=80, right=80)
    escribir_en_celda(f_hdr, "FOLIO", bold=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    escribir_en_celda(f_val, str(tid), bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, color_rgb=(180, 0, 0))

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_after = Pt(6)

    tbl_cli = doc.add_table(rows=4, cols=2)
    tbl_cli.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_cli.autofit = False
    _set_table_borders(tbl_cli, color="000000", sz="6")

    filas_cliente = [
        ("CLIENTE:", (cliente or "").strip().upper()),
        ("DOMICILIO:", (domicilio or "S/D").strip().upper() or "S/D"),
        ("FECHA:", _fecha_corta_es(f_ent)),
        ("TELEFONO:", (telefono or "").strip()),
    ]
    for i, (etiq, valor) in enumerate(filas_cliente):
        c_lbl = tbl_cli.cell(i, 0)
        c_val = tbl_cli.cell(i, 1)
        c_lbl.width = Inches(1.4)
        c_val.width = Inches(6.0)
        _set_cell_shading(c_lbl, "EDEDED")
        _set_cell_margins(c_lbl, top=50, bottom=50, left=100, right=80)
        _set_cell_margins(c_val, top=50, bottom=50, left=100, right=80)
        escribir_en_celda(c_lbl, etiq, bold=True, size=9)
        escribir_en_celda(c_val, valor, bold=(i == 0), size=9.5)

    p_sp2 = doc.add_paragraph()
    p_sp2.paragraph_format.space_after = Pt(8)

    tbl_items = doc.add_table(rows=1, cols=4)
    tbl_items.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_items.autofit = False
    _set_table_borders(tbl_items, color="000000", sz="6")

    anchos = [Inches(4.3), Inches(0.85), Inches(1.1), Inches(1.15)]
    encabezados = [
        ("DESCRIPCION", WD_ALIGN_PARAGRAPH.CENTER),
        ("CANTIDAD", WD_ALIGN_PARAGRAPH.CENTER),
        ("P. UNITARIO", WD_ALIGN_PARAGRAPH.CENTER),
        ("IMPORTE", WD_ALIGN_PARAGRAPH.CENTER),
    ]
    for j, (txt, aln) in enumerate(encabezados):
        c = tbl_items.cell(0, j)
        c.width = anchos[j]
        _set_cell_shading(c, "D9D9D9")
        _set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        escribir_en_celda(c, txt, bold=True, size=9, align=aln)

    subtotal = 0.0
    for desc, cant, p_unit, importe in fabricaciones:
        desc_txt = (desc or "").strip().upper()
        if not desc_txt:
            continue
        cant_val = float(cant or 1)
        pu_val = float(p_unit or 0)
        imp_val = float(importe if importe is not None else cant_val * pu_val)
        subtotal += imp_val

        cant_str = str(int(cant_val)) if cant_val.is_integer() else f"{cant_val:g}"

        row = tbl_items.add_row()
        valores_fila = [
            (desc_txt, WD_ALIGN_PARAGRAPH.LEFT),
            (cant_str, WD_ALIGN_PARAGRAPH.CENTER),
            (f"$ {pu_val:,.2f}", WD_ALIGN_PARAGRAPH.RIGHT),
            (f"$ {imp_val:,.2f}", WD_ALIGN_PARAGRAPH.RIGHT),
        ]
        for j, (txt, aln) in enumerate(valores_fila):
            c = row.cells[j]
            c.width = anchos[j]
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(c, top=70, bottom=70, left=90, right=90)
            escribir_en_celda(c, txt, bold=False, size=9, align=aln)

    if subtotal == 0.0 and float(costo_total or 0) > 0:
        subtotal = float(costo_total)

    for etiqueta, monto, is_total in (
        ("SUB TOTAL", subtotal, False),
        ("TOTAL", subtotal, True),
    ):
        row = tbl_items.add_row()
        c_vacio = row.cells[0].merge(row.cells[1])
        c_vacio.width = anchos[0] + anchos[1]
        _set_cell_margins(c_vacio, top=60, bottom=60, left=80, right=80)
        escribir_en_celda(c_vacio, "", size=9)

        c_etq = row.cells[2]
        c_val = row.cells[3]
        c_etq.width = anchos[2]
        c_val.width = anchos[3]
        if is_total:
            _set_cell_shading(c_etq, "D9D9D9")
            _set_cell_shading(c_val, "D9D9D9")
        _set_cell_margins(c_etq, top=60, bottom=60, left=80, right=80)
        _set_cell_margins(c_val, top=60, bottom=60, left=80, right=80)
        escribir_en_celda(c_etq, etiqueta, bold=True, size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT)
        escribir_en_celda(c_val, f"$ {monto:,.2f}", bold=True, size=9.5, align=WD_ALIGN_PARAGRAPH.RIGHT)

    p_sp3 = doc.add_paragraph()
    p_sp3.paragraph_format.space_after = Pt(14)

    notas = [
        "** LOS PRECIOS PUEDEN VARIAR DE ACUERDO AL PRECIO DEL DÓLAR Y/O EL AUMENTO DE LOS INSUMOS",
        "EL VALOR DE LA PRESENTE TIENE UN PLAZO VALIDO DE OCHO DIAS CALENDARIO ACUERDO A LA FECHA ARRIBA SEÑALADA, DESPUES DE ESTOS SE ELABORA NUEVA COTIZACION Y SI REQUIERE FACTURA SE LE AUMENTARA EL CORRESPONDIENTE IVA QUE SERIA EL 16%",
        "** PARA INICIAR EL TRABAJO SE TENDRA QUE DAR EL 60% DE ANTICIPO",
    ]
    for nota in notas:
        p_n = doc.add_paragraph()
        p_n.paragraph_format.space_before = Pt(0)
        p_n.paragraph_format.space_after = Pt(4)
        p_n.paragraph_format.line_spacing = 1.1
        r_n = p_n.add_run(nota)
        r_n.bold = True if nota.startswith("**") else False
        r_n.font.name = "Arial"
        r_n.font.size = Pt(8)
        r_n.font.color.rgb = RGBColor(0, 0, 0)

    doc.save(ruta_salida)


def inicializar_base_datos(db_path=DB_NAME):
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS trabajos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente TEXT NOT NULL,
            domicilio TEXT DEFAULT '',
            telefono TEXT DEFAULT '',
            fecha_entrada TEXT NOT NULL,
            fecha_salida TEXT DEFAULT '',
            estado_taller TEXT NOT NULL DEFAULT 'En proceso',
            costo_total REAL NOT NULL DEFAULT 0.0,
            abonado REAL NOT NULL DEFAULT 0.0,
            estado_pago TEXT NOT NULL DEFAULT 'Por pagar'
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS fabricaciones_trabajo (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trabajo_id INTEGER NOT NULL,
            descripcion TEXT NOT NULL,
            cantidad REAL NOT NULL DEFAULT 1.0,
            precio_unitario REAL NOT NULL DEFAULT 0.0,
            importe REAL NOT NULL DEFAULT 0.0,
            FOREIGN KEY (trabajo_id) REFERENCES trabajos(id) ON DELETE CASCADE
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS abonos_trabajos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trabajo_id INTEGER NOT NULL,
            monto REAL NOT NULL,
            fecha_abono TEXT NOT NULL,
            nota TEXT DEFAULT '',
            FOREIGN KEY (trabajo_id) REFERENCES trabajos(id) ON DELETE CASCADE
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS notas_trabajos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trabajo_id INTEGER NOT NULL,
            nota TEXT NOT NULL,
            fecha_nota TEXT NOT NULL,
            FOREIGN KEY (trabajo_id) REFERENCES trabajos(id) ON DELETE CASCADE
        )
    """)

    conn.commit()
    conn.close()


class AppHerreriaNuno(tk.Tk):
    def __init__(self, db_path=DB_NAME):
        super().__init__()
        self.db_path = db_path
        inicializar_base_datos(self.db_path)

        self.title("Herrería Nuño - Control de Trabajos, Presupuestos y Abonos")
        self.geometry("1260x730")
        self.minsize(1060, 620)

        self.fabricaciones_temporales = []
        self._construir_interfaz()
        self.refrescar_todo()

    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def _construir_interfaz(self):
        notebook = ttk.Notebook(self)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)

        self.tab_entrada = ttk.Frame(notebook)
        self.tab_proceso = ttk.Frame(notebook)
        self.tab_entregados = ttk.Frame(notebook)
        self.tab_todos = ttk.Frame(notebook)

        notebook.add(self.tab_entrada, text="1. Nuevo Trabajo y Presupuesto")
        notebook.add(self.tab_proceso, text="2. En Proceso (Diario / Buscador)")
        notebook.add(self.tab_entregados, text="3. Entregados y Abonos")
        notebook.add(self.tab_todos, text="4. Todos los Trabajos")

        self._armar_tab_entrada()
        self._armar_tab_proceso()
        self._armar_tab_entregados()
        self._armar_tab_todos()

    def _exportar_word_trabajo(self, tid):
        if not DOCX_DISPONIBLE:
            messagebox.showerror(
                "Falta python-docx",
                "Para generar documentos de Word instala python-docx:\n\npip install python-docx"
            )
            return

        conn = self._connect()
        cur = conn.cursor()
        cur.execute("""
            SELECT id, cliente, domicilio, telefono,
                   fecha_entrada, fecha_salida, estado_taller, costo_total, abonado, estado_pago
            FROM trabajos WHERE id = ?
        """, (tid,))
        trab = cur.fetchone()
        cur.execute("""
            SELECT descripcion, cantidad, precio_unitario, importe
            FROM fabricaciones_trabajo WHERE trabajo_id = ? ORDER BY id ASC
        """, (tid,))
        fabs = cur.fetchall()
        conn.close()

        if not trab:
            messagebox.showwarning("No encontrado", "No se encontró el trabajo.")
            return

        _id, cli, *_rest = trab
        base_nombre = f"Presupuesto_{cli}_{tid}".strip().replace(" ", "_")
        nombre_limpio = "".join(c for c in base_nombre if c.isalnum() or c in ("_", "-")) or f"Presupuesto_{tid}"

        ruta = filedialog.asksaveasfilename(
            parent=self,
            title="Guardar Presupuesto en Word",
            initialfile=f"{nombre_limpio}.docx",
            defaultextension=".docx",
            filetypes=[("Documento de Word (*.docx)", "*.docx")],
        )
        if not ruta:
            return

        try:
            exportar_presupuesto_word(trab, fabs, ruta)
            messagebox.showinfo("Word generado", f"Presupuesto guardado en:\n{ruta}")
        except Exception as exc:
            messagebox.showerror("Error al generar Word", str(exc))

    def _recalcular_totales_trabajo(self, trabajo_id, conn=None):
        cerrar_al_final = False
        if conn is None:
            conn = self._connect()
            cerrar_al_final = True

        cur = conn.cursor()
        cur.execute("SELECT COALESCE(SUM(importe), 0.0) FROM fabricaciones_trabajo WHERE trabajo_id = ?", (trabajo_id,))
        suma_fab = float(cur.fetchone()[0] or 0.0)

        cur.execute("SELECT COALESCE(SUM(monto), 0.0) FROM abonos_trabajos WHERE trabajo_id = ?", (trabajo_id,))
        suma_abonos = float(cur.fetchone()[0] or 0.0)

        cur.execute("SELECT costo_total FROM trabajos WHERE id = ?", (trabajo_id,))
        row = cur.fetchone()
        if not row:
            if cerrar_al_final:
                conn.commit()
                conn.close()
            return

        costo_actual = float(row[0] or 0.0)
        cur.execute("SELECT COUNT(*) FROM fabricaciones_trabajo WHERE trabajo_id = ?", (trabajo_id,))
        tiene_fabs = int(cur.fetchone()[0] or 0) > 0
        nuevo_total = suma_fab if tiene_fabs else costo_actual

        nuevo_abonado = suma_abonos
        nuevo_estado_pago = "Pagado" if (nuevo_abonado >= nuevo_total - 0.001 and nuevo_total > 0) else "Por pagar"

        cur.execute("""
            UPDATE trabajos
            SET costo_total = ?, abonado = ?, estado_pago = ?
            WHERE id = ?
        """, (nuevo_total, nuevo_abonado, nuevo_estado_pago, trabajo_id))

        if cerrar_al_final:
            conn.commit()
            conn.close()

    def _eliminar_trabajo_por_id(self, tid):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute("SELECT cliente FROM trabajos WHERE id = ?", (tid,))
        dato = cur.fetchone()
        conn.close()

        if not dato:
            messagebox.showwarning("No encontrado", "El trabajo ya no existe en la base de datos.")
            self.refrescar_todo()
            return

        cli = dato[0]
        if not messagebox.askyesno(
            "Eliminar trabajo completo",
            f"¿Seguro que deseas eliminar este trabajo por completo?\n\nFolio #{tid} - {cli}\n\nSe borrarán también sus fabricaciones, abonos y notas."
        ):
            return

        conn = self._connect()
        cur = conn.cursor()
        cur.execute("DELETE FROM notas_trabajos WHERE trabajo_id = ?", (tid,))
        cur.execute("DELETE FROM abonos_trabajos WHERE trabajo_id = ?", (tid,))
        cur.execute("DELETE FROM fabricaciones_trabajo WHERE trabajo_id = ?", (tid,))
        cur.execute("DELETE FROM trabajos WHERE id = ?", (tid,))
        conn.commit()
        conn.close()

        self.refrescar_todo()
        messagebox.showinfo("Eliminado", "El trabajo y sus registros asociados fueron eliminados.")

    def _abrir_modal_editar_fabricaciones(self, trabajo_id, on_guardar=None):
        conn = self._connect()
        cur = conn.cursor()
        cur.execute("SELECT cliente FROM trabajos WHERE id = ?", (trabajo_id,))
        trab = cur.fetchone()
        cur.execute("""
            SELECT id, descripcion, cantidad, precio_unitario, importe
            FROM fabricaciones_trabajo WHERE trabajo_id = ? ORDER BY id ASC
        """, (trabajo_id,))
        filas = cur.fetchall()
        conn.close()

        if not trab:
            return

        cli = trab[0]
        items = [[fid, desc, float(cant), float(pu), float(imp)] for fid, desc, cant, pu, imp in filas]

        modal = tk.Toplevel(self)
        modal.title(f"Editar Fabricaciones - Folio #{trabajo_id} ({cli})")
        modal.geometry("760x470")
        modal.transient(self)
        modal.grab_set()

        ttk.Label(modal, text=f"Cliente: {cli}   |   Folio: #{trabajo_id}", font=("TkDefaultFont", 10, "bold")).pack(
            anchor="w", padx=12, pady=(10, 4)
        )

        frm_ed = ttk.Frame(modal, padding=(12, 6))
        frm_ed.pack(fill="x")

        ttk.Label(frm_ed, text="Descripción:").pack(side="left")
        ent_desc = ttk.Entry(frm_ed, width=28)
        ent_desc.pack(side="left", padx=(4, 8), fill="x", expand=True)

        ttk.Label(frm_ed, text="Cant:").pack(side="left")
        ent_cant = ttk.Entry(frm_ed, width=6)
        ent_cant.insert(0, "1")
        ent_cant.pack(side="left", padx=(4, 8))

        ttk.Label(frm_ed, text="P. Unit ($):").pack(side="left")
        ent_pu = ttk.Entry(frm_ed, width=10)
        ent_pu.pack(side="left", padx=(4, 8))

        cols = ("descripcion", "cantidad", "p_unitario", "importe")
        tree = ttk.Treeview(modal, columns=cols, show="headings", height=11)
        tree.heading("descripcion", text="Descripción de fabricación")
        tree.heading("cantidad", text="Cant.")
        tree.heading("p_unitario", text="P. Unitario ($)")
        tree.heading("importe", text="Importe ($)")
        tree.column("descripcion", width=390)
        tree.column("cantidad", width=65, anchor="center")
        tree.column("p_unitario", width=115, anchor="e")
        tree.column("importe", width=115, anchor="e")
        tree.pack(fill="both", expand=True, padx=12, pady=6)

        lbl_total = ttk.Label(modal, text="Nuevo Total: $0.00", font=("TkDefaultFont", 11, "bold"))
        lbl_total.pack(anchor="w", padx=12)

        def refrescar_tabla():
            for it in tree.get_children():
                tree.delete(it)
            total = 0.0
            for _, desc, cant, pu, imp in items:
                total += imp
                cant_str = str(int(cant)) if cant.is_integer() else f"{cant:g}"
                tree.insert("", tk.END, values=(desc, cant_str, f"${pu:,.2f}", f"${imp:,.2f}"))
            lbl_total.config(text=f"Nuevo Total Presupuesto: ${total:,.2f}")

        def al_seleccionar(_event=None):
            sel = tree.selection()
            if not sel:
                return
            idx = tree.index(sel[0])
            _, desc, cant, pu, _imp = items[idx]
            ent_desc.delete(0, tk.END)
            ent_desc.insert(0, desc)
            ent_cant.delete(0, tk.END)
            ent_cant.insert(0, f"{cant:g}")
            ent_pu.delete(0, tk.END)
            ent_pu.insert(0, f"{pu:.2f}")

        tree.bind("<<TreeviewSelect>>", al_seleccionar)

        def leer_campos():
            desc = ent_desc.get().strip()
            if not desc:
                messagebox.showwarning("Dato faltante", "Escribe la descripción de la fabricación.")
                return None
            try:
                cant = float(ent_cant.get().strip().replace(",", ""))
                if cant <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Cantidad inválida", "Escribe una cantidad numérica válida mayor a 0.")
                return None
            try:
                pu = float(ent_pu.get().strip().replace(",", ""))
                if pu < 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Precio inválido", "Escribe un precio unitario válido.")
                return None
            return desc, cant, pu, cant * pu

        def agregar_item():
            datos = leer_campos()
            if not datos:
                return
            desc, cant, pu, imp = datos
            items.append([None, desc, cant, pu, imp])
            ent_desc.delete(0, tk.END)
            ent_cant.delete(0, tk.END)
            ent_cant.insert(0, "1")
            ent_pu.delete(0, tk.END)
            refrescar_tabla()

        def actualizar_item():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Selecciona un renglón", "Elige una fabricación para actualizar.")
                return
            datos = leer_campos()
            if not datos:
                return
            idx = tree.index(sel[0])
            desc, cant, pu, imp = datos
            items[idx][1] = desc
            items[idx][2] = cant
            items[idx][3] = pu
            items[idx][4] = imp
            refrescar_tabla()

        def quitar_item():
            sel = tree.selection()
            if not sel:
                return
            idx = tree.index(sel[0])
            items.pop(idx)
            refrescar_tabla()

        def guardar_todo():
            conn_g = self._connect()
            cur_g = conn_g.cursor()
            cur_g.execute("DELETE FROM fabricaciones_trabajo WHERE trabajo_id = ?", (trabajo_id,))
            for _, desc, cant, pu, imp in items:
                cur_g.execute("""
                    INSERT INTO fabricaciones_trabajo (trabajo_id, descripcion, cantidad, precio_unitario, importe)
                    VALUES (?, ?, ?, ?, ?)
                """, (trabajo_id, desc, cant, pu, imp))
            self._recalcular_totales_trabajo(trabajo_id, conn=conn_g)
            conn_g.commit()
            conn_g.close()

            modal.destroy()
            self.refrescar_todo()
            if callable(on_guardar):
                on_guardar()
            messagebox.showinfo("Fabricaciones guardadas", "Se actualizaron las fabricaciones y el presupuesto total.")

        crear_boton(frm_ed, "+ Agregar", agregar_item, color="azul").pack(side="left", padx=(0, 4))
        crear_boton(frm_ed, "Actualizar fila", actualizar_item, color="azul").pack(side="left")

        pie = ttk.Frame(modal, padding=12)
        pie.pack(fill="x")
        crear_boton(pie, "Quitar fabricación", quitar_item, color="rojo").pack(side="left")
        crear_boton(pie, "Guardar Fabricaciones", guardar_todo, color="verde").pack(side="right")

        refrescar_tabla()

    # -------------------- PESTAÑA 1: NUEVO TRABAJO Y PRESUPUESTO --------------------
    def _armar_tab_entrada(self):
        marco_izq = ttk.LabelFrame(self.tab_entrada, text="Datos del Cliente", padding=12)
        marco_izq.pack(side="left", fill="both", expand=False, padx=(10, 5), pady=10)

        marco_der = ttk.LabelFrame(self.tab_entrada, text="Fabricaciones del Presupuesto", padding=12)
        marco_der.pack(side="right", fill="both", expand=True, padx=(5, 10), pady=10)

        ttk.Label(marco_izq, text="Nombre del cliente:").grid(row=0, column=0, sticky="w", pady=8)
        self.ent_cliente = ttk.Entry(marco_izq, width=32)
        self.ent_cliente.grid(row=0, column=1, sticky="ew", pady=8, padx=(6, 0))

        ttk.Label(marco_izq, text="Domicilio:").grid(row=1, column=0, sticky="w", pady=8)
        self.ent_domicilio = ttk.Entry(marco_izq, width=32)
        self.ent_domicilio.grid(row=1, column=1, sticky="ew", pady=8, padx=(6, 0))

        ttk.Label(marco_izq, text="Teléfono:").grid(row=2, column=0, sticky="w", pady=8)
        self.ent_telefono = ttk.Entry(marco_izq, width=32)
        self.ent_telefono.grid(row=2, column=1, sticky="ew", pady=8, padx=(6, 0))

        marco_izq.columnconfigure(1, weight=1)

        fila_fab = ttk.Frame(marco_der)
        fila_fab.pack(fill="x", pady=(0, 8))

        ttk.Label(fila_fab, text="Fabricación:").pack(side="left")
        self.ent_desc_fab = ttk.Entry(fila_fab, width=28)
        self.ent_desc_fab.pack(side="left", padx=(4, 8), fill="x", expand=True)

        ttk.Label(fila_fab, text="Cant:").pack(side="left")
        self.ent_cant_fab = ttk.Entry(fila_fab, width=6)
        self.ent_cant_fab.insert(0, "1")
        self.ent_cant_fab.pack(side="left", padx=(4, 8))

        ttk.Label(fila_fab, text="P. Unit ($):").pack(side="left")
        self.ent_pu_fab = ttk.Entry(fila_fab, width=10)
        self.ent_pu_fab.pack(side="left", padx=(4, 8))

        crear_boton(fila_fab, "+ Agregar", self._agregar_fabricacion, color="azul").pack(side="left")

        cols_fab = ("descripcion", "cantidad", "p_unitario", "importe")
        self.tree_fab = ttk.Treeview(marco_der, columns=cols_fab, show="headings", height=12)
        self.tree_fab.heading("descripcion", text="Descripción de fabricación")
        self.tree_fab.heading("cantidad", text="Cant.")
        self.tree_fab.heading("p_unitario", text="P. Unitario ($)")
        self.tree_fab.heading("importe", text="Importe ($)")
        self.tree_fab.column("descripcion", width=360)
        self.tree_fab.column("cantidad", width=65, anchor="center")
        self.tree_fab.column("p_unitario", width=110, anchor="e")
        self.tree_fab.column("importe", width=110, anchor="e")
        self.tree_fab.pack(fill="both", expand=True)

        crear_boton(
            marco_der, "Quitar fabricación seleccionada", self._quitar_fabricacion, color="rojo"
        ).pack(anchor="w", pady=(6, 10))

        pie_presupuesto = ttk.Frame(marco_der)
        pie_presupuesto.pack(fill="x", pady=(5, 0))

        self.lbl_total_presupuesto = ttk.Label(
            pie_presupuesto, text="Total Presupuesto: $0.00", font=("TkDefaultFont", 12, "bold")
        )
        self.lbl_total_presupuesto.pack(side="left")

        crear_boton(
            pie_presupuesto, "Finalizar y Guardar Trabajo", self._finalizar_entrada, color="verde"
        ).pack(side="right")

    def _agregar_fabricacion(self):
        desc = self.ent_desc_fab.get().strip()
        cant_txt = self.ent_cant_fab.get().strip().replace(",", "")
        pu_txt = self.ent_pu_fab.get().strip().replace(",", "")

        if not desc:
            messagebox.showwarning("Dato faltante", "Escribe la fabricación que se va a realizar.")
            return
        try:
            cant = float(cant_txt)
            if cant <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Cantidad inválida", "Escribe una cantidad numérica válida mayor a 0.")
            return
        try:
            pu = float(pu_txt)
            if pu < 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Precio inválido", "Escribe un precio unitario numérico válido.")
            return

        importe = cant * pu
        self.fabricaciones_temporales.append((desc, cant, pu, importe))
        self.ent_desc_fab.delete(0, tk.END)
        self.ent_cant_fab.delete(0, tk.END)
        self.ent_cant_fab.insert(0, "1")
        self.ent_pu_fab.delete(0, tk.END)
        self.ent_desc_fab.focus()
        self._refrescar_lista_fabricaciones()

    def _quitar_fabricacion(self):
        sel = self.tree_fab.selection()
        if not sel:
            return
        idx = self.tree_fab.index(sel[0])
        self.fabricaciones_temporales.pop(idx)
        self._refrescar_lista_fabricaciones()

    def _refrescar_lista_fabricaciones(self):
        for item in self.tree_fab.get_children():
            self.tree_fab.delete(item)
        total = 0.0
        for desc, cant, pu, imp in self.fabricaciones_temporales:
            total += imp
            cant_str = str(int(cant)) if cant.is_integer() else f"{cant:g}"
            self.tree_fab.insert("", tk.END, values=(desc, cant_str, f"${pu:,.2f}", f"${imp:,.2f}"))
        self.lbl_total_presupuesto.config(text=f"Total Presupuesto: ${total:,.2f}")

    def _finalizar_entrada(self):
        cliente = self.ent_cliente.get().strip()
        if not cliente:
            messagebox.showwarning("Dato requerido", "Ingresa el nombre del cliente.")
            return
        if not self.fabricaciones_temporales:
            messagebox.showwarning("Sin fabricaciones", "Agrega al menos una fabricación antes de finalizar.")
            return

        total_presupuesto = sum(imp for _, _, _, imp in self.fabricaciones_temporales)
        fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        conn = self._connect()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO trabajos (
                cliente, domicilio, telefono,
                fecha_entrada, estado_taller, costo_total, abonado, estado_pago
            ) VALUES (?, ?, ?, ?, 'En proceso', ?, 0.0, 'Por pagar')
        """, (
            cliente,
            self.ent_domicilio.get().strip(),
            self.ent_telefono.get().strip(),
            fecha_actual,
            total_presupuesto,
        ))
        trabajo_id = cur.lastrowid

        for desc, cant, pu, imp in self.fabricaciones_temporales:
            cur.execute("""
                INSERT INTO fabricaciones_trabajo (trabajo_id, descripcion, cantidad, precio_unitario, importe)
                VALUES (?, ?, ?, ?, ?)
            """, (trabajo_id, desc, cant, pu, imp))

        conn.commit()
        conn.close()

        self.fabricaciones_temporales.clear()
        for campo in (self.ent_cliente, self.ent_domicilio, self.ent_telefono):
            campo.delete(0, tk.END)
        self._refrescar_lista_fabricaciones()
        self.refrescar_todo()
        messagebox.showinfo(
            "Trabajo registrado",
            f"Trabajo guardado con Folio #{trabajo_id} y presupuesto total de ${total_presupuesto:,.2f}."
        )

    # -------------------- PESTAÑA 2: EN PROCESO --------------------
    def _armar_tab_proceso(self):
        barra = ttk.Frame(self.tab_proceso, padding=10)
        barra.pack(fill="x")

        ttk.Label(barra, text="Buscar (cliente, domicilio, teléfono, fecha):").pack(side="left")
        self.var_buscar_proceso = tk.StringVar()
        self.var_buscar_proceso.trace_add("write", lambda *_: self._cargar_trabajos_proceso())
        ttk.Entry(barra, textvariable=self.var_buscar_proceso, width=32).pack(side="left", padx=(6, 12))

        ttk.Label(barra, text="Fecha (AAAA-MM-DD):").pack(side="left")
        self.var_fecha_proceso = tk.StringVar(value=datetime.now().strftime("%Y-%m-%d"))
        ttk.Entry(barra, textvariable=self.var_fecha_proceso, width=12).pack(side="left", padx=(4, 6))

        self.var_solo_fecha = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            barra, text="Solo esta fecha", variable=self.var_solo_fecha, command=self._cargar_trabajos_proceso
        ).pack(side="left", padx=(0, 8))

        crear_boton(barra, "Hoy", self._ir_a_hoy, color="neutro").pack(side="left", padx=(0, 6))
        crear_boton(barra, "Ver todo", self._ver_todos_proceso, color="neutro").pack(side="left")

        cols = ("id", "cliente", "domicilio", "telefono", "entrada", "presupuesto")
        self.tree_proceso = ttk.Treeview(self.tab_proceso, columns=cols, show="headings", height=16)
        encabezados = {
            "id": ("Folio", 60),
            "cliente": ("Cliente", 240),
            "domicilio": ("Domicilio", 260),
            "telefono": ("Teléfono", 130),
            "entrada": ("Fecha Registro", 150),
            "presupuesto": ("Presupuesto", 125),
        }
        for col, (texto, ancho) in encabezados.items():
            self.tree_proceso.heading(col, text=texto)
            self.tree_proceso.column(col, width=ancho, anchor="e" if col == "presupuesto" else "w")
        self.tree_proceso.pack(fill="both", expand=True, padx=10)

        acciones = ttk.Frame(self.tab_proceso, padding=10)
        acciones.pack(fill="x")

        crear_boton(acciones, "Ver fabricaciones", self._ver_fabricaciones_seleccionado, color="neutro").pack(side="left")
        crear_boton(acciones, "Editar fabricaciones", self._editar_fabricaciones_proceso, color="azul").pack(
            side="left", padx=(8, 0)
        )
        crear_boton(acciones, "Eliminar trabajo", self._eliminar_proceso_seleccionado, color="rojo").pack(
            side="left", padx=(8, 0)
        )
        crear_boton(acciones, "Generar Word", self._exportar_word_proceso, color="word").pack(
            side="left", padx=(8, 0)
        )
        crear_boton(
            acciones, "Registrar Entrega", self._abrir_modal_salida, color="verde"
        ).pack(side="right")

    def _exportar_word_proceso(self):
        sel = self.tree_proceso.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para generar su presupuesto en Word.")
            return
        tid = int(self.tree_proceso.item(sel[0], "values")[0])
        self._exportar_word_trabajo(tid)

    def _editar_fabricaciones_proceso(self):
        sel = self.tree_proceso.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para editar sus fabricaciones.")
            return
        tid = int(self.tree_proceso.item(sel[0], "values")[0])
        self._abrir_modal_editar_fabricaciones(tid)

    def _eliminar_proceso_seleccionado(self):
        sel = self.tree_proceso.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para eliminar.")
            return
        tid = int(self.tree_proceso.item(sel[0], "values")[0])
        self._eliminar_trabajo_por_id(tid)

    def _ir_a_hoy(self):
        self.var_fecha_proceso.set(datetime.now().strftime("%Y-%m-%d"))
        self.var_solo_fecha.set(True)
        self.var_buscar_proceso.set("")
        self._cargar_trabajos_proceso()

    def _ver_todos_proceso(self):
        self.var_solo_fecha.set(False)
        self._cargar_trabajos_proceso()

    def _cargar_trabajos_proceso(self):
        for item in self.tree_proceso.get_children():
            self.tree_proceso.delete(item)

        busqueda = self.var_buscar_proceso.get().strip()
        fecha = self.var_fecha_proceso.get().strip()
        solo_fecha = self.var_solo_fecha.get()

        query = """
            SELECT id, cliente, domicilio, telefono, fecha_entrada, costo_total
            FROM trabajos
            WHERE estado_taller = 'En proceso'
        """
        params = []

        if busqueda:
            like = f"%{busqueda}%"
            query += """
                AND (cliente LIKE ? OR domicilio LIKE ? OR telefono LIKE ? OR fecha_entrada LIKE ?)
            """
            params.extend([like, like, like, like])
        elif solo_fecha and fecha:
            query += " AND date(fecha_entrada) = date(?)"
            params.append(fecha)

        query += " ORDER BY id DESC"

        conn = self._connect()
        cur = conn.cursor()
        cur.execute(query, params)
        filas = cur.fetchall()
        conn.close()

        for tid, cli, dom, tel, ent, tot in filas:
            self.tree_proceso.insert(
                "", tk.END, values=(tid, cli, dom, tel, ent, f"${float(tot):,.2f}")
            )

    def _ver_fabricaciones_seleccionado(self):
        sel = self.tree_proceso.selection()
        if not sel:
            messagebox.showinfo("Selecciona un trabajo", "Elige un trabajo de la lista.")
            return
        tid = self.tree_proceso.item(sel[0], "values")[0]
        conn = self._connect()
        cur = conn.cursor()
        cur.execute("SELECT descripcion, cantidad, precio_unitario, importe FROM fabricaciones_trabajo WHERE trabajo_id = ?", (tid,))
        fabs = cur.fetchall()
        conn.close()

        if not fabs:
            messagebox.showinfo("Fabricaciones", "No hay fabricaciones registradas.")
            return
        detalle = "\n".join(
            f"• {d} (Cant: {c:g} x ${pu:,.2f}) = ${imp:,.2f}" for d, c, pu, imp in fabs
        )
        messagebox.showinfo("Detalle del presupuesto", detalle)

    def _abrir_modal_salida(self):
        sel = self.tree_proceso.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Selecciona el trabajo que ya se entregó.")
            return

        vals = self.tree_proceso.item(sel[0], "values")
        tid = int(vals[0])
        cliente = vals[1]
        total_presupuesto = float(vals[5].replace("$", "").replace(",", ""))

        modal = tk.Toplevel(self)
        modal.title("Registrar Entrega y Estado de Pago")
        modal.geometry("390x250")
        modal.transient(self)
        modal.grab_set()

        ttk.Label(modal, text=f"Cliente: {cliente} (Folio #{tid})", font=("TkDefaultFont", 10, "bold")).pack(pady=(12, 4))
        ttk.Label(modal, text=f"Total a cobrar: ${total_presupuesto:,.2f}").pack(pady=(0, 8))

        frm = ttk.Frame(modal, padding=10)
        frm.pack(fill="x")

        ttk.Label(frm, text="Estado de pago:").grid(row=0, column=0, sticky="w", pady=5)
        cb_estado = ttk.Combobox(frm, values=["Pagado", "Por pagar"], state="readonly", width=18)
        cb_estado.set("Por pagar")
        cb_estado.grid(row=0, column=1, sticky="ew", pady=5)

        ttk.Label(frm, text="Abono inicial ($):").grid(row=1, column=0, sticky="w", pady=5)
        ent_abono = ttk.Entry(frm, width=18)
        ent_abono.insert(0, "0")
        ent_abono.grid(row=1, column=1, sticky="ew", pady=5)

        def confirmar_salida():
            estado = cb_estado.get()
            try:
                abono = float(ent_abono.get().strip().replace(",", "") or "0")
                if abono < 0 or abono > total_presupuesto:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Monto inválido", "Revisa el abono inicial.")
                return

            if estado == "Pagado":
                abono = total_presupuesto
            elif abono >= total_presupuesto:
                estado = "Pagado"
                abono = total_presupuesto

            fecha_salida = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn = self._connect()
            cur = conn.cursor()
            cur.execute("""
                UPDATE trabajos
                SET fecha_salida = ?, estado_taller = 'Entregado', abonado = ?, estado_pago = ?
                WHERE id = ?
            """, (fecha_salida, abono, estado, tid))

            if abono > 0:
                cur.execute("""
                    INSERT INTO abonos_trabajos (trabajo_id, monto, fecha_abono, nota)
                    VALUES (?, ?, ?, 'Pago/abono al entregar')
                """, (tid, abono, fecha_salida))

            conn.commit()
            conn.close()
            modal.destroy()
            self.refrescar_todo()
            messagebox.showinfo("Entrega registrada", "El trabajo pasó a Entregados y Abonos.")

        crear_boton(modal, "Confirmar Entrega", confirmar_salida, color="verde").pack(pady=12)

    # -------------------- PESTAÑA 3: ENTREGADOS Y ABONOS --------------------
    def _armar_tab_entregados(self):
        barra = ttk.Frame(self.tab_entregados, padding=10)
        barra.pack(fill="x")

        ttk.Label(barra, text="Buscar:").pack(side="left")
        self.var_buscar_ent = tk.StringVar()
        self.var_buscar_ent.trace_add("write", lambda *_: self._cargar_entregados())
        ttk.Entry(barra, textvariable=self.var_buscar_ent, width=28).pack(side="left", padx=(6, 12))

        ttk.Label(barra, text="Pago:").pack(side="left")
        self.cb_filtro_pago = ttk.Combobox(
            barra, values=["Todos", "Por pagar", "Pagado"], state="readonly", width=14
        )
        self.cb_filtro_pago.set("Por pagar")
        self.cb_filtro_pago.bind("<<ComboboxSelected>>", lambda *_: self._cargar_entregados())
        self.cb_filtro_pago.pack(side="left", padx=(4, 12))

        ttk.Label(barra, text="Tip: Doble clic para ver y editar abonos con fecha y hora.").pack(side="left")

        cols = ("id", "cliente", "telefono", "salida", "total", "abonado", "saldo", "estado")
        self.tree_ent = ttk.Treeview(self.tab_entregados, columns=cols, show="headings", height=16)
        enc = {
            "id": ("Folio", 55),
            "cliente": ("Cliente", 230),
            "telefono": ("Teléfono", 120),
            "salida": ("Entrega", 150),
            "total": ("Total", 105),
            "abonado": ("Abonado", 105),
            "saldo": ("Saldo pend.", 105),
            "estado": ("Estado pago", 98),
        }
        for col, (txt, w) in enc.items():
            self.tree_ent.heading(col, text=txt)
            self.tree_ent.column(
                col,
                width=w,
                anchor="e" if col in ("total", "abonado", "saldo") else "w",
            )
        self.tree_ent.pack(fill="both", expand=True, padx=10)
        self.tree_ent.bind("<Double-1>", self._on_doble_clic_entregados)

        pie = ttk.Frame(self.tab_entregados, padding=10)
        pie.pack(fill="x")

        self.lbl_resumen_cobros = ttk.Label(pie, text="Saldo por cobrar: $0.00", font=("TkDefaultFont", 11, "bold"))
        self.lbl_resumen_cobros.pack(side="left")

        crear_boton(pie, "Eliminar trabajo", self._eliminar_entregado_seleccionado, color="rojo").pack(
            side="right", padx=(8, 0)
        )
        crear_boton(pie, "Editar / Historial Abonos", self._abrir_historial_abonos_seleccionado, color="azul").pack(
            side="right", padx=(8, 0)
        )
        crear_boton(pie, "Registrar Abono / Liquidar", self._registrar_abono, color="verde").pack(side="right")

    def _eliminar_entregado_seleccionado(self):
        sel = self.tree_ent.selection()
        if not sel:
            messagebox.showwarning("Selecciona un registro", "Elige un trabajo para eliminar.")
            return
        tid = int(self.tree_ent.item(sel[0], "values")[0])
        self._eliminar_trabajo_por_id(tid)

    def _cargar_entregados(self):
        for item in self.tree_ent.get_children():
            self.tree_ent.delete(item)

        busq = self.var_buscar_ent.get().strip()
        filtro = self.cb_filtro_pago.get()

        query = """
            SELECT id, cliente, telefono, fecha_salida, costo_total, abonado, estado_pago
            FROM trabajos
            WHERE estado_taller = 'Entregado'
        """
        params = []
        if filtro != "Todos":
            query += " AND estado_pago = ?"
            params.append(filtro)
        if busq:
            like = f"%{busq}%"
            query += " AND (cliente LIKE ? OR domicilio LIKE ? OR telefono LIKE ?)"
            params.extend([like, like, like])
        query += " ORDER BY id DESC"

        conn = self._connect()
        cur = conn.cursor()
        cur.execute(query, params)
        filas = cur.fetchall()
        conn.close()

        total_pendiente = 0.0
        for tid, cli, tel, sal, tot, abo, est in filas:
            saldo = max(0.0, float(tot) - float(abo))
            total_pendiente += saldo
            self.tree_ent.insert(
                "",
                tk.END,
                values=(tid, cli, tel, sal, f"${float(tot):,.2f}", f"${float(abo):,.2f}", f"${saldo:,.2f}", est),
            )

        self.lbl_resumen_cobros.config(text=f"Saldo por cobrar mostrado: ${total_pendiente:,.2f}")

    def _on_doble_clic_entregados(self, event):
        region = self.tree_ent.identify("region", event.x, event.y)
        if region != "cell":
            return
        fila = self.tree_ent.identify_row(event.y)
        if not fila:
            return
        self.tree_ent.selection_set(fila)
        tid = int(self.tree_ent.item(fila, "values")[0])
        self._abrir_ventana_abonos(tid)

    def _abrir_historial_abonos_seleccionado(self):
        sel = self.tree_ent.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo en la lista.")
            return
        tid = int(self.tree_ent.item(sel[0], "values")[0])
        self._abrir_ventana_abonos(tid)

    def _abrir_ventana_abonos(self, trabajo_id):
        win = tk.Toplevel(self)
        win.title(f"Historial y Edición de Abonos - Folio #{trabajo_id}")
        win.geometry("680x430")
        win.transient(self)

        lbl_enc = ttk.Label(win, text="", font=("TkDefaultFont", 10, "bold"))
        lbl_enc.pack(anchor="w", padx=12, pady=(10, 2))
        lbl_res = ttk.Label(win, text="")
        lbl_res.pack(anchor="w", padx=12, pady=(0, 8))

        cols = ("id_abono", "fecha_hora", "monto", "nota")
        tree_ab = ttk.Treeview(win, columns=cols, show="headings", height=11)
        tree_ab.heading("id_abono", text="#")
        tree_ab.heading("fecha_hora", text="Fecha y hora del abono")
        tree_ab.heading("monto", text="Monto abonado")
        tree_ab.heading("nota", text="Nota")
        tree_ab.column("id_abono", width=45, anchor="center")
        tree_ab.column("fecha_hora", width=175)
        tree_ab.column("monto", width=115, anchor="e")
        tree_ab.column("nota", width=310)
        tree_ab.pack(fill="both", expand=True, padx=12)

        abonos_cache = {}

        def cargar_datos():
            abonos_cache.clear()
            for it in tree_ab.get_children():
                tree_ab.delete(it)

            conn = self._connect()
            cur = conn.cursor()
            cur.execute("""
                SELECT cliente, costo_total, abonado, estado_pago
                FROM trabajos WHERE id = ?
            """, (trabajo_id,))
            trab = cur.fetchone()
            cur.execute("""
                SELECT id, fecha_abono, monto, nota
                FROM abonos_trabajos
                WHERE trabajo_id = ?
                ORDER BY id DESC
            """, (trabajo_id,))
            filas = cur.fetchall()
            conn.close()

            if not trab:
                win.destroy()
                return

            cli, tot, abo, est = trab
            saldo = max(0.0, float(tot) - float(abo))
            lbl_enc.config(text=f"Cliente: {cli}   |   Folio: #{trabajo_id}")
            lbl_res.config(
                text=f"Total: ${float(tot):,.2f}   |   Abonado: ${float(abo):,.2f}   |   Saldo: ${saldo:,.2f}   |   Estado: {est}"
            )

            for aid, f_ab, mnt, nt in filas:
                abonos_cache[aid] = (f_ab, float(mnt), nt or "")
                tree_ab.insert("", tk.END, values=(aid, f_ab, f"${float(mnt):,.2f}", nt or ""))

        def editar_abono_sel():
            sel = tree_ab.selection()
            if not sel:
                messagebox.showwarning("Selecciona un abono", "Elige un abono de la lista para editar.")
                return
            aid = int(tree_ab.item(sel[0], "values")[0])
            f_ab, mnt_act, nt_act = abonos_cache[aid]

            conn = self._connect()
            cur = conn.cursor()
            cur.execute("SELECT costo_total FROM trabajos WHERE id = ?", (trabajo_id,))
            tot_trab = float(cur.fetchone()[0] or 0.0)
            cur.execute("SELECT COALESCE(SUM(monto), 0.0) FROM abonos_trabajos WHERE trabajo_id = ? AND id != ?", (trabajo_id, aid))
            otros_abonos = float(cur.fetchone()[0] or 0.0)
            conn.close()

            max_permitido = max(0.0, tot_trab - otros_abonos)

            modal = tk.Toplevel(win)
            modal.title(f"Editar Abono #{aid}")
            modal.geometry("360x235")
            modal.transient(win)
            modal.grab_set()

            ttk.Label(modal, text=f"Registrado el: {f_ab}").pack(pady=(10, 4))
            ttk.Label(modal, text=f"Máximo permitido para este abono: ${max_permitido:,.2f}").pack(pady=(0, 6))

            ttk.Label(modal, text="Monto correcto ($):").pack()
            ent_m = ttk.Entry(modal, width=18)
            ent_m.insert(0, f"{mnt_act:.2f}")
            ent_m.pack(pady=3)
            ent_m.focus()

            ttk.Label(modal, text="Nota:").pack()
            ent_n = ttk.Entry(modal, width=28)
            ent_n.insert(0, nt_act)
            ent_n.pack(pady=3)

            def guardar_edicion():
                try:
                    nuevo_m = float(ent_m.get().strip().replace(",", ""))
                    if nuevo_m <= 0 or nuevo_m > max_permitido + 0.001:
                        raise ValueError
                except ValueError:
                    messagebox.showwarning("Monto inválido", f"Ingresa un monto mayor a 0 y hasta ${max_permitido:,.2f}.")
                    return

                conn_e = self._connect()
                cur_e = conn_e.cursor()
                cur_e.execute("""
                    UPDATE abonos_trabajos
                    SET monto = ?, nota = ?
                    WHERE id = ?
                """, (nuevo_m, ent_n.get().strip(), aid))
                self._recalcular_totales_trabajo(trabajo_id, conn=conn_e)
                conn_e.commit()
                conn_e.close()

                modal.destroy()
                cargar_datos()
                self.refrescar_todo()
                messagebox.showinfo("Abono actualizado", "El abono y el saldo del trabajo se actualizaron.")

            crear_boton(modal, "Guardar Cambio", guardar_edicion, color="verde").pack(pady=10)

        def eliminar_abono_sel():
            sel = tree_ab.selection()
            if not sel:
                messagebox.showwarning("Selecciona un abono", "Elige un abono de la lista para eliminar.")
                return
            aid = int(tree_ab.item(sel[0], "values")[0])
            if not messagebox.askyesno("Eliminar abono", "¿Seguro que deseas eliminar este abono?"):
                return

            conn_d = self._connect()
            cur_d = conn_d.cursor()
            cur_d.execute("DELETE FROM abonos_trabajos WHERE id = ?", (aid,))
            self._recalcular_totales_trabajo(trabajo_id, conn=conn_d)
            conn_d.commit()
            conn_d.close()

            cargar_datos()
            self.refrescar_todo()

        pie = ttk.Frame(win, padding=10)
        pie.pack(fill="x")
        crear_boton(pie, "Editar abono", editar_abono_sel, color="azul").pack(side="left")
        crear_boton(pie, "Eliminar abono", eliminar_abono_sel, color="rojo").pack(side="left", padx=(8, 0))
        crear_boton(pie, "Cerrar", win.destroy, color="neutro").pack(side="right")

        cargar_datos()

    def _registrar_abono(self):
        sel = self.tree_ent.selection()
        if not sel:
            messagebox.showwarning("Selecciona un registro", "Elige un trabajo en la lista.")
            return

        vals = self.tree_ent.item(sel[0], "values")
        tid = int(vals[0])
        total = float(vals[4].replace("$", "").replace(",", ""))
        abonado_actual = float(vals[5].replace("$", "").replace(",", ""))
        saldo = max(0.0, total - abonado_actual)

        if saldo <= 0:
            messagebox.showinfo("Pagado", "Este trabajo ya está liquidado.")
            return

        modal = tk.Toplevel(self)
        modal.title("Registrar Abono")
        modal.geometry("350x215")
        modal.transient(self)
        modal.grab_set()

        ttk.Label(modal, text=f"Saldo pendiente: ${saldo:,.2f}", font=("TkDefaultFont", 10, "bold")).pack(pady=(12, 8))
        ttk.Label(modal, text="Monto del abono ($):").pack()
        ent_monto = ttk.Entry(modal, width=18)
        ent_monto.pack(pady=4)
        ent_monto.focus()

        ttk.Label(modal, text="Nota (opcional):").pack()
        ent_nota = ttk.Entry(modal, width=28)
        ent_nota.pack(pady=4)

        def guardar_abono():
            try:
                monto = float(ent_monto.get().strip().replace(",", ""))
                if monto <= 0 or monto > saldo + 0.001:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Monto inválido", f"Ingresa un abono mayor a 0 y hasta ${saldo:,.2f}.")
                return

            fecha_hora_abono = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            conn = self._connect()
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO abonos_trabajos (trabajo_id, monto, fecha_abono, nota)
                VALUES (?, ?, ?, ?)
            """, (tid, monto, fecha_hora_abono, ent_nota.get().strip()))
            self._recalcular_totales_trabajo(tid, conn=conn)
            conn.commit()
            conn.close()

            modal.destroy()
            self.refrescar_todo()
            messagebox.showinfo(
                "Abono guardado",
                f"Abono de ${monto:,.2f} registrado el {fecha_hora_abono}."
            )

        crear_boton(modal, "Guardar Abono", guardar_abono, color="verde").pack(pady=10)

    # -------------------- PESTAÑA 4: TODOS LOS TRABAJOS --------------------
    def _armar_tab_todos(self):
        barra = ttk.Frame(self.tab_todos, padding=10)
        barra.pack(fill="x")

        ttk.Label(barra, text="Buscar en todo el historial:").pack(side="left")
        self.var_buscar_todos = tk.StringVar()
        self.var_buscar_todos.trace_add("write", lambda *_: self._cargar_todos_trabajos())
        ttk.Entry(barra, textvariable=self.var_buscar_todos, width=36).pack(side="left", padx=(6, 12))

        ttk.Label(barra, text="Doble clic para ver información, fabricaciones y notas.").pack(side="left")

        cols = (
            "id", "cliente", "domicilio", "telefono",
            "estado_taller", "total", "abonado", "saldo", "estado_pago"
        )
        self.tree_todos = ttk.Treeview(self.tab_todos, columns=cols, show="headings", height=18)
        enc = {
            "id": ("Folio", 55),
            "cliente": ("Cliente", 210),
            "domicilio": ("Domicilio", 210),
            "telefono": ("Teléfono", 115),
            "estado_taller": ("Estado", 95),
            "total": ("Total", 98),
            "abonado": ("Abonado", 98),
            "saldo": ("Saldo", 98),
            "estado_pago": ("Pago", 90),
        }
        for col, (txt, w) in enc.items():
            self.tree_todos.heading(col, text=txt)
            self.tree_todos.column(
                col,
                width=w,
                anchor="e" if col in ("total", "abonado", "saldo") else "w",
            )
        self.tree_todos.pack(fill="both", expand=True, padx=10)
        self.tree_todos.bind("<Double-1>", self._on_doble_clic_todos)

        pie = ttk.Frame(self.tab_todos, padding=10)
        pie.pack(fill="x")

        self.lbl_total_registros = ttk.Label(pie, text="Total de registros: 0", font=("TkDefaultFont", 10, "bold"))
        self.lbl_total_registros.pack(side="left")

        crear_boton(pie, "Eliminar trabajo", self._eliminar_todos_seleccionado, color="rojo").pack(
            side="right", padx=(8, 0)
        )
        crear_boton(pie, "Editar fabricaciones", self._editar_fabricaciones_todos, color="azul").pack(
            side="right", padx=(8, 0)
        )
        crear_boton(pie, "Generar Word", self._exportar_word_todos, color="word").pack(
            side="right", padx=(8, 0)
        )
        crear_boton(pie, "Ver Información Completa", self._ver_ficha_seleccionada, color="neutro").pack(side="right")

    def _exportar_word_todos(self):
        sel = self.tree_todos.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para generar su presupuesto en Word.")
            return
        tid = int(self.tree_todos.item(sel[0], "values")[0])
        self._exportar_word_trabajo(tid)

    def _editar_fabricaciones_todos(self):
        sel = self.tree_todos.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para editar sus fabricaciones.")
            return
        tid = int(self.tree_todos.item(sel[0], "values")[0])
        self._abrir_modal_editar_fabricaciones(tid)

    def _eliminar_todos_seleccionado(self):
        sel = self.tree_todos.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo para eliminar.")
            return
        tid = int(self.tree_todos.item(sel[0], "values")[0])
        self._eliminar_trabajo_por_id(tid)

    def _cargar_todos_trabajos(self):
        for item in self.tree_todos.get_children():
            self.tree_todos.delete(item)

        busq = self.var_buscar_todos.get().strip()
        query = """
            SELECT id, cliente, domicilio, telefono,
                   estado_taller, costo_total, abonado, estado_pago
            FROM trabajos
        """
        params = []
        if busq:
            like = f"%{busq}%"
            query += """
                WHERE cliente LIKE ? OR domicilio LIKE ? OR telefono LIKE ?
                   OR estado_taller LIKE ? OR estado_pago LIKE ? OR fecha_entrada LIKE ?
            """
            params.extend([like] * 6)
        query += " ORDER BY id DESC"

        conn = self._connect()
        cur = conn.cursor()
        cur.execute(query, params)
        filas = cur.fetchall()
        conn.close()

        for tid, cli, dom, tel, est_t, tot, abo, est_p in filas:
            saldo = max(0.0, float(tot) - float(abo))
            self.tree_todos.insert(
                "",
                tk.END,
                values=(
                    tid, cli, dom, tel, est_t,
                    f"${float(tot):,.2f}", f"${float(abo):,.2f}", f"${saldo:,.2f}", est_p
                ),
            )

        self.lbl_total_registros.config(text=f"Total de registros mostrados: {len(filas)}")

    def _on_doble_clic_todos(self, event):
        region = self.tree_todos.identify("region", event.x, event.y)
        if region != "cell":
            return
        fila = self.tree_todos.identify_row(event.y)
        if not fila:
            return
        self.tree_todos.selection_set(fila)
        tid = int(self.tree_todos.item(fila, "values")[0])
        self._abrir_ficha_completa(tid)

    def _ver_ficha_seleccionada(self):
        sel = self.tree_todos.selection()
        if not sel:
            messagebox.showwarning("Selecciona un trabajo", "Elige un trabajo en la lista.")
            return
        tid = int(self.tree_todos.item(sel[0], "values")[0])
        self._abrir_ficha_completa(tid)

    def _abrir_ficha_completa(self, trabajo_id):
        win = tk.Toplevel(self)
        win.title(f"Información Completa - Folio #{trabajo_id}")
        win.geometry("800x710")
        win.transient(self)

        box_datos = ttk.LabelFrame(win, text="Datos Generales y Estado", padding=10)
        box_datos.pack(fill="x", padx=10, pady=(10, 6))

        box_fab = ttk.LabelFrame(win, text="Fabricaciones Cotizadas", padding=8)
        box_fab.pack(fill="both", expand=True, padx=10, pady=5)

        tree_r = ttk.Treeview(box_fab, columns=("descripcion", "cantidad", "p_unitario", "importe"), show="headings", height=4)
        tree_r.heading("descripcion", text="Descripción")
        tree_r.heading("cantidad", text="Cant.")
        tree_r.heading("p_unitario", text="P. Unitario")
        tree_r.heading("importe", text="Importe")
        tree_r.column("descripcion", width=400)
        tree_r.column("cantidad", width=65, anchor="center")
        tree_r.column("p_unitario", width=110, anchor="e")
        tree_r.column("importe", width=110, anchor="e")
        tree_r.pack(fill="both", expand=True)

        box_ab = ttk.LabelFrame(win, text="Historial de Abonos (Fecha y Hora)", padding=8)
        box_ab.pack(fill="both", expand=True, padx=10, pady=(5, 5))

        tree_a = ttk.Treeview(box_ab, columns=("fecha", "monto", "nota"), show="headings", height=4)
        tree_a.heading("fecha", text="Fecha y hora")
        tree_a.heading("monto", text="Monto")
        tree_a.heading("nota", text="Nota")
        tree_a.column("fecha", width=180)
        tree_a.column("monto", width=120, anchor="e")
        tree_a.column("nota", width=370)
        tree_a.pack(fill="both", expand=True)

        box_notas = ttk.LabelFrame(win, text="Notas del Trabajo (Material, gastos, observaciones)", padding=8)
        box_notas.pack(fill="both", expand=True, padx=10, pady=(5, 8))

        frm_nota_add = ttk.Frame(box_notas)
        frm_nota_add.pack(fill="x", pady=(0, 6))
        ttk.Label(frm_nota_add, text="Nueva nota:").pack(side="left")
        ent_nueva_nota = ttk.Entry(frm_nota_add)
        ent_nueva_nota.pack(side="left", fill="x", expand=True, padx=(6, 8))

        tree_n = ttk.Treeview(box_notas, columns=("id_nota", "fecha", "nota"), show="headings", height=4)
        tree_n.heading("id_nota", text="#")
        tree_n.heading("fecha", text="Fecha y hora")
        tree_n.heading("nota", text="Nota / Detalle de material")
        tree_n.column("id_nota", width=45, anchor="center")
        tree_n.column("fecha", width=165)
        tree_n.column("nota", width=540)
        tree_n.pack(fill="both", expand=True)

        notas_cache = {}

        def agregar_nota():
            texto = ent_nueva_nota.get().strip()
            if not texto:
                messagebox.showwarning("Nota vacía", "Escribe una nota antes de guardar.", parent=win)
                return
            fecha_hora_nota = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn_n = self._connect()
            cur_n = conn_n.cursor()
            cur_n.execute("""
                INSERT INTO notas_trabajos (trabajo_id, nota, fecha_nota)
                VALUES (?, ?, ?)
            """, (trabajo_id, texto, fecha_hora_nota))
            conn_n.commit()
            conn_n.close()
            ent_nueva_nota.delete(0, tk.END)
            cargar_ficha()

        def editar_nota_sel():
            sel = tree_n.selection()
            if not sel:
                messagebox.showwarning("Selecciona una nota", "Elige una nota para editar.", parent=win)
                return
            nid = int(tree_n.item(sel[0], "values")[0])
            f_n, txt_n = notas_cache[nid]

            modal_n = tk.Toplevel(win)
            modal_n.title(f"Editar Nota #{nid}")
            modal_n.geometry("460x170")
            modal_n.transient(win)
            modal_n.grab_set()

            ttk.Label(modal_n, text=f"Registrada el: {f_n}").pack(anchor="w", padx=12, pady=(10, 4))
            ent_edit = ttk.Entry(modal_n)
            ent_edit.insert(0, txt_n)
            ent_edit.pack(fill="x", padx=12, pady=6)
            ent_edit.focus()

            def guardar_edicion_nota():
                nuevo_txt = ent_edit.get().strip()
                if not nuevo_txt:
                    messagebox.showwarning("Nota vacía", "La nota no puede quedar vacía.", parent=modal_n)
                    return
                conn_e = self._connect()
                cur_e = conn_e.cursor()
                cur_e.execute("UPDATE notas_trabajos SET nota = ? WHERE id = ?", (nuevo_txt, nid))
                conn_e.commit()
                conn_e.close()
                modal_n.destroy()
                cargar_ficha()

            crear_boton(modal_n, "Guardar Nota", guardar_edicion_nota, color="verde").pack(pady=8)

        def eliminar_nota_sel():
            sel = tree_n.selection()
            if not sel:
                messagebox.showwarning("Selecciona una nota", "Elige una nota para eliminar.", parent=win)
                return
            nid = int(tree_n.item(sel[0], "values")[0])
            if not messagebox.askyesno("Eliminar nota", "¿Seguro que deseas eliminar esta nota?", parent=win):
                return
            conn_d = self._connect()
            cur_d = conn_d.cursor()
            cur_d.execute("DELETE FROM notas_trabajos WHERE id = ?", (nid,))
            conn_d.commit()
            conn_d.close()
            cargar_ficha()

        crear_boton(frm_nota_add, "+ Guardar nota", agregar_nota, color="verde").pack(side="left")
        ent_nueva_nota.bind("<Return>", lambda _e: agregar_nota())

        frm_nota_acc = ttk.Frame(box_notas)
        frm_nota_acc.pack(fill="x", pady=(6, 0))
        crear_boton(frm_nota_acc, "Editar nota", editar_nota_sel, color="azul").pack(side="left")
        crear_boton(frm_nota_acc, "Eliminar nota", eliminar_nota_sel, color="rojo").pack(side="left", padx=(8, 0))
        tree_n.bind("<Double-1>", lambda _e: editar_nota_sel())

        def cargar_ficha():
            notas_cache.clear()
            for child in box_datos.winfo_children():
                child.destroy()
            for it in tree_r.get_children():
                tree_r.delete(it)
            for it in tree_a.get_children():
                tree_a.delete(it)
            for it in tree_n.get_children():
                tree_n.delete(it)

            conn = self._connect()
            cur = conn.cursor()
            cur.execute("""
                SELECT id, cliente, domicilio, telefono,
                       fecha_entrada, fecha_salida, estado_taller, costo_total, abonado, estado_pago
                FROM trabajos WHERE id = ?
            """, (trabajo_id,))
            v = cur.fetchone()
            cur.execute("""
                SELECT descripcion, cantidad, precio_unitario, importe
                FROM fabricaciones_trabajo WHERE trabajo_id = ? ORDER BY id ASC
            """, (trabajo_id,))
            fabs = cur.fetchall()
            cur.execute("""
                SELECT fecha_abono, monto, nota FROM abonos_trabajos WHERE trabajo_id = ? ORDER BY id DESC
            """, (trabajo_id,))
            abonos = cur.fetchall()
            cur.execute("""
                SELECT id, fecha_nota, nota FROM notas_trabajos WHERE trabajo_id = ? ORDER BY id DESC
            """, (trabajo_id,))
            notas = cur.fetchall()
            conn.close()

            if not v:
                win.destroy()
                return

            tid, cli, dom, tel, f_ent, f_sal, est_t, tot, abo, est_p = v
            saldo = max(0.0, float(tot) - float(abo))

            info_lineas = [
                f"Folio: #{tid}   |   Cliente: {cli}",
                f"Domicilio: {dom or 'S/D'}   |   Teléfono: {tel or 'N/A'}",
                f"Fecha registro: {f_ent}   |   Fecha entrega: {f_sal or 'Aún en proceso'}",
                f"Estado del trabajo: {est_t}   |   Estado de pago: {est_p}",
                f"Presupuesto total: ${float(tot):,.2f}   |   Abonado: ${float(abo):,.2f}   |   Saldo pendiente: ${saldo:,.2f}",
            ]
            for linea in info_lineas:
                ttk.Label(box_datos, text=linea).pack(anchor="w", pady=1)

            for desc, cant, pu, imp in fabs:
                cant_str = str(int(cant)) if float(cant).is_integer() else f"{float(cant):g}"
                tree_r.insert("", tk.END, values=(desc, cant_str, f"${float(pu):,.2f}", f"${float(imp):,.2f}"))
            for f_ab, monto, nota in abonos:
                tree_a.insert("", tk.END, values=(f_ab, f"${float(monto):,.2f}", nota or ""))
            for nid, f_n, txt_n in notas:
                notas_cache[nid] = (f_n, txt_n)
                tree_n.insert("", tk.END, values=(nid, f_n, txt_n))

        pie = ttk.Frame(win, padding=(10, 0, 10, 10))
        pie.pack(fill="x")
        crear_boton(
            pie, "Editar fabricaciones",
            lambda: self._abrir_modal_editar_fabricaciones(trabajo_id, on_guardar=cargar_ficha),
            color="azul"
        ).pack(side="left")
        crear_boton(
            pie, "Generar Word",
            lambda: self._exportar_word_trabajo(trabajo_id),
            color="word"
        ).pack(side="left", padx=(8, 0))
        crear_boton(pie, "Cerrar", win.destroy, color="neutro").pack(side="right")

        cargar_ficha()

    def refrescar_todo(self):
        self._cargar_trabajos_proceso()
        self._cargar_entregados()
        self._cargar_todos_trabajos()


if __name__ == "__main__":
    app = AppHerreriaNuno()
    app.mainloop()
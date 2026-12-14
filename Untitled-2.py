"""Inventario del colmado. Requiere:  pip install openpyxl
Los inventarios se guardan en la carpeta "inventarios", junto a este archivo."""
import os, re, shutil, tkinter as tk
from copy import copy
from datetime import datetime
from pathlib import Path
from tkinter import ttk, messagebox, simpledialog, filedialog
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE = Path(__file__).resolve().parent
CARPETA = BASE / "inventarios"
ANTERIOR = BASE / "inventario_colmado_automatico.xlsx"
DINERO = '"RD$" #,##0.00'
PRIMERA = 6  # primera fila de artículos (los títulos están en la 5)
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
ROJO = PatternFill("solid", fgColor="F8CBAD")
SIN_COLOR = PatternFill()


def numero(texto):
    t = str(texto).replace("RD$", "").strip()
    if re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", t):
        t = t.replace(",", "")
    n = float(t)  # "7,5" da error: los decimales van con punto
    if not 0 <= n < 1e9:
        raise ValueError
    return n


def limpiar_nombre(nombre):
    return re.sub(r'[\\/:*?"<>|]', "", nombre or "").strip(" .")


def crear(archivo):
    """Crea un inventario vacío."""
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Inventario"
    hoja["A1"] = archivo.stem
    hoja["A1"].font = Font(size=16, bold=True)
    hoja["A3"] = "TOTAL DEL INVENTARIO"
    hoja["A3"].font = hoja["D3"].font = Font(size=13, bold=True)
    hoja["D3"] = "=SUM(D6:D26)"
    hoja["D3"].number_format = DINERO
    for col, titulo in enumerate(("Cantidad", "Artículo", "Costo", "Total", "Nota"), 1):
        hoja.cell(5, col, titulo).font = Font(bold=True)
    for fila in range(PRIMERA, 27):
        for col in (1, 2, 3):
            hoja.cell(fila, col).fill = AMARILLO
        hoja.cell(fila, 3).number_format = hoja.cell(fila, 4).number_format = DINERO
        hoja.cell(fila, 4, f'=IF(OR(A{fila}="",C{fila}=""),"",A{fila}*C{fila})')
    for letra, ancho in zip("ABCDE", (12, 44, 15, 18, 40)):
        hoja.column_dimensions[letra].width = ancho
    tabla = Table(displayName="Inventario", ref="A5:E26")
    tabla.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    hoja.add_table(tabla)
    hoja.freeze_panes = "A6"
    libro.save(archivo)


def exportar(items, titulo, destino):
    """Excel limpio para imprimir y entregar al colmadero."""
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Para imprimir"
    hoja.append([titulo])
    hoja.append([f"Fecha: {datetime.now():%d/%m/%Y}"])
    hoja.append([])
    hoja.append(["Cantidad", "Artículo", "Costo", "Total"])
    linea = Side(style="thin", color="999999")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    for f, it in enumerate(items, 5):
        hoja.append([it["cant"], it["nombre"], it["costo"], f"=A{f}*C{f}"])
    fin = 4 + len(items)
    hoja.append([None, "TOTAL GENERAL", None, f"=SUM(D5:D{fin})"])
    for fila in hoja.iter_rows(min_row=4, max_row=fin + 1, max_col=4):
        for celda in fila:
            celda.border = borde
            celda.font = Font(bold=celda.row in (4, fin + 1))
        fila[1].alignment = Alignment(wrap_text=True, vertical="top")
        fila[2].number_format = fila[3].number_format = DINERO
    hoja["A1"].font = Font(size=16, bold=True)
    hoja.cell(fin + 5, 1, "Entregado por: ______________________")
    hoja.cell(fin + 7, 1, "Recibido por: _______________________")
    for letra, ancho in zip("ABCD", (10, 46, 16, 18)):
        hoja.column_dimensions[letra].width = ancho
    hoja.print_title_rows = "4:4"
    hoja.page_setup.paperSize = hoja.PAPERSIZE_LETTER
    hoja.page_setup.fitToHeight = 0
    hoja.sheet_properties.pageSetUpPr.fitToPage = True
    hoja.oddFooter.center.text = "Página &P de &N"
    libro.save(destino)


def cargar():
    hoja = openpyxl.load_workbook(ARCHIVO)["Inventario"]
    items = []
    for f in hoja.iter_rows(min_row=PRIMERA, max_col=5, values_only=True):
        cant, nombre, costo, _, nota = f
        if nombre:
            items.append({"cant": float(cant or 0), "nombre": str(nombre),
                          "costo": float(costo or 0), "nota": nota or ""})
    return items


def guardar(items, movimiento=None):
    libro = openpyxl.load_workbook(ARCHIVO)
    hoja = libro["Inventario"]
    tabla = hoja.tables["Inventario"]
    ultima = max(int(tabla.ref.split("E")[-1]), PRIMERA + len(items) + 20)
    for i, fila in enumerate(range(PRIMERA, ultima + 1)):
        it = items[i] if i < len(items) else None
        valores = [it["cant"], it["nombre"], it["costo"]] if it else [None] * 3
        valores.append(f'=IF(OR(A{fila}="",C{fila}=""),"",A{fila}*C{fila})')
        valores.append((it["nota"] or None) if it else None)
        for col, valor in enumerate(valores, 1):
            celda = hoja.cell(fila, col)
            if not celda.has_style or fila > PRIMERA:
                celda._style = copy(hoja.cell(PRIMERA, col)._style)
            celda.value = valor
            base = AMARILLO if col < 4 else SIN_COLOR
            celda.fill = ROJO if it and it["nota"] and col in (3, 5) else base
    tabla.ref = f"A5:E{ultima}"
    if tabla.autoFilter:
        tabla.autoFilter.ref = tabla.ref
    hoja["D3"] = f"=SUM(D{PRIMERA}:D{ultima})"
    if movimiento:
        if "Movimientos" not in libro.sheetnames:
            h = libro.create_sheet("Movimientos")
            h.append(["Fecha", "Tipo", "Artículo", "Cantidad", "Costo"])
            h.column_dimensions["A"].width = 20
            h.column_dimensions["C"].width = 44
        libro["Movimientos"].append([datetime.now().strftime("%d/%m/%Y %H:%M"), *movimiento])
    respaldos = BASE / "respaldos"
    respaldos.mkdir(exist_ok=True)
    shutil.copy(ARCHIVO, respaldos / ARCHIVO.name)
    libro.save(ARCHIVO)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Inventario del colmado")
        self.geometry("850x640")
        self.items = []

        barra_inv = ttk.Frame(self, padding=8)
        barra_inv.pack(fill="x")
        ttk.Label(barra_inv, text="Inventario:").pack(side="left")
        self.lista = ttk.Combobox(barra_inv, state="readonly", width=35)
        self.lista.pack(side="left", padx=5)
        self.lista.bind("<<ComboboxSelected>>", lambda _: self.abrir(self.lista.get()))
        ttk.Button(barra_inv, text="Nuevo inventario", command=self.nuevo).pack(side="left", padx=3)
        ttk.Button(barra_inv, text="Crear Excel para imprimir",
                   command=self.imprimir).pack(side="left", padx=3)

        arriba = ttk.Frame(self, padding=8)
        arriba.pack(fill="x")
        ttk.Label(arriba, text="Buscar:").pack(side="left")
        self.buscar = tk.StringVar()
        self.buscar.trace_add("write", lambda *_: self.mostrar())
        ttk.Entry(arriba, textvariable=self.buscar, width=30).pack(side="left", padx=5)
        self.total = ttk.Label(arriba, font=("Arial", 14, "bold"))
        self.total.pack(side="right")

        medio = ttk.Frame(self, padding=(8, 0))
        medio.pack(fill="both", expand=True)
        cols = ("Cantidad", "Artículo", "Costo", "Total")
        self.tabla = ttk.Treeview(medio, columns=cols, show="headings", selectmode="browse")
        for c, ancho in zip(cols, (80, 420, 120, 130)):
            self.tabla.heading(c, text=c)
            self.tabla.column(c, width=ancho, anchor="w" if c == "Artículo" else "e")
        barra = ttk.Scrollbar(medio, command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=barra.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")
        self.tabla.tag_configure("revisar", background="#F8CBAD")
        self.tabla.bind("<<TreeviewSelect>>", self.elegir)

        forma = ttk.Frame(self, padding=8)
        forma.pack(fill="x")
        self.campos = {}
        for i, (k, etiqueta, ancho) in enumerate(
                (("cant", "Cantidad", 10), ("nombre", "Artículo", 45), ("costo", "Costo RD$", 12))):
            ttk.Label(forma, text=etiqueta).grid(row=0, column=i, sticky="w")
            self.campos[k] = ttk.Entry(forma, width=ancho)
            self.campos[k].grid(row=1, column=i, padx=(0, 8))
        self.nota = ttk.Label(forma, foreground="#B00020")
        self.nota.grid(row=2, column=0, columnspan=3, sticky="w")

        botones = ttk.Frame(self, padding=8)
        botones.pack(fill="x")
        for texto, accion in (("Agregar nuevo", self.agregar), ("Guardar cambios", self.editar),
                              ("Eliminar", self.eliminar), ("Limpiar", self.limpiar),
                              ("Vender", lambda: self.mover("Venta", -1)),
                              ("Entrada de mercancía", lambda: self.mover("Entrada", 1))):
            ttk.Button(botones, text=texto, command=accion).pack(side="left", padx=3)
        self.abrir(self.nombres()[0])

    def nombres(self):
        return sorted(p.stem for p in CARPETA.glob("*.xlsx") if not p.name.startswith("~$"))

    def abrir(self, nombre):
        global ARCHIVO
        ARCHIVO = CARPETA / f"{nombre}.xlsx"
        self.items = cargar()
        self.lista.config(values=self.nombres())
        self.lista.set(nombre)
        self.buscar.set("")
        self.limpiar()
        self.mostrar()

    def nuevo(self):
        nombre = limpiar_nombre(simpledialog.askstring(
            "Nuevo inventario", "Nombre (ej.: Colmado La Fe diciembre):", parent=self))
        if not nombre:
            return
        if nombre.lower() in (n.lower() for n in self.nombres()):
            messagebox.showwarning("Ya existe", "Ya hay un inventario con ese nombre.")
            return
        crear(CARPETA / f"{nombre}.xlsx")
        self.abrir(nombre)

    def imprimir(self):
        if not self.items:
            messagebox.showinfo("Vacío", "Primero agregue artículos a este inventario.")
            return
        titulo = self.lista.get()
        destino = filedialog.asksaveasfilename(
            parent=self, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"{titulo} {datetime.now():%d-%m-%Y}.xlsx")
        if not destino:
            return
        if CARPETA in Path(destino).resolve().parents:
            messagebox.showwarning("Otra carpeta", "Guárdelo fuera de la carpeta inventarios.")
            return
        try:
            exportar(self.items, titulo, destino)
        except PermissionError:
            messagebox.showerror("No se guardó", "Cierre ese archivo en Excel e intente de nuevo.")
            return
        if hasattr(os, "startfile"):  # Windows: abre el Excel
            os.startfile(destino)
        else:
            messagebox.showinfo("Listo", f"Excel creado:\n{destino}")

    def mostrar(self):
        self.tabla.delete(*self.tabla.get_children())
        q = self.buscar.get().lower()
        for i, it in enumerate(self.items):
            if q in it["nombre"].lower():
                self.tabla.insert("", "end", iid=str(i), tags=("revisar",) if it["nota"] else (),
                                  values=(f'{it["cant"]:g}', it["nombre"], f'{it["costo"]:,.2f}',
                                          f'{it["cant"] * it["costo"]:,.2f}'))
        suma = sum(x["cant"] * x["costo"] for x in self.items)
        self.total.config(text=f"TOTAL: RD$ {suma:,.2f}")

    def seleccionado(self):
        s = self.tabla.selection()
        if not s:
            messagebox.showinfo("Aviso", "Primero seleccione un artículo de la lista.")
        return int(s[0]) if s else None

    def elegir(self, _=None):
        s = self.tabla.selection()
        if s:
            it = self.items[int(s[0])]
            for k, campo in self.campos.items():
                campo.delete(0, "end")
                campo.insert(0, it[k] if k == "nombre" else f"{it[k]:.10g}")
            self.nota.config(text=it["nota"])

    def limpiar(self):
        for campo in self.campos.values():
            campo.delete(0, "end")
        self.nota.config(text="")
        self.tabla.selection_set(())

    def leer(self):
        nombre = self.campos["nombre"].get().strip()
        try:
            if not nombre or nombre.startswith("="):
                raise ValueError
            return {"cant": numero(self.campos["cant"].get()), "nombre": nombre,
                    "costo": numero(self.campos["costo"].get()), "nota": ""}
        except ValueError:
            messagebox.showerror("Revise", "Escriba el artículo, la cantidad y el costo.\n"
                                           "Use punto para los decimales: 7.50")

    def aplicar(self, nuevos, movimiento=None):
        try:
            guardar(nuevos, movimiento)
        except PermissionError:
            messagebox.showerror("No se guardó", "Cierre el archivo en Excel e intente de nuevo.")
            return
        self.items = nuevos
        self.limpiar()
        self.mostrar()

    def agregar(self):
        it = self.leer()
        if not it:
            return
        if any(x["nombre"].lower() == it["nombre"].lower() for x in self.items):
            messagebox.showwarning("Ya existe", "Ese artículo ya está en la lista.")
            return
        self.aplicar(self.items + [it])

    def editar(self):
        i = self.seleccionado()
        it = self.leer() if i is not None else None
        if it:
            self.aplicar(self.items[:i] + [it] + self.items[i + 1:])

    def eliminar(self):
        i = self.seleccionado()
        if i is not None and messagebox.askyesno("Eliminar", f'¿Eliminar {self.items[i]["nombre"]}?'):
            self.aplicar(self.items[:i] + self.items[i + 1:])

    def mover(self, tipo, signo):
        i = self.seleccionado()
        if i is None:
            return
        it = dict(self.items[i])
        texto = simpledialog.askstring(tipo, f'{it["nombre"]}\n¿Cuántas unidades?', parent=self)
        if texto is None:
            return
        try:
            n = numero(texto)
            if n == 0 or it["cant"] + signo * n < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Revise", f'Cantidad no válida. Hay {it["cant"]:g}.')
            return
        it["cant"] = round(it["cant"] + signo * n, 3)
        self.aplicar(self.items[:i] + [it] + self.items[i + 1:],
                     [tipo, it["nombre"], n, it["costo"]])


if __name__ == "__main__":
    if not CARPETA.exists():
        CARPETA.mkdir()
        if ANTERIOR.exists():  # conserva lo que ya tenía
            shutil.copy(ANTERIOR, CARPETA / "Inventario principal.xlsx")
    if not any(CARPETA.glob("*.xlsx")):
        crear(CARPETA / "Mi inventario.xlsx")
    App().mainloop()
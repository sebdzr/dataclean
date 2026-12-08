"""Interfaz local de DataClean. Ejecutar con Python y Tkinter disponibles."""

import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import desktop_presenter as presenter


class DataCleanApp(ttk.Frame):
    def __init__(self, root):
        super().__init__(root, padding=24)
        self.pack(fill="both", expand=True)
        self.root = root
        self.resultado = None
        self.ruta = ""
        self.ocupado = False
        self.eventos = queue.Queue()
        self.modo = tk.StringVar(value=presenter.MODOS[0])
        self.hoja = tk.StringVar()
        self.archivo = tk.StringVar(value="Seleccione un archivo XLSX local")
        self.estado = tk.StringVar(value="Listo")
        self.resumen = tk.StringVar(value="Seleccione un archivo para comenzar.")
        self.nota = tk.StringVar()
        self.contador = tk.StringVar(value="Visibles 0 · Total 0")
        self.filtros = {categoria: tk.BooleanVar(value=categoria in presenter.FILTROS_INICIALES)
                        for categoria in presenter.CATEGORIAS_FILTRO}
        self._crear_vista()
        self._cambiar_modo()
        self.after(100, self._recibir)

    def _crear_vista(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(5, weight=1)
        ttk.Label(self, text="DataClean", font=("Segoe UI", 22, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(self, text="Revisión local de archivos Excel", font=("Segoe UI", 11)).grid(row=1, column=0, sticky="w", pady=(2, 20))
        controles = ttk.Frame(self)
        controles.grid(row=2, column=0, sticky="ew")
        controles.columnconfigure(1, weight=1)
        ttk.Label(controles, text="Operación").grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.selector_modo = ttk.Combobox(controles, textvariable=self.modo, values=presenter.MODOS, state="readonly", width=24)
        self.selector_modo.grid(row=0, column=1, sticky="w")
        self.selector_modo.bind("<<ComboboxSelected>>", self._cambiar_modo)
        self.elegir = ttk.Button(controles, text="Seleccionar archivo…", command=self._elegir)
        self.elegir.grid(row=1, column=0, sticky="w", pady=12)
        ttk.Label(controles, textvariable=self.archivo, wraplength=680).grid(row=1, column=1, sticky="w", padx=(0, 12))
        ttk.Label(controles, text="Hoja").grid(row=2, column=0, sticky="w")
        self.selector_hoja = ttk.Combobox(controles, textvariable=self.hoja, state="readonly", width=42)
        self.selector_hoja.grid(row=2, column=1, sticky="w")
        self.selector_hoja.bind("<<ComboboxSelected>>", self._cambiar_hoja)
        acciones = ttk.Frame(self)
        acciones.grid(row=3, column=0, sticky="ew", pady=(18, 10))
        self.procesar_boton = ttk.Button(acciones, text="Procesar", command=self._procesar)
        self.procesar_boton.pack(side="left")
        self.exportar_boton = ttk.Button(acciones, text="Exportar resultado completo…", command=self._exportar, state="disabled")
        self.exportar_boton.pack(side="left", padx=12)
        self.progreso = ttk.Progressbar(acciones, mode="indeterminate", length=160)
        ttk.Label(self, textvariable=self.resumen, font=("Segoe UI", 10, "bold"), wraplength=960).grid(row=4, column=0, sticky="w", pady=(0, 12))
        tabla = ttk.Frame(self)
        tabla.grid(row=5, column=0, sticky="nsew")
        tabla.rowconfigure(1, weight=1)
        tabla.columnconfigure(0, weight=1)
        self.panel_filtros = ttk.Frame(tabla)
        self.panel_filtros.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.controles_filtros = []
        for indice, categoria in enumerate(presenter.CATEGORIAS_FILTRO):
            control = ttk.Checkbutton(self.panel_filtros, text=categoria,
                                      variable=self.filtros[categoria], command=self._aplicar_filtros)
            control.grid(row=indice // 3, column=indice % 3, sticky="w", padx=(0, 16), pady=2)
            self.controles_filtros.append(control)
        todos = ttk.Button(self.panel_filtros, text="Mostrar todas", command=self._mostrar_todo)
        todos.grid(row=1, column=2, sticky="w")
        iniciales = ttk.Button(self.panel_filtros, text="Vista inicial", command=self._filtros_iniciales)
        iniciales.grid(row=2, column=2, sticky="w")
        self.controles_filtros.extend((todos, iniciales))
        ttk.Label(self.panel_filtros, textvariable=self.contador).grid(row=2, column=0, columnspan=2, sticky="w", pady=4)
        ttk.Label(self.panel_filtros, text="Los filtros afectan solo a la vista. Exportar conserva todas las categorías y ubicaciones.").grid(row=3, column=0, columnspan=3, sticky="w", pady=(0, 4))
        self.tabla = ttk.Treeview(tabla, columns=("hoja", "ubicacion", "nivel", "categoria", "descripcion"), show="headings")
        for clave, titulo, ancho in (("hoja", "Hoja", 130), ("ubicacion", "Coordenada o rango", 165),
                                     ("nivel", "Nivel", 160),
                                     ("categoria", "Categoría", 210), ("descripcion", "Descripción", 450)):
            self.tabla.heading(clave, text=titulo)
            self.tabla.column(clave, width=ancho, minwidth=80)
        self.tabla.grid(row=1, column=0, sticky="nsew")
        vertical = ttk.Scrollbar(tabla, orient="vertical", command=self.tabla.yview)
        vertical.grid(row=1, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(tabla, orient="horizontal", command=self.tabla.xview)
        horizontal.grid(row=2, column=0, sticky="ew")
        self.tabla.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        ttk.Label(self, textvariable=self.nota, wraplength=960).grid(row=6, column=0, sticky="w", pady=(12, 6))
        ttk.Label(self, textvariable=self.estado).grid(row=7, column=0, sticky="w")

    def _limpiar_resultado(self):
        self.resultado = None
        self.tabla.delete(*self.tabla.get_children())
        self.contador.set("Visibles 0 · Total 0")
        self.resumen.set("Seleccione una hoja y procese el archivo." if self.ruta else "Seleccione un archivo para comenzar.")
        self.exportar_boton.configure(state="disabled")

    def _cambiar_modo(self, event=None):
        self._limpiar_resultado()
        self.hoja.set("")

        if self.modo.get() == "Inspector Excel":
            self.hoja.set("Todas las hojas")
        for categoria, variable in self.filtros.items():
            variable.set(categoria in presenter.FILTROS_INICIALES)
        self._actualizar_controles()

    def _cambiar_hoja(self, event=None):
        self._limpiar_resultado()
        self.estado.set("Listo")
        self._actualizar_controles()

    def _actualizar_controles(self):
        self.selector_modo.configure(state="disabled" if self.ocupado else "readonly")
        self.elegir.configure(state="disabled" if self.ocupado else "normal")
        inventario = self.modo.get() == "Inventarios"
        for control in self.controles_filtros:
            control.configure(state="disabled" if self.ocupado or inventario else "normal")
        self.selector_hoja.configure(state="readonly" if inventario and not self.ocupado else "disabled")
        puede = bool(self.ruta) and (not inventario or bool(self.hoja.get()))
        self.procesar_boton.configure(state="normal" if puede and not self.ocupado else "disabled")
        self.exportar_boton.configure(state="normal" if self.resultado is not None and not self.ocupado else "disabled")

    def _elegir(self):
        ruta = filedialog.askopenfilename(parent=self.root, title="Seleccionar libro local", filetypes=[("Libro Excel", "*.xlsx")])
        if not ruta:
            return
        self.ruta = ruta
        self.archivo.set(ruta)
        self.hoja.set("Todas las hojas" if self.modo.get() == "Inspector Excel" else "")
        self.selector_hoja.configure(values=())
        self._limpiar_resultado()
        self._iniciar("hojas", lambda: presenter.listar_hojas(ruta), "Leyendo hojas…")

    def _iniciar(self, tipo, operacion, estado):
        self.ocupado = True
        self.estado.set(estado)
        self.progreso.pack(side="right")
        self.progreso.start(12)
        self._actualizar_controles()
        def ejecutar():
            try:
                self.eventos.put((tipo, True, operacion()))
            except Exception as error:
                # Frontera de UI: solo se conserva el mensaje fijo y seguro.
                self.eventos.put((tipo, False, presenter.mensaje_error(error)))
        threading.Thread(target=ejecutar, daemon=True).start()

    def _procesar(self):
        modo, ruta, hoja = self.modo.get(), self.ruta, self.hoja.get()
        self._limpiar_resultado()
        self._iniciar("procesar", lambda: presenter.procesar(modo, ruta, hoja), "Procesando localmente…")

    def _exportar(self):
        destino = filedialog.askdirectory(parent=self.root, title="Carpeta de reportes")
        if not destino:
            return
        if self.modo.get() == "Inventarios":
            if not messagebox.askokcancel("Exportar inventario", "Los reportes incluyen movimientos y evidencia original de incidencias. Guárdelos en una carpeta privada.", parent=self.root):
                return
        resultado = self.resultado
        self._iniciar("exportar", lambda: presenter.exportar(resultado, destino), "Exportando reportes…")

    def _mostrar_todo(self):
        for variable in self.filtros.values():
            variable.set(True)
        self._aplicar_filtros()

    def _filtros_iniciales(self):
        for categoria, variable in self.filtros.items():
            variable.set(categoria in presenter.FILTROS_INICIALES)
        self._aplicar_filtros()

    def _aplicar_filtros(self):
        self.tabla.delete(*self.tabla.get_children())
        if self.resultado is None:
            self.contador.set("Visibles 0 · Total 0")
            return
        categorias = [categoria for categoria, variable in self.filtros.items() if variable.get()]
        vista = presenter.filtrar_hallazgos(self.resultado["hallazgos"], categorias)
        for fila in vista["filas"]:
            nivel = presenter.clasificar_hallazgo(fila)["nivel"]
            self.tabla.insert("", "end", values=(fila["hoja"], fila["ubicacion"], nivel,
                                                  fila["categoria"], fila["descripcion"]))
        self.contador.set(f"Visibles {vista['visibles']} · Coinciden con filtros {vista['coincidentes']} · Total {vista['total']}")

    def _recibir(self):
        try:
            tipo, correcto, valor = self.eventos.get_nowait()
        except queue.Empty:
            self.after(100, self._recibir)
            return
        self.ocupado = False
        self.progreso.stop()
        self.progreso.configure(value=0)
        self.progreso.pack_forget()
        if not correcto:
            self.estado.set("Operación interrumpida")
            if tipo == "hojas":
                self.ruta = ""
                self.archivo.set("Seleccione un archivo XLSX local")
                self.hoja.set("")
            messagebox.showerror("DataClean", valor, parent=self.root)
        elif tipo == "hojas":
            self.selector_hoja.configure(values=valor)
            self.estado.set("Seleccione la hoja de entrada." if self.modo.get() == "Inventarios" else "Listo para inspeccionar todas las hojas.")
        elif tipo == "procesar":
            self.resultado = valor
            self.resumen.set(valor["resumen"])
            self._aplicar_filtros()
            self.estado.set("Proceso terminado. Vista máxima de 1.000 hallazgos tras filtrar. La exportación incluye el resultado completo.")
        else:
            self.estado.set("Reportes exportados por solicitud del usuario.")
            messagebox.showinfo("Exportación completa", f"Reportes guardados en:\n{valor}", parent=self.root)
        self._actualizar_controles()
        self.after(100, self._recibir)


def main():
    root = tk.Tk()
    root.title("DataClean · Revisión local")
    root.geometry("1080x720")
    root.minsize(820, 560)
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    style.configure("Treeview", rowheight=28, font=("Segoe UI", 10))
    style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
    DataCleanApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

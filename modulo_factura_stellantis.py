"""Pestaña «Factura Stellantis»: cargar el PDF, ver si cuadra, avisos, tabla de clientes y exportar punteo, cargos y script."""
import os
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk

import cargos_ahk
import efectos
import estilo
import factura_stellantis as fs
from configuracion import cargar_configuracion, guardar_configuracion, registrar_error_detallado

CLAVE_CARPETA = "stellantis_carpeta"
AMARILLO = "#fff2cc"
NARANJA = "#fde2c4"
GRIS = "#e7e5e4"


def euros(valor):
    return f"{valor:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


class ModuloFacturaStellantis:
    def __init__(self, app, configuracion):
        self.app = app
        self.configuracion = configuracion
        self.datos = None
        self.albaranes = []
        self.ruta_pdf = None
        self.clientes = fs.cargar_clientes()
        self.reglas = fs.cargar_reglas()
        self.ultimo_script = None

    # ---------- interfaz ----------

    def construir(self, tab):
        app = self.app
        contenedor = ctk.CTkScrollableFrame(tab, fg_color="transparent")
        contenedor.pack(padx=2, pady=2, fill="both", expand=True)
        card = app.crear_tarjeta_tab(contenedor, "Factura Stellantis",
                                     "Lee el PDF, comprueba que cuadra, asigna cada albarán a su cliente y prepara el punteo, "
                                     "los cargos y el script de AutoHotkey que los graba en Quiter (solo cuando tú lo lanzas).", icono="factura")
        fila = ctk.CTkFrame(card, fg_color="transparent")
        fila.pack(padx=estilo.PAD_X, pady=(0, estilo.PAD_Y), fill="x")
        self.btn_cargar = app.crear_boton_principal(fila, "Cargar factura PDF", self.elegir_pdf, alto=estilo.ALTO_CONTROL)
        self.btn_cargar.pack(side="left")
        self.etiqueta_pdf = app.crear_etiqueta(fila, "…o arrastra aquí el PDF", secundario=True)
        self.etiqueta_pdf.pack(side="left", padx=12)
        app.crear_boton_secundario(fila, "Tabla de clientes", self.abrir_tabla_clientes, width=140).pack(side="right")
        self._activar_arrastre(card)

        destino = ctk.CTkFrame(card, fg_color=app.color_superficie_alt, corner_radius=10)
        destino.pack(padx=estilo.PAD_X, pady=(0, estilo.PAD_Y), fill="x")
        app.crear_etiqueta(destino, "Carpeta de las facturas", negrita=True).pack(side="left", padx=estilo.PAD_FILA, pady=8)
        self.carpeta_entry = app.crear_entrada(destino)
        self.carpeta_entry.insert(0, self.configuracion.get(CLAVE_CARPETA) or str(fs.CARPETA_POR_DEFECTO))
        self.carpeta_entry.pack(side="left", fill="x", expand=True, padx=(0, 8), pady=8)
        app.crear_boton_secundario(destino, "Elegir carpeta", self.elegir_carpeta, width=122).pack(side="right", padx=(0, estilo.PAD_FILA), pady=8)

        self.resumen = ctk.CTkLabel(card, text="Sin factura cargada.", font=estilo.fuente(estilo.TAM_BOTON, True), text_color=app.color_texto_sec,
                                    anchor="w", justify="left")
        self.resumen.pack(padx=estilo.PAD_X, pady=(0, 6), fill="x")
        self.marco_avisos = ctk.CTkFrame(card, fg_color="transparent")
        self.marco_avisos.pack(padx=estilo.PAD_X, pady=(0, 4), fill="x")

        tabla_frame = ctk.CTkFrame(card, fg_color=app.color_campo, corner_radius=estilo.RADIO, border_width=1, border_color=app.color_borde)
        tabla_frame.pack(padx=estilo.PAD_X, pady=(0, estilo.PAD_Y), fill="both", expand=True)
        self._estilo_tabla()
        columnas = (("albaran", "Albarán", 100), ("fecha", "Fecha", 84), ("codigo", "Cliente", 76), ("cuenta", "Cuenta", 64),
                    ("nombre", "Nombre", 210), ("lineas", "Lín.", 40), ("total", "Total", 86), ("dto", "Dto.", 44), ("envio", "Envío", 50),
                    ("aviso", "Aviso", 220))
        self.tabla = ttk.Treeview(tabla_frame, columns=[c for c, _, _ in columnas], show="headings", height=12, style="Stellantis.Treeview")
        for clave, texto, ancho in columnas:
            self.tabla.heading(clave, text=texto)
            self.tabla.column(clave, width=ancho, anchor="e" if clave in ("total", "lineas", "dto") else "w", stretch=clave in ("nombre", "aviso"))
        self.tabla.tag_configure("sin_cuenta", background=AMARILLO, foreground="#3f3a2e")
        self.tabla.tag_configure("aviso", background=NARANJA, foreground="#3f3a2e")
        self.tabla.tag_configure("propio", background=GRIS, foreground="#57534e")
        self.tabla.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        barra = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tabla.yview)
        barra.pack(side="right", fill="y", pady=4)
        self.tabla.configure(yscrollcommand=barra.set)

        acciones = ctk.CTkFrame(card, fg_color="transparent")
        acciones.pack(padx=estilo.PAD_X, pady=(0, 14), fill="x")
        self.btn_exportar = app.crear_boton_principal(acciones, "Exportar punteo, cargos y script", self.exportar, alto=estilo.ALTO_CONTROL)
        self.btn_exportar.configure(state="disabled")
        self.btn_exportar.pack(side="left")
        efectos.poner_pista(app, self.btn_exportar, "Punteo_<nº>.xlsx, cargos_<nº>.json y cargos_<nº>.ahk en la carpeta de la factura")
        app.crear_boton_secundario(acciones, "Abrir carpeta", self.abrir_carpeta, width=110).pack(side="left", padx=8)
        self.btn_lanzar = app.crear_boton_secundario(acciones, "Grabar cargos en Quiter…", self.lanzar_cargos, width=180)
        self.btn_lanzar.configure(state="disabled")
        self.btn_lanzar.pack(side="right")
        efectos.poner_pista(app, self.btn_lanzar, "Lanza el script de AutoHotkey. La primera vez hace un cargo de prueba sin grabar. Esc lo para.")
        app.crear_boton_secundario(acciones, "Calibrar Quiter", self.calibrar, width=120).pack(side="right", padx=8)

    def _estilo_tabla(self):
        app = self.app
        estilo_tabla = ttk.Style()
        estilo_tabla.theme_use("clam")
        estilo_tabla.configure("Stellantis.Treeview", background=app.color_campo, fieldbackground=app.color_campo,
                               foreground=app.color_texto, rowheight=26, borderwidth=0, font=estilo.fuente(estilo.TAM_PEQUENO))
        estilo_tabla.configure("Stellantis.Treeview.Heading", background=app.color_panel_medio, foreground=app.color_texto,
                               font=estilo.fuente(estilo.TAM_PEQUENO, True), relief="flat", borderwidth=0)
        estilo_tabla.map("Stellantis.Treeview", background=[("selected", app.color_principal)], foreground=[("selected", "#ffffff")])

    def _activar_arrastre(self, widget):
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD
            TkinterDnD.require(self.app)
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._soltar)
        except Exception:
            pass

    def _soltar(self, evento):
        rutas = self.app.tk.splitlist(evento.data)
        pdfs = [r for r in rutas if r.lower().endswith(".pdf")]
        if pdfs:
            self.cargar(pdfs[0])

    # ---------- carga ----------

    def carpeta_base(self):
        return self.carpeta_entry.get().strip() or str(fs.CARPETA_POR_DEFECTO)

    def elegir_carpeta(self):
        carpeta = filedialog.askdirectory(initialdir=self.carpeta_base() if os.path.isdir(self.carpeta_base()) else None)
        if carpeta:
            self.carpeta_entry.delete(0, "end")
            self.carpeta_entry.insert(0, carpeta)
            self._guardar_carpeta()

    def _guardar_carpeta(self):
        completa = cargar_configuracion()
        completa[CLAVE_CARPETA] = self.carpeta_base()
        guardar_configuracion(completa)
        self.configuracion[CLAVE_CARPETA] = completa[CLAVE_CARPETA]

    def elegir_pdf(self):
        inicial = Path.home() / "Desktop"
        ruta = filedialog.askopenfilename(title="Factura Stellantis (PDF)", filetypes=[("PDF", "*.pdf")], initialdir=str(inicial))
        if ruta:
            self.cargar(ruta)

    def cargar(self, ruta):
        self.ruta_pdf = ruta
        self.btn_cargar.configure(state="disabled")
        self.etiqueta_pdf.configure(text=f"Leyendo {Path(ruta).name}…")

        def trabajo():
            try:
                datos, error = fs.leer_factura(ruta), None
            except Exception as e:
                datos, error = None, e
                registrar_error_detallado(str(e), traceback.format_exc(), ref="factura_stellantis")
            self.app.after(0, lambda: self._cargada(datos, error))

        threading.Thread(target=trabajo, daemon=True).start()

    def _cargada(self, datos, error):
        self.btn_cargar.configure(state="normal")
        if error:
            self.etiqueta_pdf.configure(text=Path(self.ruta_pdf).name)
            messagebox.showerror("Factura Stellantis", f"No se ha podido leer la factura:\n{error}")
            return
        self.datos = datos
        self.etiqueta_pdf.configure(text=f"{Path(self.ruta_pdf).name} · factura {datos['numero']} del {datos['fecha']}")
        self.ultimo_script = None
        self.btn_lanzar.configure(state="disabled")
        self.recalcular()

    def recalcular(self):
        if not self.datos:
            return
        self.albaranes = fs.preparar_albaranes(self.datos, self.clientes, self.reglas)
        self._pintar()

    def _pintar(self):
        app, datos = self.app, self.datos
        suma, total = fs.suma_factura(datos["lineas"]), datos["total"]
        cuadra = fs.cuadra(datos)
        lista = fs.cargos(self.albaranes)
        n_clientes = len({a["codigo"] for a in self.albaranes})
        texto = (f"{len(datos['lineas'])} líneas · {len(self.albaranes)} albaranes · {n_clientes} clientes · "
                 f"suma {euros(suma)} · factura {euros(total) if total is not None else '¿?'} · ")
        if cuadra:
            self.resumen.configure(text=texto + f"CUADRA · {len(lista)} cargos", text_color=app.color_ok)
        else:
            diferencia = f" (diferencia {euros(round(suma - total, 2))})" if total is not None else ""
            self.resumen.configure(text=texto + "NO CUADRA" + diferencia + " — no se puede exportar", text_color=app.color_peligro)
        self.btn_exportar.configure(state="normal" if cuadra else "disabled")

        for hijo in self.marco_avisos.winfo_children():
            hijo.destroy()
        self.textos_avisos = []
        for faltan in fs.clientes_sin_cuenta(self.albaranes):
            fila = ctk.CTkFrame(self.marco_avisos, fg_color=AMARILLO, corner_radius=8)
            fila.pack(fill="x", pady=2)
            texto_aviso = f"Sin cuenta: {faltan['codigo']} · {faltan['albaranes']} albarán(es) · {euros(faltan['importe'])} — no se cargan"
            self.textos_avisos.append(texto_aviso)
            ctk.CTkLabel(fila, text=texto_aviso,
                         text_color="#3f3a2e", font=estilo.fuente(estilo.TAM_PEQUENO, True)).pack(side="left", padx=10, pady=4)
            ctk.CTkButton(fila, text="Añadir a la tabla", width=130, height=26, corner_radius=8, fg_color="#b45309", hover_color="#92400e",
                          command=lambda c=faltan["codigo"]: self.editar_cliente(c)).pack(side="right", padx=6, pady=3)
        for a in self.albaranes:
            for aviso in a["avisos"]:
                self.textos_avisos.append(f"{a['codigo']} · albarán {a['albaran']}: {aviso} (el script lo salta)")
                ctk.CTkLabel(self.marco_avisos, text=self.textos_avisos[-1],
                             text_color=app.color_texto_error, font=estilo.fuente(estilo.TAM_PEQUENO), anchor="w").pack(fill="x")

        self.tabla.delete(*self.tabla.get_children())
        for a in self.albaranes:
            estado = a["estado"]
            aviso = "; ".join(a["avisos"]) or {"sin_cuenta": "sin cuenta", "propio": "código propio: no se carga"}.get(estado, "")
            etiqueta = estado if estado != "ok" else ("aviso" if a["avisos"] else "")
            self.tabla.insert("", "end", values=(a["albaran"], a["fecha"], a["codigo"], a["cuenta"], a["nombre"], len(a["lineas"]),
                                                 euros(a["total"]), a["dto"], a["envio"], aviso), tags=(etiqueta,) if etiqueta else ())

    # ---------- exportar y script ----------

    def carpeta_factura(self):
        return fs.carpeta_factura(self.carpeta_base(), self.datos["numero"]) if self.datos else Path(self.carpeta_base())

    def exportar(self):
        if not self.datos or not fs.cuadra(self.datos):
            return
        self._guardar_carpeta()
        carpeta = self.carpeta_factura()
        try:
            ruta_excel, ruta_json, lista = fs.exportar(self.datos, self.albaranes, carpeta)
            self.ultimo_script = cargos_ahk.generar(lista, self.datos["numero"], carpeta, self.carpeta_base())
        except PermissionError:
            messagebox.showwarning("Factura Stellantis", "No se puede guardar: ¿está abierto el Excel del punteo? Ciérralo y vuelve a exportar.")
            return
        except Exception as e:
            registrar_error_detallado(str(e), traceback.format_exc(), ref="factura_stellantis")
            messagebox.showerror("Factura Stellantis", f"No se ha podido exportar:\n{e}")
            return
        self.btn_lanzar.configure(state="normal")
        saltados = sum(1 for c in lista if c["aviso"] or not c["fp"])
        texto = f"Exportado: {len(lista)} cargos" + (f" ({saltados} con aviso, el script los salta)" if saltados else "")
        self.app.agregar_log(f"Factura Stellantis {self.datos['numero']}: {texto}. {carpeta}", "success")
        self.app.avisar(texto, "ok", accion=("Abrir", self.abrir_carpeta))

    def abrir_carpeta(self):
        carpeta = self.carpeta_factura()
        if not carpeta.exists():
            carpeta = Path(self.carpeta_base())
        if carpeta.exists():
            os.startfile(str(carpeta))

    def _hay_autohotkey(self):
        if cargos_ahk.ruta_autohotkey():
            return True
        messagebox.showwarning("Factura Stellantis", "No se encuentra AutoHotkey v2 instalado.")
        return False

    def calibrar(self):
        if not self._hay_autohotkey():
            return
        if not self.ultimo_script:
            messagebox.showinfo("Factura Stellantis", "Exporta primero una factura: la calibración se hace con su script.")
            return
        cargos_ahk.lanzar(self.ultimo_script, "calibrar")

    def lanzar_cargos(self):
        if not self.ultimo_script or not self._hay_autohotkey():
            return
        if not messagebox.askyesno("Grabar cargos en Quiter",
                                   f"Se va a lanzar el script que graba los cargos de la factura {self.datos['numero']} en Quiter.\n\n"
                                   "Deja Quiter abierto en la pantalla principal y no toques el ratón mientras trabaja.\n"
                                   "La primera vez hace un cargo de prueba sin grabar. Esc lo para; Pausa lo detiene.\n\n¿Lanzarlo ahora?"):
            return
        cargos_ahk.lanzar(self.ultimo_script)

    # ---------- tabla de clientes ----------

    def abrir_tabla_clientes(self):
        VentanaClientes(self)

    def editar_cliente(self, codigo=None, al_guardar=None):
        DialogoCliente(self, codigo, al_guardar)

    def clientes_cambiados(self):
        fs.guardar_clientes(self.clientes)
        self.recalcular()


class VentanaClientes(ctk.CTkToplevel):
    def __init__(self, modulo):
        super().__init__(modulo.app)
        self.modulo, app = modulo, modulo.app
        self.title("Clientes Stellantis")
        self.geometry("820x520")
        self.configure(fg_color=app.color_panel_claro)
        self.transient(app)
        fila = ctk.CTkFrame(self, fg_color="transparent")
        fila.pack(fill="x", padx=12, pady=(12, 6))
        self.buscar = app.crear_entrada(fila, placeholder_text="Buscar código, cuenta o nombre…")
        self.buscar.pack(side="left", fill="x", expand=True)
        self.buscar.bind("<KeyRelease>", lambda _e: self.pintar())
        marco = ctk.CTkFrame(self, fg_color=app.color_campo, corner_radius=estilo.RADIO, border_width=1, border_color=app.color_borde)
        marco.pack(fill="both", expand=True, padx=12, pady=6)
        columnas = (("codigo", "Código", 90), ("cuenta", "Cuenta", 80), ("nombre", "Nombre", 360), ("envio", "Envío", 70), ("fp", "F. pago", 70))
        self.tabla = ttk.Treeview(marco, columns=[c for c, _, _ in columnas], show="headings", style="Stellantis.Treeview")
        for clave, texto, ancho in columnas:
            self.tabla.heading(clave, text=texto)
            self.tabla.column(clave, width=ancho, stretch=clave == "nombre")
        self.tabla.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        barra = ttk.Scrollbar(marco, orient="vertical", command=self.tabla.yview)
        barra.pack(side="right", fill="y", pady=4)
        self.tabla.configure(yscrollcommand=barra.set)
        self.tabla.bind("<Double-1>", lambda _e: self.editar())
        acciones = ctk.CTkFrame(self, fg_color="transparent")
        acciones.pack(fill="x", padx=12, pady=(6, 12))
        for texto, comando in (("Añadir", lambda: modulo.editar_cliente(None, self.pintar)), ("Editar", self.editar), ("Importar Excel/CSV", self.importar),
                               ("Importar SEGUIMIENTO_ECS", self.importar_seguimiento), ("Exportar", self.exportar)):
            app.crear_boton_secundario(acciones, texto, comando).pack(side="left", padx=(0, 6))
        ctk.CTkButton(acciones, text="Borrar", height=estilo.ALTO_CONTROL, corner_radius=estilo.RADIO, fg_color=app.color_peligro,
                      hover_color=app.color_peligro_hover, command=self.borrar).pack(side="right")
        self.pintar()
        self.after(100, self.lift)

    def pintar(self):
        filtro = self.buscar.get().strip().lower()
        self.tabla.delete(*self.tabla.get_children())
        for c in self.modulo.clientes.values():
            valores = (c["codigo"], c["cuenta"], c["nombre"], c["envio"], c["fp"])
            if not filtro or any(filtro in str(v).lower() for v in valores):
                self.tabla.insert("", "end", iid=c["codigo"], values=valores)

    def seleccionado(self):
        seleccion = self.tabla.selection()
        return seleccion[0] if seleccion else None

    def editar(self):
        codigo = self.seleccionado()
        if codigo:
            self.modulo.editar_cliente(codigo, self.pintar)

    def borrar(self):
        codigo = self.seleccionado()
        if codigo and messagebox.askyesno("Clientes Stellantis", f"¿Borrar el cliente {codigo} de la tabla?", parent=self):
            self.modulo.clientes.pop(codigo, None)
            self.modulo.clientes_cambiados()
            self.pintar()

    def _importar(self, solo_completar):
        ruta = filedialog.askopenfilename(parent=self, filetypes=[("Excel o CSV", "*.xlsx *.xlsm *.csv")])
        if not ruta:
            return
        try:
            nuevos, actualizados = fs.importar_clientes(self.modulo.clientes, ruta, solo_completar)
        except Exception as e:
            messagebox.showerror("Clientes Stellantis", f"No se ha podido importar:\n{e}", parent=self)
            return
        self.modulo.clientes_cambiados()
        self.pintar()
        messagebox.showinfo("Clientes Stellantis", f"{nuevos} cliente(s) nuevo(s) y {actualizados} actualizado(s).", parent=self)

    def importar(self):
        self._importar(False)

    def importar_seguimiento(self):
        """SEGUIMIENTO_ECS_027073F_DFS: LICENCIA, DMS y NOMBRE COMERCIAL; solo completa, no pisa lo que ya hay."""
        self._importar(True)

    def exportar(self):
        ruta = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx", initialfile="clientes_stellantis.xlsx",
                                            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
        if ruta:
            fs.exportar_clientes(self.modulo.clientes, ruta)


class DialogoCliente(ctk.CTkToplevel):
    CAMPOS = (("codigo", "Código Stellantis"), ("cuenta", "Cuenta Quiter"), ("nombre", "Nombre"), ("envio", "Código de envío"), ("fp", "Forma de pago"))

    def __init__(self, modulo, codigo=None, al_guardar=None):
        super().__init__(modulo.app)
        self.modulo, self.al_guardar, app = modulo, al_guardar, modulo.app
        self.original = codigo if codigo in modulo.clientes else None
        self.title("Cliente Stellantis")
        self.configure(fg_color=app.color_panel_claro)
        self.transient(app)
        self.resizable(False, False)
        datos = modulo.clientes.get(codigo) or {"codigo": codigo or ""}
        self.entradas = {}
        for clave, texto in self.CAMPOS:
            app.crear_etiqueta(self, texto, negrita=True).pack(anchor="w", padx=16, pady=(8, 2))
            entrada = app.crear_entrada(self, width=360)
            entrada.insert(0, datos.get(clave, ""))
            entrada.pack(padx=16)
            self.entradas[clave] = entrada
        app.crear_etiqueta(self, "Sin cuenta, el cliente no se carga. Forma de pago vacía: el script salta sus cargos.", tam=estilo.TAM_PEQUENO,
                           secundario=True, wraplength=360, justify="left").pack(anchor="w", padx=16, pady=(8, 0))
        app.crear_boton_principal(self, "Guardar", self.guardar, alto=estilo.ALTO_CONTROL).pack(fill="x", padx=16, pady=14)
        self.after(100, self.lift)
        self.after(150, lambda: self.entradas["cuenta" if codigo else "codigo"].focus_set())

    def guardar(self):
        valores = {clave: self.entradas[clave].get().strip() for clave, _ in self.CAMPOS}
        valores["codigo"] = valores["codigo"].upper()
        if not valores["codigo"]:
            messagebox.showwarning("Cliente Stellantis", "Falta el código Stellantis.", parent=self)
            return
        if self.original and self.original != valores["codigo"]:
            self.modulo.clientes.pop(self.original, None)
        self.modulo.clientes[valores["codigo"]] = valores
        self.modulo.clientes_cambiados()
        if self.al_guardar:
            self.al_guardar()
        self.destroy()

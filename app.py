"""Ventana de escritorio (Tkinter) para generar las Hojas de Administracion de Medicamentos."""
import datetime as dt
import os
import subprocess
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, font, messagebox, simpledialog, ttk

import suministro as S

SI, NO = "☑", "☐"
# colores institucionales Acción Salud + estructura de DESIGN.md (lienzo blanco, un solo acento, líneas suaves)
TEAL, TEAL_OSC, TEAL_SUAVE = "#3bbfc1", "#2fa3a5", "#dff4f4"
TINTA, GRIS, LINEA, SUAVE, BLANCO = "#2e2e2e", "#606060", "#dddddd", "#f7f7f7", "#ffffff"


def tema(root):
    for n in ("TkDefaultFont", "TkTextFont", "TkMenuFont"):
        font.nametofont(n).configure(size=13)
    base = font.nametofont("TkDefaultFont").actual()["family"]
    st = ttk.Style(root)
    st.theme_use("clam")  # el unico tema de ttk que acepta colores propios en Mac y Windows
    root.configure(bg=BLANCO)
    st.configure(".", background=BLANCO, foreground=TINTA, bordercolor=LINEA, lightcolor=BLANCO, darkcolor=BLANCO,
                 troughcolor=SUAVE, focuscolor=TEAL, selectbackground=TEAL_SUAVE, selectforeground=TINTA)
    st.configure("Muted.TLabel", foreground=GRIS)
    st.configure("Titulo.TLabel", font=(base, 18, "bold"))
    st.configure("Banda.TFrame", background=SUAVE)
    st.configure("Banda.TLabel", background=SUAVE)
    st.configure("BandaMuted.TLabel", background=SUAVE, foreground=GRIS)
    st.configure("TButton", padding=(12, 6), background=BLANCO, bordercolor=LINEA, relief="solid")
    st.map("TButton", background=[("pressed", SUAVE), ("active", SUAVE)], bordercolor=[("active", GRIS)])
    st.configure("Primario.TButton", background=TEAL, bordercolor=TEAL, font=(base, 13, "bold"))
    st.map("Primario.TButton", background=[("pressed", TEAL_OSC), ("active", TEAL_OSC)],
           bordercolor=[("active", TEAL_OSC)])
    st.configure("TEntry", padding=6, fieldbackground=BLANCO, bordercolor=LINEA)
    st.map("TEntry", bordercolor=[("focus", TINTA)], fieldbackground=[("readonly", SUAVE)])
    st.configure("TCombobox", padding=6, fieldbackground=BLANCO, background=BLANCO, arrowcolor=GRIS, bordercolor=LINEA)
    st.map("TCombobox", bordercolor=[("focus", TINTA)], fieldbackground=[("readonly", BLANCO)],
           selectbackground=[("readonly", BLANCO)], selectforeground=[("readonly", TINTA)])
    root.option_add("*TCombobox*Listbox.selectBackground", TEAL_SUAVE)
    root.option_add("*TCombobox*Listbox.selectForeground", TINTA)
    st.configure("Treeview", rowheight=30, fieldbackground=BLANCO, bordercolor=LINEA)
    st.configure("Treeview.Heading", background=SUAVE, foreground=GRIS, relief="flat", font=(base, 12, "bold"), padding=6)
    st.map("Treeview.Heading", background=[("active", SUAVE)])
    st.map("Treeview", background=[("selected", TEAL_SUAVE)], foreground=[("selected", TINTA)])
    st.configure("TNotebook", background=BLANCO, borderwidth=0, tabmargins=(0, 0, 0, 0))
    st.configure("TNotebook.Tab", padding=(18, 8), background=BLANCO, foreground=GRIS, bordercolor=BLANCO,
                 font=(base, 13, "bold"))
    st.map("TNotebook.Tab", expand=[("selected", (0, 0, 0, 0))], background=[("selected", TEAL)], foreground=[("selected", TINTA)],
           bordercolor=[("selected", TEAL)])
    st.configure("TLabelframe", background=BLANCO, bordercolor=LINEA, relief="solid")
    st.configure("TLabelframe.Label", background=BLANCO, foreground=GRIS, font=(base, 12, "bold"))
    st.configure("Vertical.TScrollbar", background=SUAVE, arrowcolor=GRIS, bordercolor=BLANCO)


def abrir(ruta):
    ruta = str(ruta)
    if sys.platform == "win32":
        os.startfile(ruta)
    else:
        subprocess.run(["open" if sys.platform == "darwin" else "xdg-open", ruta], check=False)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Suministro de Artículos")
        self.geometry("1100x760")
        self.icono = tk.PhotoImage(file=S.ASSETS / "apple-touch-icon.png")
        self.iconphoto(True, self.icono)
        tema(self)
        banda = ttk.Frame(self, style="Banda.TFrame", padding=(16, 10))
        banda.pack(fill="x")
        self.icono_chico = self.icono.subsample(4)
        ttk.Label(banda, image=self.icono_chico, style="Banda.TLabel").pack(side="left", padx=(0, 12))
        ttk.Label(banda, text="Suministro de Artículos", style="Banda.TLabel", font=("", 18, "bold")).pack(side="left")
        ttk.Label(banda, text="Acción Salud para todos · Hoja de administración de medicamentos",
                  style="BandaMuted.TLabel").pack(side="left", padx=12, pady=(4, 0))
        S.ENTRADA.mkdir(exist_ok=True)
        self.con = S.conectar()
        self.pacientes = []  # dicts de leer_excel + "dias", "estado"
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=16, pady=(12, 16))
        self.tab_generar(ttk.Frame(nb, padding=16), nb)
        self.tab_plantillas(ttk.Frame(nb, padding=16), nb)
        self.tab_historial(ttk.Frame(nb, padding=16), nb)
        nb.bind("<<NotebookTabChanged>>", lambda e: (self.cargar_historial(), self.refrescar_plantillas()))

    # ---------------- Generar ----------------
    def tab_generar(self, f, nb):
        nb.add(f, text="Generar")
        form = ttk.Frame(f)
        form.pack(fill="x")
        self.v_excel, self.v_sede, self.v_mes = tk.StringVar(), tk.StringVar(), tk.StringVar(value=dt.date.today().strftime("%Y-%m"))
        self.v_ingreso, self.v_hora, self.v_convenio = tk.StringVar(value="100"), tk.StringVar(value="08:00:00"), tk.StringVar()
        self.sedes = {s["nombre"]: s for s in self.con.execute("SELECT * FROM sede ORDER BY nombre")}

        ttk.Label(form, text="Excel").grid(row=0, column=0, sticky="w")
        ttk.Entry(form, textvariable=self.v_excel, state="readonly", width=70).grid(row=0, column=1, columnspan=4, sticky="we")
        ttk.Button(form, text="Elegir…", command=self.elegir_excel).grid(row=0, column=5, padx=4)
        ttk.Label(form, text="Sede").grid(row=1, column=0, sticky="w")
        cb = ttk.Combobox(form, textvariable=self.v_sede, values=list(self.sedes), state="readonly", width=14)
        cb.grid(row=1, column=1, sticky="w")
        cb.bind("<<ComboboxSelected>>", lambda e: self.v_convenio.set(self.sedes[self.v_sede.get()]["convenio"]))
        ttk.Label(form, text="Mes (AAAA-MM)").grid(row=1, column=2, sticky="e")
        ttk.Entry(form, textvariable=self.v_mes, width=10).grid(row=1, column=3, sticky="w")
        self.v_desde, self.v_hasta = tk.StringVar(value="1"), tk.StringVar()
        dias = ttk.Frame(form)
        dias.grid(row=1, column=4, sticky="w", padx=(16, 0))
        ttk.Label(dias, text="Del día").pack(side="left")
        ttk.Entry(dias, textvariable=self.v_desde, width=4).pack(side="left", padx=4)
        ttk.Label(dias, text="al").pack(side="left")
        ttk.Entry(dias, textvariable=self.v_hasta, width=4).pack(side="left", padx=4)  # vacío = fin de mes
        ttk.Label(form, text="No. Ingreso inicial").grid(row=2, column=0, sticky="w")
        ttk.Entry(form, textvariable=self.v_ingreso, width=10).grid(row=2, column=1, sticky="w")
        ttk.Label(form, text="Hora").grid(row=2, column=2, sticky="e")
        ttk.Entry(form, textvariable=self.v_hora, width=10).grid(row=2, column=3, sticky="w")
        ttk.Label(form, text="Convenio").grid(row=3, column=0, sticky="w")
        ttk.Entry(form, textvariable=self.v_convenio, width=70).grid(row=3, column=1, columnspan=4, sticky="we")
        ttk.Button(form, text="Cargar pacientes", command=self.cargar_pacientes).grid(row=3, column=5, padx=4)
        for w in form.winfo_children():
            w.grid_configure(pady=4)
        form.columnconfigure(1, weight=1)

        ttk.Label(f, text="Clic en un paciente para marcar/desmarcar. Clic en la columna No. Ingreso para escribir el número (vacío = automático).",
                  style="Muted.TLabel").pack(anchor="w", pady=(16, 6))
        cont = ttk.Frame(f)
        cont.pack(fill="both", expand=True)
        self.tv = ttk.Treeview(cont, columns=("m", "doc", "ing", "no", "nombre", "estado"), show="headings", selectmode="none", height=6)
        for c, t, w in [("m", "", 30), ("doc", "Documento", 130), ("ing", "Ingreso", 120), ("no", "No. Ingreso", 120),
                        ("nombre", "Nombre", 330), ("estado", "Estado", 220)]:
            self.tv.heading(c, text=t)
            self.tv.column(c, width=w, anchor="center" if c == "m" else "w", stretch=c in ("nombre", "estado"))
        self.tv.bind("<Button-1>", self.alternar)
        sb = ttk.Scrollbar(cont, command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        abajo = ttk.Frame(f)
        abajo.pack(fill="x", pady=(12, 0))
        ttk.Button(abajo, text="Marcar todos", command=lambda: self.marcar_todos(True)).pack(side="left")
        ttk.Button(abajo, text="Desmarcar todos", command=lambda: self.marcar_todos(False)).pack(side="left", padx=4)
        ttk.Label(abajo, text="   Plantilla").pack(side="left")
        self.v_plantilla = tk.StringVar()
        self.cb_plantilla = ttk.Combobox(abajo, textvariable=self.v_plantilla, state="readonly", width=18)
        self.cb_plantilla.pack(side="left", padx=4)
        ttk.Button(abajo, text="Generar marcados", command=self.generar, style="Primario.TButton").pack(side="left", padx=4)
        ttk.Button(abajo, text="Carpeta de salida", command=lambda: abrir(S.SALIDA)).pack(side="right")
        self.v_estado = tk.StringVar()
        ttk.Label(f, textvariable=self.v_estado, style="Muted.TLabel").pack(anchor="w", pady=(8, 0))
        S.SALIDA.mkdir(exist_ok=True)

    def elegir_excel(self):
        ruta = filedialog.askopenfilename(initialdir=S.ENTRADA, filetypes=[("Excel", "*.xlsx")])
        if ruta:
            self.v_excel.set(ruta)

    def periodo(self):
        """(mes, desde, hasta, sufijo del PDF). ValueError si algo no cuadra."""
        mes = self.v_mes.get().strip()
        d = dt.datetime.strptime(mes, "%Y-%m")
        ultimo = S.calendar.monthrange(d.year, d.month)[1]
        desde, hasta = int(self.v_desde.get() or 1), int(self.v_hasta.get() or ultimo)
        if not 1 <= desde <= hasta <= ultimo:
            raise ValueError
        return mes, desde, hasta, "" if (desde, hasta) == (1, ultimo) else f"_{desde:02d}-{hasta:02d}"

    def cargar_pacientes(self):
        try:
            mes, desde, hasta, sufijo = self.periodo()
        except ValueError:
            return messagebox.showerror("Período", "Mes debe ser AAAA-MM (ej. 2026-11) y los días de 1 al último del mes, el primero no mayor que el segundo.")
        if not self.v_excel.get():
            return messagebox.showerror("Excel", "Elija el archivo Excel.")
        try:
            self.pacientes = S.leer_excel(self.v_excel.get())
        except Exception as e:  # Excel con otras columnas o dañado
            return messagebox.showerror("Excel", f"No se pudo leer el Excel:\n{e}")
        self.tv.delete(*self.tv.get_children())
        guardados = dict(self.con.execute("SELECT documento, no_ingreso FROM paciente"))
        for i, p in enumerate(self.pacientes):
            p["no_ingreso"] = guardados.get(p["documento"])
            p["dias"] = S.dias_del_mes(mes, p["ingreso"], p["egreso"], desde, hasta)
            p["estado"] = "pendiente" if p["dias"] else "sin días en el período"
            p["marcado"] = bool(p["dias"])
            ing = p["ingreso"].strftime("%d/%m/%Y") if p["ingreso"] else ""
            self.tv.insert("", "end", iid=str(i), values=("", p["documento"], ing, p["no_ingreso"] or "", p["nombre"], p["estado"]))
            self.pintar(i)
        self.carga = (mes, sufijo)  # generar usa el período con que se cargó, aunque luego cambien los campos
        self.v_estado.set(f"{len(self.pacientes)} pacientes cargados. Período: {desde:02d} al {hasta:02d} de {mes}.")

    def pintar(self, i):
        p = self.pacientes[i]
        self.tv.set(str(i), "m", SI if p["marcado"] else NO)
        self.tv.set(str(i), "estado", p["estado"])

    def alternar(self, e):
        iid = self.tv.identify_row(e.y)
        if iid and self.tv.identify_column(e.x) == "#4":  # columna No. Ingreso
            p = self.pacientes[int(iid)]
            n = simpledialog.askinteger("No. Ingreso", f"No. Ingreso de {p['nombre']}\n(Cancelar = automático)",
                                        initialvalue=p.get("no_ingreso"), minvalue=1, parent=self)
            p["no_ingreso"] = n
            self.tv.set(iid, "no", n or "")
            return
        if iid and self.pacientes[int(iid)]["estado"] == "pendiente":
            p = self.pacientes[int(iid)]
            p["marcado"] = not p["marcado"]
            self.pintar(int(iid))

    def marcar_todos(self, valor):
        for i, p in enumerate(self.pacientes):
            if p["estado"] == "pendiente":
                p["marcado"] = valor
                self.pintar(i)

    def generar(self):
        sede = self.sedes.get(self.v_sede.get())
        plantilla = self.plantillas.get(self.v_plantilla.get())
        elegidos = [i for i, p in enumerate(self.pacientes) if p["marcado"]]
        try:
            no_ingreso = int(self.v_ingreso.get())
            hora = dt.datetime.strptime(self.v_hora.get().strip(), "%H:%M:%S").strftime("%H:%M:%S")
        except ValueError:
            return messagebox.showerror("Datos", "Revise No. Ingreso (número) y Hora (HH:MM:SS).")
        if not sede or not plantilla or not elegidos:
            return messagebox.showerror("Faltan datos", "Elija sede, plantilla y al menos un paciente marcado.")
        mes, sufijo = self.carga
        carpeta = S.SALIDA / sede["nombre"] / mes
        existen = [i for i in elegidos if (carpeta / S.nombre_pdf(self.pacientes[i]["documento"], sufijo)).exists()]
        if existen and not messagebox.askyesno("Sobrescribir", f"{len(existen)} PDF ya existen en {carpeta}. ¿Sobrescribirlos?"):
            return
        if not messagebox.askyesno("Generar", f"¿Generar {len(elegidos)} PDF con '{plantilla['nombre']}' para {sede['nombre']} {mes}{sufijo.replace('_', ' días ')}?"):
            return
        lote = dt.datetime.now().isoformat(timespec="seconds")
        enc = {"hora": hora, "convenio": self.v_convenio.get().strip()}
        for n, i in enumerate(elegidos, 1):
            p = self.pacientes[i]
            self.v_estado.set(f"Generando {n}/{len(elegidos)}: {p['documento']}…")
            self.update_idletasks()
            S.generar_paciente(self.con, lote=lote, excel=Path(self.v_excel.get()).name, sede=sede, mes=mes,
                               pac=p, plantilla=plantilla, enc=enc, no_ingreso=p.get("no_ingreso") or no_ingreso,
                               sufijo=sufijo)
            p["estado"], p["marcado"] = f"generado: {plantilla['nombre']}", False
            self.pintar(i)
            if not p.get("no_ingreso"):
                self.tv.set(str(i), "no", no_ingreso)
                no_ingreso += 1
        self.v_ingreso.set(str(no_ingreso))
        self.marcar_todos(True)  # los que quedan pasan marcados a la siguiente ronda
        quedan = sum(p["estado"] == "pendiente" for p in self.pacientes)
        self.v_estado.set(f"Listo: {len(elegidos)} PDF en {carpeta}. Quedan {quedan} pendientes"
                          + (" (elija otra plantilla)." if quedan else "."))

    # ---------------- Plantillas ----------------
    def tab_plantillas(self, f, nb):
        nb.add(f, text="Plantillas")
        izq = ttk.LabelFrame(f, text="Plantillas guardadas", padding=12)
        izq.pack(side="left", fill="y")
        self.lb = tk.Listbox(izq, width=28, exportselection=False, bg=BLANCO, fg=TINTA, relief="flat",
                             highlightthickness=1, highlightbackground=LINEA, highlightcolor=TINTA,
                             selectbackground=TEAL_SUAVE, selectforeground=TINTA, activestyle="none")
        self.lb.pack(fill="y", expand=True)
        self.lb.bind("<<ListboxSelect>>", self.ver_plantilla)
        self.tv_ver = ttk.Treeview(izq, columns=("hora", "cant", "art"), show="headings", height=6)
        for c, t, w in [("hora", "Hora", 70), ("cant", "Cant", 60), ("art", "Artículo", 180)]:
            self.tv_ver.heading(c, text=t)
            self.tv_ver.column(c, width=w)
        self.tv_ver.pack(fill="x", pady=(6, 0))

        der = ttk.LabelFrame(f, text="Nueva plantilla", padding=12)
        der.pack(side="left", fill="both", expand=True, padx=(16, 0))
        self.v_pnombre, self.v_art, self.v_cant = tk.StringVar(), tk.StringVar(), tk.StringVar(value="1")
        self.v_dosis, self.v_medida, self.v_via = tk.StringVar(), tk.StringVar(), tk.StringVar(value="Oral")
        self.v_phora, self.v_obs, self.v_obs_casa = tk.StringVar(value="08:00"), tk.StringVar(), tk.StringVar()
        filas = [("Nombre plantilla", self.v_pnombre), ("Artículo", self.v_art), ("Cantidad", self.v_cant),
                 ("Dosis", self.v_dosis), ("Medida", self.v_medida), ("Vía", self.v_via),
                 ("Hora (HH:MM 24h)", self.v_phora), ("Obs. día hábil", self.v_obs),
                 ("Obs. fin de semana/festivo", self.v_obs_casa)]
        for r, (t, v) in enumerate(filas):
            ttk.Label(der, text=t).grid(row=r, column=0, sticky="w", pady=2)
            if v is self.v_art:
                self.cb_art = ttk.Combobox(der, textvariable=v, state="readonly", width=30)
                self.cb_art.grid(row=r, column=1, sticky="we")
                self.cb_art.bind("<<ComboboxSelected>>", self.art_elegido)
                ttk.Button(der, text="Artículo nuevo…", command=self.articulo_nuevo).grid(row=r, column=2, padx=4)
            else:
                ttk.Entry(der, textvariable=v, width=30).grid(row=r, column=1, sticky="we")
        ttk.Label(der, text="(las observaciones vacías se llenan solas)", style="Muted.TLabel").grid(row=len(filas), column=1, columnspan=2, sticky="w")
        bot = ttk.Frame(der)
        bot.grid(row=len(filas) + 1, column=0, columnspan=3, sticky="w", pady=12)
        ttk.Button(bot, text="Agregar medicamento", command=self.agregar_linea).pack(side="left")
        ttk.Button(bot, text="Quitar seleccionado", command=self.quitar_linea).pack(side="left", padx=4)
        ttk.Button(bot, text="Guardar plantilla", command=self.guardar_plantilla, style="Primario.TButton").pack(side="left", padx=4)
        self.tv_lin = ttk.Treeview(der, columns=("hora", "cant", "codigo", "dosis", "obs"), show="headings", height=8)
        for c, t, w in [("hora", "Hora", 70), ("cant", "Cant", 60), ("codigo", "Código", 90),
                        ("dosis", "Dosis", 70), ("obs", "Observación", 360)]:
            self.tv_lin.heading(c, text=t)
            self.tv_lin.column(c, width=w)
        self.tv_lin.grid(row=len(filas) + 2, column=0, columnspan=3, sticky="nsew")
        der.columnconfigure(1, weight=1)
        der.rowconfigure(len(filas) + 2, weight=1)
        self.borrador = []
        self.refrescar_plantillas()

    def refrescar_plantillas(self):
        self.plantillas = {p["nombre"]: p for p in self.con.execute("SELECT * FROM plantilla ORDER BY nombre")}
        self.cb_plantilla["values"] = list(self.plantillas)
        self.lb.delete(0, "end")
        for n in self.plantillas:
            self.lb.insert("end", n)
        self.articulos = {f"{a['codigo']} - {a['nombre']}": a for a in self.con.execute("SELECT * FROM articulo ORDER BY nombre")}
        self.cb_art["values"] = list(self.articulos)

    def ver_plantilla(self, e):
        sel = self.lb.curselection()
        self.tv_ver.delete(*self.tv_ver.get_children())
        if sel:
            for l in S.lineas_de(self.con, self.plantillas[self.lb.get(sel[0])]["id"]):
                self.tv_ver.insert("", "end", values=(l["hora"][:5], l["cant"], l["nombre"]))

    def art_elegido(self, e):
        a = self.articulos[self.v_art.get()]
        self.v_dosis.set(a["dosis"]), self.v_medida.set(a["medida"]), self.v_via.set(a["via"])

    def articulo_nuevo(self):
        """Formulario completo encima de la ventana (modal)."""
        w = tk.Toplevel(self, bg=BLANCO)
        w.title("Artículo nuevo")
        w.transient(self)
        w.resizable(False, False)
        f = ttk.Frame(w, padding=24)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Artículo nuevo", font=("", 18, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Label(f, text="Se agrega al catálogo y queda elegido en la plantilla.", style="Muted.TLabel").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(2, 16))
        medidas = sorted({a["medida"] for a in self.articulos.values()} | {"Miligramos"})
        v = {k: tk.StringVar(value=d) for k, d in
             [("codigo", ""), ("nombre", ""), ("dosis", ""), ("medida", "Miligramos"), ("via", "Oral")]}
        campos = [("codigo", "Código (ej. M12345)"), ("nombre", "Nombre"), ("dosis", "Dosis (ej. 50 mg)"),
                  ("medida", "Medida"), ("via", "Vía")]
        for r, (k, t) in enumerate(campos, 2):
            ttk.Label(f, text=t, style="Muted.TLabel").grid(row=r, column=0, sticky="w", padx=(0, 16), pady=6)
            if k == "medida":
                e = ttk.Combobox(f, textvariable=v[k], values=medidas, width=36)
            else:
                e = ttk.Entry(f, textvariable=v[k], width=38)
            e.grid(row=r, column=1, sticky="we", pady=6)
            if k == "codigo":
                e.focus_set()

        def guardar(*_):
            d = {k: x.get().strip() for k, x in v.items()}
            d["codigo"], d["nombre"] = d["codigo"].upper(), d["nombre"].upper()
            if not all(d.values()):
                return messagebox.showerror("Artículo", "Complete todos los campos.", parent=w)
            if self.con.execute("SELECT 1 FROM articulo WHERE codigo = ?", (d["codigo"],)).fetchone():
                return messagebox.showerror("Artículo", f"{d['codigo']} ya existe.", parent=w)
            self.con.execute("INSERT INTO articulo (codigo, nombre, dosis, medida, via) VALUES (?,?,?,?,?)",
                             (d["codigo"], d["nombre"], d["dosis"], d["medida"], d["via"]))
            self.con.commit()
            w.destroy()
            self.refrescar_plantillas()
            self.v_art.set(f"{d['codigo']} - {d['nombre']}")
            self.art_elegido(None)

        bot = ttk.Frame(f)
        bot.grid(row=len(campos) + 2, column=0, columnspan=2, sticky="e", pady=(20, 0))
        ttk.Button(bot, text="Cancelar", command=w.destroy).pack(side="left", padx=(0, 8))
        ttk.Button(bot, text="Guardar artículo", command=guardar, style="Primario.TButton").pack(side="left")
        w.bind("<Return>", guardar)
        w.bind("<Escape>", lambda e: w.destroy())
        w.wait_visibility()
        w.grab_set()  # bloquea la ventana de atrás mientras el formulario está abierto

    def agregar_linea(self):
        a = self.articulos.get(self.v_art.get())
        try:
            hora = dt.datetime.strptime(self.v_phora.get().strip(), "%H:%M").strftime("%H:%M:%S")
            cant = int(self.v_cant.get())
        except ValueError:
            return messagebox.showerror("Datos", "Hora debe ser HH:MM (24h) y Cantidad un número.")
        if not a or not self.v_dosis.get().strip() or not self.v_medida.get().strip():
            return messagebox.showerror("Datos", "Elija el artículo y complete dosis y medida.")
        via = self.v_via.get().strip() or "Oral"
        obs, obs_casa = S.obs_defecto(a["nombre"], via, hora)
        linea = (a["codigo"], cant, self.v_dosis.get().strip(), self.v_medida.get().strip(), via, hora,
                 self.v_obs.get().strip() or obs, self.v_obs_casa.get().strip() or obs_casa)
        self.borrador.append(linea)
        self.tv_lin.insert("", "end", values=(hora[:5], cant, a["codigo"], linea[2], linea[6]))
        self.v_obs.set(""), self.v_obs_casa.set("")

    def quitar_linea(self):
        for iid in self.tv_lin.selection():
            del self.borrador[self.tv_lin.index(iid)]
            self.tv_lin.delete(iid)

    def guardar_plantilla(self):
        nombre = self.v_pnombre.get().strip().upper()
        if not nombre or not self.borrador:
            return messagebox.showerror("Plantilla", "Ponga un nombre y al menos un medicamento.")
        if nombre in self.plantillas:
            return messagebox.showerror("Plantilla", "Ya existe una plantilla con ese nombre.")
        S.guardar_plantilla(self.con, nombre, self.borrador)
        self.borrador = []
        self.tv_lin.delete(*self.tv_lin.get_children())
        self.v_pnombre.set("")
        self.refrescar_plantillas()
        messagebox.showinfo("Plantilla", f"Plantilla '{nombre}' guardada.")

    # ---------------- Historial ----------------
    def tab_historial(self, f, nb):
        nb.add(f, text="Historial")
        cols = [("lote", "Fecha", 140), ("sede", "Sede", 80), ("mes", "Mes", 70), ("documento", "Documento", 100),
                ("nombre", "Nombre", 220), ("plantilla", "Plantilla", 200), ("filas", "Filas", 50)]
        self.tv_h = ttk.Treeview(f, columns=[c for c, _, _ in cols], show="headings")
        for c, t, w in cols:
            self.tv_h.heading(c, text=t)
            self.tv_h.column(c, width=w)
        self.tv_h.pack(fill="both", expand=True)
        self.tv_h.bind("<Double-1>", lambda e: self.tv_h.focus() and abrir(S.BASE / self.tv_h.focus()))
        ttk.Label(f, text="Doble clic abre el PDF. Se muestran los últimos 300.", style="Muted.TLabel").pack(anchor="w", pady=(8, 0))

    def cargar_historial(self):
        self.tv_h.delete(*self.tv_h.get_children())
        for g in self.con.execute("SELECT * FROM generacion ORDER BY id DESC LIMIT 300"):
            if not self.tv_h.exists(g["pdf"]):  # el iid es la ruta: muestra solo la ultima generacion de cada PDF
                self.tv_h.insert("", "end", iid=g["pdf"], values=(g["lote"].replace("T", " "), g["sede"], g["mes"],
                                 g["documento"], g["nombre"], g["plantilla"], g["filas"]))


if __name__ == "__main__":
    App().mainloop()

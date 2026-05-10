# coding: utf-8
# =========================================================
#   GLAM DATA ANALYZER  -  by Eli Vazquez
#   Ciencia de Datos - Prof. Angel Suaste
#   Librerias: tkinter, pandas, matplotlib, openpyxl
# =========================================================

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import os, sys

# ─── PALETA BADDIE ────────────────────────────────────────
BG        = "#0d0d0d"
SURFACE   = "#1a1a1a"
CARD      = "#222222"
ACCENT    = "#ff2d78"
ACCENT2   = "#c9184a"
PINK_SOFT = "#ff85a1"
WHITE     = "#f0f0f0"
GRAY      = "#888888"
FONT_H    = ("Helvetica Neue", 13, "bold")
FONT_B    = ("Helvetica Neue", 11)
FONT_S    = ("Helvetica Neue", 9)

CSV_PATH  = os.path.join(os.path.dirname(__file__), "cosmetics.csv")

# ══════════════════════════════════════════════════════════
#  PANTALLA DE BIENVENIDA (Splash)
# ══════════════════════════════════════════════════════════
class SplashScreen(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.overrideredirect(True)
        self.configure(bg=BG)

        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        w, h = 480, 300
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        # Contenido
        tk.Label(self, text="✦  GLAM DATA  ✦", bg=BG, fg=ACCENT,
                 font=("Helvetica Neue", 28, "bold")).pack(pady=(50, 4))
        tk.Label(self, text="Cosmetics Analyzer", bg=BG, fg=WHITE,
                 font=("Helvetica Neue", 14)).pack()
        tk.Label(self, text="by Eli Vázquez", bg=BG, fg=PINK_SOFT,
                 font=("Helvetica Neue", 10, "italic")).pack(pady=4)

        self.bar_var = tk.DoubleVar()
        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("Splash.Horizontal.TProgressbar",
                        troughcolor=CARD, background=ACCENT,
                        thickness=6)
        pb = ttk.Progressbar(self, variable=self.bar_var, maximum=100,
                             style="Splash.Horizontal.TProgressbar",
                             length=320)
        pb.pack(pady=30)

        self.status = tk.Label(self, text="Cargando datos...", bg=BG,
                               fg=GRAY, font=FONT_S)
        self.status.pack()

        self._messages = [
            (20,  "Cargando CSV..."),
            (50,  "Procesando ingredientes 💅"),
            (80,  "Aplicando blush digital..."),
            (100, "¡Lista, reina! 👑"),
        ]
        self._animate(0)

    def _animate(self, idx):
        if idx < len(self._messages):
            val, msg = self._messages[idx]
            self.bar_var.set(val)
            self.status.config(text=msg)
            self.after(500, lambda: self._animate(idx + 1))
        else:
            self.after(400, self.destroy)


# ══════════════════════════════════════════════════════════
#  VENTANA PRINCIPAL
# ══════════════════════════════════════════════════════════
class GlamApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()                   # ocultar mientras carga splash
        self.title("✦ Glam Data Analyzer — Eli Vázquez")
        self.configure(bg=BG)
        self.resizable(True, True)

        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = 1100, 700
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self.minsize(900, 600)

        # Carga datos
        self.df_full = pd.read_csv(CSV_PATH)
        self.df      = self.df_full.copy()
        self.fig     = None
        self.canvas  = None

        # Mostrar splash y luego la app
        splash = SplashScreen(self)
        self.wait_window(splash)
        self._build_ui()
        self.deiconify()

    # ── UI ────────────────────────────────────────────────
    def _build_ui(self):
        self._build_header()
        self._build_main()
        self._build_statusbar()

    def _build_header(self):
        hdr = tk.Frame(self, bg=ACCENT, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(hdr, text="✦  GLAM DATA ANALYZER  ✦", bg=ACCENT, fg=WHITE,
                 font=("Helvetica Neue", 16, "bold")).pack(side="left", padx=20)

        tk.Button(hdr, text="Acerca de", bg=ACCENT2, fg=WHITE,
                  relief="flat", cursor="hand2", font=FONT_S,
                  command=self._about).pack(side="right", padx=10, pady=10)
        tk.Button(hdr, text="Salir  ✕", bg="#6b0020", fg=WHITE,
                  relief="flat", cursor="hand2", font=FONT_S,
                  command=self._salir).pack(side="right", padx=4, pady=10)

    def _build_main(self):
        pane = tk.PanedWindow(self, orient="horizontal", bg=BG,
                              sashwidth=4, sashrelief="flat")
        pane.pack(fill="both", expand=True, padx=0, pady=0)

        # ── Panel izquierdo (filtros + opciones) ───────────
        left = tk.Frame(pane, bg=SURFACE, width=280)
        left.pack_propagate(False)
        pane.add(left, minsize=240)

        tk.Label(left, text="FILTROS", bg=SURFACE, fg=ACCENT,
                 font=FONT_H).pack(anchor="w", padx=16, pady=(16, 4))

        # Categoría
        tk.Label(left, text="Categoría", bg=SURFACE, fg=WHITE,
                 font=FONT_B).pack(anchor="w", padx=16, pady=(8, 2))
        cats = ["Todas"] + sorted(self.df_full["Label"].unique().tolist())
        self.cat_var = tk.StringVar(value="Todas")
        cat_cb = ttk.Combobox(left, textvariable=self.cat_var,
                              values=cats, state="readonly", width=26)
        cat_cb.pack(padx=16)

        # Tipo de piel
        tk.Label(left, text="Tipo de piel", bg=SURFACE, fg=WHITE,
                 font=FONT_B).pack(anchor="w", padx=16, pady=(10, 2))
        skin_cols = ["Combination", "Dry", "Normal", "Oily", "Sensitive"]
        skin_labels = {"Combination": "Mixta", "Dry": "Seca",
                       "Normal": "Normal", "Oily": "Grasa",
                       "Sensitive": "Sensible"}
        self.skin_vars = {}
        for col in skin_cols:
            v = tk.BooleanVar(value=False)
            self.skin_vars[col] = v
            tk.Checkbutton(left, text=skin_labels[col], variable=v,
                           bg=SURFACE, fg=WHITE, selectcolor=ACCENT,
                           activebackground=SURFACE, font=FONT_S,
                           cursor="hand2").pack(anchor="w", padx=24)

        # Rango de precio
        tk.Label(left, text="Precio máximo ($)", bg=SURFACE, fg=WHITE,
                 font=FONT_B).pack(anchor="w", padx=16, pady=(10, 2))
        self.price_var = tk.IntVar(value=int(self.df_full["Price"].max()))
        price_scale = tk.Scale(left, from_=0, to=int(self.df_full["Price"].max()),
                               variable=self.price_var, orient="horizontal",
                               bg=SURFACE, fg=WHITE, troughcolor=CARD,
                               highlightthickness=0, sliderrelief="flat",
                               length=240)
        price_scale.pack(padx=16)
        self.price_lbl = tk.Label(left, textvariable=self.price_var,
                                  bg=SURFACE, fg=PINK_SOFT, font=FONT_B)
        self.price_lbl.pack()

        # Botones de acción
        sep = tk.Frame(left, bg=ACCENT, height=1)
        sep.pack(fill="x", padx=16, pady=14)

        tk.Label(left, text="GRÁFICAS", bg=SURFACE, fg=ACCENT,
                 font=FONT_H).pack(anchor="w", padx=16, pady=(0, 8))

        charts = [
            ("Precio promedio por categoría 📊", "bar_precio"),
            ("Productos por categoría 🍩",        "pie_categoria"),
            ("Top 10 marcas por precio 💸",        "bar_marcas"),
            ("Distribución de Rank ✨",             "hist_rank"),
        ]
        self.chart_var = tk.StringVar(value="bar_precio")
        for label, val in charts:
            tk.Radiobutton(left, text=label, variable=self.chart_var,
                           value=val, bg=SURFACE, fg=WHITE,
                           selectcolor=ACCENT, activebackground=SURFACE,
                           font=FONT_S, cursor="hand2").pack(anchor="w",
                           padx=24, pady=1)

        btn_frame = tk.Frame(left, bg=SURFACE)
        btn_frame.pack(pady=14, padx=16, fill="x")

        self._btn(btn_frame, "▶  Aplicar filtros", self._aplicar_filtros,
                  ACCENT).pack(fill="x", pady=3)
        self._btn(btn_frame, "📈  Generar gráfica", self._generar_grafica,
                  "#6200ea").pack(fill="x", pady=3)
        self._btn(btn_frame, "📥  Exportar Excel", self._exportar_excel,
                  "#00695c").pack(fill="x", pady=3)

        # ── Panel derecho (tabla + gráfica) ───────────────
        right = tk.Frame(pane, bg=BG)
        pane.add(right, minsize=580)

        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True, padx=8, pady=8)

        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", background=CARD, foreground=WHITE,
                        padding=[12, 6], font=FONT_B)
        style.map("TNotebook.Tab",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", WHITE)])

        # Tab 1: Tabla de datos
        tab_data = tk.Frame(nb, bg=BG)
        nb.add(tab_data, text="  Datos  ")
        self._build_table(tab_data)

        # Tab 2: Gráfica
        self.tab_chart = tk.Frame(nb, bg=BG)
        nb.add(self.tab_chart, text="  Gráfica  ")
        self.chart_frame = tk.Frame(self.tab_chart, bg=BG)
        self.chart_frame.pack(fill="both", expand=True)

    def _btn(self, parent, text, cmd, color):
        return tk.Button(parent, text=text, command=cmd,
                         bg=color, fg=WHITE, relief="flat",
                         font=FONT_B, cursor="hand2",
                         activebackground=ACCENT2, activeforeground=WHITE,
                         pady=7)

    def _build_table(self, parent):
        cols = ("Label", "Brand", "Name", "Price", "Rank")
        frame = tk.Frame(parent, bg=BG)
        frame.pack(fill="both", expand=True)

        style = ttk.Style()
        style.configure("Glam.Treeview",
                        background=CARD, fieldbackground=CARD,
                        foreground=WHITE, rowheight=24,
                        font=FONT_S)
        style.configure("Glam.Treeview.Heading",
                        background=ACCENT, foreground=WHITE,
                        font=FONT_B, relief="flat")
        style.map("Glam.Treeview",
                  background=[("selected", ACCENT2)])

        self.tree = ttk.Treeview(frame, columns=cols, show="headings",
                                 style="Glam.Treeview")
        widths = {"Label": 110, "Brand": 140, "Name": 260,
                  "Price": 70, "Rank": 70}
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=widths[c], anchor="w")

        vsb = ttk.Scrollbar(frame, orient="vertical",
                            command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self._fill_table(self.df)

        self.row_lbl = tk.Label(parent, text="", bg=BG, fg=GRAY,
                                font=FONT_S, anchor="e")
        self.row_lbl.pack(anchor="e", padx=8)
        self._update_row_count()

    def _fill_table(self, df):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for _, row in df.iterrows():
            self.tree.insert("", "end",
                             values=(row["Label"], row["Brand"],
                                     row["Name"], f"${row['Price']}",
                                     round(row["Rank"], 2)))

    def _update_row_count(self):
        self.row_lbl.config(text=f"{len(self.df)} productos encontrados")

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=CARD, height=26)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        self.status_var = tk.StringVar(
            value=f"✦  Glam Data Analyzer  |  {len(self.df_full)} registros cargados  |  Eli Vázquez")
        tk.Label(bar, textvariable=self.status_var, bg=CARD, fg=GRAY,
                 font=FONT_S, anchor="w").pack(side="left", padx=10)

    # ── LÓGICA ────────────────────────────────────────────
    def _aplicar_filtros(self):
        df = self.df_full.copy()

        # Filtro categoría
        cat = self.cat_var.get()
        if cat != "Todas":
            df = df[df["Label"] == cat]

        # Filtro tipo de piel
        skin_sel = [col for col, var in self.skin_vars.items() if var.get()]
        if skin_sel:
            mask = df[skin_sel].sum(axis=1) > 0
            df = df[mask]

        # Filtro precio
        df = df[df["Price"] <= self.price_var.get()]

        self.df = df
        self._fill_table(self.df)
        self._update_row_count()
        self.status_var.set(
            f"✦  Filtros aplicados  |  {len(self.df)} productos  |  Eli Vázquez")

    def _generar_grafica(self):
        if len(self.df) == 0:
            messagebox.showwarning("Sin datos",
                                   "No hay datos con los filtros actuales. 😕")
            return

        tipo = self.chart_var.get()

        # Limpiar frame de gráfica anterior
        for w in self.chart_frame.winfo_children():
            w.destroy()

        fig, ax = plt.subplots(figsize=(8, 4.8))
        fig.patch.set_facecolor(BG)
        ax.set_facecolor(CARD)
        ax.tick_params(colors=WHITE)
        ax.spines[:].set_color(GRAY)
        ax.yaxis.label.set_color(WHITE)
        ax.xaxis.label.set_color(WHITE)
        ax.title.set_color(PINK_SOFT)

        colors_bar = [ACCENT, "#e85d9b", "#ff85a1", "#c9184a",
                      "#a4133c", "#800f2f"]

        if tipo == "bar_precio":
            data = self.df.groupby("Label")["Price"].mean().sort_values()
            bars = ax.barh(data.index, data.values, color=colors_bar[:len(data)])
            ax.bar_label(bars, fmt="$%.0f", color=WHITE, fontsize=9, padding=3)
            ax.set_title("Precio Promedio por Categoría", fontsize=12, pad=10)
            ax.set_xlabel("Precio ($)")

        elif tipo == "pie_categoria":
            data = self.df["Label"].value_counts()
            wedge_props = {"linewidth": 2, "edgecolor": BG}
            ax.pie(data.values, labels=data.index, autopct="%1.1f%%",
                   colors=colors_bar[:len(data)], wedgeprops=wedge_props,
                   textprops={"color": WHITE, "fontsize": 9})
            ax.set_title("Distribución de Productos por Categoría",
                         fontsize=12, pad=10)

        elif tipo == "bar_marcas":
            data = (self.df.groupby("Brand")["Price"]
                    .mean().sort_values(ascending=False).head(10))
            bars = ax.barh(data.index[::-1], data.values[::-1],
                           color=colors_bar * 2)
            ax.bar_label(bars, fmt="$%.0f", color=WHITE, fontsize=9, padding=3)
            ax.set_title("Top 10 Marcas por Precio Promedio", fontsize=12, pad=10)
            ax.set_xlabel("Precio promedio ($)")

        elif tipo == "hist_rank":
            ax.hist(self.df["Rank"].dropna(), bins=20,
                    color=ACCENT, edgecolor=BG, linewidth=0.5)
            ax.set_title("Distribución del Ranking de Productos",
                         fontsize=12, pad=10)
            ax.set_xlabel("Rank")
            ax.set_ylabel("Frecuencia")

        fig.tight_layout(pad=1.5)
        self.fig = fig

        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        self.canvas = canvas

        self.status_var.set(f"✦  Gráfica generada: {tipo}  |  Eli Vázquez")

    def _exportar_excel(self):
        if len(self.df) == 0:
            messagebox.showwarning("Sin datos",
                                   "No hay datos para exportar. 😕")
            return

        file = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="reporte_glam.xlsx",
            title="Guardar reporte")

        if not file:
            return

        # Confirmar
        ok = messagebox.askyesno(
            "Confirmar exportación",
            f"¿Exportar {len(self.df)} productos a:\n{file}?")
        if not ok:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Reporte Glam"

        # Encabezado decorado
        header_fill = PatternFill("solid", fgColor="FF2D78")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        cols = ["Label", "Brand", "Name", "Price", "Rank",
                "Combination", "Dry", "Normal", "Oily", "Sensitive"]

        for ci, col in enumerate(cols, start=1):
            cell = ws.cell(row=1, column=ci, value=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        # Datos
        row_fill_alt = PatternFill("solid", fgColor="222222")
        for ri, (_, row) in enumerate(self.df[cols].iterrows(), start=2):
            for ci, col in enumerate(cols, start=1):
                c = ws.cell(row=ri, column=ci, value=row[col])
                if ri % 2 == 0:
                    c.fill = row_fill_alt
                c.font = Font(color="F0F0F0", size=10)

        # Autoajustar columnas
        for col_cells in ws.columns:
            length = max(len(str(c.value or "")) for c in col_cells)
            ws.column_dimensions[col_cells[0].column_letter].width = min(length + 4, 40)

        # Si hay gráfica, exportarla como imagen
        if self.fig is not None:
            img_path = file.replace(".xlsx", "_chart.png")
            self.fig.savefig(img_path, facecolor=BG, bbox_inches="tight", dpi=120)
            ws_img = wb.create_sheet("Gráfica")
            img_obj = openpyxl.drawing.image.Image(img_path)
            img_obj.anchor = "A1"
            ws_img.add_image(img_obj)

        wb.save(file)
        messagebox.showinfo("¡Listo! 💅",
                            f"Reporte exportado exitosamente ✦\n{file}")
        self.status_var.set(f"✦  Excel exportado  |  {file}")

    def _about(self):
        win = tk.Toplevel(self)
        win.title("Acerca de")
        win.configure(bg=SURFACE)
        win.resizable(False, False)
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        w, h = 460, 380
        win.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        tk.Label(win, text="✦  GLAM DATA ANALYZER  ✦", bg=SURFACE, fg=ACCENT,
                 font=("Helvetica Neue", 16, "bold")).pack(pady=(20, 4))
        tk.Label(win, text="Ciencia de Datos — Fin de Parcial 2",
                 bg=SURFACE, fg=WHITE, font=FONT_B).pack()
        tk.Label(win, text="Prof. Ángel Suaste", bg=SURFACE, fg=GRAY,
                 font=FONT_S).pack(pady=(2, 12))

        info = """Aplicación para análisis y visualización
de datos de cosméticos (1,472 productos).

✦  Programadora: Eli Vázquez

✦  Funcionalidades:
   • Filtros dinámicos por categoría,
     tipo de piel y precio
   • Tabla interactiva con scroll
   • 4 tipos de gráficas dinámicas
   • Exportación a Excel con estilo

✦  Librerías utilizadas:"""
        tk.Label(win, text=info, bg=SURFACE, fg=WHITE, font=FONT_S,
                 justify="left").pack(padx=24, anchor="w")

        import importlib.metadata as meta
        libs = [("pandas",     pd.__version__),
                ("matplotlib", matplotlib.__version__),
                ("openpyxl",   openpyxl.__version__),
                ("tkinter",    tk.TkVersion)]
        for name, ver in libs:
            tk.Label(win, text=f"     • {name}  v{ver}",
                     bg=SURFACE, fg=PINK_SOFT, font=FONT_S).pack(anchor="w", padx=24)

        tk.Button(win, text="Cerrar", bg=ACCENT, fg=WHITE, relief="flat",
                  cursor="hand2", font=FONT_B, width=14,
                  command=win.destroy).pack(pady=16)

    def _salir(self):
        if messagebox.askyesno("Salir", "¿Segura que quieres cerrar Glam Data? 💔"):
            self.destroy()
            sys.exit(0)


# ══════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = GlamApp()
    app.mainloop()


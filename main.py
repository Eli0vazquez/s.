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
import numpy as np
import os, sys

# Paleta baddie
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

CSV_PATH = os.path.join(os.path.dirname(__file__), "cosmetics.csv")


class SplashScreen(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.overrideredirect(True)
        self.configure(bg=BG)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = 480, 300
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        tk.Label(self, text="✦  GLAM DATA  ✦", bg=BG, fg=ACCENT,
                 font=("Helvetica Neue", 28, "bold")).pack(pady=(50, 4))
        tk.Label(self, text="Cosmetics Analyzer", bg=BG, fg=WHITE,
                 font=("Helvetica Neue", 14)).pack()
        tk.Label(self, text="by Eli Vázquez", bg=BG, fg=PINK_SOFT,
                 font=("Helvetica Neue", 10, "italic")).pack(pady=4)

        self.bar_var = tk.DoubleVar()
        st = ttk.Style(self)
        st.theme_use("default")
        st.configure("Splash.Horizontal.TProgressbar",
                     troughcolor=CARD, background=ACCENT, thickness=6)
        ttk.Progressbar(self, variable=self.bar_var, maximum=100,
                        style="Splash.Horizontal.TProgressbar",
                        length=320).pack(pady=30)

        self.status = tk.Label(self, text="Cargando datos...", bg=BG, fg=GRAY, font=FONT_S)
        self.status.pack()
        self._msgs = [(20, "Cargando CSV..."), (50, "Procesando ingredientes 💅"),
                      (80, "Aplicando blush digital..."), (100, "¡Lista, reina! 👑")]
        self._animate(0)

    def _animate(self, idx):
        if idx < len(self._msgs):
            val, msg = self._msgs[idx]
            self.bar_var.set(val)
            self.status.config(text=msg)
            self.after(500, lambda: self._animate(idx + 1))
        else:
            self.after(400, self.destroy)


class GlamApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.title("✦ Glam Data Analyzer — Eli Vázquez")
        self.configure(bg=BG)
        self.resizable(True, True)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"1150x720+{(sw-1150)//2}+{(sh-720)//2}")
        self.minsize(950, 620)

        self.df_full = pd.read_csv(CSV_PATH)
        self.df = self.df_full.copy()
        self.fig = None

        splash = SplashScreen(self)
        self.wait_window(splash)
        self._build_ui()
        self.deiconify()

    def _btn(self, parent, text, cmd, color):
        return tk.Button(parent, text=text, command=cmd, bg=color, fg=WHITE,
                         relief="flat", font=FONT_B, cursor="hand2",
                         activebackground=ACCENT2, activeforeground=WHITE, pady=7)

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
        tk.Button(hdr, text="Acerca de", bg=ACCENT2, fg=WHITE, relief="flat",
                  cursor="hand2", font=FONT_S, command=self._about).pack(side="right", padx=10, pady=10)
        tk.Button(hdr, text="Salir  ✕", bg="#6b0020", fg=WHITE, relief="flat",
                  cursor="hand2", font=FONT_S, command=self._salir).pack(side="right", padx=4, pady=10)

    def _build_main(self):
        pane = tk.PanedWindow(self, orient="horizontal", bg=BG, sashwidth=4, sashrelief="flat")
        pane.pack(fill="both", expand=True)

        left = tk.Frame(pane, bg=SURFACE, width=280)
        left.pack_propagate(False)
        pane.add(left, minsize=240)

        tk.Label(left, text="FILTROS", bg=SURFACE, fg=ACCENT, font=FONT_H).pack(anchor="w", padx=16, pady=(16, 4))
        tk.Label(left, text="Categoría", bg=SURFACE, fg=WHITE, font=FONT_B).pack(anchor="w", padx=16, pady=(8, 2))

        cats = ["Todas"] + sorted(self.df_full["Label"].unique().tolist())
        self.cat_var = tk.StringVar(value="Todas")
        ttk.Combobox(left, textvariable=self.cat_var, values=cats,
                     state="readonly", width=26).pack(padx=16)

        tk.Label(left, text="Tipo de piel", bg=SURFACE, fg=WHITE, font=FONT_B).pack(anchor="w", padx=16, pady=(10, 2))
        skin_cols = ["Combination", "Dry", "Normal", "Oily", "Sensitive"]
        skin_labels = {"Combination": "Mixta", "Dry": "Seca", "Normal": "Normal",
                       "Oily": "Grasa", "Sensitive": "Sensible"}
        self.skin_vars = {}
        for col in skin_cols:
            v = tk.BooleanVar(value=False)
            self.skin_vars[col] = v
            tk.Checkbutton(left, text=skin_labels[col], variable=v, bg=SURFACE, fg=WHITE,
                           selectcolor=ACCENT, activebackground=SURFACE,
                           font=FONT_S, cursor="hand2").pack(anchor="w", padx=24)

        tk.Label(left, text="Precio máximo ($)", bg=SURFACE, fg=WHITE, font=FONT_B).pack(anchor="w", padx=16, pady=(10, 2))
        self.price_var = tk.IntVar(value=int(self.df_full["Price"].max()))
        tk.Scale(left, from_=0, to=int(self.df_full["Price"].max()), variable=self.price_var,
                 orient="horizontal", bg=SURFACE, fg=WHITE, troughcolor=CARD,
                 highlightthickness=0, sliderrelief="flat", length=240).pack(padx=16)
        tk.Label(left, textvariable=self.price_var, bg=SURFACE, fg=PINK_SOFT, font=FONT_B).pack()

        tk.Frame(left, bg=ACCENT, height=1).pack(fill="x", padx=16, pady=14)
        tk.Label(left, text="GRÁFICAS", bg=SURFACE, fg=ACCENT, font=FONT_H).pack(anchor="w", padx=16, pady=(0, 8))

        charts = [
            ("Precio promedio por categoría 📊", "bar_precio"),
            ("Productos por categoría 🍩",        "pie_categoria"),
            ("Top 10 marcas por precio 💸",        "bar_marcas"),
            ("Distribución de Rank ✨",             "hist_rank"),
            ("Precio vs Rank (correlación) 📉",    "scatter_corr"),
        ]
        self.chart_var = tk.StringVar(value="bar_precio")
        for label, val in charts:
            tk.Radiobutton(left, text=label, variable=self.chart_var, value=val,
                           bg=SURFACE, fg=WHITE, selectcolor=ACCENT,
                           activebackground=SURFACE, font=FONT_S,
                           cursor="hand2").pack(anchor="w", padx=24, pady=1)

        bf = tk.Frame(left, bg=SURFACE)
        bf.pack(pady=14, padx=16, fill="x")
        self._btn(bf, "▶  Aplicar filtros", self._aplicar_filtros, ACCENT).pack(fill="x", pady=3)
        self._btn(bf, "📈  Generar gráfica", self._generar_grafica, "#6200ea").pack(fill="x", pady=3)
        self._btn(bf, "📥  Exportar Excel",  self._exportar_excel,  "#00695c").pack(fill="x", pady=3)

        right = tk.Frame(pane, bg=BG)
        pane.add(right, minsize=600)

        nb = ttk.Notebook(right)
        nb.pack(fill="both", expand=True, padx=8, pady=8)

        st = ttk.Style(self)
        st.theme_use("default")
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=CARD, foreground=WHITE, padding=[12, 6], font=FONT_B)
        st.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", WHITE)])

        tab_data = tk.Frame(nb, bg=BG)
        nb.add(tab_data, text="  Datos  ")
        self._build_table(tab_data)

        self.tab_chart = tk.Frame(nb, bg=BG)
        nb.add(self.tab_chart, text="  Gráfica  ")
        self.chart_frame = tk.Frame(self.tab_chart, bg=BG)
        self.chart_frame.pack(fill="both", expand=True)

        tab_search = tk.Frame(nb, bg=BG)
        nb.add(tab_search, text="  Buscar 🔍  ")
        self._build_search(tab_search)

        tab_comp = tk.Frame(nb, bg=BG)
        nb.add(tab_comp, text="  Comparar ⚖️  ")
        self._build_comparator(tab_comp)

    # ── Tabla principal ───────────────────────────────────
    def _build_table(self, parent):
        cols = ("Label", "Brand", "Name", "Price", "Rank")
        frame = tk.Frame(parent, bg=BG)
        frame.pack(fill="both", expand=True)

        st = ttk.Style()
        st.configure("Glam.Treeview", background=CARD, fieldbackground=CARD,
                     foreground=WHITE, rowheight=24, font=FONT_S)
        st.configure("Glam.Treeview.Heading", background=ACCENT,
                     foreground=WHITE, font=FONT_B, relief="flat")
        st.map("Glam.Treeview", background=[("selected", ACCENT2)])

        self.tree = ttk.Treeview(frame, columns=cols, show="headings", style="Glam.Treeview")
        for c, w in zip(cols, [110, 140, 260, 70, 70]):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="w")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self._fill_table(self.df)
        self.row_lbl = tk.Label(parent, text="", bg=BG, fg=GRAY, font=FONT_S, anchor="e")
        self.row_lbl.pack(anchor="e", padx=8)
        self._update_row_count()

    def _fill_table(self, df):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for _, row in df.iterrows():
            self.tree.insert("", "end", values=(row["Label"], row["Brand"],
                             row["Name"], f"${row['Price']}", round(row["Rank"], 2)))

    def _update_row_count(self):
        self.row_lbl.config(text=f"{len(self.df)} productos encontrados")

    def _build_statusbar(self):
        bar = tk.Frame(self, bg=CARD, height=26)
        bar.pack(fill="x", side="bottom")
        bar.pack_propagate(False)
        self.status_var = tk.StringVar(
            value=f"✦  Glam Data Analyzer  |  {len(self.df_full)} registros  |  Eli Vázquez")
        tk.Label(bar, textvariable=self.status_var, bg=CARD, fg=GRAY,
                 font=FONT_S, anchor="w").pack(side="left", padx=10)

    # ── Buscador ──────────────────────────────────────────
    def _build_search(self, parent):
        top = tk.Frame(parent, bg=SURFACE)
        top.pack(fill="x", padx=12, pady=10)
        tk.Label(top, text="Buscar por nombre, marca o ingrediente:",
                 bg=SURFACE, fg=WHITE, font=FONT_B).pack(anchor="w", pady=(6, 4))

        row = tk.Frame(top, bg=SURFACE)
        row.pack(fill="x")
        self.search_var = tk.StringVar()
        entry = tk.Entry(row, textvariable=self.search_var, bg=CARD, fg=WHITE,
                         insertbackground=WHITE, relief="flat", font=FONT_B)
        entry.pack(side="left", fill="x", expand=True, ipady=6, padx=(0, 8))
        entry.bind("<Return>", lambda e: self._do_search())
        self._btn(row, "Buscar",  self._do_search,    ACCENT).pack(side="left")
        self._btn(row, "Limpiar", self._clear_search, GRAY  ).pack(side="left", padx=(6, 0))

        res = tk.Frame(parent, bg=BG)
        res.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        st = ttk.Style()
        st.configure("Search.Treeview", background=CARD, fieldbackground=CARD,
                     foreground=WHITE, rowheight=24, font=FONT_S)
        st.configure("Search.Treeview.Heading", background="#6200ea",
                     foreground=WHITE, font=FONT_B, relief="flat")
        st.map("Search.Treeview", background=[("selected", ACCENT2)])

        cols = ("Label", "Brand", "Name", "Price", "Rank")
        self.search_tree = ttk.Treeview(res, columns=cols, show="headings",
                                        style="Search.Treeview")
        for c, w in zip(cols, [110, 140, 300, 70, 70]):
            self.search_tree.heading(c, text=c)
            self.search_tree.column(c, width=w, anchor="w")
        vsb2 = ttk.Scrollbar(res, orient="vertical", command=self.search_tree.yview)
        self.search_tree.configure(yscrollcommand=vsb2.set)
        self.search_tree.grid(row=0, column=0, sticky="nsew")
        vsb2.grid(row=0, column=1, sticky="ns")
        res.rowconfigure(0, weight=1)
        res.columnconfigure(0, weight=1)

        self.search_lbl = tk.Label(parent, text="Escribe algo para buscar ✦",
                                   bg=BG, fg=GRAY, font=FONT_S)
        self.search_lbl.pack(anchor="e", padx=12)

    def _do_search(self):
        q = self.search_var.get().strip().lower()
        if not q:
            return
        mask = (self.df_full["Name"].str.lower().str.contains(q, na=False) |
                self.df_full["Ingredients"].str.lower().str.contains(q, na=False) |
                self.df_full["Brand"].str.lower().str.contains(q, na=False))
        results = self.df_full[mask]
        for item in self.search_tree.get_children():
            self.search_tree.delete(item)
        for _, row in results.iterrows():
            self.search_tree.insert("", "end", values=(row["Label"], row["Brand"],
                                    row["Name"], f"${row['Price']}", round(row["Rank"], 2)))
        self.search_lbl.config(text=f"{len(results)} resultados para '{q}'")
        self.status_var.set(f"✦  Búsqueda: '{q}'  |  {len(results)} resultados  |  Eli Vázquez")

    def _clear_search(self):
        self.search_var.set("")
        for item in self.search_tree.get_children():
            self.search_tree.delete(item)
        self.search_lbl.config(text="Escribe algo para buscar ✦")

    # ── Comparador ────────────────────────────────────────
    def _build_comparator(self, parent):
        tk.Label(parent, text="Selecciona dos productos para comparar",
                 bg=BG, fg=PINK_SOFT, font=FONT_H).pack(pady=(12, 4))

        sel = tk.Frame(parent, bg=BG)
        sel.pack(fill="x", padx=12, pady=6)

        for side in ("a", "b"):
            label = "Producto A" if side == "a" else "Producto B"
            col = tk.Frame(sel, bg=SURFACE)
            col.pack(side="left", fill="both", expand=True, padx=(0, 6) if side == "a" else (6, 0))
            tk.Label(col, text=label, bg=SURFACE, fg=ACCENT, font=FONT_H).pack(pady=(8, 4))
            sv = tk.StringVar()
            if side == "a":
                self.comp_search_a = sv
            else:
                self.comp_search_b = sv
            e = tk.Entry(col, textvariable=sv, bg=CARD, fg=WHITE,
                         insertbackground=WHITE, relief="flat", font=FONT_S)
            e.pack(fill="x", padx=8, ipady=5)
            lb = tk.Listbox(col, bg=CARD, fg=WHITE, selectbackground=ACCENT,
                            font=FONT_S, height=8, relief="flat")
            lb.pack(fill="both", expand=True, padx=8, pady=4)
            if side == "a":
                self.comp_list_a = lb
                e.bind("<KeyRelease>", lambda ev: self._filter_comp("a"))
            else:
                self.comp_list_b = lb
                e.bind("<KeyRelease>", lambda ev: self._filter_comp("b"))

        self._all_names = self.df_full["Name"].tolist()
        self._refresh_lb(self.comp_list_a, self._all_names)
        self._refresh_lb(self.comp_list_b, self._all_names)

        self._btn(parent, "⚖️  Comparar productos", self._do_compare, ACCENT).pack(pady=8)

        self.comp_result = tk.Frame(parent, bg=BG)
        self.comp_result.pack(fill="both", expand=True, padx=12, pady=4)

    def _refresh_lb(self, lb, names):
        lb.delete(0, "end")
        for n in names:
            lb.insert("end", n)

    def _filter_comp(self, side):
        q  = (self.comp_search_a if side == "a" else self.comp_search_b).get().lower()
        lb = self.comp_list_a if side == "a" else self.comp_list_b
        self._refresh_lb(lb, [n for n in self._all_names if q in n.lower()])

    def _do_compare(self):
        sa = self.comp_list_a.curselection()
        sb = self.comp_list_b.curselection()
        if not sa or not sb:
            messagebox.showwarning("Selección incompleta",
                                   "Selecciona un producto en cada lista. 💄")
            return
        name_a = self.comp_list_a.get(sa[0])
        name_b = self.comp_list_b.get(sb[0])
        row_a  = self.df_full[self.df_full["Name"] == name_a].iloc[0]
        row_b  = self.df_full[self.df_full["Name"] == name_b].iloc[0]

        for w in self.comp_result.winfo_children():
            w.destroy()

        fields = [("Categoría","Label"),("Marca","Brand"),("Precio","Price"),
                  ("Rank","Rank"),("Mixta","Combination"),("Seca","Dry"),
                  ("Normal","Normal"),("Grasa","Oily"),("Sensible","Sensitive")]

        hdr = tk.Frame(self.comp_result, bg=CARD)
        hdr.pack(fill="x", pady=(0, 2))
        tk.Label(hdr, text="Campo",     bg=CARD, fg=ACCENT,    font=FONT_B, width=12).grid(row=0, column=0, padx=6, pady=4)
        tk.Label(hdr, text=name_a[:32], bg=CARD, fg=PINK_SOFT, font=FONT_B).grid(row=0, column=1, padx=6, sticky="w")
        tk.Label(hdr, text=name_b[:32], bg=CARD, fg=WHITE,     font=FONT_B).grid(row=0, column=2, padx=6, sticky="w")

        for i, (label, col) in enumerate(fields):
            bg = CARD if i % 2 == 0 else SURFACE
            rf = tk.Frame(self.comp_result, bg=bg)
            rf.pack(fill="x")
            va, vb = row_a[col], row_b[col]
            if col == "Price":
                da, db = f"${va}", f"${vb}"
            elif col in ("Combination","Dry","Normal","Oily","Sensitive"):
                da, db = ("Si" if va == 1 else "No"), ("Si" if vb == 1 else "No")
            else:
                fmt = lambda v: str(round(v, 2)) if isinstance(v, float) else str(v)
                da, db = fmt(va), fmt(vb)
            tk.Label(rf, text=label, bg=bg, fg=GRAY,     font=FONT_S, width=12, anchor="w").grid(row=0, column=0, padx=8, pady=3, sticky="w")
            tk.Label(rf, text=da,    bg=bg, fg=PINK_SOFT, font=FONT_S).grid(row=0, column=1, padx=8, sticky="w")
            tk.Label(rf, text=db,    bg=bg, fg=WHITE,      font=FONT_S).grid(row=0, column=2, padx=8, sticky="w")

        self.status_var.set(f"✦  Comparando: {name_a[:20]}  vs  {name_b[:20]}  |  Eli Vázquez")

    # ── Filtros ───────────────────────────────────────────
    def _aplicar_filtros(self):
        df = self.df_full.copy()
        cat = self.cat_var.get()
        if cat != "Todas":
            df = df[df["Label"] == cat]
        skin_sel = [c for c, v in self.skin_vars.items() if v.get()]
        if skin_sel:
            df = df[df[skin_sel].sum(axis=1) > 0]
        df = df[df["Price"] <= self.price_var.get()]
        self.df = df
        self._fill_table(self.df)
        self._update_row_count()
        self.status_var.set(f"✦  Filtros aplicados  |  {len(self.df)} productos  |  Eli Vázquez")

    # ── Gráficas ──────────────────────────────────────────
    def _generar_grafica(self):
        if len(self.df) == 0:
            messagebox.showwarning("Sin datos", "No hay datos con los filtros actuales.")
            return
        tipo = self.chart_var.get()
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
        cb = [ACCENT, "#e85d9b", "#ff85a1", "#c9184a", "#a4133c", "#800f2f"]

        if tipo == "bar_precio":
            data = self.df.groupby("Label")["Price"].mean().sort_values()
            bars = ax.barh(data.index, data.values, color=cb[:len(data)])
            ax.bar_label(bars, fmt="$%.0f", color=WHITE, fontsize=9, padding=3)
            ax.set_title("Precio Promedio por Categoría", fontsize=12, pad=10)
            ax.set_xlabel("Precio ($)")

        elif tipo == "pie_categoria":
            data = self.df["Label"].value_counts()
            ax.pie(data.values, labels=data.index, autopct="%1.1f%%",
                   colors=cb[:len(data)], wedgeprops={"linewidth": 2, "edgecolor": BG},
                   textprops={"color": WHITE, "fontsize": 9})
            ax.set_title("Distribución de Productos por Categoría", fontsize=12, pad=10)

        elif tipo == "bar_marcas":
            data = self.df.groupby("Brand")["Price"].mean().sort_values(ascending=False).head(10)
            bars = ax.barh(data.index[::-1], data.values[::-1], color=cb * 2)
            ax.bar_label(bars, fmt="$%.0f", color=WHITE, fontsize=9, padding=3)
            ax.set_title("Top 10 Marcas por Precio Promedio", fontsize=12, pad=10)
            ax.set_xlabel("Precio promedio ($)")

        elif tipo == "hist_rank":
            ax.hist(self.df["Rank"].dropna(), bins=20, color=ACCENT,
                    edgecolor=BG, linewidth=0.5)
            ax.set_title("Distribución del Ranking de Productos", fontsize=12, pad=10)
            ax.set_xlabel("Rank")
            ax.set_ylabel("Frecuencia")

        elif tipo == "scatter_corr":
            clean = self.df[["Price", "Rank"]].dropna()
            ax.scatter(clean["Price"], clean["Rank"], color=ACCENT,
                       alpha=0.5, s=18, edgecolors="none")
            p, z = clean["Price"].values, clean["Rank"].values
            m, b = np.polyfit(p, z, 1)
            xs = np.linspace(p.min(), p.max(), 100)
            ax.plot(xs, m * xs + b, color=PINK_SOFT, linewidth=1.5,
                    linestyle="--", label="Tendencia")
            corr = clean["Price"].corr(clean["Rank"])
            ax.set_title(f"Precio vs Rank  (r = {corr:.2f})", fontsize=12, pad=10)
            ax.set_xlabel("Precio ($)")
            ax.set_ylabel("Rank")
            ax.legend(facecolor=CARD, labelcolor=WHITE, fontsize=8)

        fig.tight_layout(pad=1.5)
        self.fig = fig
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        self.status_var.set(f"✦  Gráfica: {tipo}  |  Eli Vázquez")

    # ── Exportar Excel ────────────────────────────────────
    def _exportar_excel(self):
        if len(self.df) == 0:
            messagebox.showwarning("Sin datos", "No hay datos para exportar.")
            return
        file = filedialog.asksaveasfilename(defaultextension=".xlsx",
               filetypes=[("Excel", "*.xlsx")], initialfile="reporte_glam.xlsx",
               title="Guardar reporte")
        if not file:
            return
        if not messagebox.askyesno("Confirmar", f"¿Exportar {len(self.df)} productos a:\n{file}?"):
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Reporte Glam"
        hf = PatternFill("solid", fgColor="FF2D78")
        cols = ["Label","Brand","Name","Price","Rank","Combination","Dry","Normal","Oily","Sensitive"]
        for ci, col in enumerate(cols, 1):
            c = ws.cell(row=1, column=ci, value=col)
            c.fill = hf
            c.font = Font(bold=True, color="FFFFFF", size=11)
            c.alignment = Alignment(horizontal="center")

        af = PatternFill("solid", fgColor="222222")
        for ri, (_, row) in enumerate(self.df[cols].iterrows(), 2):
            for ci, col in enumerate(cols, 1):
                c = ws.cell(row=ri, column=ci, value=row[col])
                if ri % 2 == 0:
                    c.fill = af
                c.font = Font(color="F0F0F0", size=10)

        for cc in ws.columns:
            ws.column_dimensions[cc[0].column_letter].width = min(
                max(len(str(c.value or "")) for c in cc) + 4, 40)

        if self.fig:
            img_path = file.replace(".xlsx", "_chart.png")
            self.fig.savefig(img_path, facecolor=BG, bbox_inches="tight", dpi=120)
            ws2 = wb.create_sheet("Grafica")
            img = openpyxl.drawing.image.Image(img_path)
            img.anchor = "A1"
            ws2.add_image(img)

        wb.save(file)
        messagebox.showinfo("¡Listo! 💅", f"Reporte exportado ✦\n{file}")
        self.status_var.set(f"✦  Excel exportado  |  {file}")

    # ── Acerca de ─────────────────────────────────────────
    def _about(self):
        win = tk.Toplevel(self)
        win.title("Acerca de")
        win.configure(bg=SURFACE)
        win.resizable(False, False)
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"480x440+{(sw-480)//2}+{(sh-440)//2}")

        tk.Label(win, text="✦  GLAM DATA ANALYZER  ✦", bg=SURFACE, fg=ACCENT,
                 font=("Helvetica Neue", 16, "bold")).pack(pady=(20, 4))
        tk.Label(win, text="Ciencia de Datos - Fin de Parcial 2",
                 bg=SURFACE, fg=WHITE, font=FONT_B).pack()
        tk.Label(win, text="Prof. Angel Suaste", bg=SURFACE, fg=GRAY,
                 font=FONT_S).pack(pady=(2, 12))

        info = ("Aplicacion para analisis y visualizacion\n"
                "de datos de cosmeticos (1,472 productos).\n\n"
                "Programadora: Eli Vazquez\n\n"
                "Funcionalidades:\n"
                "  Filtros por categoria, piel y precio\n"
                "  Tabla interactiva con scroll\n"
                "  5 graficas dinamicas incl. correlacion\n"
                "  Buscador por nombre, marca e ingrediente\n"
                "  Comparador de productos lado a lado\n"
                "  Exportacion a Excel con estilo\n\n"
                "Librerias utilizadas:")
        tk.Label(win, text=info, bg=SURFACE, fg=WHITE, font=FONT_S,
                 justify="left").pack(padx=24, anchor="w")

        for name, ver in [("pandas", pd.__version__), ("matplotlib", matplotlib.__version__),
                          ("numpy", np.__version__), ("openpyxl", openpyxl.__version__),
                          ("tkinter", str(tk.TkVersion))]:
            tk.Label(win, text=f"     - {name}  v{ver}",
                     bg=SURFACE, fg=PINK_SOFT, font=FONT_S).pack(anchor="w", padx=24)

        tk.Button(win, text="Cerrar", bg=ACCENT, fg=WHITE, relief="flat",
                  cursor="hand2", font=FONT_B, width=14,
                  command=win.destroy).pack(pady=14)

    def _salir(self):
        if messagebox.askyesno("Salir", "¿Segura que quieres cerrar Glam Data? 💔"):
            self.destroy()
            sys.exit(0)


if __name__ == "__main__":
    app = GlamApp()
    app.mainloop()
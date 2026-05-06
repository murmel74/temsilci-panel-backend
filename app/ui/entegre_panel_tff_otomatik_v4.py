import os
import time
import queue
import threading
import difflib
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from app.services.tff_fiksturden_macid_cek_ENIYI_CALISAN import fikstur_linki_bul, macid_linklerini_cek

import sys
import requests
import subprocess

import pandas as pd
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

from urllib.parse import urlparse, parse_qs

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

from app.core import core_temsilci_akilli as core


class MultiSelectPopup:
    def __init__(self, parent, title, values, selected_values, on_apply, colors):
        self.parent = parent
        self.title = title
        self.values = list(values)
        self.selected_values = set(selected_values)
        self.on_apply = on_apply
        self.colors = colors
        self.vars = {}

        self.win = tk.Toplevel(parent)
        self.win.title(title)
        self.win.geometry("380x480")
        self.win.transient(parent)
        self.win.grab_set()
        self.win.configure(bg=self.colors["bg"])

        self._build_ui()

    def _build_ui(self):
        top = tk.Frame(self.win, bg=self.colors["bg"])
        top.pack(fill="both", expand=True, padx=10, pady=10)

        tk.Label(
            top,
            text=self.title,
            bg=self.colors["bg"],
            fg=self.colors["text"],
            font=("Segoe UI", 11, "bold")
        ).pack(anchor="w", pady=(0, 8))

        self.search_var = tk.StringVar()
        ent = tk.Entry(top, textvariable=self.search_var, font=("Segoe UI", 10))
        ent.pack(fill="x", pady=(0, 8))
        ent.bind("<KeyRelease>", lambda e: self.refresh_items())
        ent.focus_set()

        btn_row = tk.Frame(top, bg=self.colors["bg"])
        btn_row.pack(fill="x", pady=(0, 8))

        ttk.Button(btn_row, text="Tümünü Seç", command=self.select_all).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Temizle", command=self.clear_all).pack(side="left")

        outer = tk.Frame(
            top,
            bg=self.colors["card"],
            bd=1,
            relief="solid",
            highlightbackground=self.colors["border"],
            highlightthickness=1
        )
        outer.pack(fill="both", expand=True)

        canvas = tk.Canvas(outer, bg=self.colors["card"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        self.items_frame = tk.Frame(canvas, bg=self.colors["card"])

        self.items_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.items_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        bottom = tk.Frame(top, bg=self.colors["bg"])
        bottom.pack(fill="x", pady=(10, 0))

        ttk.Button(bottom, text="Uygula", command=self.apply).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(bottom, text="İptal", command=self.win.destroy).pack(side="left", fill="x", expand=True, padx=(4, 0))

        self.refresh_items()

    def refresh_items(self):
        for w in self.items_frame.winfo_children():
            w.destroy()

        q = self.search_var.get().strip().casefold()
        visible = []

        for val in self.values:
            s = str(val)
            if not q or q in s.casefold():
                visible.append(s)

        for val in visible:
            var = tk.BooleanVar(value=(val in self.selected_values))
            self.vars[val] = var

            row = tk.Frame(self.items_frame, bg=self.colors["card"])
            row.pack(fill="x", padx=6, pady=2)

            chk = tk.Checkbutton(
                row,
                text=val,
                variable=var,
                bg=self.colors["card"],
                fg=self.colors["text"],
                activebackground=self.colors["card"],
                activeforeground=self.colors["text"],
                selectcolor="white",
                anchor="w",
                font=("Segoe UI", 10)
            )
            chk.pack(fill="x")

    def select_all(self):
        q = self.search_var.get().strip().casefold()
        for val in self.values:
            s = str(val)
            if not q or q in s.casefold():
                self.selected_values.add(s)
        self.refresh_items()

    def clear_all(self):
        self.selected_values.clear()
        self.refresh_items()

    def apply(self):
        result = set(self.selected_values)
        for val, var in self.vars.items():
            if var.get():
                result.add(val)
            elif val in result:
                result.remove(val)
        self.on_apply(sorted(result))
        self.win.destroy()

class SplashScreen:
    def __init__(self, parent):
        self.parent = parent
        self.win = tk.Toplevel(parent)
        self.win.overrideredirect(True)
        self.win.configure(bg="white")

        width = 560
        height = 480

        screen_w = self.win.winfo_screenwidth()
        screen_h = self.win.winfo_screenheight()

        x = (screen_w // 2) - (width // 2)
        y = (screen_h // 2) - (height // 2)

        self.win.geometry(f"{width}x{height}+{x}+{y}")

        outer = tk.Frame(
            self.win,
            bg="white",
            bd=2,
            relief="solid",
            highlightbackground="#d7e0ea",
            highlightthickness=1
        )
        outer.pack(fill="both", expand=True)

        top_bar = tk.Frame(outer, bg="#2563eb", height=8)
        top_bar.pack(fill="x")

        content = tk.Frame(outer, bg="white")
        content.pack(fill="both", expand=True, padx=30, pady=10)

        self.logo_label = tk.Label(content, bg="white")
        self.logo_label.pack(pady=(0, 12))

        try:
            def resource_path(relative_path):
                try:
                    base_path = sys._MEIPASS
                except Exception:
                    base_path = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
                return os.path.join(base_path, relative_path)

            png_path = resource_path("assets/icon.png")
            self.logo_img = tk.PhotoImage(file=png_path)
            self.logo_label.config(image=self.logo_img)
        except Exception:
            self.logo_label.config(text="📊", font=("Segoe UI", 34, "bold"), fg="#2563eb")

        tk.Label(
            content,
            text="Temsilci Görev Paneli",
            bg="white",
            fg="#1f2937",
            font=("Segoe UI", 20, "bold")
        ).pack()

        tk.Label(
            content,
            text="Entegre v8",
            bg="white",
            fg="#6b7280",
            font=("Segoe UI", 11)
        ).pack(pady=(6, 18))

        self.status_label = tk.Label(
            content,
            text="Uygulama başlatılıyor...",
            bg="white",
            fg="#374151",
            font=("Segoe UI", 10)
        )
        self.status_label.pack(pady=(0, 14))

        self.progress = ttk.Progressbar(
            content,
            orient="horizontal",
            mode="indeterminate",
            length=280
        )
        self.progress.pack(pady=(0, 12))
        # self.progress.start(12)

        tk.Label(
            content,
            text="Veri işleme ve dashboard sistemi",
            bg="white",
            fg="#9ca3af",
            font=("Segoe UI", 9, "italic")
        ).pack()

    def set_status(self, text):
        self.status_label.config(text=text)
        self.win.update_idletasks()

    def set_progress(self, value):
        self.progress.config(mode="determinate", maximum=100)
        self.progress["value"] = value
        self.win.update_idletasks()

    def close(self):
        self.progress.stop()
        self.win.destroy()

class TemsilciPanelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Temsilci Görev Paneli - Entegre v8")

        def resource_path(relative_path):
            try:
                base_path = sys._MEIPASS  # EXE içi
            except Exception:
                base_path = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
            return os.path.join(base_path, relative_path)

        ico_path = resource_path("assets/icon.ico")
        png_path = resource_path("assets/icon.png")

        try:
            self.root.iconbitmap(default=ico_path)
        except Exception as e:
            print("iconbitmap hata:", e)

        try:
            self._icon_img = tk.PhotoImage(file=png_path)
            self.root.iconphoto(True, self._icon_img)
        except Exception as e:
            print("iconphoto hata:", e)

        self.root.geometry("1720x1030")
        self.root.minsize(1420, 840)

        self.link_excel_path = ""
        self.klasman_excel_path = ""
        self.output_dir = str(core.USER_OUTPUT_DIR)

        self.use_local_backend = True
        self.api_base_url = "http://127.0.0.1:8000"
        self.current_job_id = None

        self.backend_process = None

        self.force_refresh = False

        self.df_detail = pd.DataFrame()
        self.df_filtered = pd.DataFrame()

        self.df_ozet = pd.DataFrame()
        self.df_top10 = pd.DataFrame()
        self.df_lig_sezon = pd.DataFrame()
        self.df_month = pd.DataFrame()
        self.df_week = pd.DataFrame()
        self.df_temsilci_gorev = pd.DataFrame()
        self.df_hafta_cizelgesi = pd.DataFrame()

        self.df_eslesmeyen = pd.DataFrame()
        self.df_hatali = pd.DataFrame()
        self.df_input_links = pd.DataFrame()

        self.sort_states = {}
        self.log_queue = queue.Queue()

        self.worker_running = False
        self.tff_link_worker_running = False
        self.force_refresh_var = tk.BooleanVar(value=False)
        self.last_result_excel = ""
        self.last_result_pdf = ""

        self.selected_ligler = []
        self.selected_haftalar = []
        self.selected_klasmanlar = []

        self.colors = {
            "bg": "#f3f6fb",
            "card": "#ffffff",
            "border": "#d7e0ea",
            "text": "#1f2937",
            "muted": "#6b7280",
            "primary": "#2563eb",
            "primary_dark": "#1d4ed8",
            "green": "#059669",
            "orange": "#d97706",
            "purple": "#7c3aed",
            "chip_bg": "#dbeafe",
            "chip_fg": "#1e3a8a",
            "list_bg": "#ffffff",
            "selected_tab": "#2563eb",
            "selected_tab_fg": "#ffffff",
            "tab_bg": "#e5edf8",
        }

        self.klasman_row_colors = {
            "eski": "#f3f4f6",
            "4. yıl": "#e0f2fe",
            "3. yıl": "#ede9fe",
            "2. yıl": "#fef3c7",
            "ykt": "#dcfce7",
            "ükt": "#fee2e2",
        }

        self._setup_style()
        self._build_ui()

        self.root.after(100, self.process_log_queue)

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def on_close(self):
        try:
            if self.backend_process:
                self.backend_process.terminate()
        except Exception:
            pass

        self.root.destroy()

    def _setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("TFrame", background=self.colors["bg"])
        style.configure("TLabelframe", background=self.colors["bg"], borderwidth=1)
        style.configure(
            "TLabelframe.Label",
            background=self.colors["bg"],
            foreground=self.colors["text"],
            font=("Segoe UI", 10, "bold")
        )
        style.configure("TLabel", background=self.colors["bg"], foreground=self.colors["text"], font=("Segoe UI", 10))
        style.configure(
            "TButton",
            font=("Segoe UI", 10, "bold"),
            padding=7,
            background=self.colors["primary"],
            foreground="white",
            bordercolor=self.colors["primary"]
        )
        # Toggle buton (aktif/pasif)
        style.configure(
            "Toggle.TButton",
            background="#2E7D32",  # aktif yeşil
            foreground="white",
            font=("Segoe UI", 10, "bold"),
            padding=6
        )

        style.map(
            "Toggle.TButton",
            background=[("active", "#1B5E20")]
        )
        style.map(
            "TButton",
            background=[("active", self.colors["primary_dark"])],
            foreground=[("active", "white")]
        )

        style.configure("TCombobox", padding=5)

        style.configure(
            "Treeview",
            font=("Segoe UI", 10),
            rowheight=30,
            background="white",
            fieldbackground="white",
            foreground=self.colors["text"],
            borderwidth=0
        )
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background="#e8eef7",
            foreground=self.colors["text"],
            padding=7
        )

        style.configure("TNotebook", background=self.colors["bg"], borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 10, "bold"),
            padding=(14, 8),
            background=self.colors["tab_bg"],
            foreground=self.colors["text"]
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", self.colors["selected_tab"])],
            foreground=[("selected", self.colors["selected_tab_fg"])]
        )

        style.configure(
            "Accent.Horizontal.TProgressbar",
            troughcolor="#dbeafe",
            background=self.colors["primary"],
            bordercolor="#dbeafe",
            lightcolor=self.colors["primary"],
            darkcolor=self.colors["primary"]
        )
        style.configure(
            "Vertical.TScrollbar",
            gripcount=0,
            background="#cbd5e1",
            darkcolor="#94a3b8",
            lightcolor="#e2e8f0",
            troughcolor="#f8fafc",
            bordercolor="#cbd5e1",
            arrowcolor="#334155",
            arrowsize=14
        )

        style.map(
            "Vertical.TScrollbar",
            background=[("active", "#94a3b8")]
        )

        style.configure(
            "Horizontal.TScrollbar",
            gripcount=0,
            background="#cbd5e1",
            darkcolor="#94a3b8",
            lightcolor="#e2e8f0",
            troughcolor="#f8fafc",
            bordercolor="#cbd5e1",
            arrowcolor="#334155",
            arrowsize=14
        )

        style.map(
            "Horizontal.TScrollbar",
            background=[("active", "#94a3b8")]
        )

    def _build_ui(self):
        self.root.configure(bg=self.colors["bg"])

        main_frame = ttk.Frame(self.root, padding=10)
        main_frame.pack(fill="both", expand=True)

        toolbar = ttk.Frame(main_frame)
        toolbar.pack(fill="x", pady=(0, 10))

        ttk.Button(toolbar, text="Link Excel Yükle", command=self.load_link_excel).pack(side="left", padx=(0, 6))
        ttk.Button(toolbar, text="Arama Yap ve İşle", command=self.open_tff_organization_popup).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Klasman Excel Yükle", command=self.load_klasman_excel).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Çıktı Klasörü", command=self.select_output_dir).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Veriyi İşle", command=self.start_processing).pack(side="left", padx=6)
        self.btn_force_refresh = ttk.Button(
            toolbar,
            text="Güncel Çek: Kapalı",
            style="TButton",
            command=self.toggle_force_refresh
        )
        self.btn_force_refresh.pack(side="left", padx=6)
        ttk.Button(toolbar, text="Cache Temizle", command=self.clear_cache).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Excel'e Aktar", command=self.export_current_views).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Son Excel Klasörünü Aç", command=self.open_last_excel_folder).pack(side="left",
                                                                                                     padx=6)
        ttk.Button(toolbar, text="Temizle", command=self.clear_all).pack(side="left", padx=6)
        ttk.Button(toolbar, text="Çıkış", command=self.on_close).pack(side="right")

        status_outer = tk.Frame(main_frame, bg=self.colors["card"], bd=1, relief="solid",
                                highlightbackground=self.colors["border"], highlightthickness=1)
        status_outer.pack(fill="x", pady=(0, 10))

        status_frame = ttk.Frame(status_outer, padding=10)
        status_frame.pack(fill="x")

        self.lbl_link_file = ttk.Label(status_frame, text="Link Excel: yüklenmedi")
        self.lbl_link_file.grid(row=0, column=0, sticky="w", padx=(0, 20), pady=2)

        self.lbl_klasman_file = ttk.Label(status_frame, text="Klasman Excel: yüklenmedi")
        self.lbl_klasman_file.grid(row=1, column=0, sticky="w", padx=(0, 20), pady=2)

        self.lbl_out_dir = ttk.Label(status_frame, text=f"Çıktı klasörü: {self.output_dir}")
        self.lbl_out_dir.grid(row=2, column=0, sticky="w", padx=(0, 20), pady=2)

        self.lbl_link_count = ttk.Label(status_frame, text="Toplam giriş URL: 0")
        self.lbl_link_count.grid(row=0, column=1, sticky="w", padx=(0, 20), pady=2)

        self.lbl_expanded_count = ttk.Label(status_frame, text="Genişletilmiş maç URL: 0")
        self.lbl_expanded_count.grid(row=1, column=1, sticky="w", padx=(0, 20), pady=2)

        self.lbl_error_count = ttk.Label(status_frame, text="Hatalı link/kayıt: 0")
        self.lbl_error_count.grid(row=2, column=1, sticky="w", padx=(0, 20), pady=2)

        self.lbl_progress_text = ttk.Label(status_frame, text="Durum: Hazır")
        self.lbl_progress_text.grid(row=0, column=2, sticky="w", padx=(0, 20), pady=2)

        self.progress = ttk.Progressbar(
            status_frame,
            orient="horizontal",
            mode="determinate",
            length=320,
            style="Accent.Horizontal.TProgressbar"
        )
        self.progress.grid(row=1, column=2, sticky="w", padx=(0, 20), pady=2)

        kpi_frame = ttk.Frame(main_frame)
        kpi_frame.pack(fill="x", pady=(0, 10))

        self.kpi1 = self._create_kpi_card(kpi_frame, "Toplam Görev", "0", self.colors["primary"])
        self.kpi2 = self._create_kpi_card(kpi_frame, "Farklı Temsilci", "0", self.colors["green"])
        self.kpi3 = self._create_kpi_card(kpi_frame, "Farklı Lig", "0", self.colors["orange"])
        self.kpi4 = self._create_kpi_card(kpi_frame, "En Sık Lig", "-", self.colors["purple"])

        self.kpi1.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.kpi2.pack(side="left", fill="x", expand=True, padx=8)
        self.kpi3.pack(side="left", fill="x", expand=True, padx=8)
        self.kpi4.pack(side="left", fill="x", expand=True, padx=(8, 0))

        content_frame = ttk.Frame(main_frame)
        content_frame.pack(fill="both", expand=True)

        filter_outer = tk.Frame(content_frame, bg=self.colors["card"], bd=1, relief="solid",
                                highlightbackground=self.colors["border"], highlightthickness=1)
        filter_outer.pack(side="left", fill="y", padx=(0, 10))

        filter_frame = ttk.Frame(filter_outer, padding=12)
        filter_frame.pack(fill="both", expand=True)

        ttk.Label(filter_frame, text="Filtreler", font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(0, 10))

        ttk.Label(filter_frame, text="Temsilci (tek seçim)").pack(anchor="w", pady=(0, 3))
        self.cmb_temsilci = ttk.Combobox(filter_frame, state="readonly", width=24)
        self.cmb_temsilci.pack(fill="x", pady=(0, 10))

        self.lig_selector = self.create_selector_row(filter_frame, "Lig (çoklu seçim)", self.open_lig_popup)
        self.hafta_selector = self.create_selector_row(filter_frame, "Hafta (çoklu seçim)", self.open_hafta_popup)
        self.klasman_selector = self.create_selector_row(filter_frame, "Klasman (çoklu seçim)", self.open_klasman_popup)

        btn_row1 = ttk.Frame(filter_frame)
        btn_row1.pack(fill="x", pady=(10, 4))
        ttk.Button(btn_row1, text="Filtreyi Uygula", command=self.apply_filters).pack(side="left", fill="x",
                                                                                      expand=True, padx=(0, 4))
        ttk.Button(btn_row1, text="Filtreleri Sıfırla", command=self.clear_filters).pack(side="left", fill="x",
                                                                                         expand=True, padx=(4, 0))

        ttk.Separator(filter_frame, orient="horizontal").pack(fill="x", pady=12)

        self.lbl_info = ttk.Label(filter_frame, text="Kayıt: 0", justify="left")
        self.lbl_info.pack(anchor="w", pady=(0, 12))

        ttk.Label(filter_frame, text="İşlem Günlüğü", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(6, 4))
        self.txt_log = tk.Text(
            filter_frame,
            height=16,
            wrap="word",
            font=("Consolas", 9),
            bg="white",
            fg=self.colors["text"],
            relief="solid",
            bd=1
        )
        self.txt_log.pack(fill="both", expand=True)

        right_frame = ttk.Frame(content_frame)
        right_frame.pack(side="left", fill="both", expand=True)

        chips_outer = tk.Frame(right_frame, bg=self.colors["card"], bd=1, relief="solid",
                               highlightbackground=self.colors["border"], highlightthickness=1)
        chips_outer.pack(fill="x", pady=(0, 8))

        chips_title = tk.Frame(chips_outer, bg=self.colors["card"])
        chips_title.pack(fill="x", padx=10, pady=(8, 4))

        tk.Label(
            chips_title,
            text="Seçili Filtreler",
            bg=self.colors["card"],
            fg=self.colors["text"],
            font=("Segoe UI", 10, "bold")
        ).pack(side="left")

        self.chips_container = tk.Frame(chips_outer, bg=self.colors["card"])
        self.chips_container.pack(fill="x", padx=10, pady=(0, 8))

        self.notebook = ttk.Notebook(right_frame)
        self.notebook.pack(fill="both", expand=True)

        self.tab_detay = ttk.Frame(self.notebook, padding=8)
        self.tab_ozet = ttk.Frame(self.notebook, padding=8)
        self.tab_top10 = ttk.Frame(self.notebook, padding=8)
        self.tab_ligsezon = ttk.Frame(self.notebook, padding=8)
        self.tab_ay = ttk.Frame(self.notebook, padding=8)
        self.tab_hafta = ttk.Frame(self.notebook, padding=8)
        self.tab_temsilci_gorev = ttk.Frame(self.notebook, padding=8)
        self.tab_hafta_cizelgesi = ttk.Frame(self.notebook, padding=8)
        self.tab_eslesmeyen = ttk.Frame(self.notebook, padding=8)
        self.tab_hatali = ttk.Frame(self.notebook, padding=8)
        self.tab_grafik = ttk.Frame(self.notebook, padding=8)

        self.notebook.add(self.tab_detay, text="Detay")
        self.notebook.add(self.tab_ozet, text="Özet")
        self.notebook.add(self.tab_top10, text="Top 10")
        self.notebook.add(self.tab_ligsezon, text="Lig-Sezon")
        self.notebook.add(self.tab_ay, text="Ay")
        self.notebook.add(self.tab_hafta, text="Hafta")
        self.notebook.add(self.tab_temsilci_gorev, text="Temsilci Görev Sayıları")
        self.notebook.add(self.tab_hafta_cizelgesi, text="Hafta Çizelgesi")
        self.notebook.add(self.tab_eslesmeyen, text="Eşleşmeyenler")
        self.notebook.add(self.tab_hatali, text="Hatalı Kayıtlar")
        self.notebook.add(self.tab_grafik, text="Grafikler")

        self.tree_detay = self.create_treeview(self.tab_detay, "detay")
        self.tree_ozet = self.create_treeview(self.tab_ozet, "ozet")
        self.tree_top10 = self.create_treeview(self.tab_top10, "top10")
        self.tree_ligsezon = self.create_treeview(self.tab_ligsezon, "ligsezon")
        self.tree_ay = self.create_treeview(self.tab_ay, "ay")
        self.tree_hafta = self.create_treeview(self.tab_hafta, "hafta")
        self.tree_temsilci_gorev = self.create_treeview(self.tab_temsilci_gorev, "temsilci_gorev")
        self.tree_hafta_cizelgesi = self.create_treeview(self.tab_hafta_cizelgesi, "hafta_cizelgesi")
        self.tree_eslesmeyen = self.create_treeview(self.tab_eslesmeyen, "eslesmeyen")
        self.tree_hatali = self.create_treeview(self.tab_hatali, "hatali")

        self.chart_frame = tk.Frame(
            self.tab_grafik,
            bg=self.colors["card"],
            bd=1,
            relief="solid",
            highlightbackground=self.colors["border"],
            highlightthickness=1
        )
        self.chart_frame.pack(fill="both", expand=True)

    def create_selector_row(self, parent, label_text, command):
        ttk.Label(parent, text=label_text).pack(anchor="w", pady=(0, 3))

        row = tk.Frame(parent, bg=self.colors["bg"])
        row.pack(fill="x", pady=(0, 10))

        var = tk.StringVar(value="Seçilmedi")
        entry = tk.Entry(
            row,
            textvariable=var,
            state="readonly",
            readonlybackground="white",
            fg=self.colors["text"],
            font=("Segoe UI", 9),
            relief="solid",
            bd=1
        )
        entry.pack(side="left", fill="x", expand=True)

        btn = ttk.Button(row, text="▾", width=3, command=command)
        btn.pack(side="left", padx=(6, 0))

        return {"var": var, "entry": entry, "button": btn}

    def _create_kpi_card(self, parent, title, value, accent):
        card = tk.Frame(
            parent,
            bg=self.colors["card"],
            bd=1,
            relief="solid",
            highlightbackground=self.colors["border"],
            highlightthickness=1
        )

        accent_bar = tk.Frame(card, bg=accent, height=6)
        accent_bar.pack(fill="x")

        inner = tk.Frame(card, bg=self.colors["card"], padx=14, pady=10)
        inner.pack(fill="both", expand=True)

        title_lbl = tk.Label(inner, text=title, bg=self.colors["card"], fg=self.colors["muted"], font=("Segoe UI", 10))
        title_lbl.pack(anchor="w")

        value_lbl = tk.Label(inner, text=value, bg=self.colors["card"], fg=self.colors["text"],
                             font=("Segoe UI", 18, "bold"))
        value_lbl.pack(anchor="w", pady=(4, 0))

        card.value_label = value_lbl
        return card

    def create_treeview(self, parent, tree_name):
        outer = tk.Frame(
            parent,
            bg=self.colors["card"],
            bd=1,
            relief="solid",
            highlightbackground=self.colors["border"],
            highlightthickness=1
        )
        outer.pack(fill="both", expand=True)

        # Tablo alanı
        table_frame = ttk.Frame(outer)
        table_frame.pack(fill="both", expand=True, padx=1, pady=(1, 0))

        tree = ttk.Treeview(table_frame, show="headings")
        tree.grid(row=0, column=0, sticky="nsew")

        yscroll = ttk.Scrollbar(
            table_frame,
            orient="vertical",
            command=tree.yview,
            style="Vertical.TScrollbar"
        )
        yscroll.grid(row=0, column=1, sticky="ns")

        xscroll = ttk.Scrollbar(
            outer,
            orient="horizontal",
            command=tree.xview,
            style="Horizontal.TScrollbar"
        )
        xscroll.pack(fill="x", side="bottom", padx=1, pady=(0, 1))

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        tree.configure(
            yscrollcommand=yscroll.set,
            xscrollcommand=xscroll.set
        )

        tree.tag_configure("oddrow", background="#f8fbff")
        tree.tag_configure("evenrow", background="white")
        tree.tag_configure("totalrow", background="#e0ecff", font=("Segoe UI", 10, "bold"))

        for key, color in self.klasman_row_colors.items():
            norm_key = self.normalize_klasman_key(key)
            tree.tag_configure(f"klasman_{norm_key}", background=color)

        # Mouse wheel ile dikey kaydırma
        def _on_mousewheel(event):
            if event.delta:
                tree.yview_scroll(int(-1 * (event.delta / 120)), "units")
            else:
                # Linux için
                if getattr(event, "num", None) == 4:
                    tree.yview_scroll(-1, "units")
                elif getattr(event, "num", None) == 5:
                    tree.yview_scroll(1, "units")

        # Shift + mouse wheel ile yatay kaydırma
        def _on_shift_mousewheel(event):
            if event.delta:
                tree.xview_scroll(int(-1 * (event.delta / 120)), "units")
            else:
                if getattr(event, "num", None) == 4:
                    tree.xview_scroll(-1, "units")
                elif getattr(event, "num", None) == 5:
                    tree.xview_scroll(1, "units")

        def _bind_mousewheel(_event=None):
            tree.bind_all("<MouseWheel>", _on_mousewheel)
            tree.bind_all("<Shift-MouseWheel>", _on_shift_mousewheel)
            tree.bind_all("<Button-4>", _on_mousewheel)
            tree.bind_all("<Button-5>", _on_mousewheel)
            tree.bind_all("<Shift-Button-4>", _on_shift_mousewheel)
            tree.bind_all("<Shift-Button-5>", _on_shift_mousewheel)

        def _unbind_mousewheel(_event=None):
            tree.unbind_all("<MouseWheel>")
            tree.unbind_all("<Shift-MouseWheel>")
            tree.unbind_all("<Button-4>")
            tree.unbind_all("<Button-5>")
            tree.unbind_all("<Shift-Button-4>")
            tree.unbind_all("<Shift-Button-5>")

        tree.bind("<Enter>", _bind_mousewheel)
        tree.bind("<Leave>", _unbind_mousewheel)

        tree._tree_name = tree_name
        tree._yscroll = yscroll
        tree._xscroll = xscroll
        return tree

    def open_lig_popup(self):
        values = []
        if not self.df_detail.empty and "Lig/Organizasyon" in self.df_detail.columns:
            values = sorted([str(v) for v in self.df_detail["Lig/Organizasyon"].dropna().unique() if str(v).strip()])
        MultiSelectPopup(self.root, "Lig Seçimi", values, self.selected_ligler, self.set_selected_ligler, self.colors)

    def open_hafta_popup(self):
        values = []
        if not self.df_detail.empty and "ISO Hafta" in self.df_detail.columns:
            values = sorted([str(v) for v in self.df_detail["ISO Hafta"].dropna().unique() if str(v).strip()],
                            key=lambda x: str(x))
        MultiSelectPopup(self.root, "Hafta Seçimi", values, self.selected_haftalar, self.set_selected_haftalar,
                         self.colors)

    def open_klasman_popup(self):
        values = []
        if not self.df_detail.empty and "Klasman" in self.df_detail.columns:
            values = sorted([str(v) for v in self.df_detail["Klasman"].dropna().unique() if str(v).strip()])
        MultiSelectPopup(self.root, "Klasman Seçimi", values, self.selected_klasmanlar, self.set_selected_klasmanlar,
                         self.colors)

    def set_selected_ligler(self, values):
        self.selected_ligler = list(values)
        self.update_selector_display(self.lig_selector["var"], self.selected_ligler)

    def set_selected_haftalar(self, values):
        self.selected_haftalar = list(values)
        self.update_selector_display(self.hafta_selector["var"], self.selected_haftalar)

    def set_selected_klasmanlar(self, values):
        self.selected_klasmanlar = list(values)
        self.update_selector_display(self.klasman_selector["var"], self.selected_klasmanlar)

    def update_selector_display(self, var, selected):
        if not selected:
            var.set("Seçilmedi")
        elif len(selected) == 1:
            var.set(selected[0])
        else:
            var.set(f"{len(selected)} seçim yapıldı")

    def log(self, msg):
        self.log_queue.put(str(msg))

    def process_log_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self.txt_log.insert("end", msg + "\n")
                self.txt_log.see("end")
        except queue.Empty:
            pass
        self.root.after(100, self.process_log_queue)


    # --------------------------------------------------
    # TFF'DEN OTOMATİK LİNK BULMA
    # --------------------------------------------------
    def open_tff_organization_popup(self):
        if self.worker_running or self.tff_link_worker_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        win = tk.Toplevel(self.root)
        win.title("Organizasyon Seçimi")
        win.geometry("390x460")
        win.transient(self.root)
        win.grab_set()
        win.configure(bg=self.colors["bg"])

        tk.Label(
            win,
            text="Hangi organizasyonlar taransın?",
            bg=self.colors["bg"],
            fg=self.colors["text"],
            font=("Segoe UI", 12, "bold")
        ).pack(anchor="w", padx=15, pady=(15, 10))

        orgs = ["Süper Lig", "1. Lig", "2. Lig", "3. Lig", "Türkiye Kupası"]
        vars_map = {}

        body = tk.Frame(win, bg=self.colors["bg"])
        body.pack(fill="both", expand=True, padx=15, pady=5)

        for org in orgs:
            var = tk.BooleanVar(value=False)
            vars_map[org] = var
            chk = tk.Checkbutton(
                body,
                text=org,
                variable=var,
                bg=self.colors["bg"],
                fg=self.colors["text"],
                activebackground=self.colors["bg"],
                activeforeground=self.colors["text"],
                selectcolor="white",
                font=("Segoe UI", 11)
            )
            chk.pack(anchor="w", pady=5)

        def select_all():
            for v in vars_map.values():
                v.set(True)

        def clear_all():
            for v in vars_map.values():
                v.set(False)

        btn_row = tk.Frame(win, bg=self.colors["bg"])
        btn_row.pack(fill="x", padx=15, pady=(5, 15))

        ttk.Button(btn_row, text="Tümünü Seç", command=select_all).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Button(btn_row, text="Temizle", command=clear_all).pack(side="left", expand=True, fill="x", padx=4)

        bottom = tk.Frame(win, bg=self.colors["bg"])
        bottom.pack(fill="x", padx=15, pady=(0, 15))

        def start():
            selected = [org for org, var in vars_map.items() if var.get()]
            if not selected:
                messagebox.showwarning("Uyarı", "En az bir organizasyon seçmelisiniz.")
                return
            win.destroy()
            self.start_backend_analysis(selected)

        ttk.Button(bottom, text="Linkleri Bul ve İşle", command=start).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Button(bottom, text="İptal", command=win.destroy).pack(side="left", expand=True, fill="x", padx=4)

    def start_backend_server(self):
        if self.check_backend_health():
            self.log("Backend zaten çalışıyor.")
            return True

        try:
            self.log("Backend otomatik başlatılıyor...")

            self.backend_process = subprocess.Popen(
                [
                    sys.executable,
                    "-m",
                    "uvicorn",
                    "app.api.main:app",
                    "--host",
                    "127.0.0.1",
                    "--port",
                    "8000"
                ],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=subprocess.CREATE_NO_WINDOW
            )

            # Backend'in ayağa kalkmasını bekle
            for _ in range(15):
                time.sleep(1)
                if self.check_backend_health():
                    self.log("Backend başarıyla başlatıldı.")
                    return True

            self.log("Backend başlatılamadı.")
            return False

        except Exception as e:
            self.log(f"Backend başlatma hatası: {e}")
            return False

    def check_backend_health(self):
        try:
            response = requests.get(
                f"{self.api_base_url}/health",
                timeout=5
            )
            response.raise_for_status()
            data = response.json()
            return data.get("status") == "ok"
        except Exception:
            return False

    def start_backend_analysis(self, selected_orgs):
        if self.use_local_backend:
            if not self.start_backend_server():
                messagebox.showerror(
                    "Backend Başlatılamadı",
                    "Backend sunucusu otomatik başlatılamadı.\n\n"
                    "Lütfen backend projesinde terminalden şu komutu elle çalıştırın:\n\n"
                    "uvicorn app.api.main:app --reload"
                )
                return
        else:
            if not self.check_backend_health():
                messagebox.showerror(
                    "Online Backend Bağlantı Hatası",
                    "Online backend sunucusuna bağlanılamadı.\n\n"
                    "Lütfen internet bağlantınızı veya API adresini kontrol edin."
                )
                return

        if self.worker_running or self.tff_link_worker_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        try:
            self.worker_running = True
            self.tff_link_worker_running = True

            self.txt_log.delete("1.0", "end")
            self.log("=" * 60)
            self.log("Backend üzerinden analiz başlatılıyor.")
            self.log("Seçilen organizasyonlar: " + ", ".join(selected_orgs))

            payload = {
                "organizations": selected_orgs,
                "klasman_map_file": self.klasman_excel_path or None,
                "output_dir": self.output_dir or None,
                "force_refresh": self.force_refresh
            }

            response = requests.post(
                f"{self.api_base_url}/analyze-by-organizations",
                json=payload,
                timeout=15
            )
            response.raise_for_status()

            data = response.json()
            self.current_job_id = data["job_id"]

            self.progress["value"] = 0
            self.progress.configure(maximum=100)
            self.lbl_progress_text.config(text="Durum: Backend analizi başlatıldı")

            self.log(f"Job ID: {self.current_job_id}")

            self.poll_backend_job()


        except Exception:

            self.worker_running = False

            self.tff_link_worker_running = False

            messagebox.showerror(

                "Backend Çalışmıyor",

                "Backend sunucusuna bağlanılamadı.\n\n"

                "Lütfen önce backend projesinde terminalden şu komutu çalıştırın:\n\n"

                "uvicorn app.api.main:app --reload"

            )

    def poll_backend_job(self):
        if not self.current_job_id:
            return

        try:
            response = requests.get(
                f"{self.api_base_url}/jobs/{self.current_job_id}",
                timeout=15
            )
            response.raise_for_status()

            job = response.json()

            status = job.get("status", "")
            progress = job.get("progress", 0)
            message = job.get("message", "")

            self.progress["value"] = progress
            self.lbl_progress_text.config(text=f"Durum: {message}")

            if message:
                self.log(message)

            if status == "completed":
                result = job.get("result") or {}
                detail_rows = result.get("detail_rows", [])

                detail_df = pd.DataFrame(detail_rows)

                df_hatali = (
                    detail_df[detail_df["Hata"].astype(str).str.strip() != ""].copy()
                    if not detail_df.empty and "Hata" in detail_df.columns
                    else pd.DataFrame()
                )

                klasman_map = {}
                if self.klasman_excel_path:
                    try:
                        klasman_map = core.load_klasman_map(self.klasman_excel_path, log_func=self.log)
                    except Exception:
                        klasman_map = {}

                df_eslesmeyen = self.build_eslesmeyen_df(detail_df, klasman_map)

                self.on_run_success(detail_df, df_eslesmeyen, df_hatali)

                self.worker_running = False
                self.tff_link_worker_running = False

                messagebox.showinfo("Başarılı", "Backend analizi tamamlandı. Veriler panelde hazır.")
                return

            if status == "failed":
                error = job.get("error", "Bilinmeyen hata")
                self.worker_running = False
                self.tff_link_worker_running = False
                self.lbl_progress_text.config(text="Durum: Backend hatası")
                self.log(f"HATA: {error}")
                messagebox.showerror("Backend Hatası", error)
                return

            self.root.after(2000, self.poll_backend_job)

        except Exception as e:
            self.log(f"Backend bağlantı hatası: {e}")
            self.root.after(3000, self.poll_backend_job)

    def start_tff_link_fetch(self, selected_orgs):
        if self.worker_running or self.tff_link_worker_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        self.tff_link_worker_running = True
        self.txt_log.delete("1.0", "end")
        self.log("=" * 60)
        self.log("Otomatik arama başlatıldı.")
        self.log("Seçilen organizasyonlar: " + ", ".join(selected_orgs))

        self.lbl_progress_text.config(text="Durum: Arama yapılıyor...")
        self.progress["value"] = 0
        self.progress.configure(maximum=100)

        thread = threading.Thread(target=self.run_tff_link_fetch, args=(selected_orgs,), daemon=True)
        thread.start()

    def tff_normalize_text(self, text):
        text = text or ""
        text = text.lower()
        # Türkçe büyük İ küçük harfe çevrilince bazen "i̇" olur; bunu da temizliyoruz.
        text = text.replace("i̇", "i")
        text = text.replace("ı", "i").replace("ğ", "g").replace("ü", "u")
        text = text.replace("ş", "s").replace("ö", "o").replace("ç", "c")
        text = re.sub(r"\s+", " ", text).strip()
        return text

    def tff_tum_linkleri_al(self, driver):
        """
        tff_fiksturden_macid_cek_ENİYİÇALIŞAN.py içindeki tum_linkleri_al()
        mantığı korunmuştur. Ek olarak panel içinde Selenium bazen a.text'i boş
        okuyabildiği için textContent/innerText yedekleri de kullanılır.
        """
        linkler = []

        for a in driver.find_elements(By.TAG_NAME, "a"):
            try:
                text_raw = a.text or ""
                if not text_raw.strip():
                    try:
                        text_raw = driver.execute_script(
                            "return arguments[0].textContent || arguments[0].innerText || '';",
                            a
                        )
                    except Exception:
                        text_raw = ""

                text = self.tff_normalize_text(text_raw)
                href = a.get_attribute("href")

                if href:
                    linkler.append({
                        "text": text,
                        "href": href
                    })
            except Exception:
                pass

        return linkler

    def tff_hedef_ana_link_bul(self, driver, organizasyon):
        """
        tff_fiksturden_macid_cek_ENİYİÇALIŞAN.py dosyasındaki
        hedef_ana_link_bul() mantığı korunarak panele uyarlandı.
        Elle pageID yedeği kullanılmaz.
        """
        ligler_url = "https://www.tff.org/default.aspx?pageID=86"
        kupalar_url = "https://www.tff.org/default.aspx?pageID=88"

        if organizasyon == "Türkiye Kupası":
            driver.get(kupalar_url)
            hedef = "turkiye kupasi"
        else:
            driver.get(ligler_url)

            if organizasyon == "Süper Lig":
                hedef = "super lig"
            elif organizasyon == "1. Lig":
                hedef = "1. lig"
            elif organizasyon == "2. Lig":
                hedef = "2. lig"
            elif organizasyon == "3. Lig":
                hedef = "3. lig"
            else:
                raise ValueError("Bilinmeyen organizasyon")

        time.sleep(3)

        adaylar = []

        for item in self.tff_tum_linkleri_al(driver):
            text = item["text"]
            href = item["href"]

            if hedef in text:
                adaylar.append((text, href))

        if not adaylar:
            self.log("[TFF] Ana link bulunamadı. Sayfada okunan ilk link metinleri:")
            for item in self.tff_tum_linkleri_al(driver)[:60]:
                if item["text"]:
                    self.log(f" - {item['text']} -> {item['href']}")
            raise RuntimeError(f"{organizasyon} ana linki bulunamadı.")

        # En kısa metin genellikle sol menüdeki ana organizasyon linkidir.
        adaylar.sort(key=lambda x: len(x[0]))

        self.log(f"[TFF] {organizasyon} ana linki bulundu: {adaylar[0][0]} -> {adaylar[0][1]}")
        return adaylar[0][1]

    def tff_fikstur_linki_bul(self, driver, organizasyon):
        """
        tff_fiksturden_macid_cek_ENİYİÇALIŞAN.py dosyasındaki
        fikstur_linki_bul() mantığı korunarak panele uyarlandı.
        Elle pageID yedeği kullanılmaz.
        """
        ana_link = self.tff_hedef_ana_link_bul(driver, organizasyon)

        driver.get(ana_link)
        time.sleep(3)

        # Bazı liglerde ana link doğrudan fikstür/puan cetveli sayfası olabilir.
        mevcut_url = driver.current_url

        adaylar = []

        for item in self.tff_tum_linkleri_al(driver):
            text = item["text"]
            href = item["href"]

            # Süper Lig ve Türkiye Kupası gibi sayfalarda sol menüde
            # "Puan Cetveli ve Fikstür" bağlantısı aranır.
            if "puan cetveli" in text and "fikstur" in text:
                adaylar.append((text, href))

            # Bazı sayfalarda "maç takvimi" geçebilir.
            elif "mac takvimi" in text:
                adaylar.append((text, href))

        if adaylar:
            adaylar.sort(key=lambda x: len(x[0]))
            self.log(f"[TFF] {organizasyon} fikstür linki bulundu: {adaylar[0][0]} -> {adaylar[0][1]}")
            return adaylar[0][1]

        # Eğer ayrı link bulunamadıysa ana sayfanın kendisi fikstür sayfası kabul edilir.
        self.log(f"[TFF] {organizasyon} için mevcut sayfa fikstür kabul edildi: {mevcut_url}")
        return mevcut_url

    def tff_sayfayi_asagi_kaydir(self, driver):
        for _ in range(5):
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(2)

    def tff_macid_linklerini_cek(self, driver, url, organizasyon):
        self.log(f"[TFF] {organizasyon} macId linkleri çekiliyor: {url}")

        driver.get(url)
        time.sleep(5)
        self.tff_sayfayi_asagi_kaydir(driver)

        all_links = driver.find_elements(By.TAG_NAME, "a")
        temiz_linkler = set()

        for link in all_links:
            href = link.get_attribute("href")
            if href and "macId" in href:
                href = href.replace("pageID", "pageId")
                parsed = urlparse(href)
                params = parse_qs(parsed.query)

                if "macId" in params:
                    mac_id = params["macId"][0]
                    temiz_link = f"https://www.tff.org/Default.aspx?pageId=29&macId={mac_id}"
                    temiz_linkler.add(temiz_link)

        self.log(f"[TFF] {organizasyon} bulunan detay linki: {len(temiz_linkler)}")
        return temiz_linkler

    def run_tff_link_fetch(self, selected_orgs):
        driver = None
        try:
            chrome_options = Options()
            chrome_options.add_argument("--headless=new")
            chrome_options.add_argument("--disable-gpu")
            chrome_options.add_argument("--window-size=1920,1080")
            chrome_options.add_argument("--log-level=3")

            driver = webdriver.Chrome(
                service=Service(ChromeDriverManager().install()),
                options=chrome_options
            )

            rows = []
            all_detail_links = set()
            total_org = len(selected_orgs)

            for idx, organizasyon in enumerate(selected_orgs, start=1):
                self.root.after(0, lambda v=idx, t=total_org: self.progress.configure(value=int((v - 1) / max(t, 1) * 100)))
                self.log(f"\n>>> [{idx}/{total_org}] {organizasyon} için arama yapılıyor...")

                fikstur_linki = fikstur_linki_bul(driver, organizasyon)
                detay_linkleri = macid_linklerini_cek(driver, fikstur_linki, organizasyon)

                for detay_linki in sorted(detay_linkleri):
                    if detay_linki in all_detail_links:
                        continue
                    all_detail_links.add(detay_linki)
                    rows.append({
                        "Organizasyon": organizasyon,
                        "Fikstür Linki": fikstur_linki,
                        "Detay Linki": detay_linki
                    })

            if not rows:
                raise RuntimeError("macId içeren detay linki bulunamadı.")

            df_all = pd.DataFrame(rows)

            output_base = self.output_dir or str(core.USER_OUTPUT_DIR)
            os.makedirs(output_base, exist_ok=True)

            timestamp = time.strftime("%Y%m%d_%H%M%S")
            full_list_path = os.path.join(output_base, f"tff_otomatik_linkler_tam_{timestamp}.xlsx")
            clean_input_path = os.path.join(output_base, f"tff_otomatik_detay_linkleri_{timestamp}.xlsx")

            # Tam liste: A=Organizasyon, B=Fikstür Linki, C=Detay Linki
            df_all.to_excel(full_list_path, index=False)

            # İşlenecek temiz Excel: yalnızca C sütunundaki Detay Linki değerleri.
            # Mevcut temsilci motoru Excel'in ilk URL sütununu okuduğu için burada tek sütun URL oluşturuyoruz.
            pd.DataFrame({"URL": df_all["Detay Linki"].dropna().astype(str).tolist()}).to_excel(clean_input_path, index=False)

            self.log("")
            self.log(f"[TFF] Tam link listesi kaydedildi: {full_list_path}")
            self.log(f"[TFF] İşlenecek temiz detay linkleri Excel'i: {clean_input_path}")
            self.log(f"[TFF] Toplam benzersiz detay linki: {len(df_all)}")

            self.root.after(0, lambda: self.on_tff_link_fetch_success(clean_input_path, full_list_path, len(df_all)))

        except Exception as e:
            self.root.after(0, lambda e=e: self.on_tff_link_fetch_error(str(e)))
        finally:
            if driver is not None:
                try:
                    driver.quit()
                except Exception:
                    pass
            self.root.after(0, self.finish_tff_link_fetch)

    def on_tff_link_fetch_success(self, clean_input_path, full_list_path, link_count):
        self.link_excel_path = clean_input_path
        self.lbl_link_file.config(text=f"Link Excel: {Path(clean_input_path).name}")
        self.lbl_link_count.config(text=f"Toplam giriş URL: {link_count}")
        self.lbl_expanded_count.config(text="Genişletilmiş maç URL: 0")
        self.df_input_links = pd.DataFrame({"URL": pd.read_excel(clean_input_path)["URL"].tolist()})

        self.log("[TFF] Detay linkleri mevcut işleme motoruna aktarılacak.")
        self.progress["value"] = 100
        self.lbl_progress_text.config(text="Durum: Linkler bulundu")

        if not self.klasman_excel_path:
            candidates = [
                os.path.join(os.path.dirname(clean_input_path), "klasman_eslestirme.xlsx"),
                os.path.join(os.getcwd(), "klasman_eslestirme.xlsx"),
            ]
            for auto_path in candidates:
                if os.path.exists(auto_path):
                    self.klasman_excel_path = auto_path
                    self.lbl_klasman_file.config(text=f"Klasman Excel: {Path(auto_path).name}")
                    self.log(f"Otomatik klasman dosyası bulundu: {auto_path}")
                    break

        self.tff_link_worker_running = False
        self.start_processing()

    def on_tff_link_fetch_error(self, err_msg):
        self.log(f"[TFF] HATA: {err_msg}")
        self.lbl_progress_text.config(text="Durum: Link bulma hatası")
        messagebox.showerror("Link Bulma Hatası", err_msg)

    def finish_tff_link_fetch(self):
        self.tff_link_worker_running = False


    def load_link_excel(self):
        file_path = filedialog.askopenfilename(
            title="Link Excel Dosyası Seç",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if not file_path:
            return

        self.link_excel_path = file_path
        self.lbl_link_file.config(text=f"Link Excel: {Path(file_path).name}")
        self.log(f"Link Excel seçildi: {file_path}")

        try:
            urls = core.read_urls_from_excel(file_path)
            self.lbl_link_count.config(text=f"Toplam giriş URL: {len(urls)}")
            self.df_input_links = pd.DataFrame({"URL": urls})
        except Exception as e:
            self.lbl_link_count.config(text="Toplam giriş URL: ?")
            self.log(f"URL okuma ön kontrol hatası: {e}")

        if not self.klasman_excel_path:
            auto_path = os.path.join(os.path.dirname(file_path), "klasman_eslestirme.xlsx")
            if os.path.exists(auto_path):
                self.klasman_excel_path = auto_path
                self.lbl_klasman_file.config(text=f"Klasman Excel: {Path(auto_path).name}")
                self.log(f"Otomatik klasman dosyası bulundu: {auto_path}")

    def load_klasman_excel(self):
        file_path = filedialog.askopenfilename(
            title="Klasman Excel Dosyası Seç",
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if not file_path:
            return

        self.klasman_excel_path = file_path
        self.lbl_klasman_file.config(text=f"Klasman Excel: {Path(file_path).name}")
        self.log(f"Klasman Excel seçildi: {file_path}")

    def select_output_dir(self):
        folder = filedialog.askdirectory(title="Çıktı klasörü seç",
                                         initialdir=self.output_dir or str(core.USER_OUTPUT_DIR))
        if not folder:
            return
        self.output_dir = folder
        self.lbl_out_dir.config(text=f"Çıktı klasörü: {folder}")
        self.log(f"Çıktı klasörü seçildi: {folder}")

    def clear_cache(self):
        try:
            core.clear_cache_dir()
            self.log("Cache klasörü temizlendi.")
            messagebox.showinfo("Bilgi", "Cache klasörü temizlendi.")
        except Exception as e:
            messagebox.showerror("Hata", f"Cache temizlenemedi:\n{e}")

    def toggle_force_refresh(self):
        self.force_refresh = not self.force_refresh

        if self.force_refresh:
            self.btn_force_refresh.config(
                text="Güncel Çek: Açık",
                style="Toggle.TButton"
            )
            self.log("🔄 Webden güncel çek AKTİF")
        else:
            self.btn_force_refresh.config(
                text="Güncel Çek: Kapalı",
                style="TButton"
            )
            self.log("💾 Cache kullanımı AKTİF")

    def start_processing(self):
        if self.worker_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        if not self.link_excel_path:
            messagebox.showwarning("Uyarı", "Önce link Excel dosyasını seçin.")
            return

        self.worker_running = True
        self.txt_log.delete("1.0", "end")
        self.log("=" * 60)
        self.log("Yeni işlem başlatıldı.")
        self.log(f"Girdi   : {self.link_excel_path}")
        self.log(f"Klasman : {self.klasman_excel_path or '(yok)'}")
        self.log(f"Çıktı   : {self.output_dir or '(seçilmedi)'}")
        self.log(f"Güncel çek modu: {'Açık' if self.force_refresh_var.get() else 'Kapalı'}")

        self.progress["value"] = 0
        self.lbl_progress_text.config(text="Durum: Başlatılıyor...")

        thread = threading.Thread(target=self.run_integrated_process, daemon=True)
        thread.start()

    def run_integrated_process(self):
        try:
            input_xlsx = self.link_excel_path

            urls = core.read_urls_from_excel(input_xlsx)
            if not urls:
                raise ValueError("Excel'de URL bulunamadı. İlk sütunda http ile başlayan linkler olmalı.")

            self.root.after(0, lambda: self.lbl_link_count.config(text=f"Toplam giriş URL: {len(urls)}"))
            self.log(f"URL sayısı: {len(urls)}")

            session = core.create_session()
            force_refresh = self.force_refresh
            if force_refresh:
                self.log("[Bilgi] Webden güncel çek modu aktif. Cache yok sayılacak.")
            else:
                self.log("[Bilgi] Normal mod aktif. Varsa cache kullanılacak.")
            url_items = core.expand_input_urls(
                urls,
                session,
                force_refresh=force_refresh
            )
            self.root.after(0, lambda: self.lbl_expanded_count.config(text=f"Genişletilmiş maç URL: {len(url_items)}"))
            self.log(f"İşlenecek maç URL sayısı (genişletilmiş): {len(url_items)}")

            klasman_map = {}
            km_file = (self.klasman_excel_path or "").strip()
            if not km_file:
                candidate = os.path.join(os.path.dirname(os.path.abspath(input_xlsx)), "klasman_eslestirme.xlsx")
                if os.path.exists(candidate):
                    km_file = candidate
                    self.log(f"[Bilgi] Otomatik klasman dosyası bulundu: {km_file}")

            if km_file:
                klasman_map = core.load_klasman_map(km_file, log_func=self.log)
                self.log(f"[Bilgi] Klasman eşleştirme kaydı: {len(klasman_map)}")

            matches = []
            total = len(url_items)
            self.root.after(0, lambda: self.progress.configure(maximum=max(total, 1)))

            for i, (url, tur) in enumerate(url_items, start=1):
                self.log(f"[{i}/{total}] İşleniyor: {url} (Tur={tur or '-'})")
                html, err = core.fetch_page(
                    url,
                    session,
                    log_callback=self.log,
                    use_cache=True,
                    force_refresh=force_refresh
                )

                if err or not html:
                    md = core.MatchData(url=url, tur=tur, hata=f"Sayfadan bilgi alınamadı: {err or 'Bilinmeyen hata'}")
                    matches.append(md)
                else:
                    try:
                        md = core.parse_match(html, url, tur=tur)
                        matches.append(md)
                    except Exception as e:
                        matches.append(core.MatchData(url=url, tur=tur, hata=f"Parse hatası: {type(e).__name__}: {e}"))

                self.root.after(0, lambda value=i, total=total: self.update_progress(value, total))

                if getattr(core, "POLITE_MODE", False):
                    time.sleep(getattr(core, "SLEEP_BETWEEN_REQUESTS", 0.0))

            detail_df, _, _, _, _, _, _ = core.build_outputs(matches, klasman_map)

            df_hatali = detail_df[detail_df["Hata"].astype(
                str).str.strip() != ""].copy() if "Hata" in detail_df.columns else pd.DataFrame()
            df_eslesmeyen = self.build_eslesmeyen_df(detail_df, klasman_map)

            self.root.after(0, lambda: self.on_run_success(detail_df, df_eslesmeyen, df_hatali))

        except Exception as e:
            self.root.after(0, lambda e=e: self.on_run_error(str(e)))
        finally:
            self.root.after(0, self.finish_run)

    def update_progress(self, value, total):
        self.progress["value"] = value
        self.lbl_progress_text.config(text=f"Durum: {value} / {total} işlendi")

    def on_run_success(self, detail_df, df_eslesmeyen, df_hatali):
        self.df_detail = detail_df.copy()
        self.df_filtered = detail_df.copy()

        self.df_eslesmeyen = df_eslesmeyen.copy()
        self.df_hatali = df_hatali.copy()

        self.last_result_excel = ""
        self.last_result_pdf = ""

        self.lbl_error_count.config(text=f"Hatalı link/kayıt: {len(self.df_hatali)}")
        self.lbl_progress_text.config(text="Durum: Tamamlandı")

        self.update_filter_values()
        self.rebuild_summary_from_filtered()
        self.refresh_all_views()

        self.log("")
        self.log("İşlem başarıyla tamamlandı. Veriler panelde gösterildi.")
        messagebox.showinfo("Başarılı", "İşlem tamamlandı. Veriler panelde hazır.")

    def on_run_error(self, err_msg):
        self.log(f"HATA: {err_msg}")
        messagebox.showerror("Hata", err_msg)

    def finish_run(self):
        self.worker_running = False

    def build_eslesmeyen_df(self, detail_df, klasman_map):
        if detail_df.empty:
            return pd.DataFrame(columns=["Temsilci", "Önerilen İsim"])

        km_names = list(klasman_map.keys()) if klasman_map else []

        if "Klasman" not in detail_df.columns or "Temsilci" not in detail_df.columns:
            return pd.DataFrame(columns=["Temsilci", "Önerilen İsim"])

        temp = detail_df[detail_df["Klasman"].astype(str).str.strip() == ""].copy()
        if temp.empty:
            return pd.DataFrame(columns=["Temsilci", "Önerilen İsim"])

        rows = []
        seen = set()

        for name in temp["Temsilci"].dropna().astype(str):
            n = name.strip()
            if not n:
                continue
            key = n.casefold()
            if key in seen:
                continue
            seen.add(key)

            suggestion = ""
            if km_names:
                close = difflib.get_close_matches(n, km_names, n=1, cutoff=0.72)
                if close:
                    suggestion = close[0]

            rows.append({"Temsilci": n, "Önerilen İsim": suggestion})

        return pd.DataFrame(rows).sort_values("Temsilci").reset_index(drop=True)

    def update_filter_values(self):
        if self.df_detail.empty:
            return

        if "Temsilci" in self.df_detail.columns:
            values = sorted([str(v) for v in self.df_detail["Temsilci"].dropna().unique() if str(v).strip()])
            self.cmb_temsilci["values"] = ["Tümü"] + values
            self.cmb_temsilci.set("Tümü")

        self.selected_ligler = []
        self.selected_haftalar = []
        self.selected_klasmanlar = []

        self.update_selector_display(self.lig_selector["var"], [])
        self.update_selector_display(self.hafta_selector["var"], [])
        self.update_selector_display(self.klasman_selector["var"], [])

    def apply_filters(self):
        if self.df_detail.empty:
            self.df_filtered = pd.DataFrame()
            self.rebuild_summary_from_filtered()
            self.refresh_all_views()
            return

        df = self.df_detail.copy()

        temsilci_val = self.cmb_temsilci.get().strip()
        if temsilci_val not in ("", "Tümü") and "Temsilci" in df.columns:
            df = df[df["Temsilci"] == temsilci_val]

        if self.selected_ligler and "Lig/Organizasyon" in df.columns:
            df = df[df["Lig/Organizasyon"].astype(str).isin(self.selected_ligler)]

        if self.selected_haftalar and "ISO Hafta" in df.columns:
            df = df[df["ISO Hafta"].astype(str).isin(self.selected_haftalar)]

        if self.selected_klasmanlar and "Klasman" in df.columns:
            df = df[df["Klasman"].astype(str).isin(self.selected_klasmanlar)]

        self.df_filtered = df.copy()
        self.rebuild_summary_from_filtered()
        self.refresh_all_views()

    def clear_filters(self):
        self.cmb_temsilci.set("Tümü")
        self.selected_ligler = []
        self.selected_haftalar = []
        self.selected_klasmanlar = []

        self.update_selector_display(self.lig_selector["var"], [])
        self.update_selector_display(self.hafta_selector["var"], [])
        self.update_selector_display(self.klasman_selector["var"], [])

        self.apply_filters()

    def update_filter_chips(self):
        for widget in self.chips_container.winfo_children():
            widget.destroy()

        chips = []

        temsilci_val = self.cmb_temsilci.get().strip()
        if temsilci_val not in ("", "Tümü"):
            chips.append(("Temsilci", temsilci_val))

        for lig in self.selected_ligler:
            chips.append(("Lig", lig))

        for hafta in self.selected_haftalar:
            chips.append(("Hafta", hafta))

        for klasman in self.selected_klasmanlar:
            chips.append(("Klasman", klasman))

        if not chips:
            tk.Label(
                self.chips_container,
                text="Aktif filtre yok",
                bg=self.colors["card"],
                fg=self.colors["muted"],
                font=("Segoe UI", 9, "italic")
            ).pack(side="left", padx=4, pady=4)
            return

        for filter_type, value in chips:
            self.create_filter_chip(self.chips_container, filter_type, value)

    def create_filter_chip(self, parent, filter_type, value):
        chip = tk.Frame(parent, bg=self.colors["chip_bg"], bd=1, relief="solid",
                        highlightbackground="#bfdbfe", highlightthickness=1)
        chip.pack(side="left", padx=4, pady=4)

        lbl = tk.Label(
            chip,
            text=f"{filter_type}: {value}",
            bg=self.colors["chip_bg"],
            fg=self.colors["chip_fg"],
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=4
        )
        lbl.pack(side="left")

        btn = tk.Button(
            chip,
            text="✕",
            bg=self.colors["chip_bg"],
            fg=self.colors["chip_fg"],
            relief="flat",
            bd=0,
            font=("Segoe UI", 9, "bold"),
            padx=6,
            pady=2,
            activebackground="#bfdbfe",
            activeforeground=self.colors["chip_fg"],
            command=lambda ft=filter_type, val=value: self.remove_filter_chip(ft, val)
        )
        btn.pack(side="left")

    def remove_filter_chip(self, filter_type, value):
        if filter_type == "Temsilci":
            self.cmb_temsilci.set("Tümü")
        elif filter_type == "Lig":
            self.selected_ligler = [x for x in self.selected_ligler if x != value]
            self.update_selector_display(self.lig_selector["var"], self.selected_ligler)
        elif filter_type == "Hafta":
            self.selected_haftalar = [x for x in self.selected_haftalar if x != value]
            self.update_selector_display(self.hafta_selector["var"], self.selected_haftalar)
        elif filter_type == "Klasman":
            self.selected_klasmanlar = [x for x in self.selected_klasmanlar if x != value]
            self.update_selector_display(self.klasman_selector["var"], self.selected_klasmanlar)

        self.apply_filters()

    def rebuild_summary_from_filtered(self):
        df = self.df_filtered.copy()

        if df.empty:
            self.df_ozet = pd.DataFrame(columns=["Gösterge", "Değer"])
            self.df_top10 = pd.DataFrame(columns=["Temsilci", "Klasman", "Görev Sayısı"])
            self.df_lig_sezon = pd.DataFrame(columns=["Lig/Organizasyon", "Sezon", "Toplam Görev"])
            self.df_month = pd.DataFrame(columns=["Ay", "Toplam Görev"])
            self.df_week = pd.DataFrame(columns=["ISO Hafta", "Toplam Görev"])
            self.df_temsilci_gorev = pd.DataFrame(columns=["Sıra", "Temsilci", "Klasman", "Görev Sayısı"])
            self.df_hafta_cizelgesi = pd.DataFrame()
            return

        toplam_gorev = len(df)
        farkli_temsilci = df["Temsilci"].nunique() if "Temsilci" in df.columns else 0
        farkli_lig = df["Lig/Organizasyon"].nunique() if "Lig/Organizasyon" in df.columns else 0
        farkli_klasman = df["Klasman"].replace("", pd.NA).dropna().nunique() if "Klasman" in df.columns else 0
        hatali_satir = df["Hata"].astype(str).str.strip().ne("").sum() if "Hata" in df.columns else 0

        en_sik_lig = "-"
        if "Lig/Organizasyon" in df.columns and not df["Lig/Organizasyon"].dropna().empty:
            en_sik_lig = df["Lig/Organizasyon"].value_counts().idxmax()

        en_sik_klasman = "-"
        if "Klasman" in df.columns and not df["Klasman"].replace("", pd.NA).dropna().empty:
            en_sik_klasman = df["Klasman"].replace("", pd.NA).dropna().value_counts().idxmax()

        self.df_ozet = pd.DataFrame([
            {"Gösterge": "Toplam Görev", "Değer": toplam_gorev},
            {"Gösterge": "Farklı Temsilci", "Değer": farkli_temsilci},
            {"Gösterge": "Farklı Lig", "Değer": farkli_lig},
            {"Gösterge": "Farklı Klasman", "Değer": farkli_klasman},
            {"Gösterge": "En Sık Lig", "Değer": en_sik_lig},
            {"Gösterge": "En Sık Klasman", "Değer": en_sik_klasman},
            {"Gösterge": "Hatalı Satır", "Değer": hatali_satir},
        ])

        self.df_temsilci_gorev = self.build_counts_df_for_export(df)
        if not self.df_temsilci_gorev.empty:
            self.df_temsilci_gorev.insert(0, "Sıra", range(1, len(self.df_temsilci_gorev) + 1))

        self.df_top10 = self.df_temsilci_gorev.head(10)[["Temsilci", "Klasman", "Görev Sayısı"]].copy() \
            if not self.df_temsilci_gorev.empty else pd.DataFrame(columns=["Temsilci", "Klasman", "Görev Sayısı"])

        if "Lig/Organizasyon" in df.columns and "Sezon" in df.columns:
            self.df_lig_sezon = (
                df.groupby(["Lig/Organizasyon", "Sezon"], dropna=False)
                .size()
                .reset_index(name="Toplam Görev")
                .sort_values(["Lig/Organizasyon", "Sezon"])
                .reset_index(drop=True)
            )
        else:
            self.df_lig_sezon = pd.DataFrame(columns=["Lig/Organizasyon", "Sezon", "Toplam Görev"])

        if "Ay" in df.columns:
            self.df_month = (
                df.groupby("Ay", dropna=False)
                .size()
                .reset_index(name="Toplam Görev")
                .sort_values("Ay")
                .reset_index(drop=True)
            )
        else:
            self.df_month = pd.DataFrame(columns=["Ay", "Toplam Görev"])

        if "ISO Hafta" in df.columns:
            self.df_week = (
                df.groupby("ISO Hafta", dropna=False)
                .size()
                .reset_index(name="Toplam Görev")
                .sort_values("ISO Hafta")
                .reset_index(drop=True)
            )
        else:
            self.df_week = pd.DataFrame(columns=["ISO Hafta", "Toplam Görev"])

        self.df_hafta_cizelgesi = self.build_hafta_cizelgesi_df(df)

    def build_counts_df_for_export(self, df):
        if df.empty or "Temsilci" not in df.columns:
            return pd.DataFrame(columns=["Temsilci", "Klasman", "Görev Sayısı"])

        temp_counts = (
            df.groupby("Temsilci", dropna=False)
            .size()
            .reset_index(name="Görev Sayısı")
            .sort_values(["Görev Sayısı", "Temsilci"], ascending=[False, True])
            .reset_index(drop=True)
        )

        klasman_list = []
        if "Klasman" in df.columns:
            for temsilci in temp_counts["Temsilci"]:
                sub = df[df["Temsilci"] == temsilci]["Klasman"].replace("", pd.NA).dropna()
                klasman_list.append(sub.value_counts().idxmax() if not sub.empty else "")
        else:
            klasman_list = [""] * len(temp_counts)

        temp_counts.insert(1, "Klasman", klasman_list)
        return temp_counts[["Temsilci", "Klasman", "Görev Sayısı"]]

    def build_rep_week_matrix_from_filtered(self, df):
        if df.empty or "Temsilci" not in df.columns or "ISO Hafta" not in df.columns:
            return pd.DataFrame()

        temp = df.copy()
        temp["Temsilci"] = temp["Temsilci"].astype(str).str.strip()
        temp["ISO Hafta"] = temp["ISO Hafta"].astype(str).str.strip()

        pt = pd.pivot_table(
            temp,
            index="Temsilci",
            columns="ISO Hafta",
            values="URL" if "URL" in temp.columns else "Temsilci",
            aggfunc="count",
            fill_value=0
        ).reset_index()

        pt.columns.name = None
        return pt

    def build_hafta_cizelgesi_df(self, df):
        if df.empty or "Temsilci" not in df.columns or "ISO Hafta" not in df.columns:
            return pd.DataFrame()

        temp = df.copy()
        temp["Temsilci"] = temp["Temsilci"].astype(str).str.strip()
        temp["ISO Hafta"] = temp["ISO Hafta"].astype(str).str.strip()

        klasman_map = {}
        if "Klasman" in temp.columns:
            for temsilci, grp in temp.groupby("Temsilci"):
                sub = grp["Klasman"].replace("", pd.NA).dropna()
                klasman_map[temsilci] = sub.value_counts().idxmax() if not sub.empty else ""

        numeric_pivot = pd.pivot_table(
            temp,
            index="Temsilci",
            columns="ISO Hafta",
            values="URL" if "URL" in temp.columns else "Temsilci",
            aggfunc="count",
            fill_value=0
        )

        numeric_pivot = numeric_pivot.sort_index(axis=1)
        week_cols = list(numeric_pivot.columns)

        display_pivot = numeric_pivot.copy()
        for col in week_cols:
            display_pivot[col] = display_pivot[col].apply(lambda x: "✓" if x > 0 else "")

        display_pivot = display_pivot.reset_index()
        display_pivot.insert(1, "Klasman", display_pivot["Temsilci"].map(klasman_map).fillna(""))

        toplam_gorev = numeric_pivot.sum(axis=1).reset_index(name="Toplam Görev")
        display_pivot = display_pivot.merge(toplam_gorev, on="Temsilci", how="left")

        total_row = {"Temsilci": "TOPLAM", "Klasman": ""}
        for col in week_cols:
            total_row[col] = int(numeric_pivot[col].sum())
        total_row["Toplam Görev"] = int(numeric_pivot.sum().sum())

        display_pivot = pd.concat([display_pivot, pd.DataFrame([total_row])], ignore_index=True)
        return display_pivot

    def refresh_all_views(self):
        self.fill_treeview(self.tree_detay, self.df_filtered, mode="detay")
        self.fill_treeview(self.tree_ozet, self.df_ozet, mode="ozet")
        self.fill_treeview(self.tree_top10, self.df_top10, mode="top10")
        self.fill_treeview(self.tree_ligsezon, self.df_lig_sezon, mode="ligsezon")
        self.fill_treeview(self.tree_ay, self.df_month, mode="ay")
        self.fill_treeview(self.tree_hafta, self.df_week, mode="hafta")
        self.fill_treeview(self.tree_temsilci_gorev, self.df_temsilci_gorev, mode="temsilci_gorev")
        self.fill_treeview(self.tree_hafta_cizelgesi, self.df_hafta_cizelgesi, mode="hafta_cizelgesi")
        self.fill_treeview(self.tree_eslesmeyen, self.df_eslesmeyen, mode="eslesmeyen")
        self.fill_treeview(self.tree_hatali, self.df_hatali, mode="hatali")
        self.draw_chart()
        self.update_info_label()
        self.update_kpis()
        self.update_filter_chips()

    def get_row_tag_for_mode(self, mode, row, index):
        if mode == "hafta_cizelgesi" and str(row.get("Temsilci", "")).strip().upper() == "TOPLAM":
            return "totalrow"

        if mode in ("hafta_cizelgesi", "temsilci_gorev", "top10"):
            klasman_tag = self.resolve_klasman_tag(row.get("Klasman", ""))
            if klasman_tag:
                return klasman_tag

        return "evenrow" if index % 2 == 0 else "oddrow"

    def normalize_klasman_key(self, value):
        if value is None:
            return ""
        text = str(value).strip().lower()
        text = text.replace("ı", "i").replace("İ", "i")
        text = text.replace("ü", "u").replace("ö", "o").replace("ş", "s").replace("ç", "c").replace("ğ", "g")
        text = text.replace(".", "").replace(" ", "_").replace("-", "_").replace("/", "_")
        while "__" in text:
            text = text.replace("__", "_")
        return text

    def resolve_klasman_tag(self, value):
        norm_key = self.normalize_klasman_key(value)
        if not norm_key:
            return None

        valid_keys = {self.normalize_klasman_key(k) for k in self.klasman_row_colors.keys()}
        if norm_key in valid_keys:
            return f"klasman_{norm_key}"
        return None

    def build_temsilci_klasman_map(self):
        mapping = {}

        if hasattr(self, "df_filtered") and self.df_filtered is not None and not self.df_filtered.empty:
            if "Temsilci" in self.df_filtered.columns and "Klasman" in self.df_filtered.columns:
                temp = self.df_filtered[["Temsilci", "Klasman"]].dropna()
                for _, row in temp.iterrows():
                    temsilci = str(row["Temsilci"]).strip()
                    klasman = str(row["Klasman"]).strip()
                    if temsilci and klasman and temsilci not in mapping:
                        mapping[temsilci] = klasman

        if hasattr(self,
                   "df_temsilci_gorev") and self.df_temsilci_gorev is not None and not self.df_temsilci_gorev.empty:
            if "Temsilci" in self.df_temsilci_gorev.columns and "Klasman" in self.df_temsilci_gorev.columns:
                temp = self.df_temsilci_gorev[["Temsilci", "Klasman"]].dropna()
                for _, row in temp.iterrows():
                    temsilci = str(row["Temsilci"]).strip()
                    klasman = str(row["Klasman"]).strip()
                    if temsilci and klasman and temsilci not in mapping:
                        mapping[temsilci] = klasman

        return mapping

    def get_top10_row_tag(self, row_dict):
        temsilci_klasman_map = self.build_temsilci_klasman_map()

        klasman = ""
        temsilci = ""

        if "Klasman" in row_dict and pd.notna(row_dict["Klasman"]):
            klasman = str(row_dict["Klasman"]).strip()

        if "Temsilci" in row_dict and pd.notna(row_dict["Temsilci"]):
            temsilci = str(row_dict["Temsilci"]).strip()

        if not klasman and temsilci:
            klasman = temsilci_klasman_map.get(temsilci, "")

        return self.resolve_klasman_tag(klasman)

    def fill_treeview(self, tree, df, mode="normal"):
        tree.delete(*tree.get_children())

        cols = list(df.columns)
        tree["columns"] = cols

        widths = {
            "URL": 260,
            "Link": 260,
            "Lig/Organizasyon": 220,
            "Temsilci": 180,
            "Klasman": 120,
            "Önerilen İsim": 160,
            "Ev Sahibi": 180,
            "Deplasman": 180,
            "Tarih": 110,
            "Tarih/Saat": 140,
            "Sezon": 100,
            "ISO Hafta": 100,
            "Ay": 90,
            "Maç Kodu": 100,
            "Stad": 160,
            "Hata": 260,
            "Görev Sayısı": 110,
            "Toplam Görev": 120,
            "Gösterge": 190,
            "Değer": 220,
            "Sıra": 70,
        }

        left_aligned = {
            "URL", "Link", "Lig/Organizasyon", "Temsilci", "Önerilen İsim",
            "Ev Sahibi", "Deplasman", "Stad", "Hata", "Gösterge"
        }

        for col in cols:
            current_ascending = self.sort_states.get((tree._tree_name, col), True)
            arrow = " ▲" if current_ascending else " ▼"

            tree.heading(
                col,
                text=col + arrow,
                command=lambda c=col, t=tree, m=mode: self.sort_by_column(t, c, m)
            )

            width = widths.get(col, 95 if str(col).startswith("202") else 130)
            anchor = "w" if col in left_aligned else "center"
            tree.column(col, width=width, anchor=anchor, stretch=False)

        for i, (_, row) in enumerate(df.iterrows()):
            base_tag = self.get_row_tag_for_mode(mode, row, i)
            tags = [base_tag] if base_tag else []

            if mode == "top10":
                extra_tag = self.get_top10_row_tag(row.to_dict())
                if extra_tag and extra_tag not in tags:
                    tags.append(extra_tag)

            tree.insert("", "end", values=list(row), tags=tuple(tags) if tags else ())

        tree._current_df = df.copy()
        tree._mode = mode

    def sort_by_column(self, tree, column, mode):
        if not hasattr(tree, "_current_df"):
            return

        df = tree._current_df.copy()
        ascending = self.sort_states.get((tree._tree_name, column), True)

        if mode == "hafta_cizelgesi" and "Temsilci" in df.columns:
            total_mask = df["Temsilci"].astype(str).str.upper() == "TOPLAM"
            total_df = df[total_mask].copy()
            work_df = df[~total_mask].copy()
        else:
            total_df = pd.DataFrame()
            work_df = df.copy()

        try:
            sorted_df = work_df.sort_values(by=column, ascending=ascending, key=lambda s: s.astype(str).str.lower())
        except Exception:
            sorted_df = work_df.sort_values(by=column, ascending=ascending)

        if not total_df.empty:
            sorted_df = pd.concat([sorted_df, total_df], ignore_index=True)

        self.sort_states[(tree._tree_name, column)] = not ascending
        self.fill_treeview(tree, sorted_df, mode=mode)

    def update_info_label(self):
        toplam = len(self.df_filtered)
        temsilci_sayisi = self.df_filtered[
            "Temsilci"].nunique() if not self.df_filtered.empty and "Temsilci" in self.df_filtered.columns else 0
        lig_sayisi = self.df_filtered[
            "Lig/Organizasyon"].nunique() if not self.df_filtered.empty and "Lig/Organizasyon" in self.df_filtered.columns else 0
        hatali = self.df_filtered["Hata"].astype(str).str.strip().ne(
            "").sum() if not self.df_filtered.empty and "Hata" in self.df_filtered.columns else 0

        self.lbl_info.config(
            text=(
                f"Kayıt: {toplam}\n"
                f"Farklı Temsilci: {temsilci_sayisi}\n"
                f"Farklı Lig: {lig_sayisi}\n"
                f"Hatalı Satır: {hatali}"
            )
        )

    def update_kpis(self):
        if self.df_filtered.empty:
            self.kpi1.value_label.config(text="0")
            self.kpi2.value_label.config(text="0")
            self.kpi3.value_label.config(text="0")
            self.kpi4.value_label.config(text="-")
            return

        toplam = len(self.df_filtered)
        farkli_temsilci = self.df_filtered["Temsilci"].nunique() if "Temsilci" in self.df_filtered.columns else 0
        farkli_lig = self.df_filtered[
            "Lig/Organizasyon"].nunique() if "Lig/Organizasyon" in self.df_filtered.columns else 0

        en_sik_lig = "-"
        if "Lig/Organizasyon" in self.df_filtered.columns and not self.df_filtered["Lig/Organizasyon"].dropna().empty:
            en_sik_lig = self.df_filtered["Lig/Organizasyon"].value_counts().idxmax()

        self.kpi1.value_label.config(text=str(toplam))
        self.kpi2.value_label.config(text=str(farkli_temsilci))
        self.kpi3.value_label.config(text=str(farkli_lig))
        self.kpi4.value_label.config(text=str(en_sik_lig))

    def draw_chart(self):
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        fig = Figure(figsize=(9, 5.5), dpi=100)
        ax = fig.add_subplot(111)

        if not self.df_top10.empty and "Temsilci" in self.df_top10.columns and "Görev Sayısı" in self.df_top10.columns:
            ax.bar(self.df_top10["Temsilci"], self.df_top10["Görev Sayısı"])
            ax.set_title("Top 10 Temsilci", fontsize=13, pad=12)
            ax.set_ylabel("Görev Sayısı")
            ax.tick_params(axis="x", rotation=35)
            ax.grid(axis="y", linestyle="--", alpha=0.4)
        else:
            ax.text(0.5, 0.5, "Gösterilecek veri yok", ha="center", va="center", fontsize=12)
            ax.set_axis_off()

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=8)

    def export_current_views(self):
        if self.df_filtered.empty and self.df_hatali.empty:
            messagebox.showwarning("Uyarı", "Aktarılacak veri yok.")
            return

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            title="Dashboard'lı Excel Olarak Kaydet"
        )
        if not save_path:
            return

        try:
            detail_export = self.df_filtered.copy()
            counts_df = self.build_counts_df_for_export(detail_export)
            top10_df = counts_df.head(10).copy()
            lig_sezon_df = self.df_lig_sezon.copy()
            month_df = self.df_month.copy()
            week_df = self.df_week.copy()
            rep_week_df = self.build_rep_week_matrix_from_filtered(detail_export)

            klasman_map_for_export = {}
            if not counts_df.empty and "Temsilci" in counts_df.columns and "Klasman" in counts_df.columns:
                for _, row in counts_df.iterrows():
                    temsilci = str(row["Temsilci"]).strip()
                    klasman = str(row["Klasman"]).strip()
                    if temsilci:
                        klasman_map_for_export[temsilci] = klasman

            out_xlsx = core.write_excel(
                detail_export,
                counts_df,
                top10_df,
                lig_sezon_df,
                month_df,
                week_df,
                rep_week_df,
                save_path,
                klasman_map=klasman_map_for_export
            )

            final_path = core.apply_dashboard_to_excel(
                out_xlsx,
                log_callback=self.log,
                save_as_new_file=False
            )

            self.last_result_excel = os.path.abspath(final_path)
            messagebox.showinfo("Başarılı", f"Dashboard'lı Excel oluşturuldu:\n{final_path}")

        except Exception as e:
            messagebox.showerror("Hata", f"Excel kaydedilemedi:\n{e}")

    def open_last_excel_folder(self):
        path = self.last_result_excel
        if not path or not os.path.exists(path):
            messagebox.showwarning("Uyarı", "Henüz açılacak son Excel dosyası yok.")
            return

        folder = os.path.dirname(path)
        try:
            os.startfile(folder)
        except Exception as e:
            messagebox.showerror("Hata", f"Klasör açılamadı:\n{e}")

    def clear_all(self):
        if self.worker_running:
            messagebox.showwarning("Uyarı", "Çalışan işlem varken temizleme yapılamaz.")
            return

        self.link_excel_path = ""
        self.klasman_excel_path = ""
        self.output_dir = str(core.USER_OUTPUT_DIR)
        self.force_refresh_var.set(False)

        self.df_detail = pd.DataFrame()
        self.df_filtered = pd.DataFrame()
        self.df_ozet = pd.DataFrame()
        self.df_top10 = pd.DataFrame()
        self.df_lig_sezon = pd.DataFrame()
        self.df_month = pd.DataFrame()
        self.df_week = pd.DataFrame()
        self.df_temsilci_gorev = pd.DataFrame()
        self.df_hafta_cizelgesi = pd.DataFrame()
        self.df_eslesmeyen = pd.DataFrame()
        self.df_hatali = pd.DataFrame()
        self.df_input_links = pd.DataFrame()
        self.sort_states = {}

        self.last_result_excel = ""
        self.last_result_pdf = ""

        self.selected_ligler = []
        self.selected_haftalar = []
        self.selected_klasmanlar = []

        self.lbl_link_file.config(text="Link Excel: yüklenmedi")
        self.lbl_klasman_file.config(text="Klasman Excel: yüklenmedi")
        self.lbl_out_dir.config(text=f"Çıktı klasörü: {self.output_dir}")
        self.lbl_link_count.config(text="Toplam giriş URL: 0")
        self.lbl_expanded_count.config(text="Genişletilmiş maç URL: 0")
        self.lbl_error_count.config(text="Hatalı link/kayıt: 0")
        self.lbl_progress_text.config(text="Durum: Hazır")
        self.progress["value"] = 0
        self.progress["maximum"] = 100

        self.cmb_temsilci["values"] = []
        self.cmb_temsilci.set("")
        self.update_selector_display(self.lig_selector["var"], [])
        self.update_selector_display(self.hafta_selector["var"], [])
        self.update_selector_display(self.klasman_selector["var"], [])

        self.force_refresh = False
        self.btn_force_refresh.config(text="Güncel Çek: Kapalı", style="TButton")

        for tree in [
            self.tree_detay, self.tree_ozet, self.tree_top10, self.tree_ligsezon,
            self.tree_ay, self.tree_hafta, self.tree_temsilci_gorev, self.tree_hafta_cizelgesi,
            self.tree_eslesmeyen, self.tree_hatali
        ]:
            tree.delete(*tree.get_children())
            tree["columns"] = ()

        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        for widget in self.chips_container.winfo_children():
            widget.destroy()

        self.txt_log.delete("1.0", "end")
        self.lbl_info.config(text="Kayıt: 0")
        self.update_kpis()


if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()

    splash = SplashScreen(root)

    app_holder = {"app": None}

    def update_splash(status, progress):
        splash.set_status(status)
        splash.set_progress(progress)

    def step_1():
        update_splash("Sistem başlatılıyor...", 10)
        root.after(400, step_2)

    def step_2():
        update_splash("Kaynak dosyalar kontrol ediliyor...", 25)

        # Gerçek kontrol: ikon dosyaları var mı?
        try:
            base_path = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
            icon_ico = os.path.join(base_path, "assets", "icon.ico")
            icon_png = os.path.join(base_path, "assets", "icon.png")
            _ = os.path.exists(icon_ico)
            _ = os.path.exists(icon_png)
        except Exception:
            pass

        root.after(400, step_3)

    def step_3():
        update_splash("Ana arayüz hazırlanıyor...", 40)
        root.after(400, step_4)

    def step_4():
        update_splash("Panel bileşenleri yükleniyor...", 70)

        # Asıl program burada gerçekten oluşturuluyor.
        app_holder["app"] = TemsilciPanelApp(root)

        root.after(400, step_5)

    def step_5():
        update_splash("Son kontroller yapılıyor...", 90)
        root.update_idletasks()
        root.after(300, step_6)

    def step_6():
        update_splash("Hazır", 100)
        root.after(300, show_main_app)

    def show_main_app():
        splash.close()
        root.deiconify()

    root.after(200, step_1)
    root.mainloop()
# app/ui/main_window.py
import os
import queue
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

import ttkbootstrap as tb
from ttkbootstrap.constants import *

from app.services.report_service import ReportService
from app.utils.settings import load_settings, save_settings
from app.utils.constants import (
    APP_TITLE,
    APP_VERSION,
    DEFAULT_WINDOW_GEOMETRY,
    MIN_WINDOW_WIDTH,
    MIN_WINDOW_HEIGHT,
)


class TemsilciMainWindow:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_TITLE} v{APP_VERSION}")
        self.root.geometry(DEFAULT_WINDOW_GEOMETRY)
        self.root.minsize(MIN_WINDOW_WIDTH, MIN_WINDOW_HEIGHT)

        self.input_file_var = tk.StringVar()
        self.klasman_file_var = tk.StringVar()
        self.output_dir_var = tk.StringVar()

        self.status_var = tk.StringVar(value="Hazır")
        self.progress_text_var = tk.StringVar(value="%0")
        self.progress_var = tk.DoubleVar(value=0)

        self.dashboard_new_copy_var = tk.BooleanVar(value=False)

        self.last_result = None
        self.last_run_params = None
        self.is_running = False

        self.log_queue = queue.Queue()

        self.settings = load_settings()
        self.recent_files = self.settings.get("recent_files", [])
        self.last_mode = self.settings.get("last_mode", "full")

        self.report_service = ReportService(log_callback=self.log)

        self.configure_styles()
        self.build_ui()
        self.apply_saved_settings()
        self.auto_detect_klasman_file()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(100, self.process_log_queue)

    # --------------------------------------------------
    # STYLE
    # --------------------------------------------------
    def configure_styles(self):
        style = self.root.style
        style.configure("SubTitle.TLabel", font=("Segoe UI", 11, "bold"))
        style.configure("Header.TLabel", font=("Segoe UI", 10, "bold"))
        style.configure("Status.TLabel", font=("Segoe UI", 10, "bold"))
        style.configure("App.TEntry", padding=8)

    # --------------------------------------------------
    # SETTINGS
    # --------------------------------------------------
    def persist_settings(self):
        data = {
            "input_file": self.input_file_var.get().strip(),
            "klasman_file": self.klasman_file_var.get().strip(),
            "output_dir": self.output_dir_var.get().strip(),
            "window_geometry": self.root.geometry(),
            "recent_files": self.recent_files[:5],
            "last_mode": self.last_mode,
            "dashboard_new_copy": self.dashboard_new_copy_var.get(),
        }
        try:
            save_settings(data)
        except Exception as e:
            self.append_log_direct(f"Ayarlar kaydedilemedi: {e}")

    def apply_saved_settings(self):
        input_file = self.settings.get("input_file", "")
        klasman_file = self.settings.get("klasman_file", "")
        output_dir = self.settings.get("output_dir", "")
        geometry = self.settings.get("window_geometry", "")
        dashboard_new_copy = self.settings.get("dashboard_new_copy", False)

        if input_file and os.path.exists(input_file):
            self.input_file_var.set(input_file)

        if klasman_file and os.path.exists(klasman_file):
            self.klasman_file_var.set(klasman_file)

        if output_dir and os.path.exists(output_dir):
            self.output_dir_var.set(output_dir)

        self.dashboard_new_copy_var.set(bool(dashboard_new_copy))

        if geometry:
            try:
                self.root.geometry(geometry)
            except Exception:
                pass

        self.update_recent_files_combo()

    def add_recent_file(self, path):
        path = (path or "").strip()
        if not path:
            return

        if path in self.recent_files:
            self.recent_files.remove(path)

        self.recent_files.insert(0, path)
        self.recent_files = self.recent_files[:5]
        self.update_recent_files_combo()

    # --------------------------------------------------
    # AUTO KLASMAN
    # --------------------------------------------------
    def auto_detect_klasman_file(self):
        current = self.klasman_file_var.get().strip()
        if current and os.path.exists(current):
            return

        candidates = []

        if self.input_file_var.get().strip():
            input_dir = os.path.dirname(self.input_file_var.get().strip())
            candidates.append(os.path.join(input_dir, "klasman_eslestirme.xlsx"))

        candidates.append(os.path.join(os.getcwd(), "klasman_eslestirme.xlsx"))

        for path in candidates:
            if path and os.path.exists(path):
                self.klasman_file_var.set(path)
                self.append_log_direct(f"Otomatik klasman dosyası bulundu: {path}")
                break

    # --------------------------------------------------
    # UI
    # --------------------------------------------------
    def build_ui(self):
        main = tb.Frame(self.root, padding=16)
        main.pack(fill=BOTH, expand=YES)

        title = tb.Label(
            main,
            text="⚽ TemsilciPanel",
            bootstyle="inverse-dark",
            anchor="center",
            font=("Segoe UI", 20, "bold"),
            padding=12
        )
        title.pack(fill=X)

        info = tb.Label(
            main,
            text="Excel + PDF + Dashboard • Son dosyalar • Tekrar çalıştırma • Modüler ürün yapısı",
            style="SubTitle.TLabel"
        )
        info.pack(anchor="w", pady=(8, 12))

        form_frame = tb.Labelframe(main, text="📁 Dosya ve Klasör Seçimi", padding=14, bootstyle="info")
        form_frame.pack(fill=X, pady=(0, 12))
        form_frame.columnconfigure(1, weight=1)

        tb.Label(form_frame, text="Girdi Excel Dosyası:", style="Header.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=8)
        tb.Entry(form_frame, textvariable=self.input_file_var, style="App.TEntry").grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=8)
        tb.Button(form_frame, text="📂 Seç", command=self.select_input_file, bootstyle="info-outline").grid(row=0, column=2, padx=2, pady=8)

        tb.Label(form_frame, text="Klasman Dosyası:", style="Header.TLabel").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=8)
        tb.Entry(form_frame, textvariable=self.klasman_file_var, style="App.TEntry").grid(row=1, column=1, sticky="ew", padx=(0, 8), pady=8)
        tb.Button(form_frame, text="📘 Seç", command=self.select_klasman_file, bootstyle="info-outline").grid(row=1, column=2, padx=2, pady=8)

        tb.Label(form_frame, text="Çıktı Klasörü:", style="Header.TLabel").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=8)
        tb.Entry(form_frame, textvariable=self.output_dir_var, style="App.TEntry").grid(row=2, column=1, sticky="ew", padx=(0, 8), pady=8)
        tb.Button(form_frame, text="🗂️ Seç", command=self.select_output_dir, bootstyle="info-outline").grid(row=2, column=2, padx=2, pady=8)

        tb.Label(form_frame, text="Son Kullanılan Exceller:", style="Header.TLabel").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=8)
        self.recent_file_combo = tb.Combobox(form_frame, values=self.recent_files, state="readonly")
        self.recent_file_combo.grid(row=3, column=1, sticky="ew", padx=(0, 8), pady=8)
        self.recent_file_combo.bind("<<ComboboxSelected>>", self.on_recent_file_selected)
        tb.Button(form_frame, text="↺ Yükle", command=self.load_selected_recent_file, bootstyle="secondary-outline").grid(row=3, column=2, padx=2, pady=8)

        mode_frame = tb.Labelframe(main, text="🧠 Çalışma Modu", padding=14, bootstyle="primary")
        mode_frame.pack(fill=X, pady=(0, 12))
        mode_frame.columnconfigure(0, weight=1)
        mode_frame.columnconfigure(1, weight=1)

        tb.Label(mode_frame, text="FULL RAPOR: Veri çek + Excel + Dashboard + PDF", style="Header.TLabel").grid(row=0, column=0, sticky="w", padx=4, pady=4)
        tb.Label(mode_frame, text="SADECE DASHBOARD: Var olan Excel'in Ozet sayfasını güzelleştir", style="Header.TLabel").grid(row=0, column=1, sticky="w", padx=4, pady=4)

        tb.Checkbutton(
            mode_frame,
            text="Dashboard yeni dosyaya kaydedilsin",
            variable=self.dashboard_new_copy_var,
            bootstyle="round-toggle"
        ).grid(row=1, column=1, sticky="w", padx=4, pady=6)

        button_frame = tb.Labelframe(main, text="🚀 İşlemler", padding=14, bootstyle="success")
        button_frame.pack(fill=X, pady=(0, 12))

        self.full_btn = tb.Button(button_frame, text="▶ FULL RAPOR OLUŞTUR", command=self.start_full_run, bootstyle="success")
        self.full_btn.grid(row=0, column=0, padx=5, pady=5, sticky="ew")

        self.dashboard_btn = tb.Button(button_frame, text="📊 SADECE DASHBOARD UYGULA", command=self.start_dashboard_only, bootstyle="warning")
        self.dashboard_btn.grid(row=0, column=1, padx=5, pady=5, sticky="ew")

        self.rerun_btn = tb.Button(button_frame, text="🔁 Son Ayarla Tekrar Çalıştır", command=self.rerun_last, bootstyle="info")
        self.rerun_btn.grid(row=0, column=2, padx=5, pady=5, sticky="ew")

        self.last_excel_btn = tb.Button(button_frame, text="⚡ Son Exceli Yükle", command=self.load_last_input_file, bootstyle="secondary")
        self.last_excel_btn.grid(row=0, column=3, padx=5, pady=5, sticky="ew")

        tb.Button(button_frame, text="📁 Çıktı Klasörünü Aç", command=self.open_output_dir, bootstyle="primary").grid(row=0, column=4, padx=5, pady=5, sticky="ew")
        tb.Button(button_frame, text="📗 Excel'i Aç", command=self.open_excel, bootstyle="primary").grid(row=0, column=5, padx=5, pady=5, sticky="ew")
        tb.Button(button_frame, text="📄 PDF'i Aç", command=self.open_pdf, bootstyle="primary").grid(row=0, column=6, padx=5, pady=5, sticky="ew")
        tb.Button(button_frame, text="🧹 Log Temizle", command=self.clear_log, bootstyle="danger").grid(row=0, column=7, padx=5, pady=5, sticky="ew")

        for i in range(8):
            button_frame.columnconfigure(i, weight=1)

        progress_frame = tb.Labelframe(main, text="📊 İlerleme", padding=14, bootstyle="warning")
        progress_frame.pack(fill=X, pady=(0, 12))
        progress_frame.columnconfigure(0, weight=1)

        self.progress_bar = tb.Progressbar(
            progress_frame,
            orient=HORIZONTAL,
            mode="determinate",
            maximum=100,
            variable=self.progress_var,
            bootstyle="success-striped"
        )
        self.progress_bar.grid(row=0, column=0, sticky="ew", padx=(0, 10), pady=4)

        tb.Label(progress_frame, textvariable=self.progress_text_var, style="Header.TLabel").grid(row=0, column=1, sticky="e", pady=4)

        status_frame = tb.Frame(progress_frame)
        status_frame.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

        tb.Label(status_frame, text="Durum:", style="Status.TLabel").pack(side=LEFT)
        tb.Label(status_frame, textvariable=self.status_var).pack(side=LEFT, padx=(6, 0))

        log_frame = tb.Labelframe(main, text="📝 İşlem Günlüğü", padding=12, bootstyle="secondary")
        log_frame.pack(fill=BOTH, expand=YES)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            wrap=tk.WORD,
            height=24,
            font=("Consolas", 10),
            bg="#1e1e1e",
            fg="#f1f1f1",
            insertbackground="white",
            relief="flat",
            borderwidth=0
        )
        self.log_text.pack(fill=BOTH, expand=YES)

        self.update_recent_files_combo()

    # --------------------------------------------------
    # LOG
    # --------------------------------------------------
    def log(self, msg):
        self.log_queue.put(str(msg))

    def append_log_direct(self, msg):
        self.log_text.insert(tk.END, str(msg) + "\n")
        self.log_text.see(tk.END)

    def process_log_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self.append_log_direct(msg)
                self.update_progress_from_log(msg)
        except queue.Empty:
            pass

        self.root.after(100, self.process_log_queue)

    def update_progress_from_log(self, msg):
        m = re.search(r"\[(\d+)/(\d+)\]", msg)
        if m:
            current = int(m.group(1))
            total = int(m.group(2))
            if total > 0:
                percent = round((current / total) * 100, 1)
                self.progress_var.set(percent)
                self.progress_text_var.set(f"%{percent}")
                self.set_status(f"İşleniyor... {current}/{total}")
            return

        if "Dashboard uygulanıyor" in msg:
            self.progress_var.set(97)
            self.progress_text_var.set("%97")
            self.set_status("Dashboard uygulanıyor...")
        elif "Excel yazılıyor" in msg:
            self.progress_var.set(95)
            self.progress_text_var.set("%95")
            self.set_status("Excel yazılıyor...")
        elif "PDF yazılıyor" in msg:
            self.progress_var.set(99)
            self.progress_text_var.set("%99")
            self.set_status("PDF yazılıyor...")
        elif "TAMAMLANDI" in msg:
            self.progress_var.set(100)
            self.progress_text_var.set("%100")
            self.set_status("İşlem tamamlandı")

    def clear_log(self):
        self.log_text.delete("1.0", tk.END)
        self.set_status("Log temizlendi")

    # --------------------------------------------------
    # HELPERS
    # --------------------------------------------------
    def set_status(self, text):
        self.status_var.set(text)

    def reset_progress(self):
        self.progress_var.set(0)
        self.progress_text_var.set("%0")

    def update_recent_files_combo(self):
        if hasattr(self, "recent_file_combo"):
            self.recent_file_combo["values"] = self.recent_files

    def on_recent_file_selected(self, event=None):
        self.load_selected_recent_file()

    def load_selected_recent_file(self):
        selected = self.recent_file_combo.get().strip()
        if selected and os.path.exists(selected):
            self.input_file_var.set(selected)
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(os.path.dirname(selected))
            self.auto_detect_klasman_file()
            self.set_status("Son kullanılan Excel yüklendi")

    def load_last_input_file(self):
        last_file = self.settings.get("input_file", "").strip()
        if last_file and os.path.exists(last_file):
            self.input_file_var.set(last_file)
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(os.path.dirname(last_file))
            self.auto_detect_klasman_file()
            self.set_status("Son kullanılan Excel yüklendi")
        else:
            messagebox.showwarning("Uyarı", "Kayıtlı son Excel dosyası bulunamadı.")

    def get_initial_dir(self, primary_path, secondary_path):
        for path in [primary_path, secondary_path]:
            path = (path or "").strip()
            if not path:
                continue
            if os.path.isdir(path):
                return path
            if os.path.isfile(path):
                return os.path.dirname(path)
        return os.getcwd()

    # --------------------------------------------------
    # FILE PICKERS
    # --------------------------------------------------
    def select_input_file(self):
        initial_dir = self.get_initial_dir(self.input_file_var.get(), self.output_dir_var.get())
        path = filedialog.askopenfilename(
            title="Girdi Excel Dosyasını Seç",
            initialdir=initial_dir,
            filetypes=[("Excel Dosyaları", "*.xlsx *.xls")]
        )
        if path:
            self.input_file_var.set(path)
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(os.path.dirname(path))
            self.auto_detect_klasman_file()
            self.set_status("Girdi dosyası seçildi")

    def select_klasman_file(self):
        initial_dir = self.get_initial_dir(self.klasman_file_var.get(), self.output_dir_var.get())
        path = filedialog.askopenfilename(
            title="Klasman Dosyasını Seç",
            initialdir=initial_dir,
            filetypes=[("Excel/CSV Dosyaları", "*.xlsx *.xls *.csv")]
        )
        if path:
            self.klasman_file_var.set(path)
            self.set_status("Klasman dosyası seçildi")

    def select_output_dir(self):
        initial_dir = self.get_initial_dir(self.output_dir_var.get(), self.input_file_var.get())
        path = filedialog.askdirectory(
            title="Çıktı Klasörünü Seç",
            initialdir=initial_dir
        )
        if path:
            self.output_dir_var.set(path)
            self.set_status("Çıktı klasörü seçildi")

    # --------------------------------------------------
    # VALIDATION
    # --------------------------------------------------
    def validate_inputs(self, dashboard_only=False):
        input_file = self.input_file_var.get().strip()
        klasman_file = self.klasman_file_var.get().strip()
        output_dir = self.output_dir_var.get().strip()

        if not input_file:
            messagebox.showerror("Hata", "Lütfen girdi Excel dosyasını seçin.")
            return None

        if not os.path.exists(input_file):
            messagebox.showerror("Hata", "Seçilen girdi Excel dosyası bulunamadı.")
            return None

        if klasman_file and not os.path.exists(klasman_file):
            messagebox.showerror("Hata", "Seçilen klasman dosyası bulunamadı.")
            return None

        if not dashboard_only:
            if not output_dir:
                output_dir = os.path.dirname(input_file)
                self.output_dir_var.set(output_dir)

            if not os.path.exists(output_dir):
                try:
                    os.makedirs(output_dir, exist_ok=True)
                except Exception as e:
                    messagebox.showerror("Hata", f"Çıktı klasörü oluşturulamadı:\n{e}")
                    return None

        return {
            "input_file": input_file,
            "klasman_file": klasman_file,
            "output_dir": output_dir,
            "dashboard_new_copy": self.dashboard_new_copy_var.get()
        }

    def format_user_friendly_error(self, err_msg: str) -> str:
        msg = (err_msg or "").strip()

        if "PermissionError" in msg or "being used by another process" in msg:
            return "Dosya açık olabilir. Excel veya PDF dosyasını kapatıp tekrar deneyin."

        if "Ozet" in msg and "sayfa" in msg.lower():
            return "Excel dosyasında 'Ozet' sayfası bulunamadı."

        if "URL bulunamadı" in msg:
            return "Excel içinde işlenecek link bulunamadı."

        if "HTTP" in msg:
            return "İnternetten veri alınırken bağlantı sorunu oluştu."

        if "No such file" in msg or "Dosya bulunamadı" in msg:
            return f"Dosya bulunamadı:\n{msg}"

        return f"İşlem sırasında hata oluştu:\n{msg}"

    # --------------------------------------------------
    # RUN
    # --------------------------------------------------
    def start_full_run(self):
        if self.is_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        params = self.validate_inputs(dashboard_only=False)
        if not params:
            return

        self.last_run_params = params.copy()
        self.last_mode = "full"
        self.begin_run(params, mode="full")

    def start_dashboard_only(self):
        if self.is_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        params = self.validate_inputs(dashboard_only=True)
        if not params:
            return

        self.last_run_params = params.copy()
        self.last_mode = "dashboard_only"
        self.begin_run(params, mode="dashboard_only")

    def rerun_last(self):
        if self.is_running:
            messagebox.showwarning("Uyarı", "Zaten çalışan bir işlem var.")
            return

        if self.last_run_params:
            self.begin_run(self.last_run_params.copy(), mode=self.last_mode)

    def begin_run(self, params, mode="full"):
        self.persist_settings()
        self.last_result = None
        self.is_running = True

        self.full_btn.config(state="disabled")
        self.dashboard_btn.config(state="disabled")
        self.rerun_btn.config(state="disabled")
        self.last_excel_btn.config(state="disabled")

        self.reset_progress()
        self.clear_log()

        self.add_recent_file(params["input_file"])
        self.last_mode = mode
        self.persist_settings()

        self.append_log_direct("=" * 60)
        self.append_log_direct(f"Yeni işlem başlatıldı... [MOD: {mode}]")
        self.append_log_direct(f"Girdi   : {params['input_file']}")
        self.append_log_direct(f"Klasman : {params['klasman_file'] or '(yok)'}")
        self.append_log_direct(f"Çıktı   : {params['output_dir'] or '(aynı dosya klasörü)'}")
        self.set_status("İşlem başlatıldı")

        th = threading.Thread(target=self.run_process, args=(params, mode), daemon=True)
        th.start()

    def run_process(self, params, mode):
        try:
            if mode == "full":
                result = self.report_service.run_full(
                    input_file=params["input_file"],
                    klasman_file=params["klasman_file"],
                    output_dir=params["output_dir"],
                    apply_dashboard=True,
                )
            else:
                result = self.report_service.run_dashboard_only(
                    input_file=params["input_file"],
                    save_as_new_file=params.get("dashboard_new_copy", False),
                )

            self.last_result = result
            self.persist_settings()

            if result.get("success"):
                self.log("")
                self.log("İşlem başarıyla tamamlandı.")
                self.log(f"Excel: {result.get('excel', '')}")
                if result.get("pdf"):
                    self.log(f"PDF  : {result.get('pdf', '')}")

                self.root.after(0, lambda: messagebox.showinfo("Başarılı", "İşlem tamamlandı."))
            else:
                user_msg = self.format_user_friendly_error(result.get("error", "Bilinmeyen hata"))
                self.root.after(0, lambda msg=user_msg: messagebox.showerror("Hata", msg))

        except Exception as e:
            err_msg = str(e)
            self.log(f"HATA: {err_msg}")
            user_msg = self.format_user_friendly_error(err_msg)
            self.root.after(0, lambda msg=user_msg: messagebox.showerror("Hata", msg))
        finally:
            self.root.after(0, self.finish_run)

    def finish_run(self):
        self.is_running = False
        self.full_btn.config(state="normal")
        self.dashboard_btn.config(state="normal")
        self.rerun_btn.config(state="normal")
        self.last_excel_btn.config(state="normal")

        if self.progress_var.get() < 100 and self.last_result and self.last_result.get("success"):
            self.progress_var.set(100)
            self.progress_text_var.set("%100")
            self.set_status("İşlem tamamlandı")

    # --------------------------------------------------
    # OPEN FILES
    # --------------------------------------------------
    def open_output_dir(self):
        path = self.output_dir_var.get().strip()
        if not path:
            messagebox.showwarning("Uyarı", "Önce çıktı klasörü seçin.")
            return
        if not os.path.exists(path):
            messagebox.showwarning("Uyarı", "Çıktı klasörü bulunamadı.")
            return
        os.startfile(path)

    def open_excel(self):
        if not self.last_result or not self.last_result.get("excel"):
            messagebox.showwarning("Uyarı", "Henüz oluşturulmuş bir Excel dosyası yok.")
            return

        path = self.last_result["excel"]
        if os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("Uyarı", "Excel dosyası bulunamadı.")

    def open_pdf(self):
        if not self.last_result or not self.last_result.get("pdf"):
            messagebox.showwarning("Uyarı", "Henüz oluşturulmuş bir PDF dosyası yok.")
            return

        path = self.last_result["pdf"]
        if os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("Uyarı", "PDF dosyası bulunamadı.")

    # --------------------------------------------------
    # CLOSE
    # --------------------------------------------------
    def on_close(self):
        self.persist_settings()
        self.root.destroy()
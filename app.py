"""
app.py — Interfaz gráfica para OCR de Certificados y Notificaciones.
Motor: Gemini Vision 2.5-flash  |  Backend: ocr_campos.py
Portable: copia app.py + ocr_campos.py a cualquier PC con Python.
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
import queue
import json
import sys
import io
import math
from pathlib import Path

# ── Backend ────────────────────────────────────────────────────────────────────
sys.path.insert(0, str(Path(__file__).parent))
import ocr_campos as ocr

# ── Config persistence ─────────────────────────────────────────────────────────
CONFIG_FILE = Path(__file__).parent / "app_config.json"

def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {
        "api_key": "",
        "model": "gemini-2.5-flash",
        "workers": 10,
        "f1_folders": [],
        "f2_folders": [],
        "output_dir": str(Path(__file__).parent / "EXTRACCION_OCR"),
    }

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

# ── Colores ────────────────────────────────────────────────────────────────────
BG       = "#1e1e2e"
BG2      = "#2a2a3e"
BG3      = "#313145"
ACCENT   = "#7c3aed"
ACCENT2  = "#6d28d9"
GREEN    = "#10b981"
RED      = "#ef4444"
YELLOW   = "#f59e0b"
FG       = "#e2e8f0"
FG2      = "#94a3b8"
MONO     = ("Consolas", 9)
SANS     = ("Segoe UI", 10)
SANS_SM  = ("Segoe UI", 9)
SANS_LG  = ("Segoe UI", 12, "bold")

# ── App principal ──────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("OCR Certificados & Notificaciones")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(780, 680)

        self.cfg = load_config()
        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.running = False

        self._build_ui()
        self._load_cfg_to_ui()
        self.after(100, self._poll_log)

    # ── Construcción de UI ─────────────────────────────────────────────────────
    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(3, weight=1)

        # Título
        hdr = tk.Frame(self, bg=ACCENT, pady=8)
        hdr.grid(row=0, column=0, sticky="ew")
        tk.Label(hdr, text="  OCR · Certificados & Notificaciones",
                 font=("Segoe UI", 13, "bold"), bg=ACCENT, fg="white").pack(side="left")
        tk.Label(hdr, text="Gemini 2.5 Flash  ", font=SANS_SM, bg=ACCENT, fg="#c4b5fd").pack(side="right")

        # Panel de configuración
        cfg_frame = tk.Frame(self, bg=BG, padx=16, pady=10)
        cfg_frame.grid(row=1, column=0, sticky="ew")
        cfg_frame.columnconfigure(1, weight=1)
        self._build_config(cfg_frame)

        # Panel de carpetas
        folders_frame = tk.Frame(self, bg=BG, padx=16, pady=4)
        folders_frame.grid(row=2, column=0, sticky="ew")
        folders_frame.columnconfigure(0, weight=1)
        folders_frame.columnconfigure(1, weight=1)
        self._build_folders(folders_frame)

        # Botones de acción
        btn_frame = tk.Frame(self, bg=BG, padx=16, pady=8)
        btn_frame.grid(row=3, column=0, sticky="ew")
        self._build_buttons(btn_frame)

        # Log terminal
        log_frame = tk.Frame(self, bg=BG, padx=16, pady=0)
        log_frame.grid(row=4, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(1, weight=1)
        self.rowconfigure(4, weight=1)
        self._build_log(log_frame)

        # Status bar
        self.status_var = tk.StringVar(value="Listo.")
        status = tk.Label(self, textvariable=self.status_var, font=SANS_SM,
                          bg=BG3, fg=FG2, anchor="w", padx=10, pady=4)
        status.grid(row=5, column=0, sticky="ew")

    def _build_config(self, parent):
        row = 0

        # API Key
        tk.Label(parent, text="API Key Gemini:", font=SANS_SM, bg=BG, fg=FG2).grid(
            row=row, column=0, sticky="w", pady=3)
        key_frame = tk.Frame(parent, bg=BG)
        key_frame.grid(row=row, column=1, sticky="ew", pady=3)
        key_frame.columnconfigure(0, weight=1)
        self.api_key_var = tk.StringVar()
        self.key_entry = tk.Entry(key_frame, textvariable=self.api_key_var,
                                  show="•", font=MONO, bg=BG2, fg=FG,
                                  insertbackground=FG, relief="flat",
                                  highlightthickness=1, highlightcolor=ACCENT,
                                  highlightbackground=BG3)
        self.key_entry.grid(row=0, column=0, sticky="ew", ipady=5, padx=(0,4))
        self.show_key = False
        tk.Button(key_frame, text="👁", command=self._toggle_key,
                  font=SANS_SM, bg=BG3, fg=FG2, relief="flat",
                  activebackground=ACCENT, cursor="hand2", width=3).grid(row=0, column=1)
        row += 1

        # Modelo + Workers
        tk.Label(parent, text="Modelo:", font=SANS_SM, bg=BG, fg=FG2).grid(
            row=row, column=0, sticky="w", pady=3)
        mw = tk.Frame(parent, bg=BG)
        mw.grid(row=row, column=1, sticky="w", pady=3)
        self.model_var = tk.StringVar()
        model_cb = ttk.Combobox(mw, textvariable=self.model_var, width=22,
                                 values=["gemini-2.5-flash","gemini-2.0-flash-lite",
                                         "gemini-2.5-pro"], state="readonly")
        model_cb.pack(side="left", padx=(0,16))
        tk.Label(mw, text="Hilos paralelos:", font=SANS_SM, bg=BG, fg=FG2).pack(side="left")
        self.workers_var = tk.IntVar()
        tk.Spinbox(mw, from_=1, to=30, textvariable=self.workers_var,
                   width=4, font=SANS_SM, bg=BG2, fg=FG,
                   buttonbackground=BG3, relief="flat").pack(side="left", padx=4)
        row += 1

        # Salida
        tk.Label(parent, text="Carpeta salida:", font=SANS_SM, bg=BG, fg=FG2).grid(
            row=row, column=0, sticky="w", pady=3)
        out_frame = tk.Frame(parent, bg=BG)
        out_frame.grid(row=row, column=1, sticky="ew", pady=3)
        out_frame.columnconfigure(0, weight=1)
        self.output_var = tk.StringVar()
        tk.Entry(out_frame, textvariable=self.output_var, font=SANS_SM,
                 bg=BG2, fg=FG, relief="flat", insertbackground=FG,
                 highlightthickness=1, highlightcolor=ACCENT,
                 highlightbackground=BG3).grid(row=0, column=0, sticky="ew", ipady=4, padx=(0,4))
        tk.Button(out_frame, text="📁", command=self._browse_output,
                  font=SANS_SM, bg=BG3, fg=FG2, relief="flat",
                  activebackground=ACCENT, cursor="hand2", width=3).grid(row=0, column=1)

    def _build_folders(self, parent):
        for col, (label, color, attr) in enumerate([
            ("📄 FLUJO 1 — Certificados", "#7c3aed", "f1_list"),
            ("📋 FLUJO 2 — Notificaciones", "#0891b2", "f2_list"),
        ]):
            f = tk.LabelFrame(parent, text=f"  {label}  ",
                              font=SANS_SM, bg=BG, fg=color,
                              labelanchor="nw", bd=1, relief="groove",
                              highlightthickness=0)
            f.grid(row=0, column=col, sticky="nsew", padx=(0,8) if col==0 else 0, pady=4)
            f.columnconfigure(0, weight=1)
            f.rowconfigure(0, weight=1)

            lb = tk.Listbox(f, font=SANS_SM, bg=BG2, fg=FG,
                            selectbackground=ACCENT, selectforeground="white",
                            relief="flat", height=4, activestyle="none",
                            highlightthickness=0)
            lb.grid(row=0, column=0, columnspan=2, sticky="nsew", padx=6, pady=6)
            setattr(self, attr, lb)

            sb = ttk.Scrollbar(f, orient="horizontal", command=lb.xview)
            sb.grid(row=1, column=0, columnspan=2, sticky="ew", padx=6)
            lb.config(xscrollcommand=sb.set)

            btn_add = tk.Button(f, text="+ Agregar carpeta",
                                command=lambda a=attr: self._add_folder(a),
                                font=SANS_SM, bg=color, fg="white",
                                relief="flat", cursor="hand2", padx=8, pady=3,
                                activebackground=ACCENT2)
            btn_add.grid(row=2, column=0, sticky="w", padx=6, pady=6)

            btn_del = tk.Button(f, text="✕ Quitar",
                                command=lambda a=attr: self._del_folder(a),
                                font=SANS_SM, bg=BG3, fg=FG2,
                                relief="flat", cursor="hand2", padx=8, pady=3)
            btn_del.grid(row=2, column=1, sticky="e", padx=6, pady=6)

    def _build_buttons(self, parent):
        parent.columnconfigure(0, weight=1)

        # Barra de progreso
        self.progress_var = tk.DoubleVar()
        self.progress = ttk.Progressbar(parent, variable=self.progress_var,
                                         maximum=100, length=300)
        self.progress.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0,8))

        self.run_btn = tk.Button(parent, text="▶  EJECUTAR OCR",
                                 command=self._run,
                                 font=("Segoe UI", 11, "bold"),
                                 bg=GREEN, fg="white", relief="flat",
                                 activebackground="#059669", cursor="hand2",
                                 padx=24, pady=8)
        self.run_btn.grid(row=1, column=0, sticky="w")

        self.stop_btn = tk.Button(parent, text="⏹  DETENER",
                                  command=self._stop,
                                  font=SANS_SM, bg=RED, fg="white",
                                  relief="flat", activebackground="#dc2626",
                                  cursor="hand2", padx=12, pady=8,
                                  state="disabled")
        self.stop_btn.grid(row=1, column=1, sticky="w", padx=8)

        tk.Button(parent, text="🗑  Limpiar log",
                  command=self._clear_log,
                  font=SANS_SM, bg=BG3, fg=FG2,
                  relief="flat", cursor="hand2",
                  padx=12, pady=8).grid(row=1, column=2, sticky="e")

    def _build_log(self, parent):
        tk.Label(parent, text="Log de ejecución", font=SANS_SM,
                 bg=BG, fg=FG2).grid(row=0, column=0, sticky="w", pady=(4,2))

        log_bg = tk.Frame(parent, bg=BG3, padx=1, pady=1)
        log_bg.grid(row=1, column=0, sticky="nsew")
        log_bg.columnconfigure(0, weight=1)
        log_bg.rowconfigure(0, weight=1)

        self.log_text = tk.Text(log_bg, font=MONO, bg="#0d0d1a", fg="#a6e3a1",
                                insertbackground=FG, relief="flat",
                                wrap="none", state="disabled",
                                highlightthickness=0)
        self.log_text.grid(row=0, column=0, sticky="nsew")

        # Tags de color para el log
        self.log_text.tag_config("ok",    foreground="#a6e3a1")
        self.log_text.tag_config("error", foreground="#f38ba8")
        self.log_text.tag_config("warn",  foreground="#f9e2af")
        self.log_text.tag_config("info",  foreground="#89b4fa")
        self.log_text.tag_config("head",  foreground="#cba6f7", font=("Consolas",9,"bold"))

        ys = ttk.Scrollbar(log_bg, orient="vertical", command=self.log_text.yview)
        ys.grid(row=0, column=1, sticky="ns")
        xs = ttk.Scrollbar(log_bg, orient="horizontal", command=self.log_text.xview)
        xs.grid(row=1, column=0, sticky="ew")
        self.log_text.config(yscrollcommand=ys.set, xscrollcommand=xs.set)

    # ── Config UI ──────────────────────────────────────────────────────────────
    def _load_cfg_to_ui(self):
        self.api_key_var.set(self.cfg.get("api_key", ""))
        self.model_var.set(self.cfg.get("model", "gemini-2.5-flash"))
        self.workers_var.set(self.cfg.get("workers", 10))
        self.output_var.set(self.cfg.get("output_dir", ""))
        for p in self.cfg.get("f1_folders", []):
            self.f1_list.insert("end", p)
        for p in self.cfg.get("f2_folders", []):
            self.f2_list.insert("end", p)

    def _collect_cfg(self):
        return {
            "api_key":    self.api_key_var.get().strip(),
            "model":      self.model_var.get(),
            "workers":    self.workers_var.get(),
            "output_dir": self.output_var.get().strip(),
            "f1_folders": list(self.f1_list.get(0, "end")),
            "f2_folders": list(self.f2_list.get(0, "end")),
        }

    def _toggle_key(self):
        self.show_key = not self.show_key
        self.key_entry.config(show="" if self.show_key else "•")

    def _browse_output(self):
        d = filedialog.askdirectory(title="Selecciona carpeta de salida")
        if d:
            self.output_var.set(d)

    def _add_folder(self, attr):
        d = filedialog.askdirectory(title="Selecciona carpeta de PDFs")
        if d:
            lb = getattr(self, attr)
            if d not in lb.get(0, "end"):
                lb.insert("end", d)

    def _del_folder(self, attr):
        lb = getattr(self, attr)
        sel = lb.curselection()
        if sel:
            lb.delete(sel[0])

    # ── Log ────────────────────────────────────────────────────────────────────
    def _log(self, msg: str, tag="ok"):
        self.log_queue.put((msg, tag))

    def _poll_log(self):
        try:
            while True:
                msg, tag = self.log_queue.get_nowait()
                self.log_text.config(state="normal")
                self.log_text.insert("end", msg + "\n", tag)
                self.log_text.see("end")
                self.log_text.config(state="disabled")
        except queue.Empty:
            pass
        self.after(80, self._poll_log)

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    # ── Ejecución ──────────────────────────────────────────────────────────────
    def _run(self):
        cfg = self._collect_cfg()

        if not cfg["api_key"]:
            messagebox.showerror("Error", "Ingresa la API Key de Gemini."); return
        if not cfg["f1_folders"] and not cfg["f2_folders"]:
            messagebox.showerror("Error", "Agrega al menos una carpeta en Flujo 1 o Flujo 2."); return
        if not cfg["output_dir"]:
            messagebox.showerror("Error", "Selecciona la carpeta de salida."); return

        save_config(cfg)

        # Configurar backend
        ocr.GEMINI_API_KEY = cfg["api_key"]
        ocr.GEMINI_MODEL   = cfg["model"]
        ocr.WORKERS        = cfg["workers"]

        out_dir = Path(cfg["output_dir"])
        out_dir.mkdir(parents=True, exist_ok=True)
        ocr.EXCEL_OUT = out_dir / "EXTRACCION_OCR.xlsx"
        ocr.LOG_FILE  = out_dir / "ocr_campos_log.json"

        f1_folders = [Path(p) for p in cfg["f1_folders"]]
        f2_folders = [Path(p) for p in cfg["f2_folders"]]

        self.stop_event.clear()
        self.running = True
        self.run_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.progress_var.set(0)

        # Redirigir print → log queue
        log_q = self.log_queue

        class QueueWriter:
            def write(self, s):
                s = s.rstrip("\n")
                if not s:
                    return
                tag = ("error" if "ERROR" in s or "retry" in s.lower()
                       else "head"  if s.startswith("---") or s.startswith("===")
                       else "warn"  if "?" in s and "fecha" in s.lower()
                       else "info"  if s.startswith("  0 ya") or "procesando" in s.lower()
                       else "ok")
                log_q.put((s, tag))
            def flush(self): pass

        import sys as _sys
        old_stdout = _sys.stdout
        _sys.stdout = QueueWriter()

        stop_ev = self.stop_event

        def run_thread():
            try:
                log = ocr.load_log()
                f1_pdfs = ocr.collect_pdfs(f1_folders)
                f2_pdfs = ocr.collect_pdfs(f2_folders)
                total = len(f1_pdfs) + len(f2_pdfs)
                done  = [0]

                self.log_queue.put(("=== OCR EXTRACTOR — Gemini Vision ===", "head"))
                self.log_queue.put((f"Modelo: {cfg['model']}  |  Hilos: {cfg['workers']}", "info"))
                self.log_queue.put((f"F1: {len(f1_pdfs)} PDFs  |  F2: {len(f2_pdfs)} PDFs", "info"))
                self.log_queue.put((f"Salida: {ocr.EXCEL_OUT}", "info"))
                self.log_queue.put(("", "ok"))

                orig_worker = ocr.process_batch.__wrapped__ if hasattr(ocr.process_batch, '__wrapped__') else None

                # Patch process_batch para inyectar stop_event y progreso
                from concurrent.futures import ThreadPoolExecutor, as_completed as asc

                def patched_batch(pdfs, fn, log_dict, log_key):
                    cached  = [log_dict[log_key][str(p)] for p in pdfs if str(p) in log_dict[log_key]]
                    pending = [p for p in pdfs if str(p) not in log_dict[log_key]]
                    results = list(cached)
                    done[0] += len(cached)
                    if not pending:
                        return results
                    print(f"  {len(cached)} en cache. Procesando {len(pending)} con {cfg['workers']} hilos...", flush=True)
                    def worker(pdf_path):
                        if stop_ev.is_set():
                            return {"nombre": pdf_path.name, "error": "Detenido", "ruta_orig": str(pdf_path)}
                        r = fn(pdf_path)
                        with ocr.LOG_LOCK:
                            log_dict[log_key][str(pdf_path)] = r
                            ocr.save_log(log_dict)
                        return r
                    with ThreadPoolExecutor(max_workers=cfg['workers'], thread_name_prefix="gemini") as ex:
                        futures = {ex.submit(worker, p): p for p in pending}
                        for future in asc(futures):
                            if stop_ev.is_set():
                                ex.shutdown(wait=False, cancel_futures=True)
                                break
                            try:
                                r = future.result()
                            except Exception as e:
                                pdf = futures[future]
                                r = {"nombre": pdf.name, "error": str(e), "ruta_orig": str(pdf)}
                            results.append(r)
                            done[0] += 1
                            pct = done[0] * 100 / total if total else 0
                            self.progress_var.set(pct)
                            fecha = r.get("fecha_insp") or r.get("fecha_str") or "?"
                            tipo  = r.get("tipo") or r.get("procedimiento") or "?"
                            err   = f"  ERR:{r.get('error','')[:40]}" if r.get("error") else ""
                            print(f"  [{done[0]:>5}/{total}] {r['nombre'][:45]:<45}  {fecha}  {tipo}{err}", flush=True)
                    return results

                if f1_pdfs:
                    print("--- FLUJO 1: Certificados ---", flush=True)
                    f1_r = patched_batch(f1_pdfs, ocr.process_flujo1, log, "f1")
                else:
                    f1_r = []

                if not stop_ev.is_set() and f2_pdfs:
                    print("\n--- FLUJO 2: Notificaciones ---", flush=True)
                    f2_r = patched_batch(f2_pdfs, ocr.process_flujo2, log, "f2")
                else:
                    f2_r = []

                if not stop_ev.is_set():
                    print("\nGenerando Excel...", flush=True)
                    ocr.make_excel(f1_r, f2_r)
                    ok1 = sum(1 for r in f1_r if r.get("tipo") and r.get("fecha_insp"))
                    ok2 = sum(1 for r in f2_r if r.get("procedimiento") and r.get("fecha_str"))
                    print(f"F1: {ok1}/{len(f1_r)} OK  |  F2: {ok2}/{len(f2_r)} OK", flush=True)
                    print(f"Excel: {ocr.EXCEL_OUT}", flush=True)
                    self.log_queue.put(("✓ PROCESO COMPLETO", "head"))
                else:
                    self.log_queue.put(("⏹ Proceso detenido por el usuario.", "warn"))

            except Exception as e:
                self.log_queue.put((f"ERROR FATAL: {e}", "error"))
            finally:
                _sys.stdout = old_stdout
                self.running = False
                self.after(0, lambda: self.run_btn.config(state="normal"))
                self.after(0, lambda: self.stop_btn.config(state="disabled"))
                self.after(0, lambda: self.status_var.set("Listo."))

        t = threading.Thread(target=run_thread, daemon=True)
        t.start()
        self.status_var.set("Procesando...")

    def _stop(self):
        if self.running:
            self.stop_event.set()
            self.status_var.set("Deteniendo (espera que terminen los hilos actuales)...")
            self._log("⏹  Señal de parada enviada...", "warn")

# ── Main ───────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    # Centrar ventana
    app.update_idletasks()
    w, h = 860, 720
    x = (app.winfo_screenwidth()  - w) // 2
    y = (app.winfo_screenheight() - h) // 2
    app.geometry(f"{w}x{h}+{x}+{y}")
    app.mainloop()

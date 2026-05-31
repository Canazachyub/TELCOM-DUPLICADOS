"""
organizar_semestres.py — Organiza PDFs en carpetas por semestre.

Lee ocr_campos_log.json (generado por ocr_campos.py / app.py) y
copia o mueve cada PDF a su carpeta destino semestral:

  DESTINO_BASE / Certificados  / YYYY-S1 / archivo.pdf
  DESTINO_BASE / Notificaciones / YYYY-S2 / archivo.pdf

PDFs sin fecha → DESTINO_BASE / _SIN_FECHA / Certificados|Notificaciones /
"""
import sys, io as _io
if hasattr(sys.stdout, "buffer"):
    sys.stdout = _io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import json, shutil, threading, queue
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from collections import defaultdict

# ── Colores (mismo estilo que app.py) ─────────────────────────────────────────
BG      = "#1e1e2e"
BG2     = "#2a2a3e"
BG3     = "#313145"
ACCENT  = "#0891b2"
ACCENT2 = "#0e7490"
GREEN   = "#10b981"
RED     = "#ef4444"
YELLOW  = "#f59e0b"
FG      = "#e2e8f0"
FG2     = "#94a3b8"
MONO    = ("Consolas", 9)
SANS    = ("Segoe UI", 10)
SANS_SM = ("Segoe UI", 9)
SANS_LG = ("Segoe UI", 12, "bold")

CONFIG_FILE = Path(__file__).parent / "organizar_config.json"

def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return json.load(f)
    base = str(Path(__file__).parent)
    return {
        "log_file":    str(Path(base) / "ocr_campos_log.json"),
        "destino":     str(Path(base) / "NTCSER_POR_FECHA"),
        "operacion":   "copiar",
        "sin_fecha":   True,
    }

def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

# ── Lógica de organización ─────────────────────────────────────────────────────
def safe_dest(dest_dir: Path, filename: str) -> Path:
    p = dest_dir / filename
    if not p.exists():
        return p
    stem, suf = Path(filename).stem, Path(filename).suffix
    n = 2
    while True:
        p = dest_dir / f"{stem}_{n}{suf}"
        if not p.exists():
            return p
        n += 1

def load_log(log_path: Path) -> dict:
    with open(log_path, encoding="utf-8") as f:
        return json.load(f)

def build_plan(log: dict, destino: Path, incluir_sin_fecha: bool) -> list[dict]:
    """Devuelve lista de tareas: {src, dst, flujo, semestre, skip_reason}."""
    plan = []

    for flujo, flujo_label, fecha_key, tipo_key in [
        ("f1", "Certificados",   "fecha_insp",  "tipo"),
        ("f2", "Notificaciones", "fecha_str",   "procedimiento"),
    ]:
        for key, r in log.get(flujo, {}).items():
            if r.get("error"):
                continue
            src = Path(r.get("ruta_orig", ""))
            if not src.name:
                continue

            ruta_dest = r.get("ruta_dest", "").strip()
            fecha     = r.get(fecha_key, "").strip()

            if ruta_dest and fecha:
                dst_dir  = Path(ruta_dest)
                semestre = dst_dir.name        # "2025-S1"
                plan.append({
                    "src":        src,
                    "dst_dir":    dst_dir,
                    "flujo":      flujo_label,
                    "semestre":   semestre,
                    "skip_reason": "",
                })
            elif incluir_sin_fecha:
                dst_dir = destino / "_SIN_FECHA" / flujo_label
                plan.append({
                    "src":        src,
                    "dst_dir":    dst_dir,
                    "flujo":      flujo_label,
                    "semestre":   "_SIN_FECHA",
                    "skip_reason": "",
                })
            # else: omitir

    return plan

def preview_stats(plan: list[dict]) -> dict:
    """Agrupa el plan para mostrar resumen."""
    stats = defaultdict(lambda: defaultdict(int))
    for t in plan:
        stats[t["flujo"]][t["semestre"]] += 1
    return stats

def ejecutar_plan(plan: list[dict], operacion: str,
                  log_q: queue.Queue, stop_ev: threading.Event):
    """Copia o mueve según `operacion`. Emite mensajes al log_q."""
    total  = len(plan)
    moved  = skipped = errors = 0
    fn     = shutil.copy2 if operacion == "copiar" else shutil.move

    for i, t in enumerate(plan, 1):
        if stop_ev.is_set():
            log_q.put(("⏹  Detenido por el usuario.", "warn", i, total))
            break

        src     = t["src"]
        dst_dir = t["dst_dir"]

        if not src.exists():
            log_q.put((f"  NO EXISTE: {src.name}", "warn", i, total))
            skipped += 1
            continue

        try:
            dst_dir.mkdir(parents=True, exist_ok=True)
            dst = safe_dest(dst_dir, src.name)
            fn(str(src), str(dst))
            moved += 1
            log_q.put((f"  [{i:>5}/{total}] {src.name:<48}  → {t['flujo']}/{t['semestre']}", "ok", i, total))
        except Exception as e:
            errors += 1
            log_q.put((f"  ERROR {src.name}: {e}", "error", i, total))

    log_q.put((f"\nRESULTADO: {moved} {'copiados' if operacion=='copiar' else 'movidos'} | "
               f"{skipped} no encontrados | {errors} errores", "head", total, total))
    log_q.put(("__DONE__", "ok", total, total))

# ── Interfaz ───────────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Organizar PDFs por Semestre")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(780, 660)

        self.cfg       = load_config()
        self.log_queue = queue.Queue()
        self.stop_ev   = threading.Event()
        self.running   = False
        self._plan     = []

        self._build_ui()
        self._load_cfg()
        self.after(80, self._poll_log)

    # ── UI ─────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(4, weight=1)

        # Título
        hdr = tk.Frame(self, bg=ACCENT, pady=8)
        hdr.grid(row=0, column=0, sticky="ew")
        tk.Label(hdr, text="  Organizar PDFs por Semestre",
                 font=("Segoe UI", 13, "bold"), bg=ACCENT, fg="white").pack(side="left")
        tk.Label(hdr, text="NTCSER  ",
                 font=SANS_SM, bg=ACCENT, fg="#bae6fd").pack(side="right")

        # Config
        cfg_f = tk.Frame(self, bg=BG, padx=16, pady=10)
        cfg_f.grid(row=1, column=0, sticky="ew")
        cfg_f.columnconfigure(1, weight=1)
        self._build_config(cfg_f)

        # Opciones
        opt_f = tk.Frame(self, bg=BG, padx=16, pady=4)
        opt_f.grid(row=2, column=0, sticky="ew")
        self._build_options(opt_f)

        # Resumen / preview
        prev_f = tk.Frame(self, bg=BG, padx=16, pady=4)
        prev_f.grid(row=3, column=0, sticky="ew")
        prev_f.columnconfigure(0, weight=1)
        self._build_preview(prev_f)

        # Botones
        btn_f = tk.Frame(self, bg=BG, padx=16, pady=6)
        btn_f.grid(row=4, column=0, sticky="ew")
        self._build_buttons(btn_f)

        # Log
        log_f = tk.Frame(self, bg=BG, padx=16, pady=0)
        log_f.grid(row=5, column=0, sticky="nsew")
        log_f.columnconfigure(0, weight=1)
        log_f.rowconfigure(1, weight=1)
        self.rowconfigure(5, weight=1)
        self._build_log(log_f)

        # Status bar
        self.status_var = tk.StringVar(value="Listo.")
        tk.Label(self, textvariable=self.status_var, font=SANS_SM,
                 bg=BG3, fg=FG2, anchor="w", padx=10, pady=4
                 ).grid(row=6, column=0, sticky="ew")

    def _build_config(self, p):
        def row_entry(r, label, var_attr, browse_cmd):
            tk.Label(p, text=label, font=SANS_SM, bg=BG, fg=FG2).grid(
                row=r, column=0, sticky="w", pady=3)
            f = tk.Frame(p, bg=BG); f.grid(row=r, column=1, sticky="ew", pady=3)
            f.columnconfigure(0, weight=1)
            var = tk.StringVar()
            setattr(self, var_attr, var)
            tk.Entry(f, textvariable=var, font=SANS_SM, bg=BG2, fg=FG,
                     relief="flat", insertbackground=FG,
                     highlightthickness=1, highlightcolor=ACCENT,
                     highlightbackground=BG3
                     ).grid(row=0, column=0, sticky="ew", ipady=4, padx=(0,4))
            tk.Button(f, text="📁", command=browse_cmd, font=SANS_SM,
                      bg=BG3, fg=FG2, relief="flat",
                      activebackground=ACCENT, cursor="hand2", width=3
                      ).grid(row=0, column=1)

        row_entry(0, "Archivo log JSON:", "log_var",  self._browse_log)
        row_entry(1, "Carpeta destino:",  "dest_var", self._browse_dest)

    def _build_options(self, p):
        tk.Label(p, text="Operación:", font=SANS_SM, bg=BG, fg=FG2).pack(side="left")
        self.op_var = tk.StringVar(value="copiar")
        for val, txt in [("copiar","Copiar (recomendado)"), ("mover","Mover")]:
            tk.Radiobutton(p, text=txt, variable=self.op_var, value=val,
                           font=SANS_SM, bg=BG, fg=FG,
                           selectcolor=BG2, activebackground=BG,
                           activeforeground=FG).pack(side="left", padx=8)

        self.sin_fecha_var = tk.BooleanVar(value=True)
        tk.Checkbutton(p, text="Incluir PDFs sin fecha → _SIN_FECHA/",
                       variable=self.sin_fecha_var,
                       font=SANS_SM, bg=BG, fg=FG2,
                       selectcolor=BG2, activebackground=BG
                       ).pack(side="left", padx=24)

    def _build_preview(self, p):
        tk.Label(p, text="Vista previa", font=SANS_SM, bg=BG, fg=FG2
                 ).grid(row=0, column=0, sticky="w", pady=(2,2))

        self.preview_text = tk.Text(p, font=MONO, bg=BG2, fg=FG,
                                    height=7, relief="flat",
                                    state="disabled", highlightthickness=0,
                                    wrap="none")
        self.preview_text.grid(row=1, column=0, sticky="ew")
        self.preview_text.tag_config("head",  foreground="#cba6f7",
                                     font=("Consolas", 9, "bold"))
        self.preview_text.tag_config("ok",    foreground="#a6e3a1")
        self.preview_text.tag_config("warn",  foreground="#f9e2af")

        tk.Button(p, text="🔍  Calcular vista previa",
                  command=self._do_preview,
                  font=SANS_SM, bg=BG3, fg=FG2,
                  relief="flat", cursor="hand2", padx=10, pady=4
                  ).grid(row=2, column=0, sticky="w", pady=(4,0))

    def _build_buttons(self, p):
        p.columnconfigure(0, weight=1)
        self.progress_var = tk.DoubleVar()
        ttk.Progressbar(p, variable=self.progress_var,
                        maximum=100).grid(row=0, column=0, columnspan=3,
                                          sticky="ew", pady=(0,8))

        self.run_btn = tk.Button(p, text="▶  EJECUTAR",
                                 command=self._run,
                                 font=("Segoe UI", 11, "bold"),
                                 bg=GREEN, fg="white", relief="flat",
                                 activebackground="#059669",
                                 cursor="hand2", padx=24, pady=8)
        self.run_btn.grid(row=1, column=0, sticky="w")

        self.stop_btn = tk.Button(p, text="⏹  DETENER",
                                  command=self._stop,
                                  font=SANS_SM, bg=RED, fg="white",
                                  relief="flat", activebackground="#dc2626",
                                  cursor="hand2", padx=12, pady=8,
                                  state="disabled")
        self.stop_btn.grid(row=1, column=1, sticky="w", padx=8)

        tk.Button(p, text="🗑  Limpiar log",
                  command=self._clear_log,
                  font=SANS_SM, bg=BG3, fg=FG2,
                  relief="flat", cursor="hand2",
                  padx=12, pady=8).grid(row=1, column=2, sticky="e")

    def _build_log(self, p):
        tk.Label(p, text="Log de ejecución", font=SANS_SM,
                 bg=BG, fg=FG2).grid(row=0, column=0, sticky="w", pady=(4,2))

        bg_f = tk.Frame(p, bg=BG3, padx=1, pady=1)
        bg_f.grid(row=1, column=0, sticky="nsew")
        bg_f.columnconfigure(0, weight=1)
        bg_f.rowconfigure(0, weight=1)

        self.log_text = tk.Text(bg_f, font=MONO, bg="#0d0d1a", fg="#a6e3a1",
                                relief="flat", wrap="none", state="disabled",
                                highlightthickness=0)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        self.log_text.tag_config("ok",    foreground="#a6e3a1")
        self.log_text.tag_config("error", foreground="#f38ba8")
        self.log_text.tag_config("warn",  foreground="#f9e2af")
        self.log_text.tag_config("info",  foreground="#89b4fa")
        self.log_text.tag_config("head",  foreground="#cba6f7",
                                 font=("Consolas",9,"bold"))

        ys = ttk.Scrollbar(bg_f, orient="vertical", command=self.log_text.yview)
        ys.grid(row=0, column=1, sticky="ns")
        xs = ttk.Scrollbar(bg_f, orient="horizontal", command=self.log_text.xview)
        xs.grid(row=1, column=0, sticky="ew")
        self.log_text.config(yscrollcommand=ys.set, xscrollcommand=xs.set)

    # ── Config helpers ─────────────────────────────────────────────────────────
    def _load_cfg(self):
        self.log_var.set(self.cfg.get("log_file", ""))
        self.dest_var.set(self.cfg.get("destino", ""))
        self.op_var.set(self.cfg.get("operacion", "copiar"))
        self.sin_fecha_var.set(self.cfg.get("sin_fecha", True))

    def _collect_cfg(self):
        return {
            "log_file":  self.log_var.get().strip(),
            "destino":   self.dest_var.get().strip(),
            "operacion": self.op_var.get(),
            "sin_fecha": self.sin_fecha_var.get(),
        }

    def _browse_log(self):
        p = filedialog.askopenfilename(
            title="Selecciona ocr_campos_log.json",
            filetypes=[("JSON", "*.json"), ("Todos", "*.*")])
        if p:
            self.log_var.set(p)

    def _browse_dest(self):
        d = filedialog.askdirectory(title="Carpeta destino NTCSER_POR_FECHA")
        if d:
            self.dest_var.set(d)

    # ── Vista previa ───────────────────────────────────────────────────────────
    def _do_preview(self):
        cfg = self._collect_cfg()
        log_path = Path(cfg["log_file"])
        if not log_path.exists():
            messagebox.showerror("Error", f"No existe el log:\n{log_path}"); return

        try:
            log  = load_log(log_path)
            plan = build_plan(log, Path(cfg["destino"]),
                              cfg["sin_fecha"])
            self._plan = plan
        except Exception as e:
            messagebox.showerror("Error leyendo log", str(e)); return

        stats = preview_stats(plan)
        total = len(plan)

        self.preview_text.config(state="normal")
        self.preview_text.delete("1.0", "end")

        self.preview_text.insert("end",
            f"Total a {'copiar' if cfg['operacion']=='copiar' else 'mover'}: {total} PDFs\n",
            "head")

        for flujo in ["Certificados", "Notificaciones"]:
            sub = stats.get(flujo, {})
            if not sub:
                continue
            sub_total = sum(sub.values())
            self.preview_text.insert("end", f"\n  {flujo}/  ({sub_total:,})\n", "head")
            for sem in sorted(sub.keys()):
                tag = "warn" if sem == "_SIN_FECHA" else "ok"
                self.preview_text.insert("end",
                    f"    {'└──' if sem==sorted(sub.keys())[-1] else '├──'} "
                    f"{sem}/   {sub[sem]:>5,} PDFs\n", tag)

        self.preview_text.config(state="disabled")
        self.status_var.set(f"Vista previa: {total} PDFs calculados.")

    # ── Ejecución ──────────────────────────────────────────────────────────────
    def _run(self):
        cfg = self._collect_cfg()

        if not cfg["log_file"]:
            messagebox.showerror("Error", "Selecciona el archivo log JSON."); return
        if not Path(cfg["log_file"]).exists():
            messagebox.showerror("Error", f"No existe:\n{cfg['log_file']}"); return
        if not cfg["destino"]:
            messagebox.showerror("Error", "Selecciona la carpeta destino."); return

        # Calcular plan si no está
        if not self._plan:
            try:
                log  = load_log(Path(cfg["log_file"]))
                self._plan = build_plan(log, Path(cfg["destino"]), cfg["sin_fecha"])
            except Exception as e:
                messagebox.showerror("Error", str(e)); return

        if not self._plan:
            messagebox.showinfo("Sin datos", "No hay PDFs para organizar."); return

        op = cfg["operacion"]
        total = len(self._plan)
        if not messagebox.askyesno(
            "Confirmar",
            f"{'Copiar' if op=='copiar' else 'MOVER'} {total:,} PDFs\n"
            f"Destino: {cfg['destino']}\n\n¿Continuar?"
        ):
            return

        save_config(cfg)
        self.stop_ev.clear()
        self.running = True
        self.run_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.progress_var.set(0)
        self.status_var.set(f"{'Copiando' if op=='copiar' else 'Moviendo'}...")

        plan = list(self._plan)
        log_q = self.log_queue

        def worker():
            log_q.put((f"=== {'COPIANDO' if op=='copiar' else 'MOVIENDO'} {total:,} PDFs ===",
                       "head", 0, total))
            ejecutar_plan(plan, op, log_q, self.stop_ev)

        threading.Thread(target=worker, daemon=True).start()

    def _stop(self):
        if self.running:
            self.stop_ev.set()
            self.status_var.set("Deteniendo...")
            self._log("⏹  Señal de parada...", "warn")

    # ── Log ────────────────────────────────────────────────────────────────────
    def _log(self, msg, tag="ok"):
        self.log_queue.put((msg, tag, 0, 1))

    def _poll_log(self):
        total_ref = [1]
        try:
            while True:
                item = self.log_queue.get_nowait()
                msg, tag, done, total = item
                if total > 0:
                    total_ref[0] = total
                    self.progress_var.set(done * 100 / total)
                if msg == "__DONE__":
                    self.running = False
                    self.run_btn.config(state="normal")
                    self.stop_btn.config(state="disabled")
                    self.status_var.set("Listo.")
                    self._plan = []
                else:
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


# ── Main ───────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.update_idletasks()
    w, h = 820, 700
    x = (app.winfo_screenwidth()  - w) // 2
    y = (app.winfo_screenheight() - h) // 2
    app.geometry(f"{w}x{h}+{x}+{y}")
    app.mainloop()

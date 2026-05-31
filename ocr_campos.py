"""
ocr_campos.py  —  Extracción OCR con Gemini Vision (multihilo).

Flujo 1 (Certificados ROP-05):
  stitch(crop_fecha + crop_tipo) → Gemini → {fecha, tipo}

Flujo 2 (Notificaciones NTCSE):
  crop_fila → Gemini → {fecha, procedimiento}

Salida: EXTRACCION_OCR.xlsx con ruta original + ruta destino sugerida.
Resumible: el log JSON guarda progreso por PDF.
"""
import sys, io as _io
if hasattr(sys.stdout, "buffer"):
    sys.stdout = _io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import json, re, time, base64, threading, random
import urllib.request
from pathlib import Path
from datetime import datetime
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed

import fitz
from PIL import Image
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Configuración (sobreescribible desde GUI) ──────────────────────────────────
GEMINI_API_KEY = ""
GEMINI_MODEL   = "gemini-2.5-flash"
WORKERS        = 10
DELAY          = 0.5
RETRY          = 6
RENDER_DPI     = 200
SEP_HEIGHT     = 12

# Rutas de salida (sobreescribibles desde GUI)
EXCEL_OUT = Path("EXTRACCION_OCR.xlsx")
LOG_FILE  = Path("ocr_campos_log.json")

def get_gemini_url():
    return (f"https://generativelanguage.googleapis.com/v1beta/models/"
            f"{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}")
# Recortes (x1%, y1%, x2%, y2%)
CROP_F1_FECHA = (0.60, 0.11, 0.93, 0.22)
CROP_F1_TIPO  = (0.74, 0.87, 1.00, 1.00)
CROP_F2_ROW   = (0.02, 0.38, 0.98, 0.62)  # más amplio para layouts variables

MESES_ES = {
    "enero":1,"febrero":2,"marzo":3,"abril":4,"mayo":5,"junio":6,
    "julio":7,"agosto":8,"septiembre":9,"octubre":10,"noviembre":11,"diciembre":12,
    "ene":1,"feb":2,"mar":3,"abr":4,"may":5,"jun":6,
    "jul":7,"ago":8,"sep":9,"oct":10,"nov":11,"dic":12,
}
MESES_OUT = {1:"01-Ene",2:"02-Feb",3:"03-Mar",4:"04-Abr",5:"05-May",6:"06-Jun",
             7:"07-Jul",8:"08-Ago",9:"09-Sep",10:"10-Oct",11:"11-Nov",12:"12-Dic"}

TIPOS_VALIDOS = {"P227","NTCSE","NTCSER","RECLAMO","OTRO"}
DESTINO_BASE  = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\NTCSER_POR_FECHA")

# ── Gemini ─────────────────────────────────────────────────────────────────────
def _gemini_call(img: Image.Image, prompt: str) -> str:
    buf = _io.BytesIO(); img.save(buf, "PNG")
    b64 = base64.standard_b64encode(buf.getvalue()).decode()
    payload = json.dumps({
        "contents": [{"parts": [
            {"inline_data": {"mime_type": "image/png", "data": b64}},
            {"text": prompt}
        ]}],
        "generationConfig": {
            "temperature": 0,
            "maxOutputTokens": 512,
            "thinkingConfig": {"thinkingBudget": 0}
        }
    }).encode()
    req = urllib.request.Request(get_gemini_url(), data=payload,
        headers={"Content-Type": "application/json"}, method="POST")
    with urllib.request.urlopen(req, timeout=40) as r:
        result = json.loads(r.read())
    return result["candidates"][0]["content"]["parts"][0]["text"].strip()

def gemini_call(img: Image.Image, prompt: str) -> str:
    """Llama a Gemini con reintentos y backoff para 429."""
    last = None
    for attempt in range(RETRY):
        try:
            return _gemini_call(img, prompt)
        except Exception as e:
            last = e
            is_429 = "429" in str(e)
            base  = 20 if is_429 and attempt == 0 else (10 if is_429 else 3 * (2 ** attempt))
            jitter = random.uniform(0, base * 0.5)
            wait   = base + jitter
            print(f"    [{threading.current_thread().name}] retry {attempt+1}: {'RateLimit' if is_429 else str(e)[:50]} — {wait:.1f}s", flush=True)
            time.sleep(wait)
    raise last

# ── Imagen ─────────────────────────────────────────────────────────────────────
def pdf_page_image(pdf_path: Path) -> Image.Image:
    doc = fitz.open(str(pdf_path))
    pix = doc[0].get_pixmap(matrix=fitz.Matrix(RENDER_DPI/72, RENDER_DPI/72), alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    doc.close()
    return img

def crop_pct(img: Image.Image, x1p, y1p, x2p, y2p) -> Image.Image:
    w, h = img.size
    return img.crop((int(w*x1p), int(h*y1p), int(w*x2p), int(h*y2p)))

def stitch(top: Image.Image, bot: Image.Image) -> Image.Image:
    w = max(top.width, bot.width)
    h = top.height + SEP_HEIGHT + bot.height
    canvas = Image.new("RGB", (w, h), (255, 255, 255))
    canvas.paste(Image.new("RGB", (w, SEP_HEIGHT), (200, 0, 0)), (0, top.height))
    canvas.paste(top, (0, 0))
    canvas.paste(bot, (0, top.height + SEP_HEIGHT))
    return canvas

# ── Parsers ────────────────────────────────────────────────────────────────────
_JSON_RE = re.compile(r"\{[^{}]+\}", re.DOTALL)

def extract_json(text: str) -> dict:
    text = re.sub(r"```(?:json)?", "", text).strip()
    m = _JSON_RE.search(text)
    if m:
        try:
            return json.loads(m.group())
        except json.JSONDecodeError:
            pass
    return {}

def parse_iso_date(s: str) -> str:
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(s or ""))
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return ""

def normalize_tipo(s: str) -> str:
    s = str(s or "").strip().upper().replace(" ", "").replace(".", "")
    return s if s in TIPOS_VALIDOS else (s if s else "")

def ruta_destino(subfolder: str, fecha_str: str) -> str:
    """Genera ruta destino por semestre: DESTINO/Subfolder/YYYY-S1 o YYYY-S2."""
    if not fecha_str:
        return ""
    try:
        dt  = datetime.strptime(fecha_str, "%Y-%m-%d")
        sem = "S1" if dt.month <= 6 else "S2"
        return str(DESTINO_BASE / subfolder / f"{dt.year}-{sem}")
    except Exception:
        return ""

# ── Prompts ────────────────────────────────────────────────────────────────────
PROMPT_F1 = (
    "This image has TWO sections separated by a RED BAR:\n"
    "TOP: form field with a handwritten verification date (YYYY-MM-DD).\n"
    "BOTTOM: service type checkboxes — exactly one is marked/checked.\n"
    "Options: P227, NTCSE, NTCSER, RECLAMO, OTRO\n"
    'Reply ONLY with valid JSON: {"fecha": "YYYY-MM-DD", "tipo": "NTCSER"}\n'
    'Use "" if you cannot read a value.'
)

PROMPT_F2 = (
    "This image is from a meter verification notification document.\n"
    "Find TWO things:\n"
    "1. DATE: Look for a line starting with 'Dicho trabajo se realizara el dia' followed by a date in Spanish "
    "(e.g. '24 de Febrero de 2025'). Convert to YYYY-MM-DD.\n"
    "2. PROCEDURE: Look for the word 'Procedimiento' followed by a code. "
    "Common values: NTCSE-R, NTCSE, NTCSER, P227, RECLAMO. "
    "It usually appears on the same line as the date, at the right side.\n"
    'Reply ONLY with valid JSON: {"fecha": "YYYY-MM-DD", "procedimiento": "NTCSE-R"}\n'
    'Use "" if a value is not visible in the image.'
)

# ── Log thread-safe ────────────────────────────────────────────────────────────
LOG_LOCK = threading.Lock()

def load_log() -> dict:
    if LOG_FILE.exists():
        with open(LOG_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {"f1": {}, "f2": {}}

def save_log(log: dict):
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=2, default=str)

# ── Procesamiento individual ───────────────────────────────────────────────────
def process_flujo1(pdf_path: Path) -> dict:
    r = {"nombre": pdf_path.name, "carpeta": pdf_path.parent.name,
         "ruta_orig": str(pdf_path), "fecha_insp": "", "tipo": "",
         "ruta_dest": "", "gemini_raw": "", "error": ""}
    try:
        img     = pdf_page_image(pdf_path)
        c_fecha = crop_pct(img, *CROP_F1_FECHA)
        c_tipo  = crop_pct(img, *CROP_F1_TIPO)
        raw     = gemini_call(stitch(c_fecha, c_tipo), PROMPT_F1)
        time.sleep(DELAY)

        data  = extract_json(raw)
        fecha = parse_iso_date(data.get("fecha", ""))
        tipo  = normalize_tipo(data.get("tipo", ""))

        r.update({"fecha_insp": fecha, "tipo": tipo,
                  "ruta_dest": ruta_destino("Certificados", fecha),
                  "gemini_raw": raw})
    except Exception as e:
        r["error"] = str(e)
    return r

def process_flujo2(pdf_path: Path) -> dict:
    r = {"nombre": pdf_path.name, "carpeta": pdf_path.parent.name,
         "ruta_orig": str(pdf_path), "fecha_str": "", "procedimiento": "",
         "ruta_dest": "", "gemini_raw": "", "error": ""}
    try:
        img   = pdf_page_image(pdf_path)
        c_row = crop_pct(img, *CROP_F2_ROW)
        raw   = gemini_call(c_row, PROMPT_F2)
        time.sleep(DELAY)

        data  = extract_json(raw)
        fecha = parse_iso_date(data.get("fecha", ""))
        proc  = str(data.get("procedimiento", "")).strip().upper()

        r.update({"fecha_str": fecha, "procedimiento": proc,
                  "ruta_dest": ruta_destino("Notificaciones", fecha),
                  "gemini_raw": raw})
    except Exception as e:
        r["error"] = str(e)
    return r

# ── Procesamiento en paralelo ──────────────────────────────────────────────────
def _is_complete(r: dict) -> bool:
    """True si el resultado tiene todos los campos clave."""
    if r.get("error"):
        return False
    if "fecha_insp" in r:   # flujo 1
        return bool(r.get("fecha_insp") and r.get("tipo"))
    return bool(r.get("fecha_str") and r.get("procedimiento"))  # flujo 2

def process_batch(pdfs: list, fn, log: dict, log_key: str) -> list:
    """Procesa en paralelo. Los incompletos (fecha o tipo vacío) se reintentan."""
    total   = len(pdfs)
    results = []

    # Separar: completos (usar cache), incompletos (reintentar), nuevos
    complete = []
    retry    = []
    pending  = []
    for p in pdfs:
        key = str(p)
        if key not in log[log_key]:
            pending.append(p)
        elif _is_complete(log[log_key][key]):
            complete.append(log[log_key][key])
        else:
            retry.append(p)   # estaban en cache pero incompletos

    print(f"  Cache completos: {len(complete)} | A reintentar: {len(retry)} | Nuevos: {len(pending)}", flush=True)
    results = list(complete)
    done    = len(complete)
    to_process = retry + pending

    if not to_process:
        return results

    def worker(pdf_path):
        r = fn(pdf_path)
        with LOG_LOCK:
            log[log_key][str(pdf_path)] = r
            save_log(log)
        return r

    with ThreadPoolExecutor(max_workers=WORKERS, thread_name_prefix="gemini") as ex:
        futures = {ex.submit(worker, p): p for p in to_process}
        for future in as_completed(futures):
            try:
                r = future.result()
            except Exception as e:
                pdf = futures[future]
                r = {"nombre": pdf.name, "error": str(e), "ruta_orig": str(pdf)}
            results.append(r)
            done += 1
            fecha = r.get("fecha_insp") or r.get("fecha_str") or "?"
            tipo  = r.get("tipo") or r.get("procedimiento") or "?"
            flag  = " [REINTENTO]" if futures[future] in retry else ""
            err   = f"  ERR:{r.get('error','')[:30]}" if r.get("error") else ""
            print(f"  [{done:>5}/{total}] {r['nombre'][:48]:<48}  {fecha}  {tipo}{flag}{err}", flush=True)

    return results

# ── Excel ──────────────────────────────────────────────────────────────────────
def make_excel(f1_rows: list, f2_rows: list):
    wb = openpyxl.Workbook()
    hdr_fill  = PatternFill("solid", fgColor="1F3864")
    ok_fill   = PatternFill("solid", fgColor="E2EFDA")
    err_fill  = PatternFill("solid", fgColor="FFCCCC")
    warn_fill = PatternFill("solid", fgColor="FFFACD")
    man_fill  = PatternFill("solid", fgColor="FFE4B5")
    alt_fill  = PatternFill("solid", fgColor="F2F2F2")
    hdr_font  = Font(bold=True, color="FFFFFF", size=10)
    body_font = Font(size=9)
    thin = Side(style="thin", color="CCCCCC")
    brd  = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_sheet(ws, rows, cols):
        for ci, (h, _, w2) in enumerate(cols, 1):
            c = ws.cell(1, ci, h)
            c.fill, c.font = hdr_fill, hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = brd
            ws.column_dimensions[get_column_letter(ci)].width = w2
        ws.row_dimensions[1].height = 28
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}1"

        for ri, r in enumerate(rows, 2):
            has_err  = bool(r.get("error"))
            no_fecha = not r.get("fecha_insp", r.get("fecha_str", ""))
            no_tipo  = not r.get("tipo", r.get("procedimiento", ""))
            fill = (err_fill  if has_err  else
                    warn_fill if no_tipo  else
                    man_fill  if no_fecha else
                    ok_fill   if ri % 2 != 0 else alt_fill)
            for ci, (_, key, _) in enumerate(cols, 1):
                val = ri - 1 if key == "n" else r.get(key, "")
                c = ws.cell(ri, ci, "" if val is None else val)
                c.font, c.border = body_font, brd
                c.alignment = Alignment(vertical="center")
                c.fill = fill
            ws.row_dimensions[ri].height = 16

    ws1 = wb.active; ws1.title = "Certificados"
    write_sheet(ws1, f1_rows, [
        ("N°",              "n",          6),
        ("Nombre PDF",      "nombre",     50),
        ("Carpeta Origen",  "carpeta",    22),
        ("Fecha Inspec.",   "fecha_insp", 14),
        ("Tipo Servicio",   "tipo",       13),
        ("Ruta Origen",     "ruta_orig",  65),
        ("Ruta Destino",    "ruta_dest",  65),
        ("Gemini Raw",      "gemini_raw", 55),
        ("Error",           "error",      35),
    ])

    ws2 = wb.create_sheet("Notificaciones")
    write_sheet(ws2, f2_rows, [
        ("N°",              "n",              6),
        ("Nombre PDF",      "nombre",         50),
        ("Carpeta Origen",  "carpeta",        22),
        ("Fecha Trabajo",   "fecha_str",      14),
        ("Procedimiento",   "procedimiento",  15),
        ("Ruta Origen",     "ruta_orig",      65),
        ("Ruta Destino",    "ruta_dest",      65),
        ("Gemini Raw",      "gemini_raw",     55),
        ("Error",           "error",          35),
    ])

    # Resumen
    ws3 = wb.create_sheet("Resumen"); ws3.title = "Resumen"
    ws3["A1"] = "EXTRACCIÓN OCR — NTCSER 2025"
    ws3["A1"].font = Font(bold=True, size=14)
    ws3["A2"] = f"Modelo: {GEMINI_MODEL}  |  Hilos: {WORKERS}  |  thinkingBudget: 0"
    ws3["A2"].font = Font(italic=True, size=9, color="555555")

    def bloque(rows, label, row0, tipo_key, fecha_key):
        total = len(rows)
        ok    = sum(1 for r in rows if r.get(tipo_key) and r.get(fecha_key) and not r.get("error"))
        sin_f = sum(1 for r in rows if not r.get(fecha_key) and not r.get("error"))
        sin_t = sum(1 for r in rows if not r.get(tipo_key) and not r.get("error"))
        con_e = sum(1 for r in rows if r.get("error"))
        ws3.cell(row0,   1, label).font = Font(bold=True, size=11)
        for i, (lbl, val) in enumerate([
            ("Total PDFs", total), ("Fecha + tipo OK", ok),
            ("Sin fecha", sin_f), ("Sin tipo/proc", sin_t), ("Errores", con_e)
        ], row0+1):
            ws3.cell(i, 1, lbl); ws3.cell(i, 2, val)

    bloque(f1_rows, "CERTIFICADOS",    4, "tipo", "fecha_insp")
    bloque(f2_rows, "NOTIFICACIONES", 12, "procedimiento", "fecha_str")

    ws3.cell(20, 1, "Distribución Tipos F1:").font = Font(bold=True)
    for i, (t, c) in enumerate(sorted(Counter(
        r.get("tipo","") for r in f1_rows if r.get("tipo")).items()), 21):
        ws3.cell(i, 1, t); ws3.cell(i, 2, c)

    ws3.cell(28, 1, "Distribución Proc F2:").font = Font(bold=True)
    for i, (p, c) in enumerate(sorted(Counter(
        r.get("procedimiento","") for r in f2_rows if r.get("procedimiento")).items()), 29):
        ws3.cell(i, 1, p); ws3.cell(i, 2, c)

    ws3.cell(36, 1, "Leyenda:").font = Font(bold=True)
    for i, (clr, desc) in enumerate([
        ("E2EFDA", "Verde  — fecha + tipo OK"),
        ("FFE4B5", "Naranja — sin fecha"),
        ("FFFACD", "Amarillo — sin tipo/proc"),
        ("FFCCCC", "Rojo  — error OCR"),
    ], 37):
        ws3.cell(i, 1, desc).fill = PatternFill("solid", fgColor=clr)

    for col, w2 in [("A",40),("B",15)]: ws3.column_dimensions[col].width = w2
    for name in ["Resumen","Certificados","Notificaciones"]:
        wb.move_sheet(name, offset=-wb.sheetnames.index(name))
    wb.save(str(EXCEL_OUT))
    print(f"Excel guardado: {EXCEL_OUT}")

# ── Main ───────────────────────────────────────────────────────────────────────
def collect_pdfs(folders):
    pdfs = []
    for f in folders:
        if f.exists(): pdfs.extend(sorted(f.glob("*.pdf")))
    return pdfs

def main():
    """Punto de entrada para uso desde línea de comandos."""
    import math
    # Carpetas por defecto para CLI
    BASE = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\NTCSER 2025 I")
    f1_folders = [BASE / "Certificados", BASE / "Renombrados" / "Certificados"]
    f2_folders = [BASE / "Notificaciones", BASE / "Renombrados" / "Notificaciones"]

    global GEMINI_API_KEY, EXCEL_OUT, LOG_FILE
    GEMINI_API_KEY = ""   # ← pon tu API key aquí para uso CLI
    EXCEL_OUT = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\EXTRACCION_OCR.xlsx")
    LOG_FILE  = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\ocr_campos_log.json")

    print("=== OCR EXTRACTOR — Gemini Vision (multihilo) ===")
    print(f"Modelo: {GEMINI_MODEL}  |  Hilos: {WORKERS}  |  Delay/hilo: {DELAY}s")
    log = load_log()

    f1_pdfs = collect_pdfs(f1_folders)
    f2_pdfs = collect_pdfs(f2_folders)

    t1 = math.ceil(len(f1_pdfs) * 3 / WORKERS / 60)
    t2 = math.ceil(len(f2_pdfs) * 3 / WORKERS / 60)
    print(f"F1: {len(f1_pdfs)} PDFs  (~{t1} min)")
    print(f"F2: {len(f2_pdfs)} PDFs  (~{t2} min)")
    print(f"Total estimado: ~{t1+t2} min\n")

    print("--- FLUJO 1: Certificados ---")
    f1_results = process_batch(f1_pdfs, process_flujo1, log, "f1")

    print("\n--- FLUJO 2: Notificaciones ---")
    f2_results = process_batch(f2_pdfs, process_flujo2, log, "f2")

    print("\nGenerando Excel...")
    make_excel(f1_results, f2_results)

    ok1 = sum(1 for r in f1_results if r.get("tipo") and r.get("fecha_insp"))
    ok2 = sum(1 for r in f2_results if r.get("procedimiento") and r.get("fecha_str"))
    err = sum(1 for r in f1_results + f2_results if r.get("error"))
    print(f"F1: {ok1}/{len(f1_results)} completos | F2: {ok2}/{len(f2_results)} completos | Errores: {err}")
    print("LISTO.")

if __name__ == "__main__":
    main()

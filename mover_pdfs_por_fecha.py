"""
mover_pdfs_por_fecha.py
Lee EXTRACCION_OCR.xlsx (ya revisado y corregido manualmente si hace falta)
y mueve los PDFs a:

  DESTINO / <TipoFlujo> / <Tipo|Procedimiento> / <YYYY> / <MM-Mes> / archivo.pdf

Nunca sobreescribe: si hay colisión agrega _2, _3...
Genera un reporte de lo que movió y lo que falló.
"""
import sys, io as _io
sys.stdout = _io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import shutil
from pathlib import Path
from datetime import datetime
import openpyxl

EXCEL_PATH = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\EXTRACCION_OCR.xlsx")
DESTINO    = Path(r"c:\PROGRAMACION\TELCOM ORGANIZAR DOCUMENTOS\NTCSER_POR_FECHA")

MESES = {1:"01-Ene",2:"02-Feb",3:"03-Mar",4:"04-Abr",5:"05-May",6:"06-Jun",
         7:"07-Jul",8:"08-Ago",9:"09-Sep",10:"10-Oct",11:"11-Nov",12:"12-Dic"}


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


def read_sheet(ws, col_nombres: dict) -> list[dict]:
    """Lee la hoja y devuelve lista de dicts. col_nombres={header: key}"""
    headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col_idx = {v: headers.index(k) for k, v in col_nombres.items() if k in headers}
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        r = {key: row[idx] for key, idx in col_idx.items()}
        rows.append(r)
    return rows


def parse_date(val) -> datetime | None:
    if not val:
        return None
    if isinstance(val, datetime):
        return val
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def move_group(rows, tipo_key, flujo_label):
    moved, skipped, errors = 0, 0, 0
    for r in rows:
        src = Path(str(r.get("ruta", "") or ""))
        fecha_val = r.get("fecha")
        tipo_val  = str(r.get(tipo_key) or "SIN_TIPO").strip() or "SIN_TIPO"

        if not src.exists():
            print(f"  NO EXISTE: {src.name}")
            skipped += 1
            continue

        dt = parse_date(fecha_val)
        if dt:
            anio = str(dt.year)
            mes  = MESES.get(dt.month, f"{dt.month:02d}")
        else:
            anio, mes = "SIN_FECHA", ""

        dest_dir = DESTINO / flujo_label / tipo_val / anio
        if mes:
            dest_dir = dest_dir / mes
        dest_dir.mkdir(parents=True, exist_ok=True)

        dest_path = safe_dest(dest_dir, src.name)
        try:
            shutil.move(str(src), str(dest_path))
            moved += 1
        except Exception as e:
            print(f"  ERROR moviendo {src.name}: {e}")
            errors += 1

    return moved, skipped, errors


def main():
    print("=== MOVER PDFs POR FECHA OCR ===")
    print(f"Leyendo: {EXCEL_PATH}")

    wb = openpyxl.load_workbook(str(EXCEL_PATH))

    # Hoja Certificados
    ws1 = wb["Certificados"]
    f1_rows = read_sheet(ws1, {
        "Nombre PDF":    "nombre",
        "Fecha Verif.":  "fecha",
        "Tipo Servicio": "tipo",
        "Ruta":          "ruta",
    })

    # Hoja Notificaciones
    ws2 = wb["Notificaciones"]
    f2_rows = read_sheet(ws2, {
        "Nombre PDF":    "nombre",
        "Fecha Trabajo": "fecha",
        "Procedimiento": "tipo",
        "Ruta":          "ruta",
    })

    print(f"Certificados:   {len(f1_rows)} filas")
    print(f"Notificaciones: {len(f2_rows)} filas")

    resp = input("\n¿Confirmar MOVER los archivos a NTCSER_POR_FECHA? (s/n): ").strip().lower()
    if resp != "s":
        print("Cancelado.")
        return

    print("\nMoviendo Certificados...")
    m1, s1, e1 = move_group(f1_rows, "tipo", "Certificados")

    print("Moviendo Notificaciones...")
    m2, s2, e2 = move_group(f2_rows, "tipo", "Notificaciones")

    print("\n" + "="*50)
    print(f"Certificados  : {m1} movidos | {s1} no encontrados | {e1} errores")
    print(f"Notificaciones: {m2} movidos | {s2} no encontrados | {e2} errores")
    print(f"\nDestino: {DESTINO}")
    print("LISTO.")

if __name__ == "__main__":
    main()

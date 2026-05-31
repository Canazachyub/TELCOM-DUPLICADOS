"""
mathpix_snip_pngs.py
Usage:
  python mathpix_snip_pngs.py --filelist list.txt --out output.md --log log.json
  python mathpix_snip_pngs.py img1.png img2.png ... --out output.md --log log.json

- Escribe cada pagina al archivo de salida INMEDIATAMENTE.
- Log JSON con progreso: procesadas, fallidas, snips restantes.
- Resume automaticamente si se interrumpe.
- Retry con backoff exponencial (3 intentos).
- Delay de 1s entre llamadas para evitar rate limiting.
"""
import sys, json, io, winreg, os, time
import urllib.request
from PIL import Image

RETRY_ATTEMPTS = 3
DELAY_BETWEEN_PAGES = 1.0  # segundos entre páginas


def get_token():
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Mathpix\Mathpix Snipping Tool")
    return winreg.QueryValueEx(key, "AuthInfo")[0][1]


def post_snip(token, img_data):
    boundary = b"----MathpixBoundary"
    body = (
        b"--" + boundary + b"\r\n"
        b'Content-Disposition: form-data; name="file"; filename="page.png"\r\n'
        b"Content-Type: image/png\r\n\r\n"
        + img_data + b"\r\n"
        b"--" + boundary + b"--\r\n"
    )
    req = urllib.request.Request(
        "https://api.mathpix.com/v1/snips-multipart",
        data=body,
        headers={
            "Content-Type": "multipart/form-data; boundary=----MathpixBoundary",
            "Authorization": f"Bearer {token}"
        },
        method="POST"
    )
    with urllib.request.urlopen(req, timeout=90) as resp:
        return json.loads(resp.read())


def post_snip_with_retry(token, img_data):
    """Retry con backoff exponencial."""
    last_err = None
    for attempt in range(RETRY_ATTEMPTS):
        try:
            return post_snip(token, img_data)
        except Exception as e:
            last_err = e
            wait = 2 ** attempt * 3  # 3s, 6s, 12s
            print(f"    intento {attempt+1} fallo: {e} — reintentando en {wait}s...", flush=True)
            time.sleep(wait)
    raise last_err


def img_to_bytes(pil_img):
    buf = io.BytesIO()
    pil_img.save(buf, "PNG")
    return buf.getvalue()


def extract_text(result):
    return (result.get("text") or result.get("text_display") or "").strip()


def ocr_page(token, png_path):
    img = Image.open(png_path)
    result = post_snip_with_retry(token, img_to_bytes(img))
    text = extract_text(result)
    snips_left = result.get("snip_limit", 0) - result.get("snip_count", 0)

    if not text:
        w, h = img.size
        parts = []
        for crop in [img.crop((0, 0, w, h//2)), img.crop((0, h//2, w, h))]:
            r = post_snip_with_retry(token, img_to_bytes(crop))
            parts.append(extract_text(r))
            snips_left = r.get("snip_limit", 0) - r.get("snip_count", 0)
        text = "\n".join(p for p in parts if p)

    return text, snips_left


def load_log(log_path):
    if log_path and os.path.exists(log_path):
        with open(log_path, encoding="utf-8") as f:
            return json.load(f)
    return {"processed": [], "failed": [], "snips_remaining": None}


def save_log(log_path, log):
    if log_path:
        with open(log_path, "w", encoding="utf-8") as f:
            json.dump(log, f, ensure_ascii=False, indent=2)


def ocr_pngs(png_paths, out_path, log_path=None):
    token = get_token()
    log = load_log(log_path)
    already_done = set(log.get("processed", []) + log.get("failed", []))

    total = len(png_paths)
    pending = [p for p in png_paths if os.path.basename(p) not in already_done]
    skipped = total - len(pending)

    if skipped:
        print(f"Resumiendo: {skipped} ya procesadas, {len(pending)} pendientes.", flush=True)

    file_mode = "a" if skipped > 0 and os.path.exists(out_path) else "w"

    with open(out_path, file_mode, encoding="utf-8") as out_f:
        for i, png in enumerate(pending, 1):
            name = os.path.basename(png)
            print(f"[{skipped+i}/{total}] {name}...", flush=True)

            try:
                text, snips_left = ocr_page(token, png)
                if skipped > 0 or i > 1:
                    out_f.write("\n\n---\n\n")
                out_f.write(text)
                out_f.flush()

                log["processed"].append(name)
                log["snips_remaining"] = snips_left
                print(f"  OK {len(text)} chars | snips: {snips_left}", flush=True)

            except Exception as e:
                print(f"  FALLO DEFINITIVO: {e}", flush=True)
                log["failed"].append(name)

            save_log(log_path, log)
            time.sleep(DELAY_BETWEEN_PAGES)

    total_done = len(log["processed"])
    total_failed = len(log["failed"])
    print(f"\nFinalizado: {total_done} OK, {total_failed} fallidas", flush=True)
    print(f"Guardado: {out_path}", flush=True)


if __name__ == "__main__":
    args = sys.argv[1:]

    log_path = None
    if "--log" in args:
        idx = args.index("--log")
        log_path = args[idx + 1]
        args = args[:idx] + args[idx+2:]

    out_path = "combined.md"
    if "--out" in args:
        idx = args.index("--out")
        out_path = args[idx + 1]
        args = args[:idx] + args[idx+2:]

    # Soporte para --filelist: un archivo de texto con una ruta por linea
    if "--filelist" in args:
        idx = args.index("--filelist")
        filelist_path = args[idx + 1]
        with open(filelist_path, encoding="utf-8") as f:
            pngs = [line.strip() for line in f if line.strip()]
    else:
        pngs = args

    if not pngs:
        print("Uso: python mathpix_snip_pngs.py --filelist list.txt --out output.md --log log.json")
        sys.exit(1)

    ocr_pngs(pngs, out_path, log_path)

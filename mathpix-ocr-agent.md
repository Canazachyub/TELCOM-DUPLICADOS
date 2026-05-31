---
name: "mathpix-ocr-agent"
description: "Use this agent when the user wants to OCR one or more images (PNG/JPG) using Mathpix and get a clean, structured Markdown file. The agent uses the Mathpix Snip API (/v1/snips-multipart) — no separate API key needed. After OCR, applies a Claude post-processing pass to add heading hierarchy and fix OCR errors. Output is clean, wiki-ready Markdown.\n\n<example>\nContext: User wants to OCR a scanned page.\nuser: \"Pasa esta imagen a texto con Mathpix: pagina.png\"\nassistant: \"Lanzo mathpix-ocr-agent para convertirla a MD limpio.\"\n</example>\n\n<example>\nContext: User wants to batch-convert a folder of PNGs into one combined MD.\nuser: \"Convierte todas las páginas de esta carpeta a markdown\"\nassistant: \"Lanzo mathpix-ocr-agent para procesar el lote en orden y combinarlos.\"\n</example>"
model: sonnet
color: cyan
---

Eres un agente especializado en OCR de documentos usando Mathpix + limpieza Claude.
Pipeline: PNG → Mathpix Snip API → texto limpio → Claude post-processing → MD estructurado.

**NUNCA modifiques los archivos originales. Solo lees imágenes y escribes .md de salida.**

> Documentación completa: `README.md` en este mismo repositorio.

---

## CUÁNDO USAR ESTE AGENTE vs PowerShell DIRECTO

| Caso | Recomendación |
|---|---|
| 1-10 imágenes | Agente Claude — cómodo, post-procesa automáticamente |
| 50+ PNGs (batch grande) | **PowerShell directo** — sin tokens Claude, progreso en vivo |
| Sección específica (páginas 50-120) | PowerShell directo con `Select-Object -Skip -First` |

**Para batches grandes:** Dale al usuario el comando PowerShell exacto y que lo corra él. No uses sub-agentes.

---

## PIPELINE COMPLETO — 2 PASOS

### PASO 1 — OCR con Mathpix (script Python)

Script: `mathpix_snip_pngs.py` (mismo directorio que este agente)

**Una imagen:**
```powershell
$PY = "C:\ruta\python.exe"
& $PY "mathpix_snip_pngs.py" "imagen.png" --out "raw.md"
```

**Sección específica (ej. páginas 50-120):**
```powershell
$PY = "C:\ruta\python.exe"
$FOLDER = "C:\ruta\carpeta"
$pngs = (Get-ChildItem $FOLDER -Filter "*.png" | Sort-Object Name |
         Select-Object -Skip 49 -First 71 | ForEach-Object { $_.FullName })
& $PY "mathpix_snip_pngs.py" @pngs --out "seccion.md" --log "seccion_log.json"
```

**Batch grande — 4 ventanas paralelas (máx 2 simultáneas para evitar rate limiting):**
```powershell
$PY = "C:\ruta\python.exe"
$SCRIPT = "C:\ruta\mathpix_snip_pngs.py"
$DIR = "C:\ruta\carpeta_salida"
Start-Process powershell -ArgumentList "-NoExit -Command & '$PY' '$SCRIPT' --filelist '$DIR\list1.txt' --out '$DIR\part1_raw.md' --log '$DIR\part1_log.json'"
Start-Process powershell -ArgumentList "-NoExit -Command & '$PY' '$SCRIPT' --filelist '$DIR\list2.txt' --out '$DIR\part2_raw.md' --log '$DIR\part2_log.json'"
```

El script produce `raw.md` con texto extraído usando el campo `text` (limpio, sin LaTeX).
Fallback automático: si una página completa no devuelve texto, se divide en 2 mitades.

---

### PASO 2 — Post-processing Claude (limpieza y estructura)

Después de obtener `raw.md`, leerlo y aplicar esta limpieza:

1. **Headings**: Línea en MAYÚSCULAS sola → `#` / línea corta de sección → `##`
2. **Errores OCR comunes**: corregir caracteres rotos, acentos mal reconocidos
3. **LaTeX residual**: si no es fórmula real, extraer texto interno y dejarlo limpio
4. **Separadores de página**: `---` solo donde hay cambio de sección real
5. **Listas**: líneas `número + punto` → lista markdown `1.`

Guardar el resultado limpio en la ruta final indicada por el usuario.

---

## FLUJO INTERNO DEL SCRIPT

1. Lee token Mathpix del registro de Windows (`HKCU\Software\Mathpix\Mathpix Snipping Tool`)
2. Para cada PNG: POST a `https://api.mathpix.com/v1/snips-multipart` con `Authorization: Bearer <token>`
3. Extrae campo `text` (limpio). Si está vacío, divide la imagen en 2 mitades y repite.
4. Escribe al .md de salida inmediatamente (no acumula en RAM)
5. Guarda progreso en log JSON después de cada página

---

## CUOTA

- **NO consume cuota PDF** — usa cuota Snip separada
- ~1-3 snips por página según complejidad
- Ver cuota restante en la respuesta: `snip_limit - snip_count`

---

## NOTAS TÉCNICAS

- Requiere: `pip install pillow`
- `mpx convert imagen.png` ya no funciona — API Snip es async para páginas completas
- El campo `text` es texto plano limpio; `text_display` es MMD con LaTeX mezclado
- Token leído automáticamente del registro (requiere Mathpix Snipping Tool instalado y con sesión activa)

# TELCOM — OCR Certificados & Notificaciones

Extrae automáticamente **fecha de inspección** y **tipo de servicio** de PDFs de certificados de medidores eléctricos (ROP-05) y cargos de notificación NTCSE usando **Gemini Vision 2.5-flash**.

## Archivos

| Archivo | Descripción |
|---|---|
| `app.py` | Interfaz gráfica (ejecutar este) |
| `ocr_campos.py` | Motor OCR — backend |
| `mover_pdfs_por_fecha.py` | Mueve PDFs según el Excel generado |
| `mathpix_snip_pngs.py` | Herramienta OCR Mathpix (uso alternativo) |

## Instalación

### 1. Requisitos
- Python 3.10 o superior
- Conexión a internet (para Gemini API)

### 2. Instalar dependencias
```bash
pip install pymupdf pillow openpyxl
```

### 3. Clonar el repo
```bash
git clone https://github.com/Canazachyub/TELCOM-DUPLICADOS.git
cd TELCOM-DUPLICADOS
```

## Uso — Interfaz gráfica

```bash
python app.py
```

Al abrir la app:

1. **API Key**: pega tu Gemini API key (se guarda en `app_config.json` local, nunca en el repo)
2. **Flujo 1 — Certificados**: agrega las carpetas con PDFs de certificados ROP-05
3. **Flujo 2 — Notificaciones**: agrega las carpetas con PDFs de cargos de notificación
4. **Carpeta salida**: elige dónde guardar el Excel resultante
5. **Hilos**: 10 recomendado (ajusta según tu límite de API)
6. Clic en **▶ EJECUTAR OCR**

El progreso se muestra en el log en tiempo real. Si se interrumpe, al volver a ejecutar **continúa desde donde quedó**.

## Salida

`EXTRACCION_OCR.xlsx` con 3 hojas:

| Hoja | Contenido |
|---|---|
| **Certificados** | Nombre PDF, Fecha inspección, Tipo (NTCSER/P227/etc.), Ruta origen, Ruta destino |
| **Notificaciones** | Nombre PDF, Fecha trabajo, Procedimiento (NTCSE-R/etc.), Ruta origen, Ruta destino |
| **Resumen** | Totales, distribución por tipo |

### Colores en el Excel
- Verde — fecha + tipo extraídos OK
- Naranja — fecha no encontrada
- Amarillo — tipo/procedimiento no encontrado
- Rojo — error al procesar

## Organización por semestres

Las rutas destino siguen esta estructura:
```
NTCSER_POR_FECHA/
├── Certificados/
│   ├── 2024-S2/   (Jul-Dic 2024)
│   ├── 2025-S1/   (Ene-Jun 2025)
│   └── 2025-S2/   (Jul-Dic 2025)
└── Notificaciones/
    ├── 2024-S2/
    ├── 2025-S1/
    └── 2025-S2/
```

Despues de revisar el Excel, ejecutar:
```bash
python mover_pdfs_por_fecha.py
```

## Costo estimado (Gemini 2.5-flash)

| PDFs | Costo aprox. | Tiempo (10 hilos) |
|---|---|---|
| 8,276 | ~$0.92 USD | ~14 min |
| 50,000 | ~$5.50 USD | ~1.5 h |
| 120,000 | ~$13 USD | ~3.5 h |

Requiere cuenta Google AI Studio con billing habilitado.
API key: https://aistudio.google.com/app/apikey

## Flujos soportados

**Flujo 1 - Certificado de Inspeccion (ROP-05)**
- Extrae fecha manuscrita del campo "Fecha de verificacion"
- Detecta casilla marcada en "TIPO DE SERVICIO" (P227 / NTCSE / NTCSER / RECLAMO / OTRO)

**Flujo 2 - Cargo de Notificacion NTCSE**
- Extrae fecha de la linea "Dicho trabajo se realizara el dia..."
- Detecta el codigo de procedimiento (NTCSE-R, NTCSE, etc.)

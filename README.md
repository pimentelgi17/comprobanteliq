# Proyecto OCR Agro (Pimex)

Este proyecto combina:
- **Backend FastAPI** (OCR + parseo + exportación ARCA + cruce con Excel)
- **Frontend Jinja** (templates clásicos)
- **Frontend React/Vite** en `ui/` (en evolución)

## Arranque rápido
1. Instalá dependencias:
```bash
pip install -r requirements.txt
```
2. Configurá `.env` (ver `.env.example`)
3. Levantá:
```bash
uvicorn main:app --reload
```
4. Abrí:
- `http://127.0.0.1:8000/docs` (probar endpoints)
- `http://127.0.0.1:8000/inicio` (UI básica)

## Dónde probar lectura PDF + reporte
- Lectura PDF (OCR unitario): `POST /ocr-pdf`
- Reporte ARCA CSV: `POST /export-arca`
- Cruce con Excel y reporte XLSX: `POST /procesar`

## Archivos guía
- `00_MAPA_PROYECTO.md`
- `01_COMO_LEVANTAR.md`
- `02_FLUJO_DE_TRABAJO.md`
- `03_ENDPOINTS_PRUEBA.http`
- `BITACORA.md`
# comprobanteliq
# pimex-agro

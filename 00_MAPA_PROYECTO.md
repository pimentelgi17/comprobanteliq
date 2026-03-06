# Mapa rápido del proyecto

## Backend (FastAPI)
- `main.py` → punto de entrada principal (rutas, OCR, exportación).
- `arca_csv.py` → estructura de fila ARCA y exportación CSV.

## Frontend legacy (Jinja + HTML)
- `templates/` + `static/` → pantallas server-side.

## Frontend nuevo (React + Vite)
- `ui/` → app React independiente.
- Ojo: hoy conviven dos frontends (Jinja y React).

## Datos de trabajo
- `storage/uploads/pdfs/` → PDFs subidos.
- `storage/uploads/excels/` → Excel subido.
- `storage/reportes/` → CSV/XLSX generados.

## Flujo mínimo para probar lectura de PDF
1. Subir PDFs: `POST /subir-pdf`
2. (Opcional) Subir Excel: `POST /subir-excel`
3. Probar OCR unitario: `POST /ocr-pdf`
4. Exportar ARCA: `POST /export-arca`
5. Cruce PDF vs Excel: `POST /procesar`

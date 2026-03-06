# Flujo de trabajo recomendado (para retomar sin perderte)

## Paso 0: Checklist al entrar al proyecto
- ¿Levanta backend? (`/api`)
- ¿Hay PDFs cargados en `storage/uploads/pdfs`?
- ¿Está definida `OPENAI_API_KEY`?
- ¿Qué endpoint voy a probar hoy?

## Paso 1: Prueba mínima (1 PDF)
- Subir 1 PDF.
- Ejecutar `/ocr-pdf`.
- Validar que devuelve `operacion` y `arca`.

## Paso 2: Lote
- Cargar varios PDFs.
- Ejecutar `/export-arca`.
- Revisar CSV en `storage/reportes/`.

## Paso 3: Cruce con Excel
- Subir excel.
- Ejecutar `/procesar`.
- Descargar reporte XLSX y revisar hoja `Diferencias`.

## Paso 4: Bitácora (clave)
Mantener un archivo `BITACORA.md` con:
- Fecha
- Qué probaste
- Qué funcionó
- Próximo paso exacto


Páginas

Inicio (Landing): http://127.0.0.1:8000/inicio

Comprobantes: http://127.0.0.1:8000/comprobantes

Reportes: http://127.0.0.1:8000/reportes

Login

Login Contadores: http://127.0.0.1:8000/login-contadores

Login Productores: http://127.0.0.1:8000/login-productores

Registro / Recuperación

Crear cuenta (Registro): http://127.0.0.1:8000/registro

Olvidé mi contraseña: http://127.0.0.1:8000/reset-password

productor: http://127.0.0.1:8000/dashboard-productor

contador: http://127.0.0.1:8000/dashboard-contador

Archivos estáticos (por si querés chequear rápido)

CSS global: http://127.0.0.1:8000/static/css/styles.css

CSS landing: http://127.0.0.1:8000/static/css/landing.css

CSS comprobantes: http://127.0.0.1:8000/static/css/comprobantes.css

CSS auth: http://127.0.0.1:8000/static/css/auth.css

JS landing: http://127.0.0.1:8000/static/js/landing.js

JS comprobantes: http://127.0.0.1:8000/static/js/comprobantes_flow.js

JS auth: http://127.0.0.1:8000/static/js/auth.js
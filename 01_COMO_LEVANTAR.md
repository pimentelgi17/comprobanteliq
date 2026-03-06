# Cómo levantar el proyecto (rápido)

## 1) Backend (FastAPI)
En la raíz del proyecto:

```bash
python -m venv .venv
# Windows
.\.venv\Scripts\activate
# Linux/macOS
source .venv/bin/activate

pip install -r requirements.txt
```

Crear `.env` desde `.env.example` y cargar `OPENAI_API_KEY`.

Levantar server:
```bash
uvicorn main:app --reload
```

Abrir:
- UI simple: `http://127.0.0.1:8000/inicio`
- Docs API: `http://127.0.0.1:8000/docs`
- Ping: `http://127.0.0.1:8000/api`

## 2) Frontend React (opcional)
```bash
cd ui
npm install
npm run dev
```
Abre en `http://localhost:5173`.

> Nota: React y Jinja hoy están separados. Para no marearte, primero usá solo backend + `/docs`.

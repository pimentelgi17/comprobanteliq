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

Cómo lo usás vos:

abrí directamente esta URL en tu máquina:
http://127.0.0.1:8000/__owner__/modo-interno


## 2) Frontend React (opcional)
```bash
cd ui
npm install
npm run dev
```
Abre en `http://localhost:5173`.

> Nota: React y Jinja hoy están separados. Para no marearte, primero usá solo backend + `/docs`.


de ahora en adelante, cuando hagas cambios, alcanza con:

git add .
git commit -m "descripción del cambio"
git push

Hay un detalle a corregir: te quedaron dos origin configurados, uno viejo incorrecto y uno correcto. Se nota porque git remote -v mostró ambos. Eso puede traerte lío después.

Dejá solo el correcto con esto:

git remote remove origin
git remote add origin https://github.com/pimentelgi17/comprobanteliq.git
git remote -v

Después de eso debería aparecer solo esto:

origin  https://github.com/pimentelgi17/comprobanteliq.git (fetch)
origin  https://github.com/pimentelgi17/comprobanteliq.git (push)

Y ya te queda prolijo.

# Staging Auth + Billing

## Objetivo

Migrar a PostgreSQL solo estas piezas:

- usuarios
- tokens de verificacion y recuperacion
- pagos
- suscripciones
- logs de auth/billing

Sin tocar por ahora:

- clientes
- espacios de trabajo
- reportes
- procesamiento de PDFs
- storage funcional historico del core

## Esquema de tablas

### `auth_users`

- `email` text primary key
- `data` jsonb not null
- `created_at` timestamptz
- `updated_at` timestamptz

Uso:

- guarda el perfil autenticable del usuario
- mantiene compatibilidad con la estructura actual del proyecto

### `auth_tokens`

- `id` bigserial primary key
- `email` text not null
- `token_type` text not null
- `token_hash` text not null
- `expires_at` timestamptz not null
- `used_at` timestamptz
- `payload` jsonb not null
- `created_at` timestamptz not null

Uso:

- tokens de `password_reset`
- tokens de `email_verification`

### `billing_payments`

- `payment_id` text primary key
- `email` text not null
- `plan` text
- `amount` numeric(12,2)
- `status` text not null
- `kind` text not null
- `starts_at` timestamptz
- `ends_at` timestamptz
- `data` jsonb not null
- `created_at` timestamptz not null
- `updated_at` timestamptz not null

### `billing_subscriptions`

- `id` text primary key
- `email` text not null
- `plan` text not null
- `status` text not null
- `started_at` timestamptz
- `ends_at` timestamptz
- `renewed_at` timestamptz
- `payment_id` text
- `data` jsonb not null
- `updated_at` timestamptz not null

### `app_events`

- `id` bigserial primary key
- `event_type` text not null
- `level` text not null
- `message` text
- `metadata` jsonb not null
- `created_at` timestamptz not null

## Archivos tocados

### Backend

- [main.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/main.py)
- [services/storage.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/services/storage.py)
- [services/auth_service.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/services/auth_service.py)
- [services/billing_service.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/services/billing_service.py)
- [services/email_service.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/services/email_service.py)
- [services/logging_service.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/services/logging_service.py)

### Config

- [.env.example](/C:/Users/Gisele/Desktop/proyectoDUPLA/.env.example)
- [requirements.txt](/C:/Users/Gisele/Desktop/proyectoDUPLA/requirements.txt)

### Migracion

- [migrate_auth_billing_to_postgres.py](/C:/Users/Gisele/Desktop/proyectoDUPLA/scripts/migrate_auth_billing_to_postgres.py)

### UI auth

- [reset_password.html](/C:/Users/Gisele/Desktop/proyectoDUPLA/templates/reset_password.html)
- [auth.css](/C:/Users/Gisele/Desktop/proyectoDUPLA/static/css/auth.css)

## Estrategia de migracion sin romper lo existente

1. Mantener JSON como fallback por defecto.
2. Activar PostgreSQL solo cuando exista `DATABASE_URL`.
3. Migrar primero auth y billing con el script de migracion.
4. Dejar intacto el resto del storage del proyecto.
5. Validar staging completo.
6. Solo despues considerar segunda etapa para clientes/reportes/core.

## Variables minimas de staging

- `DATABASE_URL`
- `SESSION_SECRET`
- `APP_BASE_URL`
- `OPENAI_API_KEY`
- `RESEND_API_KEY`
- `EMAIL_FROM`
- `MP_ACCESS_TOKEN`
- `MP_SUBSCRIPTION_PRICE`
- `MP_PLAN_NAME`
- `PAID_ACCESS_DAYS`
- `PASSWORD_HASH_ITERATIONS`
- `PASSWORD_RESET_HOURS`
- `VERIFY_EMAIL_HOURS`

## Paso a paso recomendado

1. Crear base PostgreSQL de staging.
2. Cargar variables de entorno reales en staging.
3. Instalar dependencias con `psycopg[binary]`.
4. Levantar la app una vez para crear tablas.
5. Ejecutar el script de migracion.
6. Probar auth completo.
7. Probar pago y activacion de plan.
8. Confirmar que clientes/reportes/procesamiento siguen igual.

## Checklist de pruebas

### Auth

- registro exitoso
- login exitoso
- login con password incorrecta
- recuperacion de password
- token vencido
- token usado
- verificacion de email

### Billing

- pago aprobado
- pago pendiente
- pago fallido
- activacion de suscripcion
- renovacion de plan
- escritura correcta en `billing_payments`
- escritura correcta en `billing_subscriptions`

### No regresion

- abrir panel
- abrir clientes
- abrir reportes
- procesar PDFs
- exportar resultados

## Riesgos a revisar

- `DATABASE_URL` mal configurado
- dominio de Resend sin verificar
- `APP_BASE_URL` incorrecto en links y callbacks
- token de Mercado Pago incorrecto
- correr varios workers escribiendo JSON en el core no migrado

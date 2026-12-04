#!/usr/bin/env bash
# Saca el esquema REAL de la base (solo estructura, sin datos ni claves) para guardarlo en el repo como schema.sql.
# Ejecútalo desde donde ya te conectas a sofi_whatsapp con psql (Cloud Shell o tu equipo con el proxy de Cloud SQL).
# Ajusta HOST/USUARIO. Te pedirá la clave de la base.
HOST="${HOST:-127.0.0.1}"        # con Cloud SQL Auth Proxy suele ser 127.0.0.1
PUERTO="${PUERTO:-5432}"
USUARIO="${USUARIO:-postgres}"
BASE="${BASE:-sofi_whatsapp}"

pg_dump -h "$HOST" -p "$PUERTO" -U "$USUARIO" -d "$BASE" \
  --schema-only --no-owner --no-privileges --no-comments \
  -f schema.sql

echo "Listo: schema.sql ($(wc -l < schema.sql) líneas)"
# Revísalo antes de subirlo: no debe traer datos ni claves (pg_dump --schema-only no los incluye).
# Opcional, solo tablas MAD: agrega  -t 'solicitudes*' -t 'mad_*' -t 'proveedores*'  al comando pg_dump.

"""Mueve las fotos de obra y comprobantes guardados en base64 dentro de Postgres al bucket S3.

Uso (con las mismas variables de entorno que la app: DATABASE_URL y las del bucket):

    python scripts/migrar_archivos_bucket.py --dry-run      # solo cuenta y estima tamaño
    python scripts/migrar_archivos_bucket.py                # migra todo
    python scripts/migrar_archivos_bucket.py --limite 20    # migra solo 20 de cada tabla (prueba)

En Railway se puede correr con `railway run python scripts/migrar_archivos_bucket.py`
desde la carpeta del repo, vinculada al servicio web.

Por cada registro: sube el archivo, guarda la llave en imagen_key / comprobante_key y
recién entonces pone en NULL la columna base64, en la misma transacción. Si algo falla
en un registro, ese registro queda como estaba y se sigue con el siguiente. Se puede
correr varias veces: solo toma registros que todavía no tienen llave.

Al final Postgres no devuelve el espacio al disco por sí solo. Para liberarlo hay que
correr, en un momento sin uso (bloquea la tabla mientras corre):

    VACUUM FULL fotos_obra;
    VACUUM FULL gastos_manuales;

o pasar --vacuum a este script.
"""
import argparse
import base64
import os
import sys
from urllib.parse import urlparse

import psycopg2

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import storage  # noqa: E402

LOTE = 20

TABLAS = [
    # tabla, columna base64, columna llave, carpeta, función que da la extensión a partir de la fila
    ("fotos_obra", "imagen_b64", "imagen_key", "fotos", None),
    ("gastos_manuales", "comprobante_b64", "comprobante_key", "comprobantes", "comprobante_tipo"),
]


def conectar():
    url = os.environ.get("DATABASE_URL", "")
    if not url:
        sys.exit("Falta DATABASE_URL")
    u = urlparse(url)
    return psycopg2.connect(host=u.hostname, port=u.port or 5432, dbname=(u.path or "").lstrip("/"),
                            user=u.username, password=u.password, connect_timeout=10)


def detectar_ext(datos, tipo=None):
    if datos[:4] == b"%PDF" or tipo == "pdf":
        return "pdf"
    if datos[:3] == b"\xff\xd8\xff":
        return "jpg"
    if datos[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if datos[:4] == b"RIFF" and datos[8:12] == b"WEBP":
        return "webp"
    if datos[4:12] in (b"ftypheic", b"ftypheix", b"ftypmif1"):
        return "heic"
    return "jpg"


def asegurar_columnas(conn):
    cur = conn.cursor()
    cur.execute("ALTER TABLE fotos_obra ADD COLUMN IF NOT EXISTS imagen_key TEXT")
    cur.execute("ALTER TABLE gastos_manuales ADD COLUMN IF NOT EXISTS comprobante_key TEXT")
    conn.commit()
    cur.close()


def resumen(conn):
    cur = conn.cursor()
    for tabla, col_b64, col_key, _, _ in TABLAS:
        cur.execute(f"""SELECT COUNT(*), COALESCE(SUM(LENGTH({col_b64})), 0)
                        FROM {tabla} WHERE {col_b64} IS NOT NULL AND {col_key} IS NULL""")
        n, tam = cur.fetchone()
        cur.execute(f"SELECT pg_size_pretty(pg_total_relation_size('{tabla}'))")
        total = cur.fetchone()[0]
        print(f"{tabla}: {n} archivos por migrar (~{tam / 1024 / 1024:.1f} MB en base64); tabla ocupa {total}")
    cur.close()


def migrar_tabla(conn, tabla, col_b64, col_key, carpeta, col_tipo, limite):
    cur = conn.cursor()
    ok = errores = 0
    ultimo_id = 0
    while limite is None or ok + errores < limite:
        tam_lote = LOTE if limite is None else min(LOTE, limite - ok - errores)
        extra = f", {col_tipo}" if col_tipo else ""
        cur.execute(f"""SELECT id, proyecto_codigo, {col_b64}{extra} FROM {tabla}
                        WHERE {col_b64} IS NOT NULL AND {col_key} IS NULL AND id > %s
                        ORDER BY id LIMIT %s""", (ultimo_id, tam_lote))
        filas = cur.fetchall()
        if not filas:
            break
        for fila in filas:
            reg_id, proyecto, b64 = fila[0], fila[1], fila[2]
            tipo = fila[3] if col_tipo else None
            ultimo_id = reg_id
            llave = None
            try:
                datos = base64.b64decode(b64)
                ext = detectar_ext(datos, tipo)
                llave = storage.nueva_llave(carpeta, proyecto, ext)
                storage.subir(llave, datos, storage.content_type_de(ext))
                # Verificar que quedó bien antes de borrar el base64
                if storage.descargar(llave) != datos:
                    raise RuntimeError("el archivo subido no coincide")
                cur.execute(f"UPDATE {tabla} SET {col_key} = %s, {col_b64} = NULL WHERE id = %s AND {col_key} IS NULL",
                            (llave, reg_id))
                conn.commit()
                ok += 1
                print(f"  {tabla} #{reg_id} -> {llave} ({len(datos) / 1024:.0f} KB)")
            except Exception as e:
                conn.rollback()
                if llave:
                    storage.borrar(llave)
                errores += 1
                print(f"  ERROR {tabla} #{reg_id}: {e}")
    cur.close()
    return ok, errores


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dry-run", action="store_true", help="solo mostrar cuánto hay por migrar")
    ap.add_argument("--limite", type=int, default=None, help="máximo de registros por tabla")
    ap.add_argument("--vacuum", action="store_true", help="correr VACUUM FULL al final (bloquea las tablas)")
    args = ap.parse_args()

    conn = conectar()
    asegurar_columnas(conn)
    resumen(conn)
    if args.dry_run:
        return
    if not storage.habilitado():
        sys.exit("El bucket no está configurado (faltan variables BUCKET / ACCESS_KEY_ID / SECRET_ACCESS_KEY).")

    total_err = 0
    for tabla, col_b64, col_key, carpeta, col_tipo in TABLAS:
        print(f"Migrando {tabla}...")
        ok, err = migrar_tabla(conn, tabla, col_b64, col_key, carpeta, col_tipo, args.limite)
        total_err += err
        print(f"{tabla}: {ok} migrados, {err} con error")

    if args.vacuum:
        print("VACUUM FULL...")
        conn.commit()
        conn.autocommit = True
        cur = conn.cursor()
        for tabla, *_ in TABLAS:
            cur.execute(f"VACUUM FULL {tabla}")
        cur.close()
    resumen(conn)
    conn.close()
    sys.exit(1 if total_err else 0)


if __name__ == "__main__":
    main()

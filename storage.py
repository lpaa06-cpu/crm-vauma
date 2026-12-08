"""Almacenamiento de archivos (fotos de obra y comprobantes) en un bucket S3.

Funciona con cualquier proveedor compatible con S3 (bucket de Railway, Cloudflare R2,
Backblaze B2, AWS). Se configura con variables de entorno; para cada valor se busca
primero el nombre con prefijo S3_ y luego el nombre que expone un bucket de Railway:

    S3_BUCKET            o BUCKET
    S3_ENDPOINT_URL      o ENDPOINT
    S3_ACCESS_KEY_ID     o ACCESS_KEY_ID
    S3_SECRET_ACCESS_KEY o SECRET_ACCESS_KEY
    S3_REGION            o REGION            (por defecto "auto")
    S3_ADDRESSING_STYLE                      ("virtual" por defecto, o "path")

Si no hay bucket configurado, `habilitado()` devuelve False y la app sigue guardando
en base64 dentro de Postgres como antes, así que se puede desplegar antes de crear
el bucket sin romper nada.
"""
import os
import uuid

_client = None


def _env(*nombres, default=None):
    for n in nombres:
        v = os.environ.get(n)
        if v:
            return v.strip()
    return default


def _config():
    return {
        "bucket": _env("S3_BUCKET", "BUCKET"),
        "endpoint": _env("S3_ENDPOINT_URL", "ENDPOINT"),
        "key_id": _env("S3_ACCESS_KEY_ID", "ACCESS_KEY_ID"),
        "secret": _env("S3_SECRET_ACCESS_KEY", "SECRET_ACCESS_KEY"),
        "region": _env("S3_REGION", "REGION", default="auto"),
        "addressing": _env("S3_ADDRESSING_STYLE", default="virtual"),
    }


def habilitado():
    c = _config()
    return bool(c["bucket"] and c["key_id"] and c["secret"])


def _s3():
    global _client
    if _client is None:
        import boto3
        from botocore.config import Config
        c = _config()
        _client = boto3.client(
            "s3",
            endpoint_url=c["endpoint"] or None,
            aws_access_key_id=c["key_id"],
            aws_secret_access_key=c["secret"],
            region_name=c["region"],
            config=Config(
                signature_version="s3v4",
                s3={"addressing_style": c["addressing"]},
                retries={"max_attempts": 3, "mode": "standard"},
            ),
        )
    return _client


def _bucket():
    return _config()["bucket"]


def nueva_llave(carpeta, proyecto_codigo, ext):
    """Arma una llave única, ej. fotos/ITACA2026/3f2a....jpg"""
    ext = (ext or "bin").lower().lstrip(".")
    proyecto = "".join(ch for ch in (proyecto_codigo or "sin-proyecto") if ch.isalnum() or ch in "-_")
    return f"{carpeta}/{proyecto}/{uuid.uuid4().hex}.{ext}"


def subir(llave, datos, content_type=None):
    extra = {"ContentType": content_type} if content_type else {}
    _s3().put_object(Bucket=_bucket(), Key=llave, Body=datos, **extra)
    return llave


def descargar(llave):
    obj = _s3().get_object(Bucket=_bucket(), Key=llave)
    return obj["Body"].read()


def borrar(llave):
    """Borra un objeto. No lanza error: si falla queda un archivo huérfano, nada más."""
    if not llave:
        return
    try:
        _s3().delete_object(Bucket=_bucket(), Key=llave)
    except Exception as e:
        print(f"[STORAGE] No se pudo borrar {llave}: {e}")


def url_firmada(llave, segundos=3600):
    """URL temporal para que el navegador baje el archivo directo del bucket."""
    return _s3().generate_presigned_url(
        "get_object",
        Params={"Bucket": _bucket(), "Key": llave},
        ExpiresIn=segundos,
    )


def content_type_de(ext):
    ext = (ext or "").lower().lstrip(".")
    if ext == "pdf":
        return "application/pdf"
    if ext in ("jpg", "jpeg"):
        return "image/jpeg"
    if ext in ("png", "gif", "webp", "heic", "heif", "bmp"):
        return f"image/{ext}"
    return "application/octet-stream"

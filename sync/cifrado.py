"""Cifrado de los datos del tablero (AES-GCM con la llave del secreto TABLERO_KEY).

  python sync/cifrado.py abrir    -> data/*.bin y sync/*.py.bin a texto plano (solo dentro del runner)
  python sync/cifrado.py cerrar   -> texto plano a data/*.bin y borra el texto plano

En el repositorio solo quedan los .bin. Un archivo cuyo contenido no cambió conserva su
.bin anterior, para no generar commits sin cambios.
"""
import base64
import glob
import gzip
import hashlib
import json
import os
import sys
import tempfile

from cryptography.hazmat.primitives.ciphers.aead import AESGCM

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(RAIZ, "data")
MAGIC = b"TB1"
EXT = (".csv", ".json")
REGISTRO = os.path.join(os.environ.get("RUNNER_TEMP") or tempfile.gettempdir(), "tablero_abiertos.json")


def llave():
    k = os.environ.get("TABLERO_KEY", "").strip()
    if not k:
        return None
    b = base64.urlsafe_b64decode(k + "=" * (-len(k) % 4))
    if len(b) not in (16, 24, 32):
        raise SystemExit("TABLERO_KEY no es una llave válida")
    return b


def cifrar(key, raw):
    iv = os.urandom(12)
    return MAGIC + iv + AESGCM(key).encrypt(iv, gzip.compress(raw, 9, mtime=0), None)


def descifrar(key, blob):
    if blob[:3] != MAGIC:
        raise ValueError("formato desconocido")
    return gzip.decompress(AESGCM(key).decrypt(blob[3:15], blob[15:], None))


def abrir(key):
    # scripts del proceso (van cifrados en el repositorio)
    SYNC = os.path.join(RAIZ, "sync")
    for b in sorted(glob.glob(os.path.join(SYNC, "*.py.bin"))):
        open(b[:-4], "wb").write(descifrar(key, open(b, "rb").read()))
    reg = {}
    for b in sorted(glob.glob(os.path.join(DATA, "*.bin"))):
        nombre = os.path.basename(b)[:-4]
        raw = descifrar(key, open(b, "rb").read())
        open(os.path.join(DATA, nombre), "wb").write(raw)
        reg[nombre] = hashlib.sha256(raw).hexdigest()
    json.dump(reg, open(REGISTRO, "w"))
    print("abiertos", len(reg))


def cerrar(key):
    try:
        reg = json.load(open(REGISTRO))
    except Exception:
        reg = {}
    nuevos = iguales = 0
    planos = [p for p in glob.glob(os.path.join(DATA, "*")) if p.endswith(EXT)]
    for p in planos:
        nombre = os.path.basename(p)
        raw = open(p, "rb").read()
        b = p + ".bin"
        if reg.get(nombre) == hashlib.sha256(raw).hexdigest() and os.path.exists(b):
            iguales += 1
        else:
            open(b, "wb").write(cifrar(key, raw))
            nuevos += 1
        os.remove(p)
    # .bin de archivos que el proceso eliminó (p. ej. meses viejos)
    vivos = {os.path.basename(p) for p in planos}
    borrados = 0
    for b in glob.glob(os.path.join(DATA, "*.bin")):
        if os.path.basename(b)[:-4] not in vivos:
            os.remove(b)
            borrados += 1
    print("cifrados", nuevos, "sin cambios", iguales, "eliminados", borrados)


if __name__ == "__main__":
    key = llave()
    if key is None:
        sys.exit("Falta el secreto TABLERO_KEY: no se publica nada sin cifrar")
    {"abrir": abrir, "cerrar": cerrar}[sys.argv[1]](key)

import os
import re
import shutil
import time
import unicodedata
import urllib.parse
import urllib.request
from pathlib import Path
from guessit import guessit

DRY_RUN = False         # True = solo simula; False = mueve de verdad
MIN_ANTIGUEDAD = 60     # segundos sin modificar antes de tocar un archivo

TOKEN = os.environ.get("TELEGRAM_TOKEN", "")
CHAT_ID = os.environ.get("TELEGRAM_CHAT_ID", "")

BASE = Path("/mnt/plexmedia")
COMPLETED = BASE / "telegrambot2" / "completed"
DEST_LIBROS = BASE / "Books"
DEST_PELIS = BASE / "Peliculas"
DEST_SERIES = BASE / "Series"

EXT_LIBROS = {".epub", ".pdf", ".mobi", ".azw3", ".cbz", ".cbr"}
EXT_VIDEO = {".mkv", ".mp4", ".avi", ".mov", ".m4v"}

ETIQUETAS = {"libro": "📚 Libro", "pelicula": "🎬 Película", "serie": "📺 Serie"}

avisados = set()   # avisos ya enviados, para no repetirlos cada minuto


def avisar(texto):
    """Envía un mensaje por Telegram. Si falla, no rompe el script."""
    if not TOKEN or not CHAT_ID:
        return
    try:
        datos = urllib.parse.urlencode({"chat_id": CHAT_ID, "text": texto}).encode()
        url = f"https://api.telegram.org/bot{TOKEN}/sendMessage"
        urllib.request.urlopen(url, data=datos, timeout=15)
    except Exception as e:
        print(f"   (no se pudo avisar por Telegram: {e})")


def avisar_una_vez(clave, texto):
    if clave in avisados:
        return
    avisados.add(clave)
    avisar(texto)


def espacio_libre():
    uso = shutil.disk_usage(BASE)
    gb = 1024 ** 3
    return f"{uso.free / gb:.1f} GB libres de {uso.total / gb:.1f} GB"


UMBRAL_GB = 5          # avisa cuando quedan menos de estos GB
disco_bajo = False


def comprobar_disco():
    """Avisa una sola vez al bajar del umbral y otra al recuperarse."""
    global disco_bajo
    libre_gb = shutil.disk_usage(BASE).free / 1024 ** 3
    if libre_gb < UMBRAL_GB and not disco_bajo:
        disco_bajo = True
        print(f"AVISO: poco espacio en disco, {espacio_libre()}")
        avisar(f"⚠️ Poco espacio en disco: {espacio_libre()}")
    elif libre_gb >= UMBRAL_GB + 1 and disco_bajo:
        disco_bajo = False
        avisar(f"✅ Espacio recuperado: {espacio_libre()}")


def normalizar(texto):
    texto = unicodedata.normalize("NFD", texto)
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    texto = re.sub(r"[^a-z0-9]+", " ", texto.lower())
    return texto.strip()


def carpeta_serie(titulo, temporada):
    nombre = f"{titulo} S{temporada:02d}"
    objetivo = normalizar(nombre)
    if DEST_SERIES.exists():
        for c in DEST_SERIES.iterdir():
            if c.is_dir() and normalizar(c.name) == objetivo:
                return c
    return DEST_SERIES / nombre


def clasificar(ruta):
    ext = ruta.suffix.lower()
    if ext in EXT_LIBROS:
        return "libro", None
    if ext in EXT_VIDEO:
        info = guessit(ruta.name)
        if info.get("type") == "episode":
            return "serie", info
        return "pelicula", info
    return "ignorar", None


def calcular_destino(ruta, tipo, info):
    if tipo == "libro":
        return DEST_LIBROS / ruta.name
    if tipo == "pelicula":
        return DEST_PELIS / ruta.name
    if tipo == "serie":
        titulo = info.get("title")
        temporada = info.get("season")
        if not titulo or not temporada:
            return None
        return carpeta_serie(titulo, temporada) / ruta.name
    return None


def mover(origen, destino, tipo):
    if destino.exists():
        print(f"   YA EXISTE, no toco nada: {destino}")
        avisar_una_vez(("existe", str(origen)),
                       f"⚠️ Ya existe en destino, no lo he movido:\n{origen.name}")
        return

    carpeta_nueva = not destino.parent.exists()

    if DRY_RUN:
        print(f"   -> MOVERIA A: {destino}")
        return

    destino.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(origen), str(destino))

    linea = f"   -> MOVIDO A: {destino}"
    mensaje = f"{ETIQUETAS[tipo]}: {origen.name}\n➡️

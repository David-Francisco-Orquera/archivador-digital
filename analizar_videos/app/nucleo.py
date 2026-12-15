"""Lógica de Analizar videos, SIN ventana (se prueba con pytest).

Por cada video: fotogramas cada N segundos, mosaicos de 9 con el minuto marcado, audio y su
transcripción, y un PARA_CLAUDE.txt que junta todo. Nada se inventa: si algo falla, queda escrito.
"""
from __future__ import annotations

import datetime as dt
import re
import shutil
import tempfile
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path

from piezas import rutas, sin_consola

EXTENSIONES = (".mp4", ".mov", ".avi", ".mkv", ".wmv", ".m4v", ".webm", ".3gp", ".mpg", ".mpeg", ".flv")
IDIOMAS = {"Español": "es", "Inglés": "en", "Portugués": "pt", "Detectar solo": None}
MODELO = "small"
# Copia del modelo de voz en GitHub (la misma red que usan las actualizaciones). Si no se puede,
# se baja de Hugging Face, el sitio original del modelo.
URL_MODELO = ("https://github.com/david-francisco-orquera/archivador-digital/releases/download/"
              "modelo-voz/faster-whisper-small.zip")
COLUMNAS, FILAS, ANCHO_CELDA = 3, 3, 640


@dataclass
class Opciones:
    cada: float = 10.0
    transcribir: bool = True
    idioma: str | None = "es"
    modelo: str = MODELO


def mmss(seg: float) -> str:
    s = int(round(seg))
    return "%02d:%02d" % (s // 60, s % 60)


def es_video(ruta) -> bool:
    return Path(ruta).suffix.lower() in EXTENSIONES


def ffmpeg() -> str:
    import imageio_ffmpeg
    return imageio_ffmpeg.get_ffmpeg_exe()


def _correr(cmd: list[str], timeout: float = 600) -> tuple[int, str]:
    r = sin_consola.ejecutar([str(c) for c in cmd], timeout=timeout)
    return r.returncode, (r.stderr or b"").decode("utf-8", "ignore")


def info_video(video) -> tuple[float | None, bool]:
    """(duración en segundos, tiene audio)."""
    _, texto = _correr([ffmpeg(), "-hide_banner", "-i", video], timeout=60)
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", texto)
    dur = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else None
    return dur, re.search(r"Stream #\S+.*Audio:", texto) is not None


def tiempos(duracion: float, cada: float) -> list[float]:
    cada = max(1.0, float(cada))
    ts, t = [], 0.0
    while t < duracion - 0.2:
        ts.append(round(t, 2))
        t += cada
    return ts or [0.0]


def carpeta_salida(video) -> Path:
    nombre = rutas.nombre_archivo_seguro(Path(video).stem, 80)
    d = rutas.carpeta_trabajo() / f"{nombre} - {dt.datetime.now():%Y-%m-%d %H%M%S}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def fotograma(video, t: float, destino: Path) -> bool:
    _correr([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-ss", "%.2f" % t, "-i", video,
             "-frames:v", "1", "-vf", "scale='min(1280,iw)':-2", "-q:v", "3", destino], timeout=120)
    return destino.exists() and destino.stat().st_size > 0


def _fuente(tam: int):
    from PIL import ImageFont
    for f in ("arialbd.ttf", "arial.ttf", "DejaVuSans-Bold.ttf", "DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(f, tam)
        except OSError:
            pass
    try:
        return ImageFont.load_default(size=tam)
    except TypeError:
        return ImageFont.load_default()


def mosaicos(fotos: list[tuple[float, Path]], carpeta: Path) -> list[tuple[float, float, Path]]:
    """Hojas de 3x3 fotogramas con el minuto en amarillo arriba a la izquierda."""
    from PIL import Image, ImageDraw
    carpeta.mkdir(parents=True, exist_ok=True)
    letra, hechos, por_hoja = _fuente(28), [], COLUMNAS * FILAS
    for n, ini in enumerate(range(0, len(fotos), por_hoja), start=1):
        grupo = fotos[ini:ini + por_hoja]
        imgs = []
        for t, ruta in grupo:
            with Image.open(ruta) as im:
                im = im.convert("RGB")
                imgs.append((t, im.resize((ANCHO_CELDA, max(1, int(im.height * ANCHO_CELDA / im.width))))))
        alto = max(im.height for _, im in imgs)
        hoja = Image.new("RGB", (COLUMNAS * ANCHO_CELDA, ((len(imgs) + COLUMNAS - 1) // COLUMNAS) * alto), "white")
        dib = ImageDraw.Draw(hoja)
        for k, (t, im) in enumerate(imgs):
            x, y = (k % COLUMNAS) * ANCHO_CELDA, (k // COLUMNAS) * alto
            hoja.paste(im, (x, y))
            etiqueta = f" {mmss(t)} "
            dib.rectangle(dib.textbbox((x + 6, y + 6), etiqueta, font=letra), fill="black")
            dib.text((x + 6, y + 6), etiqueta, fill="yellow", font=letra)
        a, b = grupo[0][0], grupo[-1][0]
        ruta = carpeta / f"mosaico_{n:02d}_{mmss(a).replace(':', 'm')}_a_{mmss(b).replace(':', 'm')}.jpg"
        hoja.save(ruta, quality=85)
        hechos.append((a, b, ruta))
    return hechos


def sacar_audio(video, destino: Path) -> str:
    """'' si salió bien; si no, el motivo."""
    _, err = _correr([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-i", video,
                      "-vn", "-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", destino])
    if destino.exists() and destino.stat().st_size > 1000:
        return ""
    return err.strip()[:300] or "no se pudo sacar el audio"


def video_prueba(carpeta: Path) -> Path:
    """Video FICTICIO de 25 s: barras de color con contador y un tono (nunca datos reales)."""
    v = carpeta / "video de prueba.mp4"
    _correr([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y",
                    "-f", "lavfi", "-i", "testsrc=duration=25:size=640x360:rate=10",
                    "-f", "lavfi", "-i", "sine=frequency=440:duration=25",
                    "-shortest", "-c:v", "mpeg4", "-c:a", "aac", v])
    return v


# ------------------------------------------------------------------ modelo de voz
def carpeta_modelo(modelo: str = MODELO) -> Path:
    return rutas.carpeta_local() / "modelos" / f"faster-whisper-{modelo}"


def modelo_listo(modelo: str = MODELO) -> bool:
    d = carpeta_modelo(modelo)
    return (d / "model.bin").exists() and (d / "config.json").exists()


def bajar_modelo(avisar=None, modelo: str = MODELO, url: str = URL_MODELO) -> Path:
    """Baja el modelo una sola vez a esta computadora (no a Documentos). Primero de GitHub; si no se
    puede, de Hugging Face. Devuelve la carpeta o levanta el error con los dos motivos."""
    destino = carpeta_modelo(modelo)
    if modelo_listo(modelo):
        return destino
    errores = []
    tmp = Path(tempfile.mkdtemp(prefix="modelo_"))
    try:
        try:
            zipf = tmp / "modelo.zip"
            with urllib.request.urlopen(url, timeout=60) as r, open(zipf, "wb") as f:
                total, hecho = int(r.headers.get("Content-Length") or 0), 0
                while True:
                    trozo = r.read(1024 * 1024)
                    if not trozo:
                        break
                    f.write(trozo)
                    hecho += len(trozo)
                    if avisar and total:
                        avisar(hecho // 1048576, total // 1048576, "Bajando el modelo de voz (solo la primera vez), MB")
            with zipfile.ZipFile(zipf) as z:
                z.extractall(tmp / "x")
            origen = next((p.parent for p in (tmp / "x").rglob("model.bin")), None)
            if origen is None:
                raise RuntimeError("el zip no trae model.bin")
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.rmtree(destino, ignore_errors=True)
            shutil.copytree(origen, destino)
        except Exception as e:  # noqa: BLE001
            errores.append(f"GitHub: {e}")
            try:
                if avisar:
                    avisar(0, 0, "Bajando el modelo de voz desde Hugging Face (solo la primera vez)...")
                from faster_whisper.utils import download_model
                bajado = Path(download_model(modelo, cache_dir=str(rutas.carpeta_local() / "hf")))
                destino.parent.mkdir(parents=True, exist_ok=True)
                shutil.rmtree(destino, ignore_errors=True)
                shutil.copytree(bajado, destino)
            except Exception as e2:  # noqa: BLE001
                errores.append(f"Hugging Face: {e2}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if not modelo_listo(modelo):
        raise RuntimeError("No se pudo bajar el modelo de voz. " + " | ".join(errores))
    return destino


_modelos: dict = {}


def cargar_modelo(carpeta: Path):
    from faster_whisper import WhisperModel
    clave = str(carpeta)
    if clave not in _modelos:
        _modelos[clave] = WhisperModel(clave, device="cpu", compute_type="int8")
    return _modelos[clave]


def leer_wav(wav: Path):
    """El audio (16 kHz, mono, 16 bits, como lo deja sacar_audio) como números para el modelo.
    Se lee aquí y no con la librería av, que cambia de una versión a otra."""
    import wave

    import numpy as np
    with wave.open(str(wav), "rb") as w:
        if w.getframerate() != 16000 or w.getnchannels() != 1 or w.getsampwidth() != 2:
            raise ValueError("el audio no quedó en 16 kHz mono")
        datos = w.readframes(w.getnframes())
    return np.frombuffer(datos, dtype=np.int16).astype(np.float32) / 32768.0


def transcribir(wav: Path, carpeta_mod: Path, idioma: str | None, avisar=None, parar=lambda: False):
    """Lista de (inicio, fin, texto) e idioma detectado."""
    m = cargar_modelo(carpeta_mod)
    audio = leer_wav(wav)
    try:
        segs, info = m.transcribe(audio, language=idioma, vad_filter=True, beam_size=5)
    except Exception:  # noqa: BLE001 - sin filtro de silencios si ese paso falla
        segs, info = m.transcribe(audio, language=idioma, beam_size=5)
    total = max(1, int(info.duration or 1))
    salida = []
    for s in segs:
        if parar():
            break
        salida.append((s.start, s.end, s.text.strip()))
        if avisar:
            avisar(min(total, int(s.end)), total, "Transcribiendo el audio, segundos")
    return salida, info.language


# ------------------------------------------------------------------ todo junto
def procesar_video(video, op: Opciones, t=None) -> dict:
    """Corre en segundo plano (t = Trabajador: t.avisar / t.parar). Devuelve el resumen."""
    video = str(video)
    avisar = (lambda i, n, x: t.avisar(i, n, f"{Path(video).name}: {x}")) if t is not None else None
    parar = (lambda: t.parar) if t is not None else (lambda: False)
    res = {"video": Path(video).name, "carpeta": None, "fotos": 0, "mosaicos": [], "frases": 0, "nota": ""}
    dur, con_audio = info_video(video)
    if not dur:
        res["nota"] = "No se pudo leer como video."
        return res
    salida = carpeta_salida(video)
    res["carpeta"] = salida
    ts = tiempos(dur, op.cada)
    fotos = []
    for i, tt in enumerate(ts, start=1):
        if parar():
            return res
        if avisar:
            avisar(i, len(ts), "fotogramas")
        nombre = salida / "fotogramas" / f"{i:03d}_{mmss(tt).replace(':', 'm')}s.jpg"
        nombre.parent.mkdir(exist_ok=True)
        if fotograma(video, tt, nombre):
            fotos.append((tt, nombre))
    res["fotos"] = len(fotos)
    res["mosaicos"] = mosaicos(fotos, salida / "mosaicos") if fotos else []

    lineas, nota = [], ""
    if not op.transcribir:
        nota = "(No se pidió transcribir el audio.)"
    elif not con_audio:
        nota = "(El video no tiene audio.)"
    else:
        wav = salida / "audio.wav"
        error = sacar_audio(video, wav)
        if error:
            nota = f"(No se pudo sacar el audio: {error})"
        else:
            try:
                carpeta_mod = bajar_modelo(avisar, op.modelo)
                if avisar:
                    avisar(0, 0, "Cargando el modelo de voz...")
                segs, _ = transcribir(wav, carpeta_mod, op.idioma, avisar, parar)
                lineas = [f"[{mmss(a)} - {mmss(b)}] {txt}" for a, b, txt in segs if txt]
                if not lineas:
                    nota = "(No se reconoció voz en el audio.)"
            except Exception as e:  # noqa: BLE001
                nota = f"(La transcripción falló: {e}. El audio quedó en audio.wav.)"
    res["frases"], res["nota"] = len(lineas), nota
    (salida / "transcripcion.txt").write_text("\n".join(lineas) or nota, encoding="utf-8")

    texto = [f"VIDEO: {Path(video).name}", f"Duración: {mmss(dur)}",
             f"Fotogramas: uno cada {op.cada:g} segundos ({len(fotos)} en total)", "",
             "MOSAICOS (cada uno trae hasta 9 fotogramas, con el minuto en amarillo):"]
    texto += [f"  {r.name}  ->  {mmss(a)} a {mmss(b)}" for a, b, r in res["mosaicos"]]
    texto += ["", "TRANSCRIPCIÓN DEL AUDIO:"] + (lineas or [nota])
    (salida / "PARA_CLAUDE.txt").write_text("\n".join(texto), encoding="utf-8")
    return res


def procesar(t, videos: list[str], op: Opciones) -> list[dict]:
    resultados = []
    for v in videos:
        if t is not None and t.parar:
            break
        try:
            resultados.append(procesar_video(v, op, t))
        except Exception as e:  # noqa: BLE001
            resultados.append({"video": Path(v).name, "carpeta": None, "fotos": 0, "mosaicos": [],
                               "frases": 0, "nota": f"Error: {e}"})
    return resultados

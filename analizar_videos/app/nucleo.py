"""Lógica de Analizar videos, SIN ventana (se prueba con pytest).

Por cada video: fotogramas cuando cambia la imagen (y al menos uno cada N segundos), sin repetidos,
uno extra donde el que habla señala algo, mosaicos de 9 con el minuto marcado, el texto (subtítulos
del video si los trae, si no la transcripción del audio) y un PARA_CLAUDE.txt que pone cada mosaico
junto a lo que se dijo en ese tramo. Nada se inventa: si algo falla, queda escrito.

Ideas tomadas (no código) de proyectos abiertos: claude-real-video y watch-video (escenas, quitar
repetidos, señalar), vidwise (imagen junto a lo dicho).
"""
from __future__ import annotations

import datetime as dt
import os
import re
import unicodedata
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
MODELO_ALTO = "large-v3-turbo"
# Calidad de oído: nombre en la ventana -> modelo de voz. El Alto va primero (es el que se usa si no
# se elige otro): en las pruebas se equivocó en la mitad de palabras que el Normal y tardó solo ~1,4 veces más.
CALIDADES = {"Alta (entiende mejor)": MODELO_ALTO, "Normal (más rápida, baja menos)": MODELO}
# Copias de los modelos de voz en GitHub (la misma red que usan las actualizaciones). Si no se puede,
# se bajan de Hugging Face, el sitio original del modelo.
_RELEASE_MODELOS = "https://github.com/david-francisco-orquera/archivador-digital/releases/download/modelo-voz/"
URLS_MODELO = {MODELO: _RELEASE_MODELOS + "faster-whisper-small.zip",
               MODELO_ALTO: _RELEASE_MODELOS + "faster-whisper-large-v3-turbo.zip"}
URL_MODELO = URLS_MODELO[MODELO]
COLUMNAS, FILAS, ANCHO_CELDA = 3, 3, 640

UMBRAL_ESCENA = 0.30     # cuánto debe cambiar la imagen para contar como escena nueva (0 a 1)
MAX_CRUDOS = 1500        # tope de fotogramas que se sacan antes de quitar repetidos
MAX_FOTOS = 300          # tope final de fotogramas por video
VENTANA_REPETIDOS = 4    # se compara con los últimos 4 guardados (una toma que vuelve no se repite)
HUELLA = (320, 180)      # tamaño al que se achica cada cuadro para compararlo
DIF_PIXEL = 20           # un punto "cambió" si se movió más de esto (0 a 255)
DIF_MINIMA = 0.001       # repetido si cambió menos del 0,1 % de los puntos (solo casi idénticos)
MAX_SENALADOS = 30
# Frases donde el que habla señala la pantalla (sin tildes, en minúsculas).
SENALES = (
    "como pueden ver", "como puedes ver", "como puede ver", "como se puede ver", "como se ve",
    "como ven", "como vemos", "se ve aqui", "pueden ver aqui", "miren", "mira aqui", "mire aqui",
    "fijense", "fijate", "fijese", "observen", "observa aqui", "vean", "veamos aqui", "aqui tenemos",
    "aqui esta", "aqui estan", "aqui ven", "aqui vemos", "aqui se ve", "esto de aqui", "en pantalla",
    "aca tenemos", "aca esta", "aca ven",
    "as you can see", "look at this", "look here", "right here", "over here", "watch this",
    "como voces podem ver", "como podem ver", "olhem", "vejam", "aqui temos", "aqui voce ve",
)
# Volumen parejo y sin zumbidos graves. NO se quita "ruido": en las pruebas eso empeoró la
# transcripción; subir las partes de voz baja sí ayudó.
FILTRO_AUDIO = "highpass=f=80,lowpass=f=8000,dynaudnorm=f=150:g=15:p=0.9"


@dataclass
class Opciones:
    cada: float = 10.0          # al menos un fotograma cada N segundos
    transcribir: bool = True
    idioma: str | None = "es"
    modelo: str = MODELO_ALTO
    escenas: bool = True        # además, uno cada vez que cambia la imagen, y sin repetidos
    senalar: bool = True        # uno extra donde el que habla señala algo
    subtitulos: bool = True     # usar los subtítulos del video si los trae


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


def fotogramas_fijos(video, duracion: float, cada: float, carpeta: Path, avisar=None, parar=lambda: False):
    """Como en la 1.0: un fotograma cada N segundos (respaldo si la búsqueda de escenas falla)."""
    carpeta.mkdir(parents=True, exist_ok=True)
    ts, fotos = tiempos(duracion, cada), []
    for i, tt in enumerate(ts, start=1):
        if parar():
            break
        if avisar:
            avisar(i, len(ts), "fotogramas")
        nombre = carpeta / f"{i:03d}_{mmss(tt).replace(':', 'm')}s.jpg"
        if fotograma(video, tt, nombre):
            fotos.append((tt, nombre))
    return fotos


def fotogramas_por_escena(video, duracion: float, piso: float, carpeta: Path,
                          umbral: float = UMBRAL_ESCENA, maximo: int = MAX_CRUDOS):
    """Una sola pasada de ffmpeg: un cuadro cada vez que cambia la escena y, además, al menos uno
    cada `piso` segundos. Devuelve [(segundo, ruta)] o levanta error si algo no cuadra."""
    carpeta.mkdir(parents=True, exist_ok=True)
    piso = max(1.0, float(piso))
    eleccion = f"select='isnan(prev_selected_t)+gt(scene,{umbral})+gte(t-prev_selected_t,{piso:g})'"
    filtro = f"{eleccion},showinfo,scale='min(1280,iw)':-2"
    plazo = max(600.0, duracion * 3)
    codigo, texto = _correr([ffmpeg(), "-hide_banner", "-nostats", "-i", video, "-map", "0:v:0",
                             "-vf", filtro, "-fps_mode", "vfr", "-frames:v", str(maximo), "-q:v", "3",
                             carpeta / "%05d.jpg"], timeout=plazo)
    archivos = sorted(carpeta.glob("[0-9][0-9][0-9][0-9][0-9].jpg"))
    momentos = [float(x) for x in re.findall(r"Parsed_showinfo.*?pts_time:\s*(-?[\d.]+)", texto)]
    if codigo != 0 or not archivos or len(momentos) < len(archivos):
        for a in archivos:
            a.unlink(missing_ok=True)
        raise RuntimeError(f"no se pudo buscar escenas (código {codigo})")
    fotos = []
    for t, a in zip(momentos, archivos):
        t = max(0.0, t)
        nuevo = carpeta / f"{len(fotos) + 1:03d}_{mmss(t).replace(':', 'm')}s.jpg"
        a.rename(nuevo)
        fotos.append((t, nuevo))
    return fotos


def _huella(ruta: Path):
    import numpy as np
    from PIL import Image
    with Image.open(ruta) as im:
        return np.asarray(im.convert("RGB").resize(HUELLA), dtype=np.int16)


def _cambio(a, b) -> float:
    """Parte de los puntos (0 a 1) que cambió de verdad entre dos huellas."""
    return float((abs(a - b).max(axis=2) > DIF_PIXEL).mean())


def quitar_repetidos(fotos: list[tuple[float, Path]], minimo: float = DIF_MINIMA,
                     ventana: int = VENTANA_REPETIDOS) -> tuple[list[tuple[float, Path]], int, list]:
    """Borra los cuadros casi idénticos a alguno de los últimos `ventana` que se guardaron.
    Así una pantalla quieta queda en un cuadro y una toma que vuelve (A-B-A) no se manda dos veces.
    Devuelve (guardados, cuántos se quitaron, vueltas) con vueltas = [(segundo, segundo del igual)]:
    cuando la imagen vuelve a una que ya se vio antes (no la inmediata anterior)."""
    guardadas, huellas, quitadas, vueltas = [], [], 0, []
    for t, ruta in fotos:
        h = _huella(ruta)
        if huellas:
            recientes = list(range(max(0, len(huellas) - ventana), len(huellas)))
            difs = [(_cambio(h, huellas[k]), k) for k in recientes]
            dif, k = min(difs)
            if dif < minimo:
                ruta.unlink(missing_ok=True)
                quitadas += 1
                if k != len(huellas) - 1 and not (vueltas and vueltas[-1][1] == guardadas[k][0]):
                    vueltas.append((t, guardadas[k][0]))
                continue
        guardadas.append((t, ruta))
        huellas.append(h)
    return guardadas, quitadas, vueltas


def _reducir(fotos: list, maximo: int = MAX_FOTOS) -> list:
    """Si quedaron demasiados cuadros, deja `maximo` repartidos parejo (y borra los demás)."""
    if len(fotos) <= maximo:
        return fotos
    paso = len(fotos) / maximo
    quedan = {int(i * paso) for i in range(maximo)}
    salida = []
    for i, f in enumerate(fotos):
        if i in quedan:
            salida.append(f)
        else:
            f[1].unlink(missing_ok=True)
    return salida


def sin_acentos(texto: str) -> str:
    t = unicodedata.normalize("NFKD", texto.lower())
    return "".join(c for c in t if not unicodedata.combining(c))


def _palabras(texto: str) -> list[str]:
    return re.findall(r"[a-z0-9ñ]+", sin_acentos(texto))


def momentos_senalados(segs: list, maximo: int = MAX_SENALADOS) -> list[tuple[float, str]]:
    """Segundos donde el que habla señala algo ("como pueden ver", "miren"...), con la frase.
    Con el tiempo de cada palabra va justo al final de la frase; si no, se calcula dentro de la frase."""
    frases = [s.split() for s in SENALES]
    hallados = []
    for seg in segs:
        a, b, texto = seg[0], seg[1], seg[2]
        palabras = seg[3] if len(seg) > 3 and seg[3] else None
        if palabras:
            fichas = []  # (palabra limpia, fin)
            for p0, p1, w in palabras:
                for x in _palabras(w):
                    fichas.append((x, p1))
        else:
            todas = _palabras(texto)
            n = max(1, len(todas))
            fichas = [(x, a + (b - a) * (i + 1) / n) for i, x in enumerate(todas)]
        solo = [x for x, _ in fichas]
        for frase in frases:
            k = len(frase)
            for i in range(len(solo) - k + 1):
                if solo[i:i + k] == frase:
                    hallados.append((round(fichas[i + k - 1][1] + 0.5, 2), " ".join(frase)))
    hallados.sort()
    salida = []
    for t, f in hallados:
        if salida and t - salida[-1][0] < 2.0:
            continue
        salida.append((t, f))
    return salida[:maximo]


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


def mosaicos(fotos: list, carpeta: Path) -> list[tuple[float, float, Path]]:
    """Hojas de 3x3 fotogramas con el minuto en amarillo arriba a la izquierda. Un fotograma
    (segundo, ruta, True) es donde el que habla señala algo: su minuto va en rojo con "SEÑALA"."""
    from PIL import Image, ImageDraw
    carpeta.mkdir(parents=True, exist_ok=True)
    letra, hechos, por_hoja = _fuente(28), [], COLUMNAS * FILAS
    for n, ini in enumerate(range(0, len(fotos), por_hoja), start=1):
        grupo = fotos[ini:ini + por_hoja]
        imgs = []
        for f in grupo:
            t, ruta, senala = f[0], f[1], bool(len(f) > 2 and f[2])
            with Image.open(ruta) as im:
                im = im.convert("RGB")
                imgs.append((t, senala, im.resize((ANCHO_CELDA, max(1, int(im.height * ANCHO_CELDA / im.width))))))
        alto = max(im.height for _, _, im in imgs)
        hoja = Image.new("RGB", (COLUMNAS * ANCHO_CELDA, ((len(imgs) + COLUMNAS - 1) // COLUMNAS) * alto), "white")
        dib = ImageDraw.Draw(hoja)
        for k, (t, senala, im) in enumerate(imgs):
            x, y = (k % COLUMNAS) * ANCHO_CELDA, (k // COLUMNAS) * alto
            hoja.paste(im, (x, y))
            etiqueta = f" {mmss(t)} SEÑALA " if senala else f" {mmss(t)} "
            dib.rectangle(dib.textbbox((x + 6, y + 6), etiqueta, font=letra), fill="red" if senala else "black")
            dib.text((x + 6, y + 6), etiqueta, fill="white" if senala else "yellow", font=letra)
        a, b = grupo[0][0], grupo[-1][0]
        ruta = carpeta / f"mosaico_{n:02d}_{mmss(a).replace(':', 'm')}_a_{mmss(b).replace(':', 'm')}.jpg"
        hoja.save(ruta, quality=85)
        hechos.append((a, b, ruta))
    return hechos


def sacar_audio(video, destino: Path, limpiar: bool = True) -> str:
    """'' si salió bien; si no, el motivo. Con `limpiar` empareja el volumen y quita zumbidos graves
    (si ese filtro falla, se saca el audio tal cual)."""
    err = ""
    for filtro in ([FILTRO_AUDIO, None] if limpiar else [None]):
        destino.unlink(missing_ok=True)
        cmd = [ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-i", video, "-map", "0:a:0", "-vn"]
        if filtro:
            cmd += ["-af", filtro]
        _, err = _correr(cmd + ["-ac", "1", "-ar", "16000", "-c:a", "pcm_s16le", destino])
        if destino.exists() and destino.stat().st_size > 1000:
            return ""
    return err.strip()[:300] or "no se pudo sacar el audio"


# ------------------------------------------------------------------ subtítulos que trae el video
_TIEMPO = r"(?:(\d+):)?(\d{1,2}):(\d{2})[,.](\d{1,3})"


def _seg(h, m, s, ms) -> float:
    return int(h or 0) * 3600 + int(m) * 60 + int(s) + int((ms or "0").ljust(3, "0")[:3]) / 1000


def leer_subtitulos(ruta: Path) -> list[tuple[float, float, str]]:
    """Lee un .srt o .vtt: [(inicio, fin, texto)] sin etiquetas de formato."""
    texto = Path(ruta).read_text(encoding="utf-8-sig", errors="replace").replace("\r", "")
    salida = []
    for bloque in re.split(r"\n\s*\n", texto):
        lineas = [x for x in bloque.split("\n") if x.strip()]
        for i, linea in enumerate(lineas):
            m = re.search(_TIEMPO + r"\s*-->\s*" + _TIEMPO, linea)
            if m:
                g = m.groups()
                dicho = " ".join(lineas[i + 1:])
                dicho = re.sub(r"<[^>]+>|\{[^}]*\}", "", dicho).strip()
                if dicho:
                    salida.append((_seg(*g[:4]), _seg(*g[4:]), re.sub(r"\s+", " ", dicho)))
                break
    salida.sort()
    # las líneas idénticas seguidas (subtítulos que se repiten al desplazarse) van una sola vez
    limpio = []
    for s in salida:
        if limpio and limpio[-1][2] == s[2]:
            limpio[-1] = (limpio[-1][0], s[1], s[2])
        else:
            limpio.append(s)
    return limpio


_IDIOMAS_3 = {"es": ("spa", "es", "esp"), "en": ("eng", "en"), "pt": ("por", "pt", "pob")}


def subtitulos_del_video(video, carpeta: Path, idioma: str | None) -> tuple[list, str]:
    """Busca subtítulos: primero un .srt/.vtt al lado del video (mismo nombre), después una pista
    de texto dentro del video. Devuelve (segmentos, de dónde salieron) o ([], '')."""
    v = Path(video)
    junto = sorted(p for p in v.parent.glob(glob_escape(v.stem) + ".*")
                   if p.suffix.lower() in (".srt", ".vtt") and p.is_file())
    if idioma:
        junto.sort(key=lambda p: 0 if any(f".{x}." in p.name.lower() for x in _IDIOMAS_3.get(idioma, ())) else 1)
    for p in junto:
        try:
            segs = leer_subtitulos(p)
        except OSError:
            continue
        if segs:
            return segs, f"subtítulos del archivo {p.name}"
    _, info = _correr([ffmpeg(), "-hide_banner", "-i", video], timeout=60)
    pistas = re.findall(r"Stream #\d+:\d+(?:\[\w+\])?(?:\((\w+)\))?: Subtitle: (\w+)", info)
    texto_ok = {"subrip", "srt", "ass", "ssa", "mov_text", "webvtt", "text"}
    orden = [i for i, (_, c) in enumerate(pistas) if c.lower() in texto_ok]
    if idioma:
        orden.sort(key=lambda i: 0 if pistas[i][0].lower() in _IDIOMAS_3.get(idioma, ()) else 1)
    for i in orden:
        destino = carpeta / f"subtitulos_pista{i + 1}.srt"
        _correr([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-i", video, "-map", f"0:s:{i}",
                 "-c:s", "srt", destino], timeout=120)
        if destino.exists():
            segs = leer_subtitulos(destino)
            if segs:
                return segs, f"subtítulos que trae el video (pista {i + 1})"
    return [], ""


def glob_escape(texto: str) -> str:
    return re.sub(r"([\[\]*?])", r"[\1]", texto)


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


def bajar_modelo(avisar=None, modelo: str = MODELO, url: str | None = None) -> Path:
    """Baja el modelo una sola vez a esta computadora (no a Documentos). Primero de GitHub; si no se
    puede, de Hugging Face. Devuelve la carpeta o levanta el error con los dos motivos."""
    destino = carpeta_modelo(modelo)
    if modelo_listo(modelo):
        return destino
    url = url or URLS_MODELO.get(modelo, URL_MODELO)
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
        # La mitad de los hilos del procesador (más que eso no acelera y traba la compu).
        hilos = max(4, (os.cpu_count() or 4) // 2)
        _modelos[clave] = WhisperModel(clave, device="cpu", compute_type="int8", cpu_threads=hilos)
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


def _inventado(seg) -> bool:
    """Frases que el modelo de voz suele inventar en silencios o música."""
    t = sin_acentos(seg.text)
    if "amara.org" in t or "subtitulos realizados por" in t or "subtitulado por" in t:
        return True
    return (getattr(seg, "no_speech_prob", 0) or 0) > 0.6 and (getattr(seg, "avg_logprob", 0) or 0) < -1.0


def transcribir(wav: Path, carpeta_mod: Path, idioma: str | None, avisar=None, parar=lambda: False):
    """Lista de (inicio, fin, texto, palabras) e idioma detectado. palabras = [(inicio, fin, palabra)].

    Ajustes para oír mejor: no se arrastra el texto anterior (evita que repita frases en bucle),
    filtro de silencios más suave (no corta el final de las frases) y se quitan frases inventadas."""
    m = cargar_modelo(carpeta_mod)
    audio = leer_wav(wav)
    base = dict(language=idioma, beam_size=5, condition_on_previous_text=False, word_timestamps=True)
    try:
        segs, info = m.transcribe(audio, vad_filter=True,
                                  vad_parameters=dict(min_silence_duration_ms=500, speech_pad_ms=400), **base)
    except Exception:  # noqa: BLE001 - sin filtro de silencios si ese paso falla
        segs, info = m.transcribe(audio, **base)
    total = max(1, int(info.duration or 1))
    salida, anterior, repetidas = [], None, 0
    for s in segs:
        if parar():
            break
        if avisar:
            avisar(min(total, int(s.end)), total, "Transcribiendo el audio, segundos")
        texto = s.text.strip()
        if not texto or _inventado(s):
            continue
        repetidas = repetidas + 1 if texto == anterior else 0
        anterior = texto
        if repetidas >= 2:  # la misma frase 3 veces seguidas: el modelo se trabó
            continue
        palabras = [(w.start, w.end, w.word.strip()) for w in (s.words or [])]
        salida.append((s.start, s.end, texto, palabras))
    return salida, info.language


def para_claude(nombre: str, duracion: float, op: Opciones, fotos: list, quitadas: int, senalados: list,
                mos: list, segs: list, origen: str, nota: str, vueltas: list | None = None) -> str:
    """El texto que se sube a Claude: cada mosaico con lo que se dijo en ese tramo."""
    if op.escenas:
        como = (f"cuando cambia la imagen y al menos uno cada {op.cada:g} segundos; "
                f"se quitaron {quitadas} repetidos")
    else:
        como = f"uno cada {op.cada:g} segundos"
    lineas = [f"VIDEO: {nombre}", f"Duración: {mmss(duracion)}",
              f"Fotogramas: {len(fotos)} ({como})"]
    if op.senalar and segs:
        lineas.append(f"Fotogramas donde el que habla señala algo: {len(senalados)} (minuto en rojo con SEÑALA)")
    lineas.append(f"Texto: {origen}" if origen else f"Texto: {nota}")
    lineas += ["", "CÓMO LEERLO: cada bloque es una imagen de la carpeta mosaicos (hasta 9 fotogramas, "
               "con el minuto en amarillo) y lo que se dijo mientras se ven esos fotogramas.", ""]
    for k, (a, b, ruta) in enumerate(mos):
        desde = 0.0 if k == 0 else a
        hasta = mos[k + 1][0] if k + 1 < len(mos) else duracion + 1
        cuadros = [f for f in fotos if a <= f[0] <= b]
        marcas = ", ".join(mmss(f[0]) + (" (señala)" if len(f) > 2 and f[2] else "") for f in cuadros)
        lineas.append(f"=== {ruta.name}  ({mmss(a)} a {mmss(b)}) ===")
        lineas.append(f"Fotogramas: {marcas}")
        hasta_img = mos[k + 1][0] if k + 1 < len(mos) else duracion + 1
        for tv, igual in vueltas or []:
            if a <= tv < hasta_img:
                lineas.append(f"En {mmss(tv)} la imagen vuelve a ser la misma de {mmss(igual)} (no se repite el fotograma).")
        dichos = [x for x in segs if desde <= x[0] < hasta]
        if dichos:
            lineas += [f"[{mmss(x[0])} - {mmss(x[1])}] {x[2]}" for x in dichos]
        elif segs:
            lineas.append("(No se habla en este tramo.)")
        lineas.append("")
    if not segs:
        lineas += ["TEXTO DEL VIDEO:", nota]
    return "\n".join(lineas).rstrip() + "\n"


# ------------------------------------------------------------------ todo junto
def procesar_video(video, op: Opciones, t=None) -> dict:
    """Corre en segundo plano (t = Trabajador: t.avisar / t.parar). Devuelve el resumen."""
    video = str(video)
    avisar = (lambda i, n, x: t.avisar(i, n, f"{Path(video).name}: {x}")) if t is not None else None
    parar = (lambda: t.parar) if t is not None else (lambda: False)
    res = {"video": Path(video).name, "carpeta": None, "fotos": 0, "mosaicos": [], "frases": 0, "nota": "",
           "repetidos": 0, "senalados": 0, "origen": ""}
    dur, con_audio = info_video(video)
    if not dur:
        res["nota"] = "No se pudo leer como video."
        return res
    salida = carpeta_salida(video)
    res["carpeta"] = salida
    carpeta_fotos = salida / "fotogramas"

    # 1) fotogramas: por escena y sin repetidos (si eso falla, uno cada N segundos como antes)
    fotos, quitadas, vueltas = [], 0, []
    if op.escenas:
        if avisar:
            avisar(0, 0, "Buscando los cambios de imagen...")
        try:
            fotos = fotogramas_por_escena(video, dur, op.cada, carpeta_fotos)
            if avisar:
                avisar(0, 0, "Quitando fotogramas repetidos...")
            fotos, quitadas, vueltas = quitar_repetidos(fotos)
            fotos = _reducir(fotos)
        except Exception:  # noqa: BLE001
            fotos, quitadas, vueltas = [], 0, []
    if not fotos:
        op = Opciones(**{**op.__dict__, "escenas": False})
        fotos = fotogramas_fijos(video, dur, op.cada, carpeta_fotos, avisar, parar)
    if parar():
        return res
    res["repetidos"] = quitadas

    # 2) texto: subtítulos del video si los trae; si no, transcripción del audio
    segs, origen, nota = [], "", ""
    if not op.transcribir:
        nota = "(No se pidió transcribir el audio.)"
    else:
        if op.subtitulos:
            try:
                segs, origen = subtitulos_del_video(video, salida, op.idioma)
            except Exception:  # noqa: BLE001
                segs, origen = [], ""
        if not segs:
            if not con_audio:
                nota = "(El video no tiene audio.)"
            else:
                wav = salida / "audio.wav"
                error = sacar_audio(video, wav)
                if error:
                    nota = f"(No se pudo sacar el audio: {error})"
                else:
                    try:
                        usado = op.modelo
                        try:
                            carpeta_mod = bajar_modelo(avisar, usado)
                        except Exception as e_alto:  # noqa: BLE001 - si el Alto no baja, se usa el Normal
                            if usado == MODELO:
                                raise
                            usado = MODELO
                            carpeta_mod = bajar_modelo(avisar, usado)
                            res["aviso"] = f"No se pudo bajar el oído Alto ({e_alto}); se usó el Normal."
                        if avisar:
                            avisar(0, 0, "Cargando el modelo de voz...")
                        segs, _ = transcribir(wav, carpeta_mod, op.idioma, avisar, parar)
                        origen = f"transcrito del audio (modelo de voz {usado})" if segs else ""
                        if not segs:
                            nota = "(No se reconoció voz en el audio.)"
                    except Exception as e:  # noqa: BLE001
                        nota = f"(La transcripción falló: {e}. El audio quedó en audio.wav.)"
    if parar():
        return res

    # 3) un fotograma extra donde el que habla señala algo
    senalados = []
    if op.senalar and segs:
        for i, (tt, _frase) in enumerate(momentos_senalados(segs), start=1):
            tt = min(tt, max(0.0, dur - 0.3))
            cerca = [k for k, f in enumerate(fotos) if abs(f[0] - tt) <= 1.0]
            if cerca:
                k = cerca[0]
                fotos[k] = (fotos[k][0], fotos[k][1], True)
            else:
                nombre = carpeta_fotos / f"senala_{i:02d}_{mmss(tt).replace(':', 'm')}s.jpg"
                if not fotograma(video, tt, nombre):
                    continue
                fotos.append((tt, nombre, True))
            senalados.append(tt)
        fotos.sort(key=lambda f: f[0])
    res["fotos"], res["senalados"], res["origen"] = len(fotos), len(senalados), origen

    # 4) mosaicos y los textos
    res["mosaicos"] = mosaicos(fotos, salida / "mosaicos") if fotos else []
    lineas = [f"[{mmss(x[0])} - {mmss(x[1])}] {x[2]}" for x in segs]
    res["frases"], res["nota"] = len(lineas), nota
    (salida / "transcripcion.txt").write_text("\n".join(lineas) or nota, encoding="utf-8")
    (salida / "PARA_CLAUDE.txt").write_text(
        para_claude(Path(video).name, dur, op, fotos, quitadas, senalados, res["mosaicos"], segs, origen, nota,
                    vueltas),
        encoding="utf-8")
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

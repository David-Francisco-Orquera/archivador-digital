"""Carpetas del programa (funciona igual desde Python o empaquetado con PyInstaller)."""
from __future__ import annotations

import logging
import os
import shutil
import sys
from pathlib import Path


def carpeta_base() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def recurso(*partes: str) -> Path:
    """Archivos que van dentro del programa (plantilla, página web)."""
    raiz = Path(getattr(sys, "_MEIPASS", carpeta_base()))
    return raiz.joinpath(*partes)


def _documentos() -> Path:
    """La carpeta Documentos del usuario (la de verdad, aunque esté en OneDrive)."""
    if os.name == "nt":
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0 and buf.value:
                return Path(buf.value)
        except Exception:  # noqa: BLE001
            pass
        return Path.home() / "Documents"
    return Path.home()


def carpeta_usuario() -> Path:
    """Donde vive el trabajo (DTC cargados, revisiones, convenios). Está FUERA de la carpeta del programa
    para que al bajar una versión nueva no se pierda nada: Documentos\\Generador de convenios."""
    d = Path(os.environ.get("GENERADOR_CONVENIOS_DATOS") or (_documentos() / "Generador de convenios"))
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_datos() -> Path:
    d = carpeta_usuario() / "datos"
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_salida() -> Path:
    d = carpeta_usuario() / "Convenios generados"
    d.mkdir(parents=True, exist_ok=True)
    return d


def carpeta_local() -> Path:
    """Cosas de la computadora que no hace falta conservar (perfil del navegador)."""
    base = os.environ.get("LOCALAPPDATA")
    d = Path(base) / "GeneradorConvenios" if base else carpeta_datos()
    d.mkdir(parents=True, exist_ok=True)
    return d


NO_COPIAR = {"perfil_navegador", "vista", ".cache.bin"}


def _copiar_lo_que_falta(origen: Path, destino: Path) -> int:
    n = 0
    for f in origen.rglob("*"):
        rel = f.relative_to(origen)
        if not f.is_file() or rel.parts[0] in NO_COPIAR:
            continue
        nuevo = destino / rel
        if nuevo.exists():
            continue
        nuevo.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(f, nuevo)
        n += 1
    return n


def _unir_registro(viejo: Path, nuevo: Path) -> None:
    if not viejo.exists():
        return
    lineas_v = viejo.read_text(encoding="utf-8-sig").splitlines()
    if not nuevo.exists():
        shutil.copy2(viejo, nuevo)
        return
    lineas_n = nuevo.read_text(encoding="utf-8-sig").splitlines()
    faltan = [x for x in lineas_v[1:] if x not in lineas_n]
    if faltan:  # las de antes primero, después las nuevas
        nuevo.write_text("\n".join(lineas_n[:1] + faltan + lineas_n[1:]) + "\n", encoding="utf-8-sig")


def versiones_anteriores() -> list[Path]:
    """Carpetas de programas viejos (la de este programa y las que están al lado) con trabajo guardado."""
    base = carpeta_base()
    vistos, r = set(), []
    for raiz in (base, base.parent, base.parent.parent):
        for patron in ("datos", "*/datos", "*/*/datos"):
            try:
                for d in raiz.glob(patron):
                    if (d / "borradores").is_dir() or (d / "registro_revisiones.csv").exists():
                        k = str(d.resolve()).lower()
                        if k not in vistos and d.resolve() != carpeta_datos().resolve():
                            vistos.add(k)
                            r.append(d)
            except OSError:
                continue
    return r


def traer_trabajo_anterior() -> list[str]:
    """Copia lo hecho con versiones anteriores del programa (que guardaban todo en su propia carpeta)
    a Documentos\\Generador de convenios. Solo agrega lo que falta: nunca pisa ni borra nada.
    Cada carpeta vieja se copia una sola vez."""
    hecho = carpeta_datos() / "copiado_de_versiones_anteriores.txt"
    ya = set(hecho.read_text(encoding="utf-8").splitlines()) if hecho.exists() else set()
    traidos = []
    for d in versiones_anteriores():
        k = str(d.resolve())
        if k in ya:
            continue
        try:
            reg = d / "registro_revisiones.csv"
            _unir_registro(reg, carpeta_datos() / "registro_revisiones.csv")
            n = _copiar_lo_que_falta(d, carpeta_datos())
            conv = d.parent / "convenios_generados"
            if conv.is_dir():
                n += _copiar_lo_que_falta(conv, carpeta_salida())
            traidos.append(f"{k} ({n} archivos)")
            with hecho.open("a", encoding="utf-8") as f:
                f.write(k + "\n")
        except OSError:
            logging.getLogger("convenios").exception("no se pudo copiar %s", d)
    return traidos


def localizar_tesseract() -> str | None:
    candidatos = [carpeta_base() / "tesseract_portable" / "tesseract.exe",
                  carpeta_base().parent / "tesseract_portable" / "tesseract.exe",
                  Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Tesseract-OCR" / "tesseract.exe"]
    for c in candidatos:
        if c.exists():
            return str(c)
    return shutil.which("tesseract")


def configurar_tesseract() -> str | None:
    ruta = localizar_tesseract()
    if ruta:
        import pytesseract
        pytesseract.pytesseract.tesseract_cmd = ruta
        tessdata = Path(ruta).parent / "tessdata"
        if tessdata.exists():
            os.environ["TESSDATA_PREFIX"] = str(tessdata)
    return ruta


def configurar_log() -> logging.Logger:
    d = carpeta_base() / "logs"
    d.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=str(d / "generador.log"), level=logging.INFO, encoding="utf-8",
                        format="%(asctime)s %(levelname)s %(message)s")
    return logging.getLogger("convenios")

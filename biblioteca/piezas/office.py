"""Word y Excel instalados en la PC, por COM, SIN mostrarlos y SIN dejarlos abiertos.

Origen: generador_convenios/conv/word.py y base_convenios/bc/lectura.py (doc_a_docx).
Mejora: anota el WINWORD.EXE/EXCEL.EXE que abrimos y, si el programa se cierra a mitad de camino,
piezas.cierre lo termina (solo el nuestro: nunca toca el Word que el usuario tenga abierto).

Uso:
    from piezas import office
    with office.abrir_word() as word:                 # lanza office.SinOffice si no hay Word
        doc = word.Documents.Open(ruta, False, True)  # (ruta, ConfirmConversions, ReadOnly)
        ...
    office.word_a_pdf("convenio.docx", "convenio.pdf")
    office.doc_a_docx("viejo.doc")                     # Word, si no LibreOffice; None si ninguno
    office.xls_a_xlsx("viejo.xls")                     # Excel, si no LibreOffice; None si ninguno
    office.paginas_de_word("convenio.docx")            # cuántas hojas cuenta Word
    office.recalcular_excel("libro.xlsx")             # Excel (o LibreOffice) recalcula y guarda los totales
"""
from __future__ import annotations

import contextlib
import logging
import os
import shutil
import tempfile
from pathlib import Path

from . import cierre
from .sin_consola import ejecutar

log = logging.getLogger("office")


class SinOffice(RuntimeError):
    pass


def _pids(imagen: str) -> set[int]:
    if os.name != "nt":
        return set()
    try:
        r = ejecutar(["tasklist", "/FI", f"IMAGENAME eq {imagen}", "/FO", "CSV", "/NH"], timeout=20)
        pids = set()
        for ln in r.stdout.decode("mbcs", errors="replace").splitlines():
            partes = [x.strip('"') for x in ln.split('","')]
            if len(partes) > 1 and partes[1].isdigit():
                pids.add(int(partes[1]))
        return pids
    except Exception:  # noqa: BLE001
        return set()


@contextlib.contextmanager
def _abrir(progid: str, imagen: str):
    if os.name != "nt":
        raise SinOffice(f"{progid} solo existe en Windows.")
    try:
        import comtypes
        import comtypes.client
    except ImportError as e:
        raise SinOffice("Falta comtypes") from e
    antes = _pids(imagen)
    comtypes.CoInitialize()  # cada hilo que use COM lo necesita
    app = None
    nuestros: set[int] = set()

    def matar():
        for pid in nuestros:
            cierre.terminar_arbol(pid)

    try:
        try:
            app = comtypes.client.CreateObject(progid, dynamic=True)
        except Exception as e:  # noqa: BLE001
            raise SinOffice(f"No se pudo abrir {progid}: {e}") from e
        nuestros = _pids(imagen) - antes
        cierre.al_cerrar(matar)  # si cierran el programa mientras trabaja
        app.Visible = False
        app.DisplayAlerts = 0 if imagen == "WINWORD.EXE" else False
        yield app
    finally:
        if app is not None:
            try:
                if imagen == "WINWORD.EXE":
                    for d in list(app.Documents):
                        d.Close(0)
                    app.Quit(0)
                else:
                    for w in list(app.Workbooks):
                        w.Close(False)
                    app.Quit()
            except Exception:  # noqa: BLE001
                log.exception("cerrar %s", progid)
            app = None
        cierre.quitar_accion(matar)
        try:
            comtypes.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass
        for pid in nuestros:  # si Quit no alcanzó, que no quede colgado
            if pid in _pids(imagen):
                cierre.terminar_arbol(pid)


def abrir_word():
    return _abrir("Word.Application", "WINWORD.EXE")


def abrir_excel():
    return _abrir("Excel.Application", "EXCEL.EXE")


def hay_word() -> bool:
    if os.name != "nt":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"))
        return True
    except OSError:
        return False


def libreoffice() -> str | None:
    lo = shutil.which("soffice") or shutil.which("libreoffice")
    if not lo and os.name == "nt":
        for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if Path(c).exists():
                return c
    return lo


def _con_libreoffice(ruta: Path, formato: str, carpeta: Path) -> Path | None:
    lo = libreoffice()
    if not lo:
        return None
    try:
        ejecutar([lo, "--headless", "--convert-to", formato, "--outdir", str(carpeta), str(ruta)], timeout=180)
    except Exception:  # noqa: BLE001
        log.exception("LibreOffice")
    salida = carpeta / (ruta.stem + "." + formato.split(":")[0])
    return salida if salida.exists() else None


def word_a_pdf(origen: str | Path, destino: str | Path) -> Path:
    """Word -> PDF con Word (17 = wdFormatPDF); si no hay Word, con LibreOffice."""
    origen, destino = Path(origen).resolve(), Path(destino).resolve()
    if hay_word():
        try:
            with abrir_word() as word:
                d = word.Documents.Open(str(origen), False, True)
                d.SaveAs2(str(destino), 17)
                d.Close(0)
            if destino.exists():
                return destino
        except SinOffice:
            pass
    tmp = Path(tempfile.mkdtemp(prefix="pdf_"))
    hecho = _con_libreoffice(origen, "pdf", tmp)
    if not hecho:
        raise SinOffice("No hay Word ni LibreOffice para sacar el PDF.")
    shutil.move(str(hecho), destino)
    shutil.rmtree(tmp, ignore_errors=True)
    return destino


def doc_a_docx(ruta: str | Path) -> Path | None:
    """Word antiguo .doc -> .docx en una carpeta temporal (16 = wdFormatDocumentDefault)."""
    ruta = Path(ruta).resolve()
    destino = Path(tempfile.mkdtemp(prefix="doc_")) / (ruta.stem + ".docx")
    if hay_word():
        try:
            with abrir_word() as word:
                d = word.Documents.Open(str(ruta), False, True)
                d.SaveAs2(str(destino), 16)
                d.Close(0)
        except SinOffice:
            pass
    if destino.exists():
        return destino
    return _con_libreoffice(ruta, "docx", destino.parent)


def xls_a_xlsx(ruta: str | Path) -> Path | None:
    """Excel antiguo .xls (o una página web guardada como .xls) -> .xlsx en una carpeta temporal
    (51 = xlOpenXMLWorkbook). Con Excel; si no hay, con LibreOffice; None si ninguno pudo."""
    ruta = Path(ruta).resolve()
    destino = Path(tempfile.mkdtemp(prefix="xls_")) / (ruta.stem + ".xlsx")
    try:
        with abrir_excel() as excel:
            libro = excel.Workbooks.Open(str(ruta), 0, True)    # (ruta, UpdateLinks, ReadOnly)
            try:
                libro.SaveAs(str(destino), 51)
            finally:
                libro.Close(False)
    except SinOffice:
        pass
    except Exception:  # noqa: BLE001
        log.exception("xls a xlsx con Excel")
    if destino.exists():
        return destino
    return _con_libreoffice(ruta, "xlsx", destino.parent)


def paginas_de_word(ruta: str | Path) -> int | None:
    """Cuántas hojas tiene el documento según Word (2 = wdStatisticPages). None si no hay Word."""
    if not hay_word():
        return None
    try:
        with abrir_word() as word:
            d = word.Documents.Open(str(Path(ruta).resolve()), False, True)
            n = int(d.ComputeStatistics(2))
            d.Close(0)
            return n
    except SinOffice:
        return None


def recalcular_excel(ruta: str | Path) -> bool:
    """Abre el .xlsx con Excel (sin mostrarlo), recalcula TODAS las fórmulas y lo guarda: así quedan escritos los
    resultados que leen otros programas (openpyxl los guarda vacíos al editar). Sin Excel prueba con LibreOffice.
    Devuelve False si no hay ninguno: el archivo queda igual y Excel lo recalcula al abrirlo."""
    ruta = Path(ruta).resolve()
    try:
        with abrir_excel() as excel:
            libro = excel.Workbooks.Open(str(ruta), 0, False)   # (ruta, UpdateLinks, ReadOnly)
            try:
                excel.CalculateFull()
                libro.Save()
            finally:
                libro.Close(False)
        return True
    except SinOffice:
        pass
    except Exception:  # noqa: BLE001
        log.exception("recalcular con Excel")
    carpeta = Path(tempfile.mkdtemp(prefix="recalc_"))
    try:
        salida = _con_libreoffice(ruta, "xlsx:Calc MS Excel 2007 XML", carpeta)
        if salida and salida.exists() and salida.stat().st_size > 0:
            shutil.copyfile(salida, ruta)
            return True
        return False
    finally:
        shutil.rmtree(carpeta, ignore_errors=True)

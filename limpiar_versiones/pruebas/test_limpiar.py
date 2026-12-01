"""Pruebas con copias FICTICIAS. Correr: python -m pytest limpiar_versiones/pruebas -q"""
import datetime as dt
import io
import os
import sys
import zipfile
import zlib
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

import pytest  # noqa: E402

NUEVO, VIEJO, MEDIO = b"exe nuevo", b"exe viejo de antes", b"exe del medio"
CAT = {"generado": "2026-12-01T10:00", "programas": {
    "archivador": {"version": "", "fecha": "2026-12-01", "exe_fecha": "2026-12-01T13:55", "exe_tam": len(NUEVO),
                   "exe_crc": zlib.crc32(NUEVO), "archivos": ["Archivador.exe", "LEEME.txt", "config/config.json"],
                   "conocidas": [{"version": "", "fecha": "2026-11-20", "exe_tam": len(MEDIO),
                                  "exe_crc": zlib.crc32(MEDIO)}]},
    "generador-convenios": {"version": "2.0", "fecha": "2026-11-19", "exe_fecha": "2026-11-19T14:43",
                            "exe_tam": len(NUEVO), "exe_crc": zlib.crc32(NUEVO), "archivos": [], "conocidas": []},
}}


@pytest.fixture(autouse=True)
def _datos(tmp_path, monkeypatch):
    monkeypatch.setenv("LIMPIAR_VERSIONES_VIEJAS_DATOS", str(tmp_path / "Documentos"))


def _carpeta(base: Path, exe: str, contenido: bytes, fecha=None, extra=None) -> Path:
    base.mkdir(parents=True, exist_ok=True)
    (base / "_internal").mkdir(exist_ok=True)
    (base / "_internal" / "algo.dll").write_bytes(b"x" * 100)
    (base / exe).write_bytes(contenido)
    for rel, txt in (extra or {}).items():
        (base / rel).parent.mkdir(parents=True, exist_ok=True)
        (base / rel).write_text(txt, encoding="utf-8")
    if fecha:
        ts = dt.datetime.fromisoformat(fecha).timestamp()
        os.utime(base / exe, (ts, ts))
    return base


def _zip(ruta: Path, miembros: dict):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(ruta, "w") as z:
        for n, d in miembros.items():
            z.writestr(n, d)


def _por_ruta(copias, fragmento):
    return next(c for c in copias if c.ruta.replace("\\", "/").endswith(fragmento))


def test_version_en_texto():
    from app.programas import version_en_texto
    assert version_en_texto("BuscadorIndice_v1.2.zip") == "1.2"
    assert version_en_texto("programa_v0.10.zip") == "0.10"
    assert version_en_texto("BUSCADOR DE DOCUMENTOS DEL INDICE  v1.3") == "1.3"
    assert version_en_texto("Archivador.zip") == ""


def test_buscar_clasificar_y_proponer(tmp_path):
    from app import nucleo
    esc = tmp_path / "Escritorio"
    _carpeta(esc / "Archivador", "Archivador.exe", NUEVO, extra={"config/config.json": "{}"})
    _carpeta(esc / "viejos" / "Archivador (2)" / "Archivador", "Archivador.exe", MEDIO,
             extra={"datos/correcciones.sqlite": "mis correcciones", "config/reglas/tipos_aprendidos.json": "{}"})
    _carpeta(esc / "dist_usb" / "Archivador", "Archivador.exe", b"armado en su pc", fecha="2026-11-10T09:00")
    _zip(esc / "Archivador.zip", {"Archivador/Archivador.exe": NUEVO})
    _carpeta(esc / "GeneradorConvenios", "GeneradorConvenios.exe", VIEJO, fecha="2026-11-01T09:00")
    _zip(esc / "Descargas" / "BuscadorIndice_v1.1.zip", {"BuscadorIndice/Abrir Buscador.bat": "x",
                                                        "BuscadorIndice/LEEME.txt": "BUSCADOR v1.1"})
    _zip(esc / "QuitarRepetidos_v1.2.zip", {"QuitarRepetidos/Abrir Quitar Repetidos.bat": "x"})
    _zip(esc / "Archivador de fotos.zip", {"fotos/a.jpg": "x"})  # se llama parecido pero no es
    (esc / "Quipux" / "programa").mkdir(parents=True)
    (esc / "Quipux" / "INICIAR_ARCHIVO.bat").write_text("x")
    _zip(esc / "programa_v0.8.zip", {"programa/archivador.pyc": "x"})
    _zip(esc / "programa_v0.10.zip", {"programa/archivador.pyc": "x"})
    _carpeta(esc / "_VERSIONES_VIEJAS_cuarentena" / "x" / "Archivador", "Archivador.exe", MEDIO)  # no se mira

    copias = nucleo.clasificar(nucleo.buscar(None, [str(esc)]), CAT)
    for c in copias:
        c.datos_suyos = nucleo.datos_suyos(c, CAT)
    assert len(copias) == 10
    assert _por_ruta(copias, "Escritorio/Archivador").estado == nucleo.ULTIMA
    medio = _por_ruta(copias, "Archivador (2)/Archivador")
    assert medio.estado == nucleo.VIEJA and medio.marcar and "20 nov 2026" in medio.porque
    assert sorted(Path(d).name for d in medio.datos_suyos) == ["correcciones.sqlite", "tipos_aprendidos.json"]
    assert _por_ruta(copias, "dist_usb/Archivador").estado == nucleo.VIEJA  # por fecha
    z = _por_ruta(copias, "Archivador.zip")
    assert z.estado == nucleo.SOBRA and z.marcar
    gen = _por_ruta(copias, "GeneradorConvenios")
    assert gen.estado == nucleo.VIEJA and not gen.marcar  # es la única: se deja para actualizarla
    assert _por_ruta(copias, "BuscadorIndice_v1.1.zip").marcar and _por_ruta(copias, "BuscadorIndice_v1.1.zip").version == "1.1"
    assert _por_ruta(copias, "QuitarRepetidos_v1.2.zip").estado == nucleo.VIEJA
    assert _por_ruta(copias, "programa_v0.8.zip").estado == nucleo.VIEJA
    assert _por_ruta(copias, "programa_v0.10.zip").estado == nucleo.NO_SE
    assert not _por_ruta(copias, "Escritorio/Quipux").marcar
    assert nucleo.guardar_excel(copias, tmp_path / "r.xlsx").exists()


def test_misma_version_distinta_huella_es_no_se(tmp_path):
    from app import nucleo
    _carpeta(tmp_path / "GeneradorConvenios", "GeneradorConvenios.exe", b"otra huella", extra={"version.txt": "2.0"})
    c = nucleo.clasificar(nucleo.buscar(None, [str(tmp_path)]), CAT)[0]
    assert c.estado == nucleo.NO_SE and not c.marcar


def test_version_txt_menor_es_vieja(tmp_path):
    from app import nucleo
    _carpeta(tmp_path / "GeneradorConvenios", "GeneradorConvenios.exe", b"otra", extra={"version.txt": "1.9"})
    _carpeta(tmp_path / "nuevo" / "GeneradorConvenios", "GeneradorConvenios.exe", NUEVO)
    copias = nucleo.clasificar(nucleo.buscar(None, [str(tmp_path)]), CAT)
    vieja = _por_ruta(copias, f"{tmp_path.name}/GeneradorConvenios")
    assert vieja.estado == nucleo.VIEJA and vieja.marcar


def test_cuarentena_rescate_devolver_y_borrar(tmp_path):
    from app import nucleo
    from piezas import rutas
    esc = tmp_path / "Escritorio"
    _carpeta(esc / "Archivador", "Archivador.exe", NUEVO)
    _carpeta(esc / "copia vieja" / "Archivador", "Archivador.exe", MEDIO,
             extra={"datos/correcciones.sqlite": "mis correcciones"})
    copias = nucleo.clasificar(nucleo.buscar(None, [str(esc)]), CAT)
    for c in copias:
        c.datos_suyos = nucleo.datos_suyos(c, CAT)
    vieja = [c for c in copias if c.marcar]
    assert len(vieja) == 1
    r = nucleo.mover_a_cuarentena(None, vieja, sesion="2026-12-01_10-00-00")
    assert len(r["movidas"]) == 1 and not r["fallidas"]
    assert not (esc / "copia vieja").exists()  # se movió la carpeta que la envolvía
    assert (esc / "Archivador" / "Archivador.exe").exists()  # la última no se toca
    rescatado = list((rutas.carpeta_trabajo() / "Datos rescatados").rglob("correcciones.sqlite"))
    assert rescatado and rescatado[0].read_text(encoding="utf-8") == "mis correcciones"
    ses = nucleo.sesiones_en([str(esc)])
    assert len(ses) == 1 and ses[0]["cantidad"] == 1
    n, fallidas = nucleo.devolver_sesion(ses[0]["ruta"])
    assert n == 1 and not fallidas
    assert (esc / "copia vieja" / "Archivador" / "datos" / "correcciones.sqlite").exists()
    assert not (esc / nucleo.CUARENTENA).exists()
    # otra vez a cuarentena y ahora borrar para siempre
    copias = nucleo.clasificar(nucleo.buscar(None, [str(esc)]), CAT)
    r = nucleo.mover_a_cuarentena(None, [c for c in copias if c.marcar])
    nucleo.borrar_sesion(r["sesiones"][0])
    assert not (esc / nucleo.CUARENTENA).exists() and (esc / "Archivador").exists()
    with pytest.raises(ValueError):
        nucleo.borrar_sesion(str(esc / "Archivador"))


def test_no_mueve_este_mismo_programa(tmp_path):
    from app import nucleo
    d = _carpeta(tmp_path / "LimpiarVersiones", "LimpiarVersiones.exe", b"yo", fecha="2026-01-01T00:00")
    cat = {"programas": {"limpiar-versiones": {"version": "9.0", "fecha": "2026-12-01", "exe_fecha": "2026-12-01T00:00",
                                               "exe_tam": 1, "exe_crc": 1, "conocidas": []}}}
    copias = nucleo.clasificar(nucleo.buscar(None, [str(tmp_path)]), cat, carpeta_propia=str(d))
    copias[0].marcar = True
    r = nucleo.mover_a_cuarentena(None, copias)
    assert not r["movidas"] and d.exists()


def test_catalogo_incluido_y_zip_remoto(tmp_path, monkeypatch):
    from app import catalogo
    monkeypatch.setattr(catalogo.rutas, "recurso", lambda *p: tmp_path / "no_hay.json")
    cat, origen = catalogo.cargar(con_internet=False)
    assert origen == "ninguno" and cat["programas"] == {}
    # el armador del catálogo lee solo el índice del zip
    sys.path.insert(0, str(AQUI / "herramientas"))
    import armar_catalogo as ac
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("Archivador/Archivador.exe", NUEVO)
        z.writestr("Archivador/_internal/x.dll", "x")
        z.writestr("Archivador/LEEME.txt", "x")
    buf.seek(0)
    with zipfile.ZipFile(buf) as zf:
        d = ac.datos_del_zip(zf, "Archivador.exe")
    assert d["exe_crc"] == zlib.crc32(NUEVO) and d["archivos"] == ["Archivador.exe", "LEEME.txt"]


def test_diagnostico(monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from app import ventana
    assert ventana.diagnostico(True) == 0


def test_ventana_abre_y_muestra(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from app import nucleo, ventana
    _app = QApplication.instance() or QApplication([])  # noqa: F841
    _carpeta(tmp_path / "Archivador", "Archivador.exe", NUEVO)
    w = ventana.Ventana()
    copias = nucleo.clasificar(nucleo.buscar(None, [str(tmp_path)]), CAT)
    monkeypatch.setattr(w, "aviso", lambda *a, **k: None)
    w.mostrar((copias, CAT, "incluido"))
    assert w.tabla.rowCount() == 1 and w.tabla.item(0, 2).text() == nucleo.ULTIMA
    w.close()

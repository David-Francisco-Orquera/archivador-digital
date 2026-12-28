"""Pruebas con carpetas y código FICTICIOS. Correr: python -m pytest limpiar_codigos/pruebas -q"""
import os
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pytest

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
sys.path.insert(0, str(AQUI.parent / "biblioteca"))

from app import nucleo as nu  # noqa: E402
from app.huellas import Huellas, lineas_de, numero, sha_git  # noqa: E402

UNO = "".join(f"def funcion_inventada_{i}(a, b):\n    return a * {i} + b * 2\n" for i in range(30))
DOS = "".join(f"const valorInventado{i} = calcularAlgo({i}, 'texto de prueba');\n" for i in range(30))
FOTO = b"\x89PNG imagen ficticia" + bytes(200)
WINDOWS = os.name == "nt"


@pytest.fixture
def h(tmp_path):
    blobs = [UNO.encode(), DOS.encode()]
    hu = Huellas("2026-12-28", archivos=[numero(sha_git(b)) for b in [*blobs, FOTO]],
                 codigo=[numero(sha_git(b)) for b in blobs], lineas=lineas_de(UNO) | lineas_de(DOS),
                 commits=[numero("a" * 40)])
    hu.guardar(tmp_path / "h.bin")
    return Huellas.leer(tmp_path / "h.bin")


@pytest.fixture
def esc(tmp_path):
    d = tmp_path / "Escritorio"
    d.mkdir()
    return d


def poner(d: Path, rel: str, datos="x") -> Path:
    p = d / rel
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(datos if isinstance(datos, bytes) else datos.encode())
    return p


def buscar(h, esc, dudas=False, **k):
    return {Path(x.ruta).relative_to(esc).as_posix(): x for x in nu.buscar(None, h, [str(esc)], **k)["hallazgos"]
            if dudas or x.estado != nu.DUDA}


def repo(esc, nombre="mi-repo", url="https://github.com/David-Francisco-Orquera/algo.git", sha="a" * 40):
    d = esc / nombre
    poner(d, ".git/config", f'[remote "origin"]\n\turl = {url}\n' if url else "[core]\n")
    poner(d, ".git/HEAD", "ref: refs/heads/main\n")
    poner(d, ".git/refs/heads/main", sha + "\n")
    poner(d, "uno.py", UNO)
    return d


def test_archivos_sueltos(h, esc):
    poner(esc, "uno (1).py", UNO)
    poner(esc, "windows.py", UNO.replace("\n", "\r\n"))
    poner(esc, "cambiado.py", UNO + "\nprint('esto es nuevo y no esta en ninguna parte')\n")
    poner(esc, "ajeno.py", "".join(f"print('codigo de otra persona numero {i}')\n" for i in range(20)))
    poner(esc, "convenio.xlsx", b"PK excel ficticio")
    poner(esc, "informe.pdf", b"%PDF")
    poner(esc, "foto.png", FOTO)
    r = buscar(h, esc)
    assert set(r) == {"uno (1).py", "windows.py", "cambiado.py"}
    assert r["uno (1).py"].marcar and r["windows.py"].marcar
    assert r["cambiado.py"].estado == nu.REVISAR and not r["cambiado.py"].marcar


def test_codigo_que_no_se_reconoce(h, esc):
    poner(esc, "suelto.py", "print('no se de quien es')")
    poner(esc, "proyecto/a/x.js", "algo()")
    poner(esc, "proyecto/b.dart", "algo()")
    poner(esc, "Convenios/macro.bat", "echo")
    poner(esc, "Convenios/uno.pdf", b"%PDF")
    poner(esc, "pagina guardada.html", "<p>hola</p>")
    r = buscar(h, esc, dudas=True)
    assert set(r) == {"suelto.py", "proyecto", "Convenios/macro.bat"}
    assert all(x.estado == nu.DUDA and not x.marcar for x in r.values())


def test_repositorio(h, esc):
    repo(esc, "subido")
    repo(esc, "sin-subir", sha="b" * 40)
    poner(repo(esc, "con-cambios"), "nuevo.py", "print('trabajo que todavia no se ha subido')")
    d = repo(esc, "con-excel")
    poner(d, "salida/matriz.xlsx", b"excel ficticio")
    repo(esc, "local", url="")
    repo(esc, "de-otro", url="https://github.com/otra-persona/algo.git")
    poner(repo(esc, "apartado"), ".git/refs/stash", "c" * 40)
    poner(repo(esc, "con-cache"), "node_modules/x/index.js", "algo de otra gente")
    r = buscar(h, esc)
    assert set(r) == {"subido", "sin-subir", "con-cambios", "con-excel", "local", "apartado", "con-cache"}
    assert {n for n, x in r.items() if x.marcar} == {"subido", "con-cache"}
    assert "nuevo.py" in r["con-cambios"].porque
    assert r["con-excel"].documentos == [os.path.join("salida", "matriz.xlsx")]
    assert "stash" in r["apartado"].porque


def test_repositorio_subido_hoy(h, esc):
    """Un cambio que la lista de huellas no conoce, pero que git ya marcó como subido."""
    d = repo(esc, sha="d" * 40)
    poner(d, ".git/packed-refs", "# pack-refs\n" + "d" * 40 + " refs/remotes/origin/main\n")
    assert buscar(h, esc)["mi-repo"].marcar


def test_carpetas_mezcladas(h, esc):
    poner(esc, "algo-main/uno.py", UNO)
    poner(esc, "algo-main/js/dos.js", DOS)
    poner(esc, "algo-main/img/foto.png", FOTO)
    poner(esc, "algo-main/README.md", "")
    poner(esc, "Trabajo/dos.js", DOS)
    poner(esc, "Trabajo/convenio 1/informe.pdf", b"%PDF 1")
    poner(esc, "Trabajo/algo/uno.py", UNO)
    poner(esc, "Codigo/uno.py", UNO)
    poner(esc, "Codigo/nota.py", "print('idea nueva sin subir a ninguna parte')")
    r = buscar(h, esc)
    assert set(r) == {"algo-main", "Trabajo/dos.js", "Trabajo/algo", "Codigo"}
    assert r["algo-main"].marcar and r["algo-main"].carpeta
    assert not r["Codigo"].marcar and "nota.py" in r["Codigo"].porque


def test_zips(h, esc):
    def z(nombre, **archivos):
        with zipfile.ZipFile(esc / nombre, "w") as f:
            for n, d in archivos.items():
                f.writestr(n.replace("__", "/").replace("_p_", "."), d)
    z("algo-main.zip", **{"algo-main__uno_p_py": UNO, "algo-main__foto_p_png": FOTO})
    z("aaa.zip", **{"x__antes_p_png": FOTO, "x__uno_p_py": UNO})
    z("mezcla.zip", **{"uno_p_py": UNO, "matriz_p_xlsx": b"excel"})
    z("fotos.zip", **{"a_p_jpg": b"foto", "b_p_pdf": b"pdf"})
    z("raro.zip", **{"MatrizPP__MatrizPP_p_exe": b"MZ", "MatrizPP___internal__base_p_txt": b"x"})
    poner(esc, "davhid.rar", b"Rar!")
    poner(esc, "vacaciones.rar", b"Rar!")
    poner(esc, "davhid-roto.zip", b"no es un zip")
    r = buscar(h, esc)
    assert set(r) == {"algo-main.zip", "aaa.zip", "mezcla.zip", "raro.zip", "davhid.rar", "davhid-roto.zip"}
    assert {n for n, x in r.items() if x.marcar} == {"algo-main.zip", "aaa.zip"} and r["raro.zip"].estado == nu.PROGRAMA
    assert r["mezcla.zip"].documentos == ["matriz.xlsx"]


def test_programas(h, esc):
    poner(esc, "Archivador/Archivador.exe", b"MZ")
    poner(esc, "Archivador/_internal/base.dll", b"x")
    poner(esc, "Archivador/datos/memoria.json", "{}")
    poner(esc, "Archivador/salida/convenio.pdf", b"%PDF")
    poner(esc, "DAVHID_windows/DAVHID.exe", b"MZ")
    poner(esc, "Nuevo/Nuevo.exe", b"MZ")
    poner(esc, "Nuevo/actualizacion.json", '{"programa": "Nuevo", "repo": "David-Francisco-Orquera/descargas"}')
    poner(esc, "Varios/DAVHID.exe", b"MZ")
    poner(esc, "Varios/presupuesto.xlsx", b"excel")
    poner(esc, "chrome.exe", b"MZ")
    poner(esc, "Archivador.lnk", "C:\\x\\Archivador.exe".encode("utf-16-le"))
    r = buscar(h, esc)
    assert set(r) == {"Archivador", "DAVHID_windows", "Nuevo", "Varios/DAVHID.exe", "Archivador.lnk"}
    assert not any(x.marcar for x in r.values())
    assert sorted(Path(d).name for d in r["Archivador"].documentos) == ["convenio.pdf", "memoria.json"]


def test_no_se_borra_a_si_mismo(h, esc):
    poner(esc, "LimpiarCodigos/LimpiarCodigos.exe", b"MZ")
    poner(esc, "LimpiarCodigos/_internal/a.py", UNO)
    poner(esc, "cosas/uno.py", UNO)
    poner(esc, "cosas/LimpiarCodigos/LimpiarCodigos.exe", b"MZ")
    assert set(buscar(h, esc, propia=str(esc / "LimpiarCodigos"))) == {"cosas/uno.py", "cosas/LimpiarCodigos"}
    r = buscar(h, esc, propia=str(esc / "cosas" / "LimpiarCodigos"))
    assert set(r) == {"cosas/uno.py", "LimpiarCodigos"}


@pytest.mark.parametrize("definitivo", [True, False] if WINDOWS else [True])
def test_borrar(h, esc, tmp_path, definitivo):
    d = repo(esc, "con-excel")
    os.chmod(poner(d, ".git/objects/aa/bb", "objeto"), 0o444)     # git los deja de solo lectura
    poner(d, "salida/matriz.xlsx", b"excel ficticio")
    poner(esc, "uno.py", UNO)
    poner(esc, "informe.pdf", b"%PDF")
    lista = list(buscar(h, esc).values())
    r = nu.limpiar(None, lista, [str(esc)], tmp_path / "t", definitivo)
    assert len(r["borrados"]) == 2, Path(r["registro"]).read_text("utf-8-sig")
    assert os.listdir(esc) == ["informe.pdf"]
    guardado = list((tmp_path / "t" / "Tus documentos").rglob("matriz.xlsx"))
    assert len(guardado) == 1 and guardado[0].read_bytes() == b"excel ficticio"
    assert "con-excel" in Path(r["registro"]).read_text("utf-8-sig")


def test_lo_que_no_se_borra_se_traslada(h, esc, tmp_path, monkeypatch):
    poner(esc, "copia/uno.py", UNO)
    poner(esc, "dos.js", DOS)
    lista = list(buscar(h, esc).values())

    def no(*_):
        raise OSError("Windows no deja")
    monkeypatch.setattr(nu, "_borrar", no)
    r = nu.limpiar(None, lista, [str(esc)], tmp_path / "t")
    assert len(r["trasladados"]) == 2 and not r["quedan"] and os.listdir(esc) == []
    assert (Path(r["destino"]) / "copia" / "uno.py").read_text() == UNO
    assert (Path(r["destino"]) / "dos.js").exists()


def test_no_borra_lo_que_no_debe(h, esc, tmp_path):
    p = poner(esc, "uno.py", UNO)
    fuera = poner(tmp_path, "fuera/uno.py", UNO)
    x = buscar(h, esc)["uno.py"]
    p.write_text(UNO + "# cambio de ultimo minuto\n")
    y = nu.Hallazgo(str(fuera), str(esc), "", nu.SEGURO, "", True, firma=nu.firma(str(fuera)))
    z = nu.Hallazgo(str(esc), str(esc), "", nu.SEGURO, "", True, carpeta=True, firma=nu.firma(str(esc)))
    r = nu.limpiar(None, [x, y, z], [str(esc)], tmp_path / "t", True)
    assert len(r["quedan"]) == 3 and p.exists() and fuera.exists()


def test_no_sigue_enlaces(h, esc, tmp_path):
    fuera = poner(tmp_path, "otra/uno.py", UNO)
    if WINDOWS:
        subprocess.run(["cmd", "/c", "mklink", "/J", str(esc / "enlace"), str(fuera.parent)], check=True)
    else:
        os.symlink(fuera.parent, esc / "enlace")
    assert buscar(h, esc) == {}
    d = repo(esc)
    shutil.move(str(esc / "enlace"), str(d / "enlace")) if not WINDOWS else subprocess.run(
        ["cmd", "/c", "mklink", "/J", str(d / "enlace"), str(fuera.parent)], check=True)
    nu.limpiar(None, list(buscar(h, esc).values()), [str(esc)], tmp_path / "t", True)
    assert not d.exists() and fuera.exists()


@pytest.mark.skipif(not WINDOWS, reason="solo Windows")
def test_windows_abierto_y_ruta_larga(h, esc, tmp_path):
    """Un archivo abierto no se borra ni se pierde; una ruta de más de 260 letras sí se borra."""
    d = esc / "copia"
    poner(d, "uno.py", UNO)
    abierto = poner(d, "dos.js", DOS)
    hondo = nu.largo(str(esc / "largo" / ("a" * 120) / ("b" * 120)))
    os.makedirs(hondo)
    with open(os.path.join(hondo, "uno.py"), "wb") as f:
        f.write(UNO.encode())
    lista = list(buscar(h, esc).values())
    assert len(lista) == 2
    with open(abierto, "rb"):
        r = nu.limpiar(None, lista, [str(esc)], tmp_path / "t")
        assert [x.nombre for x, _ in r["quedan"]] == ["copia"] and abierto.exists()
    assert not (esc / "largo").exists(), Path(r["registro"]).read_text("utf-8-sig")
    assert not r["quedan"][0][1].startswith("no se pudieron")


@pytest.mark.skipif(not WINDOWS, reason="solo Windows")
def test_windows_programa_corriendo(h, esc, tmp_path):
    """Un .exe que corre: se avisa, no se toca. Si es una copia sin nombre conocido, se traslada."""
    d = esc / "Archivador"
    poner(d, "_internal/x.dll", b"x")
    shutil.copy2(os.path.join(os.environ["SystemRoot"], "System32", "PING.EXE"), d / "Archivador.exe")
    lista = list(buscar(h, esc).values())
    p = subprocess.Popen([str(d / "Archivador.exe"), "-n", "30", "127.0.0.1"], stdout=subprocess.DEVNULL)
    try:
        r = nu.limpiar(None, lista, [str(esc)], tmp_path / "t", True)
        assert "abierto" in r["quedan"][0][1] and (d / "_internal" / "x.dll").exists()
    finally:
        p.kill()
        p.wait()


def test_ventana_y_diagnostico(tmp_path, monkeypatch, h, esc):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.setenv("LIMPIAR_MIS_CODIGOS_DATOS", str(tmp_path / "trabajo"))
    pytest.importorskip("PySide6")
    from PySide6.QtWidgets import QApplication
    from app import ventana
    h.guardar(tmp_path / "h.bin")
    monkeypatch.setattr(ventana, "ruta_huellas", lambda: tmp_path / "h.bin")
    assert ventana.diagnostico(True) == 0
    _app = QApplication.instance() or QApplication([])
    poner(esc, "uno.py", UNO)
    poner(esc, "cambiado.py", UNO + "print('algo nuevo que no se ha subido')\n")
    w = ventana.Ventana()
    w._revisado(ventana._buscar(None, [str(esc)]))
    assert w.tabla.rowCount() == 2 and "Marcados: 1" in w.resumen.text()
    w.marcar(set(ventana.COLOR))
    assert "Marcados: 2" in w.resumen.text() and "Papelera" in w.texto_confirmar(w.lista)
    preguntas = []
    monkeypatch.setattr(w, "pregunta", lambda t, *_: preguntas.append(t) or len(preguntas) < 2)
    w.raices = [str(esc)]
    w.borrar()                                   # dice que no a la segunda pregunta: no se borra nada
    assert len(preguntas) == 2 and "cambiado.py" in preguntas[1] and len(os.listdir(esc)) == 2

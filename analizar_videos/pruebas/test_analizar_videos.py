"""Pruebas con un video FICTICIO hecho con ffmpeg (nunca datos reales).
Correr: python -m pytest analizar_videos/pruebas -q"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break


def test_tiempos():
    from app import nucleo
    assert nucleo.tiempos(25, 10) == [0.0, 10.0, 20.0]
    assert nucleo.tiempos(0.1, 10) == [0.0]
    assert nucleo.mmss(65) == "01:05"


def test_video_completo_sin_audio_pedido(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    from app import nucleo
    v = nucleo.video_prueba(tmp_path)
    dur, audio = nucleo.info_video(v)
    assert 24 < dur < 26 and audio
    r = nucleo.procesar_video(v, nucleo.Opciones(cada=3, transcribir=False))
    assert r["fotos"] == 9 and len(r["mosaicos"]) == 1
    texto = (r["carpeta"] / "PARA_CLAUDE.txt").read_text(encoding="utf-8")
    assert "00:00 a 00:24" in texto and "No se pidió transcribir" in texto
    assert nucleo.sacar_audio(v, tmp_path / "a.wav") == ""
    audio = nucleo.leer_wav(tmp_path / "a.wav")
    assert audio.dtype.name == "float32" and 24 * 16000 < len(audio) < 26 * 16000


def test_modelo_que_no_baja_avisa(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    from app import nucleo
    import faster_whisper.utils as fu
    monkeypatch.setattr(fu, "download_model", lambda *a, **k: (_ for _ in ()).throw(OSError("sin red")))
    try:
        nucleo.bajar_modelo(url="http://127.0.0.1:9/no-hay.zip")
        raise AssertionError("debía fallar")
    except RuntimeError as e:
        assert "GitHub" in str(e) and "Hugging Face" in str(e)


def test_diagnostico(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    monkeypatch.delenv("DIAG_VOZ", raising=False)
    from app import ventana
    assert ventana.diagnostico(True) == 0


# ------------------------------------------------------------------ versión 1.1
def _ff():
    from app import nucleo
    return nucleo.ffmpeg()


def _video_colores(carpeta, colores=(("red", 8), ("blue", 8), ("red", 8)), audio=False, nombre="colores.mp4"):
    """Video FICTICIO de colores lisos (A-B-A): escenas claras y cuadros repetidos."""
    from piezas import sin_consola
    v = carpeta / nombre
    entradas, partes = [], []
    for i, (c, d) in enumerate(colores):
        entradas += ["-f", "lavfi", "-i", f"color=c={c}:s=320x240:d={d}:r=10"]
        partes.append(f"[{i}:v]")
    cmd = [_ff(), "-hide_banner", "-loglevel", "error", "-y", *entradas]
    if audio:
        cmd += ["-f", "lavfi", "-i", f"sine=frequency=300:duration={sum(d for _, d in colores)}"]
    cmd += ["-filter_complex", "".join(partes) + f"concat=n={len(colores)}:v=1:a=0[v]", "-map", "[v]"]
    if audio:
        cmd += ["-map", f"{len(colores)}:a", "-c:a", "aac"]
    cmd += ["-c:v", "mpeg4", str(v)]
    sin_consola.ejecutar(cmd, timeout=120)
    return v


def test_escenas_y_repetidos(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    from app import nucleo
    v = _video_colores(tmp_path)
    crudos = nucleo.fotogramas_por_escena(str(v), 24, 3, tmp_path / "f")
    assert len(crudos) >= 8 and abs(crudos[0][0]) < 0.2
    assert any(7.8 <= t <= 8.2 for t, _ in crudos) and any(15.8 <= t <= 16.2 for t, _ in crudos)
    quedan, quitadas, vueltas = nucleo.quitar_repetidos(crudos)
    # rojo, azul y nada más: el rojo que vuelve (A-B-A) no se repite, pero queda anotado
    assert [round(t) for t, _ in quedan] == [0, 8] and quitadas == len(crudos) - 2
    assert vueltas and round(vueltas[0][0]) == 16 and round(vueltas[0][1]) == 0
    assert all(r.exists() for _, r in quedan) and len(list((tmp_path / "f").iterdir())) == 2


def test_procesar_video_por_escenas(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    from app import nucleo
    v = _video_colores(tmp_path)
    r = nucleo.procesar_video(v, nucleo.Opciones(cada=3, transcribir=False))
    assert r["fotos"] == 2 and r["repetidos"] > 0 and len(r["mosaicos"]) == 1
    texto = (r["carpeta"] / "PARA_CLAUDE.txt").read_text(encoding="utf-8")
    assert "cuando cambia la imagen" in texto and "vuelve a ser la misma de 00:00" in texto
    # sin escenas: como la 1.0, uno cada N segundos
    r2 = nucleo.procesar_video(v, nucleo.Opciones(cada=3, transcribir=False, escenas=False))
    assert r2["fotos"] == 8


def test_momentos_senalados():
    from app import nucleo
    con_palabras = [(10.0, 14.0, "Como pueden ver, la obra avanza.",
                     [(10.0, 10.3, " Como"), (10.3, 10.6, " pueden"), (10.6, 11.0, " ver,"),
                      (11.2, 11.5, " la"), (11.5, 11.9, " obra"), (11.9, 14.0, " avanza.")])]
    assert nucleo.momentos_senalados(con_palabras) == [(11.5, "como pueden ver")]
    sin_palabras = [(20.0, 30.0, "bueno ahora fíjense en el plazo y aquí está el valor")]
    m = nucleo.momentos_senalados(sin_palabras)
    assert [f for _, f in m] == ["fijense", "aqui esta"] and 20 < m[0][0] < m[1][0] <= 30.5
    assert nucleo.momentos_senalados([(0, 5, "la obra aquí no tiene nada que señalar", [])]) == []


def test_subtitulos_al_lado_y_dentro(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    from app import nucleo
    from piezas import sin_consola
    v = _video_colores(tmp_path, audio=True, nombre="charla.mp4")
    srt = ("1\n00:00:01,000 --> 00:00:04,500\n<i>Hola a todos,</i> como pueden ver\n\n"
           "2\n00:00:09,000 --> 00:00:12,000\nla tabla de pagos\n")
    (tmp_path / "charla.srt").write_text(srt, encoding="utf-8")
    (tmp_path / "charla2.srt").write_text("1\n00:00:01,000 --> 00:00:02,000\notro video\n", encoding="utf-8")
    segs, origen = nucleo.subtitulos_del_video(str(v), tmp_path, "es")
    assert segs == [(1.0, 4.5, "Hola a todos, como pueden ver"), (9.0, 12.0, "la tabla de pagos")]
    assert "charla.srt" in origen
    r = nucleo.procesar_video(v, nucleo.Opciones(cada=3))
    texto = (r["carpeta"] / "PARA_CLAUDE.txt").read_text(encoding="utf-8")
    assert "Texto: subtítulos del archivo charla.srt" in texto and "[00:09 - 00:12] la tabla de pagos" in texto
    assert r["senalados"] == 1 and "(señala)" in texto
    # pista de subtítulos DENTRO del video (y sin el .srt al lado)
    dentro = tmp_path / "otra" / "con pista.mp4"
    dentro.parent.mkdir()
    sin_consola.ejecutar([_ff(), "-hide_banner", "-loglevel", "error", "-y", "-i", str(v), "-i",
                          str(tmp_path / "charla.srt"), "-map", "0", "-map", "1", "-c:v", "copy", "-c:a", "copy",
                          "-c:s", "mov_text", "-metadata:s:s:0", "language=spa", str(dentro)], timeout=120)
    segs2, origen2 = nucleo.subtitulos_del_video(str(dentro), tmp_path, "es")
    assert [s[2] for s in segs2] == ["Hola a todos, como pueden ver", "la tabla de pagos"]
    assert "pista 1" in origen2


def test_audio_limpio(tmp_path):
    from app import nucleo
    v = _video_colores(tmp_path, audio=True, nombre="a.mp4")
    assert nucleo.sacar_audio(v, tmp_path / "a.wav") == ""
    assert nucleo.sacar_audio(v, tmp_path / "b.wav", limpiar=False) == ""
    assert len(nucleo.leer_wav(tmp_path / "a.wav")) == len(nucleo.leer_wav(tmp_path / "b.wav"))
    assert nucleo.URLS_MODELO[nucleo.MODELO_ALTO].endswith("faster-whisper-large-v3-turbo.zip")


def test_si_el_oido_alto_no_baja_usa_el_normal(tmp_path, monkeypatch):
    monkeypatch.setenv("ANALIZAR_VIDEOS_DATOS", str(tmp_path / "trabajo"))
    from app import nucleo
    v = _video_colores(tmp_path, audio=True, nombre="sin red.mp4")
    pedidos = []

    def bajar(avisar=None, modelo=nucleo.MODELO, url=None):
        pedidos.append(modelo)
        if modelo == nucleo.MODELO_ALTO:
            raise RuntimeError("sin red")
        return tmp_path

    monkeypatch.setattr(nucleo, "bajar_modelo", bajar)
    monkeypatch.setattr(nucleo, "transcribir", lambda *a, **k: ([(1.0, 3.0, "miren la obra", [])], "es"))
    r = nucleo.procesar_video(v, nucleo.Opciones(cada=3))
    assert pedidos == [nucleo.MODELO_ALTO, nucleo.MODELO] and "se usó el Normal" in r["aviso"]
    texto = (r["carpeta"] / "PARA_CLAUDE.txt").read_text(encoding="utf-8")
    assert "modelo de voz small" in texto and "miren la obra" in texto

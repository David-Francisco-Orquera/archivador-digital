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

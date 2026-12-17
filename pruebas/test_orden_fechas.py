"""La carpeta de entrega se numera por la fecha final: 01 el más reciente, el último el más
antiguo y los sin fecha al final (David 2026-12-17)."""
from datetime import date
from pathlib import Path

from salida.entrega import EntradaIndice, Pedido, Resultado, _renumerar


def _res(dest: Path, nombre: str, fecha=None, obs=""):
    f = dest / nombre
    f.write_bytes(nombre.encode())
    ent = EntradaIndice(numero="1", documento=nombre, fecha_texto="", fecha=fecha, seccion="", pedidos=[])
    return Resultado(ent, Pedido(nombre), "Copiado", None, f, obs)


def test_renumera_mas_reciente_primero(tmp_path):
    rs = [
        _res(tmp_path, "01 - 14 ago 2024 - Acta.pdf"),
        _res(tmp_path, "02 - sin fecha - Oficio.pdf"),            # la fecha se leyó tarde: nada
        _res(tmp_path, "03 - 05 ene 2026 - Informe.pdf"),         # el más nuevo
        _res(tmp_path, "04-1 - 02 mar 2023 - Contrato.pdf"),
        _res(tmp_path, "04-2 - 10 mar 2023 - Contrato anexo.pdf"),
        _res(tmp_path, "05 - 01 feb 2025 - Memo.pdf", obs="Igual que «03 - 05 ene 2026 - Informe.pdf»."),
    ]
    (tmp_path / "0000_indice.xlsx").write_text("x")
    _renumerar(tmp_path, rs, 2)
    nombres = sorted(p.name for p in tmp_path.iterdir())
    assert nombres == [
        "0000_indice.xlsx",
        "01 - 05 ene 2026 - Informe.pdf",
        "02 - 01 feb 2025 - Memo.pdf",
        "03 - 14 ago 2024 - Acta.pdf",
        "04-1 - 02 mar 2023 - Contrato.pdf",
        "04-2 - 10 mar 2023 - Contrato anexo.pdf",
        "05 - sin fecha - Oficio.pdf",
    ]
    assert rs[2].destino.name == "01 - 05 ene 2026 - Informe.pdf"
    assert all(r.destino.exists() for r in rs)
    assert "«01 - 05 ene 2026 - Informe.pdf»" in rs[5].observacion


def test_sin_fecha_en_nombre_usa_la_del_indice(tmp_path):
    rs = [
        _res(tmp_path, "01 - Acta vieja.pdf", fecha=date(2020, 1, 1)),
        _res(tmp_path, "02 - Acta nueva.pdf", fecha=date(2024, 1, 1)),
    ]
    _renumerar(tmp_path, rs, 2)
    assert rs[1].destino.name == "01 - Acta nueva.pdf"
    assert rs[0].destino.name == "02 - Acta vieja.pdf"

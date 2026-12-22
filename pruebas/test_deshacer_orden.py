"""Deshacer el orden no debe olvidar lo que no pudo deshacer (revisión 2026-12-22, error 8).
Antes: si una vuelta fallaba (había otro archivo en el lugar de origen), la fila se borraba igual
del registro y ya no se podía volver a intentar."""
from __future__ import annotations

import csv

from salida.carpeta_convenio import MOVER, REGISTRO_ORDEN, deshacerUltimoOrden


def _registro(carpeta, filas):
    with open(carpeta / REGISTRO_ORDEN, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["sesion", "accion", "origen", "destino"])
        w.writerows(filas)


def test_lo_que_falla_queda_para_reintentar(tmp_path):
    c = tmp_path / "convenio"
    (c / "01_HABILITANTES").mkdir(parents=True)
    a_dest, b_dest = c / "01_HABILITANTES" / "a.pdf", c / "01_HABILITANTES" / "b.pdf"
    a_dest.write_bytes(b"a")
    b_dest.write_bytes(b"b")
    a_orig, b_orig = c / "a.pdf", c / "b.pdf"
    b_orig.write_bytes(b"otro archivo puesto despues")   # bloquea la vuelta de b
    _registro(c, [["s1", MOVER, str(a_orig), str(a_dest)], ["s1", MOVER, str(b_orig), str(b_dest)]])
    n, fallas = deshacerUltimoOrden(c)
    assert n == 1 and len(fallas) == 1 and a_orig.exists()
    # b sigue en el registro: se puede volver a intentar
    with open(c / REGISTRO_ORDEN, newline="", encoding="utf-8-sig") as f:
        resto = list(csv.reader(f, delimiter=";"))[1:]
    assert [r[2] for r in resto] == [str(b_orig)]
    b_orig.unlink()   # el usuario quita el que estorbaba
    n, fallas = deshacerUltimoOrden(c)
    assert n == 1 and not fallas and b_orig.read_bytes() == b"b"
    assert not (c / REGISTRO_ORDEN).exists()

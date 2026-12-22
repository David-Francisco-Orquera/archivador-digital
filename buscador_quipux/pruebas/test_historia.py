"""Resumen e historia (1.2) con documentos FICTICIOS. Correr: python -m pytest buscador_quipux/pruebas -q"""
import datetime as dt
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import historia as H  # noqa: E402

HOY = dt.date(2099, 12, 22)


def _d(i, num, fecha, asunto, de, para, tiene, estado="Enviado", ref="", tipo="Memorando"):
    return {"id": str(i), "numero": num, "fecha": fecha, "asunto": asunto, "de": de, "para": para,
            "lo_tienen": tiene, "estado": estado, "referencia": ref, "tipo_doc": tipo}


DOCS = [
    _d(1, "X-DP-2098-0101-M", "2098-03-10", "Solicitud de adoquinado del barrio Ficticio", "Persona Uno",
       "Persona Dos", ["Persona Dos, AREA OBRAS"]),
    _d(2, "X-DO-2098-0222-M", "2098-04-02", "RE: Solicitud de adoquinado del barrio Ficticio", "Persona Dos",
       "Persona Uno", ["Persona Uno, AREA PARTICIPACION"], ref="X-DP-2098-0101-M"),
    _d(3, "X-DP-2099-0050-M", "2099-06-01", "Pago de planilla 2 obra adoquinado Ficticio", "Persona Uno",
       "Persona Tres", ["Persona Tres, AREA FINANCIERA"]),
    _d(4, "X-DF-2099-0090-M", "2099-06-20", "Respuesta al memorando X-DP-2099-0050-M pago de planilla", "Persona Tres",
       "Persona Uno", ["Persona Uno, AREA PARTICIPACION"], estado="Archivado"),
    _d(5, "X-SG-2099-0300-O", "2099-08-15", "Pedido de firma de acta de entrega recepción Ficticio", "Persona Cuatro",
       "Persona Uno, Persona Dos", ["Persona Dos, AREA OBRAS"], tipo="Oficio"),
]


def test_tramites_por_referencia_y_asunto():
    ts = H.tramites(DOCS, hoy=HOY)
    assert len(ts) == 3
    numeros = [{d["numero"] for d in t.docs} for t in ts]
    assert {"X-DP-2098-0101-M", "X-DO-2098-0222-M"} in numeros            # RE: + referencia
    assert {"X-DP-2099-0050-M", "X-DF-2099-0090-M"} in numeros            # número dentro del asunto
    primero = ts[0]                                                        # el que se movió último
    assert primero.docs[0]["numero"] == "X-SG-2099-0300-O"
    assert "pedido" in primero.situacion and primero.lo_tiene == ["Persona Dos"] and primero.area == "AREA OBRAS"
    pago = next(t for t in ts if len(t.docs) == 2 and "Pago" in t.titulo)
    assert not pago.abierto and "Archivado" in pago.situacion
    viejo = next(t for t in ts if "Solicitud" in t.titulo)
    assert "respuesta" in viejo.situacion and "días sin movimiento" in viejo.situacion
    assert viejo.historia[0].startswith("10/03/2098 · Persona Uno envió memorando X-DP-2098-0101-M a Persona Dos")


def test_resumen_dice_temas_responsables_donde_esta_y_pendientes():
    r = H.resumen(DOCS, buscado="Ficticio", hoy=HOY)
    texto = "\n".join(r["parrafos"])
    assert "Hay 5 documento(s) sobre «Ficticio», del 10/03/2098 al 15/08/2099, en 3 trámite(s)" in texto
    assert "adoquinado (" in texto and "ficticio" not in texto.split("De qué se habla:")[1].split("\n")[0]
    assert "quien más firma es Persona Uno (2 documento(s))" in texto
    assert "La historia en corto: empezó el 10/03/2098" in texto
    assert "Persona Dos (1)" in texto.split("Quién tiene ahora")[1]
    assert "Lo último que pasó: el 15/08/2099 Persona Cuatro envió oficio X-SG-2099-0300-O" in texto
    assert "2 abierto(s) y 1 cerrado(s)" in texto and len(r["pendientes"]) == 2
    html = H.como_html(r)
    assert "tramite:1" in html and "recorrido:1" in html and "<script" not in html
    assert "TRÁMITE 1:" in H.como_texto(r)


def test_recorrido_entra_en_la_historia():
    rec = {"5": [{"fecha": "2099-09-01", "accion": "Reasignado", "de": "Persona Dos", "para": "Persona Cinco",
                  "comentario": "Para su revisión"}]}
    t = H.tramites(DOCS, rec, hoy=HOY)[0]
    assert t.historia[-1] == ("01/09/2099 · X-SG-2099-0300-O: Reasignado de Persona Dos a Persona Cinco "
                              "(«Para su revisión»)")
    assert t.hasta == dt.date(2099, 9, 1) and "Reasignado" in t.ultimo_paso


def test_sin_documentos_y_asuntos_raros():
    assert H.resumen([])["parrafos"] == ["No hay documentos para resumir."]
    raros = [{"id": "1", "numero": "", "fecha": "", "asunto": "", "de": "", "para": "", "lo_tienen": []},
             {"id": "2", "numero": "Y-1", "fecha": "2099-01-01", "asunto": "<b>x</b> & y", "de": "A",
              "para": "B", "lo_tienen": ["B"]}]
    r = H.resumen(raros, hoy=HOY)
    assert len(r["tramites"]) == 2 and "&lt;b&gt;" in H.como_html(r)


def test_temas_frase_larga_sin_repetir():
    tm = dict(H.temas(DOCS, "Ficticio"))
    assert tm.get("adoquinado") == 3
    assert not any(k in tm for k in ("planilla obra", "obra adoquinado"))   # sale la frase larga, no sus pedazos


def test_mismo_modelo_de_asunto_con_otro_barrio_no_es_el_mismo_tramite():
    """1.3: «Convenio de cogestión barrio San José» y «... barrio Caranqui» se juntaban (60 % de palabras iguales)."""
    barrios = ["San José", "Caranqui", "Alpachaca", "La Victoria", "Yahuarcocha"]
    docs = [_d(i, f"X-{i:04d}-M", f"2099-0{1 + i % 5}-1{i % 9}", f"Convenio de cogestión barrio {b}", "Persona Uno",
               "Persona Dos", ["Persona Dos, AREA"]) for i, b in enumerate(barrios)]
    docs.append(_d(99, "X-0099-M", "2099-07-01", "RE: Convenio de cogestión barrio Caranqui", "Persona Dos",
                   "Persona Uno", ["Persona Uno, AREA"]))
    ts = H.tramites(docs, hoy=HOY)
    assert len(ts) == 5
    caranqui = next(t for t in ts if "Caranqui" in t.titulo)
    assert {d["numero"] for d in caranqui.docs} == {"X-0001-M", "X-0099-M"}

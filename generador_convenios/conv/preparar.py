"""Junta DTC + tabla de frentistas + matriz + informe + configuración en un solo diccionario editable.

Ese diccionario es lo que la persona revisa en pantalla y lo que usa generador.generar().
"""
from __future__ import annotations

import base64
import re
from datetime import date
from pathlib import Path

from . import validar
from .frentistas import leer_frentistas
from .generador import objetivo_general_por_defecto
from .informe import leer_informe
from .lector_dtc import leer_dtc
from .letras import a_decimal, dolares_en_letras, formato_numero
from .matriz import candidatos
from .texto import clave, espacios, tipo_titulo


def _sin_privado(fr: dict) -> dict:
    """Copia JSON-segura de la tabla de frentistas (recortes en base64)."""
    filas = []
    for f in fr.get("filas", []):
        rec = f.get("recorte")
        filas.append({"tipo": f["tipo"], "celdas": list(f["celdas"]), "dudosas": list(f.get("dudosas", [])),
                      "recorte": base64.b64encode(rec).decode() if rec else None})
    return {k: v for k, v in fr.items() if not k.startswith("_") and k != "filas"} | {"filas": filas}


def numero_en_nombre(nombre: str) -> str:
    m = re.match(r"\s*(\d{1,3})\b", nombre)
    return m.group(1) if m and not m.group(1).startswith("0") else ""


def preparar(ruta_dtc: str | Path, matriz: list[dict] | None = None, ruta_informe: str | Path | None = None,
             cfg: dict | None = None) -> dict:
    validar_fn = validar
    dtc = leer_dtc(ruta_dtc)
    fr = leer_frentistas(dtc["frentistas_bloque"])
    validar_fn.limpiar_frentistas(fr)
    obs_fr, resumen = validar_fn.revisar_frentistas(fr)
    if dtc["frentistas_bloque"] and dtc["frentistas_bloque"]["origen"] == "tabla":
        fr["_tabla_dtc"] = dtc["frentistas_bloque"]["n_tabla"]
    informe = leer_informe(ruta_informe) if ruta_informe else None
    via = dtc["via"]
    hoy = date.today()
    d = {
        "archivo_dtc": dtc["archivo"],
        "archivo_informe": informe["archivo"] if informe else "",
        "numero": "", "anio": str(hoy.year), "fecha": "",
        "articulo_via": dtc["articulo_via"],
        "via": via,
        "via_titulo": tipo_titulo(via),
        "parroquia": dtc["parroquia_dtc"],
        "barrios": "",
        "representante": {"nombre": "", "tratamiento": "señor", "cedula": "", "telefono": "", "correo": "",
                          "calle": tipo_titulo(re.split(r"\s+DESDE\s+|\s+ENTRE\s+|,", via, flags=re.I)[0])},
        "antecedentes": list(dtc["antecedentes"]),
        "memorando_viabilidad": "",
        "objetivo_general": "",
        "contraparte": dtc["contraparte"],
        "objeto": dtc["objeto"],
        "gad": {k: dtc["gad"].get(k) for k in ("rubros", "titulo", "subtotal", "monto", "letras", "vinetas",
                                                "tabla_indice_dtc")},
        "beneficiarios": {k: dtc["beneficiarios"].get(k) for k in ("rubros", "titulo", "subtotal", "monto",
                                                                    "letras", "vinetas", "tabla_indice_dtc")},
        "totales": {"adoquines": dtc["totales"].get("adoquines", ""), "bordillos": dtc["totales"].get("bordillos", "")},
        "plazo": dtc["plazo"],
        "administrador": dtc["administrador"],
        "frentistas": _sin_privado(fr) | ({"_tabla_dtc": fr["_tabla_dtc"]} if "_tabla_dtc" in fr else {}),
        "fecha_dtc": dtc["fecha_dtc"],
        "candidatos_matriz": [],
        "observaciones": [],
    }
    for parte in ("gad", "beneficiarios"):
        d[parte]["rubros"] = d[parte]["rubros"] or []
        d[parte]["vinetas"] = d[parte]["vinetas"] or []
    # totales con separador de miles uniforme
    for k in ("adoquines", "bordillos"):
        v = validar_fn.num(d["totales"][k])
        if v is not None:
            d["totales"][k] = formato_numero(v, 0)
    # matriz: representante y parroquia
    if matriz:
        cands = candidatos(matriz, via, dtc["parroquia_dtc"], numero_en_nombre(dtc["archivo"]))
        d["candidatos_matriz"] = cands
        claro = cands and cands[0]["puntaje"] >= 0.55 and (
            len(cands) == 1 or cands[0]["puntaje"] - cands[1]["puntaje"] >= 0.1
            or clave(cands[0]["representante"]) == clave(cands[1]["representante"]))
        if claro:
            mejor = cands[0]
            d["representante"]["nombre"] = espacios(mejor["representante"]).upper()
            if not d["parroquia"] or clave(d["parroquia"]) in clave(mejor["parroquia"]):
                d["parroquia"] = espacios(mejor["parroquia"]).upper()
            d["_matriz_elegida"] = mejor
    if d["parroquia"] and clave(d["parroquia"]) in ("PRIORATO", "LA DOLOROSA DE PRIORATO"):
        d["parroquia"] = "LA DOLOROSA DEL PRIORATO"
    # objetivo general: el del informe (se cita), o uno armado con la vía
    if informe and informe["objetivo_general"]:
        d["objetivo_general"] = informe["objetivo_general"]
    else:
        d["objetivo_general"] = objetivo_general_por_defecto(d)
    d["observaciones"] = revisar_todo(d, dtc, obs_fr, resumen, informe)
    d["_avisos_lectura"] = dtc["avisos"] + fr.get("avisos", [])
    return d


def revisar_todo(d: dict, dtc: dict | None = None, obs_fr=None, resumen=None, informe=None) -> list[dict]:
    """Observaciones para la pantalla. Se vuelve a llamar cada vez que la persona cambia algo."""
    obs = []
    if d.get("_importado_de"):
        obs.append({"nivel": "amarillo", "campo": "numero",
                    "mensaje": f"Se trajo lo que ya estaba llenado en el Word «{d['_importado_de']}» (número, fecha, "
                               f"representante, antecedentes…). Revise que corresponda a este DTC."})
    dw = d.get("_diferencias_word") or {}
    for x in dw.get("lista", []):
        detalle = f" DTC: {x['dtc']} · Word: {x['word']}." if x.get("dtc", "—") != "—" or x.get("word", "—") != "—" else ""
        obs.append({"nivel": "amarillo", "campo": "word",
                    "mensaje": f"En el Word hecho «{dw.get('word', '')}» no cuadra: {x['que']}.{detalle} "
                               f"El convenio nuevo usa lo del DTC."})
    for aviso in (dtc or {}).get("avisos", []) + d.get("frentistas", {}).get("avisos", []):
        obs.append({"nivel": "rojo", "campo": "lectura", "mensaje": aviso})
    if obs_fr is None:
        fr = d["frentistas"]
        obs_fr, resumen = validar.revisar_frentistas(fr)
    obs += obs_fr
    obs += validar.revisar_cantidades({"totales": d["totales"], "beneficiarios": d["beneficiarios"]},
                                      resumen, d["frentistas"])
    obs += validar.revisar_presupuesto(d["gad"], "gad")
    obs += validar.revisar_presupuesto(d["beneficiarios"], "beneficiarios")
    faltan = [("numero", "Falta el número de convenio."), ("fecha", "Falta la fecha de suscripción."),
              ("memorando_viabilidad", "Falta el número de memorando del Informe Técnico de Viabilidad."),
              ("parroquia", "Falta la parroquia."), ("barrios", "Faltan los barrios.")]
    for campo, nombre in faltan:
        if not str(d.get(campo) or "").strip():
            obs.append({"nivel": "rojo" if campo != "barrios" else "amarillo", "campo": campo,
                        "mensaje": nombre})
    rep = d["representante"]
    for campo, nombre in (("nombre", "el nombre"), ("cedula", "la cédula"), ("telefono", "el teléfono"),
                          ("correo", "el correo")):
        if not rep.get(campo, "").strip():
            obs.append({"nivel": "rojo", "campo": f"representante.{campo}",
                        "mensaje": f"Falta {nombre} del representante."})
    if rep.get("cedula") and not validar.cedula_valida(rep["cedula"].strip()):
        obs.append({"nivel": "rojo", "campo": "representante.cedula",
                    "mensaje": f"La cédula del representante ({rep['cedula']}) no es válida."})
    if d.get("fecha") and d.get("fecha_dtc"):
        try:
            dd, mm, aa = (int(x) for x in d["fecha_dtc"].split("/"))
            if date.fromisoformat(d["fecha"]) < date(aa, mm, dd):
                obs.append({"nivel": "amarillo", "campo": "fecha",
                            "mensaje": f"La fecha de suscripción es anterior a la fecha del DTC ({d['fecha_dtc']})."})
        except ValueError:
            pass
    if d.get("fecha") and d.get("anio") and d["fecha"][:4] != str(d["anio"]):
        obs.append({"nivel": "amarillo", "campo": "anio", "mensaje": "El año del número de convenio no es el de la fecha de suscripción."})
    return obs


def resumen_montos(d: dict) -> dict:
    g = sum((a_decimal(r["p_total"]) for r in d["gad"]["rubros"]), a_decimal(0))
    b = sum((a_decimal(r["p_total"]) for r in d["beneficiarios"]["rubros"]), a_decimal(0))
    return {"gad": formato_numero(g), "gad_letras": dolares_en_letras(g),
            "beneficiarios": formato_numero(b), "beneficiarios_letras": dolares_en_letras(b),
            "total": formato_numero(g + b), "total_letras": dolares_en_letras(g + b)}

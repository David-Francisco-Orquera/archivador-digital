"""Revisiones automáticas. Nada se corrige solo: cada observación se muestra a la persona.

Cada observación: {"nivel": "rojo"|"amarillo", "campo": "...", "mensaje": "...", "sugerido": str|None}
"""
from __future__ import annotations

import math
import re
from decimal import Decimal

from .letras import a_decimal, dolares_en_letras, formato_numero, normalizar_letras, redondear
from .texto import clave

S_N = re.compile(r"^(S\s*[/I1l|]?\s*[NnM]|SIN|SiN|Si|S/)$")


def cedula_valida(c: str) -> bool:
    if not re.fullmatch(r"\d{10}", c or ""):
        return False
    prov, tercero = int(c[:2]), int(c[2])
    if not (1 <= prov <= 24 or prov == 30) or tercero > 5:
        return False
    s = 0
    for i, ch in enumerate(c[:9]):
        v = int(ch) * (2 if i % 2 == 0 else 1)
        s += v - 9 if v > 9 else v
    return (10 - s % 10) % 10 == int(c[9])


def ruc_valido(c: str) -> bool:
    return bool(re.fullmatch(r"\d{13}", c or "")) and c.endswith("001")


def num(texto):
    try:
        return a_decimal(texto) if texto not in (None, "") else None
    except Exception:  # noqa: BLE001
        return None


def normalizar_numero_ocr(texto: str) -> str:
    """'2.09' -> '2,09'; '1,049.00' -> '1.049,00'; deja igual lo que ya está con coma decimal."""
    t = (texto or "").strip()
    if re.fullmatch(r"\d{1,3}(,\d{3})+\.\d+", t):
        t = t.replace(",", "#").replace(".", ",").replace("#", ".")
    elif re.fullmatch(r"\d+\.\d{1,3}", t):
        t = t.replace(".", ",")
    return t


def limpiar_frentistas(fr: dict) -> None:
    """Arreglos de forma (no de contenido) tras el OCR: decimales con coma, S/N."""
    enc = fr.get("encabezados", [])
    for fila in fr.get("filas", []):
        if fila["tipo"] != "predio":
            continue
        for j, nombre in enumerate(enc):
            if j >= len(fila["celdas"]):
                continue
            v = fila["celdas"][j]
            if nombre in ("FRENTE", "AREA", "BORDILLOS", "ADOQUINES") and fr["origen"] == "ocr":
                fila["celdas"][j] = normalizar_numero_ocr(v)
            elif nombre in ("PLACA DOM.", "CALLE PRINCIPAL") and fr["origen"] == "ocr":
                partes = v.split(" ")
                if partes and S_N.match(partes[-1]):
                    partes[-1] = "S/N"
                fila["celdas"][j] = " ".join(partes)
    for k, v in list(fr.get("totales_imagen", {}).items()):
        fr["totales_imagen"][k] = normalizar_numero_ocr(v)


def _col(enc, nombre):
    return enc.index(nombre) if nombre in enc else None


def revisar_frentistas(fr: dict) -> tuple[list[dict], dict]:
    """Marca celdas dudosas (fila['dudosas']) y devuelve observaciones + resumen (sumas, ancho)."""
    obs: list[dict] = []
    enc = fr.get("encabezados", [])
    ic, ice, ifr, iar, ibo, iad = (_col(enc, n) for n in
                                   ("CLAVE CATASTRAL", "CEDULA", "FRENTE", "AREA", "BORDILLOS", "ADOQUINES"))
    predios = [f for f in fr.get("filas", []) if f["tipo"] == "predio"]
    anchos = []
    for f in predios:
        c = f["celdas"]
        fr_, ar = (num(c[ifr]) if ifr is not None else None), (num(c[iar]) if iar is not None else None)
        if fr_ and ar and fr_ > 0:
            anchos.append(float(ar / fr_))
    anchos.sort()
    ancho = round(anchos[len(anchos) // 2], 2) if anchos else None
    suma_bo = suma_ad = Decimal(0)
    for n, f in enumerate(predios, 1):
        c, dud = f["celdas"], set(f.get("dudosas", []))
        if ic is not None and not re.fullmatch(r"\d{23}", c[ic].replace(" ", "")):
            dud.add(ic)
        if ice is not None:
            v = c[ice].strip()
            if not (cedula_valida(v) or ruc_valido(v)):
                dud.add(ice)
        frv = num(c[ifr]) if ifr is not None else None
        arv = num(c[iar]) if iar is not None else None
        bov = num(c[ibo]) if ibo is not None else None
        adv = num(c[iad]) if iad is not None else None
        for j, v in ((ifr, frv), (iar, arv), (ibo, bov), (iad, adv)):
            if j is not None and v is None:
                dud.add(j)
        if frv is not None and arv is not None and ancho and abs(float(frv) * ancho - float(arv)) > 0.06 * max(1, ancho):
            dud.update({ifr, iar})
        if frv is not None and bov is not None and bov not in (math.ceil(frv - Decimal("0.0001")), redondear(frv, 0)):
            dud.update({ibo})
        if arv is not None and adv is not None:
            esperado = {math.ceil(arv * 24 - Decimal("0.0001")), int(redondear(arv * 24, 0))}
            if int(adv) not in esperado and abs(adv - arv * 24) > 2:
                dud.add(iad)
        suma_bo += bov or 0
        suma_ad += adv or 0
        f["dudosas"] = sorted(x for x in dud if x is not None)
    con_dudas = sum(1 for f in predios if f["dudosas"])
    if con_dudas:
        obs.append({"nivel": "amarillo", "campo": "frentistas",
                    "mensaje": f"{con_dudas} de {len(predios)} predios tienen datos para mirar (en amarillo en la tabla)."})
    n = fr.get("n_frentistas", "")
    if n and n.isdigit() and int(n) != len(predios):
        obs.append({"nivel": "rojo", "campo": "frentistas",
                    "mensaje": f"El DTC dice Nº FRENTISTAS = {n}, pero la tabla tiene {len(predios)} predios."})
    resumen = {"predios": len(predios), "suma_bordillos": suma_bo, "suma_adoquines": suma_ad, "ancho": ancho}
    return obs, resumen


def revisar_presupuesto(parte: dict, nombre: str) -> list[dict]:
    obs = []
    total = Decimal(0)
    for r in parte.get("rubros", []):
        c, pu, pt = num(r["cantidad"]), num(r["p_unitario"]), num(r["p_total"])
        if None in (c, pu, pt):
            obs.append({"nivel": "rojo", "campo": f"{nombre}.rubro.{r['item']}",
                        "mensaje": f"Rubro {r['item']}: falta cantidad, precio unitario o total."})
            continue
        calc = redondear(c * pu)
        if calc != pt:
            # diferencias pequeñas vienen de decimales ocultos en el Excel del DTC
            leve = abs(calc - pt) <= max(Decimal("0.05"), abs(pt) * Decimal("0.01"))
            obs.append({"nivel": "amarillo" if leve else "rojo", "campo": f"{nombre}.rubro.{r['item']}",
                        "mensaje": f"Rubro {r['item']}: {r['cantidad']} × {r['p_unitario']} = {formato_numero(calc)}, "
                                   f"pero el DTC dice {r['p_total']}." + (" Diferencia pequeña, seguramente por decimales ocultos en el DTC; se deja el valor del DTC." if leve else ""), "sugerido": formato_numero(calc)})
        total += pt
    sub = num(parte.get("subtotal"))
    if sub is not None and redondear(total) != sub:
        obs.append({"nivel": "rojo", "campo": f"{nombre}.subtotal",
                    "mensaje": f"Los rubros suman {formato_numero(total)}, pero el SUBTOTAL del DTC dice "
                               f"{parte.get('subtotal')}. El convenio usará la suma de los rubros."})
    monto = num(parte.get("monto"))
    if monto is not None and redondear(total) != monto:
        obs.append({"nivel": "rojo", "campo": f"{nombre}.monto",
                    "mensaje": f"El párrafo del DTC dice USD {parte.get('monto')}, pero los rubros suman "
                               f"{formato_numero(total)}. El convenio usará {formato_numero(total)}."})
    if parte.get("letras") and parte.get("rubros"):
        correcto = dolares_en_letras(total)
        if normalizar_letras(parte["letras"]) != normalizar_letras(correcto):
            obs.append({"nivel": "amarillo", "campo": f"{nombre}.letras",
                        "mensaje": f"En letras el DTC dice \"{parte['letras']}\". El convenio dirá "
                                   f"\"{correcto}\"."})
    return obs


def revisar_cantidades(dtc: dict, resumen_fr: dict, fr: dict) -> list[dict]:
    """Cruza totales: tabla de frentistas, fila de totales de la imagen, tabla TOTAL del DTC y presupuesto."""
    obs = []
    tot = dtc.get("totales", {})
    ben = {r["descripcion"].lower(): r for r in dtc.get("beneficiarios", {}).get("rubros", [])}
    adoq_presu = next((num(r["cantidad"]) for d, r in ben.items() if "adoqu" in d), None)
    bord_presu = next((num(r["cantidad"]) for d, r in ben.items() if "bordillo" in d), None)
    fuentes_ad = {"suma de la tabla de frentistas": resumen_fr["suma_adoquines"] if resumen_fr["predios"] else None,
                  "total al pie de la tabla de frentistas": num(fr.get("totales_imagen", {}).get("adoquines")),
                  "cuadro TOTAL ADOQUINES del DTC": num(tot.get("adoquines")),
                  "rubro de provisión de adoquín": adoq_presu}
    fuentes_bo = {"suma de la tabla de frentistas": resumen_fr["suma_bordillos"] if resumen_fr["predios"] else None,
                  "total al pie de la tabla de frentistas": num(fr.get("totales_imagen", {}).get("bordillos")),
                  "cuadro TOTAL BORDILLOS del DTC": num(tot.get("bordillos")),
                  "rubro de bordillo prefabricado": bord_presu}
    for nombre, fuentes in (("adoquines", fuentes_ad), ("bordillos", fuentes_bo)):
        vals = {k: v for k, v in fuentes.items() if v is not None}
        distintos = {redondear(v, 0) for v in vals.values()}
        if len(distintos) > 1:
            detalle = "; ".join(f"{k}: {formato_numero(v, 0)}" for k, v in vals.items())
            obs.append({"nivel": "rojo", "campo": f"cantidades.{nombre}",
                        "mensaje": f"Las cantidades de {nombre} no coinciden ({detalle})."})
    return obs


def revisar_letras_texto(texto: str) -> bool:
    return bool(re.search(r"\bY UNO MIL\b|\bVEINTIUNO MIL\b", clave(texto)))

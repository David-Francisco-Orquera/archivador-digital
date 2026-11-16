"""Importar Excel (o CSV) con datos ya digitados por otras personas.

Reconoce solo las columnas por su título (Cédula, Nombres, Apellidos, Celular, Correo, Barrio,
Dirección, Parroquia, Sexo, Etnia, Fecha, Tema...), aunque estén en otro orden o con otros
nombres parecidos. Cada renglón entra como una fila más de la base:
- si tiene cédula válida y nombre, entra como REVISADA (y se junta por cédula con lo que ya hay);
- si le falta algo o la cédula no pasa el verificador, queda PENDIENTE para revisarla en «2. Revisar».
El mismo Excel importado dos veces no se duplica.
"""
from __future__ import annotations

import csv
import re
from pathlib import Path

from .base import Base, id_fila, id_hoja
from .hojas import hash_archivo
from .textos import (arreglar_celular, problema_celular, cedula_valida, clave, nombre_bonito, parroquia_de_texto,
                     separar_barrio, solo_digitos)

# (campo, palabras del título) — se prueban en este orden; los más específicos primero
PATRONES = [
    ("celular_correo", ["CELULAR Y CORREO", "TELEFONO Y CORREO", "CONTACTO"]),
    ("barrio_direccion", ["BARRIO O COMUNIDAD Y DIRECCION", "BARRIO Y DIRECCION", "COMUNIDAD Y DIRECCION"]),
    ("nombres", ["NOMBRES Y APELLIDOS", "APELLIDOS Y NOMBRES", "NOMBRE COMPLETO", "NOMBRES COMPLETOS"]),
    ("apellidos", ["APELLIDOS", "APELLIDO"]),
    ("nombres", ["NOMBRES", "NOMBRE", "REPRESENTANTE", "PARTICIPANTE", "ASISTENTE", "BENEFICIARIO", "PRESIDENTE",
                 "RESPONSABLE", "SOCIO", "FRENTISTA", "PERSONA"]),
    ("cedula", ["CEDULA", "N CEDULA", "IDENTIFICACION", "C I", "CI", "DOCUMENTO", "DNI"]),
    ("celular", ["CELULAR", "TELEFONO", "TELF", "TLF", "MOVIL", "WHATSAPP", "CEL"]),
    ("correo", ["CORREO", "EMAIL", "E MAIL", "MAIL"]),
    ("parroquia", ["PARROQUIA"]),
    ("barrio", ["BARRIO", "COMUNIDAD", "SECTOR", "URBANIZACION"]),
    ("direccion", ["DIRECCION", "DOMICILIO", "CALLE", "UBICACION"]),
    ("sexo", ["SEXO", "GENERO"]),
    ("etnia", ["ETNIA", "AUTOIDENTIFICACION", "GRUPO ETNICO"]),
    ("prioritario", ["GRUPO PRIORITARIO", "GRUPOS DE ATENCION", "ATENCION PRIORITARIA", "DISCAPACIDAD"]),
    ("fecha", ["FECHA"]),
    ("tema", ["TEMA", "EVENTO", "ACTIVIDAD", "REUNION"]),
    ("observacion", ["OBSERVACION", "OBSERVACIONES", "NOTA", "NOTAS"]),
    ("archivo", ["ARCHIVO", "NOMBRE DE ARCHIVO", "PDF"]),
    ("pagina", ["PAGINA PDF", "PAGINA", "PAG"]),
    ("renglon", ["FILA", "RENGLON", "LINEA"]),
    ("revisar", ["REVISAR", "POR REVISAR", "VERIFICAR", "ESTADO"]),
]
NOMBRES_CAMPO = {"cedula": "Cédula", "nombres": "Nombres", "apellidos": "Apellidos", "celular": "Celular",
                 "correo": "Correo", "barrio": "Barrio", "direccion": "Dirección", "parroquia": "Parroquia",
                 "sexo": "Sexo", "etnia": "Grupo étnico", "prioritario": "Grupo prioritario", "fecha": "Fecha",
                 "tema": "Tema", "observacion": "Observación", "celular_correo": "Celular y correo",
                 "barrio_direccion": "Barrio y dirección", "revisar": "Revisar",
                 "archivo": "Archivo", "pagina": "Página", "renglon": "Renglón"}


def _campo_de_titulo(titulo: str, usados: set) -> str:
    k = f" {clave(titulo)} "
    if not k.strip():
        return ""
    for campo, palabras in PATRONES:
        if campo in usados:
            continue
        for p in palabras:
            if f" {p} " in k:
                return campo
    return ""


def detectar_columnas(filas: list[list]) -> tuple[int, dict[int, str]]:
    """Busca en los primeros renglones el de los títulos. Devuelve (índice del renglón, {columna: campo})."""
    mejor = (-1, {})
    for i, fila in enumerate(filas[:20]):
        usados, mapa = set(), {}
        for j, v in enumerate(fila):
            campo = _campo_de_titulo(str(v or ""), usados)
            if campo:
                mapa[j] = campo
                usados.add(campo)
        if len(mapa) > len(mejor[1]):
            mejor = (i, mapa)
    return mejor if len(mejor[1]) >= 2 else (-1, {})


def _texto(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _cedula(v) -> str:
    d = solo_digitos(_texto(v))
    if len(d) == 9 and cedula_valida("0" + d):  # Excel le quitó el 0 inicial (provincias 01-09)
        d = "0" + d
    return d


def _fecha(v) -> str:
    t = _texto(v)
    m = re.search(r"(\d{4})-(\d{1,2})-(\d{1,2})", t)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.search(r"(\d{1,2})\D(\d{1,2})\D(\d{4})", t)
    if m:
        return f"{int(m.group(3)):04d}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    return ""


def _sexo(v) -> str:
    k = clave(_texto(v))
    if k in ("H", "HOMBRE", "MASCULINO", "HOM", "VARON"):
        return "Hombre"
    if k in ("F", "MUJER", "FEMENINO", "MUJ"):
        return "Mujer"
    return _texto(v)


def _partir_texto_pegado(filas: list[list]) -> list[list]:
    """Si la hoja tiene todo en una sola columna con separadores (un CSV pegado en Excel),
    la parte en columnas. Lo que sobre al final se junta en la última columna (observación)."""
    llenas = [[c for c in f if c not in (None, "")] for f in filas]
    llenas = [f for f in llenas if f]
    if not llenas or any(len(f) > 1 for f in llenas[:20]):
        return filas
    textos = [str(f[0]) for f in llenas]
    sep = max(";\t|,", key=lambda c: textos[0].count(c))
    if textos[0].count(sep) < 2:
        return filas
    renglones = list(csv.reader(textos, delimiter=sep))
    n = len(renglones[0])
    return [r[:n - 1] + ["; ".join(x.strip() for x in r[n - 1:] if x.strip())] if len(r) > n else r
            for r in renglones]


def leer_tabla(ruta: Path) -> list[tuple[str, list[list]]]:
    """[(nombre de hoja, renglones)] de un .xlsx/.xlsm o .csv."""
    ruta = Path(ruta)
    if ruta.suffix.lower() == ".csv":
        crudo = ruta.read_bytes()
        for cod in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                texto = crudo.decode(cod)
                break
            except UnicodeDecodeError:
                continue
        dialecto = csv.Sniffer().sniff(texto[:5000], delimiters=",;\t") if texto.strip() else csv.excel
        return [(ruta.stem, [r for r in csv.reader(texto.splitlines(), dialecto)])]
    if ruta.suffix.lower() == ".xls":
        raise ValueError("Los Excel antiguos (.xls) no se pueden leer: ábralo y guárdelo como .xlsx.")
    from openpyxl import load_workbook
    wb = load_workbook(ruta, read_only=True, data_only=True)
    try:
        return [(ws.title, _partir_texto_pegado([list(r) for r in ws.iter_rows(values_only=True)]))
                for ws in wb.worksheets]
    finally:
        wb.close()


def importar_excel(base: Base, ruta: Path) -> dict:
    ruta = Path(ruta)
    h = hash_archivo(ruta)
    previo = base.documento(h)
    if previo:
        return {"estado": "repetido", "archivo": ruta.name, "por": previo["cargado_por"],
                "en": (previo["cargado_en"] or "")[:16].replace("T", " ")}
    tablas = leer_tabla(ruta)
    barrios = base.nombres_barrios()
    res = {"estado": "nuevo", "archivo": ruta.name, "revisadas": 0, "pendientes": 0, "hojas": [],
           "columnas": {}}
    base.guardar_documento(h, ruta.name, len(tablas))
    for n_hoja, (nombre_hoja, filas) in enumerate(tablas, start=1):
        i_tit, mapa = detectar_columnas(filas)
        if i_tit < 0:
            res["hojas"].append(f"{nombre_hoja}: no se reconocieron columnas (se ignoró)")
            continue
        res["columnas"][nombre_hoja] = [f"{_texto(filas[i_tit][j])} → {NOMBRES_CAMPO[c]}" for j, c in mapa.items()]
        hid = id_hoja(h, n_hoja)
        base.con.execute("INSERT OR REPLACE INTO hojas VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                         (hid, h, n_hoja, 1, "", "", f"Excel: {ruta.name} ({nombre_hoja})", "", "", "", "", ""))
        cuenta = 0
        for i, fila in enumerate(filas[i_tit + 1:], start=i_tit + 2):
            v = {c: fila[j] if j < len(fila) else None for j, c in mapa.items()}
            if not any(_texto(x) for x in v.values()):
                continue
            if sum(1 for x in fila if _campo_de_titulo(_texto(x), set())) >= max(2, len(mapa) // 2):
                continue  # títulos repetidos más abajo (una tabla por parroquia en la misma hoja)
            d = {k: "" for k in ("cedula", "nombres", "celular", "correo", "barrio", "direccion", "parroquia",
                                 "sexo", "etnia", "prioritario", "observacion")}
            d["cedula"] = _cedula(v.get("cedula"))
            nombres = " ".join(x for x in (_texto(v.get("nombres")), _texto(v.get("apellidos"))) if x)
            d["nombres"] = nombre_bonito(nombres)
            if "celular_correo" in v:
                t = _texto(v["celular_correo"])
                m = re.search(r"[\w.+-]+@[\w-]+\.[\w.]+", t)
                d["correo"] = m.group(0) if m else ""
                d["celular"] = arreglar_celular(t.replace(d["correo"], ""))
            if v.get("celular") is not None:
                d["celular"] = arreglar_celular(_texto(v.get("celular")))
            d["correo"] = _texto(v.get("correo")) or d["correo"]
            barrio_txt = _texto(v.get("barrio")) or _texto(v.get("barrio_direccion"))
            b, resto = separar_barrio(barrio_txt, barrios)
            d["barrio"] = b or barrio_txt.upper()
            d["direccion"] = " ".join(x for x in (resto if b else "", _texto(v.get("direccion"))) if x)
            par = _texto(v.get("parroquia"))
            d["parroquia"] = parroquia_de_texto(par) or (par.title() if par else "") or base.parroquia_de_barrio(d["barrio"])
            d["sexo"] = _sexo(v.get("sexo"))
            d["etnia"] = _texto(v.get("etnia"))
            d["prioritario"] = _texto(v.get("prioritario"))
            d["observacion"] = _texto(v.get("observacion"))
            texto_origen = " | ".join(f"{NOMBRES_CAMPO[c]}: {_texto(x)}" for c, x in v.items() if _texto(x))
            fid = id_fila(hid, i)
            base.con.execute("INSERT OR IGNORE INTO filas(id,hoja,numero,vacia_auto,estado,origen_texto) "
                             "VALUES(?,?,?,?,?,?)", (fid, hid, i, 0, "pendiente", texto_origen))
            if v.get("fecha") is not None or v.get("tema") is not None:
                # cada renglón puede ser de un evento distinto: se guarda en la observación
                extra = " ".join(x for x in (_fecha(v.get("fecha")), _texto(v.get("tema"))) if x)
                if extra:
                    d["observacion"] = (d["observacion"] + " · " if d["observacion"] else "") + extra
            donde = " ".join(x for x in (_texto(v.get("archivo")),
                                         f"hoja {_texto(v.get('pagina'))}" if _texto(v.get("pagina")) else "",
                                         f"renglón {_texto(v.get('renglon'))}" if _texto(v.get("renglon")) else "") if x)
            if donde:
                d["observacion"] = donde + (" · " + d["observacion"] if d["observacion"] else "")
            marcada = clave(_texto(v.get("revisar"))) in ("SI", "S", "X", "REVISAR", "TRUE", "VERDADERO", "1")
            completa = (cedula_valida(d["cedula"]) and d["nombres"] and not problema_celular(d["celular"])
                        and not marcada)
            if completa:
                base.guardar_revision(fid, d, "revisada")
                res["revisadas"] += 1
            else:
                base.con.execute(
                    "UPDATE filas SET sug_cedula=?, sug_celular=?, cedula=?, nombres=?, celular=?, correo=?, barrio=?, "
                    "direccion=?, parroquia=?, sexo=?, etnia=?, prioritario=?, observacion=? WHERE id=?",
                    (d["cedula"], d["celular"], d["cedula"], d["nombres"], d["celular"], d["correo"], d["barrio"],
                     d["direccion"], d["parroquia"], d["sexo"], d["etnia"], d["prioritario"], d["observacion"], fid))
                res["pendientes"] += 1
            cuenta += 1
        res["hojas"].append(f"{nombre_hoja}: {cuenta} personas")
    base.anotar("documento", h[:16], "importó Excel", {"archivo": ruta.name, "revisadas": res["revisadas"],
                                                       "pendientes": res["pendientes"]})
    base.con.commit()
    return res


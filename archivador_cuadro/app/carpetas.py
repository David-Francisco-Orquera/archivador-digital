"""Juntar desde las carpetas que YA existen en la computadora («KARINA M», «MARIA C»), hechas con este programa, con
el viejo o a mano, sin volver a entrar a Quipux (David 28/12/2026). SOLO LEE esas carpetas.

`reconocer(raiz)`: de quién es la carpeta elegida, o de quiénes son las que tiene adentro.
`leer(ruta, persona)`: sus documentos, con la misma forma que `_datos_archivo.json`.
"""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

from piezas import rutas

from . import nucleo
from .clasificar import NO_CORRESPONDE, Clasificador
from .cuadro import Cuadro, norm
from .previa import buscar_quipux, clave_num
from .registro import es_registro
from .revisar import LEER, SALTAR, Revision, _huella, _texto_archivo

UNIDAD_POR_DEFECTO = "Unidad de Gobernabilidad"
MESES = {norm(m): i for i, m in enumerate(nucleo.MESES, 1)}
EN_SU_CARPETA = "la carpeta donde estaba"
INDICE_UNIDAD = "INDICE DE LA UNIDAD.xlsx"


# ------------------------------------------------------------------ de quién es
def misma_abreviada(a: str, b: str) -> bool:
    """«KARINA M» = «Karina Moreta»: cada palabra de la corta empieza una de la larga, en orden."""
    x, y = sorted((norm(a).replace(".", " ").split(), norm(b).replace(".", " ").split()), key=len)
    if not x or len(x[0]) < 3:
        return False
    i = 0
    for p in y:
        if i < len(x) and (p.startswith(x[i]) or (len(p) == 1 and x[i].startswith(p))):
            i += 1
    return i == len(x)


def nombre_completo(nombre: str, conocidos: list[str]) -> str:
    """El nombre ya conocido que corresponde a esa carpeta (si hay uno solo); si no, el de la carpeta."""
    iguales = {norm(c): c for c in conocidos if c and misma_abreviada(nombre, c)}
    return next(iter(iguales.values())) if len(iguales) == 1 else " ".join(nombre.split())


def _subcarpetas(p: Path) -> list[Path]:
    try:
        return sorted(x for x in p.iterdir() if x.is_dir() and not x.name.startswith(("_", ".", "UNIDAD - ")))
    except OSError:
        return []


def _es_junta(p: Path) -> bool:
    return (p / INDICE_UNIDAD).exists() or p.name.startswith("UNIDAD - ")


def _cuantos(p: Path) -> int:
    n = 0
    for _, subs, nombres in os.walk(p):
        subs[:] = [s for s in subs if s != nucleo.YA_NO]
        n += sum(1 for x in nombres if Path(x).suffix.lower() in LEER)
    return n


def reconocer(raiz: str | Path, conocidos: list[str] | None = None) -> list[dict]:
    """[{"persona", "ruta", "archivos"}]: la carpeta elegida si es de una persona, o las de personas que hay adentro."""
    raiz = Path(raiz)
    conocidos = nucleo.personas() if conocidos is None else conocidos
    if _es_junta(raiz):
        raise ValueError("Esa es la carpeta donde ya está todo junto. Elija la carpeta de cada persona.")
    cuadro = nucleo.cargar_cuadro()
    rev = Revision(cuadro, cuadro.direccion_de(_unidad_conocida()), raiz)

    def del_cuadro(p: Path) -> bool:
        return bool(rev._unidad_de_nombre(p.name) or rev._clave_de_nombre(p.name))

    def una(p: Path) -> dict:
        nombre = p.name
        if (p / nucleo.DATOS_ARCHIVO).exists():
            nombre = nucleo.leer_datos_archivo(p).get("persona") or nombre
        return {"persona": nombre_completo(nombre, conocidos), "ruta": str(p), "archivos": _cuantos(p)}

    subs = [s for s in _subcarpetas(raiz) if not _es_junta(s)]
    con_registro = [s for s in subs if (s / nucleo.DATOS_ARCHIVO).exists()]
    if not con_registro and ((raiz / nucleo.DATOS_ARCHIVO).exists() or any(del_cuadro(s) for s in subs)):
        de = [raiz]
    else:
        de = [s for s in subs if s in con_registro or (not del_cuadro(s) and (
            any(misma_abreviada(s.name, c) for c in conocidos) or any(del_cuadro(x) for x in _subcarpetas(s))))]
        de = de or [raiz]
    return [x for x in map(una, de) if x["archivos"]]


def _unidad_conocida() -> str:
    for n in nucleo.personas():
        u = nucleo.Proyecto(n).unidad
        if u:
            return u
    return UNIDAD_POR_DEFECTO


# ------------------------------------------------------------------ sus documentos
def _fecha(texto: str, nombre: str, numero: str) -> str:
    m = re.search(r"\b((?:19|20)\d{2}-\d{2}-\d{2})\b", nombre)
    if m:
        return m.group(1)
    m = re.search(r"\b(\d{1,2}) DE ([A-Z]+) DEL? (\d{4})\b", norm(texto[:3000]))
    if m and m.group(2) in MESES and 1 <= int(m.group(1)) <= 31:
        return f"{m.group(3)}-{MESES[m.group(2)]:02d}-{int(m.group(1)):02d}"
    m = re.search(r"-(\d{4})-(?:SG$|\d{3,6}-(?!SG$))|-(20\d{2})$", numero)
    return (m.group(1) or m.group(2)) if m else ""


def _campo(texto: str, nombre: str) -> str:
    m = re.search(rf"^[ \t]*{nombre}[ \t]*:[ \t]*\n?[ \t]*(\S[^\n]*)", texto[:3000], re.I | re.M)
    return " ".join(m.group(1).split())[:300] if m else ""


def _corta(p: Path) -> str:
    try:
        return _huella(p).split("-")[1][:8]
    except OSError:
        return ""


def leer(ruta: str | Path, persona: str, t=None, cuadro: Cuadro | None = None) -> dict:
    """Los documentos de esa carpeta. Lo que registró el programa se usa tal cual; el resto se reconoce por el número
    de Quipux y, si no tiene, entra como «SIN NUMERO». La subserie es la de la carpeta donde está; si no está en
    ninguna del cuadro, por de qué trata."""
    raiz = Path(ruta)
    cuadro = cuadro or nucleo.cargar_cuadro()
    registro = nucleo.leer_datos_archivo(raiz) if (raiz / nucleo.DATOS_ARCHIVO).exists() else {"docs": []}
    unidad = registro.get("unidad") or _unidad_conocida()
    ambito = cuadro.direccion_de(unidad)
    clf = Clasificador(cuadro, ambito, nucleo.ruta_aprendido(), principal=unidad)
    rev = Revision(cuadro, ambito, raiz, clf)
    sabidos = {}                                          # lo que el programa ya sabe de cada Quipux, y de quién es
    for n in nucleo.personas():
        p = nucleo.Proyecto(n)
        for d in p.docs:
            sabidos.setdefault(clave_num(d.get("numero")), (p.persona, d))
    docs, del_registro, cubiertas = [], {}, set()
    for d in registro["docs"]:
        d = {**d, "enviado_por": d.get("enviado_por") or persona}
        if d.get("ubicacion") and os.path.isdir(nucleo.largo(raiz / d["ubicacion"])):
            docs.append(d)
            if not d.get("archivos_en"):
                cubiertas.add(d["ubicacion"])
        else:
            del_registro[clave_num(d.get("numero"))] = d        # la movieron: se busca por el número
    ya = {clave_num(d.get("numero")) for d in docs}
    manuales = {(d["ubicacion"], a) for d in docs for a in d.get("archivos_en") or []}
    textos: dict[str, str] = {}
    hallados, otros = buscar_quipux(raiz, t, saltar=(nucleo.YA_NO,), cubiertas=cubiertas, textos=textos)
    usados = set(manuales) | {(x["ubicacion"], a) for x in hallados.values() for a in x["archivos_en"]}
    usados |= {(str(Path(o).parent.as_posix()), Path(o).name) for v in otros.values() for o in v}

    def clase_de(rel: str, asunto: str, texto: str) -> dict:
        k = rev.ubicacion(Path(rel)) if rel != "." else ""
        if k in cuadro.por_clave:
            return {"clase": k, "confianza": "alta", "motivo": EN_SU_CARPETA}
        r = clf.clasificar(asunto, texto)
        return {"clase": r.clave, "confianza": r.confianza, "motivo": r.motivo}

    for num, x in hallados.items():
        if num in ya:
            continue
        rel, archivos = x["ubicacion"], x["archivos_en"]
        texto = next((textos[f"{rel}/{a}"] for a in archivos if textos.get(f"{rel}/{a}")), "")
        quien, base = sabidos.get(num, ("", {}))
        base = del_registro.get(num) or base
        nombre = Path(rel).name if num in norm(Path(rel).name) else Path(archivos[0]).stem
        suelto = re.sub(re.escape(num), "", nombre, flags=re.I)
        suelto = re.sub(r"^[\s\-_.]*(\d{4}-\d{2}-\d{2})?[\s\-_.]*", "", suelto).strip(" -_.")
        d = {"id": base.get("id") or f"num-{num}", "numero": base.get("numero") or num,
             "fecha": base.get("fecha") or _fecha(texto, nombre, num),
             "asunto": base.get("asunto") or _campo(texto, "Asunto") or suelto,
             "para": base.get("para") or _campo(texto, "Para"), "enviado_por": quien or persona,
             "ubicacion": rel, "archivos_en": archivos}
        d.update(clase_de(rel, d["asunto"], texto))           # manda la carpeta donde ellas lo pusieron
        if d["motivo"] != EN_SU_CARPETA and base.get("clase") and (base.get("corregido") or d["clase"] == NO_CORRESPONDE):
            d.update({k: base.get(k, "") for k in ("clase", "confianza", "motivo")})
        docs.append(d)
    # lo que no tiene número de Quipux (actas, escaneados): también entra, cada archivo una sola vez
    vistas = {h for rel, a in usados if (h := _corta(raiz / rel / a))}
    for carpeta, subs, nombres in os.walk(raiz):
        subs[:] = sorted(s for s in subs if s != nucleo.YA_NO)
        rel = Path(carpeta).relative_to(raiz).as_posix()
        if rel in cubiertas:
            continue
        for n in sorted(nombres, key=lambda x: (len(x), x)):       # «acta» antes que «acta (copia)»
            if (rel, n) in usados or n.lower() in SALTAR or n.startswith(("~$", "_datos_archivo")) or es_registro(n):
                continue
            p = Path(carpeta) / n
            h = _corta(p)
            if not h or h in vistas:
                continue
            vistas.add(h)
            texto = textos.get(f"{rel}/{n}")
            if texto is None:
                texto = _texto_archivo(p) if p.suffix.lower() in LEER else ""
            asunto = _campo(texto, "Asunto") or p.stem
            docs.append({"id": f"arch-{h}", "numero": f"SIN NUMERO {h}", "fecha": _fecha(texto, p.stem, ""),
                         "asunto": asunto, "para": _campo(texto, "Para"), "enviado_por": persona, "ubicacion": rel,
                         "archivos_en": [n], **clase_de(rel, asunto, texto)})
    fuera_de_unidad = any(cuadro.por_clave[d["clase"]].subseccion != unidad for d in docs
                          if d.get("clase") in cuadro.por_clave)
    return {"persona": persona, "unidad": ambito if fuera_de_unidad else unidad, "docs": docs,
            "fuera": registro.get("fuera") or []}


# ------------------------------------------------------------------ recordar las elegidas
def _ruta_recordadas() -> Path:
    return rutas.carpeta_datos() / "carpetas_para_juntar.json"


def recordadas() -> list[dict]:
    """[{"persona", "ruta", "marcada"}] de otras veces, más las que hay en la carpeta ARCHIVO del programa sin dueño."""
    try:
        out = json.loads(_ruta_recordadas().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        out = []
    propias = {os.path.normcase(str(nucleo.Proyecto(n).destino.resolve())) for n in nucleo.personas()}
    ya = {os.path.normcase(str(Path(x["ruta"]).resolve())) for x in out} | propias
    archivo = rutas.carpeta_trabajo() / "ARCHIVO"
    for s in _subcarpetas(archivo) if archivo.is_dir() else []:
        if not _es_junta(s) and os.path.normcase(str(s.resolve())) not in ya and _cuantos(s):
            datos = nucleo.leer_datos_archivo(s) if (s / nucleo.DATOS_ARCHIVO).exists() else {}
            out.append({"persona": nombre_completo(datos.get("persona") or s.name, nucleo.personas()),
                        "ruta": str(s), "marcada": True})
    return out


def recordar(lista: list[dict]) -> None:
    _ruta_recordadas().write_text(json.dumps(lista, ensure_ascii=False, indent=0), encoding="utf-8")

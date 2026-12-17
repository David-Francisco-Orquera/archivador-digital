"""Árbol de pantallas: de dónde sale cada pantalla y qué se puede hacer en ella (sin ventana).

Sale de lo que ya guardó el recorrido (páginas + campos y botones). No se navega de nuevo.
Cada pantalla queda como:
  - Trámite: tiene botones para crear, iniciar, editar, guardar, enviar, aprobar... (el programa no los tocó)
  - Reporte: deja descargar o generar reportes (PDF, Excel)
  - Consulta: tablas, búsquedas o datos para mirar
  - Solo menú: lleva a otras pantallas
  - No deja entrar: el sitio no la abrió con esta cuenta
  - Sin revisar: quedó en la lista y no se llegó
"""
from __future__ import annotations

import re
import urllib.parse

TRAMITE = re.compile(r"guardar|grabar|enviar|aprobar|firmar|rechazar|pagar|anular|eliminar|borrar|finalizar|"
                     r"reasignar|devolver|archivar|notificar|subir|dar\s*de\s*baja|registrar|solicitar|iniciar|"
                     r"nuev[oa]|crear|agregar|a[ñn]adir|editar|modificar|actualizar|ingresar", re.I)
GENERICO = re.compile(r"salir|cerrar\s*sesi|log\s*out|sign\s*out|cancelar|aceptar|continuar|cerrar$|^x$|"
                      r"buscar|limpiar|men[uú]|inicio|ayuda", re.I)
TIPOS = ["Trámite", "Reporte", "Consulta", "Solo menú", "No deja entrar", "Sin revisar"]


def _nombre(f: dict) -> str:
    t = (f.get("titulo") or "").strip() or (f.get("texto_enlace") or "").strip()
    if t:
        return t
    u = urllib.parse.urlsplit(f.get("url", ""))
    return (u.path.rstrip("/").split("/")[-1] or u.netloc or f.get("url", ""))


def _botones_comunes(campos: list[dict]) -> set[str]:
    """Botones que salen en casi todas las pantallas (barra de arriba): no dicen nada de cada una."""
    if len(campos) < 5:
        return set()
    cuenta: dict[str, int] = {}
    for c in campos:
        for n in {b.get("n", "") for b in c.get("botones", [])}:
            cuenta[n] = cuenta.get(n, 0) + 1
    return {n for n, k in cuenta.items() if k >= 0.6 * len(campos)}


def que_se_hace(datos: dict | None, comunes: set[str] = frozenset()) -> dict:
    """Clasifica una pantalla por sus botones, campos y tablas."""
    datos = datos or {}
    tram, rep, ver = [], [], []
    for b in datos.get("botones", []):
        n = (b.get("n") or "").strip()
        if not n or n in comunes:
            continue
        c = b.get("clase")
        if c == "descargar" or re.search(r"reporte|excel|pdf|imprimir|exportar|descargar", n, re.I):
            rep.append(n)
        elif c == "confirmar" or (TRAMITE.search(n) and not GENERICO.search(n)):
            tram.append(n)
        elif c in ("ver", "otro") and not GENERICO.search(n):
            ver.append(n)
    tablas = datos.get("tablas", [])
    campos = datos.get("campos", [])
    if tram:
        tipo = "Trámite"
    elif rep:
        tipo = "Reporte"
    elif tablas or ver or campos:
        tipo = "Consulta"
    else:
        tipo = "Solo menú"
    mirar = [f"tabla ({', '.join(t.get('columnas', [])[:6]) or 'sin títulos'})" for t in tablas[:3]] + ver
    return {"tipo": tipo, "tramites": list(dict.fromkeys(tram)), "reportes": list(dict.fromkeys(rep)),
            "mirar": list(dict.fromkeys(mirar)),
            "campos": [c.get("n", "") + (" *" if c.get("obligatorio") else "") for c in campos if c.get("n")]}


def armar(filas: list[dict], campos: list[dict]) -> list[dict]:
    """Lista en orden de árbol: cada fila con su nivel, nombre, tipo y lo que se puede hacer."""
    pags = [f for f in filas if f.get("clase", "pagina") == "pagina"]
    por_url = {f["url"]: f for f in pags}
    datos = {c["url"]: c for c in campos}
    comunes = _botones_comunes(campos)
    hijos: dict[str, list[dict]] = {}
    raices = []
    for f in pags:
        p = f.get("padre") or ""
        if p and p in por_url and p != f["url"]:
            hijos.setdefault(p, []).append(f)
        else:
            raices.append(f)
    salida, vistos = [], set()

    def bajar(f: dict, nivel: int, camino: list[str]) -> None:
        if f["url"] in vistos:
            return
        vistos.add(f["url"])
        nombre = _nombre(f)
        if f.get("estado") == "bien":
            q = que_se_hace(datos.get(f["url"]), comunes)
        else:
            q = {"tipo": "Sin revisar" if f.get("estado") == "pendiente" else "No deja entrar",
                 "tramites": [], "reportes": [], "mirar": [], "campos": []}
        ruta = camino + [nombre]
        salida.append({"nivel": nivel, "nombre": nombre, "ruta": " > ".join(ruta), "url": f["url"],
                       "nota": f.get("nota") or "", **q})
        for h in hijos.get(f["url"], []):
            bajar(h, nivel + 1, ruta)

    for r in raices:
        bajar(r, 0, [])
    for f in pags:                       # (por si quedó algún ciclo)
        bajar(f, 0, [])
    return salida


def cuentas(arbol: list[dict]) -> dict:
    return {t: sum(1 for a in arbol if a["tipo"] == t) for t in TIPOS}


def texto(arbol: list[dict], limite: int = 1500) -> str:
    """Árbol en texto con sangría, para leerlo o mandarlo a Claude."""
    marca = {"Trámite": "[TRÁMITE]", "Reporte": "[REPORTE]", "Consulta": "[VER]", "Solo menú": "",
             "No deja entrar": "[NO DEJA ENTRAR]", "Sin revisar": "[SIN REVISAR]"}
    L = []
    for a in arbol[:limite]:
        det = []
        if a["tramites"]:
            det.append("se puede: " + ", ".join(a["tramites"][:8]))
        if a["reportes"]:
            det.append("descarga: " + ", ".join(a["reportes"][:5]))
        if a["mirar"] and a["tipo"] != "Trámite":
            det.append("muestra: " + ", ".join(a["mirar"][:3]))
        linea = "  " * a["nivel"] + "- " + a["nombre"][:100]
        if marca[a["tipo"]]:
            linea += " " + marca[a["tipo"]]
        if det:
            linea += " — " + "; ".join(det)
        L.append(linea)
    if len(arbol) > limite:
        L.append(f"- … y {len(arbol) - limite} pantallas más (ver hoja Árbol del Excel)")
    return "\n".join(L)

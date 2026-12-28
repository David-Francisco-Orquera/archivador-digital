"""Bajar el PDF de varios documentos (y sus anexos) y dejarlos en un .zip (1.5), SIN ventana.

David 28/12/2026: «hay alguna manera que descargues y veas y completes el informe» y «colocar alguna nueva función en
buscador quipux en vez de batallar». «Solo lo que necesitamos, no todo lo que asomó en el
Excel»: baja SOLO los números pegados. Aparte puede traer la LISTA (sin bajar nada) de lo que firma una persona entre
dos fechas, o sus PDF si se marca. Lo que ya bajó no se vuelve a pedir: si se corta, al repetir sigue con lo que falta."""
from __future__ import annotations

import datetime as dt
import json
import re
import zipfile
from pathlib import Path

from piezas import excel, rutas
from piezas import quipux as Q

from . import nucleo, temas

MAX_ZIP = 28 * 1024 * 1024        # el chat de Claude recibe archivos de hasta 30 MB
NUMERO = re.compile(r"\b[A-ZÑ]{2,}(?:-[A-ZÑ0-9]+)*-\d{4}-\d+(?:-[A-Z]+)\b")
NO_BAJAR = re.compile(r"elimin|edici[oó]n|no enviado|anulad", re.I)


def carpeta() -> Path:
    d = rutas.carpeta_trabajo() / "documentos bajados"
    d.mkdir(parents=True, exist_ok=True)
    return d


def leer_numeros(texto: str) -> list[str]:
    """Los números de documento que haya en el texto pegado, sin repetir y en su orden."""
    return list(dict.fromkeys(NUMERO.findall(str(texto or "").upper())))


def _guardados() -> dict[str, dict]:
    """Documentos de las búsquedas ya hechas en esta computadora: así no hay que buscar cada número en Quipux."""
    out: dict[str, dict] = {}
    listas = [v.get("documentos") or [] for v in temas.leer_avance().values() if isinstance(v, dict)]
    for p in nucleo.busquedas_anteriores():
        try:
            listas.append(nucleo.leer_busqueda(p).get("documentos") or [])
        except Exception:  # noqa: BLE001  (un archivo dañado no detiene lo demás)
            continue
    for docs in listas:
        for d in docs:
            if d.get("id") and d.get("numero"):
                out.setdefault(d["numero"].upper(), d)
    return out


def _dir_doc(d: dict) -> Path:
    return carpeta() / rutas.nombre_archivo_seguro(d["numero"], 60)


def _ya(d: dict, con_anexos: bool) -> dict | None:
    """La ficha de lo bajado antes, si está completa (y con anexos cuando se piden)."""
    try:
        f = json.loads((_dir_doc(d) / "ficha.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    completo = f.get("pdf") and (f.get("con_anexos") or not con_anexos)
    return f if completo and all((_dir_doc(d) / a).exists() for a in f.get("archivos", [])) else None


def _nombre_anexo(n: int, a: dict, r: dict) -> str:
    base = r.get("nombre") or a["nombre"] or "anexo"
    p = Path(base.replace("/", "_").replace("\\", "_"))
    ext = p.suffix if 1 < len(p.suffix) <= 6 else Path(a["nombre"]).suffix[:6]
    if not ext and (r.get("datos") or b"")[:4] == b"%PDF":
        ext = ".pdf"
    return f"A{n:02d} {rutas.nombre_archivo_seguro(p.stem, 60)}{ext}"


def bajar_uno(s: Q.Sesion, d: dict, con_anexos: bool = True) -> dict:
    """Baja un documento a su carpeta y deja su ficha."""
    dir_ = _dir_doc(d)
    dir_.mkdir(parents=True, exist_ok=True)
    f = {k: d.get(k, "") for k in ("id", "numero", "fecha", "asunto", "de", "para", "tipo_doc", "estado", "referencia")}
    f.update({"pdf": False, "con_anexos": con_anexos, "archivos": [], "problemas": []})
    pagina = Q.abrir_documento(s, d)
    r = Q.bajar_archivo(s, d)
    if r["problema"]:
        f["problemas"].append(f"PDF: {r['problema']}")
        (dir_ / "pagina.html").write_text(pagina, encoding="utf-8")       # para revisar por qué no salió
    else:
        nombre = rutas.nombre_archivo_seguro(d["numero"], 60) + ".pdf"
        (dir_ / nombre).write_bytes(r["datos"])
        (dir_ / "pagina.html").unlink(missing_ok=True)
        f["pdf"] = True
        f["archivos"].append(nombre)
    if con_anexos:
        for n, a in enumerate(Q.anexos(s, d), 1):
            x = Q.bajar_archivo(s, d, a["codigo"], a["tipo"])
            if x["problema"]:
                f["problemas"].append(f"Anexo «{a['nombre']}»: {x['problema']}")
                continue
            nombre = _nombre_anexo(n, a, x)
            (dir_ / nombre).write_bytes(x["datos"])
            f["archivos"].append(nombre)
    (dir_ / "ficha.json").write_text(json.dumps(f, ensure_ascii=False, indent=1), encoding="utf-8")
    return f


def _hallar(t, con, numeros: list[str], avisar) -> tuple[list[dict], list[str]]:
    """El documento de cada número: de las búsquedas guardadas o, si no está, buscándolo en Quipux."""
    conocidos = _guardados()
    docs, sin = [], []
    for n in numeros:
        d = conocidos.get(n)
        if d is None:
            a = re.search(r"-(\d{4})-\d+-[A-Z]+$", n).group(1)
            avisar(f"Buscando {n} en Quipux (~1 minuto)")
            hallados, _ = Q.buscar(con.sesion, con.ruta, con.campos,
                                   Q.Consulta(numero=n, desde=f"{a}-01-01", hasta=f"{a}-12-31"), max_paginas=1)
            d = next((x for x in hallados if x["numero"].upper() == n), None)
        docs.append(d) if d else sin.append(n)
    return docs, sin


def bajar(t, conectar, con, numeros: list[str], con_anexos: bool = True, firma: str = "", desde: str = "",
          hasta: str = "", pdf_firma: bool = False) -> dict:
    """Baja los números pedidos (con sus anexos). Si se da `firma`, trae la lista de lo que firma esa persona entre
    esas fechas; con `pdf_firma` también baja esos PDF (sin anexos). Devuelve {"fichas", "zips", "sin", "problemas", "lista"}."""
    con = conectar(t, con)
    s = con.sesion
    s.parado = lambda: bool(t is not None and t.parar)
    problemas: list[str] = []
    fichas: dict[str, dict] = {}
    sin: list[str] = []
    lista: list[dict] = []
    trabajo: list[tuple[dict, bool]] = []

    def avisar(texto, i=0):
        if t is not None:
            t.avisar(i, max(1, len(trabajo)), texto)
    try:
        docs, sin = _hallar(t, con, numeros, avisar)
        trabajo += [(d, con_anexos) for d in docs]
        if firma.strip():
            c = Q.Consulta(remitente=firma.strip(), desde=desde, hasta=hasta)
            lista, malos = Q.buscar(s, con.ruta, con.campos, c, aviso=lambda i, n, x: avisar(x))
            problemas += malos
            nucleo.guardar_busqueda(c, lista, malos, con.url)
            pedidos = {d["numero"] for d in docs}
            trabajo += [(d, False) for d in lista if pdf_firma and d["numero"] not in pedidos and "TEMP" not in d["numero"].upper()
                        and not NO_BAJAR.search(d.get("estado", ""))]
        seguidos = 0
        for i, (d, anx) in enumerate(trabajo):
            f = _ya(d, anx)
            if f is None:
                avisar(f"Bajando {d['numero']}", i)
                try:
                    f = bajar_uno(s, d, anx)
                except Q.QuipuxError:
                    raise
                except Exception as e:  # noqa: BLE001
                    f = {**{k: d.get(k, "") for k in ("numero", "fecha", "asunto", "de", "para", "estado")},
                         "pdf": False, "archivos": [], "problemas": [str(e)]}
                seguidos = 0 if f["pdf"] else seguidos + 1
                if seguidos in (3, 20) and not s.entro():
                    con.sesion = None
                    raise Q.QuipuxError("Se cerró la sesión de Quipux.")
            fichas[d["numero"]] = f
    except Q.QuipuxError as e:
        problemas.append(f"Se cortó: {e} Vuelva a pulsar «Bajar documentos...»: sigue con lo que falta.")
    faltan = [d["numero"] for d, _ in trabajo if d["numero"] not in fichas]
    zips = armar_zips(list(fichas.values()), sin, faltan, lista, problemas) if fichas or lista else []
    return {"fichas": list(fichas.values()), "zips": zips, "sin": sin, "faltan": faltan, "problemas": problemas,
            "lista": lista}


def _hoja_lista(fichas: list[dict], sin: list[str], faltan: list[str], lista: list[dict], problemas: list[str],
                ruta: Path) -> Path:
    cols = [("Número", 28), ("Fecha", 12), ("Asunto", 80), ("De (firma)", 34), ("Para", 34), ("Estado", 14), ("PDF", 7),
            ("Archivos", 60), ("Problemas", 50)]
    filas = [[f["numero"], f.get("fecha", ""), f.get("asunto", ""), f.get("de", ""), f.get("para", ""),
              f.get("estado", ""), "sí" if f["pdf"] else "NO", "\n".join(f["archivos"]), "\n".join(f["problemas"])]
             for f in fichas]
    avisos = [[p] for p in problemas] + [[f"No se encontró en Quipux: {n}"] for n in sin] + \
        [[f"Faltó bajar: {n}"] for n in faltan]
    hojas = [excel.Hoja("BAJADOS", cols, filas), excel.Hoja("AVISOS", [("Aviso", 120)], avisos or [["Todo bien."]])]
    if lista:
        hojas.append(excel.Hoja("TODO LO QUE FIRMA", cols[:6], [
            [d.get(k, "") for k in ("numero", "fecha", "asunto", "de", "para", "estado")] for d in lista]))
    return excel.guardar(hojas, ruta)


def armar_zips(fichas: list[dict], sin: list[str], faltan: list[str], lista: list[dict], problemas: list[str],
               maximo: int | None = None) -> list[Path]:
    """Uno o varios .zip que caben en el chat, con una carpeta por documento y la LISTA en Excel en el primero."""
    maximo = maximo or MAX_ZIP
    fuera = rutas.carpeta_trabajo() / "para enviar"
    fuera.mkdir(parents=True, exist_ok=True)
    marca = f"{dt.datetime.now():%Y-%m-%d %H%M}"
    xls = _hoja_lista(fichas, sin, faltan, lista, problemas, fuera / f"LISTA {marca}.xlsx")
    grupos: list[list[tuple[Path, str]]] = [[(xls, "LISTA.xlsx")]]
    peso = xls.stat().st_size
    for f in fichas:
        dir_ = _dir_doc(f)
        for a in f["archivos"] + (["pagina.html"] if (dir_ / "pagina.html").exists() else []):
            p = dir_ / a
            n = p.stat().st_size + 400
            if peso + n > maximo and len(grupos[-1]) > (1 if len(grupos) == 1 else 0):
                grupos.append([])
                peso = 0
            grupos[-1].append((p, f"{dir_.name}/{a}"))
            peso += n
    out = []
    for i, g in enumerate(grupos, 1):
        z = fuera / (f"Documentos de Quipux {marca}" + (f" - parte {i} de {len(grupos)}" if len(grupos) > 1 else "")
                     + ".zip")
        with zipfile.ZipFile(z, "w", zipfile.ZIP_DEFLATED) as zf:
            for p, nombre in g:
                zf.write(p, nombre)
        out.append(z)
    xls.unlink(missing_ok=True)
    return out

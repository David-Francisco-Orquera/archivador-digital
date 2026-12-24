"""Lo propio del Archivador por cuadro, SIN ventana (así se prueba con pytest).

David 24/12/2026: en su dirección (Participación Ciudadana y Gobernabilidad) archivar lo que ENVIÓ cada persona,
una por una (primero la compañera de Gobernabilidad, luego la jefa), hasta la fecha, pero SOLO lo que corresponde
a las series y subseries de su unidad en el Cuadro General de Clasificación Documental; lo general del municipio
queda fuera. Y revisar si las carpetas que ellas ya tienen están ordenadas como el cuadro (revisar.py).

Pasos de cada persona (todo se guarda en Documentos\\Archivador por cuadro\\personas\\<persona>):
  1. leer_enviados: la lista de la bandeja Enviados de Quipux (bandeja.py), mes por mes.
  2. clasificar: cada documento a una subserie del cuadro o «No corresponde» (clasificar.py); se corrige a mano.
  3. descargar: el documento y sus anexos, solo de los que corresponden (y su texto ayuda a clasificar mejor).
  4. armar: carpetas Subsección\\Serie\\Subserie\\Año\\<fecha - número - asunto> + Excel índice.
"""
from __future__ import annotations

import datetime as dt
import json
import shutil
from collections import Counter
from pathlib import Path

from piezas import excel, rutas

from . import NOMBRE
from .clasificar import NO_CORRESPONDE, Clasificador
from .cuadro import Cuadro

rutas.NOMBRE = NOMBRE

ESTADO = "estado.json"


# ------------------------------------------------------------------ carpetas
def carpeta_personas() -> Path:
    d = rutas.carpeta_trabajo() / "personas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def ruta_aprendido() -> Path:
    return rutas.carpeta_datos() / "aprendido.json"


def ruta_cuadro_propio() -> Path:
    return rutas.carpeta_datos() / "cuadro.json"


def cargar_cuadro() -> Cuadro:
    """El cuadro que cargó la persona (si cargó otro Excel) o el de Ibarra que trae el programa."""
    p = ruta_cuadro_propio()
    return Cuadro.cargar(p if p.exists() else None)


def usar_otro_cuadro(excel_cuadro: str | Path) -> Cuadro:
    from .cuadro import guardar_json, leer_excel
    filas = leer_excel(excel_cuadro)
    guardar_json(filas, ruta_cuadro_propio())
    return Cuadro(filas)


def personas() -> list[str]:
    return sorted(p.name for p in carpeta_personas().iterdir() if (p / ESTADO).exists())


# ------------------------------------------------------------------ cada persona
class Proyecto:
    def __init__(self, persona: str, unidad: str = "", destino: str = "", url: str = "", desde: str = ""):
        self.persona = " ".join(persona.split())
        self.dir = carpeta_personas() / rutas.nombre_archivo_seguro(self.persona, 60)
        self.datos = {"persona": self.persona, "unidad": unidad, "destino": destino, "url": url,
                      "desde": desde or "2019-01-01", "docs": [], "incompletos": [], "leido": ""}
        if (self.dir / ESTADO).exists():
            viejo = json.loads((self.dir / ESTADO).read_text(encoding="utf-8"))
            self.datos.update({k: v for k, v in viejo.items() if v not in ("", None) or k not in self.datos})
            for k, v in (("unidad", unidad), ("destino", destino), ("url", url), ("desde", desde)):
                if v:
                    self.datos[k] = v

    # atajos
    @property
    def docs(self) -> list[dict]:
        return self.datos["docs"]

    @property
    def unidad(self) -> str:
        return self.datos.get("unidad", "")

    @property
    def destino(self) -> Path:
        d = self.datos.get("destino") or str(rutas.carpeta_trabajo() / "ARCHIVO" / self.dir.name)
        return Path(d)

    def guardar(self) -> None:
        self.dir.mkdir(parents=True, exist_ok=True)
        tmp = self.dir / (ESTADO + ".tmp")
        tmp.write_text(json.dumps(self.datos, ensure_ascii=False, indent=0), encoding="utf-8")
        tmp.replace(self.dir / ESTADO)

    def clasificador(self, cuadro: Cuadro | None = None) -> Clasificador:
        return Clasificador(cuadro or cargar_cuadro(), self.unidad, ruta_aprendido())

    # ---------------------------------------------------------------- 1. enviados de Quipux
    def agregar(self, nuevos: list[dict]) -> int:
        """Junta lo leído de Quipux con lo que ya había (no repite, no borra correcciones)."""
        por_id = {d["id"]: d for d in self.docs}
        n = 0
        for d in nuevos:
            if d["id"] in por_id:
                viejo = por_id[d["id"]]
                for k, v in d.items():
                    if v and not viejo.get(k):
                        viejo[k] = v
            else:
                self.docs.append(dict(d))
                por_id[d["id"]] = self.docs[-1]
                n += 1
        self.docs.sort(key=lambda d: (d.get("fecha", ""), d.get("hora", ""), d.get("numero", "")), reverse=True)
        return n

    def leer_enviados(self, q, t=None, hasta: dt.date | None = None) -> dict:
        """Lee la bandeja Enviados mes por mes desde «desde» (o desde lo último leído) hasta hoy."""
        info = q.datos_bandeja()
        if not info["es_enviados"]:
            from piezas.quipux import QuipuxError
            raise QuipuxError(f"En Quipux está abierta la bandeja «{info['nombre'] or 'desconocida'}». Abra la "
                              "bandeja «Enviados» (menú de la izquierda) y vuelva a presionar «Leer enviados».")
        hasta = hasta or dt.date.today()
        desde = dt.date.fromisoformat(self.datos.get("desde") or "2019-01-01")
        if self.datos.get("leido"):                     # ya se leyó antes: desde un mes antes de lo último
            ultimo = dt.date.fromisoformat(self.datos["leido"])
            desde = max(desde, ultimo - dt.timedelta(days=31))
        bloques = bloques_mensuales(desde, hasta)
        nuevos, incompletos = 0, []
        for i, (a, b) in enumerate(bloques):
            if t is not None:
                t.avisar(i, len(bloques), f"Leyendo enviados de {a:%B %Y}… ({len(self.docs)} documentos)")
            docs = q.recorrer(info["params"], a, b, incompletos=incompletos)
            nuevos += self.agregar(docs)
            self.datos["leido"] = b.isoformat()
            self.guardar()
        self.datos["incompletos"] = incompletos
        self.guardar()
        return {"nuevos": nuevos, "total": len(self.docs), "incompletos": incompletos, "bandeja": info["nombre"]}

    # ---------------------------------------------------------------- 2. clasificar
    def clasificar(self, clf: Clasificador | None = None, todos: bool = False) -> Counter:
        """A cada documento su subserie (o «No corresponde»). Lo corregido a mano no se toca."""
        clf = clf or self.clasificador()
        for d in self.docs:
            if d.get("corregido") and not todos:
                continue
            r = clf.clasificar(d.get("asunto", ""), self.texto(d))
            d.update(clase=r.clave, confianza=r.confianza, motivo=r.motivo, puntos=r.puntos, segunda=r.segunda)
            if todos:
                d.pop("corregido", None)
        self.guardar()
        return Counter(d.get("clase", "") for d in self.docs)

    def corregir(self, ident: str, clave: str, clf: Clasificador | None = None) -> None:
        clf = clf or self.clasificador()
        for d in self.docs:
            if d["id"] == ident:
                d.update(clase=clave, confianza="alta", motivo="corregido a mano", corregido=True)
                clf.aprender(d.get("asunto", ""), clave)
                break
        self.guardar()

    # ---------------------------------------------------------------- 3. descargar
    def carpeta_bajados(self, d: dict) -> Path:
        return self.dir / "bajados" / str(d["id"])

    def texto(self, d: dict) -> str:
        p = self.carpeta_bajados(d) / "_texto.txt"
        return p.read_text(encoding="utf-8", errors="ignore") if p.exists() else ""

    def descargar(self, q, t=None, incluir_dudosos: bool = True) -> dict:
        """Baja (documento + anexos) los que corresponden y, si se pide, los «No corresponde» dudosos para leer su
        texto. Lo ya bajado no se vuelve a pedir."""
        clf = self.clasificador()
        pend = [d for d in self.docs if not d.get("bajado") and
                (d.get("clase") not in (NO_CORRESPONDE, "", None) or
                 (incluir_dudosos and d.get("clase") == NO_CORRESPONDE and d.get("confianza") == "baja"
                  and not d.get("corregido")))]
        hechos, errores = 0, []
        for i, d in enumerate(pend):
            if t is not None:
                if getattr(t, "parar", False):
                    break
                t.avisar(i, len(pend), f"Bajando {d.get('numero') or d['id']} ({i + 1} de {len(pend)})")
            carpeta = self.carpeta_bajados(d)
            try:
                carpeta.mkdir(parents=True, exist_ok=True)
                datos, _ = q.descargar(d)
                principal = rutas.nombre_archivo_seguro(d.get("numero") or str(d["id"]), 80) + ".pdf"
                (carpeta / principal).write_bytes(datos)
                archivos = [principal]
                for a in q.anexos(d):
                    try:
                        b, nombre = q.descargar(d, a["codigo"], a.get("arch_tipo", "0"))
                    except Exception as e:  # noqa: BLE001
                        errores.append({"numero": d.get("numero"), "error": f"anexo {a.get('nombre')}: {e}"})
                        continue
                    nom = rutas.nombre_archivo_seguro(a.get("nombre") or nombre or f"anexo_{a['codigo']}", 100)
                    if nom in archivos:
                        nom = f"{a['codigo']}_{nom}"
                    (carpeta / nom).write_bytes(b)
                    archivos.append(nom)
                (carpeta / "_texto.txt").write_text(texto_pdf(carpeta / principal), encoding="utf-8")
                d["bajado"] = archivos
                d.pop("error", None)
                hechos += 1
                if not d.get("corregido"):           # con el texto se ubica mejor
                    r = clf.clasificar(d.get("asunto", ""), self.texto(d))
                    d.update(clase=r.clave, confianza=r.confianza, motivo=r.motivo, puntos=r.puntos,
                             segunda=r.segunda)
            except Exception as e:  # noqa: BLE001
                from piezas.quipux import QuipuxError
                d["error"] = str(e)
                errores.append({"numero": d.get("numero"), "error": str(e)})
                if isinstance(e, QuipuxError) and ("sesión" in str(e) or "detuvo" in str(e)):
                    self.guardar()
                    raise
            self.guardar()
        return {"bajados": hechos, "errores": errores, "pendientes": len(pend) - hechos}

    # ---------------------------------------------------------------- 4. armar carpetas
    def armar(self, cuadro: Cuadro | None = None, destino: Path | None = None) -> dict:
        """Copia lo bajado a Subsección\\Serie\\Subserie\\Año\\<fecha - número - asunto> y hace el Excel índice.
        No borra nada: si un documento cambió de subserie, se avisa para que la copia vieja se quite a mano."""
        cuadro = cuadro or cargar_cuadro()
        destino = Path(destino or self.destino)
        destino.mkdir(parents=True, exist_ok=True)
        copiados, faltan, movidos = 0, 0, []
        for d in self.docs:
            clave = d.get("clase")
            if not clave or clave == NO_CORRESPONDE:
                continue
            f = cuadro.por_clave.get(clave)
            if f is None:
                continue
            if not d.get("bajado"):
                faltan += 1
                continue
            anio = (d.get("fecha") or "sin fecha")[:4]
            nombre = rutas.nombre_archivo_seguro(
                f"{d.get('fecha', '')} - {d.get('numero', '')} - {d.get('asunto', '')}", 110)
            partes = [rutas.nombre_archivo_seguro(p, 60) for p in f.carpetas()]
            carpeta = destino.joinpath(*partes, anio, nombre)
            if d.get("ubicacion") and d["ubicacion"] != str(carpeta.relative_to(destino)):
                movidos.append(d["ubicacion"])
            carpeta.mkdir(parents=True, exist_ok=True)
            for a in d["bajado"]:
                o = self.carpeta_bajados(d) / a
                if o.exists() and not (carpeta / a).exists():
                    shutil.copy2(o, carpeta / a)
            d["ubicacion"] = str(carpeta.relative_to(destino))
            copiados += 1
        self.guardar()
        xlsx = self.excel(cuadro, destino / f"INDICE - {rutas.nombre_archivo_seguro(self.persona, 60)}.xlsx")
        return {"copiados": copiados, "sin_bajar": faltan, "movidos": movidos, "excel": xlsx, "destino": destino}

    def excel(self, cuadro: Cuadro, ruta: Path) -> Path:
        def fila_cuadro(clave):
            return cuadro.por_clave.get(clave)
        ind = excel.Hoja("INDICE", [("N.º", 6), ("Fecha", 11), ("Número", 26), ("Tipo", 12), ("Asunto", 60),
                                    ("Para", 34), ("Serie", 26), ("Subserie", 30), ("Confianza", 10),
                                    ("Por qué", 40), ("Carpeta", 60), ("Archivos", 8)])
        noc = excel.Hoja("NO_CORRESPONDE", [("Fecha", 11), ("Número", 26), ("Asunto", 70), ("Para", 34),
                                            ("Por qué", 50), ("Confianza", 10)])
        n = 0
        for d in sorted(self.docs, key=lambda d: (d.get("fecha", ""), d.get("numero", ""))):
            clave = d.get("clase") or ""
            if clave == NO_CORRESPONDE or not clave:
                noc.filas.append([d.get("fecha"), d.get("numero"), d.get("asunto"), d.get("para"),
                                  d.get("motivo", "sin clasificar"), d.get("confianza", "")])
                if d.get("confianza") == "baja" or not clave:
                    noc.amarillas.update({(len(noc.filas) - 1, j) for j in range(6)})
                continue
            f = fila_cuadro(clave)
            n += 1
            ind.filas.append([n, d.get("fecha"), d.get("numero"), d.get("tipo_doc"), d.get("asunto"),
                              d.get("para"), f.serie if f else "", f.subserie if f else clave,
                              d.get("confianza", ""), d.get("motivo", ""), d.get("ubicacion", "(sin bajar)"),
                              len(d.get("bajado") or [])])
            if d.get("confianza") == "baja" or not d.get("bajado"):
                ind.amarillas.update({(len(ind.filas) - 1, j) for j in range(12)})
            elif d.get("corregido"):
                ind.azules.update({(len(ind.filas) - 1, j) for j in (6, 7)})
        res = excel.Hoja("RESUMEN", [("Serie", 34), ("Subserie", 40), ("Documentos", 12), ("Desde", 11),
                                     ("Hasta", 11)])
        clf_mias = [f for f in cuadro.de_unidad(self.unidad)] if self.unidad else []
        for f in clf_mias:
            ds = [d for d in self.docs if d.get("clase") == f.clave]
            fechas = sorted(d.get("fecha", "") for d in ds if d.get("fecha"))
            res.filas.append([f.serie, f.subserie, len(ds), fechas[0] if fechas else "", fechas[-1] if fechas else ""])
            if not ds:
                res.amarillas.update({(len(res.filas) - 1, j) for j in range(5)})
        res.filas.append(["", NO_CORRESPONDE, sum(1 for d in self.docs if d.get("clase") == NO_CORRESPONDE), "", ""])
        pen = excel.Hoja("PENDIENTES", [("Qué", 30), ("Detalle", 80)])
        for x in self.datos.get("incompletos") or []:
            pen.filas.append(["Día con más de una página",
                              f"{x['dia']} {x['tipo']}: se tomaron {x['tomados']} de {x['total']}. En Quipux ponga ese "
                              "día en Desde y Hasta y vuelva a leer."])
        for d in self.docs:
            if d.get("error"):
                pen.filas.append([f"No se bajó {d.get('numero') or d['id']}", d["error"]])
        info = excel.Hoja("DATOS", [("Dato", 26), ("Valor", 70)], filas=[
            ["Persona", self.persona], ["Unidad", self.unidad], ["Leído hasta", self.datos.get("leido", "")],
            ["Enviados leídos", len(self.docs)], ["Corresponden a la unidad", n],
            ["Hecho", dt.datetime.now().strftime("%Y-%m-%d %H:%M")]])
        return excel.guardar([res, ind, noc, pen, info], ruta)


# ------------------------------------------------------------------ ayudas
def bloques_mensuales(desde: dt.date, hasta: dt.date) -> list[tuple[dt.date, dt.date]]:
    """Del más viejo al más nuevo, un mes calendario por bloque (así «leído hasta» sirve para seguir otro día)."""
    out = []
    a = dt.date(desde.year, desde.month, 1)
    while a <= hasta:
        sig = dt.date(a.year + (a.month == 12), a.month % 12 + 1, 1)
        out.append((max(a, desde), min(sig - dt.timedelta(days=1), hasta)))
        a = sig
    return out


def texto_pdf(ruta: Path, hojas: int = 3) -> str:
    """El texto de las primeras hojas (los PDF de Quipux traen texto; sin OCR)."""
    try:
        import pymupdf
        with pymupdf.open(str(ruta)) as pdf:
            return "\n".join(pdf[i].get_text() for i in range(min(hojas, len(pdf))))[:8000]
    except Exception:  # noqa: BLE001
        return ""


# ------------------------------------------------------------------ trabajos en segundo plano (t = Trabajador)
def conectar(t, con):
    """Espera a que la persona entre a Quipux. `con` es la Conexion o una función que la da (el navegador se abre
    en segundo plano para que la ventana no se congele)."""
    if callable(con):
        con = con()

    def aviso(texto):
        if t is not None:
            t.avisar(0, 1, texto)
    con.esperar_entrada(aviso, parado=lambda: bool(t is not None and getattr(t, "parar", False)))
    return con


def quipux_de(t, con):
    from .bandeja import Quipux
    con = conectar(t, con)
    return Quipux(con.sesion.tab, con.url, parado=lambda: bool(t is not None and getattr(t, "parar", False)))


def trabajo_leer(t, proyecto: Proyecto, con) -> dict:
    q = quipux_de(t, con)
    r = proyecto.leer_enviados(q, t)
    r["clases"] = proyecto.clasificar()
    return r


def trabajo_descargar(t, proyecto: Proyecto, con, incluir_dudosos: bool = True) -> dict:
    q = quipux_de(t, con)
    return proyecto.descargar(q, t, incluir_dudosos)


def trabajo_armar(t, proyecto: Proyecto) -> dict:
    if t is not None:
        t.avisar(0, 1, "Armando carpetas y Excel…")
    return proyecto.armar()


def trabajo_revisar(t, raiz: str, unidad: str, persona: str = "") -> dict:
    from .revisar import Revision
    cuadro = cargar_cuadro()
    rev = Revision(cuadro, unidad, Path(raiz), Clasificador(cuadro, unidad, ruta_aprendido()))
    rev.revisar(t)
    docs = Proyecto(persona).docs if persona and persona in personas() else None
    nombre = rutas.nombre_archivo_seguro(f"REVISION CARPETAS - {persona or Path(raiz).name}", 80)
    ruta = rutas.carpeta_trabajo() / "revisiones" / f"{nombre} {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    xlsx = rev.excel(ruta, docs)
    return {"revision": rev, "excel": xlsx, "faltan": len(rev.faltan_de_quipux(docs)) if docs else None}


def trabajo_copia(t, rev, destino: str) -> dict:
    return rev.copia_ordenada(Path(destino), t)

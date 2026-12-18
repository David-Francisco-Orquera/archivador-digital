"""Revision y correccion manual de un lote (Fase 6), sin interfaz.

Opera sobre <lote>/lote.json y los PDF buscables de <lote>/_trabajo/:
- corregir tipo / numero / fecha de un documento,
- unir un documento con el siguiente,
- dividir un documento en una pagina,
- pasar una pagina al documento anterior o al siguiente.
Tras cada operacion se regeneran los PDF afectados con su nombre correcto
(documentos/ si esta revisado u OK, revision_manual/ si sigue pendiente),
se reescriben indice.xlsx y lote.json, y la correccion se guarda en SQLite
(datos/correcciones.sqlite, dentro de la carpeta de la app) para mejorar
las reglas en el futuro. Los PDF originales nunca se tocan.

Se puede revisar MIENTRAS el lote se sigue analizando (lote.json "en_curso"): guardar() y
recargar() releen lote.json con CANDADO_LOTE y suman los documentos nuevos (salida/lote.py).
Retomar al dia siguiente (pedido de David 2026-12-08): el ultimo lote y el ultimo documento
mirado se guardan en datos/revision_reciente.json (guardarPosicion / posicionGuardada).
"""
from __future__ import annotations

import datetime as _dt
import json
import re
import sqlite3
import uuid
from pathlib import Path

import pymupdf as fitz

from extraccion.metadatos import ExtractorMetadatos, aprenderTipo, construirNombreArchivo
from salida.indice_excel import escribirIndice
from salida.lote import (CANDADO_LOTE, CARPETA_OK, CARPETA_REVISION, confianzaGlobal, escribirLote,
                         exportarDocumento, juntarLote, leerLote)
from salida.pdf_capa_texto import nombreUnico
from segmentacion.segmentador import textoPaginas
from utilidades.comunes import resolver_ruta

TIPOS = ["Oficio", "Memorando", "Informe", "Acta", "Circular", "Otro"]
_PLACEHOLDERS = {"SIN_NUMERO", "SIN_FECHA", ""}


class ErrorRevision(ValueError):
    """Operacion no valida (se muestra tal cual al usuario)."""


# ---------------------------------------------------------------- SQLite
def rutaBaseCorrecciones() -> Path:
    return resolver_ruta("datos") / "correcciones.sqlite"


def _conexion(ruta: Path | None = None) -> sqlite3.Connection:
    ruta = ruta or rutaBaseCorrecciones()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(ruta))
    con.execute("""CREATE TABLE IF NOT EXISTS correcciones (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        momento TEXT NOT NULL,
        lote TEXT NOT NULL,
        pdf_origen TEXT,
        paginas TEXT,
        accion TEXT NOT NULL,          -- corregir / unir / dividir / mover_pagina
        campo TEXT,                    -- tipo / numero / fecha (si accion = corregir)
        valor_anterior TEXT,
        valor_nuevo TEXT,
        texto_encabezado TEXT          -- primeras lineas OCR: sirve para crear reglas nuevas
    )""")
    return con


def correccionesGuardadas(ruta: Path | None = None) -> list[dict]:
    con = _conexion(ruta)
    try:
        con.row_factory = sqlite3.Row
        return [dict(r) for r in con.execute("SELECT * FROM correcciones ORDER BY id")]
    finally:
        con.close()


# ---------------------------------------------------------------- validaciones
def validarFecha(texto: str) -> str | None:
    """'' -> None (SIN_FECHA). Acepta AAAA-MM-DD o DD/MM/AAAA; la fecha debe existir."""
    texto = (texto or "").strip()
    if texto in _PLACEHOLDERS:
        return None
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", texto)
    if m:
        a, me, d = map(int, m.groups())
    else:
        m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", texto)
        if not m:
            raise ErrorRevision("La fecha debe escribirse como AAAA-MM-DD (por ejemplo 2021-04-20) "
                                "o DD/MM/AAAA, o dejarse vacía.")
        d, me, a = map(int, m.groups())
    try:
        return _dt.date(a, me, d).isoformat()
    except ValueError:
        raise ErrorRevision(f"La fecha {texto} no existe en el calendario.") from None


class LoteRevision:
    """Carga un lote y aplica correcciones sobre el."""

    def __init__(self, carpeta: str | Path, ruta_bd: Path | None = None):
        self.carpeta = Path(carpeta)
        self.ruta_bd = ruta_bd
        with CANDADO_LOTE:
            self.datos = leerLote(self.carpeta)
        self.datos.setdefault("documentos", [])
        for d in self.datos["documentos"]:
            d.setdefault("id", uuid.uuid4().hex)
        # ids ya vistos: lo que el analisis agregue despues se reconoce como nuevo
        self._conocidos: set[str] = {x["id"] for x in self.datos["documentos"]} | {
            q["id"] for q in self.datos.get("paginas_quitadas", []) if q.get("id")}
        self._textos: dict[str, list[str]] = {}
        self._extractor: ExtractorMetadatos | None = None
        self.tipo_aprendido: str | None = None

    # ------------------------------------------------------------ consultas
    @property
    def documentos(self) -> list[dict]:
        return self.datos["documentos"]

    def indice(self, doc_id: str) -> int:
        for i, d in enumerate(self.documentos):
            if d["id"] == doc_id:
                return i
        raise ErrorRevision("El documento ya no existe en el lote.")

    def doc(self, doc_id: str) -> dict:
        return self.documentos[self.indice(doc_id)]

    @property
    def enCurso(self) -> bool:
        """True mientras el lote se sigue analizando (van llegando documentos)."""
        return bool(self.datos.get("en_curso"))

    def conteo(self) -> dict:
        docs = self.documentos
        return {"total": len(docs),
                "revisados": sum(d["estado"] == "revisado" for d in docs),
                "pendientes": sum(d["estado"] == "pendiente" for d in docs),
                "ok": sum(d["estado"] == "OK" for d in docs),
                "pdf_listos": self.datos.get("pdf_listos"), "pdf_total": self.datos.get("pdf_total")}

    def siguienteSinRevisar(self, desde_id: str | None = None, solo_dudas: bool = False) -> str | None:
        """El siguiente documento que aun no se reviso, despues de `desde_id` (vuelve al
        principio si hace falta). solo_dudas=True: solo los pendientes (naranja)."""
        docs = self.documentos
        if not docs:
            return None
        try:
            inicio = self.indice(desde_id) + 1 if desde_id else 0
        except ErrorRevision:
            inicio = 0

        def falta(d):
            return d["estado"] == "pendiente" if solo_dudas else d["estado"] != "revisado"
        for k in range(len(docs)):
            d = docs[(inicio + k) % len(docs)]
            if falta(d) and d["id"] != desde_id:
                return d["id"]
        return None

    def recargar(self) -> int:
        """Suma los documentos que el analisis termino desde la ultima vez. Devuelve cuantos."""
        with CANDADO_LOTE:
            try:
                en_archivo = leerLote(self.carpeta)
            except (OSError, ValueError):
                return 0
            return juntarLote(self.datos, en_archivo, self._conocidos)

    def rutaDocumento(self, d: dict) -> Path:
        return self.carpeta / d["carpeta"] / d["archivo"]

    def rutaBuscable(self, d: dict) -> Path:
        return self.carpeta / d["pdf_buscable"]

    def textoPagina(self, d: dict, pagina: int) -> str:
        """Texto OCR de una pagina (indice 0-based del PDF de origen)."""
        clave = d["pdf_buscable"]
        if clave not in self._textos:
            ruta = self.rutaBuscable(d)
            ruta_json = ruta.with_name(ruta.stem + "_resultados.json")
            with open(ruta_json, encoding="utf-8") as fh:
                paginas = json.load(fh)["paginas"]
            self._textos[clave] = [p.get("texto", "") for p in paginas]
        textos = self._textos[clave]
        return textos[pagina] if 0 <= pagina < len(textos) else ""

    # ------------------------------------------------------------ operaciones
    def corregir(self, doc_id: str, tipo: str, numero: str, fecha: str) -> dict:
        """Guarda los datos que escribio la persona y marca el documento como revisado."""
        d = self.doc(doc_id)
        tipo = (tipo or "").strip() or "Otro"
        numero = re.sub(r"\s+", "", numero or "")
        fecha_ok = validarFecha(fecha)
        nuevos = {"tipo": tipo, "numero": numero or "SIN_NUMERO", "fecha": fecha_ok or "SIN_FECHA"}
        for campo, valor in nuevos.items():
            if d[campo] != valor:
                self._registrar("corregir", d, campo, d[campo], valor)
        # aprender el tipo si la persona lo escribio o confirmo uno dudoso
        self.tipo_aprendido = None
        if tipo != "Otro" and (tipo != d["tipo"] or d.get("confianza_tipo") in ("baja", "")):
            if aprenderTipo(tipo, self.textoPagina(d, d["paginas_lista"][0])):
                self.tipo_aprendido = tipo
                self._extractor = None  # que el proximo documento use lo aprendido
        d.update(nuevos)
        d.update(estado="revisado", motivos=[], confianza="revisado",
                 confianza_tipo="revisado", confianza_numero="revisado", confianza_fecha="revisado")
        self._regenerar(d)
        self.guardar()
        return d

    def unirConSiguiente(self, doc_id: str) -> dict:
        i = self.indice(doc_id)
        if i + 1 >= len(self.documentos):
            raise ErrorRevision("No hay un documento siguiente para unir.")
        return self.unirCon(doc_id, self.documentos[i + 1]["id"])

    def unirCon(self, doc_id: str, otro_id: str) -> dict:
        """Une `otro` al final de `doc`, esté donde esté en la lista y venga del PDF que
        venga (David 2026-12-18). Del mismo PDF se juntan las hojas; de otro PDF quedan
        como «anexos» del documento y se pueden volver a separar."""
        if doc_id == otro_id:
            raise ErrorRevision("Elija otro documento para unir.")
        d, otro = self.doc(doc_id), self.doc(otro_id)
        self._registrar("unir", d, None, f"{d['paginas']} + {otro['paginas']}", otro["archivo"])
        if d["pdf_buscable"] == otro["pdf_buscable"]:
            # se respeta el orden que ya tenian las paginas (pudo ordenarse por numeracion)
            d["paginas_lista"] = d["paginas_lista"] + [p for p in otro["paginas_lista"]
                                                       if p not in d["paginas_lista"]]
        else:
            d.setdefault("anexos", []).append({
                k: otro[k] for k in ("pdf_buscable", "pdf_origen", "paginas_lista",
                                     "tipo", "numero", "fecha")})
        for a in otro.get("anexos", []):
            if a["pdf_buscable"] == d["pdf_buscable"]:
                d["paginas_lista"] += [p for p in a["paginas_lista"] if p not in d["paginas_lista"]]
            else:
                d.setdefault("anexos", []).append(a)
        self._borrarArchivo(otro)
        del self.documentos[self.indice(otro_id)]
        self._marcarPendienteSiOk(d, "documento unido: confirme los datos")
        self._regenerar(d)
        self.guardar()
        return d

    def separarAnexos(self, doc_id: str) -> list[dict]:
        """Deshace lo unido de otros PDF: cada parte vuelve a ser un documento pendiente,
        justo después de este."""
        i = self.indice(doc_id)
        d = self.documentos[i]
        anexos = d.pop("anexos", [])
        if not anexos:
            raise ErrorRevision("Este documento no tiene páginas unidas de otro PDF.")
        self._registrar("separar", d, None, d["paginas"], f"{len(anexos)} parte(s)")
        nuevos = []
        for a in anexos:
            n = self._docNuevoDesdePaginas(a, a["paginas_lista"])
            n.update(tipo=a.get("tipo") or n["tipo"], numero=a.get("numero") or n["numero"],
                     fecha=a.get("fecha") or n["fecha"])
            n["motivos"] = ["documento separado de una unión: confirme los datos"]
            nuevos.append(n)
        self._marcarPendienteSiOk(d, "se separó lo unido de otro PDF: confirme los datos")
        self._regenerar(d)
        for k, n in enumerate(nuevos, start=1):
            self.documentos.insert(i + k, n)
            self._regenerar(n)
        self.guardar()
        return nuevos

    def dividir(self, doc_id: str, pagina: int) -> tuple[dict, dict]:
        """La pagina indicada (0-based del origen) pasa a ser la primera de un
        documento nuevo; sus datos se proponen leyendo esa pagina."""
        i = self.indice(doc_id)
        d = self.documentos[i]
        if pagina not in d["paginas_lista"] or pagina == d["paginas_lista"][0]:
            raise ErrorRevision("Elija una página que no sea la primera del documento.")
        corte = d["paginas_lista"].index(pagina)  # posicion en el documento, no numero de pagina
        antes, despues = d["paginas_lista"][:corte], d["paginas_lista"][corte:]
        self._registrar("dividir", d, None, d["paginas"], f"desde la pagina {pagina + 1}")
        d["paginas_lista"] = antes
        self._marcarPendienteSiOk(d, "documento dividido: confirme los datos")
        nuevo = self._docNuevoDesdePaginas(d, despues)
        self.documentos.insert(i + 1, nuevo)
        self._regenerar(d)
        self._regenerar(nuevo)
        self.guardar()
        return d, nuevo

    def moverPagina(self, doc_id: str, pagina: int, hacia: str) -> dict:
        """hacia = 'anterior' | 'siguiente' (documento vecino del mismo PDF)."""
        i = self.indice(doc_id)
        d = self.documentos[i]
        j = i - 1 if hacia == "anterior" else i + 1
        if not 0 <= j < len(self.documentos):
            raise ErrorRevision(f"No hay documento {hacia}.")
        destino = self.documentos[j]
        if destino["pdf_buscable"] != d["pdf_buscable"]:
            raise ErrorRevision("El documento vecino viene de otro PDF de origen.")
        if pagina not in d["paginas_lista"]:
            raise ErrorRevision("Esa página no pertenece al documento.")
        if len(d["paginas_lista"]) == 1:
            raise ErrorRevision("El documento tiene una sola página: use «Unir» en su lugar.")
        self._registrar("mover_pagina", d, None, str(pagina + 1), destino["archivo"])
        d["paginas_lista"] = [p for p in d["paginas_lista"] if p != pagina]
        # al anterior va al final; al siguiente, al principio
        if hacia == "anterior":
            destino["paginas_lista"] = destino["paginas_lista"] + [pagina]
        else:
            destino["paginas_lista"] = [pagina] + destino["paginas_lista"]
        for x in (d, destino):
            self._marcarPendienteSiOk(x, "se movieron páginas: confirme los datos")
            self._regenerar(x)
        self.guardar()
        return destino

    def moverDentro(self, doc_id: str, pagina: int, paso: int) -> dict:
        """Cambia el orden de una pagina dentro del documento (paso -1 = antes, +1 = despues)."""
        d = self.doc(doc_id)
        lista = d["paginas_lista"]
        if pagina not in lista:
            raise ErrorRevision("Esa página no pertenece al documento.")
        i = lista.index(pagina)
        j = i + paso
        if not 0 <= j < len(lista):
            raise ErrorRevision("La página ya está " + ("al principio." if paso < 0 else "al final."))
        lista[i], lista[j] = lista[j], lista[i]
        self._registrar("ordenar", d, None, textoPaginas([p for p in lista]), f"pagina {pagina + 1} "
                        + ("antes" if paso < 0 else "despues"))
        self._marcarPendienteSiOk(d, "se cambió el orden de las páginas: confirme los datos")
        self._regenerar(d)
        self.guardar()
        return d

    # ------------------------------------------------------------ paginas quitadas
    @property
    def quitadas(self) -> list[dict]:
        return self.datos.setdefault("paginas_quitadas", [])

    def quitadasDe(self, d: dict) -> list[dict]:
        """Paginas quitadas (y no restauradas) del mismo PDF de origen que `d`."""
        return [q for q in self.quitadas
                if q.get("pdf_buscable") == d["pdf_buscable"] and q.get("estado") == "quitada"]

    def quitarPagina(self, doc_id: str, pagina: int, motivo: str = "quitada en Revisión") -> dict:
        """Saca una pagina (p.ej. repetida) del documento. No se borra del PDF de
        trabajo: queda en la lista de paginas quitadas y se puede restaurar."""
        d = self.doc(doc_id)
        if pagina not in d["paginas_lista"]:
            raise ErrorRevision("Esa página no pertenece al documento.")
        if len(d["paginas_lista"]) == 1:
            raise ErrorRevision("Es la única página del documento: use «Quitar el documento».")
        self._registrar("quitar_pagina", d, None, str(pagina + 1), motivo)
        d["paginas_lista"] = [p for p in d["paginas_lista"] if p != pagina]
        self.quitadas.append({"id": self._nuevoId(), "pdf_origen": d["pdf_origen"],
                              "pdf_buscable": d["pdf_buscable"], "pagina": pagina, "igual_a": pagina, "similitud": 0,
                              "confianza": "manual", "estado": "quitada", "motivo": motivo})
        d["motivos"] = [m for m in d["motivos"] if f"la página {pagina + 1} parece repetida" not in m]
        d.setdefault("notas", []).append(f"se quitó la página {pagina + 1} en Revisión")
        self._regenerar(d)
        self.guardar()
        return d

    def quitarDocumento(self, doc_id: str, motivo: str = "documento repetido, quitado en Revisión"
                        ) -> None:
        """Quita un documento entero (p.ej. repetido de otro PDF). Sus paginas
        quedan en la lista de quitadas: se pueden restaurar en otro documento."""
        i = self.indice(doc_id)
        d = self.documentos[i]
        self._registrar("quitar_documento", d, None, d["paginas"], motivo)
        for parte in [d] + d.get("anexos", []):
            for p in parte["paginas_lista"]:
                self.quitadas.append({"id": self._nuevoId(), "pdf_origen": parte["pdf_origen"],
                                      "pdf_buscable": parte["pdf_buscable"], "pagina": p, "igual_a": p,
                                      "similitud": 0, "confianza": "manual",
                                      "estado": "quitada", "motivo": motivo})
        self._borrarArchivo(d)
        del self.documentos[i]
        self.guardar()

    def restaurarPagina(self, doc_id: str, pagina: int) -> dict:
        """Vuelve a poner en el documento una pagina quitada (de su mismo PDF)."""
        d = self.doc(doc_id)
        entrada = next((q for q in self.quitadasDe(d) if q["pagina"] == pagina), None)
        if entrada is None:
            raise ErrorRevision("Esa página no está entre las quitadas de este PDF.")
        lista = d["paginas_lista"]
        # junto a la pagina de la que era copia, o en su lugar segun el numero de pagina
        if entrada.get("igual_a") in lista and entrada["igual_a"] != pagina:
            pos = lista.index(entrada["igual_a"]) + 1
        else:
            pos = next((k for k, p in enumerate(lista) if p > pagina), len(lista))
        lista.insert(pos, pagina)
        entrada["estado"] = "restaurada"
        self._registrar("restaurar_pagina", d, None, str(pagina + 1), d["archivo"])
        self._marcarPendienteSiOk(d, f"se restauró la página {pagina + 1}: confirme el orden")
        self._regenerar(d)
        self.guardar()
        return d

    # ------------------------------------------------------------ internos
    def _nuevoId(self) -> str:
        i = uuid.uuid4().hex
        self._conocidos.add(i)
        return i

    def _docNuevoDesdePaginas(self, base: dict, paginas: list[int]) -> dict:
        if self._extractor is None:
            self._extractor = ExtractorMetadatos()
        m = self._extractor.extraerMetadatos(self.textoPagina(base, paginas[0]),
                                             texto_final=self.textoPagina(base, paginas[-1]))
        motivos = list(m["motivos"]) + ["documento creado al dividir: confirme los datos"]
        return {
            "id": self._nuevoId(), "archivo": "", "carpeta": CARPETA_REVISION,
            "tipo": m["tipo"]["valor"] or "Otro", "numero": m["numero"]["valor"] or "SIN_NUMERO",
            "fecha": m["fecha"]["valor"] or "SIN_FECHA", "pdf_origen": base["pdf_origen"],
            "paginas": "", "paginas_lista": paginas, "confianza": confianzaGlobal(m),
            "estado": "pendiente", "motivos": motivos,
            "confianza_tipo": m["tipo"]["confianza"] if m["tipo"]["valor"] else "",
            "confianza_numero": m["numero"]["confianza"] if m["numero"]["valor"] else "",
            "confianza_fecha": m["fecha"]["confianza"] if m["fecha"]["valor"] else "",
            "fragmento_numero": m["numero"].get("fragmento", ""),
            "fragmento_fecha": m["fecha"].get("fragmento", ""),
            "pdf_buscable": base["pdf_buscable"], "senales_inicio": [],
        }

    @staticmethod
    def _marcarPendienteSiOk(d: dict, motivo: str) -> None:
        if d["estado"] in ("OK", "revisado"):
            d["estado"] = "pendiente"
        if motivo not in d["motivos"]:
            d["motivos"].append(motivo)

    def _borrarArchivo(self, d: dict) -> None:
        """Borra SOLO el PDF que este programa genero para ese documento."""
        if d.get("archivo"):
            ruta = self.rutaDocumento(d)
            if ruta.exists() and ruta.resolve().is_relative_to(self.carpeta.resolve()):
                ruta.unlink()

    def _regenerar(self, d: dict) -> None:
        """Vuelve a crear el PDF del documento con el nombre que le corresponde."""
        self._borrarArchivo(d)
        meta = {k: {"valor": None if d[k] in _PLACEHOLDERS else d[k]} for k in ("tipo", "numero", "fecha")}
        if meta["tipo"]["valor"] == "Otro":
            meta["tipo"]["valor"] = None
        sub = CARPETA_OK if d["estado"] in ("OK", "revisado") else CARPETA_REVISION
        destino = nombreUnico(self.carpeta / sub, construirNombreArchivo(meta)[:-4], ".pdf")
        doc = fitz.open(str(self.rutaBuscable(d)))
        otros = [(fitz.open(str(self.rutaBuscable(a))), a["paginas_lista"])
                 for a in d.get("anexos", [])]
        try:
            exportarDocumento(doc, d["paginas_lista"], destino, meta, d["pdf_origen"], otros)
        finally:
            doc.close()
            for o, _ in otros:
                o.close()
        paginas = textoPaginas(d["paginas_lista"])
        for a in d.get("anexos", []):
            paginas += f" + {a['pdf_origen']} ({textoPaginas(a['paginas_lista'])})"
        d.update(archivo=destino.name, carpeta=sub, paginas=paginas)

    def _registrar(self, accion: str, d: dict, campo, anterior, nuevo) -> None:
        texto = self.textoPagina(d, d["paginas_lista"][0]) if d.get("paginas_lista") else ""
        encabezado = "\n".join([x for x in texto.splitlines() if x.strip()][:15])
        con = _conexion(self.ruta_bd)
        try:
            con.execute(
                "INSERT INTO correcciones (momento, lote, pdf_origen, paginas, accion, campo, "
                "valor_anterior, valor_nuevo, texto_encabezado) VALUES (?,?,?,?,?,?,?,?,?)",
                (_dt.datetime.now().isoformat(timespec="seconds"), self.carpeta.name,
                 d.get("pdf_origen"), d.get("paginas"), accion, campo,
                 None if anterior is None else str(anterior),
                 None if nuevo is None else str(nuevo), encabezado))
            con.commit()
        finally:
            con.close()

    def guardar(self) -> None:
        """Reescribe lote.json e indice.xlsx con el estado actual (sumando antes lo que el
        analisis haya agregado mientras tanto, para no borrarlo)."""
        with CANDADO_LOTE:
            self._guardar()

    def _guardar(self) -> None:
        try:
            juntarLote(self.datos, leerLote(self.carpeta), self._conocidos)
        except (OSError, ValueError):
            pass
        docs = self.documentos
        resumen = dict(self.datos.get("resumen", {}))
        resumen.update({
            "Documentos generados": len(docs),
            "Documentos OK": sum(d["estado"] == "OK" for d in docs),
            "Documentos revisados": sum(d["estado"] == "revisado" for d in docs),
            "Documentos para revisión": sum(d["estado"] == "pendiente" for d in docs),
            "Páginas repetidas quitadas": sum(q.get("estado") == "quitada" for q in self.quitadas),
            "Última revisión": f"{_dt.datetime.now():%Y-%m-%d %H:%M:%S}",
        })
        self.datos["resumen"] = resumen
        escribirLote(self.carpeta, self.datos)
        try:
            escribirIndice(self.carpeta / "indice.xlsx", docs, self.datos.get("errores", []), resumen,
                           [q for q in self.quitadas if q.get("estado") == "quitada"])
        except PermissionError:
            raise ErrorRevision("El cambio se guardó, pero no se pudo actualizar indice.xlsx porque "
                                "está abierto en Excel. Ciérrelo y pulse «Actualizar índice».") from None


# ---------------------------------------------------------------- retomar al dia siguiente
def rutaPosicion() -> Path:
    return resolver_ruta("datos") / "revision_reciente.json"


def _leerPosiciones(ruta: Path | None = None) -> dict:
    try:
        return json.loads((ruta or rutaPosicion()).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardarPosicion(carpeta_lote: str | Path, doc_id: str | None, ruta: Path | None = None) -> None:
    """Recuerda el lote y el documento que se esta mirando (para «Continuar donde me quedé»)."""
    ruta = ruta or rutaPosicion()
    datos = _leerPosiciones(ruta)
    clave = str(Path(carpeta_lote))
    datos["ultimo_lote"] = clave
    pos = datos.setdefault("posiciones", {})
    if doc_id:
        pos[clave] = {"doc_id": doc_id, "momento": _dt.datetime.now().isoformat(timespec="seconds")}
    while len(pos) > 200:   # que no crezca sin fin
        pos.pop(next(iter(pos)))
    try:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        tmp = ruta.with_suffix(".tmp")
        tmp.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
        tmp.replace(ruta)
    except OSError:
        pass


def posicionGuardada(carpeta_lote: str | Path | None = None, ruta: Path | None = None
                     ) -> tuple[Path | None, str | None]:
    """(carpeta del lote, id del ultimo documento mirado). Sin carpeta: el ultimo lote abierto.
    Devuelve (None, None) si ese lote ya no existe."""
    datos = _leerPosiciones(ruta)
    clave = str(Path(carpeta_lote)) if carpeta_lote else datos.get("ultimo_lote")
    if not clave or not (Path(clave) / "lote.json").exists():
        return None, None
    return Path(clave), (datos.get("posiciones", {}).get(clave) or {}).get("doc_id")

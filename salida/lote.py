"""Procesamiento por lote (Fase 4): de uno o varios PDFs a documentos sueltos.

Para cada PDF de entrada:
1. OCR completo (Fase 1) -> PDF buscable de trabajo en <lote>/_trabajo/,
2. segmentacion (Fase 3) con los metadatos de cada documento (Fase 2),
   antes y despues: paginas repetidas y orden de paginas (segmentacion/ordenador.py),
3. un PDF por documento, cortado del PDF buscable (no se repite el OCR):
     <lote>/documentos/        -> documentos sin dudas
     <lote>/revision_manual/   -> documentos con algun dato dudoso o faltante
Al final: <lote>/indice.xlsx, <lote>/lote.json (para la pantalla de revision)
y <lote>/log.txt. Un archivo que falla se registra y se sigue con el resto.
Los PDFs originales nunca se modifican.

REVISAR MIENTRAS SE ANALIZA (pedido de David 2026-12-08): lote.json existe desde el
principio ("en_curso": true) y cada PDF terminado agrega ahi sus documentos (con un "id"
unico), asi la pantalla Revision puede ir corrigiendo nombres sin esperar al lote entero.
La pantalla y este proceso escriben el mismo lote.json: los dos lo hacen con CANDADO_LOTE,
releyendo el archivo y sumando solo lo suyo (ver juntarLote), nunca pisando lo del otro.
"""
from __future__ import annotations

import datetime as _dt
import json
import logging
import threading
import uuid
from pathlib import Path
from typing import Callable

import pymupdf as fitz

from extraccion.metadatos import NIVEL_ORDEN, construirNombreArchivo
from ocr.procesador import CanceladoPorUsuario, procesarDocumento
from salida.indice_excel import escribirIndice
from salida.pdf_capa_texto import nombreUnico, sanearNombre
from segmentacion.ordenador import (HuellasImagen, calcularHuellas, cargarReglasOrden,
                                    detectarRepetidas, reordenarDocumentos)
from segmentacion.segmentador import Segmentador, segmentarResultadosOcr, textoPaginas
from utilidades.comunes import resolver_ruta

CARPETA_OK = "documentos"
CARPETA_REVISION = "revision_manual"
CARPETA_TRABAJO = "_trabajo"
ARCHIVO_LOTE = "lote.json"
# un solo escritor a la vez de lote.json (el lote y la pantalla Revision son hilos del mismo programa)
CANDADO_LOTE = threading.RLock()


def leerLote(carpeta: Path) -> dict:
    with open(Path(carpeta) / ARCHIVO_LOTE, encoding="utf-8") as fh:
        return json.load(fh)


def escribirLote(carpeta: Path, datos: dict) -> None:
    """Escribe lote.json de golpe (temporal + reemplazo: nunca queda a medias)."""
    temporal = Path(carpeta) / (ARCHIVO_LOTE + ".tmp")
    with open(temporal, "w", encoding="utf-8") as fh:
        json.dump(datos, fh, ensure_ascii=False, indent=2)
    temporal.replace(Path(carpeta) / ARCHIVO_LOTE)


def juntarLote(datos: dict, en_archivo: dict, conocidos: set[str]) -> int:
    """Suma a `datos` (lo que tiene la pantalla) lo que el analisis agrego a `en_archivo`
    desde la ultima vez: documentos y paginas quitadas con un id que `conocidos` no tiene.
    Los datos propios del analisis (archivos, errores, si sigue en curso) se toman del archivo.
    Devuelve cuantos documentos nuevos se sumaron."""
    nuevos = 0
    for clave in ("documentos", "paginas_quitadas"):
        destino = datos.setdefault(clave, [])
        for x in en_archivo.get(clave, []):
            i = x.get("id")
            if i and i not in conocidos:
                destino.append(x)
                conocidos.add(i)
                nuevos += clave == "documentos"
    for clave in ("archivos", "errores", "en_curso", "pdf_total", "pdf_listos"):
        if clave in en_archivo:
            datos[clave] = en_archivo[clave]
    resumen = datos.setdefault("resumen", {})
    for clave in ("PDF recibidos", "PDF con error", "Fin", "Inicio", "Lote"):
        if clave in en_archivo.get("resumen", {}):
            resumen[clave] = en_archivo["resumen"][clave]
    return nuevos


def _publicar(carpeta: Path, nuevas: list[dict], quitadas: list[dict], estado: dict | None,
              error: dict | None = None) -> None:
    """Un PDF termino: sus documentos quedan disponibles en lote.json para revisarlos ya."""
    with CANDADO_LOTE:
        datos = leerLote(carpeta)
        datos.setdefault("documentos", []).extend(
            {k: v for k, v in f.items() if k != "_palabras"} for f in nuevas)
        datos.setdefault("paginas_quitadas", []).extend(quitadas)
        if estado:
            datos.setdefault("archivos", []).append(estado)
        if error:
            datos.setdefault("errores", []).append(error)
        datos["pdf_listos"] = len(datos.get("archivos", []))
        escribirLote(carpeta, datos)


def listarPdfs(entradas: list[str | Path], sin_generados: bool = True) -> list[Path]:
    """Expande carpetas (incluye subcarpetas) y devuelve los PDF sin repetir,
    en orden alfabetico por carpeta. Dentro de una carpeta se saltan las que armó el programa
    (ENTREGA_…, …_QUIPUX, cuarentenas…) y el informe/índices: no son expediente (David
    2026-12-30). Un PDF elegido uno por uno siempre entra."""
    from salida.generados import esGenerado
    vistos, salida = set(), []
    for e in entradas:
        p = Path(e)
        candidatos = sorted(x for x in p.rglob("*") if x.suffix.lower() == ".pdf"
                            and not (sin_generados and esGenerado(x, p))) \
            if p.is_dir() else [p]
        for c in candidatos:
            clave = str(c.resolve()).lower()
            if clave not in vistos:
                vistos.add(clave)
                salida.append(c)
    return salida


def confianzaGlobal(metadatos: dict) -> str:
    """La confianza del documento es la del dato mas debil (tipo, numero, fecha)."""
    niveles = []
    for clave in ("tipo", "numero", "fecha"):
        dato = metadatos[clave]
        niveles.append(dato["confianza"] if dato["valor"] else "baja")
    return min(niveles, key=lambda n: NIVEL_ORDEN[n])


def crearCarpetaLote(nombre: str | None, config: dict) -> Path:
    base = resolver_ruta(config.get("salida", {}).get("carpeta", "salida"))
    nombre = sanearNombre(nombre or f"lote_{_dt.datetime.now():%Y-%m-%d_%H%M%S}", 60)
    carpeta, n = base / nombre, 2
    while carpeta.exists():  # nunca se mezcla ni se sobrescribe un lote anterior
        carpeta, n = base / f"{nombre}_({n})", n + 1
    for sub in (CARPETA_OK, CARPETA_REVISION, CARPETA_TRABAJO):
        (carpeta / sub).mkdir(parents=True, exist_ok=True)
    return carpeta


def exportarDocumento(doc_buscable: "fitz.Document", paginas: list[int], destino: Path,
                      metadatos: dict, pdf_origen: str, extras=()) -> None:
    """Copia las paginas (0-based) del PDF buscable a un PDF nuevo. `extras`: pares
    (otro PDF buscable, paginas) que van despues, para un documento unido con otro PDF."""
    nuevo = fitz.open()
    try:
        for i in paginas:
            nuevo.insert_pdf(doc_buscable, from_page=i, to_page=i)
        for otro, pags in extras:
            for i in pags:
                nuevo.insert_pdf(otro, from_page=i, to_page=i)
        tipo = metadatos["tipo"]["valor"] or "Otro"
        numero = metadatos["numero"]["valor"] or "SIN_NUMERO"
        fecha = metadatos["fecha"]["valor"] or "SIN_FECHA"
        nuevo.set_metadata({
            "title": f"{tipo} {numero}",
            "subject": f"Fecha: {fecha}. Origen: {pdf_origen}, paginas {paginas[0] + 1}-{paginas[-1] + 1}",
            "keywords": f"{tipo}, {numero}, {fecha}",
            "creator": "Archivador Digital Portable",
        })
        nuevo.save(str(destino), garbage=3, deflate=True)
    finally:
        nuevo.close()


def filaIndice(archivo: Path, carpeta: str, metadatos: dict, pdf_origen: str,
               paginas: list[int], motivos: list[str]) -> dict:
    return {
        "id": uuid.uuid4().hex,
        "archivo": archivo.name, "carpeta": carpeta,
        "tipo": metadatos["tipo"]["valor"] or "Otro",
        "numero": metadatos["numero"]["valor"] or "SIN_NUMERO",
        "fecha": metadatos["fecha"]["valor"] or "SIN_FECHA",
        "pdf_origen": pdf_origen, "paginas": textoPaginas(paginas),
        "paginas_lista": paginas,
        "confianza": confianzaGlobal(metadatos),
        "estado": "pendiente" if motivos else "OK",
        "motivos": motivos,
        "confianza_tipo": metadatos["tipo"]["confianza"] if metadatos["tipo"]["valor"] else "",
        "confianza_numero": metadatos["numero"]["confianza"] if metadatos["numero"]["valor"] else "",
        "confianza_fecha": metadatos["fecha"]["confianza"] if metadatos["fecha"]["valor"] else "",
        "fragmento_numero": metadatos["numero"].get("fragmento", ""),
        "fragmento_fecha": metadatos["fecha"].get("fragmento", ""),
    }


def procesarLote(entradas: list[str | Path], config: dict, nombre_lote: str | None = None,
                 log: logging.Logger | None = None,
                 progreso: Callable[[dict], None] | None = None,
                 cancelado: Callable[[], bool] | None = None) -> dict:
    """Procesa todos los PDF y devuelve el resumen del lote.

    progreso(evento): evento = {"archivo", "n_archivo", "total_archivos",
    "pagina", "total_paginas", "estado"} (para la barra de la interfaz).
    """
    log = log or logging.getLogger("archivador")
    pdfs = listarPdfs(entradas)
    carpeta = crearCarpetaLote(nombre_lote, config)
    manejador = logging.FileHandler(carpeta / "log.txt", encoding="utf-8")
    manejador.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s",
                                             datefmt="%Y-%m-%d %H:%M:%S"))
    manejador.setLevel(logging.INFO)
    log.addHandler(manejador)
    segmentador = Segmentador()
    reglas_orden = cargarReglasOrden()
    filas: list[dict] = []
    quitadas: list[dict] = []
    errores: list[dict] = []
    estados: list[dict] = []
    inicio = _dt.datetime.now()
    try:
        log.info("Lote %s: %d PDF(s)", carpeta.name, len(pdfs))
        with CANDADO_LOTE:
            escribirLote(carpeta, {
                "resumen": {"Lote": carpeta.name, "Inicio": f"{inicio:%Y-%m-%d %H:%M:%S}",
                            "PDF recibidos": len(pdfs)},
                "archivos": [], "documentos": [], "errores": [], "paginas_quitadas": [],
                "en_curso": True, "pdf_total": len(pdfs), "pdf_listos": 0})
        comparar = reglas_orden["repetidas"].get("comparar_entre_pdfs", True)
        for n, pdf in enumerate(pdfs, start=1):
            aviso = lambda estado, pag=0, tot=0: progreso and progreso({  # noqa: E731
                "archivo": pdf.name, "n_archivo": n, "total_archivos": len(pdfs),
                "pagina": pag, "total_paginas": tot, "estado": estado, "carpeta": str(carpeta)})
            if cancelado and cancelado():
                estados.append({"archivo": pdf.name, "estado": "cancelado"})
                _publicar(carpeta, [], [], estados[-1])
                continue
            aviso("procesando")
            try:
                nuevas, sin_repetidas = _procesarUnPdf(
                    pdf, carpeta, config, log, segmentador,
                    lambda p, t: aviso("procesando", p, t), cancelado, reglas_orden)
            except CanceladoPorUsuario:
                log.warning("%s: cancelado por el usuario", pdf.name)
                estados.append({"archivo": pdf.name, "estado": "cancelado"})
                _publicar(carpeta, [], [], estados[-1])
                aviso("cancelado")
                continue
            except Exception as e:
                msg = f"{type(e).__name__}: {e}"
                log.error("%s: ERROR, se omite y se sigue con el resto (%s)", pdf.name, msg)
                errores.append({"archivo": str(pdf), "error": msg})
                estados.append({"archivo": pdf.name, "estado": "error", "error": msg})
                _publicar(carpeta, [], [], estados[-1], errores[-1])
                aviso("error")
                continue
            desde = len(filas)
            filas.extend(nuevas)
            quitadas.extend(sin_repetidas)
            if comparar:   # antes de publicarlos: nadie los esta revisando todavia
                marcarRepetidosEntrePdfs(carpeta, filas, reglas_orden, log, desde=desde)
            estado = "requiere revisión" if any(f["estado"] != "OK" for f in nuevas) else "terminado"
            estados.append({"archivo": pdf.name, "estado": estado, "documentos": len(nuevas)})
            _publicar(carpeta, nuevas, sin_repetidas, estados[-1])
            aviso(estado)

        with CANDADO_LOTE:
            # lo que hay en lote.json ya puede traer correcciones hechas mientras se analizaba
            datos = leerLote(carpeta)
            docs = datos.get("documentos", [])
            quitadas_finales = [q for q in datos.get("paginas_quitadas", []) if q.get("estado") == "quitada"]
            resumen = {
                "Lote": carpeta.name,
                "Inicio": f"{inicio:%Y-%m-%d %H:%M:%S}",
                "Fin": f"{_dt.datetime.now():%Y-%m-%d %H:%M:%S}",
                "PDF recibidos": len(pdfs),
                "PDF con error": len(errores),
                "Documentos generados": len(docs),
                "Documentos OK": sum(f["estado"] == "OK" for f in docs),
                "Documentos para revisión": sum(f["estado"] == "pendiente" for f in docs),
                "Páginas repetidas quitadas": len(quitadas_finales),
            }
            if any(f["estado"] == "revisado" for f in docs):
                resumen["Documentos revisados"] = sum(f["estado"] == "revisado" for f in docs)
            datos.update(resumen=resumen, archivos=estados, errores=errores, en_curso=False,
                         pdf_listos=len(estados))
            try:
                escribirIndice(carpeta / "indice.xlsx", docs, errores, resumen, quitadas_finales)
            except PermissionError:
                log.warning("indice.xlsx está abierto en Excel: no se actualizó (ciérrelo y pulse "
                            "«Actualizar índice» en Revisar nombres)")
            escribirLote(carpeta, datos)
        log.info("Lote terminado: %d documento(s), %d para revision, %d PDF con error. Carpeta: %s",
                 resumen["Documentos generados"], resumen["Documentos para revisión"],
                 len(errores), carpeta)
        return {"carpeta": carpeta, "resumen": resumen, "archivos": estados,
                "documentos": docs, "errores": errores, "paginas_quitadas": quitadas_finales}
    finally:
        log.removeHandler(manejador)
        manejador.close()


def _procesarUnPdf(pdf: Path, carpeta: Path, config: dict, log, segmentador: Segmentador,
                   progreso_paginas, cancelado, reglas_orden: dict | None = None
                   ) -> tuple[list[dict], list[dict]]:
    if not pdf.exists():
        raise FileNotFoundError(f"no existe {pdf}")
    reglas_orden = reglas_orden or cargarReglasOrden()
    log.info("=== %s ===", pdf.name)
    trabajo = carpeta / CARPETA_TRABAJO
    base = sanearNombre(pdf.stem, 80)
    buscable = nombreUnico(trabajo, base + "_ocr", ".pdf")
    from ocr.memoria_ocr import rutaCache
    from salida.escaneado import CacheOcr
    try:
        cache = CacheOcr(rutaCache()) if config.get("ocr_dentro_del_pdf", True) else None
    except OSError:
        cache = None
    paginas = procesarDocumento(pdf, buscable, config, log,
                                progreso=progreso_paginas, cancelado=cancelado, cache=cache)
    datos_paginas = [p.a_dict() for p in paginas]
    with open(buscable.with_name(buscable.stem + "_resultados.json"), "w", encoding="utf-8") as fh:
        json.dump({"archivo_origen": str(pdf), "pdf_buscable": buscable.name,
                   "paginas": datos_paginas}, fh, ensure_ascii=False, indent=2)
    textos = [r.get("texto", "") for r in datos_paginas]
    baja = {r["pagina_origen"] for r in datos_paginas if r.get("baja_confianza")}
    filas, quitadas = [], []
    doc_buscable = fitz.open(str(buscable))
    try:
        # --- paginas repetidas (antes de separar: una copia no debe abrir otro documento)
        huellas = calcularHuellas(textos, segmentador, reglas_orden)
        repetidas = detectarRepetidas(huellas, reglas_orden, HuellasImagen(doc_buscable))
        quitar = {r.pagina: r for r in repetidas if r.confianza == "alta"} \
            if reglas_orden["repetidas"].get("quitar_automaticamente", True) else {}
        documentos, _ = segmentarResultadosOcr(datos_paginas, segmentador, omitir=set(quitar))
        # --- orden de las paginas (numero Quipux, numeracion, firma)
        cambiados = reordenarDocumentos(documentos, huellas, reglas_orden)
        for d in documentos:
            if id(d) in cambiados:
                _actualizarDatos(d, textos, segmentador.extractor, baja)
        donde = {p: d for d in documentos for p in d.paginas}
        for r in repetidas:
            if r.pagina in quitar:
                d = donde.get(r.igual_a)
                if d:
                    d.notas.append(f"se quitó la página {r.pagina + 1} por ser copia de la página "
                                   f"{r.igual_a + 1} (texto igual en un {r.similitud:.0%})")
                quitadas.append(dict(r.a_dict(), id=uuid.uuid4().hex, pdf_origen=pdf.name, estado="quitada",
                                     pdf_buscable=f"{CARPETA_TRABAJO}/{buscable.name}",
                                     motivo="copia detectada automáticamente (confianza alta)"))
                log.info("  pag %d: repetida de la pag %d (similitud %.0f%%): se quita",
                         r.pagina + 1, r.igual_a + 1, r.similitud * 100)
            elif r.pagina in donde:
                donde[r.pagina].motivos.append(
                    f"la página {r.pagina + 1} parece repetida de la página {r.igual_a + 1} (texto "
                    f"igual en un {r.similitud:.0%}): si sobra, use «Quitar la página»")
        for d in documentos:
            d.requiere_revision = bool(d.motivos)
            sub = CARPETA_REVISION if d.requiere_revision else CARPETA_OK
            nombre = construirNombreArchivo(d.metadatos)[:-4]  # sin ".pdf"
            destino = nombreUnico(carpeta / sub, nombre, ".pdf")
            exportarDocumento(doc_buscable, d.paginas, destino, d.metadatos, pdf.name)
            fila = filaIndice(destino, sub, d.metadatos, pdf.name, d.paginas, d.motivos)
            fila["pdf_buscable"] = f"{CARPETA_TRABAJO}/{buscable.name}"
            fila["senales_inicio"] = d.senales_inicio
            fila["notas"] = d.notas
            fila["_palabras"] = frozenset().union(*(huellas[p].palabras for p in d.paginas))
            filas.append(fila)
            log.info("  pags %-8s -> %s/%s%s", fila["paginas"], sub, destino.name,
                     ("  [" + "; ".join(d.motivos) + "]") if d.motivos else "")
            for n in d.notas:
                log.info("      %s", n)
    finally:
        doc_buscable.close()
    return filas, quitadas


def _actualizarDatos(d, textos: list[str], extractor, baja: set[int]) -> None:
    """Tras mover paginas: vuelve a leer tipo/numero/fecha (primera y ultima
    pagina) y rehace los motivos, conservando los que no vienen de los datos."""
    anteriores = set(d.metadatos.get("motivos", []))
    otros = [m for m in d.motivos if m not in anteriores
             and not m.startswith("OCR de baja confianza")]
    d.metadatos = extractor.extraerMetadatos(textos[d.paginas[0]], texto_final=textos[d.paginas[-1]])
    malas = [str(p + 1) for p in d.paginas if p in baja]
    d.motivos = list(d.metadatos["motivos"]) + otros + (
        ["OCR de baja confianza en pagina(s) " + ", ".join(malas)] if malas else [])


def marcarRepetidosEntrePdfs(carpeta: Path, filas: list[dict], reglas: dict, log,
                             desde: int = 0) -> None:
    """Un documento casi identico a otro de OTRO PDF del lote queda para revision
    (no se quita nada: puede ser una copia con otro sello de recibido).
    `desde`: solo se revisan las filas desde esa posicion (las del PDF recien terminado)."""
    from segmentacion.ordenador import _jaccard
    minimo = 2 * int(reglas["repetidas"]["min_palabras"])
    umbral = float(reglas["repetidas"]["similitud_alta"])
    for j, b in enumerate(filas):
        if j < desde:
            continue
        pb = b.get("_palabras") or frozenset()
        if len(pb) < minimo:
            continue
        for a in filas[:j]:
            pa = a.get("_palabras") or frozenset()
            if a["pdf_buscable"] == b["pdf_buscable"] or len(pa) < minimo:
                continue
            if min(len(pa), len(pb)) / max(len(pa), len(pb)) < 0.8:
                continue
            sim = _jaccard(pa, pb)
            if sim < umbral:
                continue
            b["motivos"].append(f"parece el mismo documento que «{a['archivo']}» (de {a['pdf_origen']}, "
                                f"texto igual en un {sim:.0%}): si sobra, use «Quitar el documento»")
            b["estado"] = "pendiente"
            if b["carpeta"] != CARPETA_REVISION:
                nuevo = nombreUnico(carpeta / CARPETA_REVISION, Path(b["archivo"]).stem, ".pdf")
                (carpeta / b["carpeta"] / b["archivo"]).replace(nuevo)
                b.update(carpeta=CARPETA_REVISION, archivo=nuevo.name)
            log.info("  %s parece repetido de %s (%.0f%%): para revision", b["archivo"], a["archivo"],
                     sim * 100)
            break

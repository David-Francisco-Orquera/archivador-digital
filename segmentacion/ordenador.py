"""Paginas repetidas y orden de las paginas (despues del OCR).

Dos tareas, con reglas editables en `config/reglas/orden_y_repetidas.json`:

1. Paginas repetidas (la misma hoja escaneada dos veces): se comparan el
   texto OCR (palabras), los numeros que aparecen (montos, cedulas, fechas,
   numeros Quipux) y una huella pequeña de la imagen.
     - confianza ALTA  -> la copia se quita (se conserva la primera) y queda
       anotada en lote.json / hoja "Paginas quitadas" del indice; se puede
       restaurar desde la pantalla Revision.
     - confianza MEDIA -> no se quita; el documento queda para revision.

2. Orden de las paginas de cada documento:
     - numero Quipux: una pagina cuyo encabezado repite el numero de OTRO
       documento del mismo PDF se pasa a ese documento;
     - numeracion ("Pagina 3 de 4", "3/4"): se ordenan por ella;
     - contexto: la pagina con la despedida/firma de un oficio va al final
       de las paginas de ese oficio.
   Lo de confianza alta se aplica y se anota en `notas`; lo de confianza
   media se aplica pero el documento queda para revision; lo de confianza
   baja NO se aplica: solo se avisa en los motivos.

Nada se borra del PDF de trabajo ni del original: solo cambia que paginas
van en cada PDF de salida y en que orden.
"""
from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import dataclass

import numpy as np

from extraccion.metadatos import _Lineas, _normalizar
from utilidades.comunes import resolver_ruta

REGLAS_DEFECTO = {
    "repetidas": {"activado": True, "quitar_automaticamente": True, "min_palabras": 25,
                  "similitud_alta": 0.85, "similitud_media": 0.75,
                  "max_diferencia_numeros_alta": 0.15, "max_diferencia_numeros_media": 0.3,
                  "max_distancia_imagen_alta": 0.15, "max_distancia_imagen_media": 0.3,
                  "comparar_entre_pdfs": True},
    "orden": {"activado": True, "por_numero_quipux": True, "por_numeracion_de_pagina": True,
              "por_contexto_firma": True},
    "frases_cierre": [r"^\W{0,3}Atentamente", r"^\W{0,3}Cordialmente",
                      r"Documento firmado electr[oó]nicamente", r"Firmado electr[oó]nicamente por"],
}


def cargarReglasOrden(nombre: str = "orden_y_repetidas.json") -> dict:
    """Reglas con valores por defecto (si el archivo falta o le faltan claves)."""
    reglas = json.loads(json.dumps(REGLAS_DEFECTO))
    ruta = resolver_ruta("config/reglas") / nombre
    if ruta.exists():
        try:
            with open(ruta, "r", encoding="utf-8-sig") as fh:
                datos = json.load(fh)
        except (OSError, ValueError):
            return reglas  # un archivo dañado no debe impedir procesar
        for clave, valor in datos.items():
            if isinstance(valor, dict) and isinstance(reglas.get(clave), dict):
                reglas[clave].update(valor)
            elif clave != "notas":
                reglas[clave] = valor
    return reglas


# ------------------------------------------------------------------ texto
def _sinTildes(texto: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", texto.lower())
                   if not unicodedata.combining(c))


def palabrasDe(texto: str) -> list[str]:
    return re.findall(r"[a-z0-9]{2,}", _sinTildes(_normalizar(texto)))


def claveQuipux(numero: str | None) -> str | None:
    """Clave tolerante a errores de OCR en el prefijo: 'IMI-OC-2021-01135-M' y
    'MI-OC-2021-01135-M' dan la misma clave '2021-1135-M'."""
    if not numero:
        return None
    grupos = re.findall(r"\d+", numero)
    if len(grupos) < 2:
        return re.sub(r"\W", "", numero.upper()) or None
    sufijo = re.search(r"[-_–—\s]([A-Z]{1,2})\s*$", numero.upper())
    return f"{grupos[-2]}-{int(grupos[-1])}" + (f"-{sufijo.group(1)}" if sufijo else "")


def _jaccard(a: frozenset, b: frozenset) -> float:
    if not a and not b:
        return 1.0
    return len(a & b) / len(a | b)


@dataclass
class HuellaPagina:
    indice: int
    palabras: frozenset
    n_palabras: int
    numeros: frozenset            # palabras con digitos (montos, cedulas, fechas, numeros)
    encabezado: frozenset         # palabras de las primeras lineas (destinatario incluido)
    quipux: str | None            # clave del numero propio que trae el encabezado
    quipux_valor: str | None
    numeracion: tuple[int, int] | None
    bloques: int                  # PARA:, Señor, De mi consideracion... cerca del encabezado
    cierre: bool                  # despedida o firma ("Atentamente", firma electronica)


_CITA = re.compile(r"mediante|atenci[oó]n|referencia|seg[uú]n|alcance|respuesta|dispuesto|adjunt",
                   re.IGNORECASE)


def _encabezadoQuipux(extractor, texto: str, lineas: _Lineas) -> str | None:
    """Numero propio SOLO si la pagina empieza como las de Quipux: 'Oficio Nro. X'
    al inicio de una de las primeras lineas y 'Lugar, fecha' justo debajo.
    Asi no cuentan los numeros citados en el cuerpo ('Mediante memorando Nro. X')."""
    num = extractor.extraerNumero(texto, lineas)
    n = num.get("linea")
    if not num["valor"] or not num.get("con_etiqueta") or n is None or n > 8:
        return None
    no_vacias = [l.strip() for _, _, l in lineas.items if l.strip()]
    linea = no_vacias[n] if n < len(no_vacias) else ""
    etiqueta = extractor._etiqueta.search(linea)
    if not etiqueta or etiqueta.start() > 25 or _CITA.search(linea):
        return None
    if not any(extractor._fecha_lugar.search(l) for l in no_vacias[n + 1:n + 4]):
        return None
    return num["valor"]


def calcularHuellas(textos: list[str], segmentador, reglas: dict) -> list[HuellaPagina]:
    extractor = segmentador.extractor
    cierres = [re.compile(x, re.IGNORECASE | re.MULTILINE) for x in reglas.get("frases_cierre", [])]
    textos = [_normalizar(t or "") for t in textos]
    listas = [palabrasDe(t) for t in textos]
    # las palabras del membrete y del pie (estan en muchas paginas) no sirven para
    # decidir si dos paginas son la misma hoja: se ignoran al comparar
    frecuencia: dict[str, int] = {}
    for pal in listas:
        for w in set(pal):
            frecuencia[w] = frecuencia.get(w, 0) + 1
    limite = max(3, 0.3 * len(textos))
    comunes = {w for w, k in frecuencia.items() if k > limite}
    huellas = []
    for i, texto in enumerate(textos):
        pal = [w for w in listas[i] if w not in comunes]
        no_vacias = [l for l in texto.splitlines() if l.strip()]
        valor = None
        bloques = 0
        if len(texto.strip()) >= 25:
            lineas = _Lineas(texto)
            fin = extractor.finEncabezado(lineas)
            valor = _encabezadoQuipux(extractor, texto, lineas)
            for _, n, linea in lineas.items:
                if n > fin + 6:
                    break
                s = linea.strip()
                if s and any(b.match(s) for b in segmentador._bloques):
                    bloques += 1
        huellas.append(HuellaPagina(
            indice=i, palabras=frozenset(pal), n_palabras=len(set(pal)),
            numeros=frozenset(p for p in pal if len(p) >= 3 and any(c.isdigit() for c in p)),
            encabezado=frozenset(palabrasDe(" ".join(no_vacias[:12]))),
            quipux=claveQuipux(valor), quipux_valor=valor,
            numeracion=segmentador.numeracionPagina(texto) if texto.strip() else None,
            bloques=bloques, cierre=any(c.search(texto) for c in cierres)))
    return huellas


# ------------------------------------------------------------------ imagen
class HuellasImagen:
    """Huella de 256 bits de cada pagina (diferencias de brillo en 16x17),
    calculada solo cuando hace falta y guardada en memoria."""

    def __init__(self, doc_pdf):
        self.doc = doc_pdf
        self._cache: dict[int, np.ndarray | None] = {}

    def huella(self, i: int) -> np.ndarray | None:
        if i not in self._cache:
            try:
                import cv2
                import pymupdf as fitz
                pagina = self.doc[i]
                escala = 120 / max(pagina.rect.width, pagina.rect.height, 1)
                pix = pagina.get_pixmap(matrix=fitz.Matrix(escala, escala),
                                        colorspace=fitz.csGRAY, alpha=False)
                img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.stride)
                img = cv2.resize(img[:, :pix.width], (17, 16), interpolation=cv2.INTER_AREA)
                self._cache[i] = (img[:, 1:] > img[:, :-1]).ravel()
            except Exception:  # noqa: BLE001 - sin imagen se decide solo por el texto
                self._cache[i] = None
        return self._cache[i]

    def distancia(self, a: int, b: int) -> float | None:
        ha, hb = self.huella(a), self.huella(b)
        if ha is None or hb is None:
            return None
        return float(np.mean(ha != hb))


# ------------------------------------------------------------------ repetidas
@dataclass
class Repetida:
    pagina: int          # 0-based, la copia
    igual_a: int         # 0-based, la pagina que se conserva
    similitud: float
    distancia_imagen: float | None
    confianza: str       # alta | media

    def a_dict(self) -> dict:
        return {"pagina": self.pagina, "igual_a": self.igual_a,
                "similitud": round(self.similitud, 3),
                "distancia_imagen": None if self.distancia_imagen is None
                else round(self.distancia_imagen, 3),
                "confianza": self.confianza}


def compararPaginas(a: HuellaPagina, b: HuellaPagina, reglas: dict,
                    imagenes: HuellasImagen | None = None) -> tuple[str | None, float, float | None]:
    """(confianza | None, similitud de texto, distancia de imagen)."""
    r = reglas["repetidas"]
    minimo = int(r["min_palabras"])
    if a.n_palabras < minimo or b.n_palabras < minimo:
        return None, 0.0, None
    if min(a.n_palabras, b.n_palabras) / max(a.n_palabras, b.n_palabras) < 0.6:
        return None, 0.0, None
    if a.quipux and b.quipux and a.quipux != b.quipux:
        return None, 0.0, None  # numeros Quipux distintos: documentos distintos
    if a.numeracion and b.numeracion and a.numeracion != b.numeracion:
        return None, 0.0, None  # "pagina 2 de 3" y "pagina 3 de 3"
    sim = _jaccard(a.palabras, b.palabras)
    if sim < float(r["similitud_media"]):
        return None, sim, None
    total_num = len(a.numeros | b.numeros)
    dif_num = len(a.numeros ^ b.numeros) / total_num if total_num else 0.0
    if dif_num > float(r["max_diferencia_numeros_media"]):
        return None, sim, None  # mismo formulario con otros montos / cedulas / fechas
    dist = imagenes.distancia(a.indice, b.indice) if imagenes else None
    if dist is not None and dist > float(r["max_distancia_imagen_media"]):
        return None, sim, dist
    if dist is None:
        imagen_ok = sim >= 0.95
    else:  # otro escaneo de la misma hoja puede moverse un poco: texto casi identico basta
        imagen_ok = dist <= float(r["max_distancia_imagen_alta"]) or sim >= 0.95
    alta = sim >= float(r["similitud_alta"]) \
        and dif_num <= float(r["max_diferencia_numeros_alta"]) and imagen_ok
    # dos copias de un oficio para destinatarios distintos: no es la misma hoja
    if alta and a.bloques and b.bloques and _jaccard(a.encabezado, b.encabezado) < 0.85:
        alta = False
    return ("alta" if alta else "media"), sim, dist


def detectarRepetidas(huellas: list[HuellaPagina], reglas: dict,
                      imagenes: HuellasImagen | None = None) -> list[Repetida]:
    """Cada pagina se compara con las ANTERIORES; se queda con la mejor coincidencia.
    La pagina que se conserva siempre es la primera aparicion."""
    r = reglas["repetidas"]
    if not r.get("activado", True):
        return []
    candidatas = [h for h in huellas if h.n_palabras >= int(r["min_palabras"])]
    encontradas: dict[int, Repetida] = {}
    for j, b in enumerate(candidatas):
        mejor = None
        for a in candidatas[:j]:
            conf, sim, dist = compararPaginas(a, b, reglas, imagenes)
            if conf is None:
                continue
            original = encontradas[a.indice].igual_a if a.indice in encontradas \
                and encontradas[a.indice].confianza == "alta" else a.indice
            clave = (conf == "alta", sim)
            if mejor is None or clave > (mejor.confianza == "alta", mejor.similitud):
                mejor = Repetida(b.indice, original, sim, dist, conf)
        if mejor:
            encontradas[b.indice] = mejor
    return sorted(encontradas.values(), key=lambda x: x.pagina)


# ------------------------------------------------------------------ orden
def _mover(lista: list[int], pagina: int, posicion: int) -> None:
    lista.remove(pagina)
    lista.insert(min(posicion, len(lista)), pagina)


def reordenarDocumentos(documentos: list, huellas: list[HuellaPagina], reglas: dict) -> set[int]:
    """Reordena en el sitio las paginas de los documentos (objetos Documento
    de segmentador). Devuelve los id() de los documentos que cambiaron; los
    que se quedan sin paginas se eliminan de la lista."""
    o = reglas["orden"]
    cambiados: set[int] = set()
    if not o.get("activado", True):
        return cambiados

    def nota(d, texto, conf):
        if conf == "alta":
            d.notas.append(texto)
        elif conf == "media":
            d.notas.append(texto)
            d.motivos.append(texto + " (confirme el orden)")
        else:
            d.motivos.append(texto)

    # 1. paginas con el numero Quipux de OTRO documento del mismo PDF
    if o.get("por_numero_quipux", True):
        dueno: dict[str, object] = {}
        for d in documentos:
            clave = claveQuipux(d.metadatos["numero"]["valor"])
            if clave and clave not in dueno:
                dueno[clave] = d
        for d in list(documentos):
            propia = claveQuipux(d.metadatos["numero"]["valor"])
            for pos, p in enumerate(list(d.paginas)):
                h = huellas[p]
                if not h.quipux or h.quipux == propia or h.bloques:
                    continue
                if pos == 0 and len(d.paginas) > 1:
                    continue  # la primera pagina define el documento
                destino = dueno.get(h.quipux)
                if destino is None or destino is d:
                    continue
                if h.numeracion and any(huellas[q].numeracion == h.numeracion
                                        for q in destino.paginas):
                    nota(d, f"la página {p + 1} parece del documento {h.quipux_valor}, pero ese "
                            f"documento ya tiene una página «{h.numeracion[0]} de {h.numeracion[1]}»: "
                            "puede ser otra copia", "baja")
                    continue
                conf = "alta" if h.numeracion and h.numeracion[0] > 1 else "media"
                d.paginas.remove(p)
                # sin numeracion: despues de la ultima pagina de ese mismo oficio
                ultimo = max((k for k, q in enumerate(destino.paginas)
                              if k == 0 or huellas[q].quipux == h.quipux), default=0)
                destino.paginas.insert(ultimo + 1, p)
                nota(destino, f"la página {p + 1} tiene el número {h.quipux_valor} de este documento "
                              "y estaba en otro lugar: se movió aquí", conf)
                cambiados.update({id(d), id(destino)})

    # 2. numeracion "Pagina k de N"
    if o.get("por_numeracion_de_pagina", True):
        for d in documentos:
            grupos: dict[int, list[tuple[int, int, int]]] = {}
            for pos, p in enumerate(d.paginas):
                num = huellas[p].numeracion
                if num:
                    grupos.setdefault(num[1], []).append((pos, p, num[0]))
            for total, items in grupos.items():
                if len(items) < 2:
                    continue
                ks = [k for _, _, k in items]
                if len(set(ks)) != len(ks):
                    repetidos = sorted({k for k in ks if ks.count(k) > 1})
                    nota(d, "hay más de una página con la numeración "
                         + ", ".join(f"«{k} de {total}»" for k in repetidos)
                         + ": puede haber una página repetida o de otra copia", "baja")
                    continue
                if ks == sorted(ks):
                    continue
                posiciones = [pos for pos, _, _ in items]
                for pos, (_, p, _) in zip(posiciones, sorted(items, key=lambda x: x[2])):
                    d.paginas[pos] = p
                nota(d, f"páginas ordenadas por su numeración «k de {total}»", "alta")
                cambiados.add(id(d))

    # 3. contexto: la despedida / firma del oficio va despues de sus otras paginas
    if o.get("por_contexto_firma", True):
        for d in documentos:
            clave = claveQuipux(d.metadatos["numero"]["valor"])
            if not clave or any(huellas[p].numeracion for p in d.paginas):
                continue
            cuerpo = [pos for pos, p in enumerate(d.paginas) if pos == 0 or huellas[p].quipux == clave]
            cierres = [pos for pos in cuerpo if huellas[d.paginas[pos]].cierre]
            if len(cuerpo) < 2 or len(cierres) != 1 or cierres[0] == cuerpo[-1]:
                continue
            if cierres[0] == 0:
                nota(d, "la primera página ya tiene la despedida o firma pero hay más páginas con el "
                        "mismo número: revise si sobran o están desordenadas", "baja")
                continue
            p = d.paginas[cierres[0]]
            _mover(d.paginas, p, cuerpo[-1])
            nota(d, f"la página {p + 1} tiene la despedida/firma: se pasó después de las demás "
                    "páginas del mismo oficio", "media")
            cambiados.add(id(d))

    vacios = [k for k, d in enumerate(documentos) if not d.paginas]
    for k in reversed(vacios):
        del documentos[k]
    return cambiados

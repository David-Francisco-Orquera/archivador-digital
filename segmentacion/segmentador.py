"""Segmentacion (Fase 3): detectar donde empieza cada documento en un PDF grande.

Trabaja sobre el texto por pagina que produce la Fase 1 (no repite el OCR).
Cada pagina recibe un puntaje de "inicio de documento" sumando señales
definidas en `config/reglas/segmentacion.json`:
- tipo + numero en el encabezado ("Oficio Nro. X"), fecha con lugar,
- bloques de destinatario (PARA:, ASUNTO:, Señor, De mi consideracion...),
- numeracion de pagina ("Pagina 1 de 3" suma; "Pagina 2 de 3" resta),
- el mismo numero que el documento en curso (encabezado repetido de Quipux) resta,
- pagina en blanco resta (se adjunta a la anterior).

Las paginas sin encabezado (anexos, planillas, recortes) quedan pegadas al
documento anterior. Toda decision dudosa queda marcada con su motivo.
"""
from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field

from extraccion.metadatos import ExtractorMetadatos, _Lineas, _normalizar
from utilidades.comunes import resolver_ruta


def cargarReglasSegmentacion(nombre: str = "segmentacion.json") -> dict:
    with open(resolver_ruta("config/reglas") / nombre, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


@dataclass
class EvaluacionPagina:
    pagina: int                      # indice 0-based en el PDF de origen
    puntaje: int = 0
    senales: list[str] = field(default_factory=list)
    inicio: bool = False
    dudoso: bool = False


@dataclass
class Documento:
    paginas: list[int]               # indices 0-based en el PDF de origen
    metadatos: dict
    puntaje_inicio: int
    senales_inicio: list[str]
    requiere_revision: bool
    motivos: list[str]
    notas: list[str] = field(default_factory=list)   # informativas (no piden revision)

    @property
    def rango(self) -> str:
        """Paginas en formato humano (1-based): '3-5', '7' o '3, 5-6, 4' si se reordenaron."""
        return textoPaginas(self.paginas)

    def a_dict(self) -> dict:
        d = asdict(self)
        d["rango"] = self.rango
        return d


def textoPaginas(paginas: list[int]) -> str:
    """[2, 3, 4] -> '3-5'; [6] -> '7'; [0, 2, 1] -> '1, 3, 2' (orden real del documento).
    Los tramos seguidos en orden creciente se abrevian con guion."""
    if not paginas:
        return ""
    tramos, ini = [], paginas[0]
    for a, b in zip(paginas, paginas[1:] + [None]):
        if b is None or b != a + 1:
            tramos.append(f"{ini + 1}-{a + 1}" if a != ini else str(a + 1))
            ini = b
    return ", ".join(tramos)


class Segmentador:
    def __init__(self, reglas: dict | None = None, extractor: ExtractorMetadatos | None = None):
        self.reglas = reglas or cargarReglasSegmentacion()
        self.extractor = extractor or ExtractorMetadatos()
        self.p = self.reglas["puntos"]
        self._bloques = [re.compile(x, re.IGNORECASE) for x in self.reglas["bloques_destinatario"]]
        self._numeracion = [re.compile(x, re.IGNORECASE | re.MULTILINE)
                            for x in self.reglas["numeracion_paginas"]]

    # ------------------------------------------------------------------
    def numeracionPagina(self, texto: str) -> tuple[int, int] | None:
        """Devuelve (pagina, total) si la pagina dice 'Pagina k de N' o similar."""
        for patron in self._numeracion:
            for m in patron.finditer(texto):
                k, n = int(m.group(1)), int(m.group(2))
                if 1 <= k <= n <= 500:
                    return k, n
        return None

    def evaluarPagina(self, indice: int, texto: str, metadatos: dict,
                      numero_en_curso: str | None) -> EvaluacionPagina:
        ev = EvaluacionPagina(pagina=indice)
        texto = _normalizar(texto)
        p = self.p

        def sumar(puntos: int, motivo: str):
            ev.puntaje += puntos
            ev.senales.append(f"{motivo} ({puntos:+d})")

        if len(texto.strip()) < int(self.reglas.get("min_caracteres_pagina_con_contenido", 25)):
            sumar(p["pagina_en_blanco"], "pagina en blanco o casi vacia")
            return ev

        lineas = _Lineas(texto)
        fin = self.extractor.finEncabezado(lineas)
        tipo, numero, fecha = metadatos["tipo"], metadatos["numero"], metadatos["fecha"]
        # los anexos (planillas, facturas...) tienen tipo pero no abren documento
        es_anexo = self.extractor.tipos.get(tipo["valor"] or "", {}).get("anexo", False)
        tipo_enc = tipo["valor"] and not tipo.get("inferido") and not es_anexo \
            and tipo["linea"] is not None and tipo["linea"] < fin
        num_enc = numero["valor"] and numero.get("con_etiqueta") and numero["linea"] is not None \
            and numero["linea"] < fin
        if tipo_enc and num_enc:
            sumar(p["tipo_y_numero_en_encabezado"], f"encabezado '{tipo['fragmento'][:60]}'")
        elif tipo_enc:
            sumar(p["solo_tipo_en_encabezado"], f"tipo en el encabezado '{tipo['fragmento'][:60]}'")
        elif num_enc:
            sumar(p["solo_numero_en_encabezado"], f"numero en el encabezado {numero['valor']}")
        if fecha["valor"] and fecha.get("con_lugar") and fecha["linea"] is not None \
                and fecha["linea"] < fin:
            sumar(p["fecha_con_lugar_en_encabezado"], f"lugar y fecha '{fecha['fragmento'][:50]}'")

        bloques = 0
        for _, n, linea in lineas.items:
            if n > fin + 6:  # los bloques van cerca del encabezado
                break
            s = linea.strip()
            if s and any(b.match(s) for b in self._bloques):
                bloques += 1
        bloques = min(bloques, int(p["maximo_bloques_destinatario"]))
        if bloques:
            sumar(p["bloque_destinatario"] * bloques, f"{bloques} bloque(s) de destinatario/saludo")

        num_pag = self.numeracionPagina(texto)
        if num_pag:
            k, n = num_pag
            if k == 1:
                sumar(p["pagina_1_de_n"], f"pagina 1 de {n}")
            else:
                sumar(p["pagina_k_de_n"], f"pagina {k} de {n}")

        if numero_en_curso and numero["valor"] and numero["valor"] == numero_en_curso:
            if bloques:
                ev.senales.append(f"repite el numero {numero_en_curso} pero trae destinatario: "
                                  "posible copia del mismo documento")
                ev.dudoso = True
            else:
                sumar(p["mismo_numero_que_el_documento_anterior"],
                      f"encabezado repetido del documento en curso {numero_en_curso}")
        return ev

    # ------------------------------------------------------------------
    def segmentar(self, textos: list[str], paginas_baja_confianza: set[int] | None = None,
                  omitir: set[int] | None = None
                  ) -> tuple[list[Documento], list[EvaluacionPagina]]:
        """Agrupa las paginas (en orden) en documentos. `omitir`: paginas que no
        entran en ningun documento (p.ej. repetidas quitadas automaticamente)."""
        baja = paginas_baja_confianza or set()
        omitir = omitir or set()
        umbral, umbral_dudoso = int(self.reglas["umbral_inicio"]), int(self.reglas["umbral_dudoso"])
        evaluaciones: list[EvaluacionPagina] = []
        grupos: list[list[int]] = []
        numero_en_curso = None
        for i, texto in enumerate(textos):
            if i in omitir:
                continue
            meta = self.extractor.extraerMetadatos(texto)
            ev = self.evaluarPagina(i, texto, meta, numero_en_curso)
            if not grupos:
                ev.inicio = True
                if ev.puntaje < umbral:
                    ev.dudoso = True
                    ev.senales.append("primera pagina del PDF sin encabezado claro")
            elif ev.puntaje >= umbral:
                ev.inicio = True
            elif ev.puntaje >= umbral_dudoso:
                ev.inicio = True
                ev.dudoso = True
                ev.senales.append("inicio dudoso: pocas señales")
            elif ev.dudoso:  # copia con destinatario pero sin puntaje suficiente
                ev.inicio = True
            evaluaciones.append(ev)
            if ev.inicio:
                grupos.append([i])
                numero_en_curso = meta["numero"]["valor"]
            else:
                grupos[-1].append(i)

        documentos = []
        por_pagina = {e.pagina: e for e in evaluaciones}
        for grupo in grupos:
            ev = por_pagina[grupo[0]]
            meta = self.extractor.extraerMetadatos(textos[grupo[0]], texto_final=textos[grupo[-1]])
            motivos = list(meta["motivos"])
            if ev.dudoso:
                motivos.append("el inicio del documento es dudoso: "
                               + "; ".join(s for s in ev.senales if "dudos" in s or "posible" in s
                                           or "sin encabezado" in s))
            malas = [i + 1 for i in grupo if i in baja]
            if malas:
                motivos.append("OCR de baja confianza en pagina(s) " + ", ".join(map(str, malas)))
            documentos.append(Documento(
                paginas=grupo, metadatos=meta, puntaje_inicio=ev.puntaje,
                senales_inicio=ev.senales, requiere_revision=bool(motivos), motivos=motivos))
        return documentos, evaluaciones


def segmentarResultadosOcr(resultados: list[dict], segmentador: Segmentador | None = None,
                           omitir: set[int] | None = None
                           ) -> tuple[list[Documento], list[EvaluacionPagina]]:
    """Atajo sobre la lista de paginas de la Fase 1 (dicts de ResultadoPagina)."""
    seg = segmentador or Segmentador()
    textos = [r.get("texto", "") for r in resultados]
    baja = {r["pagina_origen"] for r in resultados if r.get("baja_confianza")}
    return seg.segmentar(textos, baja, omitir)

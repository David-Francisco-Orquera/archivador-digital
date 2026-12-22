"""Extraccion de metadatos de documentos (Fase 2): tipo, numero y fecha.

Reglas editables en `config/reglas/extraccion.json` (tipos, etiquetas de
numero, formato Quipux, frases de referencia, fechas).

Garantias anti-alucinacion:
- Cada dato lleva nivel de confianza (alta/media/baja), el `fragmento` de
  texto OCR del que salio y el numero de `linea` (rastreabilidad).
- Los numeros CITADOS en el cuerpo ("en atencion al Oficio Nro. X") no se
  toman como numero propio: se guardan aparte en `referencias`.
- Si no hay dato con confianza suficiente se devuelve valor None (el llamador
  usa SIN_NUMERO / SIN_FECHA / Otro) y `requiere_revision` queda en True con
  la lista de `motivos` en español.
- La unica correccion permitida es la del sufijo Quipux mal leido por el OCR
  (p.ej. "-0" -> "-O"); queda registrada en `valor_ocr` y baja la confianza
  a "media". Se puede desactivar vaciando `normalizar_sufijo` en la config.
"""
from __future__ import annotations

import datetime as _dt
import json
import re
from pathlib import Path

from utilidades.comunes import resolver_ruta

NIVEL_ORDEN = {"baja": 1, "media": 2, "alta": 3}
_GUIONES = "-_–—"  # guion, guion bajo, raya corta y larga (OCR)


def _cargarReglas(nombre: str = "extraccion.json") -> dict:
    ruta = resolver_ruta("config/reglas") / nombre
    with open(ruta, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def rutaTiposAprendidos() -> Path:
    return resolver_ruta("config/reglas") / "tipos_aprendidos.json"


def _cargarTiposAprendidos() -> dict:
    """Tipos que el programa aprendio de las correcciones (pantalla Revision)."""
    ruta = rutaTiposAprendidos()
    if not ruta.exists():
        return {}
    try:
        with open(ruta, "r", encoding="utf-8-sig") as fh:
            return json.load(fh).get("tipos", {})
    except (OSError, ValueError):
        return {}  # un archivo dañado no debe impedir procesar


def _patronDesdeNombre(nombre: str) -> str | None:
    """'Póliza de buen uso de anticipo' -> patron que acepta mayusculas,
    falta de tildes, hasta 2 palabras intercaladas ('POLIZA DE SEGURO DE BUEN
    USO...') y hasta 3 palabras antes al inicio de la linea."""
    palabras = re.findall(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9]{2,}", nombre)
    if not palabras:
        return None
    equivalentes = {"a": "[aá]", "e": "[eé]", "i": "[ií]", "o": "[oó]", "u": "[uúü]", "n": "[nñ]"}
    sin_tildes = str.maketrans("áéíóúüñ", "aeiouun")

    def flexible(p: str) -> str:
        p = p.lower().translate(sin_tildes)
        if p in ("de", "del"):
            return "del?"  # el OCR y la redaccion alternan 'de' y 'del'
        return "".join(equivalentes.get(c, re.escape(c)) for c in p)

    return (r"^\W{0,3}(?:\w+\W+){0,3}" + r"\W+(?:\w+\W+){0,2}".join(flexible(p) for p in palabras)
            + r"\b")


def aprenderTipo(nombre: str, texto: str, lineas_titulo: int = 25) -> bool:
    """Si el tipo que escribio la persona aparece en el encabezado del
    documento, lo guarda en config/reglas/tipos_aprendidos.json para
    reconocerlo solo la proxima vez. Devuelve True si aprendio algo nuevo."""
    nombre = (nombre or "").strip()
    patron = _patronDesdeNombre(nombre)
    if not patron or nombre in ("Otro", "SIN_TIPO"):
        return False
    lineas = [l for l in _normalizar(texto).splitlines() if l.strip()][:lineas_titulo]
    if not any(re.search(patron, l, re.IGNORECASE) for l in lineas):
        return False  # lo escrito no esta en el texto: no hay nada que aprender
    ruta = rutaTiposAprendidos()
    datos = {"tipos": _cargarTiposAprendidos(),
             "notas": "Tipos aprendidos de las correcciones en la pantalla Revision. "
                      "Puede borrar una entrada si se aprendio algo equivocado."}
    actual = datos["tipos"].setdefault(nombre, {"patrones": [], "origen": "aprendido"})
    if patron in actual["patrones"]:
        return False
    actual["patrones"].append(patron)
    actual["ultimo_ejemplo"] = next(l.strip() for l in lineas if re.search(patron, l, re.IGNORECASE))
    actual["aprendido_el"] = _dt.date.today().isoformat()
    ruta.parent.mkdir(parents=True, exist_ok=True)
    temporal = ruta.with_suffix(".tmp")
    with open(temporal, "w", encoding="utf-8") as fh:
        json.dump(datos, fh, ensure_ascii=False, indent=2)
    temporal.replace(ruta)
    return True


_UNIDADES = {"un": 1, "uno": 1, "una": 1, "primero": 1, "primer": 1, "dos": 2, "tres": 3,
             "cuatro": 4, "cinco": 5, "seis": 6, "siete": 7, "ocho": 8, "nueve": 9, "diez": 10,
             "once": 11, "doce": 12, "trece": 13, "catorce": 14, "quince": 15, "dieciseis": 16,
             "diecisiete": 17, "dieciocho": 18, "diecinueve": 19, "veinte": 20, "veintiun": 21,
             "veintiuno": 21, "veintiuna": 21, "veintidos": 22, "veintitres": 23,
             "veinticuatro": 24, "veinticinco": 25, "veintiseis": 26, "veintisiete": 27,
             "veintiocho": 28, "veintinueve": 29, "treinta": 30, "cuarenta": 40,
             "cincuenta": 50, "sesenta": 60, "setenta": 70, "ochenta": 80, "noventa": 90,
             "novecientos": 900}


_SIGLAS_DEFECTO = r"(\d{1,6})(?:{SEP}[A-Z][A-Z0-9]{0,14}){1,4}{SEP}((?:19|20)\d{2})(?![A-Za-z0-9])"


def _numeroEnLetras(texto: str) -> int | None:
    """'quince' -> 15, 'treinta y uno' -> 31, 'dos mil veintiuno' -> 2021,
    'mil novecientos noventa y nueve' -> 1999, '15' -> 15. None si no entiende."""
    t = (texto or "").strip().lower()
    if t.isdigit():
        return int(t)
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        t = t.replace(a, b)
    total, actual = 0, 0
    palabras = [p for p in re.split(r"\s+", t) if p and p != "y"]
    if not palabras:
        return None
    for p in palabras:
        if p == "mil":
            total += (actual or 1) * 1000
            actual = 0
        elif p in _UNIDADES:
            actual += _UNIDADES[p]
        else:
            return None
    return total + actual


def _anioEnLetras(texto: str) -> int | None:
    """'dos mil veintiuno, en la ciudad...' -> 2021: toma el tramo inicial mas
    largo de palabras que forma un año valido."""
    palabras = (texto or "").split()
    for k in range(min(len(palabras), 6), 0, -1):
        n = _numeroEnLetras(" ".join(palabras[:k]))
        if n and 1900 <= n <= 2100:
            return n
    return None


def _normalizar(texto: str) -> str:
    """Quita espacios invisibles que rompen el matching del OCR."""
    return (texto or "").replace("\xa0", " ").replace("​", "").replace("﻿", "")


def _recorte(linea: str, centro: int = 0, max_car: int = 160) -> str:
    """Recorta `linea` en una ventana alrededor de la posicion `centro`."""
    linea = linea.strip()
    if len(linea) <= max_car:
        return linea
    ini = max(0, min(centro - max_car // 2, len(linea) - max_car))
    return ("..." if ini > 0 else "") + linea[ini: ini + max_car] + (
        "..." if ini + max_car < len(linea) else "")


class _Lineas:
    """Texto partido en lineas con su posicion y su indice entre las NO vacias
    (el OCR mete muchas lineas en blanco; contarlas falsea el encabezado)."""

    def __init__(self, texto: str):
        self.texto = texto
        self.items: list[tuple[int, int, str]] = []  # (inicio, indice_no_vacia, linea)
        pos, n = 0, 0
        for linea in texto.split("\n"):
            self.items.append((pos, n, linea))
            if linea.strip():
                n += 1
            pos += len(linea) + 1

    def en(self, posicion: int) -> tuple[int, str, int]:
        """(indice_no_vacia, linea, inicio) de la linea que contiene `posicion`."""
        anterior = self.items[0]
        for item in self.items:
            if item[0] > posicion:
                break
            anterior = item
        return anterior[1], anterior[2], anterior[0]


class ExtractorMetadatos:
    """Extractor de tipo/numero/fecha para el texto de UN documento."""

    def __init__(self, reglas: dict | None = None, anio_actual: int | None = None):
        self.reglas = reglas or _cargarReglas()
        r = self.reglas
        self.lineas_encabezado = int(r.get("lineas_encabezado", 15))
        self.limite_busqueda = int(r.get("limite_caracteres_busqueda", 6000))
        self.anio_min = int(r.get("anio_minimo", 1990))
        self.anio_max = int(anio_actual or _dt.date.today().year)

        g = f"\\s?[{_GUIONES}]\\s?"
        self._quipux = re.compile(r["numero"]["quipux"].replace("{SEP}", g))
        self._simple = re.compile(r["numero"]["simple"].replace("{SEP}", g))
        # «062-GADPRLC-2023», «001-MCO-GADPRLC-2023», «89-PSM-2022»: secuencial, siglas y año al
        # final (revisión 2026-12-22: salían SIN_NUMERO). Grupos como en simple: (secuencial)(año)
        self._siglas = re.compile(r["numero"].get("siglas", _SIGLAS_DEFECTO).replace("{SEP}", g))
        self._etiqueta = re.compile(
            r"(?<![A-Za-zÀ-ſ])(?:" + "|".join(r["etiquetas_numero"]) + r")\s*[:#.\-]?\s*",
            re.IGNORECASE)
        self._referencia = re.compile("|".join(r["mencion_referencia"]), re.IGNORECASE)
        self._normalizar_sufijo = {k.upper(): v for k, v in
                                   r["numero"].get("normalizar_sufijo", {}).items()}
        self._sufijo_a_tipo = {k.upper(): v for k, v in r["sufijo_a_tipo"].items()}
        self._prefijos = {p.upper() for p in r["numero"].get("prefijos_conocidos", [])}
        marcas = r.get("inicio_cuerpo", [])
        self._inicio_cuerpo = re.compile("|".join(marcas), re.IGNORECASE) if marcas else None

        f = r["fechas"]
        self._meses = {m.lower(): i + 1 for i, m in enumerate(f["meses"])}
        for alias, mes in f.get("meses_alias", {}).items():
            self._meses[alias.lower()] = self._meses[mes.lower()]
        meses = "|".join(sorted(self._meses, key=len, reverse=True))
        dias = "|".join(f.get("dias_semana", []))
        dia_semana = rf"(?:(?:{dias})\s*,?\s*)?" if dias else ""
        # "15 de marzo de 2020", "12 abril de 2021" (el 'de' tras el dia a veces falta)
        fecha_es = (dia_semana + r"(\d{1,2})\s*(?:ro|ero|[°º])?\s+(?:de\s+)?(" + meses
                    + r")\s+(?:del?\s+)?(\d{4}|\d\.\d{3})(?!\d)")
        self._fecha_es = re.compile(fecha_es, re.IGNORECASE)
        # "Ibarra, 15 de marzo de 2020" / "Ibarra, a 12 abril de 2021": el lugar
        # empieza con MAYUSCULA y tiene al menos 3 letras (la parte de la fecha
        # no distingue mayusculas). La coma se tolera ausente (el OCR la pierde).
        self._fecha_lugar = re.compile(
            # cada palabra del lugar va con mayuscula, salvo conectores
            # ("San Miguel de Ibarra"); asi "Daniel desde el 5 de marzo" no cuenta
            r"^\W{0,3}[A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ]{2,}"
            r"(?:[ .]+(?:de|del|la|las|los|[A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ]+)){0,4}"
            r",?\s+(?i:(?:a\s+)?" + fecha_es + ")")
        self._fecha_num = re.compile(r"(?<!\d)(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})(?!\d)")
        self._fecha_iso = re.compile(r"(?<!\d)(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?!\d)")
        self._etiqueta_fecha = re.compile(r"^\W{0,3}FECHA\b", re.IGNORECASE)
        self._fecha_dudosa = re.compile("|".join(f.get("contexto_dudoso", ["recibid"])),
                                        re.IGNORECASE)
        # fecha en letras de actas y contratos: "a los quince (15) dias del mes de
        # marzo del año dos mil veintiuno"
        self._fecha_dias_mes = re.compile(
            r"a\s+los\s+([a-záéíóúñ ]+?|\d{1,2})\s*(?:\(\s*\d{1,2}\s*\))?\s+d[ií]as?\s+(?:del\s+mes\s+)?de\s+("
            + meses + r")\s+(?:del?\s+)?(?:a[ñn]o\s+)?(\d{4}|[a-záéíóúñ ]+)(?:\s*\(\s*(\d{4})\s*\))?",
            re.IGNORECASE)
        self.lineas_finales = int(f.get("lineas_finales", 20))
        cerca = f.get("cerca_de_firma", [])
        self._cerca_firma = re.compile("|".join(cerca), re.IGNORECASE) if cerca else None

        # tipos: primero los aprendidos de las correcciones, luego el catalogo
        self.tipos = dict(_cargarTiposAprendidos())
        self.tipos.update({k: v for k, v in r["tipos"].items() if k not in self.tipos})
        self.lineas_titulo = int(r.get("lineas_titulo", self.lineas_encabezado))
        tg = r.get("titulo_generico", {})
        self._titulo = tg if tg.get("activado") else None
        self._titulo_excluir = re.compile("|".join(tg.get("excluir", [])) or "(?!)", re.IGNORECASE)

    # ----------------------------- Encabezado -----------------------------
    def finEncabezado(self, lineas: _Lineas) -> int:
        """Indice (entre lineas no vacias) donde termina el encabezado: el
        minimo entre `lineas_encabezado` y la primera linea que abre el cuerpo
        ('De mi consideracion', 'Presente', ...). Lo que esta despues es
        cuerpo: alli los numeros y fechas suelen ser citas de otros documentos."""
        fin = self.lineas_encabezado + 1
        if self._inicio_cuerpo:
            for _, n, linea in lineas.items:
                if n >= fin:
                    break
                if linea.strip() and self._inicio_cuerpo.match(linea.strip()):
                    return max(n, 2)
        return fin

    # ----------------------------- Tipo -----------------------------
    def detectarTipo(self, texto: str, lineas: _Lineas | None = None) -> dict:
        """Tipo por encabezado:
        1. tipos aprendidos de las correcciones y catalogo de config (patrones
           anclados al INICIO de una linea de las primeras `lineas_titulo`);
           una palabra 'oficio' en el cuerpo no cuenta;
        2. si nada coincide, se propone el TITULO del documento (primera linea
           en mayusculas que parezca titulo) con confianza baja -> revision.
        """
        lineas = lineas or _Lineas(_normalizar(texto))
        fin = self.finEncabezado(lineas)
        limite = max(fin, self.lineas_titulo)
        vacio = {"valor": None, "confianza": "baja", "fragmento": "", "linea": None,
                 "inferido": False}
        for _, n, linea in lineas.items:
            if n >= limite:
                break
            if not linea.strip():
                continue
            for tipo, defn in self.tipos.items():
                for patron in defn["patrones"]:
                    if not patron.startswith("^") and n >= fin:
                        continue  # patrones sin ancla: solo dentro del encabezado
                    m = re.search(patron, linea, re.IGNORECASE)
                    if m and not patron.startswith("^"):
                        # sin ancla solo vale tras el lugar y la fecha en la misma linea
                        # ("Ibarra, a 11 marzo de 2021 Oficio No. ..."), nunca en una cita
                        antes = linea[:m.start()]
                        if not self._fecha_es.search(antes) or self._referencia.search(antes):
                            m = None
                    letra = next((c for c in m.group(0) if c.isalpha()), "") if m else ""
                    if m and letra.isupper():  # 'contrato con...' del cuerpo no cuenta
                        return {"valor": tipo,
                                "confianza": "alta" if (n <= 8 and n < fin) else "media",
                                "fragmento": _recorte(linea, m.start()), "linea": n,
                                "inferido": False,
                                "origen": defn.get("origen", "catalogo")}
        titulo = self._tituloGenerico(lineas, limite)
        return titulo or vacio

    def _tituloGenerico(self, lineas: _Lineas, limite: int) -> dict | None:
        """Primera linea en MAYUSCULAS con forma de titulo (no membrete, no
        direccion, no nombre de persona). Es solo una PROPUESTA: confianza baja."""
        t = self._titulo
        if not t:
            return None
        for _, n, linea in lineas.items:
            if n >= limite:
                break
            s = re.sub(r"^[\W\d_]+|[\W_]+$", "", linea.strip())
            letras = [c for c in s if c.isalpha()]
            palabras = re.findall(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{2,}", s)
            if not (t["min_caracteres"] <= len(s) <= t["max_caracteres"]
                    and t["min_palabras"] <= len(palabras) <= t["max_palabras"]):
                continue
            if sum(c.isupper() for c in letras) < 0.9 * len(letras):
                continue
            if len(letras) < 0.75 * len(s.replace(" ", "")) or self._titulo_excluir.search(s):
                continue
            # un nombre de persona ("TAPIA CUEVA EDISON RAMIRO") no lleva conectores
            if not re.search(r"\b(DE|DEL|PARA|Y|POR|LA|EL|LOS|LAS|EN|A)\b", s):
                continue
            valor = " ".join(palabras).capitalize()
            return {"valor": valor, "confianza": "baja", "fragmento": _recorte(linea), "linea": n,
                    "inferido": True, "origen": "titulo",
                    "nota": "tipo propuesto a partir del título del documento: confirme o corrija"}
        return None

    # ----------------------------- Numero -----------------------------
    def _esReferencia(self, lineas: _Lineas, inicio: int) -> bool:
        """True si justo antes del numero hay una frase de cita
        ('en atencion al', 'en respuesta al', ...). Mira la linea actual y la
        anterior (el OCR suele partir 'Oficio' / 'Nro. X' en dos lineas)."""
        _, _, ini_linea = lineas.en(inicio)
        ini_prev = lineas.texto.rfind("\n", 0, max(ini_linea - 1, 0)) + 1
        contexto = lineas.texto[ini_prev:inicio][-120:]
        return bool(self._referencia.search(contexto))

    def _limpiarNumero(self, crudo: str, formato: str) -> tuple[str, str | None]:
        """Quita espacios y unifica guiones; en Quipux corrige el sufijo si la
        config lo permite. Devuelve (valor, nota_de_correccion)."""
        valor = re.sub(r"\s+", "", crudo)
        valor = re.sub(f"[{_GUIONES}]", "-", valor)
        if formato != "quipux":
            return valor, None
        partes = valor.split("-")
        if self._prefijos and partes[0].upper() not in self._prefijos:
            prefijo_raro = (f"prefijo '{partes[0]}' no esta en prefijos_conocidos "
                            "(posible error de OCR)")
        else:
            prefijo_raro = None
        sufijo = partes[-1].upper()
        nuevo = "".join(self._normalizar_sufijo.get(c, c) for c in sufijo)
        if nuevo != partes[-1]:
            partes[-1] = nuevo
            corregido = "-".join(partes)
            nota = f"sufijo leido por OCR como '{sufijo}', corregido a '{nuevo}'"
            return corregido, nota + ("; " + prefijo_raro if prefijo_raro else "")
        return valor, prefijo_raro

    def extraerNumero(self, texto: str, lineas: _Lineas | None = None) -> dict:
        """Candidatos (de mejor a peor):
        1. etiqueta + Quipux en el encabezado          -> alta
        2. etiqueta + Quipux fuera del encabezado      -> media
        3. Quipux sin etiqueta en el encabezado        -> media
        4. etiqueta + numero simple (p.ej. 045-2020)   -> media en encabezado, baja fuera
        Los citados en el cuerpo van a `referencias` y nunca se eligen.
        """
        texto = _normalizar(texto)
        lineas = lineas or _Lineas(texto)
        zona = texto[: self.limite_busqueda]
        candidatos: list[dict] = []
        referencias: list[dict] = []
        usados: set[int] = set()
        fin = self.finEncabezado(lineas)

        def agregar(m, formato, con_etiqueta, inicio_etiqueta):
            n, linea, ini_linea = lineas.en(m.start())
            en_encabezado = n < fin
            valor, nota = self._limpiarNumero(m.group(0), formato)
            anio = int(m.group(1) if formato == "quipux" else m.group(2))
            if not (self.anio_min <= anio <= self.anio_max):
                return
            if formato == "quipux":
                nivel = "alta" if (con_etiqueta and en_encabezado) else (
                    "media" if (con_etiqueta or en_encabezado) else "baja")
            else:
                nivel = "media" if en_encabezado else "baja"
            if nota and nivel == "alta":
                nivel = "media"
            if nota and "prefijo" in nota:
                nivel = "baja"  # prefijo desconocido: casi seguro error de OCR -> revision
            c = {"valor": valor, "confianza": nivel,
                 "fragmento": _recorte(linea, m.start() - ini_linea), "linea": n,
                 "formato": formato, "anio": anio, "posicion": inicio_etiqueta,
                 "con_etiqueta": con_etiqueta,
                 # 0 = con etiqueta en el encabezado (el numero propio en Quipux),
                 # 1 = con etiqueta fuera, o sin etiqueta en el encabezado, 2 = resto
                 "categoria": 0 if (con_etiqueta and en_encabezado) else (
                     1 if (con_etiqueta or en_encabezado) else 2)}
            if nota:
                c["nota"] = nota
                crudo = re.sub(f"[{_GUIONES}]", "-", re.sub(r"\s+", "", m.group(0)))
                if crudo != valor:
                    c["valor_ocr"] = crudo
            if self._esReferencia(lineas, inicio_etiqueta):
                referencias.append(c)
            else:
                candidatos.append(c)

        # 1) etiqueta (Nro., No., N°...) seguida del numero
        for me in self._etiqueta.finditer(zona):
            ventana = zona[me.end(): me.end() + 80]
            mq = self._quipux.match(ventana)
            if mq:
                usados.add(me.end())
                agregar(_Desplazado(mq, me.end()), "quipux", True, me.start())
                continue
            ms = self._simple.match(ventana)
            if ms and not self._pareceRangoDeAnios(ms):
                agregar(_Desplazado(ms, me.end()), "simple", True, me.start())
                continue
            mg = self._siglas.match(ventana)
            if mg:
                agregar(_Desplazado(mg, me.end()), "simple", True, me.start())
        # 2) Quipux sin etiqueta (el OCR pudo perder 'Nro.')
        for mq in self._quipux.finditer(zona):
            if mq.start() not in usados:
                agregar(mq, "quipux", False, mq.start())

        vacio = {"valor": None, "confianza": "baja", "fragmento": "", "linea": None,
                 "formato": None, "anio": None}
        if not candidatos:
            for r in referencias:
                r.pop("posicion", None)
                r.pop("categoria", None)
            vacio["referencias"] = referencias
            return vacio
        # el primero con etiqueta en el encabezado es el propio; si no hay, el
        # primero de la siguiente categoria
        candidatos.sort(key=lambda c: (c["categoria"], c["posicion"]))
        elegido = dict(candidatos[0])
        otros = {c["valor"] for c in candidatos[1:]
                 if c["categoria"] == elegido["categoria"]} - {elegido["valor"]}
        if otros:  # otros numeros igual de plausibles: se marca, no se adivina
            nota = "hay otros numeros posibles: " + ", ".join(sorted(otros))
            elegido["nota"] = (elegido["nota"] + "; " + nota) if elegido.get("nota") else nota
            elegido["confianza"] = "media" if elegido["categoria"] == 0 else "baja"
            if elegido["confianza"] == "media" and NIVEL_ORDEN[candidatos[0]["confianza"]] < 2:
                elegido["confianza"] = candidatos[0]["confianza"]
        elegido.pop("posicion", None)
        elegido.pop("categoria", None)
        for r in referencias:
            r.pop("posicion", None)
            r.pop("categoria", None)
        elegido["referencias"] = referencias
        return elegido

    @staticmethod
    def _pareceRangoDeAnios(m) -> bool:
        """'2019-2023' (periodo de administracion) no es un numero de documento."""
        a, b = m.group(1), m.group(2)
        return len(a) == 4 and a[:2] in ("19", "20")

    # ----------------------------- Fecha -----------------------------
    def _fecha(self, dia, mes, anio) -> str | None:
        if isinstance(mes, str) and not mes.isdigit():
            mes = self._meses.get(mes.lower())
        if isinstance(anio, str):
            anio = int(anio.replace(".", ""))
        if not mes or not (self.anio_min <= int(anio) <= self.anio_max):
            return None
        try:
            return _dt.date(int(anio), int(mes), int(dia)).isoformat()
        except ValueError:
            return None

    def extraerFecha(self, texto: str, lineas: _Lineas | None = None) -> dict:
        """Prioridad:
        1. 'Lugar, DD de mes de AAAA' al inicio de una linea del encabezado -> alta
        2. 'FECHA: DD de mes de AAAA' en el encabezado                      -> alta
        3. otra fecha en español en el encabezado                           -> media
        4. fecha numerica (dd/mm/aaaa o aaaa-mm-dd) en el encabezado        -> media
        5. cualquier fecha fuera del encabezado                             -> baja
        Fechas junto a 'recibido', 'recepcion', 'sello', 'hora'... bajan a baja.
        Fechas imposibles (30 de febrero) o futuras se descartan.
        """
        texto = _normalizar(texto)
        lineas = lineas or _Lineas(texto)
        fin = self.finEncabezado(lineas)
        candidatos = []

        def agregar(valor, nivel, linea, inicio_rel, n, con_lugar):
            if not valor:
                return
            if self._fecha_dudosa.search(linea):
                nivel = "baja"
            candidatos.append({"valor": valor, "confianza": nivel,
                               "fragmento": _recorte(linea, inicio_rel), "linea": n,
                               "con_lugar": con_lugar})

        for _, n, linea in lineas.items:
            if not linea.strip():
                continue
            enc = n < fin
            s = linea.strip()
            ml = self._fecha_lugar.match(s) if enc else None
            if ml:
                agregar(self._fecha(ml.group(1), ml.group(2), ml.group(3)), "alta",
                        s, ml.start(), n, True)
                continue
            # «En Ibarra, a los 10 días de mayo de 2022» (convenios y contratos)
            md = self._fecha_dias_mes.search(s) if enc else None
            if md:
                dia = _numeroEnLetras(md.group(1))
                anio = md.group(4) or (md.group(3) if md.group(3).isdigit() else _anioEnLetras(md.group(3)))
                if dia and anio:
                    agregar(self._fecha(dia, md.group(2), int(anio)), "media", s, md.start(), n, False)
                    continue
            for m in self._fecha_es.finditer(linea):
                nivel = ("alta" if self._etiqueta_fecha.match(s) else "media") if enc else "baja"
                agregar(self._fecha(m.group(1), m.group(2), m.group(3)), nivel,
                        linea, m.start(), n, False)
            for m in self._fecha_num.finditer(linea):
                agregar(self._fecha(m.group(1), m.group(2), m.group(3)),
                        "media" if enc else "baja", linea, m.start(), n, False)
            for m in self._fecha_iso.finditer(linea):
                agregar(self._fecha(m.group(3), m.group(2), m.group(1)),
                        "media" if enc else "baja", linea, m.start(), n, False)

        if not candidatos:
            return {"valor": None, "confianza": "baja", "fragmento": "", "linea": None,
                    "con_lugar": False}
        candidatos.sort(key=lambda c: (-NIVEL_ORDEN[c["confianza"]], c["linea"]))
        elegido = dict(candidatos[0])
        distintas = {c["valor"] for c in candidatos
                     if c["confianza"] == elegido["confianza"]} - {elegido["valor"]}
        if distintas and elegido["confianza"] != "alta":
            elegido["confianza"] = "baja"
            elegido["nota"] = "hay otras fechas posibles: " + ", ".join(sorted(distintas))
        return elegido

    # ----------------------------- Coherencia -----------------------------
    def validarCoherencia(self, numero: dict, fecha: dict) -> dict:
        """El año del numero debe coincidir con el de la fecha de emision."""
        anio_num = numero.get("anio")
        val_fecha = fecha.get("valor")
        if not anio_num or not val_fecha:
            return {"coherente": None, "nota": "", "confianza": "baja"}
        anio_fecha = int(val_fecha[:4])
        if anio_num == anio_fecha:
            return {"coherente": True, "nota": "", "confianza": "alta"}
        return {"coherente": False,
                "nota": f"el año del numero ({anio_num}) no coincide con el año de la fecha ({anio_fecha})",
                "confianza": "baja"}

    # ----------------------------- Fecha junto a las firmas -----------------------------
    def extraerFechaFinal(self, texto: str, desde_linea: int = 0) -> dict:
        """Fecha en las ULTIMAS lineas del documento (donde estan las firmas).

        - 'Ibarra, 15 de marzo de 2021' al inicio de una linea      -> media
        - 'a los quince dias del mes de marzo de dos mil veintiuno' -> media
        - otra fecha en español cerca de 'Atentamente', 'firma'...  -> media
        - cualquier otra fecha en esas lineas                        -> baja
        Si hay varias del mismo nivel gana la MAS CERCANA al final.
        """
        texto = _normalizar(texto)
        lineas = [(n, l) for _, n, l in _Lineas(texto).items if l.strip() and n >= desde_linea]
        lineas = lineas[-self.lineas_finales:]
        candidatos = []
        for pos, (n, linea) in enumerate(lineas):
            s = linea.strip()
            vecinas = " ".join(l for _, l in lineas[max(0, pos - 3): pos + 4])
            cerca = bool(self._cerca_firma and self._cerca_firma.search(vecinas))

            def agregar(valor, nivel, inicio, con_lugar):
                if not valor:
                    return
                if self._fecha_dudosa.search(s):
                    nivel = "baja"
                candidatos.append({"valor": valor, "confianza": nivel, "fragmento": _recorte(s, inicio),
                                   "linea": n, "con_lugar": con_lugar, "ubicacion": "final"})

            ml = self._fecha_lugar.match(s)
            if ml:
                agregar(self._fecha(ml.group(1), ml.group(2), ml.group(3)), "media", ml.start(), True)
                continue
            md = self._fecha_dias_mes.search(s)
            if md:
                dia = _numeroEnLetras(md.group(1))
                anio = md.group(4) or (md.group(3) if md.group(3).isdigit() else _anioEnLetras(md.group(3)))
                if dia and anio:
                    agregar(self._fecha(dia, md.group(2), int(anio)), "media", md.start(), False)
                    continue
            for m in self._fecha_es.finditer(s):
                agregar(self._fecha(m.group(1), m.group(2), m.group(3)),
                        "media" if cerca else "baja", m.start(), False)
            for m in self._fecha_num.finditer(s):
                agregar(self._fecha(m.group(1), m.group(2), m.group(3)), "baja", m.start(), False)
        if not candidatos:
            return {"valor": None, "confianza": "baja", "fragmento": "", "linea": None,
                    "con_lugar": False}
        candidatos.sort(key=lambda c: (-NIVEL_ORDEN[c["confianza"]], -c["linea"]))
        elegido = dict(candidatos[0])
        elegido["nota"] = "fecha tomada del final del documento (cerca de las firmas)"
        return elegido

    # ----------------------------- Metadatos completos -----------------------------
    def extraerMetadatos(self, texto: str, texto_final: str | None = None) -> dict:
        """`texto`: primera pagina del documento. `texto_final`: ultima pagina
        (para buscar la fecha junto a las firmas); si no se da, se usa `texto`."""
        texto = _normalizar(texto)
        lineas = _Lineas(texto)
        tipo = self.detectarTipo(texto, lineas)
        numero = self.extraerNumero(texto, lineas)
        fecha = self.extraerFecha(texto, lineas)
        if (fecha["valor"] is None or fecha["confianza"] == "baja") and tipo.get("origen") in (
                "catalogo", "aprendido") and tipo["linea"] is not None:
            # "ACTA No 010 / SESION EXTRAORDINARIA DEL 24 DE OCTUBRE DEL 2023":
            # la fecha que va en el mismo bloque del titulo es la del documento
            bloque = [(n, l) for _, n, l in lineas.items if tipo["linea"] <= n <= tipo["linea"] + 2]
            for n, l in bloque:
                m = self._fecha_es.search(l)
                valor = self._fecha(m.group(1), m.group(2), m.group(3)) if m else None
                if valor and not self._fecha_dudosa.search(l):
                    fecha = {"valor": valor, "confianza": "alta", "fragmento": _recorte(l, m.start()),
                             "linea": n, "con_lugar": False, "ubicacion": "titulo"}
                    break
        if fecha["valor"] is None or fecha["confianza"] == "baja":
            if texto_final is None:  # misma pagina: solo lo que esta despues del encabezado
                final = self.extraerFechaFinal(texto, desde_linea=self.finEncabezado(lineas))
            else:
                final = self.extraerFechaFinal(texto_final)
            if final["valor"] and (fecha["valor"] is None
                                   or NIVEL_ORDEN[final["confianza"]] > NIVEL_ORDEN[fecha["confianza"]]):
                fecha = final

        sufijo = numero["valor"].rsplit("-", 1)[-1].upper() if numero.get("formato") == "quipux" else None
        tipo_sufijo = self._sufijo_a_tipo.get(sufijo) if sufijo else None
        con_sufijo = bool(self.tipos.get(tipo["valor"] or "", {}).get("sufijos"))
        if (tipo["valor"] is None or tipo.get("origen") == "titulo") and tipo_sufijo:
            tipo = {"valor": tipo_sufijo, "confianza": "media",
                    "fragmento": numero["fragmento"], "linea": numero["linea"],
                    "inferido": True}
        elif con_sufijo and tipo_sufijo and tipo_sufijo != tipo["valor"]:
            tipo = dict(tipo, confianza="baja",
                        nota=f"el encabezado dice {tipo['valor']} pero el sufijo del numero indica {tipo_sufijo}")

        validacion = self.validarCoherencia(numero, fecha)
        motivos = []
        if tipo["valor"] is None:
            motivos.append("no se encontro el tipo de documento")
        elif tipo["confianza"] == "baja":
            motivos.append("tipo dudoso: " + tipo.get("nota", ""))
        if numero["valor"] is None:
            motivos.append("no se encontro el numero" + (
                " (solo hay numeros citados de otros documentos)" if numero.get("referencias") else ""))
        elif numero["confianza"] == "baja":
            motivos.append("numero dudoso" + (": " + numero["nota"] if numero.get("nota") else ""))
        if fecha["valor"] is None:
            motivos.append("no se encontro la fecha de emision")
        elif fecha["confianza"] == "baja":
            motivos.append("fecha dudosa" + (": " + fecha["nota"] if fecha.get("nota") else ""))
        if validacion["coherente"] is False:
            motivos.append(validacion["nota"])
        return {"tipo": tipo, "numero": numero, "fecha": fecha, "validacion": validacion,
                "requiere_revision": bool(motivos), "motivos": motivos}


class _Desplazado:
    """Adapta un match hecho sobre una ventana para que start()/group() se
    refieran a posiciones del texto completo."""

    def __init__(self, m, desplazamiento: int):
        self._m, self._d = m, desplazamiento

    def start(self):
        return self._m.start() + self._d

    def group(self, i=0):
        return self._m.group(i)


# ----------------------------- API funcional ---------------------------------------------

def extraerMetadatos(texto: str, reglas: dict | None = None) -> dict:
    return ExtractorMetadatos(reglas).extraerMetadatos(texto)


def construirNombreArchivo(metadatos: dict) -> str:
    """Genera `AAAA-MM-DD_Tipo_Numero.pdf` con SIN_* cuando falta el dato."""
    from salida.pdf_capa_texto import sanearNombre
    tipo = metadatos["tipo"]["valor"] or "Otro"
    fecha = metadatos["fecha"]["valor"] or "SIN_FECHA"
    numero = metadatos["numero"]["valor"] or "SIN_NUMERO"
    return sanearNombre(f"{fecha}_{tipo}_{numero}.pdf")

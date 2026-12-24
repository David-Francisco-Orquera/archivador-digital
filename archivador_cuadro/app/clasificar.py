"""¿En qué subserie del cuadro va cada documento? Sin IA ni internet: por las palabras.

Cómo decide (David 24/12/2026: «que revise de qué trata cada Quipux para saber dónde ubicarlo»):
  1. Lee el ASUNTO (y, si ya se bajó, el comienzo del TEXTO del documento, con menos peso).
  2. Lo compara con TODO el cuadro: el nombre de la serie y la subserie, su descripción y sus «tipos de
     documentos», más las frases de palabras_clave.json y lo que aprendió de las correcciones.
     Las palabras que salen en muchas filas del cuadro (informe, documentos, acta…) pesan poco.
  3. Si lo que más se parece es de OTRA unidad, o se parece poco a todo, o es algo general del municipio
     (vacaciones, permisos, bienes…), queda como «No corresponde».
  4. Confianza alta / media / baja: la baja se pinta de amarillo para revisar.
Las correcciones se guardan (aprendido.json) y valen para las próximas personas.
"""
from __future__ import annotations

import json
import math
import re
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path

from .cuadro import Cuadro, Fila, norm

AQUI = Path(__file__).resolve().parent
PALABRAS = AQUI / "palabras_clave.json"
NO_CORRESPONDE = "No corresponde"
UMBRAL = 8.0          # menos que esto = no se parece a nada de la unidad
MARGEN_OTRA = 1.35    # otra unidad gana si se parece este tanto más

VACIAS = set("""
DE LA EL LOS LAS DEL AL Y E O U EN CON POR PARA SU SUS UN UNA UNOS UNAS QUE SE A LO LE LES COMO MAS SOBRE
ENTRE SIN SUS ESTE ESTA ESTOS ESTAS ESE ESA DICHO DICHA NRO NO NUM NUMERO OFICIO MEMORANDO MEMORANDUM GADMI
IBARRA GAD MUNICIPAL MUNICIPIO GOBIERNO AUTONOMO DESCENTRALIZADO SAN MIGUEL CANTON SENOR SENORA SR SRA ING LCDO
LIC LCDA ABG DR DRA MSC MGS ARQ TNLGO TECNICO TECNICA DOCUMENTOS DOCUMENTO DOCUMENTACION RELACIONADA
RELACIONADOS RELACIONADAS GENERADOS GENERADA GENERADAS CONTIENE EVIDENCIA EVIDENCIAN TIPOS ASI MISMO RESPUESTA
ATENCION REF REFERENCIA ADJUNTO ADJUNTA ENVIO ENVIA REMITE REMITO SOLICITA SOLICITO FAVOR ATENTAMENTE
""".split())


def raices(texto: str) -> list[str]:
    """Palabras útiles, sin tildes ni plurales, cortadas a 7 letras («conflictos» y «conflicto» = «CONFLIC»; «gobernabilidad» ≠ «gobernación»)."""
    out = []
    for w in re.findall(r"[A-Z0-9Ñ]+", norm(texto).replace("Ñ", "N")):
        if len(w) < 3 or w in VACIAS or w.isdigit():
            continue
        if len(w) > 4 and w.endswith("ES"):
            w = w[:-2]
        elif len(w) > 3 and w.endswith("S"):
            w = w[:-1]
        out.append("GOBNAC" if w.startswith("GOBERNAC") else w[:7])
    return out


def frase(t: str) -> str:
    return " " + " ".join(re.findall(r"[A-Z0-9]+", norm(t).replace("Ñ", "N"))) + " "


@dataclass
class Resultado:
    clave: str                 # clave de la fila del cuadro o NO_CORRESPONDE
    confianza: str             # alta / media / baja
    puntos: float
    motivo: str                # por qué (palabras que pesaron, o «parece de …»)
    segunda: str = ""          # la otra opción más cercana

    @property
    def revisar(self) -> bool:
        return self.confianza == "baja"


class Clasificador:
    def __init__(self, cuadro: Cuadro, unidad: str, aprendido: Path | None = None,
                 palabras: Path | None = PALABRAS, principal: str = ""):
        """`unidad` = dónde se puede ubicar (una unidad o «Toda la dirección»); `principal` = la unidad de la
        persona: si un documento puede ir en dos unidades, gana la suya y queda dudoso."""
        self.cuadro, self.unidad = cuadro, unidad
        self.principal = {f.clave for f in cuadro.de_unidad(principal)} if principal else set()
        self.mias = {f.clave for f in cuadro.de_unidad(unidad)}
        self.ruta_aprendido = Path(aprendido) if aprendido else None
        self.frases: dict[str, list[str]] = {}
        self.generales: list[str] = []
        if palabras and Path(palabras).exists():
            d = json.loads(Path(palabras).read_text(encoding="utf-8"))
            self.generales = [frase(x) for x in d.get("_NO_CORRESPONDE", [])]
            self.frases = {k: [frase(x) for x in v] for k, v in d.items() if not k.startswith("_")}
        self.aprendido = {"exactos": {}, "raices": {}}
        if self.ruta_aprendido and self.ruta_aprendido.exists():
            try:
                self.aprendido.update(json.loads(self.ruta_aprendido.read_text(encoding="utf-8")))
            except ValueError:
                pass
        self._indexar()

    # ------------------------------------------------------------------ índice del cuadro
    def _indexar(self):
        self.pesos: dict[str, Counter] = {}
        df = Counter()
        for f in self.cuadro.filas:
            c = Counter()
            for r in raices(f"{f.serie} {f.subserie}"):
                c[r] = max(c[r], 3.0)
            for r in raices(f.descripcion):
                c[r] = max(c[r], 1.0)
            for r in raices(f.tipos):
                c[r] = max(c[r], 0.5)
            for fr in self.frases.get(f.clave, []):
                for r in raices(fr):
                    c[r] = max(c[r], 2.0)
            self.pesos[f.clave] = c
            df.update(set(c))
        n = len(self.cuadro.filas) or 1
        self.idf = {r: math.log(1 + n / k) for r, k in df.items()}

    def _idf(self, r: str) -> float:
        return self.idf.get(r, math.log(1 + len(self.cuadro.filas)))

    # ------------------------------------------------------------------ puntaje
    def _puntos(self, asunto: str, texto: str = "") -> dict[str, tuple[float, list[str]]]:
        ra = Counter(raices(asunto))
        rt = Counter(raices(texto[:4000])) if texto else Counter()
        fa, ft = frase(asunto), frase(texto[:4000]) if texto else ""
        out = {}
        apr = self.aprendido.get("raices", {})
        for clave, pesos in self.pesos.items():
            p, por = 0.0, []
            for r in ra:
                if r in pesos:
                    v = pesos[r] * self._idf(r)
                    p += v
                    por.append((v, r))
            for r, k in rt.items():
                if r in pesos:
                    p += 0.25 * pesos[r] * self._idf(r) * min(k, 3) / 3
            for fr in self.frases.get(clave, []):
                if fr in fa:
                    p += 2.5 + len(fr.split())      # frase exacta en el asunto: pesa mucho
                    por.append((3, fr.strip().lower()))
                elif ft and fr in ft:
                    p += 0.8
            for r in ra:                              # aprendido de correcciones
                k = (apr.get(r) or {}).get(clave, 0)
                if k:
                    p += min(k, 4) * 0.9 * self._idf(r) / 2
            if p > 0:
                out[clave] = (p, [x for _, x in sorted(por, reverse=True)[:4]])
        return out

    def clasificar(self, asunto: str, texto: str = "") -> Resultado:
        exactos = self.aprendido.get("exactos", {})
        exacto = exactos.get(self._clave_no(asunto)) or exactos.get(norm(asunto))
        if exacto == NO_CORRESPONDE or exacto in self.mias:
            return Resultado(exacto, "alta", 99, "corregido antes (mismo asunto)")
        fa = frase(asunto)
        general = next((g.strip().lower() for g in self.generales if g in fa), "")
        pts = self._puntos(asunto, texto)
        mias = sorted(((v[0], k) for k, v in pts.items() if k in self.mias), reverse=True)
        otras = sorted(((v[0], k) for k, v in pts.items() if k not in self.mias), reverse=True)
        empate = False
        if mias and self.principal and mias[0][1] not in self.principal:
            suya = next((x for x in mias if x[1] in self.principal), None)
            if suya and suya[0] >= mias[0][0] * 0.85:       # casi igual en las dos unidades: la suya primero
                mias.remove(suya)
                mias.insert(0, suya)
                empate = True
        mejor, clave = mias[0] if mias else (0.0, "")
        seg = mias[1] if len(mias) > 1 else (0.0, "")
        otra = otras[0] if otras else (0.0, "")
        if general and mejor < UMBRAL * 3:
            return Resultado(NO_CORRESPONDE, "media" if mejor < UMBRAL else "baja", round(mejor, 1),
                             f"es algo general del municipio («{general}»)", clave)
        if otra[0] >= UMBRAL and otra[0] > max(mejor, 0.01) * MARGEN_OTRA:
            f = self.cuadro.por_clave[otra[1]]
            conf = "media" if otra[0] > mejor * 2 else "baja"
            return Resultado(NO_CORRESPONDE, conf, round(otra[0], 1),
                             f"parece de {f.subseccion or f.seccion}: {f.subserie}", clave)
        if mejor < UMBRAL:
            # asunto que no dice nada («Entrega de documentos»): dudoso, para que se lea el texto y se revise
            return Resultado(NO_CORRESPONDE, "baja", round(mejor, 1),
                             "el asunto no dice de qué trata" if not texto else "no se parece a nada de la unidad",
                             clave)
        por = ", ".join(pts[clave][1]) or "descripción del cuadro"
        if empate:
            conf = "baja"
        elif mejor >= UMBRAL * 2 and mejor >= seg[0] * 1.5:
            conf = "alta"
        elif mejor >= seg[0] * 1.2:
            conf = "media"
        else:
            conf = "baja"
        return Resultado(clave, conf, round(mejor, 1), f"por: {por}", seg[1])

    # ------------------------------------------------------------------ aprender
    def _clave_no(self, asunto: str) -> str:
        """«No corresponde» vale solo para ese ámbito: lo que no es de una unidad puede ser de la otra."""
        return f"{norm(asunto)} @ {norm(self.unidad)}"

    def aprender(self, asunto: str, clave: str) -> None:
        """La persona corrigió: el mismo asunto va directo ahí, y sus palabras empujan hacia esa subserie."""
        ex = self.aprendido.setdefault("exactos", {})
        ex.pop(self._clave_no(asunto), None)
        ex[self._clave_no(asunto) if clave == NO_CORRESPONDE else norm(asunto)] = clave
        if clave != NO_CORRESPONDE:
            r = self.aprendido.setdefault("raices", {})
            for x in set(raices(asunto)):
                r.setdefault(x, {})
                r[x][clave] = r[x].get(clave, 0) + 1
        self.guardar()

    def guardar(self) -> None:
        if self.ruta_aprendido:
            self.ruta_aprendido.parent.mkdir(parents=True, exist_ok=True)
            self.ruta_aprendido.write_text(json.dumps(self.aprendido, ensure_ascii=False, indent=0),
                                           encoding="utf-8")

    def opciones(self) -> list[Fila]:
        return [f for f in self.cuadro.filas if f.clave in self.mias]


def resumen(clasificados: list[str]) -> dict[str, int]:
    c = defaultdict(int)
    for k in clasificados:
        c[k] += 1
    return dict(c)

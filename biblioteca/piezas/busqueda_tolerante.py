"""Búsqueda tolerante: encuentra un registro aunque se escriba distinto. Sin internet.

Origen: buscador de convenios de Ibarra (2026-12-10). Uso:
    from piezas.busqueda_tolerante import Buscador
    b = Buscador(filas, campos=("titulo", "numero", "persona"))   # filas = lista de dicts
    for r in b.buscar("Nº161/dpcyg/2025"):                         # r = la fila + puntaje, coincide, faltan
        ...

Encuentra el documento aunque se escriba distinto a como está en el sitio:
- sin importar tildes, mayúsculas ni signos: «Nº 161-DPCYG-2025» = «161 dpcyg 2025» = «N° 161/DPCYG/2025»;
- ceros a la izquierda: «033» = «33»;
- número pegado a letras: «161DPCYG» = «161 DPCYG»;
- palabras en cualquier orden y a medias: «coges» encuentra «cogestión»;
- palabras juntas o separadas: «sanantonio» = «San Antonio»;
- una letra cambiada o de más: «cogestoin», «carnaqui» (solo en palabras de 5 letras o más);
- las palabras muy comunes («convenio», «gobierno», «de») pesan poco; las raras (número, barrio) pesan mucho.
"""
from __future__ import annotations

import difflib
import math
import re
from collections import Counter

from piezas import textos

VACIAS = {"de", "del", "la", "las", "el", "los", "y", "e", "o", "u", "en", "a", "al", "para", "por", "con",
          "entre", "que", "se", "su", "sus", "un", "una", "lo", "n", "no", "nro", "num", "numero", "nos", "nª"}


def normalizar(t: str) -> str:
    t = textos.clave(t or "").lower().replace("ñ", "n")
    t = re.sub(r"(?<=\d)(?=[a-z])|(?<=[a-z])(?=\d)", " ", t)     # 161dpcyg → 161 dpcyg
    return re.sub(r"\s+", " ", t).strip()


def _limpia(p: str) -> str:
    return str(int(p)) if p.isdigit() and len(p) < 18 else p


def palabras(t: str) -> list[str]:
    return [_limpia(p) for p in normalizar(t).split() if p and p not in VACIAS]


class Buscador:
    def __init__(self, filas: list[dict], campos: tuple | None = None):
        """campos: qué claves de cada fila se miran; sin decir, todas las de texto (menos las que empiezan con _)."""
        self.filas = filas
        self.tokens: list[set[str]] = []
        self.pegado: list[str] = []
        df: Counter = Counter()
        for f in filas:
            claves = campos or [k for k in f if not str(k).startswith("_")]
            texto = " ".join(str(f.get(c) or "") for c in claves if isinstance(f.get(c), (str, int, float)))
            ps = set(palabras(texto))
            self.tokens.append(ps)
            self.pegado.append(normalizar(texto).replace(" ", ""))
            df.update(ps)
        self.df = df
        self.vocab = list(df)
        n = max(1, len(filas))
        self._idf = lambda p: math.log(1 + n / (1 + df.get(p, 0)))
        self._max_idf = math.log(1 + n)

    def _parecidas(self, q: str) -> dict[str, tuple[float, str]]:
        """Palabras del vocabulario que «valen» por q: {palabra: (puntaje 0-1, cómo)}."""
        r: dict[str, tuple[float, str]] = {}
        if q in self.df:
            r[q] = (1.0, "igual")
        if q.isdigit():          # los números solo cuentan iguales (16 no es 161)
            return r
        if len(q) >= 3:
            for v in self.vocab:
                if v != q and v.startswith(q) and not v.isdigit():
                    r.setdefault(v, (0.85, "empieza"))
        if len(q) >= 5:
            for v in difflib.get_close_matches(q, self.vocab, n=12, cutoff=0.8):
                if v not in r and not v.isdigit():
                    r[v] = (0.7 * difflib.SequenceMatcher(None, q, v).ratio(), "parecida")
        return r

    def buscar(self, consulta: str, limite: int = 500, minimo: float = 0.45) -> list[dict]:
        qs = list(dict.fromkeys(palabras(consulta)))
        if not qs:
            return []
        mapas = {q: self._parecidas(q) for q in qs}
        # peso de cada palabra buscada: rara = pesa más. Si no existe en la lista, peso medio (tal vez mal escrita)
        pesos = {}
        for q in qs:
            mejores = [v for v, (s, _) in mapas[q].items() if s >= 0.85]
            pesos[q] = max((self._idf(v) for v in mejores), default=self._max_idf * 0.6)
            if q.isdigit():
                pesos[q] *= 1.3       # el número del documento es lo más importante
        total_peso = sum(pesos.values())
        res = []
        for i, toks in enumerate(self.tokens):
            suma, como = 0.0, []
            for q in qs:
                mejor, palabra, modo = 0.0, "", ""
                for v, (s, m) in mapas[q].items():
                    if s > mejor and v in toks:
                        mejor, palabra, modo = s, v, m
                if mejor < 0.75 and len(q) >= 4 and q in self.pegado[i]:
                    mejor, palabra, modo = 0.75, q, "junta"
                if mejor:
                    suma += pesos[q] * mejor
                    como.append(q if modo == "igual" else (f"{q} (junta)" if modo == "junta" else f"{q}≈{palabra}"))
            if not como:
                continue
            puntaje = suma / total_peso
            if puntaje >= minimo or (len(qs) == 1 and puntaje > 0):
                f = dict(self.filas[i])
                f["puntaje"] = puntaje
                f["coincide"] = ", ".join(como)
                f["faltan"] = ", ".join(q for q in qs if q not in {re.split(r"≈| \(", c)[0] for c in como})
                res.append(f)
        res.sort(key=lambda f: (-f["puntaje"], -_anio(f.get("fecha", ""))))
        return res[:limite]


def _anio(fecha: str) -> int:
    m = re.search(r"(19|20)\d\d", fecha or "")
    return int(m.group(0)) if m else 0

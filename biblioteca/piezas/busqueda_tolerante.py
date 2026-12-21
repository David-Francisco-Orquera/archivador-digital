"""Búsqueda tolerante: encuentra un registro aunque se escriba distinto. Sin internet.

Origen: buscador de convenios de Ibarra (2026-12-10). Uso:
    from piezas.busqueda_tolerante import Buscador
    b = Buscador(filas, campos=("titulo", "numero", "persona"))   # filas = lista de dicts
    for r in b.buscar("Nº161/dpcyg/2025"):                         # r = la fila + puntaje, coincide, faltan
        ...

Encuentra el documento aunque se escriba distinto a como está en el sitio:
- sin importar tildes, mayúsculas ni signos: «Nº 161-DPCYG-2025» = «161 dpcyg 2025» = «N° 161/DPCYG/2025»;
- ceros a la izquierda: «033» = «33»; número pegado a letras: «161DPCYG» = «161 DPCYG»;
- palabras en cualquier orden y a medias: «coges» encuentra «cogestión»;
- singular o plural: «barrios» = «barrio», «calle» = «calles», «comunidad» = «comunidades»;
- palabras juntas o separadas: «sanantonio» = «San Antonio», «san antonio» = «SANANTONIO»;
- escrito como suena: «Yaguarcocha» = «Yahuarcocha», «Karanki» = «Caranqui», «Zuleta» = «Suleta», b/v, ll/y, h;
- una o dos letras cambiadas, de más o de menos: «cogestoin», «carnaqui», «ibara»;
- siglas: «gad» encuentra «Gobierno Autónomo Descentralizado» y al revés; «emapa» = «E.M.A.P.A.»;
- fechas: «marzo 2021», «12/03/2021», «12 de marzo de 2021» o solo «2021» (el día del mes no se confunde
  con el número del documento);
- las palabras muy comunes («convenio», «gobierno», «de») pesan poco; las raras (número, barrio) pesan mucho.
  Si una palabra no está en ningún lado, igual muestra lo que tiene las demás (y dice cuál faltó).
"""
from __future__ import annotations

import difflib
import math
import re
from collections import Counter, defaultdict

import unicodedata

VACIAS = {"de", "del", "la", "las", "el", "los", "y", "e", "o", "u", "en", "a", "al", "para", "por", "con",
          "entre", "que", "se", "su", "sus", "un", "una", "lo", "n", "no", "nro", "num", "numero", "nos", "nª"}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
_MES_N = {m: i + 1 for i, m in enumerate(MESES)}
_MES_N.update({m[:3]: i + 1 for i, m in enumerate(MESES)})
_MES_N.update({"setiembre": 9, "sept": 9})

_FECHA_NUM = re.compile(r"\b(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*((?:19|20)\d\d)\b")       # 12/03/2021
_FECHA_ISO = re.compile(r"\b((?:19|20)\d\d)\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{1,2})\b")       # 2021-03-12
_FECHA_TXT = re.compile(r"\b(\d{1,2})\s+(?:de\s+)?(" + "|".join(sorted(_MES_N, key=len, reverse=True)) +
                        r")\.?\s+(?:de\s+|del\s+)?((?:19|20)\d\d)\b", re.I)                   # 12 de marzo de 2021


_NO_ALFANUM = re.compile(r"[^a-z0-9 ]+")


def _fecha(d, m, a) -> str | None:
    d, m, a = int(d), int(m), int(a)
    if 1 <= d <= 31 and 1 <= m <= 12:
        return f" {a} {MESES[m - 1]} f{a:04d}{m:02d}{d:02d} "
    return None


def fechas_a_palabras(t: str) -> str:
    """«12/03/2021» → «2021 marzo f20210312»: el día suelto (12) no se confunde con un número de documento."""
    t = t or ""
    t = _FECHA_NUM.sub(lambda m: _fecha(m[1], m[2], m[3]) or m[0], t)
    t = _FECHA_ISO.sub(lambda m: _fecha(m[3], m[2], m[1]) or m[0], t)
    return _FECHA_TXT.sub(lambda m: _fecha(m[1], _MES_N[m[2].lower()], m[3]) or m[0], t)


def _siglas_con_puntos(t: str) -> str:
    """«E.M.A.P.A.» → «EMAPA» (antes de quitar los signos)."""
    return re.sub(r"\b(?:[A-Za-zÑñ]\.){2,}", lambda m: m[0].replace(".", ""), t)


def normalizar(t: str) -> str:
    """Minúsculas, sin tildes (ñ → n), sin signos. Rápido: se usa en miles de filas."""
    t = unicodedata.normalize("NFKD", _siglas_con_puntos(t or "")).encode("ascii", "ignore").decode().lower()
    t = _NO_ALFANUM.sub(" ", t)
    t = re.sub(r"(?<=\d)(?=[a-z])|(?<=[a-z])(?=\d)", " ", t)     # 161dpcyg → 161 dpcyg
    return re.sub(r"\s+", " ", t).strip()


def _limpia(p: str) -> str:
    return str(int(p)) if p.isdigit() and len(p) < 18 else p


def palabras(t: str) -> list[str]:
    t = fechas_a_palabras(t)
    r = []
    for p in normalizar(t).split():
        if p and p not in VACIAS:
            r.append(_limpia(p))
    # «f20210312» quedó partido en «f 20210312» por normalizar: se vuelve a pegar
    out = []
    for i, p in enumerate(r):
        if p == "f" and i + 1 < len(r) and len(r[i + 1]) == 8 and r[i + 1].isdigit():
            continue
        if i > 0 and r[i - 1] == "f" and len(p) == 8 and p.isdigit():
            out.append("f" + p)
            continue
        out.append(p)
    return out


def raices(p: str) -> set[str]:
    """Formas para juntar singular y plural: «calles» → {calles, calle, call}."""
    r = {p}
    if len(p) > 4 and not p.isdigit():
        if p.endswith("s"):
            r.add(p[:-1])
        if p.endswith("es") and len(p) > 5:
            r.add(p[:-2])
        if p.endswith("ces") and len(p) > 5:
            r.add(p[:-3] + "z")          # luces → luz
    return r


def suena(p: str) -> str:
    """Clave «como suena» en español (y kichwa escrito a la española)."""
    if p.isdigit() or len(p) < 4:
        return ""
    s = p
    s = re.sub(r"ch", "C", s)
    s = re.sub(r"hu(?=[aeio])|gu(?=[ao])|w", "W", s)   # huaca/guaca/waka
    s = re.sub(r"qu(?=[ei])|k|c(?=[aou])|c(?![ei])", "K", s)
    s = re.sub(r"gu(?=[ei])", "G", s)
    s = re.sub(r"g(?=[ei])|j", "J", s)
    s = re.sub(r"c(?=[ei])|z|x(?=[aeiou])|s", "S", s)
    s = s.replace("ll", "Y").replace("y", "Y").replace("v", "b").replace("h", "")
    s = re.sub(r"Y$", "i", s)
    s = re.sub(r"(.)\1+", r"\1", s)
    return s


def _editada(a: str, b: str) -> int:
    """Letras cambiadas, de más o de menos (Damerau–Levenshtein corto, máx. 3)."""
    if abs(len(a) - len(b)) > 2:
        return 3
    prev2, prev = None, list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
            if prev2 is not None and i > 1 and j > 1 and ca == b[j - 2] and a[i - 2] == cb:
                cur[j] = min(cur[j], prev2[j - 2] + 1)
        prev2, prev = prev, cur
        if min(prev) > 2:
            return 3
    return prev[-1]


class Buscador:
    def __init__(self, filas: list[dict], campos: tuple | None = None):
        """campos: qué claves de cada fila se miran; sin decir, todas las de texto (menos las que empiezan con _).
        El primer campo (p. ej. «titulo») cuenta un poco más que los demás."""
        self.filas = filas
        self.tokens: list[set[str]] = []
        self.principal: list[set[str]] = []
        self.orden: list[list[str]] = []
        self.pegado: list[str] = []
        self.iniciales: list[str] = []
        df: Counter = Counter()
        self.donde: dict[str, list[int]] = defaultdict(list)
        for i, f in enumerate(filas):
            claves = campos or [k for k in f if not str(k).startswith("_")]
            vals = [str(f.get(c) or "") for c in claves if isinstance(f.get(c), (str, int, float))]
            por_valor = [palabras(v) for v in vals]
            todas = [p for ps_ in por_valor for p in ps_]
            ps = set(todas)
            self.tokens.append(ps)
            self.principal.append(set(por_valor[0]) if por_valor else set())
            self.orden.append(todas)
            self.pegado.append(normalizar(" ".join(vals)))     # para «sanantonio» = «san antonio»
            # iniciales de cada valor: «gobierno autonomo descentralizado» → «gad»
            self.iniciales.append(" ".join("".join(p[0] for p in ps_ if not p[0].isdigit()
                                                   and not (p[0] == "f" and p[1:].isdigit()))
                                           for ps_ in por_valor))
            df.update(ps)
            for p in ps:
                self.donde[p].append(i)
        self.df = df
        self.vocab = [v for v in df if not v.isdigit()]
        self.por_raiz: dict[str, set[str]] = defaultdict(set)
        self.por_sonido: dict[str, set[str]] = defaultdict(set)
        self.por_largo: dict[int, list[str]] = defaultdict(list)
        for v in self.vocab:
            for r in raices(v):
                self.por_raiz[r].add(v)
            s = suena(v)
            if s:
                self.por_sonido[s].add(v)
            self.por_largo[len(v)].append(v)
        n = max(1, len(filas))
        self.n = n
        self._idf = lambda p: math.log(1 + n / (1 + df.get(p, 0)))
        self._max_idf = math.log(1 + n)

    # ------------------------------------------------------------------ palabras que valen por q
    def _parecidas(self, q: str) -> dict[str, tuple[float, str]]:
        """Palabras del vocabulario que «valen» por q: {palabra: (puntaje 0-1, cómo)}."""
        r: dict[str, tuple[float, str]] = {}

        def poner(v, s, m):
            if v not in r or r[v][0] < s:
                r[v] = (s, m)
        if q in self.df:
            poner(q, 1.0, "igual")
        if q.isdigit() or q.startswith("f") and q[1:].isdigit():   # números y fechas solo cuentan iguales
            return r
        for raiz in raices(q):
            for v in self.por_raiz.get(raiz, ()):
                poner(v, 0.97, "igual")
        if len(q) >= 3:
            for v in self.vocab:
                if v.startswith(q) and v != q:
                    poner(v, 0.85, "empieza")
        s = suena(q)
        if s:
            for v in self.por_sonido.get(s, ()):
                poner(v, 0.85, "suena")
        if len(q) >= 4:
            tope = 1 if len(q) < 7 else 2
            for largo in range(len(q) - tope, len(q) + tope + 1):
                for v in self.por_largo.get(largo, ()):
                    if v in r or v[0] != q[0] and len(q) < 6:
                        continue
                    d = _editada(q, v)
                    if d <= tope:
                        poner(v, 0.75 - 0.1 * (d - 1), "parecida")
        if len(q) >= 5:      # respaldo para palabras largas con cambios raros
            for v in difflib.get_close_matches(q, self.vocab, n=8, cutoff=0.82):
                poner(v, 0.65, "parecida")
        return r

    # ------------------------------------------------------------------ buscar
    def buscar(self, consulta: str, limite: int = 1000, minimo: float = 0.3) -> list[dict]:
        qs = list(dict.fromkeys(palabras(consulta)))
        if not qs:
            return []
        mapas = {q: self._parecidas(q) for q in qs}
        # pares de palabras buscadas escritas separadas que en la lista van juntas: «san antonio» → «sanantonio»
        for a, b in zip(qs, qs[1:]):
            junto = a + b
            if junto in self.df:
                for q in (a, b):
                    mapas[q].setdefault(junto, (0.9, "junta"))
        # siglas en la búsqueda: «gad ibarra» encuentra «gobierno autonomo descentralizado... ibarra»
        siglas = [q for q in qs if q.isalpha() and 2 <= len(q) <= 7]
        # palabras buscadas que juntas forman una sigla de la lista: «gobierno autonomo descentralizado» → «gad»
        sigla_de: dict[str, str] = {}
        letras = [q for q in qs if not q.isdigit() and not q.startswith("f2")]
        for k in range(3, min(7, len(letras)) + 1):
            for j in range(len(letras) - k + 1):
                trozo = letras[j:j + k]
                s = "".join(p[0] for p in trozo)
                if s in self.df:
                    for p in trozo:
                        sigla_de.setdefault(p, s)
        # peso de cada palabra buscada: rara = pesa más. Si no existe en la lista, peso medio (tal vez mal escrita)
        pesos = {}
        for q in qs:
            filas_q: set[int] = set()
            for v, (s, _) in mapas[q].items():
                if s >= 0.85:
                    filas_q.update(self.donde.get(v, ()))
            # rareza según CUÁNTAS filas la tienen (con sus plurales, como suena...), no la variante más rara
            pesos[q] = (math.log(1 + self.n / (1 + len(filas_q))) if filas_q else self._max_idf * 0.6)
            if q.isdigit() and len(q) != 4:
                pesos[q] *= 1.3       # el número del documento es lo más importante
        total_peso = sum(pesos.values())
        importantes = {q for q in qs if pesos[q] >= 0.45 * max(pesos.values())}

        # filas candidatas: las que tienen alguna palabra que vale, o la palabra pegada / en siglas
        cand: set[int] = set()
        for q in qs:
            for v in mapas[q]:
                cand.update(self.donde.get(v, ()))
            if sigla_de.get(q):
                cand.update(self.donde.get(sigla_de[q], ()))
        # palabra buscada que en el texto está partida («sanantonio» → «san antonio», «contrato» → «contra to»),
        # siempre desde el comienzo de una palabra hasta el final de otra (no a mitad de palabra)
        patron = {q: re.compile(r"(?<![a-z0-9])" + " ?".join(re.escape(c) for c in q) + r"(?![a-z0-9])")
                  for q in qs if len(q) >= 4}
        largas = list(patron)
        sig_busca = [q for q in siglas if len(q) >= 3 and self.df.get(q, 0) < self.n * 0.2]
        if largas or sig_busca:
            for i in range(len(self.filas)):
                if i in cand:
                    continue
                if any(patron[q].search(self.pegado[i]) for q in largas) or any(q in self.iniciales[i] for q in sig_busca):
                    cand.add(i)

        res = []
        for i in cand:
            toks = self.tokens[i]
            suma, como, hallado = 0.0, [], set()
            for q in qs:
                mejor, palabra, modo = 0.0, "", ""
                for v, (s, m) in mapas[q].items():
                    if s > mejor and v in toks:
                        mejor, palabra, modo = s, v, m
                if mejor < 0.8 and q in sigla_de and sigla_de[q] in toks:
                    mejor, palabra, modo = 0.8, sigla_de[q], "sigla"
                if mejor < 0.75 and q in sig_busca and q in self.iniciales[i]:
                    mejor, palabra, modo = 0.75, q, "siglas"
                if mejor < 0.75 and q in patron and patron[q].search(self.pegado[i]):
                    mejor, palabra, modo = 0.75, q, "junta"
                if mejor:
                    if palabra in self.principal[i]:
                        mejor = min(1.0, mejor * 1.03)
                    suma += pesos[q] * mejor
                    hallado.add(q)
                    como.append(_ver(q) if modo == "igual" else
                                f"{q} (junta)" if modo == "junta" else
                                f"{q} (sigla de {palabra})" if modo == "sigla" else
                                f"{q} (siglas)" if modo == "siglas" else
                                f"{q} (suena como {palabra})" if modo == "suena" else f"{q}≈{palabra}")
            if not hallado or not (hallado & importantes or len(qs) == 1):
                continue
            puntaje = min(1.0, suma / total_peso)
            if len(hallado) > 1:
                # las palabras buscadas van seguidas en el texto («san antonio», «convenio de pago»): sube más
                puntaje = puntaje * 0.9 + 0.1 * _seguidas(qs, self.orden[i])
            if puntaje >= minimo or len(qs) == 1:
                f = dict(self.filas[i])
                f["puntaje"] = puntaje
                f["coincide"] = ", ".join(como)
                f["faltan"] = ", ".join(_ver(q) for q in qs if q not in hallado)
                res.append(f)
        res.sort(key=lambda f: (-round(f["puntaje"], 3), -_anio(f), str(f.get("titulo", ""))))
        return res[:limite]


def _ver(q: str) -> str:
    """Cómo se muestra una palabra buscada: la fecha «f20251216» como «16/12/2025»."""
    if q.startswith("f") and len(q) == 9 and q[1:].isdigit():
        return f"{q[7:9]}/{q[5:7]}/{q[1:5]}"
    return q


def _seguidas(qs: list[str], orden: list[str]) -> float:
    """Qué parte de los pares de palabras buscadas aparecen una detrás de otra en el texto (0 a 1)."""
    pares = list(zip(qs, qs[1:]))
    if not pares:
        return 0.0
    junto = {(a, b) for a, b in zip(orden, orden[1:])}
    return sum(1 for a, b in pares if (a, b) in junto or (b, a) in junto) / len(pares)


def _anio(f: dict) -> int:
    for clave in ("fecha", "titulo"):
        m = re.search(r"(19|20)\d\d", str(f.get(clave, "") or ""))
        if m:
            return int(m.group(0))
    m = re.search(r"\b(19|20)\d\d\b", " ".join(str(v) for k, v in f.items() if isinstance(v, str))[:400])
    return int(m.group(0)) if m else 0

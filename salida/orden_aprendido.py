"""Lo que el programa aprende al ordenar carpetas de convenio (pedido de David 2026-12-07).

Dos cosas, guardadas en datos\\orden_aprendido.json (no se pierde al actualizar):
1. DÓNDE VA CADA COSA: de los archivos que ya están en sus subcarpetas (00_CONTROL,
   05_FINANCIERO, 06_CAMPO, 09_INFORME_CIERRE...) en los convenios revisados, aprende qué
   palabras del nombre llevan a qué subcarpeta. Un archivo suelto que no tiene regla fija se
   propone mover a donde están los parecidos (si hay suficientes ejemplos y casi todos
   coinciden).
2. LO QUE USTED DECIDE: cada vez que aplica una propuesta, lo que dejó SIN marcar se anota.
   La próxima vez esa misma clase de propuesta viene sin marcar ("antes lo dejó sin marcar"),
   y si la aceptó, viene marcada.
"""
from __future__ import annotations

import json
import re
import unicodedata
from pathlib import Path

ARCHIVO = "orden_aprendido.json"
MIN_EJEMPLOS = 3          # archivos parecidos que tiene que haber
MIN_ACUERDO = 0.7         # parte de ellos que tiene que estar en la misma subcarpeta
_VACIAS = set("""
para con por del los las una uno que sus este esta convenio convenios documento documentos
archivo final copia version borrador escaneado scan pdf docx xlsx nro numero
""".split())


def _sinTildes(t: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def palabras(nombre: str) -> set[str]:
    """Palabras útiles del nombre de un archivo (sin números, sin tildes, 4+ letras)."""
    t = _sinTildes(Path(nombre).stem.lower())
    return {w for w in re.findall(r"[a-z]{4,}", t) if w not in _VACIAS}


def codigoCarpeta(rel: str) -> str:
    """'06_CAMPO/fotos/x.jpg' -> '06'; '' si no está en una subcarpeta numerada."""
    partes = Path(rel).parts
    if len(partes) > 1:
        m = re.match(r"^(\d{2})_", partes[0])
        if m:
            return m.group(1)
    return ""


class Aprendido:
    def __init__(self, ruta: str | Path | None = None):
        if ruta is None:
            from ocr.memoria_ocr import carpetaDatos
            ruta = carpetaDatos() / ARCHIVO
        self.ruta = Path(ruta)
        self.datos = {"ubicacion": {}, "decisiones": {}}
        try:
            d = json.loads(self.ruta.read_text(encoding="utf-8"))
            self.datos["ubicacion"] = dict(d.get("ubicacion", {}))
            self.datos["decisiones"] = dict(d.get("decisiones", {}))
        except Exception:
            pass

    def guardar(self) -> None:
        try:
            self.ruta.parent.mkdir(parents=True, exist_ok=True)
            tmp = self.ruta.with_suffix(".tmp")
            tmp.write_text(json.dumps(self.datos, ensure_ascii=False, indent=1), encoding="utf-8")
            tmp.replace(self.ruta)
        except OSError:
            pass

    # ------------------------------------------------------------ 1. dónde va cada cosa
    def aprenderUbicaciones(self, relativos: list[str], convenio: str = "") -> int:
        """Cuenta palabra -> subcarpeta de los archivos ya ubicados de un convenio. Se guarda por
        convenio: volver a revisar el mismo reemplaza lo suyo (no infla los números)."""
        cuenta: dict[str, dict[str, int]] = {}
        n = 0
        for rel in relativos:
            cod = codigoCarpeta(rel)
            if not cod or cod == "01":   # 01 es para TODOS los documentos: no enseña nada
                continue
            ext = Path(rel).suffix.lower()
            for w in palabras(rel):
                c = cuenta.setdefault(f"{w}|{ext}", {})
                c[cod] = c.get(cod, 0) + 1
                n += 1
        self.datos["ubicacion"][convenio or "(sin nombre)"] = cuenta
        return n

    def _votos(self, clave: str) -> dict[str, int]:
        total: dict[str, int] = {}
        for cuenta in self.datos["ubicacion"].values():
            for cod, k in cuenta.get(clave, {}).items():
                total[cod] = total.get(cod, 0) + k
        return total

    def sugerirCarpeta(self, nombre: str) -> tuple[str, int, float]:
        """(código de subcarpeta, ejemplos, acuerdo) para un archivo suelto; ('', 0, 0) si no se sabe."""
        ext = Path(nombre).suffix.lower()
        votos: dict[str, int] = {}
        for w in palabras(nombre):
            for cod, k in self._votos(f"{w}|{ext}").items():
                votos[cod] = max(votos.get(cod, 0), k)   # archivos, no palabras: la que más ejemplos tiene
        if not votos:
            return "", 0, 0.0
        total = sum(votos.values())
        cod, k = max(votos.items(), key=lambda x: x[1])
        acuerdo = k / total
        if k < MIN_EJEMPLOS or acuerdo < MIN_ACUERDO:
            return "", k, acuerdo
        return cod, k, acuerdo

    # ------------------------------------------------------------ 2. lo que usted decide
    @staticmethod
    def firma(tipo: str, origen: str, destino: str, motivo: str) -> str:
        """Clase de propuesta: qué hacer + a qué subcarpeta + tipo de archivo + por qué (sin
        números ni nombres propios), p. ej. 'Mover|09|.docx|informe, índice o entrega'."""
        dest = codigoCarpeta(destino) or (Path(destino).parts[0] if destino else "")
        por = re.sub(r"\d+", "#", motivo.split(":")[-1].split(";")[0]).strip().lower()[:60]
        if tipo == "Cuarentena":
            por = "idéntico" if "idéntico" in motivo else "mismo contenido"
        return f"{tipo}|{dest}|{Path(origen.split(' pág.')[0]).suffix.lower()}|{por}"

    def registrarDecisiones(self, acciones) -> None:
        dec = self.datos["decisiones"]
        for a in acciones:
            if a.tipo == "Ya lo tienes":
                continue
            f = self.firma(a.tipo, a.origen, a.destino, a.motivo)
            si, no = dec.get(f, [0, 0])
            dec[f] = [si + 1, no] if a.marcada else [si, no + 1]
        self.guardar()

    def ajustar(self, acciones) -> int:
        """Marca o desmarca según lo que usted hizo antes con propuestas iguales. Devuelve cuántas
        cambió."""
        dec = self.datos["decisiones"]
        n = 0
        for a in acciones:
            if a.tipo == "Ya lo tienes":
                continue
            si, no = dec.get(self.firma(a.tipo, a.origen, a.destino, a.motivo), [0, 0])
            if no > si and a.marcada:
                a.marcada = False
                a.motivo += " · antes lo dejó sin marcar"
                n += 1
            elif si > no and not a.marcada and si >= 2:
                a.marcada = True
                a.motivo += " · antes lo aceptó"
                n += 1
        return n

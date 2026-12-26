"""El Cuadro General de Clasificación Documental (CGCD) del GAD de Ibarra.

David 24/12/2026: ordenar lo que ENVIÓ cada persona de su dirección según «Sección / Subsección / Serie /
Subserie» del cuadro (hoja CGCD-I). El programa trae el cuadro de Ibarra ya leído (cuadro_ibarra.json, sacado de
CGCD-Municipio_Ibarra_Original.xlsx) y se puede cargar otro Excel con el mismo formato si el cuadro cambia.

En el Excel las celdas combinadas dejan vacías la sección, la subsección y la serie de las filas de abajo: se
rellenan con la de arriba.
"""
from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import asdict, dataclass
from pathlib import Path

AQUI = Path(__file__).resolve().parent
CUADRO_IBARRA = AQUI / "cuadro_ibarra.json"
HOJA = "CGCD-I"
TODA = "Toda la "


def norm(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or ""))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().upper()


def limpio(t) -> str:
    t = str(t or "").replace("\t", " ").replace("\xa0", " ")
    t = re.sub(r"\s+", " ", t).strip()
    return "" if t in ("-", "_", "—") else t


@dataclass
class Fila:
    """Una subserie del cuadro (lo más fino donde se guarda un documento)."""
    seccion: str
    subseccion: str
    subseccion1: str
    serie: str
    subserie: str
    descripcion: str
    tipos: str = ""            # «Tipos de documentos: ...» de la descripción
    origen: str = ""
    acceso: str = ""

    @property
    def clave(self) -> str:
        """Identifica la fila aunque dos unidades tengan una subserie con el mismo nombre."""
        return " / ".join(x for x in (self.subseccion, self.subseccion1, self.serie, self.subserie) if x)

    @property
    def nombre(self) -> str:
        return f"{self.serie} › {self.subserie}" if self.serie and self.subserie != self.serie else \
            (self.subserie or self.serie)

    def carpetas(self) -> list[str]:
        """Las carpetas, igual que el cuadro: Subsección \\ (Subsección 1) \\ Serie \\ Subserie."""
        partes = [self.subseccion, self.subseccion1, self.serie, self.subserie]
        return [p for p in partes if p]


def _separar_tipos(desc: str) -> tuple[str, str]:
    m = re.search(r"Tipos?\s+de\s+documentos?\s*:\s*", desc, re.I)
    if not m:
        return desc, ""
    return desc[:m.start()].strip(), desc[m.end():].strip(" .")


def leer_excel(ruta: str | Path) -> list[Fila]:
    """Lee la hoja CGCD-I (o la primera que tenga «SERIE DOCUMENTAL») del Excel del cuadro."""
    import openpyxl
    wb = openpyxl.load_workbook(str(ruta), read_only=True, data_only=True)
    try:
        hojas = [wb[HOJA]] if HOJA in wb.sheetnames else list(wb.worksheets)
        for ws in hojas:
            filas = list(ws.iter_rows(values_only=True))
            cab_i, cols = None, {}
            for i, f in enumerate(filas[:30]):
                n = [norm(c) for c in f]
                if any(c.startswith("SERIE DOCUMENTAL") for c in n) and any(c.startswith("SUBSERIE") for c in n):
                    cab_i = i
                    for j, c in enumerate(n):
                        k = ("seccion" if c.startswith("SECCION") else
                             "subseccion1" if c.startswith("SUBSECCION DOCUMENTAL 1") else
                             "subseccion" if c.startswith("SUBSECCION") else
                             "serie" if c.startswith("SERIE") else "subserie" if c.startswith("SUBSERIE") else
                             "descripcion" if c.startswith("DESCRIPCION") else "origen" if c.startswith("ORIGEN")
                             else "acceso" if c.startswith("CONDICIONES") else None)
                        if k and k not in cols:
                            cols[k] = j
                    break
            if cab_i is None:
                continue
            out: list[Fila] = []
            arriba = {"seccion": "", "subseccion": "", "subseccion1": "", "serie": ""}
            for f in filas[cab_i + 1:]:
                v = {k: limpio(f[j]) if j < len(f) else "" for k, j in cols.items()}
                if not any(v.values()):
                    continue
                if v.get("seccion"):
                    arriba = {"seccion": v["seccion"], "subseccion": "", "subseccion1": "", "serie": ""}
                if v.get("subseccion"):
                    arriba.update(subseccion=v["subseccion"], subseccion1="", serie="")
                if v.get("subseccion1"):
                    arriba["subseccion1"] = v["subseccion1"]
                if v.get("serie"):
                    arriba["serie"] = v["serie"]
                if not (v.get("subserie") or v.get("serie")):
                    continue
                desc, tipos = _separar_tipos(v.get("descripcion", ""))
                out.append(Fila(seccion=arriba["seccion"], subseccion=arriba["subseccion"],
                                subseccion1=arriba["subseccion1"], serie=arriba["serie"],
                                subserie=v.get("subserie") or arriba["serie"], descripcion=desc, tipos=tipos,
                                origen=v.get("origen", ""), acceso=v.get("acceso", "")))
            if out:
                return out
    finally:
        wb.close()
    raise ValueError("Ese Excel no tiene la tabla del cuadro (columnas «SERIE DOCUMENTAL» y «SUBSERIE DOCUMENTAL»).")


def guardar_json(filas: list[Fila], ruta: str | Path) -> Path:
    ruta = Path(ruta)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    ruta.write_text(json.dumps([asdict(f) for f in filas], ensure_ascii=False, indent=1), encoding="utf-8")
    return ruta


def leer_json(ruta: str | Path) -> list[Fila]:
    return [Fila(**d) for d in json.loads(Path(ruta).read_text(encoding="utf-8"))]


class Cuadro:
    def __init__(self, filas: list[Fila]):
        self.filas = filas
        self.por_clave = {f.clave: f for f in filas}

    @classmethod
    def ibarra(cls) -> "Cuadro":
        return cls(leer_json(CUADRO_IBARRA))

    @classmethod
    def cargar(cls, ruta: str | Path | None) -> "Cuadro":
        if ruta and Path(ruta).exists():
            p = Path(ruta)
            return cls(leer_json(p) if p.suffix.lower() == ".json" else leer_excel(p))
        return cls.ibarra()

    def unidades(self) -> list[tuple[str, str]]:
        """(sección, subsección) en el orden del cuadro."""
        vistos, out = set(), []
        for f in self.filas:
            k = (f.seccion, f.subseccion or f.seccion)
            if k not in vistos:
                vistos.add(k)
                out.append(k)
        return out

    def opciones(self) -> list[str]:
        """Lo que se puede elegir: cada unidad, y «Toda la <sección>» cuando la sección tiene varias unidades."""
        out, por_seccion = [], {}
        for s, u in self.unidades():
            por_seccion.setdefault(s, []).append(u)
        for s, us in por_seccion.items():
            if len(us) > 1:
                out.append(TODA + s)
            out.extend(us)
        return out

    def de_unidad(self, unidad: str) -> list[Fila]:
        """Las subseries de una unidad (o de toda una sección con «Toda la ...»)."""
        if unidad.startswith(TODA):
            n = norm(unidad[len(TODA):])
            return [f for f in self.filas if norm(f.seccion) == n]
        n = norm(unidad)
        return [f for f in self.filas if norm(f.subseccion or f.seccion) == n]

    def direccion_de(self, unidad: str) -> str:
        """«Toda la <dirección>» de esa unidad (sus unidades hermanas incluidas)."""
        fs = self.de_unidad(unidad)
        return unidad if unidad.startswith(TODA) or not fs else TODA + fs[0].seccion

    def unidad_parecida(self, texto: str) -> str:
        """«gobernabilidad» -> «Unidad de Gobernabilidad»."""
        n = norm(texto)
        for _, u in self.unidades():
            if n and n in norm(u):
                return u
        return ""

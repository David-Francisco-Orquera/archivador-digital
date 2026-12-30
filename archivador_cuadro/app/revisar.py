"""Revisar las carpetas que la persona YA tiene en su computadora (hechas a mano o con el Archivador Quipux viejo):
¿están ordenadas como el cuadro? SOLO LEE: no mueve, no renombra ni borra nada.

Para cada archivo:
  - dónde está: la carpeta más cercana cuyo nombre se parece a una serie o subserie del cuadro;
  - dónde debería ir: lo que dice el clasificador por el nombre del archivo, sus carpetas y su texto;
  - veredicto: «Bien ubicado», «Revisar: parece de …», «Fuera del cuadro: iría en …», «No es de la unidad».
También: carpetas que no son del cuadro, subseries sin nada, archivos repetidos (mismo contenido) y, si ya se
leyeron sus enviados de Quipux, cuáles de esos NO están en sus carpetas (por el número del documento).
`copia_ordenada` arma APARTE una copia con el orden del cuadro (los originales quedan como están).
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from piezas import excel, rutas
from piezas.textos import parecido

from .clasificar import NO_CORRESPONDE, Clasificador
from .cuadro import Cuadro, Fila, norm
from .registro import es_registro

LEER = {".pdf", ".docx", ".docm", ".txt"}
SALTAR = {"desktop.ini", "thumbs.db"}
# «IMI-GOB-2026-01234-M» de Quipux; «M-IMI-GOB-0123-2026-SG» o el trámite «PCA-00767-2026» de SmartGob
NUMERO_QUIPUX = re.compile(r"\b(?:[A-Z]-[A-Z]{2,}(?:-[A-Z0-9]{1,10}){1,6}-\d{3,6}-20\d{2}-SG|"
                           r"[A-Z]{2,}(?:-[A-Z0-9]{1,10}){1,4}-\d{4}-\d{3,6}-[A-Z]{1,2}|"
                           r"(?<![A-Z0-9]-)[A-Z]{2,5}-\d{5}-20\d{2}(?!-))\b")
PARECIDO_CARPETA = 0.72


@dataclass
class Archivo:
    ruta: Path
    relativa: str
    actual: str = ""          # clave del cuadro según la carpeta donde está
    sugerida: str = ""        # clave según de qué trata
    confianza: str = ""
    motivo: str = ""
    veredicto: str = ""
    numeros: list[str] = field(default_factory=list)
    huella: str = ""


def _texto_archivo(p: Path) -> str:
    ext = p.suffix.lower()
    try:
        if ext == ".pdf":
            from .nucleo import texto_pdf
            return texto_pdf(p, 2)
        if ext in (".docx", ".docm"):
            from piezas.leer_documentos import texto_docx
            return texto_docx(p)[:6000]
        if ext == ".txt":
            return p.read_text(encoding="utf-8", errors="ignore")[:6000]
    except Exception:  # noqa: BLE001
        return ""
    return ""


def _huella(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for trozo in iter(lambda: f.read(1 << 20), b""):
            h.update(trozo)
    return f"{p.stat().st_size}-{h.hexdigest()[:20]}"


def numeros_quipux(texto: str) -> list[str]:
    t = norm(texto).replace(" - ", "-")
    return sorted(set(NUMERO_QUIPUX.findall(t)))


class Revision:
    def __init__(self, cuadro: Cuadro, unidad: str, raiz: Path, clf: Clasificador | None = None):
        self.cuadro, self.unidad, self.raiz = cuadro, unidad, Path(raiz)
        self.clf = clf or Clasificador(cuadro, unidad)
        self.mias = {f.clave: f for f in cuadro.de_unidad(unidad)}
        self.archivos: list[Archivo] = []
        self.carpetas: dict[str, str] = {}       # carpeta relativa -> clave del cuadro ('' si no es del cuadro)

    # ---------------------------------------------------------------- carpeta -> cuadro
    def _unidad_de_nombre(self, nombre: str) -> str:
        n = re.sub(r"^\W*\d+[\W_]*", "", nombre)
        for u in dict.fromkeys(f.subseccion for f in self.mias.values()):
            corto = norm(u).replace("UNIDAD DE ", "")
            if u and (parecido(n, u) >= 0.85 or parecido(n, corto) >= 0.85):
                return u
        return ""

    def _clave_de_nombre(self, nombre: str, unidad: str = "") -> str:
        """«03 Monitoreo normativo» -> la subserie (o la serie si tiene una sola subserie en la unidad)."""
        n = re.sub(r"^\W*\d+[\W_]*", "", nombre)
        mejor, clave = 0.0, ""
        filas = [f for f in self.mias.values() if not unidad or f.subseccion == unidad]
        if not unidad:                                       # la unidad de la persona primero (empates)
            filas.sort(key=lambda f: f.clave not in self.clf.principal)
        for f in filas:
            for cand, peso in ((f.subserie, 1.0), (f.serie, 0.97)):
                if not cand:
                    continue
                s = parecido(n, cand) * peso
                if norm(cand) and norm(cand) in norm(n):
                    s = max(s, 0.9 * peso)
                if s > mejor:
                    mejor, clave = s, f.clave if cand == f.subserie else "SERIE:" + f.serie
        if mejor < PARECIDO_CARPETA:
            return ""
        if clave.startswith("SERIE:"):
            serie = clave[6:]
            subs = [f for f in filas if f.serie == serie]
            return subs[0].clave if len(subs) == 1 else clave
        return clave

    def ubicacion(self, rel_carpeta: Path) -> str:
        """La clave de la carpeta más profunda que se parece al cuadro."""
        actual, unidad = "", ""
        varias = len({f.subseccion for f in self.mias.values()}) > 1
        for i in range(1, len(rel_carpeta.parts) + 1):
            sub = str(Path(*rel_carpeta.parts[:i]))
            u = self._unidad_de_nombre(rel_carpeta.parts[i - 1]) if varias and not actual else ""
            if u:
                unidad = u
                self.carpetas.setdefault(sub, "UNIDAD:" + u)
                continue
            if sub not in self.carpetas:
                self.carpetas[sub] = self._clave_de_nombre(rel_carpeta.parts[i - 1], unidad)
            k = self.carpetas[sub]
            if k and not (k.startswith("SERIE:") and actual and not actual.startswith("SERIE:")):
                actual = k
        return actual

    # ---------------------------------------------------------------- revisar
    def revisar(self, t=None) -> list[Archivo]:
        todos = [p for p in self.raiz.rglob("*") if p.is_file() and p.name.lower() not in SALTAR
                 and not p.name.startswith(("~$", "_datos_archivo"))
                 and not es_registro(p.name)]
        for i, p in enumerate(todos):
            if t is not None:
                if getattr(t, "parar", False):
                    from piezas.quipux import QuipuxError
                    raise QuipuxError("Se detuvo.")
                t.avisar(i, len(todos), f"Revisando {p.name[:60]} ({i + 1} de {len(todos)})")
            rel = p.relative_to(self.raiz)
            a = Archivo(ruta=p, relativa=str(rel))
            a.actual = self.ubicacion(rel.parent)
            texto = _texto_archivo(p) if p.suffix.lower() in LEER else ""
            nombre = f"{p.stem} {' '.join(rel.parent.parts[-2:])}"
            r = self.clf.clasificar(f"{p.stem}", (nombre + "\n" + texto))
            a.sugerida, a.confianza, a.motivo = r.clave, r.confianza, r.motivo
            a.numeros = numeros_quipux(p.stem + " " + texto[:3000])
            try:
                a.huella = _huella(p)
            except OSError:
                a.huella = ""
            a.veredicto = self._veredicto(a)
            self.archivos.append(a)
        return self.archivos

    def _veredicto(self, a: Archivo) -> str:
        act = a.actual
        if act.startswith("SERIE:"):
            serie = act[6:]
            if a.sugerida in self.mias and self.mias[a.sugerida].serie == serie:
                return "Bien ubicado (en la serie; falta la carpeta de la subserie)"
        if act and a.sugerida == act:
            return "Bien ubicado"
        if act and not act.startswith("SERIE:") and (not a.sugerida or a.confianza == "baja"):
            return "Bien ubicado (no se pudo confirmar por el contenido)"
        if a.sugerida == NO_CORRESPONDE:
            return "No es de la unidad" if a.confianza != "baja" else "Revisar: no se sabe de qué trata"
        destino = self.mias.get(a.sugerida)
        n = destino.subserie if destino else a.sugerida
        if destino and len({f.subseccion for f in self.mias.values()}) > 1:
            n += f" ({destino.subseccion})"
        if act:
            return f"Revisar: parece de «{n}»"
        return f"Fuera del cuadro: iría en «{n}»"

    # ---------------------------------------------------------------- resúmenes
    def repetidos(self) -> list[list[Archivo]]:
        g = defaultdict(list)
        for a in self.archivos:
            if a.huella:
                g[a.huella].append(a)
        return [v for v in g.values() if len(v) > 1]

    def faltan_de_quipux(self, docs: list[dict]) -> list[dict]:
        """Enviados que corresponden a la unidad y cuyo número no aparece en ningún archivo de sus carpetas."""
        tienen = set()
        for a in self.archivos:
            tienen.update(norm(x) for x in a.numeros)
            tienen.add(norm(a.ruta.stem).replace(" ", ""))
        out = []
        for d in docs:
            num = norm(d.get("numero", "")).replace(" ", "")
            if not num or d.get("clase") in (NO_CORRESPONDE, "", None):
                continue
            if not any(num in x for x in tienen):
                out.append(d)
        return out

    def excel(self, ruta: Path, docs_quipux: list[dict] | None = None) -> Path:
        def nombre(k):
            if k.startswith("SERIE:"):
                return f"Serie {k[6:]}"
            if k.startswith("UNIDAD:"):
                return k[7:]
            f = self.cuadro.por_clave.get(k)
            return f"{f.serie} › {f.subserie}" if f else (k or "—")
        cont = defaultdict(int)
        for a in self.archivos:
            cont[a.veredicto.split(":")[0].split(" (")[0]] += 1
        res = excel.Hoja("RESUMEN", [("Qué", 46), ("Cuántos", 12)],
                         filas=[["Archivos revisados", len(self.archivos)]] + [[k, v] for k, v in sorted(cont.items())])
        subs = excel.Hoja("SUBSERIES", [("Serie", 34), ("Subserie", 40), ("Ya están ahí", 12),
                                        ("Deberían estar (según contenido)", 16), ("¿Tiene carpeta?", 12)])
        for f in self.mias.values():
            ya = sum(1 for a in self.archivos if a.actual == f.clave)
            deb = sum(1 for a in self.archivos if a.sugerida == f.clave)
            tiene = any(v == f.clave for v in self.carpetas.values())
            subs.filas.append([f.serie, f.subserie, ya, deb, "Sí" if tiene else "No"])
            if not tiene:
                subs.amarillas.add((len(subs.filas) - 1, 4))
        arch = excel.Hoja("ARCHIVOS", [("Archivo", 60), ("Está en (cuadro)", 40), ("Según de qué trata", 40),
                                       ("Confianza", 10), ("Veredicto", 40), ("Por qué", 40), ("Números Quipux", 30)])
        for a in sorted(self.archivos, key=lambda a: a.relativa):
            arch.filas.append([a.relativa, nombre(a.actual), nombre(a.sugerida) if a.sugerida != NO_CORRESPONDE
                               else NO_CORRESPONDE, a.confianza, a.veredicto, a.motivo, ", ".join(a.numeros)])
            if not a.veredicto.startswith("Bien"):
                arch.amarillas.update({(len(arch.filas) - 1, 4)})
        carp = excel.Hoja("CARPETAS", [("Carpeta", 70), ("Es del cuadro", 50)])
        for c, k in sorted(self.carpetas.items()):
            carp.filas.append([c, nombre(k) if k else "No (no se parece a ninguna serie/subserie)"])
            if not k:
                carp.amarillas.add((len(carp.filas) - 1, 1))
        rep = excel.Hoja("REPETIDOS", [("Grupo", 8), ("Archivo", 90)])
        for i, g in enumerate(self.repetidos(), 1):
            for a in g:
                rep.filas.append([i, a.relativa])
        hojas = [res, subs, arch, carp, rep]
        if docs_quipux:
            fal = excel.Hoja("FALTAN_DE_QUIPUX", [("Fecha", 11), ("Número", 28), ("Asunto", 70), ("Subserie", 40)])
            for d in self.faltan_de_quipux(docs_quipux):
                fal.filas.append([d.get("fecha"), d.get("numero"), d.get("asunto"), nombre(d.get("clase", ""))])
            hojas.append(fal)
        return excel.guardar(hojas, ruta)

    def copia_ordenada(self, destino: Path, t=None) -> dict:
        """Copia (no mueve) cada archivo a Subsección\\Serie\\Subserie\\ según el veredicto. Lo que no es de la unidad
        o no se sabe va a «_REVISAR». Los originales no se tocan."""
        destino = Path(destino)
        from .nucleo import largo, nombre_corto
        n, revisar = 0, 0
        for i, a in enumerate(self.archivos):
            if t is not None:
                t.avisar(i, len(self.archivos), f"Copiando {a.ruta.name[:60]}")
            k = a.actual if a.veredicto.startswith("Bien") and not a.actual.startswith("SERIE:") else a.sugerida
            f: Fila | None = self.mias.get(k)
            if f is None:
                carpeta = destino / "_REVISAR" / (Path(a.relativa).parent)
                revisar += 1
            else:
                carpeta = destino.joinpath(*[rutas.nombre_archivo_seguro(p, 60) for p in f.carpetas()])
            os.makedirs(largo(carpeta), exist_ok=True)
            nombre = nombre_corto(a.ruta.name, max(40, 250 - len(os.path.abspath(str(carpeta)))))
            final, j = Path(largo(carpeta / nombre)), 2
            while final.exists():
                if a.huella and _huella(final) == a.huella:
                    break                                   # el mismo archivo ya está: no se repite
                final = Path(largo(carpeta / f"{Path(nombre).stem} ({j}){Path(nombre).suffix}"))
                j += 1
            if not final.exists():
                shutil.copy2(largo(a.ruta), final)
            n += 1
        return {"copiados": n, "revisar": revisar, "destino": destino}


__all__ = ["Revision", "numeros_quipux"]

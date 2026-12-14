# -*- coding: utf-8 -*-
"""Barrio por coordenada, a partir de los polígonos extraídos de
'mapas_de_barrios_y_comunidades.pdf' (GeoPDF de Avalúos y Catastros).
Python puro (sin librerias extra). La vista de hoja usa PyMuPDF si esta instalado."""
import gzip, json, os, collections, base64


def _importar_fitz():
    try:
        import pymupdf as fitz
        return fitz
    except Exception:
        pass
    try:
        import fitz
        if hasattr(fitz, "open") and hasattr(fitz, "Matrix"):
            return fitz
    except Exception:
        pass
    return None


class Mapas:
    def __init__(self, carpeta):
        self.ok = False
        ruta = os.path.join(carpeta, "barrios_ibarra.json.gz")
        if not os.path.exists(ruta):
            return
        with gzip.open(ruta, "rt", encoding="utf-8") as f:
            D = json.load(f)
        self.k = D["escala"]
        self.pol = D["poligonos"]          # [nombre, pagina, extension, ambiguo, bbox, anillos]
        self.pag = {int(k): v for k, v in D["paginas"].items()}   # lat0, lat1, lon0, lon1
        self.tit = {int(k): v for k, v in D["titulos"].items()}
        # indice por celdas de 0.01 grados
        self.celdas = collections.defaultdict(list)
        for i, p in enumerate(self.pol):
            x0, y0, x1, y1 = p[4]
            for cx in range(int(x0 * 100) - 1, int(x1 * 100) + 1):
                for cy in range(int(y0 * 100) - 1, int(y1 * 100) + 1):
                    self.celdas[(cx, cy)].append(i)
        self.pdf = None
        for nombre in os.listdir(carpeta):
            if nombre.lower().endswith(".pdf"):
                self.pdf = os.path.join(carpeta, nombre)
                break
        self.ok = True

    @staticmethod
    def _dentro(x, y, anillos, k):
        X, Y = x * k, y * k
        dentro = False
        for r in anillos:
            n = len(r) // 2
            j = n - 1
            for i in range(n):
                xi, yi, xj, yj = r[2 * i], r[2 * i + 1], r[2 * j], r[2 * j + 1]
                if (yi > Y) != (yj > Y) and X < (xj - xi) * (Y - yi) / ((yj - yi) or 1e-12) + xi:
                    dentro = not dentro
                j = i
        return dentro

    def barrio(self, lat, lon, n=3):
        """Lista [(nombre_pdf, confianza 0-1, pagina)] ordenada."""
        if not self.ok:
            return []
        cand = self.celdas.get((int(lon * 100) if lon >= 0 else int(lon * 100) - 1,
                                int(lat * 100) if lat >= 0 else int(lat * 100) - 1), [])
        cand = set(cand) | set(self.celdas.get((int(lon * 100), int(lat * 100)), []))
        w = collections.defaultdict(float); mejor_pag = {}
        for i in cand:
            nom, pg, ext, amb, bb, an = self.pol[i]
            if not (bb[0] <= lon <= bb[2] and bb[1] <= lat <= bb[3]):
                continue
            if self._dentro(lon, lat, an, self.k):
                peso = (0.3 if amb else 1.0) / ext
                w[nom] += peso
                if nom not in mejor_pag or ext < mejor_pag[nom][1]:
                    mejor_pag[nom] = (pg, ext)
        tot = sum(w.values()) or 1
        res = sorted(w.items(), key=lambda x: -x[1])[:n]
        return [(nom, round(v / tot, 2), mejor_pag[nom][0]) for nom, v in res]

    def hojas(self, lat, lon):
        """Paginas que cubren el punto, de mas detalle a menos."""
        hs = [(v[1] - v[0]) * (v[3] - v[2]) for v in []]
        hs = [(pg, (v[1] - v[0]) * (v[3] - v[2])) for pg, v in self.pag.items()
              if v[0] <= lat <= v[1] and v[2] <= lon <= v[3]]
        return [pg for pg, _ in sorted(hs, key=lambda x: x[1])]

    def imagen_hoja(self, pagina, lat, lon, ancho=900):
        """PNG (data URL) del mapa de la hoja con un punto rojo en la coordenada."""
        if not self.pdf:
            return None, "No esta el PDF de mapas en la carpeta MAPAS"
        fitz = _importar_fitz()
        if fitz is None:
            return None, "FALTA_PYMUPDF"
        import re
        doc = fitz.open(self.pdf)
        page = doc[pagina - 1]
        vp = doc.xref_get_key(page.xref, "VP")[1].replace("\n", " ")
        best = None
        for m in re.finditer(r"/BBox\[\s*([\d.\s-]+)\]/Measure (\d+) 0 R", vp):
            bb = [float(x) for x in m.group(1).split()]
            area = abs((bb[2] - bb[0]) * (bb[3] - bb[1]))
            if best is None or area > best[0]:
                best = (area, bb, int(m.group(2)))
        _, bb, mx = best
        ms = doc.xref_object(mx)
        g = [float(x) for x in re.search(r"/GPTS \[([^\]]+)\]", ms).group(1).split()]
        la_s, la_n = min(g[0::2]), max(g[0::2]); lo_w, lo_e = min(g[1::2]), max(g[1::2])
        u = (lon - lo_w) / (lo_e - lo_w); v = (la_n - lat) / (la_n - la_s)
        x1, y1, x2, y2 = bb; H = page.rect.height
        x = x1 + u * (x2 - x1); y = H - (y1 + v * (y2 - y1))
        clip = fitz.Rect(x1, H - y1, x2, H - y2)
        z = ancho / clip.width
        shape = page.new_shape()
        for r, col in ((9, (1, 1, 1)), (6, (1, 0, 0))):
            shape.draw_circle(fitz.Point(x, y), r)
            shape.finish(color=(1, 1, 1) if r == 9 else (0.6, 0, 0), fill=col, width=1.5)
        shape.draw_circle(fitz.Point(x, y), 22)
        shape.finish(color=(1, 0, 0), width=2.5)
        shape.commit()
        pix = page.get_pixmap(matrix=fitz.Matrix(z, z), clip=clip)
        png = pix.tobytes("png")
        return "data:image/png;base64," + base64.b64encode(png).decode(), "Hoja %d: %s" % (pagina, self.tit.get(pagina, ""))


    def diagnostico_visor(self, instalar=True, log=print):
        """Revisa al arrancar que el visor de hojas pueda funcionar. Si falta PyMuPDF, intenta instalarlo."""
        if not self.ok:
            return False
        if not self.pdf:
            log("Visor de hojas: NO hay PDF en la carpeta MAPAS (copie mapas_de_barrios_y_comunidades.pdf). El barrio automatico SI funciona.")
            return False
        fitz = _importar_fitz()
        if fitz is None:
            log("Visor de hojas: sin PyMuPDF. Las hojas se abriran en el lector de PDF del navegador (sin punto rojo).")
            return False
        try:
            d = fitz.open(self.pdf); n = d.page_count; d.close()
            log("Visor de hojas: OK (%d hojas)." % n)
            return True
        except Exception as e:
            log("Visor de hojas: el PDF no se pudo abrir (%r). ¿Se copio completo? Debe pesar unos 56 MB." % e)
            return False

    def abrir_externo(self, pagina):
        """Plan B: abre el PDF en esa pagina con el lector de PDF de Edge/Chrome (sin punto rojo)."""
        if not self.pdf:
            return False
        url = "file:///" + os.path.abspath(self.pdf).replace("\\", "/").replace(" ", "%20") + "#page=%d" % pagina
        try:   # sin ventanas negras: se abre el navegador directamente, nunca con cmd /c start
            from piezas import sin_consola
            from .asistente import buscar_exe
            for nav in ("msedge", "chrome"):
                exe = buscar_exe(nav) if os.name == "nt" else None
                if exe:
                    sin_consola.abrir([exe, url])
                    return True
        except Exception:
            pass
        try:
            os.startfile(self.pdf)
            return True
        except Exception:
            return False

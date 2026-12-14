# -*- coding: utf-8 -*-
"""
ASISTENTE DE UBICACION DE ACTORES - GAD Ibarra (SIGM)

Que hace:
  * Abre el SIGM en Edge/Chrome y, en "Registro de Ubicacion de Actores",
    muestra un panel que te lleva persona por persona (Excel -> sistema).
  * Selecciona la persona, busca su direccion y sugiere el barrio.
  * Cuando TU presionas Guardar/Actualizar, lee lo que se guardo y
    actualiza los Excel (lat/long + OK, barrio + OK, LIBRO 1) y el registro.

Lo que NUNCA hace:
  * No presiona Guardar/Actualizar ni Eliminar, ni envia nada al sistema.
    Solo "escucha" el guardado que haces tu.
"""
import csv
import datetime as dt
import json
import os
import re
import shutil
import time
import unicodedata
import difflib
from urllib.parse import urlparse, parse_qs

import openpyxl
from openpyxl.styles import PatternFill

from .mapas import Mapas
from . import reporte

# Carpetas: las pone configurar() (datos en Documentos\Asistente de actores, mapas dentro del programa)
BASE = DIR_EXCEL = DIR_RESP = DIR_REG = DIR_RESERV = DIR_REPORTES = DIR_MAPAS = ""
PANEL_JS = ""
MODO_REVISION = False
ESTADO = ""
SALIDA = print          # la ventana la cambia para mostrar los mensajes
HOJA_PRINCIPAL = "DireccionMunicipio"   # su hoja de revision se sigue llamando "REVISION MANUAL"


def nombre_archivo(hoja):
    return re.sub(r"[^A-Za-z0-9]+", "_", hoja or "").strip("_") or "hoja"


def configurar(trabajo, mapas, panel_js, hoja, modo_revision=False):
    """trabajo = carpeta de datos del usuario; hoja = pestana con la que se trabaja.
    Cada pestana lleva su propio avance (REGISTROS\\estado_<pestana>.json)."""
    global BASE, DIR_EXCEL, DIR_RESP, DIR_REG, DIR_RESERV, DIR_REPORTES, DIR_MAPAS, PANEL_JS, MODO_REVISION, ESTADO
    BASE = DIR_EXCEL = str(trabajo)
    DIR_RESP = os.path.join(BASE, "RESPALDOS")
    DIR_REG = os.path.join(BASE, "REGISTROS")
    DIR_RESERV = os.path.join(BASE, "RESERVADOS")
    DIR_REPORTES = os.path.join(BASE, "REPORTES")
    DIR_MAPAS = str(mapas)
    PANEL_JS = str(panel_js)
    MODO_REVISION = bool(modo_revision)
    for d in (DIR_RESP, DIR_REG, DIR_RESERV, DIR_REPORTES):
        os.makedirs(d, exist_ok=True)
    nom = nombre_archivo(hoja)
    if hoja == HOJA_PRINCIPAL and not os.path.exists(os.path.join(DIR_REG, "estado_%s.json" % nom)):
        # avance que ya traia la version de la flash (DireccionMunicipio)
        viejo = os.path.join(DIR_REG, "estado_revision.json" if MODO_REVISION else "estado_asistente.json")
        if os.path.exists(viejo):
            shutil.copy2(viejo, os.path.join(DIR_REG, "estado_%s%s.json" % (nom, "_revision" if MODO_REVISION else "")))
    ESTADO = os.path.join(DIR_REG, "estado_%s%s.json" % (nom, "_revision" if MODO_REVISION else ""))


AMARILLO = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")


# ------------------------------------------------------------------ util
def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9]+", " ", s).strip()


def ahora():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def log(msg):
    try:
        SALIDA("[%s] %s" % (dt.datetime.now().strftime("%H:%M:%S"), msg))
    except Exception:
        pass


def sin_direccion(d):
    return norm(d) in ("", "SD", "S D", "SC", "S C", "SN", "S N", "NO", "NINGUNA", "NO HAY", "NONE")


def es_ok(v):
    return norm(v) == "OK"


def limpiar_direccion(d):
    """Variantes de busqueda para OpenStreetMap."""
    d = str(d or "").strip()
    out = []
    if not d:
        return out
    out.append(d)
    c = re.sub(r"\(.*?\)", " ", d)
    c = re.sub(r"\b(N[°ºO]\.?\s*)?\d+[\-–]\d+\b", " ", c)          # 02-028, 4-50
    c = re.sub(r"\bS\s*/\s*N\b|\bCASA\s*\d+\w*|\bLOTE\s*\d+\w*|\bDPTO\.?\s*\w+|\bPISO\s*\d+", " ", c, flags=re.I)
    c = re.sub(r"\bAV\s*\.?\s+", "Avenida ", c, flags=re.I)
    c = re.sub(r"\bCDLA\.?\s+", "Ciudadela ", c, flags=re.I)
    c = re.sub(r"\bURB\.?\s+", "Urbanizacion ", c, flags=re.I)
    c = re.sub(r"\s+", " ", c).strip(" ,.-")
    if c and norm(c) != norm(d):
        out.append(c)
    primera = re.split(r"\s+Y\s+|,|\s+ENTRE\s+|\s+-\s+", c, flags=re.I)[0].strip()
    if primera and norm(primera) not in [norm(x) for x in out] and len(primera) > 4:
        out.append(primera)
    return out


# ----------------------------------------------------------------- Excel
class Excels:
    def __init__(self, cfg):
        l1 = cfg["excel"].get("libro1", "").strip()
        self.f_libro1 = os.path.join(DIR_EXCEL, l1) if l1 else None      # LIBRO 1 es opcional
        self.f_datos = os.path.join(DIR_EXCEL, cfg["excel"]["datos"])
        self.hoja_u = cfg["excel"].get("hoja_ubicacion", "").strip()
        self.hoja_s = cfg["excel"].get("hoja_sinbarrio", "AUTO").strip()
        for f in (self.f_libro1, self.f_datos):
            if f and not os.path.exists(f):
                raise SystemExit("No encuentro el Excel: %s\nElíjalo otra vez con el botón «Elegir Excel…»." % f)
        self.pintar = cfg["opciones"].get("pintar_libro1", "si").lower().startswith("s")
        self.pendientes_escritura = []   # escrituras que fallaron (Excel abierto)
        self.cargar()

    @staticmethod
    def _hoja_vacia(cab):
        """Hoja en memoria (no se guarda) para cuando no hay LIBRO 1 o pestana de barrios."""
        ws = openpyxl.Workbook().active
        ws.append(cab)
        return ws

    def cargar(self):
        self.wb_d = openpyxl.load_workbook(self.f_datos)
        if self.f_libro1:
            self.wb_l = openpyxl.load_workbook(self.f_libro1)
            self.ws_l = self.wb_l.worksheets[0]
        else:
            self.wb_l = None
            self.ws_l = self._hoja_vacia(["apellidos", "nombres", "barrio", "Columna1"])
        # pestana de coordenadas: la indicada en config.ini, o la que contenga "UBICACION"
        if self.hoja_u:
            if self.hoja_u not in self.wb_d.sheetnames:
                raise SystemExit("No encuentro la pestana '%s' en %s. Pestanas: %s"
                                 % (self.hoja_u, os.path.basename(self.f_datos), self.wb_d.sheetnames))
            self.ws_u = self.wb_d[self.hoja_u]
        else:
            self.ws_u = self._hoja(self.wb_d, "UBICACION")
        # pestana de barrios: opcional
        if self.hoja_s.upper() in ("", "NO", "NINGUNA"):
            self.ws_s = None
        elif self.hoja_s.upper() == "AUTO":
            self.ws_s = next((w for w in self.wb_d.worksheets if "SINBARRIO" in norm(w.title).replace(" ", "")), None) \
                if not self.hoja_u else None
        else:
            self.ws_s = self.wb_d[self.hoja_s]
        self.barrio_en_u = self.ws_s is None
        if self.ws_s is None:
            self.ws_s = self._hoja_vacia(["apellidos", "nombres", "barrio", "Columna1"])
        self.col_u = self._cols(self.ws_u)
        # si la pestana no tiene columnas de barrio / OK, se agregan al final
        nuevas = []
        if self.barrio_en_u and "barrio" not in self.col_u:
            nuevas.append("Barrio")
        if "columna1" not in self.col_u:
            nuevas.append("Columna1")
        for t in nuevas:
            col = max(self.col_u.values()) + 1
            self.ws_u.cell(1, col).value = t
            self.col_u = self._cols(self.ws_u)
        if nuevas:
            log("Se agregaron las columnas %s a la pestana %s (ahi se escribe el barrio y el OK)." % (nuevas, self.ws_u.title))
        self.col_s = self._cols(self.ws_s)
        self.col_l = self._cols(self.ws_l)

    @staticmethod
    def _hoja(wb, clave):
        for ws in wb.worksheets:
            if clave in norm(ws.title).replace(" ", ""):
                return ws
        raise SystemExit("No encuentro la pestana que contiene '%s' en %s" % (clave, wb.sheetnames))

    @staticmethod
    def _cols(ws):
        cols = {}
        for c in ws[1]:
            k = norm(c.value).lower()
            if k and k not in cols:
                cols[k] = c.column
        return cols

    def filas(self, ws, cols):
        out = []
        for r in range(2, ws.max_row + 1):
            ap = ws.cell(r, cols["apellidos"]).value
            if not ap or not str(ap).strip():
                continue
            d = {"fila": r}
            for k, c in cols.items():
                d[k] = ws.cell(r, c).value
            out.append(d)
        return out

    revision = None

    def _escribir_revision(self):
        if self.revision is None:
            return
        nombre = "REVISION MANUAL" if self.ws_u.title == HOJA_PRINCIPAL else ("REVISION " + self.ws_u.title)[:31]
        if nombre in self.wb_d.sheetnames:
            del self.wb_d[nombre]
        ws = self.wb_d.create_sheet(nombre)
        cab = ["motivo", "apellidos", "nombres", "direccion_excel", "fila_excel", "id_sistema",
               "direccion_sistema", "barrio_sistema", "coordenada_sistema", "cedula_sistema", "estado"]
        ws.append(cab)
        for f in self.revision:
            ws.append(f)
        for c, ancho in zip("ABCDEFGHIJK", (34, 24, 22, 40, 10, 10, 40, 32, 26, 13, 30)):
            ws.column_dimensions[c].width = ancho
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    def guardar_revision(self):
        """Escribe solo la hoja de revision (al iniciar y al marcar pendientes)."""
        self.pendientes_escritura.append({"u_filas": [], "s_filas": [], "l_filas": [], "lat": "", "lon": "", "barrio": ""})
        return self.reintentar()

    def respaldar(self):
        carpeta = os.path.join(DIR_RESP, dt.datetime.now().strftime("%Y-%m-%d_%H%M%S"))
        os.makedirs(carpeta, exist_ok=True)
        for f in (self.f_libro1, self.f_datos):
            if f:
                shutil.copy2(f, carpeta)
        log("Respaldo de los Excel en: %s" % carpeta)

    def escribir(self, cambio):
        """cambio = dict(u_filas, s_filas, l_filas, lat, lon, barrio)"""
        self.pendientes_escritura.append(cambio)
        return self.reintentar()

    def reintentar(self):
        if not self.pendientes_escritura:
            return True
        for cambio in self.pendientes_escritura:
            for r in cambio["u_filas"]:
                self.ws_u.cell(r, self.col_u["latitud"]).value = cambio["lat"]
                self.ws_u.cell(r, self.col_u["longitud"]).value = cambio["lon"]
                self.ws_u.cell(r, self.col_u.get("columna1", 6)).value = "OK"
                if self.barrio_en_u and cambio["barrio"] and "barrio" in self.col_u:
                    self.ws_u.cell(r, self.col_u["barrio"]).value = cambio["barrio"]
            for r in cambio["s_filas"]:
                if cambio["barrio"]:
                    self.ws_s.cell(r, self.col_s["barrio"]).value = cambio["barrio"]
                    self.ws_s.cell(r, self.col_s.get("columna1", 4)).value = "OK"
            if not cambio["l_filas"] and cambio.get("agregar_libro1"):
                # persona que no estaba en LIBRO 1: se agrega al final (LIBRO 1 va creciendo)
                ap, no = cambio["agregar_libro1"]
                clave = (norm(ap), norm(no))
                fila = None
                ultima = 1
                for r in range(2, self.ws_l.max_row + 1):
                    v = self.ws_l.cell(r, self.col_l["apellidos"]).value
                    if v and str(v).strip():
                        ultima = r
                        if (norm(v), norm(self.ws_l.cell(r, self.col_l["nombres"]).value)) == clave:
                            fila = r
                if fila is None:
                    fila = ultima + 1
                    self.ws_l.cell(fila, self.col_l["apellidos"]).value = ap
                    self.ws_l.cell(fila, self.col_l["nombres"]).value = no
                    if "columna1" in self.col_l:
                        self.ws_l.cell(fila, self.col_l["columna1"]).value = "AGREGADO " + dt.datetime.now().strftime("%Y-%m-%d")
                cambio["l_filas"].append(fila)   # misma lista que la persona: ya queda en LIBRO 1
            for r in cambio["l_filas"]:
                if cambio["barrio"]:
                    self.ws_l.cell(r, self.col_l["barrio"]).value = cambio["barrio"]
                if self.pintar:
                    for c in range(1, max(self.ws_l.max_column, 5) + 1):
                        self.ws_l.cell(r, c).fill = AMARILLO
        self._escribir_revision()
        try:
            self.wb_d.save(self.f_datos)
            if self.wb_l is not None:
                self.wb_l.save(self.f_libro1)
        except PermissionError:
            return False
        self.pendientes_escritura = []
        return True


# ------------------------------------------------------------ Asistente
class Asistente:
    def __init__(self, cfg):
        self.cfg = cfg
        lat, lon = [x.strip() for x in cfg["opciones"]["coord_defecto"].split(",")]
        self.coord_def = (lat, lon)
        self.auto_buscar = cfg["opciones"].get("buscar_direccion_auto", "si").lower().startswith("s")
        self.agregar_libro1 = cfg["opciones"].get("agregar_a_libro1", "si").lower().startswith("s")
        if MODO_REVISION:
            self.auto_buscar = False   # en revision se muestra la coordenada ya guardada
        self.ex = Excels(cfg)
        if self.ex.wb_l is None:
            self.agregar_libro1 = False
        self.ex.respaldar()
        os.makedirs(DIR_REG, exist_ok=True)
        self.estado = {"idx": 0, "hechos": {}, "pendientes": {}, "revisados": {}}
        if MODO_REVISION:
            log("MODO REVISION: se recorre LIBRO 1 desde el inicio, incluidos los que ya tienen OK.")
        if os.path.exists(ESTADO):
            try:
                self.estado.update(json.load(open(ESTADO, encoding="utf-8")))
            except Exception:
                pass
        self.personas = None
        self.por_id = {}
        self.barrios = []
        self.items = []
        self.avisos = []
        self.ultimo = ""
        self.auto_hecho = None
        self.ultimo_guardado_id = None
        self.acciones = []
        self.render_pendiente = True
        self.fr = None
        self.recargar = False
        self.url_actores = None
        self.mapas = Mapas(DIR_MAPAS)
        if self.mapas.ok:
            log("Mapas de barrios cargados (%d poligonos). PDF para ver hojas: %s"
                % (len(self.mapas.pol), "SI" if self.mapas.pdf else "NO (copie el PDF a la carpeta MAPAS)"))
        else:
            log("No encontre los mapas de barrios: no habra barrio automatico por mapa.")
        if self.mapas.ok:
            self.mapas.diagnostico_visor(log=log)

    # ---------- persistencia
    def guardar_estado(self):
        tmp = ESTADO + ".tmp"
        json.dump(self.estado, open(tmp, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        os.replace(tmp, ESTADO)

    def registrar(self, archivo, fila, cab):
        ruta = os.path.join(DIR_REG, archivo)
        nuevo = not os.path.exists(ruta)
        with open(ruta, "a", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            if nuevo:
                w.writerow(cab)
            w.writerow(fila)

    def aviso(self, txt, tipo="error"):
        self.avisos = [a for a in self.avisos if a["txt"] != txt][-3:] + [{"txt": txt, "tipo": tipo}]
        self.render_pendiente = True
        log(txt)

    # ---------- datos del sistema
    def cargar_sistema(self, personas, barrios):
        self.personas = personas
        self.por_id = {str(p["id"]): p for p in personas}
        self.barrios = [b for b in barrios if b["v"]]
        cuenta = {}
        for p in personas:
            k = "%s,%s" % (p.get("latitud"), p.get("longitud"))
            cuenta[k] = cuenta.get(k, 0) + 1
        self.coords_repetidas = {k: v for k, v in cuenta.items() if v >= 3}
        if not self.items:
            self.construir_cola()
            if not self.ex.guardar_revision():
                self.aviso("No pude escribir la hoja REVISION MANUAL (¿Excel abierto?). Lo reintento solo.")

    def hacer_reporte(self, abrir=False):
        """Excel con el estado real del sistema: faltan / georreferenciados / sin barrio / revisar."""
        if not self.personas:
            return None
        excel_por_id = {}
        for it in self.items:
            exactos = self.idx_sis.get(tuple(it["clave"].split("|")), []) if hasattr(self, "idx_sis") else []
            for p in exactos:
                excel_por_id[str(p["id"])] = (it["u_filas"], "OK" if self.hecho(it) else "")
        ruta, r = reporte.generar(self.personas, self.coord_def, self.mapas, excel_por_id,
                                  getattr(self, "ids_reservados", {}), DIR_REPORTES)
        log("REPORTE DEL SISTEMA: %d personas · georreferenciadas %d · FALTAN %d (sin dirección %d) · "
            "revisar %d · sin barrio %d · barrio distinto al mapa %d"
            % (r["total"], r["georef"], r["faltan"], r["sin_dir"], r["revisar"], r["sin_barrio"], r["no_coincide"]))
        log("Reporte guardado en: %s" % ruta)
        if abrir:
            try:
                os.startfile(ruta)
            except Exception:
                pass
        self.aviso("📊 Reporte: %d georreferenciadas, FALTAN %d de %d. Archivo en la carpeta REPORTES."
                   % (r["georef"], r["faltan"], r["total"]), "ok")
        return ruta

    def barrio_por_texto(self, texto, n=3):
        t = norm(texto)
        if not t or t in ("NO HAY", "YA SE ENCUENTRA REGISTRADO"):
            return []
        res = []
        for b in self.barrios:
            nb = norm(b["t"].split(" - ")[0])
            nb2 = re.sub(r"^(BARRIO|COMUNIDAD|CIUDADELA|URBANIZACION) ", "", nb)
            r = max(difflib.SequenceMatcher(None, t, nb).ratio(), difflib.SequenceMatcher(None, t, nb2).ratio())
            if t == nb or t == nb2:
                r = 1.0
            res.append((r, b))
        res.sort(key=lambda x: -x[0])
        return [b for r, b in res[:n] if r >= 0.72]

    def opcion_sistema(self, nombre_pdf):
        """Opciones del sistema (sector2) que corresponden a un nombre del PDF."""
        quita = lambda x: re.sub(r"^(BARRIO|COMUNIDAD|COMUNA|CIUDADELA|URBANIZACION|LOTIZACION) ", "", x)
        t = quita(norm(nombre_pdf))
        res = []
        for b in self.barrios:
            nb = quita(norm(b["t"].split(" - ")[0]))
            r = 1.0 if nb == t else difflib.SequenceMatcher(None, t, nb).ratio()
            if r >= 0.82:
                res.append((r, b))
        res.sort(key=lambda x: -x[0])
        return [b for r, b in res[:2]]

    def sugerencias_mapa(self, lat, lon):
        if not self.mapas.ok:
            return {"ok": False}
        out = []
        for nom, conf, pag in self.mapas.barrio(lat, lon):
            ops = self.opcion_sistema(nom)
            out.append({"pdf": nom, "conf": conf, "pag": pag, "ops": ops})
        return {"ok": True, "lat": lat, "lon": lon, "sug": out, "hojas": self.mapas.hojas(lat, lon)[:8],
                "pdf": bool(self.mapas.pdf)}

    def barrio_en_direccion(self, direccion):
        """Barrio/comunidad escrito dentro de la direccion (solo nombres largos, para evitar
        confundir calles como 'Jose Joaquin Olmedo' con barrios)."""
        t = " %s " % norm(direccion)
        out = []
        # si parece direccion de calles (Av., Calle, "X y Y", numeros) no sugerir: los nombres
        # de calles coinciden con nombres de barrios y confunden
        if re.search(r"\b(AV|AVENIDA|CALLE|CARRERA|PASAJE|PSJ)\b| Y |\d", t):
            return out
        for b in self.barrios:
            nb = norm(b["t"].split(" - ")[0])
            nb2 = re.sub(r"^(BARRIO|COMUNIDAD|CIUDADELA|URBANIZACION) ", "", nb)
            for cand in (nb, nb2):
                if len(cand) >= 9 and (" %s " % cand) in t:
                    if b not in out:
                        out.append(b)
                    break
        return out[:3]

    def cargar_reservados(self):
        """Personas que trabaja OTRA companera: {clave: dueno}.
        - Cada Excel en la carpeta RESERVADOS: el nombre del archivo es el dueno (KARI.xlsx -> KARI).
          * Si es un DatosActualizar completo: se reservan las filas que ella ya trabajo
            (OK en Columna1 o coordenada distinta de la por defecto) en ActoresUbicacionMunicipio,
            y las que tienen barrio u OK en ActoresSinBarrio.
          * Cualquier otra hoja con columnas apellidos/nombres: se reservan TODAS sus filas.
        - config.ini [opciones] filas_reservadas = 126-230, 300-310  (filas de TU ActoresUbicacionMunicipio)"""
        res = {}
        limpio = lambda v: re.sub(r"\s+", " ", str(v or "")).strip().upper()
        mio_u = {}
        for d in self.ex.filas(self.ex.ws_u, self.ex.col_u):
            mio_u.setdefault("%s|%s" % (norm(d.get("apellidos")), norm(d.get("nombres"))), set()).add(
                (limpio(d.get("latitud")), limpio(d.get("longitud")), es_ok(d.get("columna1"))))
        mio_s = {}
        for d in self.ex.filas(self.ex.ws_s, self.ex.col_s):
            mio_s.setdefault("%s|%s" % (norm(d.get("apellidos")), norm(d.get("nombres"))), set()).add(
                (limpio(d.get("barrio")), es_ok(d.get("columna1"))))
        if os.path.isdir(DIR_RESERV):
            for nombre in sorted(os.listdir(DIR_RESERV)):
                if not nombre.lower().endswith((".xlsx", ".xlsm")) or nombre.startswith("~$"):
                    continue
                dueno = os.path.splitext(nombre)[0].strip().upper()
                try:
                    wb = openpyxl.load_workbook(os.path.join(DIR_RESERV, nombre), read_only=True, data_only=True)
                except Exception as e:
                    log("No pude leer RESERVADOS\\%s: %r" % (nombre, e))
                    continue
                completo = any("UBICACION" in norm(w.title).replace(" ", "") for w in wb.worksheets)
                n0 = len(res)
                for ws in wb.worksheets:
                    t = norm(ws.title).replace(" ", "")
                    if "REVISION" in t:
                        continue
                    filas = ws.iter_rows(values_only=True)
                    cab = next(filas, None)
                    if not cab:
                        continue
                    cols = {norm(c).lower(): i for i, c in enumerate(cab) if c}
                    if "apellidos" not in cols or "nombres" not in cols:
                        continue
                    for r in filas:
                        if not r or not r[cols["apellidos"]]:
                            continue
                        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
                        if completo:
                            # solo lo que ELLA tiene distinto de tu archivo (lo comun de base no cuenta)
                            kk = "%s|%s" % (norm(get("apellidos")), norm(get("nombres")))
                            if "UBICACION" in t:
                                trabajado = es_ok(get("columna1")) or (
                                    get("latitud") and (str(get("latitud")).strip(), str(get("longitud")).strip()) != self.coord_def)
                                igual = (limpio(get("latitud")), limpio(get("longitud")), es_ok(get("columna1"))) in mio_u.get(kk, set())
                            elif "SINBARRIO" in t:
                                trabajado = es_ok(get("columna1")) or bool(str(get("barrio") or "").strip())
                                igual = (limpio(get("barrio")), es_ok(get("columna1"))) in mio_s.get(kk, set())
                            else:
                                trabajado, igual = True, False
                            if not trabajado or igual:
                                continue
                        res.setdefault("%s|%s" % (norm(get("apellidos")), norm(get("nombres"))), (dueno, completo))
                log("Reservados para %s: %d personas (archivo %s)" % (dueno, len(res) - n0, nombre))
        txt = self.cfg["opciones"].get("filas_reservadas", "").strip()
        if txt:
            filas = set()
            for parte in txt.replace(";", ",").split(","):
                parte = parte.strip()
                if "-" in parte:
                    a, b = parte.split("-", 1)
                    filas.update(range(int(a), int(b) + 1))
                elif parte.isdigit():
                    filas.add(int(parte))
            n0 = len(res)
            for d in self.ex.filas(self.ex.ws_u, self.ex.col_u):
                if d["fila"] in filas:
                    res.setdefault("%s|%s" % (norm(d.get("apellidos")), norm(d.get("nombres"))), ("OTRA PERSONA", False))
            log("Reservados por filas (%s): %d personas" % (txt, len(res) - n0))
        return res

    def construir_cola(self):
        idx_sis = {}
        idx_ap = {}
        for p in self.personas:
            idx_sis.setdefault((norm(p["apellidos"]), norm(p["nombres"])), []).append(p)
            idx_ap.setdefault(norm(p["apellidos"]), []).append(p)

        fu = self.ex.filas(self.ex.ws_u, self.ex.col_u)
        fs = self.ex.filas(self.ex.ws_s, self.ex.col_s)
        fl = self.ex.filas(self.ex.ws_l, self.ex.col_l)
        clave = lambda d: (norm(d.get("apellidos")), norm(d.get("nombres")))
        s_por = {}
        for d in fs:
            s_por.setdefault(clave(d), []).append(d)
        l_por = {}
        for d in fl:
            l_por.setdefault(clave(d), []).append(d)
        u_por = {}
        for d in fu:
            u_por.setdefault(clave(d), []).append(d)

        def item(k, u_rows, ap, no):
            u0 = u_rows[0] if u_rows else {}
            direccion = str(u0.get("direccion") or "").strip()
            # pestana DireccionSD: la columna "Busqueda" trae la pista para ubicar a quien no tiene direccion
            busqueda = str(u0.get("busqueda") or "").strip()
            s_rows = s_por.get(k, [])
            l_rows = l_por.get(k, [])
            barrio_excel = ""
            for d in s_rows + l_rows + u_rows:
                if d.get("barrio") and norm(d["barrio"]) not in ("NO HAY",):
                    barrio_excel = str(d["barrio"]).strip()
                    break
            cands = idx_sis.get(k) or []
            if not cands:
                primer = norm(ap).split(" ")[0] if norm(ap) else ""
                cands = [p for kk, lst in idx_ap.items() if primer and kk.split(" ")[0] == primer for p in lst][:15]
            ok = all(es_ok(d.get("columna1")) for d in u_rows) if u_rows else \
                all(es_ok(d.get("columna1")) for d in s_rows) if s_rows else False
            lat = str(u0.get("latitud") or "")
            lon = str(u0.get("longitud") or "")
            return {
                "clave": "|".join(k),
                "apellidos": str(ap or "").strip(), "nombres": str(no or "").strip(),
                "direccion": direccion, "sin_dir": sin_direccion(direccion), "busqueda": busqueda,
                "u_filas": [d["fila"] for d in u_rows],
                "s_filas": [d["fila"] for d in s_rows],
                "l_filas": [d["fila"] for d in l_rows],
                "barrio_excel": barrio_excel,
                "coord_defecto": (lat, lon) == self.coord_def,
                "cands_ids": [str(p["id"]) for p in cands],
                "ok_excel": ok,
                "duplicado": len(idx_sis.get(k) or []) > 1 or len(u_rows) > 1,
            }

        items, vistos = [], set()
        primero = self.cfg["opciones"].get("primero_libro1", "si").lower().startswith("s")
        orden = (fl + fu) if primero else (fu + fl)
        for d in orden:
            k = clave(d)
            if k in vistos:
                continue
            vistos.add(k)
            items.append(item(k, u_por.get(k, []), d.get("apellidos"), d.get("nombres")))
        # personas reservadas para otra companera: fuera de la lista y con Guardar bloqueado
        crudo = self.cargar_reservados()
        mis_ok = {i["clave"] for i in items if i["ok_excel"]}
        # de un DatosActualizar completo no se reserva lo que TU tambien tienes con OK (datos comunes de base)
        self.reservados = {k: d for k, (d, completo) in crudo.items() if not (completo and k in mis_ok)}
        self.ids_reservados = {}
        for it in items:
            dueno = self.reservados.get(it["clave"])
            if dueno:
                for cid in (idx_sis.get(tuple(it["clave"].split("|"))) or []):
                    self.ids_reservados[str(cid["id"])] = dueno
        for k, dueno in self.reservados.items():
            for p in idx_sis.get(tuple(k.split("|")), []):
                self.ids_reservados[str(p["id"])] = dueno
        n_res = sum(1 for i in items if i["clave"] in self.reservados)
        items = [i for i in items if i["clave"] not in self.reservados]
        if self.reservados:
            log("Se quitaron %d personas reservadas de tu lista. Si intentas guardar a una, se BLOQUEA." % n_res)
        if MODO_REVISION:
            # solo el listado de LIBRO 1, en su orden original (sin LIBRO 1: toda la pestana)
            if self.ex.wb_l is not None:
                items = [i for i in items if i["l_filas"]]
        else:
            # los repetidos van al final, para revision manual
            items = [i for i in items if not i["duplicado"]] + [i for i in items if i["duplicado"]]
        self.items = items
        self.idx_sis = idx_sis
        self.hoja_revision()
        n_def = sum(1 for i in items if i["coord_defecto"])
        n_ok = sum(1 for i in items if self.hecho(i))
        n_dup = sum(1 for i in items if i["duplicado"])
        log("Lista de trabajo: %d personas (%d con coordenada por defecto, %d ya OK, %d repetidas al final)"
            % (len(items), n_def, n_ok, n_dup))
        if not (0 <= self.estado["idx"] < len(items)) or not self.libre(items[self.estado["idx"]]):
            self.estado["idx"] = self.siguiente_libre(-1)

    def hoja_revision(self):
        """Pestana 'REVISION MANUAL' en DatosActualizar: repetidos del sistema + pendientes."""
        filas = []
        for it in self.items:
            pend = self.estado["pendientes"].get(it["clave"])
            if not it["duplicado"] and not pend:
                continue
            motivo = []
            if it["duplicado"]:
                nsis = len(self.idx_sis.get(tuple(it["clave"].split("|")), []))
                motivo.append("REPETIDO EN SISTEMA (%d registros)" % nsis if nsis > 1 else "REPETIDO EN EXCEL (%d filas)" % len(it["u_filas"]))
            if pend:
                motivo.append("PENDIENTE: " + pend)
            h = self.estado["hechos"].get(it["clave"])
            estado = ("GUARDADO id %s (%s, %s)" % (h["id"], h["lat"], h["lon"])) if h else ("OK EN EXCEL" if it["ok_excel"] else "")
            sis = [self.por_id[c] for c in it["cands_ids"] if c in self.por_id] if it["duplicado"] else \
                [self.por_id[c] for c in it["cands_ids"][:1] if c in self.por_id]
            for p in (sis or [{}]):
                filas.append([" / ".join(motivo), it["apellidos"], it["nombres"], it["direccion"],
                              ",".join(map(str, it["u_filas"])), p.get("id", ""), p.get("direccion", ""),
                              p.get("sector2Name") or "", "%s, %s" % (p.get("latitud", ""), p.get("longitud", "")) if p else "",
                              p.get("identificacion", ""), estado])
        self.ex.revision = filas

    def hecho(self, it):
        return it["ok_excel"] or it["clave"] in self.estado["hechos"]

    def libre(self, it):
        if MODO_REVISION:
            return it["clave"] not in self.estado["revisados"] and it["clave"] not in self.estado["pendientes"]
        return not self.hecho(it) and it["clave"] not in self.estado["pendientes"]

    def siguiente_libre(self, desde):
        for i in range(desde + 1, len(self.items)):
            if self.libre(self.items[i]):
                return i
        for i in range(0, len(self.items)):
            if self.libre(self.items[i]):
                return i
        return len(self.items)

    def lista_busqueda(self):
        """Lista compacta para el buscador del panel: [indice, apellidos, nombres, estado, cedula]."""
        out = []
        for i, it in enumerate(self.items):
            if MODO_REVISION:
                est = "REV" if it["clave"] in self.estado["revisados"] else ""
            else:
                est = "OK" if self.hecho(it) else ""
            if it["clave"] in self.estado["pendientes"]:
                est = est or "PEND"
            if it.get("duplicado"):
                est = (est + " " if est else "") + "REP"
            ced = ""
            if it["cands_ids"]:
                ced = str(self.por_id.get(it["cands_ids"][0], {}).get("identificacion") or "")
            out.append([i, it["apellidos"], it["nombres"], est, ced])
        return out

    # ---------- render
    def estado_panel(self):
        idx = self.estado["idx"]
        it = self.items[idx] if 0 <= idx < len(self.items) else None
        data = None
        if it:
            cands = []
            for cid in it["cands_ids"]:
                p = self.por_id.get(cid)
                if not p:
                    continue
                cands.append({
                    "id": cid, "apellidos": p.get("apellidos"), "nombres": p.get("nombres"),
                    "direccion": p.get("direccion"), "barrio": p.get("sector2Name") or "",
                    "cedula": p.get("identificacion"),
                    "coord_def": (str(p.get("latitud")), str(p.get("longitud"))) == self.coord_def,
                    "coincide": (not it["sin_dir"]) and norm(p.get("direccion")) == norm(it["direccion"]),
                })
            elegido = None
            exactos = [c for c in cands if norm(c["apellidos"]) == it["clave"].split("|")[0]
                       and norm(c["nombres"]) == it["clave"].split("|")[1]]
            if len(exactos) == 1:
                elegido = exactos[0]["id"]
            else:
                co = [c for c in exactos if c["coincide"]]
                if len(co) == 1:
                    elegido = co[0]["id"]
            # busquedas: direccion Excel, si no hay -> direccion del sistema, barrio
            busq = []
            p_el = self.por_id.get(elegido) if elegido else None
            if not it["sin_dir"]:
                busq += limpiar_direccion(it["direccion"])
            parro = (p_el or {}).get("sector1Name") or ""
            if it.get("busqueda"):
                # la pista de la columna Busqueda va primero (y con la ciudad, para que el mapa la encuentre)
                lugar = parro.title() if parro else "Ibarra"
                busq += [q + ", " + lugar for q in limpiar_direccion(it["busqueda"])[:3]]
            if it["sin_dir"] and p_el and not sin_direccion(p_el.get("direccion")):
                busq += [q + (", " + parro.title() if parro else "") for q in limpiar_direccion(p_el.get("direccion"))[:2]]
            if it["barrio_excel"]:
                busq.append(it["barrio_excel"] + (", " + parro.title() if parro else ""))
            if (p_el or {}).get("sector2Name"):
                busq.append(p_el["sector2Name"] + (", " + parro.title() if parro else ""))
            vistos, b2 = set(), []
            for q in busq:
                if norm(q) not in vistos:
                    vistos.add(norm(q))
                    b2.append(q)
            data = dict(it)
            data.update({
                "candidatos": cands, "elegido": elegido, "busquedas": b2[:6],
                "apellidos_busqueda": it["apellidos"],
                "barrio_excel_sug": self.barrio_por_texto(it["barrio_excel"]) if it["barrio_excel"] else [],
                "barrio_texto_sug": self.barrio_en_direccion(it["direccion"]) or
                (self.barrio_en_direccion(it["busqueda"]) if it.get("busqueda") else []),
                "estado": "PENDIENTE: " + self.estado["pendientes"][it["clave"]] if it["clave"] in self.estado["pendientes"]
                else ("YA OK" if self.hecho(it) else ("REPETIDO · revisión manual" if it["duplicado"] else "")),
            })
        return {
            "idx": idx, "total": len(self.items),
            "hechos": len(self.estado["revisados"]) if MODO_REVISION else sum(1 for i in self.items if self.hecho(i)),
            "modo": "REVISIÓN" if MODO_REVISION else "",
            "pendientes": len(self.estado["pendientes"]),
            "item": data, "avisos": self.avisos, "ultimo": self.ultimo,
            "coord_def": [float(self.coord_def[0]), float(self.coord_def[1])],
            "coords_repetidas": self.coords_repetidas,
            "auto_buscar": self.auto_buscar,
        }

    # ---------- acciones del panel
    def procesar_accion(self, accion, datos):
        idx = self.estado["idx"]
        it = self.items[idx] if 0 <= idx < len(self.items) else None
        if accion == "saltar":
            self.estado["idx"] = self.siguiente_libre(idx)
        elif accion == "anterior":
            self.estado["idx"] = max(0, idx - 1)
        elif accion == "ir" and isinstance(datos, int):
            self.estado["idx"] = min(max(0, datos), len(self.items) - 1)
        elif accion == "pendiente" and it:
            motivo = (datos or "").strip() or "sin motivo"
            self.estado["pendientes"][it["clave"]] = motivo
            self.registrar("pendientes.csv", [ahora(), it["apellidos"], it["nombres"], it["direccion"], motivo,
                                              ",".join(map(str, it["u_filas"]))],
                           ["fecha", "apellidos", "nombres", "direccion_excel", "motivo", "fila_excel"])
            self.estado["idx"] = self.siguiente_libre(idx)
            self.hoja_revision()
            self.ex.guardar_revision()
        elif accion == "revisado" and it:
            self.estado["revisados"][it["clave"]] = {"fecha": ahora(), "cambio": False}
            self.registrar("revision.csv", [ahora(), it["apellidos"], it["nombres"], "SIN CAMBIOS", "", "", ""],
                           ["fecha", "apellidos", "nombres", "resultado", "latitud", "longitud", "barrio"])
            self.estado["idx"] = self.siguiente_libre(idx)
        elif accion == "ir_id":
            # el usuario selecciono a alguien en la PAGINA: el panel salta a esa persona
            pid = str(datos or "")
            if pid in getattr(self, "ids_reservados", {}):
                self.aviso("⛔ Esta persona está RESERVADA para %s. No la modifiques: el Guardar quedará bloqueado."
                           % self.ids_reservados[pid])
                return
            pos = next((n for n, i in enumerate(self.items) if pid in i["cands_ids"]), None)
            if pos is None:
                self.aviso("La persona seleccionada en la página (id %s) no está en tus Excel." % pid, "warn")
                return
            if pos == idx:
                return
            self.estado["idx"] = pos
            self.avisos = []
            self.auto_hecho = pos        # no repetir pasos automaticos: respeta lo que elegiste
            self.guardar_estado()
            self.render_pendiente = True
            return
        elif accion == "reporte":
            try:
                self.hacer_reporte(abrir=True)
            except Exception as e:
                self.aviso("No pude generar el reporte: %r" % e)
            return
        elif accion == "elegido":
            return
        elif accion == "coord" and isinstance(datos, dict):
            try:
                r = self.sugerencias_mapa(float(datos["lat"]), float(datos["lon"]))
                if self.fr:
                    self.fr.evaluate("(d) => window.__asisPDF && window.__asisPDF(d)", r)
            except Exception as e:
                log("Error buscando barrio en mapas: %r" % e)
            return
        elif accion == "hoja" and isinstance(datos, dict):
            try:
                hojas = self.mapas.hojas(float(datos["lat"]), float(datos["lon"]))
                pag = int(datos.get("pag") or (hojas[0] if hojas else 0))
                img, tit = None, ""
                if not pag:
                    tit = "Ninguna hoja del PDF cubre este punto."
                else:
                    try:
                        img, tit = self.mapas.imagen_hoja(pag, float(datos["lat"]), float(datos["lon"]))
                    except Exception as e:
                        log("Error dibujando la hoja %s: %r" % (pag, e))
                        img, tit = None, "FALTA_PYMUPDF"
                    if img is None and tit == "FALTA_PYMUPDF":
                        if self.mapas.abrir_externo(pag):
                            tit = ("No pude dibujar la hoja aquí. La abrí en una ventana aparte del navegador, en la HOJA %d "
                                   "(%s), sin punto rojo."
                                   % (pag, self.mapas.tit.get(pag, "")))
                        else:
                            tit = "No pude abrir la hoja %d del PDF de mapas." % pag
                        log(tit)
            except Exception as e:
                log("Error mostrando hoja: %r" % e)
                img, tit, hojas, pag = None, "Error mostrando la hoja: %s" % e, [], 0
            if self.fr:
                try:
                    self.fr.evaluate("(d) => window.__asisHoja && window.__asisHoja(d)",
                                     {"img": img, "titulo": tit, "hojas": [[h, self.mapas.tit.get(h, "")] for h in hojas[:10]],
                                      "pag": pag, "lat": datos.get("lat"), "lon": datos.get("lon")})
                except Exception as e:
                    log("Error enviando la hoja al panel: %r" % e)
            return
        self.avisos = []
        self.auto_hecho = None
        self.guardar_estado()
        self.render_pendiente = True
        if accion in ("pendiente", "revisado") and self.fr:
            try:
                self.fr.evaluate("(l) => window.__asisLista && window.__asisLista(l)", self.lista_busqueda())
            except Exception:
                pass

    # ---------- guardado hecho por el usuario
    def al_guardar(self, url):
        q = {k: v[0] for k, v in parse_qs(urlparse(url).query, keep_blank_values=True).items()}
        if q.get("crud") != "U":
            if q.get("crud") == "C":
                self.aviso("Se registro una persona NUEVA en el sistema (no se toca el Excel).", "warn")
            return
        pid = q.get("idActor", "")
        lat, lon = q.get("latitud", ""), q.get("longitud", "")
        barrio_full = next((b["t"] for b in self.barrios if b["v"] == q.get("sector2")), "")
        barrio = barrio_full.split(" - ")[0].strip() if barrio_full else ""
        nombre = "%s %s" % (q.get("apellido", ""), q.get("nombre", ""))

        idx = self.estado["idx"]
        it = self.items[idx] if 0 <= idx < len(self.items) else None
        if not it or pid not in it["cands_ids"]:
            it = next((i for i in self.items if pid in i["cands_ids"] and not self.hecho(i)), None) or \
                 next((i for i in self.items if pid in i["cands_ids"]), None)

        problema = ""
        try:
            es_def = abs(float(lat) - float(self.coord_def[0])) < 1e-5 and abs(float(lon) - float(self.coord_def[1])) < 1e-5
        except ValueError:
            es_def = False
        if not lat or not lon:
            problema = "Se guardo sin coordenada"
        elif es_def:
            problema = "Se guardo con la COORDENADA POR DEFECTO"

        self.registrar("registro_guardados.csv",
                       [ahora(), pid, q.get("apellido", ""), q.get("nombre", ""), lat, lon, barrio_full,
                        ",".join(map(str, it["u_filas"])) if it else "", problema or "OK"],
                       ["fecha", "idActor", "apellidos", "nombres", "latitud", "longitud", "barrio",
                        "fila_excel", "resultado"])
        self.ultimo_guardado_id = (pid, lat, lon, q.get("sector2"))

        if problema:
            self.ultimo_guardado_id = None
            self.aviso("%s: %s. NO marque OK en el Excel. Corrige y vuelve a guardar." % (problema, nombre))
            return
        if not it:
            self.aviso("Guardaste a %s, pero no esta en los Excel (solo quedo en el registro)." % nombre, "warn")
            return

        cambio = {"u_filas": it["u_filas"], "s_filas": it["s_filas"], "l_filas": it["l_filas"],
                  "lat": lat, "lon": lon, "barrio": barrio,
                  "agregar_libro1": None if it["l_filas"] or not self.agregar_libro1 else (it["apellidos"], it["nombres"])}
        self.estado["hechos"][it["clave"]] = {"id": pid, "lat": lat, "lon": lon, "barrio": barrio_full, "fecha": ahora()}
        self.hoja_revision()
        ok = self.ex.escribir(cambio)
        self.estado["hechos"][it["clave"]] = {"id": pid, "lat": lat, "lon": lon, "barrio": barrio_full, "fecha": ahora()}
        self.estado["pendientes"].pop(it["clave"], None)
        if MODO_REVISION:
            self.estado["revisados"][it["clave"]] = {"fecha": ahora(), "cambio": True}
            self.registrar("revision.csv", [ahora(), it["apellidos"], it["nombres"], "CORREGIDO", lat, lon, barrio_full],
                           ["fecha", "apellidos", "nombres", "resultado", "latitud", "longitud", "barrio"])
        self.ultimo = "%s → %s, %s · %s" % (nombre, lat, lon, barrio or "(sin barrio)")
        self.avisos = []
        if ok:
            self.aviso("Excel actualizado: %s" % nombre, "ok")
        else:
            self.aviso("No pude escribir el Excel (¿está abierto?). Ciérralo: lo reintento solo.")
        self.estado["idx"] = self.siguiente_libre(self.items.index(it))
        self.auto_hecho = None
        self.guardar_estado()

    def verificar_guardado(self):
        if not self.ultimo_guardado_id or not self.personas:
            return
        pid, lat, lon, s2 = self.ultimo_guardado_id
        self.ultimo_guardado_id = None
        p = self.por_id.get(pid)
        if not p:
            return
        try:
            igual = abs(float(p.get("latitud")) - float(lat)) < 1e-6 and abs(float(p.get("longitud")) - float(lon)) < 1e-6
        except Exception:
            igual = False
        if igual:
            self.aviso("✔ Verificado: el sistema ya muestra la nueva ubicación.", "ok")
        else:
            self.aviso("⚠ El sistema todavía no muestra la nueva coordenada de id %s. Revisa que se haya guardado." % pid, "warn")


# ------------------------------------------------------------------ main
JS_ES_PAGINA = "() => !!document.getElementById('personaId') && !!document.getElementById('sector2') && typeof personas !== 'undefined'"
JS_LEER = """() => ({
  personas: personas.map(p => ({id:String(p.id), apellidos:p.apellidos, nombres:p.nombres, direccion:p.direccion,
     latitud:String(p.latitud), longitud:String(p.longitud), sector1:p.sector1, sector1Name:p.sector1Name,
     sector2:p.sector2, sector2Name:p.sector2Name, identificacion:p.identificacion})),
  barrios: Array.from(document.getElementById('sector2').options).map(o => ({v:o.value, t:o.text}))
})"""


def buscar_frame(context):
    for page in context.pages:
        for fr in page.frames:
            try:
                if fr.evaluate(JS_ES_PAGINA):
                    return fr
            except Exception:
                continue
    return None


def autollenar_login(context, cfg, hecho):
    u, c = cfg["sistema"].get("usuario", "").strip(), cfg["sistema"].get("clave", "").strip()
    if not u or not c or hecho[0]:
        return
    for page in context.pages:
        for fr in page.frames:
            try:
                pw = fr.query_selector("input[type=password]")
                if pw and pw.is_visible():
                    txt = fr.query_selector("input[type=text], input:not([type])")
                    if txt:
                        txt.fill(u)
                    pw.fill(c)
                    hecho[0] = True
                    log("Usuario y clave escritos. Presiona TU el boton Ingresar.")
                    return
            except Exception:
                continue


def buscar_exe(nombre):
    """Busca msedge.exe / chrome.exe en las ubicaciones habituales de Windows."""
    rutas = {
        "msedge": [r"Microsoft\Edge\Application\msedge.exe"],
        "chrome": [r"Google\Chrome\Application\chrome.exe"],
    }[nombre]
    bases = [os.environ.get(v) for v in ("PROGRAMFILES(X86)", "PROGRAMFILES", "PROGRAMW6432", "LOCALAPPDATA")]
    bases += [r"C:\Program Files (x86)", r"C:\Program Files"]
    for b in bases:
        if not b:
            continue
        for r in rutas:
            f = os.path.join(b, r)
            if os.path.exists(f):
                return f
    return None


def abrir_chromium(pw, canal, local, headless):
    """Abre Edge (o Chrome si no hay Edge). El perfil queda en el disco de la PC:
    la sesion del SIGM se recuerda entre una vez y otra."""
    args = ["--start-maximized", "--disable-features=msEdgeSidebarV2,EdgeCollections", "--disk-cache-size=104857600"]
    if os.environ.get("ASIS_CDP"):
        args.append("--remote-debugging-port=" + os.environ["ASIS_CDP"])
    orden = [canal] + [c for c in ("msedge", "chrome") if c != canal]
    errores = []
    for c in orden:
        perfil = os.path.join(local, "AsistenteActores", "perfil_" + c)
        os.makedirs(perfil, exist_ok=True)
        opciones = dict(headless=headless, no_viewport=True, args=args)
        exe = buscar_exe(c) if os.name == "nt" else None
        if exe:
            opciones["executable_path"] = exe
        else:
            opciones["channel"] = c
        try:
            return pw.chromium.launch_persistent_context(perfil, **opciones), c
        except Exception as e:
            msg = str(e).splitlines()[0][:160]
            if "already in use" in str(e) or "ProcessSingleton" in str(e) or "lock" in msg.lower():
                msg += " (¿el asistente ya está abierto en otra ventana?)"
            errores.append("%s: %s" % (c, msg))
        if c == canal:
            log("No pude abrir '%s' en esta PC. Probando otro navegador..." % c)
    raise SystemExit("No pude abrir ningún navegador:\n  " + "\n  ".join(errores))


def correr(cfg, parar=lambda: False):
    """Abre el navegador y acompana el trabajo hasta que se cierre el navegador o se pida parar.
    Devuelve un resumen (texto)."""
    from playwright.sync_api import sync_playwright
    log("El boton Guardar/Actualizar lo presionas SOLO TU. No abras el Excel mientras trabajas.")
    asis = Asistente(cfg)
    panel_js = open(PANEL_JS, encoding="utf-8").read()

    with sync_playwright() as pw:
        canal = cfg["sistema"].get("navegador", "msedge").strip() or "msedge"
        # Perfil del navegador en el DISCO de la PC (en la flash es muy lento)
        local = os.environ.get("LOCALAPPDATA") or BASE
        headless = os.environ.get("ASIS_HEADLESS") == "1"
        context, usado = abrir_chromium(pw, canal if canal in ("msedge", "chrome") else "msedge", local, headless)
        log("Navegador: %s" % usado)
        context.expose_binding("__asis", lambda source, a, d=None: asis.acciones.append((a, d)))

        def on_route(route):
            # Todo guardado pasa por aqui. Los reservados para otra companera se BLOQUEAN;
            # el resto sigue normal hacia el sistema y se registra en el Excel.
            url = route.request.url
            try:
                q = {k: v[0] for k, v in parse_qs(urlparse(url).query, keep_blank_values=True).items()}
            except Exception:
                q = {}
            pid = q.get("idActor", "")
            dueno = getattr(asis, "ids_reservados", {}).get(pid)
            if dueno and q.get("crud") in ("U", "D"):
                try:
                    route.abort()
                except Exception:
                    pass
                asis.aviso("⛔ GUARDADO BLOQUEADO: %s %s está reservada para %s. No se cambió nada en el sistema."
                           % (q.get("apellido", ""), q.get("nombre", ""), dueno))
                asis.recargar = True
                asis.registrar("bloqueados.csv", [ahora(), pid, q.get("apellido", ""), q.get("nombre", ""), dueno],
                               ["fecha", "idActor", "apellidos", "nombres", "reservado_para"])
                return
            try:
                route.continue_()
            finally:
                try:
                    asis.al_guardar(url)
                except Exception as e:
                    log("Error procesando guardado: %r" % e)

        def on_response(resp):
            if "pc_par_actor_control.php" in resp.url and resp.status >= 400:
                asis.aviso("El sistema respondió error %s al guardar. Revisa." % resp.status)

        def on_dialog(dialog):
            # Los avisos del sistema (alert) se muestran en el panel. Confirmaciones
            # (p.ej. Eliminar) se CANCELAN siempre: el asistente nunca elimina nada.
            try:
                if dialog.type == "alert":
                    asis.aviso("⚠ EL SISTEMA NO GUARDÓ: " + dialog.message, "error")
                    dialog.accept()
                else:
                    asis.aviso("Se canceló una confirmación del sistema: " + dialog.message, "warn")
                    dialog.dismiss()
            except Exception:
                pass

        context.on("page", lambda pg: pg.on("dialog", on_dialog))
        for pg_ in context.pages:
            pg_.on("dialog", on_dialog)
        context.route(re.compile(r".*pc_par_actor_control\.php.*"), on_route)
        context.on("response", on_response)
        page = context.pages[0] if context.pages else context.new_page()
        try:
            page.goto(cfg["sistema"]["url"], timeout=120000, wait_until="commit")
        except Exception as e:
            log("El SIGM esta tardando en responder (%s)." % str(e).splitlines()[0][:80])
            log("No cierres nada: espera o presiona F5 en la ventana de Edge cuando haya conexion.")
        log("Inicia sesion y entra a: Participacion Ciudadana > Elecciones Barriales")

        login_hecho = [False]
        frame_actual = None
        ultimo_reintento = 0
        while True:
            if parar() or not context.pages:
                break
            try:
                context.pages[0].wait_for_timeout(300)
            except Exception:
                break
            autollenar_login(context, cfg, login_hecho)
            if asis.recargar and asis.url_actores:
                # despues de bloquear un guardado, volver a cargar la pantalla de actores
                asis.recargar = False
                for pg_ in context.pages:
                    for f_ in pg_.frames:
                        if f_.url.startswith("chrome-error") or f_.url.startswith("about:") or "pc_par_actor_control" in f_.url:
                            try:
                                f_.goto(asis.url_actores, wait_until="commit", timeout=60000)
                            except Exception:
                                pass

            fr = frame_actual
            try:
                vivo = fr is not None and not fr.is_detached() and fr.evaluate("() => !!window.__asisListo")
            except Exception:
                vivo = False
            if not vivo:
                fr = buscar_frame(context)
                frame_actual = fr
                if fr:
                    try:
                        datos = fr.evaluate(JS_LEER)
                        primera = asis.personas is None
                        asis.cargar_sistema(datos["personas"], datos["barrios"])
                        asis.verificar_guardado()
                        fr.evaluate(panel_js)
                        fr.evaluate("(l) => window.__asisLista && window.__asisLista(l)", asis.lista_busqueda())
                        asis.render_pendiente = True
                        asis.auto_hecho = None   # pagina nueva: repetir pasos automaticos
                        asis.url_actores = fr.url
                        if primera:
                            log("Pagina de actores detectada: %d personas en el sistema." % len(datos["personas"]))
                            try:
                                asis.hacer_reporte(abrir=False)
                            except Exception as e:
                                log("No pude generar el reporte del sistema: %r" % e)
                    except Exception as e:
                        log("Esperando la pagina... (%s)" % str(e)[:80])
                        frame_actual = None
                        continue
            if not fr:
                continue

            asis.fr = fr
            while asis.acciones:
                a, d = asis.acciones.pop(0)
                try:
                    asis.procesar_accion(a, d)
                except Exception as e:
                    log("Error en accion %s: %r" % (a, e))

            if asis.ex.pendientes_escritura and time.time() - ultimo_reintento > 5:
                ultimo_reintento = time.time()
                if asis.ex.reintentar():
                    asis.aviso("Excel actualizado (pendiente escrito).", "ok")

            try:
                if asis.render_pendiente:
                    asis.render_pendiente = False
                    fr.evaluate("(s) => window.__asisRender(s)", asis.estado_panel())
                if asis.auto_hecho != asis.estado["idx"]:
                    asis.auto_hecho = asis.estado["idx"]
                    fr.evaluate("() => window.__asisAuto()")
            except Exception as e:
                frame_actual = None   # la pagina se esta recargando
        try:
            context.close()
        except Exception:
            pass
    if asis.ex.pendientes_escritura and not asis.ex.reintentar():
        log("ATENCION: quedaron cambios sin escribir en el Excel. Cierra el Excel y vuelve a abrir el asistente.")
        json.dump(asis.ex.pendientes_escritura, open(os.path.join(DIR_REG, "sin_escribir.json"), "w"), indent=1)
    log("Asistente cerrado.")
    hechos = sum(1 for i in asis.items if asis.hecho(i))
    return "%d de %d personas con OK en la pestaña %s." % (hechos, len(asis.items), asis.ex.ws_u.title)

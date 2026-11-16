"""Base de datos local (SQLite en datos/registro.sqlite).

Idea central para el trabajo entre varias personas:
- La fuente de verdad son las FILAS de las hojas (una por persona escrita en una hoja).
  Cada fila revisada lleva quién la revisó, cuándo, una "etiqueta" única de esa versión
  y la lista de versiones anteriores que reemplazó (ancestros). Con eso, al fusionar
  paquetes se sabe si un cambio es más nuevo que otro o si dos personas cambiaron lo
  mismo a la vez (conflicto que decide el supervisor).
- Las PERSONAS se arman juntando las filas revisadas por cédula (y por las uniones
  que se decidan en "Posibles repetidos").
- Todo cambio queda en el HISTORIAL (quién, cuándo, qué, valor anterior y nuevo).
"""
from __future__ import annotations

import json
import sqlite3
import uuid
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from .textos import (cedula_valida, clave, nombre_bonito, nombres_compatibles, parecido,
                     solo_digitos)

CAMPOS = ["cedula", "nombres", "celular", "correo", "barrio", "direccion", "parroquia",
          "sexo", "etnia", "prioritario", "observacion"]
ESQUEMA = """
CREATE TABLE IF NOT EXISTS meta(clave TEXT PRIMARY KEY, valor TEXT);
CREATE TABLE IF NOT EXISTS documentos(hash TEXT PRIMARY KEY, nombre TEXT, paginas INTEGER,
    cargado_por TEXT, cargado_en TEXT);
CREATE TABLE IF NOT EXISTS hojas(id TEXT PRIMARY KEY, documento TEXT, pagina INTEGER, reconocida INTEGER,
    parroquia TEXT, fecha TEXT, tema TEXT, lugar TEXT, barrio TEXT, encabezado_texto TEXT,
    editado_por TEXT, editado_en TEXT);
CREATE TABLE IF NOT EXISTS filas(id TEXT PRIMARY KEY, hoja TEXT, numero INTEGER, vacia_auto INTEGER,
    sug_cedula TEXT, sug_conf REAL, sug_celular TEXT, sug_sexo TEXT, sug_etnia TEXT, sug_prioritario TEXT,
    cedula TEXT, nombres TEXT, celular TEXT, correo TEXT, barrio TEXT, direccion TEXT, parroquia TEXT,
    sexo TEXT, etnia TEXT, prioritario TEXT, observacion TEXT,
    estado TEXT DEFAULT 'pendiente', revisado_por TEXT, revisado_en TEXT, etiqueta TEXT, ancestros TEXT DEFAULT '[]',
    origen_texto TEXT DEFAULT '');
CREATE INDEX IF NOT EXISTS filas_hoja ON filas(hoja);
CREATE INDEX IF NOT EXISTS filas_cedula ON filas(cedula);
CREATE TABLE IF NOT EXISTS historial(id TEXT PRIMARY KEY, cuando TEXT, usuario TEXT, puesto TEXT,
    objeto TEXT, clave TEXT, accion TEXT, detalle TEXT);
CREATE INDEX IF NOT EXISTS historial_cuando ON historial(cuando);
CREATE TABLE IF NOT EXISTS barrios(clave TEXT PRIMARY KEY, nombre TEXT, parroquia TEXT, origen TEXT,
    editado_por TEXT, editado_en TEXT);
CREATE TABLE IF NOT EXISTS uniones(id TEXT PRIMARY KEY, a TEXT, b TEXT, decision TEXT, por TEXT, en TEXT);
CREATE TABLE IF NOT EXISTS conflictos(id TEXT PRIMARY KEY, fila TEXT, otro TEXT, otro_usuario TEXT,
    detectado_en TEXT, estado TEXT, resuelto_por TEXT, resuelto_en TEXT);
CREATE TABLE IF NOT EXISTS importaciones(paquete TEXT PRIMARY KEY, de_usuario TEXT, de_puesto TEXT,
    exportado_en TEXT, importado_en TEXT, importado_por TEXT, resumen TEXT);
"""


def ahora() -> str:
    return datetime.now().isoformat(timespec="microseconds")


def id_hoja(documento: str, pagina: int) -> str:
    return f"{documento[:16]}-{pagina:03d}"


def id_fila(hoja: str, numero: int) -> str:
    return f"{hoja}-{numero:02d}"


def clave_persona(fila: dict) -> str:
    c = solo_digitos(fila.get("cedula") or "")
    return c if len(c) == 10 else f"SC:{fila['id']}"


class Base:
    def __init__(self, carpeta: Path):
        self.carpeta = Path(carpeta)
        self.carpeta.mkdir(parents=True, exist_ok=True)
        self.ruta = self.carpeta / "registro.sqlite"
        self.recortes = self.carpeta / "recortes"
        self.recortes.mkdir(exist_ok=True)
        self.con = sqlite3.connect(str(self.ruta))
        self.con.row_factory = sqlite3.Row
        self.con.executescript(ESQUEMA)
        columnas = {r[1] for r in self.con.execute("PRAGMA table_info(filas)")}
        if "origen_texto" not in columnas:  # bases creadas antes de importar Excel
            self.con.execute("ALTER TABLE filas ADD COLUMN origen_texto TEXT DEFAULT ''")
        if not self.meta("puesto"):
            self.poner_meta("puesto", uuid.uuid4().hex[:12])
        self.con.commit()

    def cerrar(self):
        self.con.close()

    # ------------------------------------------------------------- meta / usuario
    def meta(self, k: str, defecto: str = "") -> str:
        r = self.con.execute("SELECT valor FROM meta WHERE clave=?", (k,)).fetchone()
        return r[0] if r else defecto

    def poner_meta(self, k: str, v: str):
        self.con.execute("INSERT OR REPLACE INTO meta VALUES(?,?)", (k, v))
        self.con.commit()

    @property
    def usuario(self) -> str:
        return self.meta("usuario", "Sin nombre")

    @property
    def puesto(self) -> str:
        return self.meta("puesto")

    def anotar(self, objeto: str, clave_obj: str, accion: str, detalle: dict | None = None, cuando: str = ""):
        self.con.execute("INSERT INTO historial VALUES(?,?,?,?,?,?,?,?)",
                         (uuid.uuid4().hex, cuando or ahora(), self.usuario, self.puesto, objeto, clave_obj,
                          accion, json.dumps(detalle or {}, ensure_ascii=False)))

    def respaldo(self, motivo: str = "") -> Path:
        carpeta = self.carpeta / "respaldos"
        carpeta.mkdir(exist_ok=True)
        destino = carpeta / f"registro_{datetime.now():%Y-%m-%d_%H%M%S}{'_' + motivo if motivo else ''}.sqlite"
        self.con.commit()
        with sqlite3.connect(str(destino)) as copia:
            self.con.backup(copia)
        copias = sorted(carpeta.glob("registro_*.sqlite"))
        for viejo in copias[:-30]:
            viejo.unlink(missing_ok=True)
        return destino

    # ------------------------------------------------------------- barrios
    def cargar_barrios_iniciales(self, nombres: list[str]):
        for n in nombres:
            self.con.execute("INSERT OR IGNORE INTO barrios VALUES(?,?,?,?,?,?)",
                             (clave(n), n, "", "lista", "", ""))
        self.con.commit()

    def barrios(self) -> list[sqlite3.Row]:
        return self.con.execute("SELECT * FROM barrios ORDER BY nombre").fetchall()

    def nombres_barrios(self) -> list[str]:
        return [r["nombre"] for r in self.barrios()]

    def parroquia_de_barrio(self, barrio: str) -> str:
        r = self.con.execute("SELECT parroquia FROM barrios WHERE clave=?", (clave(barrio),)).fetchone()
        return (r[0] or "") if r else ""

    def fijar_barrio(self, nombre: str, parroquia: str, origen: str = "manual"):
        """Guarda o corrige de qué parroquia es un barrio (queda en el historial)."""
        k = clave(nombre)
        if not k:
            return
        r = self.con.execute("SELECT * FROM barrios WHERE clave=?", (k,)).fetchone()
        antes = (r["parroquia"] or "") if r else ""
        if r and antes == parroquia:
            return
        if r and antes and origen == "aprendido":
            return  # lo aprendido no pisa lo que ya se sabía
        self.con.execute("INSERT OR REPLACE INTO barrios VALUES(?,?,?,?,?,?)",
                         (k, r["nombre"] if r else nombre.strip().upper(), parroquia, origen, self.usuario, ahora()))
        self.anotar("barrio", k, "parroquia" if r else "nuevo barrio",
                    {"barrio": nombre, "parroquia": [antes, parroquia], "origen": origen})
        self.con.commit()

    # ------------------------------------------------------------- documentos y hojas
    def documento(self, h: str):
        return self.con.execute("SELECT * FROM documentos WHERE hash=?", (h,)).fetchone()

    def guardar_documento(self, h: str, nombre: str, paginas: int):
        self.con.execute("INSERT OR IGNORE INTO documentos VALUES(?,?,?,?,?)",
                         (h, nombre, paginas, self.usuario, ahora()))
        self.anotar("documento", h[:16], "cargado", {"archivo": nombre, "paginas": paginas})
        self.con.commit()

    def carpeta_recortes(self, documento: str) -> Path:
        d = self.recortes / documento[:16]
        d.mkdir(parents=True, exist_ok=True)
        return d

    def guardar_hoja(self, documento: str, hoja, barrio: str, jpg_encabezado: bytes,
                     jpg_filas: list[bytes], jpg_pagina: bytes = b"") -> str:
        hid = id_hoja(documento, hoja.pagina)
        carpeta = self.carpeta_recortes(documento)
        if jpg_encabezado:
            (carpeta / f"{hoja.pagina:03d}_enc.jpg").write_bytes(jpg_encabezado)
        if jpg_pagina:
            (carpeta / f"{hoja.pagina:03d}_pag.jpg").write_bytes(jpg_pagina)
        self.con.execute("INSERT OR REPLACE INTO hojas VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                         (hid, documento, hoja.pagina, int(hoja.reconocida), hoja.parroquia, hoja.fecha,
                          hoja.tema, hoja.lugar, barrio, hoja.encabezado_texto, "", ""))
        for f, img in zip(hoja.filas, jpg_filas):
            fid = id_fila(hid, f.numero)
            (carpeta / f"{hoja.pagina:03d}_{f.numero:02d}.jpg").write_bytes(img)
            self.con.execute(
                "INSERT OR IGNORE INTO filas(id,hoja,numero,vacia_auto,sug_cedula,sug_conf,sug_celular,"
                "sug_sexo,sug_etnia,sug_prioritario,estado) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                (fid, hid, f.numero, int(f.vacia), f.cedula_sugerida, f.cedula_confianza, f.celular_sugerido,
                 f.sexo, f.etnia, f.prioritario, "vacia" if f.vacia else "pendiente"))
        self.con.commit()
        return hid

    def hoja(self, hid: str):
        return self.con.execute("SELECT * FROM hojas WHERE id=?", (hid,)).fetchone()

    def editar_hoja(self, hid: str, cambios: dict):
        h = self.hoja(hid)
        dif = {k: [h[k] or "", v] for k, v in cambios.items() if (h[k] or "") != (v or "")}
        if not dif:
            return
        sets = ", ".join(f"{k}=?" for k in dif)
        self.con.execute(f"UPDATE hojas SET {sets}, editado_por=?, editado_en=? WHERE id=?",
                         [d[1] for d in dif.values()] + [self.usuario, ahora(), hid])
        self.anotar("hoja", hid, "datos de la hoja", dif)
        self.con.commit()

    def ruta_recorte(self, fila_id: str) -> Path:
        doc16, pag, num = fila_id.rsplit("-", 2)
        return self.recortes / doc16 / f"{int(pag):03d}_{int(num):02d}.jpg"

    def ruta_encabezado(self, hid: str) -> Path:
        doc16, pag = hid.rsplit("-", 1)
        return self.recortes / doc16 / f"{int(pag):03d}_enc.jpg"

    def ruta_pagina(self, hid: str) -> Path:
        doc16, pag = hid.rsplit("-", 1)
        return self.recortes / doc16 / f"{int(pag):03d}_pag.jpg"

    # ------------------------------------------------------------- filas
    def fila(self, fid: str):
        return self.con.execute("SELECT * FROM filas WHERE id=?", (fid,)).fetchone()

    def filas_para_revisar(self, solo_pendientes: bool = True, documento: str = "") -> list[str]:
        sql = "SELECT f.id FROM filas f JOIN hojas h ON h.id=f.hoja"
        cond, args = [], []
        if solo_pendientes:
            cond.append("f.estado='pendiente'")
        if documento:
            cond.append("h.documento=?")
            args.append(documento)
        if cond:
            sql += " WHERE " + " AND ".join(cond)
        sql += " ORDER BY h.documento, h.pagina, f.numero"
        return [r[0] for r in self.con.execute(sql, args)]

    def persona_por_cedula(self, cedula: str) -> dict | None:
        c = solo_digitos(cedula)
        if len(c) != 10:
            return None
        for p in self.personas():
            if p["clave"] == c or c in p["cedulas"]:
                return p
        return None

    def guardar_revision(self, fid: str, valores: dict, estado: str = "revisada"):
        """Guarda lo que confirmó o corrigió la persona que revisa (Enter = siguiente)."""
        f = self.fila(fid)
        nuevos = {k: (valores.get(k) or "").strip() for k in CAMPOS}
        nuevos["cedula"] = solo_digitos(nuevos["cedula"])
        nuevos["celular"] = solo_digitos(nuevos["celular"])
        nuevos["nombres"] = nombre_bonito(nuevos["nombres"])
        antes = {k: (f[k] or "") for k in CAMPOS}
        if f["estado"] == "pendiente":  # primera revisión: se compara con lo que sugirió la máquina
            antes.update(cedula=f["sug_cedula"] or "", celular=f["sug_celular"] or "")
        dif = {k: [antes[k], nuevos[k]] for k in CAMPOS if antes[k] != nuevos[k]}
        if f["estado"] == estado and not dif:
            return False
        cuando = ahora()
        ancestros = json.loads(f["ancestros"] or "[]")
        if f["etiqueta"]:
            ancestros.append(f["etiqueta"])
        etiqueta = f"{self.puesto}@{cuando}"
        self.con.execute(
            f"UPDATE filas SET {', '.join(k + '=?' for k in CAMPOS)}, estado=?, revisado_por=?, revisado_en=?, "
            "etiqueta=?, ancestros=? WHERE id=?",
            [nuevos[k] for k in CAMPOS] + [estado, self.usuario, cuando, etiqueta, json.dumps(ancestros), fid])
        accion = {"revisada": "revisó" if f["estado"] == "pendiente" else "corrigió",
                  "vacia": "marcó vacía/tachada", "pendiente": "volvió a pendiente"}.get(estado, estado)
        self.anotar("fila", fid, accion, dif, cuando)
        if estado == "revisada" and nuevos["barrio"] and nuevos["parroquia"]:
            self.fijar_barrio(nuevos["barrio"], nuevos["parroquia"], "aprendido")
        self.con.commit()
        return True

    # ------------------------------------------------------------- personas
    def _mapa_uniones(self) -> dict[str, str]:
        padre: dict[str, str] = {}

        def raiz(x):
            while padre.get(x, x) != x:
                x = padre[x]
            return x
        for r in self.con.execute("SELECT a,b FROM uniones WHERE decision='misma' ORDER BY en"):
            a, b = raiz(r["a"]), raiz(r["b"])
            if a == b:
                continue
            # la raíz es la que tiene cédula
            if a.startswith("SC:") and not b.startswith("SC:"):
                a, b = b, a
            padre[b] = a
        return {k: raiz(k) for k in list(padre)}

    def personas(self) -> list[dict]:
        filas = self.con.execute(
            "SELECT f.*, h.fecha AS h_fecha, h.tema AS h_tema, h.documento AS h_doc, h.pagina AS h_pag "
            "FROM filas f JOIN hojas h ON h.id=f.hoja WHERE f.estado='revisada'").fetchall()
        uniones = self._mapa_uniones()
        grupos: dict[str, list] = defaultdict(list)
        for f in filas:
            k = clave_persona(dict(f))
            grupos[uniones.get(k, k)].append(f)
        salida = []
        for k, fs in grupos.items():
            orden = sorted(fs, key=lambda f: ((f["h_fecha"] or ""), f["revisado_en"] or ""), reverse=True)

            def primero(campo):
                for f in orden:
                    if f[campo]:
                        return f[campo]
                return ""
            nombres = [f["nombres"] for f in fs if f["nombres"]]
            conteo = defaultdict(int)
            for n in nombres:
                conteo[clave(n)] += 1
            nombre = max(nombres, key=lambda n: (conteo[clave(n)], len(n)), default="")
            distintos = sorted({n for n in nombres if not nombres_compatibles(n, nombre)})
            celulares = []
            for f in orden:
                if f["celular"] and f["celular"] not in celulares:
                    celulares.append(f["celular"])
            cedulas = sorted({solo_digitos(f["cedula"]) for f in fs if f["cedula"]})
            salida.append({
                "clave": k, "cedula": k if not k.startswith("SC:") else "", "cedulas": cedulas,
                "nombres": nombre, "otros_nombres": distintos,
                "celular": celulares[0] if celulares else "", "otros_celulares": celulares[1:],
                "correo": primero("correo"), "barrio": primero("barrio"), "direccion": primero("direccion"),
                "parroquia": primero("parroquia"), "sexo": primero("sexo"), "etnia": primero("etnia"),
                "prioritario": primero("prioritario"), "veces": len(fs),
                "eventos": sorted({f"{f['h_fecha'] or 's/f'} {f['h_tema'] or ''}".strip() for f in fs}),
                "ultima_fecha": max((f["h_fecha"] or "" for f in fs), default=""),
                "revisado_por": sorted({f["revisado_por"] for f in fs if f["revisado_por"]}),
                "filas": [f["id"] for f in fs],
                "cedula_valida": bool(k and not k.startswith("SC:") and cedula_valida(k)),
            })
        salida.sort(key=lambda p: clave(p["nombres"]))
        return salida

    def posibles_repetidos(self, personas: list[dict] | None = None) -> list[dict]:
        """Parejas que podrían ser la misma persona y aún nadie decidió."""
        ps = personas if personas is not None else self.personas()
        decididas = {r["id"] for r in self.con.execute("SELECT id FROM uniones")}
        por_clave = {p["clave"]: p for p in ps}
        pares: dict[str, dict] = {}

        def agregar(a, b, motivo):
            if a["clave"] == b["clave"]:
                return
            pid = "|".join(sorted([a["clave"], b["clave"]]))
            if pid in decididas or pid in pares:
                return
            pares[pid] = {"id": pid, "a": a, "b": b, "motivo": motivo}
        por_cel = defaultdict(list)
        for p in ps:
            for c in [p["celular"], *p["otros_celulares"]]:
                if len(c) == 10:
                    por_cel[c].append(p)
        for c, grupo in por_cel.items():
            for i in range(len(grupo)):
                for j in range(i + 1, len(grupo)):
                    if parecido(grupo[i]["nombres"], grupo[j]["nombres"]) >= 0.6:
                        agregar(grupo[i], grupo[j], f"mismo celular {c}")
        for p in ps:  # cédulas que difieren en un solo dígito (error al escribir)
            if not p["cedula"]:
                continue
            for i in range(10):
                for d in "0123456789":
                    otra = p["cedula"][:i] + d + p["cedula"][i + 1:]
                    if otra != p["cedula"] and otra in por_clave and \
                            parecido(p["nombres"], por_clave[otra]["nombres"]) >= 0.7:
                        agregar(p, por_clave[otra], "cédulas casi iguales (un dígito distinto)")
        por_palabra = defaultdict(list)
        for p in ps:
            for w in set(clave(p["nombres"]).split()):
                if len(w) > 3:
                    por_palabra[w].append(p)
        for p in ps:  # sin cédula: buscar por nombre parecido
            if p["cedula"]:
                continue
            vistos = set()
            for w in set(clave(p["nombres"]).split()):
                for q in por_palabra.get(w, [])[:500]:
                    if q["clave"] in vistos or q["clave"] == p["clave"]:
                        continue
                    vistos.add(q["clave"])
                    if parecido(p["nombres"], q["nombres"]) >= 0.85:
                        agregar(p, q, "sin cédula, nombre parecido")
        return list(pares.values())

    def decidir_repetido(self, a: str, b: str, decision: str):
        pid = "|".join(sorted([a, b]))
        self.con.execute("INSERT OR REPLACE INTO uniones VALUES(?,?,?,?,?,?)",
                         (pid, a, b, decision, self.usuario, ahora()))
        self.anotar("repetido", pid, "es la misma persona" if decision == "misma" else "son personas distintas")
        self.con.commit()

    # ------------------------------------------------------------- supervisión
    def resumen(self) -> dict:
        q = lambda sql, *a: self.con.execute(sql, a).fetchone()[0]  # noqa: E731
        return {
            "documentos": q("SELECT COUNT(*) FROM documentos"),
            "hojas": q("SELECT COUNT(*) FROM hojas"),
            "hojas_sin_tabla": q("SELECT COUNT(*) FROM hojas WHERE reconocida=0"),
            "filas": q("SELECT COUNT(*) FROM filas"),
            "pendientes": q("SELECT COUNT(*) FROM filas WHERE estado='pendiente'"),
            "revisadas": q("SELECT COUNT(*) FROM filas WHERE estado='revisada'"),
            "vacias": q("SELECT COUNT(*) FROM filas WHERE estado='vacia'"),
            "conflictos": q("SELECT COUNT(*) FROM conflictos WHERE estado='abierto'"),
        }

    def avance_por_usuario(self) -> list[dict]:
        hoy = datetime.now().date().isoformat()
        filas = self.con.execute(
            "SELECT revisado_por u, COUNT(*) n, SUM(revisado_en LIKE ?) hoy, MAX(revisado_en) ultima "
            "FROM filas WHERE estado IN ('revisada','vacia') AND revisado_por IS NOT NULL GROUP BY revisado_por",
            (hoy + "%",)).fetchall()
        docs = dict(self.con.execute("SELECT cargado_por, COUNT(*) FROM documentos GROUP BY cargado_por").fetchall())
        usuarios = {r["u"] for r in filas} | set(docs)
        datos = {r["u"]: r for r in filas}
        return sorted(({"usuario": u, "revisadas": datos[u]["n"] if u in datos else 0,
                        "hoy": (datos[u]["hoy"] or 0) if u in datos else 0,
                        "ultima": (datos[u]["ultima"] or "")[:16].replace("T", " ") if u in datos else "",
                        "documentos": docs.get(u, 0)} for u in usuarios), key=lambda d: -d["revisadas"])

    def historial(self, texto: str = "", usuario: str = "", limite: int = 2000) -> list[sqlite3.Row]:
        sql, args = "SELECT * FROM historial", []
        cond = []
        if usuario:
            cond.append("usuario=?")
            args.append(usuario)
        if texto:
            cond.append("(clave LIKE ? OR detalle LIKE ? OR accion LIKE ?)")
            args += [f"%{texto}%"] * 3
        if cond:
            sql += " WHERE " + " AND ".join(cond)
        sql += " ORDER BY cuando DESC LIMIT ?"
        return self.con.execute(sql, args + [limite]).fetchall()

    def conflictos_abiertos(self) -> list[sqlite3.Row]:
        return self.con.execute("SELECT * FROM conflictos WHERE estado='abierto' ORDER BY detectado_en").fetchall()

    def resolver_conflicto(self, cid: str, valores: dict):
        c = self.con.execute("SELECT * FROM conflictos WHERE id=?", (cid,)).fetchone()
        otro = json.loads(c["otro"])
        f = self.fila(c["fila"])
        # la versión resuelta reemplaza a las dos que chocaban
        ancestros = set(json.loads(f["ancestros"] or "[]")) | set(otro.get("ancestros", []))
        ancestros |= {otro.get("etiqueta", "")}
        self.con.execute("UPDATE filas SET ancestros=? WHERE id=?", (json.dumps(sorted(a for a in ancestros if a)), f["id"]))
        self.con.execute("UPDATE filas SET estado='pendiente' WHERE id=? AND estado!='revisada'", (f["id"],))
        self.guardar_revision(f["id"], valores, "revisada")
        self.con.execute("UPDATE conflictos SET estado='resuelto', resuelto_por=?, resuelto_en=? WHERE id=?",
                         (self.usuario, ahora(), cid))
        self.anotar("conflicto", c["fila"], "resolvió conflicto", {"con": c["otro_usuario"]})
        self.con.commit()

    def importaciones(self) -> list[sqlite3.Row]:
        return self.con.execute("SELECT * FROM importaciones ORDER BY importado_en DESC").fetchall()


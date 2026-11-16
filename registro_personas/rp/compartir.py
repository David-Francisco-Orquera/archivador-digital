"""Compartir por USB: exportar un paquete (.rpaq) e importarlo fusionando sin duplicar.

El paquete es un .zip con:
  paquete.json   quién lo exportó, cuándo, desde qué copia
  datos.json     documentos, hojas, filas, barrios, uniones e historial
  recortes/...   las imágenes de las filas y encabezados (para revisar y comparar)

Siempre se exporta TODO lo que la copia conoce: importar dos veces el mismo paquete,
o paquetes que se cruzan entre varias personas, no duplica nada.
"""
from __future__ import annotations

import json
import uuid
import zipfile
from datetime import datetime
from pathlib import Path

from .base import CAMPOS, Base, ahora

FORMATO = 1


def _filas_dict(rows) -> list[dict]:
    return [dict(r) for r in rows]


def exportar(base: Base, destino: Path, con_imagenes: bool = True) -> Path:
    destino = Path(destino)
    if destino.is_dir():
        nombre_u = "".join(c for c in base.usuario if c.isalnum() or c in " _-").strip().replace(" ", "_") or "copia"
        destino = destino / f"RegistroPersonas_{nombre_u}_{datetime.now():%Y-%m-%d_%H%M}.rpaq"
    c = base.con
    datos = {
        "documentos": _filas_dict(c.execute("SELECT * FROM documentos")),
        "hojas": _filas_dict(c.execute("SELECT * FROM hojas")),
        "filas": _filas_dict(c.execute("SELECT * FROM filas")),
        "barrios": _filas_dict(c.execute("SELECT * FROM barrios WHERE origen!='lista' OR parroquia!=''")),
        "uniones": _filas_dict(c.execute("SELECT * FROM uniones")),
        "historial": _filas_dict(c.execute("SELECT * FROM historial")),
        "importaciones": _filas_dict(c.execute("SELECT * FROM importaciones")),
    }
    paquete = {"formato": FORMATO, "paquete": uuid.uuid4().hex, "usuario": base.usuario,
               "puesto": base.puesto, "exportado_en": ahora(),
               "resumen": base.resumen()}
    tmp = destino.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("paquete.json", json.dumps(paquete, ensure_ascii=False, indent=1))
        z.writestr("datos.json", json.dumps(datos, ensure_ascii=False))
        if con_imagenes:
            for img in base.recortes.rglob("*.jpg"):
                z.write(img, "recortes/" + img.relative_to(base.recortes).as_posix(), compress_type=zipfile.ZIP_STORED)
    tmp.replace(destino)
    base.anotar("compartir", destino.name, "exportó paquete", {"filas": len(datos["filas"])})
    base.con.commit()
    return destino


def leer_paquete(ruta: Path) -> dict:
    with zipfile.ZipFile(ruta) as z:
        return json.loads(z.read("paquete.json"))


def _valores(f: dict) -> dict:
    return {k: (f.get(k) or "") for k in CAMPOS}


def importar(base: Base, ruta: Path) -> dict:
    """Fusiona un paquete en la base local. Devuelve un resumen de lo que trajo."""
    ruta = Path(ruta)
    with zipfile.ZipFile(ruta) as z:
        paquete = json.loads(z.read("paquete.json"))
        datos = json.loads(z.read("datos.json"))
        if paquete.get("puesto") == base.puesto:
            return {"error": "Este paquete salió de esta misma copia del programa: no hay nada que importar."}
        base.respaldo("antes_de_importar")
        c = base.con
        r = {"de": paquete.get("usuario", "?"), "documentos_nuevos": 0, "hojas_nuevas": 0, "filas_nuevas": 0,
             "revisiones_recibidas": 0, "conflictos": 0, "barrios": 0, "historial": 0, "por_usuario": {}}
        nombres_zip = set(z.namelist())

        def extraer(rel: str):
            destino = base.recortes / rel
            if not destino.exists() and ("recortes/" + rel) in nombres_zip:
                destino.parent.mkdir(parents=True, exist_ok=True)
                destino.write_bytes(z.read("recortes/" + rel))

        for d in datos.get("documentos", []):
            if c.execute("INSERT OR IGNORE INTO documentos VALUES(:hash,:nombre,:paginas,:cargado_por,:cargado_en)",
                         d).rowcount:
                r["documentos_nuevos"] += 1
        for h in datos.get("hojas", []):
            local = c.execute("SELECT * FROM hojas WHERE id=?", (h["id"],)).fetchone()
            doc16, pag = h["id"].rsplit("-", 1)
            for suf in ("enc", "pag"):
                extraer(f"{doc16}/{int(pag):03d}_{suf}.jpg")
            if local is None:
                c.execute("INSERT INTO hojas VALUES(:id,:documento,:pagina,:reconocida,:parroquia,:fecha,:tema,:lugar,"
                          ":barrio,:encabezado_texto,:editado_por,:editado_en)", h)
                r["hojas_nuevas"] += 1
            elif (h.get("editado_en") or "") > (local["editado_en"] or ""):
                c.execute("UPDATE hojas SET parroquia=:parroquia, fecha=:fecha, tema=:tema, lugar=:lugar, "
                          "barrio=:barrio, editado_por=:editado_por, editado_en=:editado_en WHERE id=:id", h)
        columnas = [k for k in datos["filas"][0].keys()] if datos.get("filas") else []
        for f in datos.get("filas", []):
            doc16, pag, num = f["id"].rsplit("-", 2)
            extraer(f"{doc16}/{int(pag):03d}_{int(num):02d}.jpg")
            local = c.execute("SELECT * FROM filas WHERE id=?", (f["id"],)).fetchone()
            if local is None:
                c.execute(f"INSERT INTO filas({','.join(columnas)}) VALUES({','.join(':' + k for k in columnas)})", f)
                r["filas_nuevas"] += 1
                if f.get("estado") in ("revisada", "vacia") and f.get("etiqueta"):
                    r["revisiones_recibidas"] += 1
                    u = f.get("revisado_por") or "?"
                    r["por_usuario"][u] = r["por_usuario"].get(u, 0) + 1
                continue
            res = _fusionar_fila(base, dict(local), f, paquete.get("usuario", "?"))
            if res == "tomada":
                r["revisiones_recibidas"] += 1
                u = f.get("revisado_por") or "?"
                r["por_usuario"][u] = r["por_usuario"].get(u, 0) + 1
            elif res == "conflicto":
                r["conflictos"] += 1
        for b in datos.get("barrios", []):
            local = c.execute("SELECT * FROM barrios WHERE clave=?", (b["clave"],)).fetchone()
            if local is None or ((b.get("editado_en") or "") > (local["editado_en"] or "") and b.get("parroquia")):
                if local is None or (local["parroquia"] or "") != (b.get("parroquia") or ""):
                    r["barrios"] += 1
                c.execute("INSERT OR REPLACE INTO barrios VALUES(:clave,:nombre,:parroquia,:origen,:editado_por,:editado_en)", b)
        for u in datos.get("uniones", []):
            local = c.execute("SELECT * FROM uniones WHERE id=?", (u["id"],)).fetchone()
            if local is None or (u.get("en") or "") > (local["en"] or ""):
                c.execute("INSERT OR REPLACE INTO uniones VALUES(:id,:a,:b,:decision,:por,:en)", u)
        for h in datos.get("historial", []):
            r["historial"] += c.execute("INSERT OR IGNORE INTO historial VALUES(:id,:cuando,:usuario,:puesto,:objeto,"
                                        ":clave,:accion,:detalle)", h).rowcount
        for i in datos.get("importaciones", []):
            c.execute("INSERT OR IGNORE INTO importaciones VALUES(:paquete,:de_usuario,:de_puesto,:exportado_en,"
                      ":importado_en,:importado_por,:resumen)", i)
        c.execute("INSERT OR REPLACE INTO importaciones VALUES(?,?,?,?,?,?,?)",
                  (paquete.get("paquete"), paquete.get("usuario"), paquete.get("puesto"), paquete.get("exportado_en"),
                   ahora(), base.usuario, json.dumps(r, ensure_ascii=False)))
        base.anotar("compartir", ruta.name, "importó paquete", {k: v for k, v in r.items() if k != "por_usuario"}
                    | {"de": r["de"]})
        c.commit()
    return r


def _fusionar_fila(base: Base, local: dict, otro: dict, de_usuario: str) -> str:
    """Decide qué versión de una fila queda. Devuelve 'igual', 'local', 'tomada' o 'conflicto'."""
    c = base.con
    et_l, et_o = local.get("etiqueta") or "", otro.get("etiqueta") or ""
    if not et_o or et_o == et_l:
        return "igual"
    anc_l = set(json.loads(local.get("ancestros") or "[]"))
    anc_o = set(json.loads(otro.get("ancestros") or "[]"))
    if et_o in anc_l:
        return "local"  # lo que llega es más viejo que lo que ya tengo
    if not et_l or et_l in anc_o:
        columnas = ["estado", "revisado_por", "revisado_en", "etiqueta", "ancestros"] + CAMPOS
        c.execute(f"UPDATE filas SET {', '.join(k + '=?' for k in columnas)} WHERE id=?",
                  [otro.get(k) for k in columnas] + [local["id"]])
        _cerrar_conflictos(base, local["id"])
        return "tomada"
    # las dos copias cambiaron la misma fila sin ver el cambio de la otra
    if _valores(local) == _valores(otro) and local.get("estado") == otro.get("estado"):
        nuevos = sorted((anc_l | anc_o | {et_o}) - {et_l})
        c.execute("UPDATE filas SET ancestros=? WHERE id=?", (json.dumps(nuevos), local["id"]))
        return "igual"
    ya = c.execute("SELECT id FROM conflictos WHERE fila=? AND estado='abierto' AND otro LIKE ?",
                   (local["id"], f'%"etiqueta": "{et_o}"%')).fetchone()
    if ya:
        return "conflicto"
    c.execute("INSERT INTO conflictos VALUES(?,?,?,?,?,?,?,?)",
              (uuid.uuid4().hex, local["id"], json.dumps(otro, ensure_ascii=False), otro.get("revisado_por") or de_usuario,
               ahora(), "abierto", "", ""))
    base.anotar("conflicto", local["id"], "conflicto detectado",
                {"local": local.get("revisado_por"), "otro": otro.get("revisado_por")})
    return "conflicto"


def _cerrar_conflictos(base: Base, fila_id: str):
    base.con.execute("UPDATE conflictos SET estado='superado', resuelto_por='(automático)', resuelto_en=? "
                     "WHERE fila=? AND estado='abierto'", (ahora(), fila_id))

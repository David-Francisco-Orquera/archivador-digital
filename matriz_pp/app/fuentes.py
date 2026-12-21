"""De dónde sale cada dato: los archivos que leyó el programa, con su fecha. Sirve para decirlo en la ventana y
en el tablero, y para notar cuándo un Excel cambió en la PC (y volver a leerlo solo).
Cada fuente nueva (p. ej. los pagos de planillas de SmartGob) se agrega aquí con una línea."""
from __future__ import annotations

import datetime as dt
from pathlib import Path


def _fecha(ruta) -> str:
    try:
        return dt.datetime.fromtimestamp(Path(ruta).stat().st_mtime).strftime("%d/%m/%Y %H:%M")
    except OSError:
        return ""


def firma(rutas) -> tuple:
    """(ruta, fecha de modificación, tamaño) de cada archivo: si algo cambia, la firma cambia."""
    out = []
    for r in rutas:
        if not r:
            continue
        try:
            st = Path(r).stat()
            out.append((str(r), st.st_mtime_ns, st.st_size))
        except OSError:
            out.append((str(r), None, None))
    return tuple(out)


def lista(p) -> list[dict]:
    """Una línea por fuente: qué aporta, si está, de qué archivo y de cuándo."""
    def una(que, aporta, ruta, extra=""):
        if not ruta:
            return {"que": que, "aporta": aporta, "listo": False, "archivo": "", "fecha": "",
                    "detalle": "no se eligió (es opcional)"}
        fecha = _fecha(ruta)
        return {"que": que, "aporta": aporta, "listo": True, "archivo": Path(ruta).name, "fecha": fecha,
                "detalle": f"{Path(ruta).name}{extra} · guardado el {fecha}" if fecha else Path(ruta).name + extra}
    out = [una("Matriz de parroquias", "obras priorizadas, valores por año y observaciones (es la verdad)",
               p.ruta_parroquias),
           una("Contratos y convenios", "qué contrato y qué proceso tiene cada obra", p.ruta_contratos)]
    fis = list(p.rutas_fi or [])
    if fis:
        out.append({"que": "Formatos de inversión (FI)", "aporta": "lo priorizado por cada parroquia, para comparar",
                    "listo": True, "archivo": ", ".join(Path(f).name for f in fis), "fecha": _fecha(fis[0]),
                    "detalle": f"{len(fis)} archivo(s): " + ", ".join(Path(f).name for f in fis[:3])
                               + ("..." if len(fis) > 3 else "")})
    else:
        out.append(una("Formatos de inversión (FI)", "lo priorizado por cada parroquia, para comparar", None))
    sercop = p.ruta_sercop if p.ruta_sercop and Path(p.ruta_sercop).exists() else None
    out.append(una("Portal de Compras Públicas (SERCOP)", "código, monto y estado de cada proceso", sercop,
                   f" ({p.n_municipio:,} procesos del Municipio)".replace(",", ".") if sercop and p.n_municipio else ""))
    conv = getattr(p, "convenios_web", None) or []
    if conv:
        from . import convenios_web as CW
        d = CW.leer()
        pp = sum(1 for c in conv if c["es_pp"])
        out.append({"que": "Convenios (página del Municipio)", "aporta": "qué convenio firmó cada obra, y qué es del PP",
                    "listo": True, "archivo": CW.archivo().name, "fecha": str(d.get("bajado", ""))[:10],
                    "detalle": f"{len(conv)} de sus parroquias, {pp} de obras de sus matrices o FI · bajados el "
                               f"{str(d.get('bajado', ''))[:10]}"})
    else:
        out.append(una("Convenios (página del Municipio)", "qué convenio firmó cada obra, y qué es del PP", None))
    qx = getattr(p, "quipux", None) or []
    from . import quipux_web as QX
    dq = QX.leer()
    if dq.get("documentos"):
        cambios = sum(1 for q in qx if q.get("tipo") == "Cambio de priorización")
        out.append({"que": "Quipux (Presupuesto Participativo)", "aporta": "el historial: priorizaciones, cambios y "
                    "oficios de cada obra", "listo": True, "archivo": QX.archivo().name,
                    "fecha": str(dq.get("bajado", ""))[:10],
                    "detalle": f"{len(qx)} del PP, {cambios} cambios de priorización · leídos el "
                               f"{str(dq.get('bajado', ''))[:10]}"})
    else:
        out.append(una("Quipux (Presupuesto Participativo)", "el historial: priorizaciones, cambios y oficios de "
                       "cada obra", None))
    return out

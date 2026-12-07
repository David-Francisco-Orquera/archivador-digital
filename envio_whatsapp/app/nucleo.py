"""Lógica de Envio WhatsApp, SIN ventana (se prueba con pytest).

- Lee la lista de contactos de un Excel (columnas nombre, telefono, consentimiento).
- Convierte los celulares de Ecuador al formato internacional (0991234567 -> 593991234567).
- Envía una plantilla APROBADA por la Cloud API de Meta (solo urllib, sin librerías extra).
- Guarda un registro en Excel; lo que falla queda amarillo.

"ACEPTADO" significa que Meta recibió el pedido, no que el mensaje se entregó.
"""
from __future__ import annotations

import json
import re
import time
import unicodedata
import urllib.error
import urllib.request
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path

from piezas import excel

CONFIG_ARCHIVO = "configuracion.json"


@dataclass
class Config:
    token: str = ""
    phone_number_id: str = ""
    version_api: str = "v25.0"
    plantilla: str = "hello_world"
    idioma: str = "en_US"
    maximo: int = 5          # tope por cada envío (prueba = 5; el límite de Meta sin verificar es 250/día)
    pausa: float = 1.0       # segundos entre mensajes

    def falta(self) -> str:
        if not self.token.strip():
            return "Falta el token de acceso."
        if not self.phone_number_id.strip().isdigit():
            return "Falta el Phone Number ID (solo números)."
        if not self.plantilla.strip():
            return "Falta el nombre de la plantilla."
        return ""


def cargar_config(carpeta: Path) -> Config:
    ruta = Path(carpeta) / CONFIG_ARCHIVO
    if ruta.exists():
        try:
            datos = json.loads(ruta.read_text(encoding="utf-8"))
            return Config(**{k: v for k, v in datos.items() if k in Config.__dataclass_fields__})
        except (ValueError, TypeError):
            pass
    return Config()


def guardar_config(cfg: Config, carpeta: Path) -> Path:
    ruta = Path(carpeta) / CONFIG_ARCHIVO
    ruta.write_text(json.dumps(asdict(cfg), indent=2, ensure_ascii=False), encoding="utf-8")
    return ruta


# ------------------------------------------------------------------ teléfonos
def normalizar_telefono(valor) -> str | None:
    """Celular de Ecuador -> '5939XXXXXXXX'. None si no es un celular válido."""
    if valor is None:
        return None
    if isinstance(valor, float):
        valor = int(valor)
    t = re.sub(r"\D", "", str(valor))
    if t.startswith("09") and len(t) == 10:
        t = "593" + t[1:]
    elif t.startswith("9") and len(t) == 9:
        t = "593" + t
    return t if re.fullmatch(r"5939\d{8}", t) else None


# ------------------------------------------------------------------ contactos
def _clave(t) -> str:
    t = unicodedata.normalize("NFKD", str(t or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z]", "", t.lower())


def leer_contactos(ruta) -> list[dict]:
    """Devuelve [{fila, nombre, telefono_original, consentimiento}] del Excel."""
    tabla = excel.leer_tabla(ruta, obligatorias=("nombre", "telefono"))
    if not tabla:
        raise ValueError("El Excel no tiene las columnas 'nombre' y 'telefono'.")
    contactos = []
    for f in tabla:
        cols = {_clave(k): v for k, v in f.items()}
        nombre = str(cols.get("nombre") or "").strip()
        tel = cols.get("telefono", cols.get("celular"))
        cons = str(cols.get("consentimiento") or "").strip().upper()
        if not nombre and tel in (None, ""):
            continue
        contactos.append({"fila": f.get("_fila"), "nombre": nombre, "telefono_original": tel,
                          "consentimiento": cons})
    return contactos


def crear_excel_en_blanco(ruta) -> Path:
    cols = [("nombre", 32), ("telefono", 16), ("consentimiento", 16)]
    ruta = excel.guardar([excel.Hoja("contactos", cols, [["EJEMPLO - borre esta fila", "0991234567", "NO"]],
                                     amarillas={(0, 0), (0, 1), (0, 2)})], ruta)
    from openpyxl import load_workbook
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = load_workbook(str(ruta))
    ws = wb["contactos"]
    for fila in range(2, 2001):
        ws.cell(row=fila, column=2).number_format = "@"   # que Excel no borre el 0 inicial
    dv = DataValidation(type="list", formula1='"SI,NO"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C2000")
    wb.save(str(ruta))
    return ruta


# ------------------------------------------------------------------ envío
ERRORES = {
    190: "Token vencido o inválido: genere uno nuevo en el panel de Meta y péguelo en Configuración.",
    131030: "Ese número no está en la lista de destinatarios de prueba del panel de Meta.",
    132001: "La plantilla no existe o no está aprobada en ese idioma.",
    131026: "El número no tiene WhatsApp o no pudo recibir el mensaje.",
    131047: "Pasaron más de 24 horas desde la última respuesta: solo se pueden enviar plantillas.",
    130429: "Demasiados mensajes por segundo: suba la pausa entre mensajes.",
    131056: "Demasiados mensajes seguidos al mismo número.",
}


def enviar_plantilla(cfg: Config, telefono: str, timeout: float = 30) -> dict:
    """POST a la Cloud API. Devuelve {estado, codigo_http, message_id, error}."""
    url = f"https://graph.facebook.com/{cfg.version_api.strip()}/{cfg.phone_number_id.strip()}/messages"
    cuerpo = json.dumps({
        "messaging_product": "whatsapp", "to": telefono, "type": "template",
        "template": {"name": cfg.plantilla.strip(), "language": {"code": cfg.idioma.strip()}},
    }).encode("utf-8")
    pedido = urllib.request.Request(url, data=cuerpo, method="POST", headers={
        "Authorization": f"Bearer {cfg.token.strip()}", "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(pedido, timeout=timeout) as r:
            datos = json.loads(r.read().decode("utf-8") or "{}")
            msgs = datos.get("messages") or [{}]
            return {"estado": "ACEPTADO", "codigo_http": r.status, "message_id": msgs[0].get("id", ""), "error": ""}
    except urllib.error.HTTPError as e:
        try:
            err = json.loads(e.read().decode("utf-8")).get("error", {})
        except ValueError:
            err = {}
        texto = ERRORES.get(err.get("code")) or err.get("message") or str(e)
        return {"estado": "ERROR", "codigo_http": e.code, "message_id": "", "error": f"{texto} (código {err.get('code', '-')})"}
    except (urllib.error.URLError, TimeoutError, OSError) as e:
        return {"estado": "ERROR", "codigo_http": "", "message_id": "", "error": f"Sin conexión o tiempo agotado: {e}"}


def procesar(t, contactos: list[dict], cfg: Config, real: bool, enviar=enviar_plantilla) -> list[dict]:
    """Corre en segundo plano. Sin 'real' solo simula. Una fila de registro por contacto."""
    filas, enviados, vistos = [], 0, set()
    total = len(contactos)
    for i, c in enumerate(contactos, start=1):
        if t is not None:
            if t.parar:
                break
            t.avisar(i, total, c["nombre"])
        tel = normalizar_telefono(c["telefono_original"])
        f = {"fecha_hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "nombre": c["nombre"],
             "telefono": tel or str(c["telefono_original"] or ""), "estado": "", "codigo_http": "",
             "message_id": "", "error": ""}
        if c["consentimiento"] != "SI":
            f["estado"], f["error"] = "SIN_CONSENTIMIENTO", "No tiene SI en consentimiento: no se envía."
        elif not tel:
            f["estado"], f["error"] = "NUMERO_INVALIDO", "No es un celular de Ecuador (10 dígitos, empieza con 09)."
        elif tel in vistos:
            f["estado"], f["error"] = "REPETIDO", "Ese número ya estaba más arriba en la lista."
        elif enviados >= cfg.maximo:
            f["estado"], f["error"] = "NO_ENVIADO", f"Se llegó al máximo de {cfg.maximo} por envío."
        elif not real:
            f["estado"] = "SIMULADO"
            vistos.add(tel)
            enviados += 1
        else:
            f.update(enviar(cfg, tel))
            vistos.add(tel)
            enviados += 1
            if cfg.pausa > 0 and i < total:
                time.sleep(cfg.pausa)
        filas.append(f)
    return filas


COLUMNAS = [("Fecha y hora", 20), ("Nombre", 30), ("Teléfono", 16), ("Estado", 20), ("Código HTTP", 11),
            ("ID del mensaje", 38), ("Detalle", 60)]
CLAVES = ["fecha_hora", "nombre", "telefono", "estado", "codigo_http", "message_id", "error"]
ESTADOS_BIEN = {"ACEPTADO", "SIMULADO"}


def resumen(filas: list[dict]) -> str:
    cuenta: dict[str, int] = {}
    for f in filas:
        cuenta[f["estado"]] = cuenta.get(f["estado"], 0) + 1
    return " | ".join(f"{k}: {v}" for k, v in sorted(cuenta.items())) or "Sin filas"


def guardar_registro(filas: list[dict], ruta) -> Path:
    datos = [[f[k] for k in CLAVES] for f in filas]
    amarillas = {(i, j) for i, f in enumerate(filas) if f["estado"] not in ESTADOS_BIEN for j in (3, 6)}
    return excel.guardar([excel.Hoja("registro", COLUMNAS, datos, amarillas=amarillas)], ruta)

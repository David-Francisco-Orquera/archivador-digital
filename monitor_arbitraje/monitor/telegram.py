"""Mensajes y archivos por Telegram (opcional: si no hay token, no hace nada)."""
from __future__ import annotations

import json
import urllib.request
import uuid
from pathlib import Path


def _post(url: str, cuerpo: bytes, tipo: str) -> bool:
    req = urllib.request.Request(url, data=cuerpo, headers={"Content-Type": tipo})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.loads(r.read().decode("utf-8")).get("ok", False)
    except Exception:  # noqa: BLE001  un aviso que falla no detiene el monitor
        return False


def enviar(token: str, chat: str, texto: str) -> bool:
    if not token or not chat:
        return False
    ok = True
    for i in range(0, len(texto), 3900):
        cuerpo = json.dumps({"chat_id": chat, "text": texto[i:i + 3900], "disable_web_page_preview": True}).encode()
        ok = _post(f"https://api.telegram.org/bot{token}/sendMessage", cuerpo, "application/json") and ok
    return ok


def enviar_archivo(token: str, chat: str, ruta: Path, texto: str = "") -> bool:
    if not token or not chat:
        return False
    limite = uuid.uuid4().hex
    partes = []
    for k, v in (("chat_id", chat), ("caption", texto[:1000])):
        partes.append(f'--{limite}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode())
    partes.append(f'--{limite}\r\nContent-Disposition: form-data; name="document"; filename="{ruta.name}"\r\n'
                  f"Content-Type: application/octet-stream\r\n\r\n".encode() + ruta.read_bytes() + b"\r\n")
    partes.append(f"--{limite}--\r\n".encode())
    return _post(f"https://api.telegram.org/bot{token}/sendDocument", b"".join(partes),
                 f"multipart/form-data; boundary={limite}")


def leer_comandos(token: str, chat: str, desde: int, espera: int = 25) -> tuple[list[str], int]:
    """Mensajes nuevos de ESE chat (los demás se ignoran). Devuelve (textos, siguiente offset).
    OJO: solo un programa puede leer los mensajes de un bot; por eso esto se usa solo con un bot propio."""
    url = f"https://api.telegram.org/bot{token}/getUpdates?timeout={espera}&offset={desde}"
    try:
        with urllib.request.urlopen(url, timeout=espera + 10) as r:
            datos = json.loads(r.read().decode("utf-8"))
    except Exception:  # noqa: BLE001
        return [], desde
    textos, siguiente = [], desde
    for u in datos.get("result") or []:
        siguiente = max(siguiente, int(u.get("update_id", 0)) + 1)
        m = u.get("message") or {}
        if str((m.get("chat") or {}).get("id")) == str(chat) and m.get("text"):
            textos.append(m["text"].strip())
    return textos, siguiente

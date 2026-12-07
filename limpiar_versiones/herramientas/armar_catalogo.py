"""Arma catalogo.json: la ÚLTIMA versión publicada de cada programa (y las anteriores que ya se conocían).

Lo corre GitHub (workflow catalogo-versiones.yml) cada vez que se publica un programa. Para cada
publicación de este repo lee SOLO el índice del zip (pide al servidor los últimos KB, no baja los
200 MB) y anota el .exe de adentro: tamaño, CRC (huella) y fecha, más la lista de archivos del paquete.

Uso:  GH_TOKEN=... python limpiar_versiones/herramientas/armar_catalogo.py --repo dueño/repo \
          --anterior catalogo_anterior.json --salida catalogo.json
"""
from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import os
import re
import sys
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

AQUI = Path(__file__).resolve().parents[1]
RAIZ = AQUI.parent
sys.path.insert(0, str(AQUI))

from app.programas import POR_ETIQUETA  # noqa: E402

# Dónde está VERSION en el código de los programas que no publican version.txt
VERSION_EN_CODIGO = {
    "registro-personas": "registro_personas/rp/__init__.py",
    "generador-convenios": "generador_convenios/conv/__init__.py",
    "generador-invitaciones": "invitaciones/inv/nucleo.py",
    "base-convenios": "base_convenios/bc/__init__.py",
    "limpiar-versiones": "limpiar_versiones/app/__init__.py",
    "envio-whatsapp": "envio_whatsapp/app/__init__.py",
    "matriz-ordenanzas": "matriz_ordenanzas/app/__init__.py",
    "explorador-sitios": "explorador_sitios/app/__init__.py",
}


def _pedir(url: str, token: str = "", rango: str = "", accept: str = "application/vnd.github+json") -> bytes:
    h = {"User-Agent": "catalogo-versiones", "Accept": accept}
    if token:
        h["Authorization"] = "Bearer " + token
    if rango:
        h["Range"] = rango
    with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=120) as r:  # noqa: S310
        return r.read()


class ZipRemoto(io.RawIOBase):
    """Archivo de solo lectura sobre HTTP con pedidos por partes (Range): zipfile solo lee el índice."""

    def __init__(self, url: str, tam: int):
        self.url, self.tam, self.pos = url, tam, 0

    def seekable(self):
        return True

    def readable(self):
        return True

    def tell(self):
        return self.pos

    def seek(self, pos, desde=0):
        self.pos = pos if desde == 0 else (self.pos + pos if desde == 1 else self.tam + pos)
        return self.pos

    def read(self, n=-1):
        if n is None or n < 0:
            n = self.tam - self.pos
        if n <= 0 or self.pos >= self.tam:
            return b""
        fin = min(self.tam, self.pos + n) - 1
        datos = _pedir(self.url, rango=f"bytes={self.pos}-{fin}", accept="*/*")
        self.pos += len(datos)
        return datos

    def readinto(self, b):
        d = self.read(len(b))
        b[:len(d)] = d
        return len(d)


def url_directa(repo: str, asset_id: int, token: str) -> str:
    """El link firmado del archivo (GitHub redirige a otro servidor que sí acepta Range)."""
    class _NoSeguir(urllib.request.HTTPRedirectHandler):
        def redirect_request(self, *a, **k):
            return None
    op = urllib.request.build_opener(_NoSeguir)
    req = urllib.request.Request(f"https://api.github.com/repos/{repo}/releases/assets/{asset_id}",
                                 headers={"Authorization": "Bearer " + token, "Accept": "application/octet-stream",
                                          "User-Agent": "catalogo-versiones"})
    try:
        op.open(req, timeout=60)
    except urllib.error.HTTPError as e:
        if e.code in (301, 302, 303, 307, 308):
            return e.headers["Location"]
        raise
    raise RuntimeError("GitHub no redirigió la descarga")


def datos_del_zip(zf: zipfile.ZipFile, exe: str | None) -> dict:
    """Tamaño, CRC y fecha del .exe; archivos del paquete sin la primera carpeta ni lo interno."""
    nombres = [i for i in zf.infolist() if not i.is_dir()]
    r: dict = {"archivos": []}
    for i in nombres:
        partes = i.filename.replace("\\", "/").split("/")
        rel = "/".join(partes[1:]) if len(partes) > 1 else partes[0]
        if partes[-1].lower() == (exe or "").lower() and len(partes) <= 2:
            r.update(exe_tam=i.file_size, exe_crc=i.CRC, exe_fecha=dt.datetime(*i.date_time).isoformat(timespec="minutes"))
        if rel.split("/")[0].lower() not in ("_internal", "tesseract_portable", "python"):
            r["archivos"].append(rel)
    r["archivos"].sort()
    return r


def version_en_codigo(pid: str) -> str:
    f = VERSION_EN_CODIGO.get(pid)
    if not f or not (RAIZ / f).exists():
        return ""
    m = re.search(r'^VERSION\s*=\s*["\']([^"\']+)', (RAIZ / f).read_text(encoding="utf-8"), re.M)
    return m.group(1) if m else ""


def armar(repo: str, token: str, anterior: dict | None) -> dict:
    pubs = json.loads(_pedir(f"https://api.github.com/repos/{repo}/releases?per_page=100", token))
    ant = (anterior or {}).get("programas", {})
    salida: dict = {"generado": dt.datetime.now(dt.timezone.utc).isoformat(timespec="minutes"), "programas": {}}
    for pub in pubs:
        prog = POR_ETIQUETA.get(pub["tag_name"])
        if not prog:
            continue
        zips = [a for a in pub["assets"] if a["name"].lower().endswith(".zip")]
        if not zips:
            continue
        a = zips[0]
        version = ""
        for v in pub["assets"]:
            if v["name"] == "version.txt":
                version = _pedir(url_directa(repo, v["id"], token), accept="*/*").decode("utf-8-sig").strip()
        version = version or version_en_codigo(prog["id"])
        url = url_directa(repo, a["id"], token)
        with zipfile.ZipFile(io.BufferedReader(ZipRemoto(url, a["size"]), buffer_size=1 << 16)) as zf:
            info = datos_del_zip(zf, prog.get("exe"))
        info.update(version=version, fecha=pub["published_at"][:10], publicada=pub["published_at"],
                    zip=a["name"], titulo=pub["name"], descarga=pub["html_url"])
        conocidas = list(ant.get(prog["id"], {}).get("conocidas", []))
        previa = ant.get(prog["id"])
        if previa and previa.get("exe_crc") is not None and previa.get("exe_crc") != info.get("exe_crc"):
            conocidas.append({k: previa.get(k) for k in ("version", "fecha", "exe_tam", "exe_crc")})
        info["conocidas"] = conocidas[-30:]
        salida["programas"][prog["id"]] = info
        print(f"{prog['id']}: versión {version or '-'} del {info['fecha']}, exe {info.get('exe_tam')} bytes")
    for pid, previa in ant.items():  # programas que ya no tienen publicación: se conserva lo último conocido
        salida["programas"].setdefault(pid, previa)
    return salida


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY", ""))
    ap.add_argument("--anterior", default="")
    ap.add_argument("--salida", default="catalogo.json")
    a = ap.parse_args()
    token = os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN") or ""
    anterior = None
    if a.anterior and Path(a.anterior).exists():
        try:
            anterior = json.loads(Path(a.anterior).read_text(encoding="utf-8"))
        except ValueError:
            anterior = None
    cat = armar(a.repo, token, anterior)
    Path(a.salida).write_text(json.dumps(cat, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"Listo: {a.salida} ({len(cat['programas'])} programas)")
    return 0


if __name__ == "__main__":
    sys.exit(main())

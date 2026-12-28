"""Arma huellas.bin con la historia completa de los repositorios de David (clones --bare).
Uso: python limpiar_codigos/herramientas/armar_huellas.py salida.bin repo1.git repo2.git ...
El resultado NO se sube a este repo (es público)."""
import datetime as dt
import os
import re
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from app.huellas import Huellas, lineas_de, numero, texto_de  # noqa: E402
from app.nucleo import EXT_CODIGO, EXT_TRABAJO  # noqa: E402

DE_OTROS = re.compile(r"(^|/)(vendor|node_modules|third_party|site-packages)/|\.min\.(js|css)$|"
                      r"(^|/)(licen[cs]e|copying)[^/]*$", re.I)
SIN_VALOR = {".ttf", ".otf", ".woff", ".woff2", ".whl", ".traineddata", ".gz"}


def main(salida, repos):
    archivos, codigo, lineas, de_otros, commits = set(), set(), set(), set(), set()
    for r in repos:
        def git(*a, entrada=None, repo=r):
            return subprocess.run(["git", "-C", repo, *a], input=entrada, capture_output=True, check=True).stdout
        commits |= {numero(c) for c in git("rev-list", "--all").decode().split()}
        rutas = {}
        for ln in git("rev-list", "--objects", "--all").decode("utf-8", "replace").splitlines():
            sha, _, ruta = ln.partition(" ")
            rutas[sha] = ruta
        info = git("cat-file", "--batch-check=%(objectname) %(objecttype) %(objectsize)",
                   entrada="\n".join(rutas).encode()).decode().splitlines()
        for ln in info:
            sha, tipo, tam = ln.split()
            if tipo != "blob":
                continue
            ruta, tam = rutas[sha], int(tam)
            ext = os.path.splitext(ruta)[1].lower()
            archivos.add(numero(sha))
            ajeno = bool(DE_OTROS.search(ruta))
            if tam >= 120 and not ajeno and ext not in SIN_VALOR and ext not in EXT_TRABAJO:
                codigo.add(numero(sha))
            if ext in EXT_CODIGO and tam < 5_000_000:
                (de_otros if ajeno else lineas).update(lineas_de(texto_de(git("cat-file", "blob", sha))))
    h = Huellas(dt.date.today().isoformat(), archivos=archivos, codigo=codigo, lineas=lineas - de_otros,
                commits=commits)
    h.guardar(salida)
    print({n: len(getattr(h, n)) for n in ("archivos", "codigo", "lineas", "commits")}, os.path.getsize(salida))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2:])

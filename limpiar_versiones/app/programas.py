"""Los programas de David que este programa sabe reconocer (lo fijo; las versiones publicadas vienen
del catálogo que arma GitHub, ver herramientas/armar_catalogo.py).

Cada programa se reconoce por:
  - exe:      su .exe (programas armados con PyInstaller), o
  - marcas:   archivos que solo él tiene (programas con Python portable: Buscador, Quitar Repetidos, Quipux)
  - zip:      nombre de su zip (expresión regular, sin importar mayúsculas)
"""
from __future__ import annotations

import re

PROGRAMAS: list[dict] = [
    {"id": "archivador", "nombre": "Archivador digital", "exe": "Archivador.exe", "etiqueta": "ultima-version",
     "zip": r"^archivador(?!.*quipux).*\.zip$"},
    {"id": "registro-personas", "nombre": "Registro de Personas", "exe": "RegistroPersonas.exe",
     "etiqueta": "registro-personas", "zip": r"^registro_?personas.*\.zip$"},
    {"id": "generador-convenios", "nombre": "Generador de convenios", "exe": "GeneradorConvenios.exe",
     "etiqueta": "generador-convenios", "zip": r"^generador_?convenios.*\.zip$"},
    {"id": "generador-invitaciones", "nombre": "Generador de invitaciones", "exe": "GeneradorInvitaciones.exe",
     "etiqueta": "generador-invitaciones", "zip": r"^generador_?invitaciones.*\.zip$"},
    {"id": "base-convenios", "nombre": "Base de convenios", "exe": "BaseConvenios.exe",
     "etiqueta": "base-convenios", "zip": r"^base_?convenios.*\.zip$"},
    {"id": "envio-whatsapp", "nombre": "Envío WhatsApp", "exe": "EnvioWhatsApp.exe",
     "etiqueta": "envio-whatsapp", "zip": r"^envio_?whatsapp.*\.zip$"},
    {"id": "limpiar-versiones", "nombre": "Limpiar versiones viejas", "exe": "LimpiarVersiones.exe",
     "etiqueta": "limpiar-versiones", "zip": r"^limpiar_?versiones.*\.zip$"},
    {"id": "matriz-ordenanzas", "nombre": "Matriz de ordenanzas", "exe": "MatrizOrdenanzas.exe",
     "etiqueta": "matriz-ordenanzas", "zip": r"^matriz_?ordenanzas.*\.zip$"},
    {"id": "explorador-sitios", "nombre": "Explorador de sitios", "exe": "ExploradorSitios.exe",
     "etiqueta": "explorador-sitios", "zip": r"^explorador_?sitios.*\.zip$"},
    # Programas sueltos de antes, que ya están DENTRO del Archivador (pantallas 5 y 6)
    {"id": "buscador-indice", "nombre": "Buscador de índice (suelto)", "marcas": ["Abrir Buscador.bat"],
     "zip": r"^buscador_?indice.*\.zip$",
     "reemplazado": "Ya está dentro del Archivador (pantalla 5, Buscador de índice)."},
    {"id": "quitar-repetidos", "nombre": "Quitar Repetidos (suelto)", "marcas": ["Abrir Quitar Repetidos.bat"],
     "zip": r"^quitar_?repetidos.*\.zip$",
     "reemplazado": "Ya está dentro del Archivador (pantalla 6, Quitar repetidos)."},
    # Sin publicación en GitHub: solo se compara la versión que dice el nombre del zip o de la carpeta
    {"id": "archivador-quipux", "nombre": "Archivador Quipux", "marcas": ["INICIAR_ARCHIVO.bat",
                                                                         "programa/archivador.pyc"],
     "zip": r"^(archivador_?quipux|programa_v\d).*\.zip$", "sin_publicar": True},
]

POR_ID = {p["id"]: p for p in PROGRAMAS}
POR_EXE = {p["exe"].lower(): p for p in PROGRAMAS if p.get("exe")}
POR_ETIQUETA = {p["etiqueta"]: p for p in PROGRAMAS if p.get("etiqueta")}

# Archivos del usuario que NUNCA se pierden: si están dentro de una copia vieja, se guardan aparte antes de moverla
PROTEGIDOS = {"correcciones.sqlite", "tipos_aprendidos.json"}
EXT_DATOS = {".sqlite", ".db", ".xlsx", ".xlsm", ".xls", ".docx", ".doc", ".pdf", ".csv", ".json", ".txt", ".md",
             ".jpg", ".jpeg", ".png", ".odt", ".ods"}
# Carpetas internas del programa (no tienen datos del usuario)
INTERNAS = {"_internal", "tesseract_portable", "python", "lib", "logs", "__pycache__", "diagnostico"}
NO_SON_DATOS = {"version.txt", "leeme.txt", "actualizacion.json", "license", "license.txt", "cache_textos.json"}

_VERSION = re.compile(r"(?:^|[^a-z0-9])v(?:ersi[oó]n)?[ _.-]?(\d+(?:\.\d+){0,2})(?![\d.]*\d)", re.I)


def version_en_texto(texto: str) -> str:
    """'BuscadorIndice_v1.2.zip' -> '1.2'; 'BUSCADOR ... v1.3' -> '1.3'; sin versión -> ''."""
    m = _VERSION.search(texto or "")
    return m.group(1) if m else ""


def numeros(v: str) -> tuple:
    return tuple(int(x) for x in re.findall(r"\d+", v or ""))


def programa_por_zip(nombre: str) -> dict | None:
    n = nombre.lower().replace(" ", "_")
    for p in PROGRAMAS:
        if re.search(p["zip"], n):
            return p
    return None

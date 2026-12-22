"""Cargador de configuracion del archivador.

Lee config/config.json (en la Fase 7 vivira junto al exe en el paquete
portable). Todas las rutas de la configuracion son RELATIVAS a la carpeta
base de la aplicacion (resueltas por utilidades.comunes.resolver_ruta).
"""
from __future__ import annotations

import json

from utilidades.comunes import resolver_ruta

VALORES_DEFECTO = {
    "idioma_ocr": "spa",
    "dpi_renderizado": 300,
    "dpi_minimo": 300,
    "dpi_maximo": 400,
    "confianza_minima_pagina": 60,
    "confianza_umbral_reintento": 80,
    "psm_inicial": 3,
    "psm_reintento": [3, 6, 4],
    "preprocesado": {
        "deskew": True,
        "rotacion_osd": True,
        "verificar_rotacion": True,
        "rotacion_por_lectura": True,   # si OSD no decide (poco texto), se prueba leyendo
        "eliminar_ruido": True,
        "binarizacion_adaptativa": True,
        "limite_inclinacion_grados": 10,
    },
    "texto_digital_valido": {"min_caracteres": 30, "rehacer_ocr_capa_invisible": True},
    "salida": {"carpeta": "salida", "calidad_jpeg": 80},
    "log": {"carpeta": "logs", "nivel": "INFO"},
    # 4.7: IA en la nube, DESACTIVADA por defecto (los documentos saldrian del equipo)
    "ia_nube": {"activada": False, "archivo_clave": "config/clave_api.txt",
                "solo_paginas_confianza_menor_a": 60},
}


def cargarConfig(nombre: str = "config.json") -> dict:
    """Carga el JSON y lo fusiona con los valores por defecto.

    Es tolerante: si falta la clave, usa el defecto; si existe, respeta el
    JSON editable (nada de valores codificados de mas en el modulo).
    """
    opciones = _copiaProfunda(VALORES_DEFECTO)
    ruta = resolver_ruta("config") / nombre
    if not ruta.exists():
        return opciones
    with open(ruta, "r", encoding="utf-8-sig") as f:
        datos = json.load(f)
    _fusionar(opciones, datos)
    return opciones


def guardarConfig(opciones: dict, nombre: str = "config.json") -> None:
    """Guarda la configuracion (pantalla Configuracion de la interfaz).
    Se escribe primero a un archivo temporal dentro de config/ y luego se
    reemplaza, para no dejar el JSON a medias si se corta la corriente."""
    ruta = resolver_ruta("config") / nombre
    temporal = ruta.with_suffix(".tmp")
    with open(temporal, "w", encoding="utf-8") as f:
        json.dump(opciones, f, ensure_ascii=False, indent=2)
    temporal.replace(ruta)


def _copiaProfunda(origen: dict) -> dict:
    copia = {}
    for clave, valor in origen.items():
        copia[clave] = _copiaProfunda(valor) if isinstance(valor, dict) else valor
    return copia


def _fusionar(destino: dict, entra: dict) -> None:
    for clave, valor in entra.items():
        if isinstance(valor, dict) and isinstance(destino.get(clave), dict):
            _fusionar(destino[clave], valor)
        else:
            destino[clave] = valor

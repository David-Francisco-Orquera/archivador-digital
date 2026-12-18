"""Ajustes: config.json (qué ligas, casas y momentos) y .env (claves; nunca van al repositorio)."""
from __future__ import annotations

import json
import os
from dataclasses import dataclass, field
from pathlib import Path

from . import CARPETA

# Minutos respecto a la hora de inicio en que se toma una "foto" de las cuotas.
# Medio tiempo en fútbol: empieza más o menos en el minuto 46-52 de reloj y dura 15 minutos,
# así que las fotos de 50 y 57 minutos caen casi siempre dentro del descanso.
# Casas de The Odds API que NO son de licencia de un solo país europeo (FR, IT, DE, SE, NL, UK) y que suelen
# aceptar jugadores de Latinoamérica. David confirma cuáles le sirven desde Ecuador y ajusta config.json.
CASAS_ECUADOR = ["onexbet", "pinnacle", "betonlineag", "mybookieag", "everygame", "gtbets", "betanysports",
                 "marathonbet", "coolbet", "betsson"]

MOMENTOS = {"previa_24h": -1440, "previa_1h": -60, "inicio": -3, "medio_tiempo_1": 50, "medio_tiempo_2": 57}


@dataclass
class Config:
    clave_odds_api: str = ""
    telegram_token: str = ""
    telegram_chat: str = ""
    telegram_comandos: bool = False     # True solo si el monitor tiene su PROPIO bot (si no, le quita los
                                        # mensajes al bot de inversiones)
    grabador_token: str = ""            # clave que usa el grabador de la PC para mandar cuotas (en .env)
    puerto_receptor: int = 8091
    ligas: list[str] = field(default_factory=lambda: ["soccer_epl", "soccer_spain_la_liga",
                                                      "soccer_uefa_champs_league"])
    regiones: list[str] = field(default_factory=lambda: ["eu"])
    mercados: list[str] = field(default_factory=lambda: ["h2h"])
    casas_permitidas: list[str] = field(default_factory=lambda: list(CASAS_ECUADOR))   # vacío = todas
    momentos: dict[str, int] = field(default_factory=lambda: dict(MOMENTOS))
    tolerancia_min: int = 4             # si la foto se atrasa más que esto, se salta (salvo previa_24h)
    creditos_reserva: int = 25          # no gasta los últimos créditos del mes
    monto: float = 100.0
    avisar_al_momento: bool = True      # Telegram apenas aparece una surebet
    hora_informe: str = "06:00"         # hora de Ecuador del informe del día anterior
    max_segundos_cuota: int = 120       # cuota más vieja que esto = surebet "dudosa"
    datos: Path = CARPETA / "datos"

    @property
    def costo_lectura(self) -> int:
        return len(self.mercados) * len(self.regiones)


def leer_env(ruta: Path) -> dict[str, str]:
    valores = {}
    if ruta.exists():
        for linea in ruta.read_text(encoding="utf-8").splitlines():
            linea = linea.strip()
            if linea and not linea.startswith("#") and "=" in linea:
                k, v = linea.split("=", 1)
                valores[k.strip()] = v.strip().strip('"').strip("'")
    return valores


def cargar(carpeta: Path = CARPETA) -> Config:
    c = Config()
    ruta = carpeta / "config.json"
    if ruta.exists():
        datos = json.loads(ruta.read_text(encoding="utf-8"))
        for k, v in datos.items():
            if k.startswith("_") or not hasattr(c, k):
                continue
            setattr(c, k, Path(v) if k == "datos" else v)
    env = {**leer_env(carpeta / ".env"), **{k: v for k, v in os.environ.items() if k.isupper()}}
    c.clave_odds_api = env.get("ODDS_API_KEY", c.clave_odds_api)
    c.telegram_token = env.get("TELEGRAM_TOKEN", c.telegram_token)
    c.telegram_chat = env.get("TELEGRAM_CHAT", c.telegram_chat)
    c.grabador_token = env.get("GRABADOR_TOKEN", c.grabador_token)
    c.telegram_comandos = env.get("TELEGRAM_COMANDOS", "").strip().lower() in ("si", "sí", "1", "true")
    c.datos.mkdir(parents=True, exist_ok=True)
    return c

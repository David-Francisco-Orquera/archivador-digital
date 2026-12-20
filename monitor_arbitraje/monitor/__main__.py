"""Uso (en el servidor, dentro de /opt/monitor_arbitraje/monitor_arbitraje):
  python -m monitor revisar          prueba la clave, muestra créditos y los próximos partidos
  python -m monitor ligas            lista las ligas disponibles (para config.json)
  python -m monitor correr           el ciclo 24/7 (lo usa systemd)
  python -m monitor leer-ahora       una lectura de cada liga ahora mismo (gasta créditos)
  python -m monitor informe [AAAA-MM-DD]   informe de ese día (por defecto ayer) y lo manda por Telegram
  python -m monitor grabador         dirección y clave para el grabador de la PC (casas de Ecuador) y su último envío
  python -m monitor registro         cuánto se habría ganado con todas las surebets encontradas (acumulado)
  python -m monitor probar-casas     ¿responden las casas de Ecuador desde este servidor? (solo mira, no salta bloqueos)
"""
from __future__ import annotations

import datetime as dt
import logging
import sys

from . import VERSION, config, informe, oddsapi
from .servicio import Monitor

UTC = dt.timezone.utc


CASAS_ECUADOR = [("Bet593", "https://bet593.ec/"), ("Ecuabet", "https://ecuabet.com/deportes"),
                 ("Sportbet", "https://sportbet.ec/es/sport/sports/?sport=1"),
                 ("Altenar (cuotas de Bet593 y Ecuabet)", "https://sb2frontend-altenar2.biahosted.com/api/widget/GetUpcoming")]


def probar_casas() -> int:
    """Una visita simple a cada casa para ver si este servidor recibe la página o un bloqueo."""
    import re
    import urllib.error
    import urllib.request
    bloqueo = re.compile(r"attention required|just a moment|cloudflare|captcha|access denied", re.I)
    for nombre, url in CASAS_ECUADOR:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 MonitorArbitraje/1.0 (solo lectura)"})
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                cuerpo, codigo = r.read(200000).decode("utf-8", "replace"), r.status
        except urllib.error.HTTPError as e:
            cuerpo, codigo = e.read(200000).decode("utf-8", "replace"), e.code
        except Exception as e:  # noqa: BLE001
            print(f"{nombre:40} NO RESPONDE ({str(e)[:80]})")
            continue
        estado = "BLOQUEA este servidor" if (codigo in (401, 403, 429) or bloqueo.search(cuerpo[:5000])) else "responde"
        print(f"{nombre:40} {codigo}  {estado}")
    print("Si alguna bloquea, se respeta: esa casa se sigue leyendo solo con el programa de la PC.")
    return 0


def datos_grabador(cfg) -> int:
    from .base import Base
    ruta = cfg.datos / "direccion_grabador.txt"
    direccion = ruta.read_text(encoding="utf-8").strip() if ruta.exists() else "(vuelve a correr el instalador)"
    print("En la PC de Ecuador: Buscador de arbitraje > botón «Grabador 24/7...» y escribe:")
    print(f"  Dirección del servidor: {direccion}")
    print(f"  Clave del grabador:     {cfg.grabador_token or '(falta: vuelve a correr el instalador)'}")
    print("(La clave es solo para esa PC: no la compartas.)")
    ultimo = Base(cfg.datos / "cuotas.sqlite").valor("ultimo_envio_pc")
    print(f"Último envío recibido del grabador: {informe.hora_ec(dt.datetime.fromisoformat(ultimo)) if ultimo else 'ninguno todavía'}")
    return 0


def main(argv: list[str]) -> int:
    orden = argv[0] if argv else "revisar"
    cfg = config.cargar()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(cfg.datos / "monitor.log", encoding="utf-8")])
    if orden in ("-h", "--help", "ayuda"):
        print(__doc__)
        return 0
    if orden == "probar-casas":
        return probar_casas()
    if orden == "grabador":
        return datos_grabador(cfg)
    if not cfg.clave_odds_api:
        print("Falta ODDS_API_KEY en el archivo .env")
        return 1
    m = Monitor(cfg)
    try:
        return ordenes(orden, argv, cfg, m)
    except oddsapi.ErrorApi as e:
        print(f"ERROR: {e}")
        return 1


def ordenes(orden, argv, cfg, m) -> int:
    if orden == "correr":
        m.correr()
    elif orden == "ligas":
        for s in oddsapi.ligas(cfg.clave_odds_api).datos:
            print(f"{s.get('key'):45} {s.get('title')}")
    elif orden == "revisar":
        print(f"Monitor de arbitraje {VERSION}")
        r = oddsapi.ligas(cfg.clave_odds_api)
        print(f"Clave OK. Créditos que quedan este mes: {r.restantes}")
        ahora = dt.datetime.now(UTC)
        m.calendario(ahora, forzar=True)
        prox = m.base.programados(ahora, ahora + dt.timedelta(days=3))
        print(f"Partidos en los próximos 3 días: {len(prox)}")
        for p in prox[:10]:
            print(f"  {informe.hora_ec(dt.datetime.fromisoformat(p['inicio']))}  {p['local']} vs {p['visita']}")
        peor = len(prox) * 10 * len(cfg.momentos) * cfg.costo_lectura     # 3 días x 10 = un mes
        print(f"Costo por lectura: {cfg.costo_lectura} crédito(s). Peor caso al mes: ~{peor} créditos "
              "(suele ser menos: los partidos de la misma liga y hora comparten lectura)")
        print("Telegram:", "configurado" if cfg.telegram_token and cfg.telegram_chat else "sin configurar")
    elif orden == "leer-ahora":
        ahora = dt.datetime.now(UTC)
        for liga in cfg.ligas:
            m.leer(liga, [], ahora)
        print(m.enviar_informe(ahora.astimezone(informe.ECUADOR).date()))
    elif orden == "registro":
        from . import registro
        m.rellenar_registro()
        print(registro.resumen(m.base))
    elif orden == "informe":
        dia = dt.date.fromisoformat(argv[1]) if len(argv) > 1 else \
            (dt.datetime.now(informe.ECUADOR) - dt.timedelta(days=1)).date()
        print(m.enviar_informe(dia))
    else:
        print(__doc__)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

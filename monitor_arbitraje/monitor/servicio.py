"""El ciclo que corre 24/7 en el servidor (systemd lo arranca y lo reinicia si se cae)."""
from __future__ import annotations

import datetime as dt
import logging
import time

from app.nucleo import ECUADOR

from . import agenda, informe, oddsapi, telegram
from .analisis import analizar
from .base import Base, fecha, iso
from .config import Config

UTC = dt.timezone.utc
CADA_CALENDARIO = dt.timedelta(hours=3)   # la lista de partidos es gratis; se refresca cada 3 h
log = logging.getLogger("monitor")


class Monitor:
    def __init__(self, cfg: Config, base: Base | None = None, api=oddsapi):
        self.cfg = cfg
        self.base = base or Base(cfg.datos / "cuotas.sqlite")
        self.api = api

    # ------------------------------------------------------------ créditos
    def creditos(self) -> int | None:
        v = self.base.valor("restantes")
        return int(v) if v else None

    def alcanza(self) -> bool:
        r = self.creditos()
        return r is None or r - self.cfg.costo_lectura >= self.cfg.creditos_reserva

    # ------------------------------------------------------------ pasos
    def calendario(self, ahora: dt.datetime, forzar: bool = False) -> None:
        ultima = fecha(self.base.valor("calendario"))
        if not forzar and ultima and ahora - ultima < CADA_CALENDARIO:
            return
        for liga in self.cfg.ligas:
            try:
                r = self.api.partidos_programados(self.cfg.clave_odds_api, liga)
                n = self.base.guardar_programados(liga, r.datos, ahora)
                log.info("Calendario %s: %s partidos", liga, n)
            except oddsapi.ErrorApi as e:
                log.warning("Calendario %s: %s", liga, e)
        self.base.poner("calendario", iso(ahora))

    def leer(self, liga: str, citas: list[tuple[str, str]], ahora: dt.datetime) -> None:
        motivo = ", ".join(sorted({f for _, f in citas})) or "lectura manual"
        if not self.alcanza():
            self.base.guardar_lectura(ahora, liga, motivo, 0, self.creditos(), [],
                                      "sin créditos (se guardó la reserva)")
            self.base.marcar(citas)
            self.avisar_sin_creditos()
            return
        try:
            r = self.api.cuotas(self.cfg.clave_odds_api, liga, self.cfg.regiones, self.cfg.mercados)
        except oddsapi.ErrorApi as e:
            self.base.guardar_lectura(ahora, liga, motivo, 0, self.creditos(), [], str(e)[:300])
            log.warning("Lectura %s: %s", liga, e)
            self.base.marcar(citas)
            return
        if r.restantes is not None:
            self.base.poner("restantes", r.restantes)
        partidos = oddsapi.convertir(r.datos, liga, self.cfg.casas_permitidas)
        lid = self.base.guardar_lectura(ahora, liga, motivo, self.cfg.costo_lectura, r.restantes, partidos)
        self.base.marcar(citas)
        log.info("Lectura %s (%s): %s partidos, quedan %s créditos", lid, motivo, len(partidos), r.restantes)
        if self.cfg.avisar_al_momento:
            for res in analizar(partidos, ahora, self.cfg.monto, self.cfg.max_segundos_cuota):
                for a in res.surebets:
                    casas = ", ".join(f"{x.casa} {x.cuota:.2f} (${x.monto:g})" for x in a.apuestas)
                    telegram.enviar(self.cfg.telegram_token, self.cfg.telegram_chat,
                                    f"SUREBET {res.fase} {informe.hora_ec(ahora)}\n{res.partido.local} vs "
                                    f"{res.partido.visita} · {a.mercado} · +{a.porcentaje:.2f} %\n{casas}"
                                    + (f"\nRevisar: {a.revisar}" if a.revisar else ""))

    def avisar_sin_creditos(self) -> None:
        mes = dt.datetime.now(UTC).strftime("%Y-%m")
        if self.base.valor("aviso_creditos") != mes:
            self.base.poner("aviso_creditos", mes)
            telegram.enviar(self.cfg.telegram_token, self.cfg.telegram_chat,
                            "Monitor de arbitraje: se acabaron los créditos de The Odds API de este mes. "
                            "Sigue vivo, pero no lee cuotas hasta que se renueven.")

    def informe_diario(self, ahora: dt.datetime) -> None:
        local = ahora.astimezone(ECUADOR)
        if local.strftime("%H:%M") < self.cfg.hora_informe:
            return
        dia = (local - dt.timedelta(days=1)).date()
        if self.base.valor("informe") == dia.isoformat():
            return
        self.enviar_informe(dia)
        self.base.poner("informe", dia.isoformat())

    def enviar_informe(self, dia: dt.date) -> str:
        desde, hasta = informe.dia_ecuador(dia)
        res, lecturas = informe.resultados(self.base, desde, hasta, self.cfg.monto, self.cfg.max_segundos_cuota)
        carpeta = self.cfg.datos / "informes"
        carpeta.mkdir(parents=True, exist_ok=True)
        ruta = informe.guardar(res, lecturas, carpeta / f"arbitraje_{dia.isoformat()}.xlsx")
        texto = informe.resumen(res, lecturas, f"Monitor de arbitraje · {dia.strftime('%d/%m/%Y')}") \
            + (f"\nCréditos que quedan: {self.creditos()}" if self.creditos() is not None else "")
        (carpeta / f"arbitraje_{dia.isoformat()}.txt").write_text(texto, encoding="utf-8")
        telegram.enviar(self.cfg.telegram_token, self.cfg.telegram_chat, texto)
        telegram.enviar_archivo(self.cfg.telegram_token, self.cfg.telegram_chat, ruta)
        return texto

    def paso(self, ahora: dt.datetime | None = None) -> None:
        ahora = ahora or dt.datetime.now(UTC)
        self.calendario(ahora)
        for liga, citas in agenda.pendientes(self.base, self.cfg.momentos, ahora, self.cfg.tolerancia_min).items():
            self.leer(liga, citas, ahora)
        perdidas = agenda.vencidas(self.base, self.cfg.momentos, ahora, self.cfg.tolerancia_min)
        if perdidas:
            self.base.marcar(perdidas)
        self.informe_diario(ahora)

    def correr(self) -> None:
        log.info("Monitor de arbitraje arrancó. Ligas: %s", ", ".join(self.cfg.ligas))
        while True:
            try:
                self.paso()
            except Exception:  # noqa: BLE001  un error no apaga el monitor; se anota y sigue
                log.exception("Error en el ciclo")
            time.sleep(60 - dt.datetime.now().second % 60 + 1)

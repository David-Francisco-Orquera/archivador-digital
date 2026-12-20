"""El ciclo que corre 24/7 en el servidor (systemd lo arranca y lo reinicia si se cae)."""
from __future__ import annotations

import datetime as dt
import logging
import time

from app.nucleo import ECUADOR

from . import agenda, informe, oddsapi, registro, telegram
from .base import Base, fecha, iso
from .config import Config
from .receptor import Receptor

UTC = dt.timezone.utc
CADA_CALENDARIO = dt.timedelta(hours=3)   # la lista de partidos es gratis; se refresca cada 3 h
log = logging.getLogger("monitor")


class Monitor:
    def __init__(self, cfg: Config, base: Base | None = None, api=oddsapi):
        self.cfg = cfg
        self.base = base or Base(cfg.datos / "cuotas.sqlite")
        self.api = api
        self.avisadas: dict[tuple, dt.datetime] = {}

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
        self.avisar_surebets(lid)

    def avisar_surebets(self, lectura_id: int) -> None:
        """Anota en el registro y avisa por Telegram las surebets de una lectura (mezclada con casas de Ecuador
        si hay cerca)."""
        lec = self.base.con.execute("SELECT * FROM lecturas WHERE id = ?", (lectura_id,)).fetchone()
        if lec is None:
            return
        momento = fecha(lec["momento"])
        pcs = [x for x in self.base.lecturas(momento - informe.VENTANA_PC, momento + informe.VENTANA_PC)
               if informe.es_pc(x) and x["id"] != lectura_id]
        if informe.es_pc(lec):
            otras = [x for x in self.base.lecturas(momento - informe.VENTANA_PC, momento + dt.timedelta(seconds=1))
                     if not informe.es_pc(x) and not x["error"]]
            resultados = informe.analizar_lectura(self.base, lec, [], self.cfg.monto, self.cfg.max_segundos_cuota)
            for o in otras:
                resultados += informe.analizar_lectura(self.base, o, [lec], self.cfg.monto,
                                                       self.cfg.max_segundos_cuota)
        else:
            resultados = informe.analizar_lectura(self.base, lec, pcs, self.cfg.monto, self.cfg.max_segundos_cuota)
        registro.anotar(self.base, resultados, self.casas_ecuador(), self.cfg.monto)
        if not self.cfg.avisar_al_momento:
            return
        ahora = dt.datetime.now(UTC)
        for res in resultados:
            for a in res.surebets:
                k = (res.partido.local, res.partido.visita, a.mercado, tuple(sorted(x.casa for x in a.apuestas)))
                if k in self.avisadas and ahora - self.avisadas[k] < dt.timedelta(minutes=30):
                    continue
                self.avisadas[k] = ahora
                casas = ", ".join(f"{x.casa} {x.cuota:.2f} (${x.monto:g})" for x in a.apuestas)
                telegram.enviar(self.cfg.telegram_token, self.cfg.telegram_chat,
                                f"SUREBET {res.fase} {informe.hora_ec(momento)}\n{res.partido.local} vs "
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

    def casas_ecuador(self) -> set[str]:
        """Casas que manda el grabador de la PC (Bet593, Ecuabet, Sportbet...)."""
        return {r[0] for r in self.base.con.execute(
            "SELECT DISTINCT c.casa FROM cuotas c JOIN lecturas l ON l.id = c.lectura_id WHERE l.liga LIKE 'pc:%'")}

    def rellenar_registro(self) -> int:
        """Pasa por todas las lecturas guardadas y anota las surebets que falten (para lo de días anteriores)."""
        r = self.base.con.execute("SELECT MIN(momento) m FROM lecturas").fetchone()
        if not r or not r["m"]:
            return 0
        dia, hoy, nuevas = fecha(r["m"]).astimezone(ECUADOR).date(), dt.datetime.now(ECUADOR).date(), 0
        while dia <= hoy:
            res, _ = informe.resultados(self.base, *informe.dia_ecuador(dia), self.cfg.monto,
                                        self.cfg.max_segundos_cuota)
            nuevas += registro.anotar(self.base, res, self.casas_ecuador(), self.cfg.monto)
            dia += dt.timedelta(days=1)
        return nuevas

    def enviar_informe(self, dia: dt.date) -> str:
        desde, hasta = informe.dia_ecuador(dia)
        res, lecturas = informe.resultados(self.base, desde, hasta, self.cfg.monto, self.cfg.max_segundos_cuota)
        registro.anotar(self.base, res, self.casas_ecuador(), self.cfg.monto)
        huecos = None
        if self.base.valor("ultimo_envio_pc"):          # hay grabador: se marcan sus ratos sin datos
            fin = min(hasta, dt.datetime.now(UTC))
            huecos = informe.huecos_pc(lecturas, desde, fin)
            if not any(informe.es_pc(x) for x in lecturas) and fin > desde:
                huecos = [("Grabador", desde, fin)]
        carpeta = self.cfg.datos / "informes"
        carpeta.mkdir(parents=True, exist_ok=True)
        ruta = informe.guardar(res, lecturas, carpeta / f"arbitraje_{dia.isoformat()}.xlsx", huecos,
                               registro.hoja(self.base))
        texto = informe.resumen(res, lecturas, f"Monitor de arbitraje · {dia.strftime('%d/%m/%Y')}", huecos) \
            + "\n\n" + registro.resumen(self.base) \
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

    def _al_recibir(self, lectura_id: int) -> None:
        b = Base(self.cfg.datos / "cuotas.sqlite")      # otro hilo: su propia conexión
        try:
            m = Monitor(self.cfg, b, self.api)
            m.avisadas = self.avisadas
            m.avisar_surebets(lectura_id)
        finally:
            b.cerrar()

    # ------------------------------------------------------------ comandos de Telegram (bot propio)
    def responder(self, texto: str) -> str:
        orden = texto.split()[0].split("@")[0].lower() if texto.split() else ""
        ahora = dt.datetime.now(UTC)
        if orden == "/estado":
            hoy = informe.dia_ecuador(ahora.astimezone(ECUADOR).date())
            lecturas = self.base.lecturas(*hoy)
            ult = self.base.valor("ultimo_envio_pc")
            prox = self.base.programados(ahora, ahora + dt.timedelta(days=1))
            return (f"Monitor de arbitraje: VIVO ({informe.hora_ec(ahora)})\n"
                    f"Créditos que quedan: {self.creditos() if self.creditos() is not None else 'sin dato aún'}\n"
                    f"Lecturas hoy: {sum(1 for x in lecturas if not informe.es_pc(x))} internacionales, "
                    f"{sum(1 for x in lecturas if informe.es_pc(x))} del grabador\n"
                    f"Partidos en las próximas 24 h: {len(prox)}\n"
                    f"Último envío del grabador: {informe.hora_ec(fecha(ult)) if ult else 'ninguno (sin casas de Ecuador)'}")
        if orden == "/informe":
            return self.enviar_informe(ahora.astimezone(ECUADOR).date())
        if orden == "/ayer":
            return self.enviar_informe((ahora.astimezone(ECUADOR) - dt.timedelta(days=1)).date())
        if orden == "/registro":
            self.rellenar_registro()
            return registro.resumen(self.base)
        if orden == "/grabador":
            ult = self.base.valor("ultimo_envio_pc")
            if not ult:
                return ("El grabador de la PC todavía no ha mandado nada, así que no hay casas de Ecuador: "
                        "solo internacionales. Para tenerlas, abra el Buscador de arbitraje en una PC con "
                        "internet de Ecuador y use «Grabador 24/7...» con la dirección y clave de "
                        "`monitor-arbitraje grabador`.")
            hace = int((ahora - fecha(ult)).total_seconds() // 60)
            return (f"Último envío del grabador: {informe.hora_ec(fecha(ult))} (hace {hace} min). "
                    + ("Está mandando bien." if hace <= 25 else "Parece apagado o sin internet."))
        return ("Comandos: /estado (si está vivo y créditos), /informe (el de hoy), /ayer (el de ayer), "
                "/grabador (si la PC de Ecuador está mandando), /registro (cuánto se habría ganado en total)")

    def escuchar_telegram(self) -> None:
        b = Base(self.cfg.datos / "cuotas.sqlite")      # hilo propio: su propia conexión
        m = Monitor(self.cfg, b, self.api)
        desde = int(b.valor("telegram_offset") or 0)
        while True:
            textos, desde = telegram.leer_comandos(self.cfg.telegram_token, self.cfg.telegram_chat, desde)
            b.poner("telegram_offset", desde)
            for t in textos:
                try:
                    r = m.responder(t)
                    if t.split()[0].lower() not in ("/informe", "/ayer"):   # esos ya se mandan solos
                        telegram.enviar(self.cfg.telegram_token, self.cfg.telegram_chat, r)
                except Exception:  # noqa: BLE001
                    log.exception("Comando de Telegram")
            if not textos:
                time.sleep(1)

    def correr(self) -> None:
        log.info("Monitor de arbitraje arrancó. Ligas: %s", ", ".join(self.cfg.ligas))
        try:
            log.info("Registro: %s surebets anteriores anotadas", self.rellenar_registro())
        except Exception:  # noqa: BLE001
            log.exception("Rellenar el registro")
        if self.cfg.grabador_token:
            try:
                Receptor(self.cfg.datos / "cuotas.sqlite", self.cfg.grabador_token, self.cfg.puerto_receptor,
                         al_recibir=self._al_recibir).arrancar()
            except OSError:
                log.exception("No pude abrir el receptor del grabador")
        if self.cfg.telegram_comandos and self.cfg.telegram_token and self.cfg.telegram_chat:
            import threading
            threading.Thread(target=self.escuchar_telegram, daemon=True, name="telegram").start()
            log.info("Comandos de Telegram activados")
        while True:
            try:
                self.paso()
            except Exception:  # noqa: BLE001  un error no apaga el monitor; se anota y sigue
                log.exception("Error en el ciclo")
            time.sleep(60 - dt.datetime.now().second % 60 + 1)

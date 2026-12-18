"""Base de datos SQLite: cada lectura de cuotas queda guardada con fecha y hora (UTC)."""
from __future__ import annotations

import datetime as dt
import sqlite3
from pathlib import Path

from app.nucleo import Evento

from .oddsapi import Partido

UTC = dt.timezone.utc

ESQUEMA = """
CREATE TABLE IF NOT EXISTS programados (id TEXT PRIMARY KEY, liga TEXT, local TEXT, visita TEXT, inicio TEXT,
                                        visto TEXT);
CREATE TABLE IF NOT EXISTS hechos (evento_id TEXT, fase TEXT, PRIMARY KEY (evento_id, fase));
CREATE TABLE IF NOT EXISTS lecturas (id INTEGER PRIMARY KEY AUTOINCREMENT, momento TEXT, liga TEXT, motivo TEXT,
                                     costo INTEGER, restantes INTEGER, partidos INTEGER, error TEXT);
CREATE TABLE IF NOT EXISTS cuotas (lectura_id INTEGER, evento_id TEXT, liga TEXT, local TEXT, visita TEXT,
                                   inicio TEXT, casa TEXT, mercado TEXT, resultado TEXT, cuota REAL,
                                   actualizada TEXT, deporte TEXT);
CREATE INDEX IF NOT EXISTS cuotas_lectura ON cuotas (lectura_id);
CREATE TABLE IF NOT EXISTS estado (k TEXT PRIMARY KEY, v TEXT);
"""


def iso(d: dt.datetime | None) -> str:
    return d.astimezone(UTC).isoformat(timespec="seconds") if d else ""


def fecha(t: str | None) -> dt.datetime | None:
    if not t:
        return None
    d = dt.datetime.fromisoformat(t.replace("Z", "+00:00"))
    return d if d.tzinfo else d.replace(tzinfo=UTC)


class Base:
    def __init__(self, ruta: Path | str):
        self.con = sqlite3.connect(str(ruta))
        self.con.row_factory = sqlite3.Row
        self.con.executescript(ESQUEMA)
        columnas = {r["name"] for r in self.con.execute("PRAGMA table_info(cuotas)")}
        if "deporte" not in columnas:                    # bases de la versión 1.0
            with self.con:
                self.con.execute("ALTER TABLE cuotas ADD COLUMN deporte TEXT")

    def cerrar(self) -> None:
        self.con.close()

    # ------------------------------------------------------------ estado
    def poner(self, k: str, v) -> None:
        with self.con:
            self.con.execute("INSERT OR REPLACE INTO estado VALUES (?, ?)", (k, str(v)))

    def valor(self, k: str, defecto: str = "") -> str:
        r = self.con.execute("SELECT v FROM estado WHERE k = ?", (k,)).fetchone()
        return r["v"] if r else defecto

    # ------------------------------------------------------------ calendario
    def guardar_programados(self, liga: str, lista: list[dict], ahora: dt.datetime) -> int:
        n = 0
        with self.con:
            for p in lista or []:
                if not isinstance(p, dict) or not p.get("id"):
                    continue
                self.con.execute("INSERT OR REPLACE INTO programados VALUES (?, ?, ?, ?, ?, ?)",
                                 (p["id"], liga, p.get("home_team", ""), p.get("away_team", ""),
                                  iso(fecha(p.get("commence_time"))), iso(ahora)))
                n += 1
        return n

    def programados(self, desde: dt.datetime, hasta: dt.datetime) -> list[sqlite3.Row]:
        return self.con.execute("SELECT * FROM programados WHERE inicio >= ? AND inicio <= ? ORDER BY inicio",
                                (iso(desde), iso(hasta))).fetchall()

    def hecho(self, evento_id: str, fase: str) -> bool:
        return self.con.execute("SELECT 1 FROM hechos WHERE evento_id = ? AND fase = ?",
                                (evento_id, fase)).fetchone() is not None

    def marcar(self, pares: list[tuple[str, str]]) -> None:
        with self.con:
            self.con.executemany("INSERT OR IGNORE INTO hechos VALUES (?, ?)", pares)

    # ------------------------------------------------------------ lecturas
    def guardar_lectura(self, momento: dt.datetime, liga: str, motivo: str, costo: int, restantes: int | None,
                        partidos: list[Partido], error: str = "") -> int:
        with self.con:
            cur = self.con.execute("INSERT INTO lecturas (momento, liga, motivo, costo, restantes, partidos, error) "
                                   "VALUES (?, ?, ?, ?, ?, ?, ?)",
                                   (iso(momento), liga, motivo, costo, restantes, len(partidos), error))
            lid = cur.lastrowid
            filas = []
            for p in partidos:
                for ev in p.eventos:
                    for mercado, rs in ev.cuotas.items():
                        for r, c in rs.items():
                            filas.append((lid, p.id, p.liga or liga, p.local, p.visita, iso(p.inicio), ev.casa, mercado,
                                          r, c, iso(p.actualizada.get(ev.casa)), ev.deporte))
            self.con.executemany("INSERT INTO cuotas (lectura_id, evento_id, liga, local, visita, inicio, casa, mercado, "
                                 "resultado, cuota, actualizada, deporte) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                                 filas)
        return lid

    def lecturas(self, desde: dt.datetime, hasta: dt.datetime) -> list[sqlite3.Row]:
        return self.con.execute("SELECT * FROM lecturas WHERE momento >= ? AND momento < ? ORDER BY momento",
                                (iso(desde), iso(hasta))).fetchall()

    def partidos_de_lectura(self, lectura_id: int) -> list[Partido]:
        """Rearma los partidos de una lectura (un Evento por casa) desde la base."""
        partidos: dict[str, Partido] = {}
        eventos: dict[tuple[str, str], Evento] = {}
        for f in self.con.execute("SELECT * FROM cuotas WHERE lectura_id = ?", (lectura_id,)):
            p = partidos.get(f["evento_id"])
            if p is None:
                p = partidos[f["evento_id"]] = Partido(f["evento_id"], f["liga"], f["local"], f["visita"],
                                                       fecha(f["inicio"]))
            k = (f["evento_id"], f["casa"])
            ev = eventos.get(k)
            if ev is None:
                ev = eventos[k] = Evento(f["casa"], f["deporte"] or f["liga"], f["local"], f["visita"], p.inicio,
                                         f["liga"])
                p.eventos.append(ev)
                if f["actualizada"]:
                    p.actualizada[f["casa"]] = fecha(f["actualizada"])
            ev.poner(f["mercado"], f["resultado"], f["cuota"])
        return list(partidos.values())

"""Lo propio del Archivador por cuadro, SIN ventana (así se prueba con pytest).

David 24/12/2026: en su dirección (Participación Ciudadana y Gobernabilidad) archivar lo que ENVIÓ cada persona,
una por una (primero la compañera de Gobernabilidad, luego la jefa), hasta la fecha, pero SOLO lo que corresponde
a las series y subseries de su unidad en el Cuadro General de Clasificación Documental; lo general del municipio
queda fuera. Y revisar si las carpetas que ellas ya tienen están ordenadas como el cuadro (revisar.py).

Pasos de cada persona (todo se guarda en Documentos\\Archivador por cuadro\\personas\\<persona>):
  1. leer_enviados: la lista de la bandeja Enviados de Quipux (bandeja.py), mes por mes.
  2. clasificar: cada documento a una subserie del cuadro o «No corresponde» (clasificar.py); se corrige a mano.
  3. descargar: el documento y sus anexos, solo de los que corresponden (y su texto ayuda a clasificar mejor).
  4. armar: carpetas Subsección\\Serie\\Subserie\\Año\\<fecha - número - asunto> + Excel índice.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import shutil
from collections import Counter
from pathlib import Path

from piezas import excel, rutas

from . import NOMBRE, registro
from .clasificar import NO_CORRESPONDE, Clasificador
from .cuadro import Cuadro

rutas.NOMBRE = NOMBRE

ESTADO = "estado.json"
DATOS_ARCHIVO = "_datos_archivo.json"      # va dentro del archivo armado: sirve para juntarlo con el de otra persona
YA_NO = "_YA NO CORRESPONDE"


# ------------------------------------------------------------------ carpetas
def carpeta_personas() -> Path:
    d = rutas.carpeta_trabajo() / "personas"
    d.mkdir(parents=True, exist_ok=True)
    return d


def clave_perfil(persona: str) -> str:
    """Nombre corto y sin tildes para la carpeta del navegador de cada persona."""
    return hashlib.sha1(" ".join(persona.upper().split()).encode("utf-8")).hexdigest()[:10]


def ruta_aprendido() -> Path:
    return rutas.carpeta_datos() / "aprendido.json"


def ruta_cuadro_propio() -> Path:
    return rutas.carpeta_datos() / "cuadro.json"


def cargar_cuadro() -> Cuadro:
    """El cuadro que cargó la persona (si cargó otro Excel) o el de Ibarra que trae el programa."""
    p = ruta_cuadro_propio()
    return Cuadro.cargar(p if p.exists() else None)


def usar_otro_cuadro(excel_cuadro: str | Path) -> Cuadro:
    from .cuadro import guardar_json, leer_excel
    filas = leer_excel(excel_cuadro)
    guardar_json(filas, ruta_cuadro_propio())
    return Cuadro(filas)


def personas() -> list[str]:
    return sorted(p.name for p in carpeta_personas().iterdir() if (p / ESTADO).exists())


# ------------------------------------------------------------------ cada persona
class Proyecto:
    def __init__(self, persona: str, unidad: str = "", destino: str = "", url: str = "", desde: str = ""):
        self.persona = " ".join(persona.split())
        self.dir = carpeta_personas() / rutas.nombre_archivo_seguro(self.persona, 60)
        self.datos = {"persona": self.persona, "unidad": unidad, "destino": destino, "url": url,
                      "desde": desde or "2019-01-01", "docs": [], "incompletos": [], "leido": ""}
        if (self.dir / ESTADO).exists():
            viejo = json.loads((self.dir / ESTADO).read_text(encoding="utf-8"))
            self.datos.update({k: v for k, v in viejo.items() if v not in ("", None) or k not in self.datos})
            for k, v in (("unidad", unidad), ("destino", destino), ("url", url), ("desde", desde)):
                if v:
                    self.datos[k] = v

    # atajos
    @property
    def docs(self) -> list[dict]:
        return self.datos["docs"]

    @property
    def unidad(self) -> str:
        return self.datos.get("unidad", "")

    def ambito(self, cuadro: Cuadro | None = None) -> str:
        """Dónde se pueden ubicar sus documentos: su unidad, o toda su dirección si también hizo trabajos de las
        otras unidades (David 24/12/2026: la jefa de Gobernabilidad hizo trámites de Participación Ciudadana)."""
        if not self.datos.get("otras_unidades"):
            return self.unidad
        return (cuadro or cargar_cuadro()).direccion_de(self.unidad)

    @property
    def destino(self) -> Path:
        d = self.datos.get("destino") or str(rutas.carpeta_trabajo() / "ARCHIVO" / self.dir.name)
        return Path(d)

    def guardar(self) -> None:
        self.dir.mkdir(parents=True, exist_ok=True)
        tmp = self.dir / (ESTADO + ".tmp")
        tmp.write_text(json.dumps(self.datos, ensure_ascii=False, indent=0), encoding="utf-8")
        tmp.replace(self.dir / ESTADO)

    def clasificador(self, cuadro: Cuadro | None = None) -> Clasificador:
        cuadro = cuadro or cargar_cuadro()
        return Clasificador(cuadro, self.ambito(cuadro), ruta_aprendido(), principal=self.unidad)

    # ---------------------------------------------------------------- 1. enviados de Quipux
    def agregar(self, nuevos: list[dict]) -> int:
        """Junta lo leído de Quipux con lo que ya había (no repite, no borra correcciones)."""
        por_id = {d["id"]: d for d in self.docs}
        n = 0
        for d in nuevos:
            if d["id"] in por_id:
                viejo = por_id[d["id"]]
                for k, v in d.items():
                    if v and not viejo.get(k):
                        viejo[k] = v
            else:
                self.docs.append(dict(d))
                por_id[d["id"]] = self.docs[-1]
                n += 1
        self.docs.sort(key=lambda d: (d.get("fecha", ""), d.get("hora", ""), d.get("numero", "")), reverse=True)
        return n

    def leer_enviados(self, q, t=None, hasta: dt.date | None = None) -> dict:
        """Lee la bandeja Enviados mes por mes desde «desde» (o desde lo último leído) hasta hoy."""
        info = q.datos_bandeja()
        if not info["es_enviados"]:
            from piezas.quipux import QuipuxError
            if not info["nombre"]:
                try:
                    ruta = q.guardar_diagnostico(rutas.carpeta_trabajo() / "diagnostico")
                except OSError:
                    ruta = ""
                raise QuipuxError("No se encontró la bandeja «Enviados» en Quipux. Ábrala en el menú de la izquierda, "
                                  "espere a que salga la lista y vuelva a presionar «Leer enviados»."
                                  + (f" Si ya estaba abierta, mande este archivo a David: {ruta}" if ruta else ""))
            raise QuipuxError(f"En Quipux está abierta la bandeja «{info['nombre']}». Abra la "
                              "bandeja «Enviados» (menú de la izquierda) y vuelva a presionar «Leer enviados».")
        otra = self._es_de_otra(info.get("pantalla") or [])
        if otra:
            from piezas.quipux import QuipuxError
            raise QuipuxError(f"En el navegador parece estar abierto el Quipux de {otra}, no el de {self.persona}. "
                              "Cierre la sesión en Quipux, entre con el usuario correcto y abra «Enviados».")
        hasta = hasta or dt.date.today()
        inicio = desde = dt.date.fromisoformat(self.datos.get("desde") or "2019-01-01")
        if self.datos.get("leido") and self.datos.get("leido_desde", "9999") <= desde.isoformat():
            ultimo = dt.date.fromisoformat(self.datos["leido"])      # ya se leyó antes: desde un mes antes
            desde = max(desde, ultimo - dt.timedelta(days=31))
        else:
            self.datos["leido"] = ""
        bloques = bloques_mensuales(desde, hasta)
        nuevos = 0
        incompletos = [x for x in self.datos.get("incompletos") or [] if x["dia"] < desde.isoformat()]
        for i, (a, b) in enumerate(bloques):
            if t is not None:
                t.avisar(i, len(bloques), f"Leyendo enviados de {MESES[a.month - 1]} de {a.year}… "
                                          f"({len(self.docs)} documentos)")
            nuevos += self.agregar(q.recorrer(info["params"], a, b, incompletos=incompletos))
            self.datos.update(leido=b.isoformat(), leido_desde=inicio.isoformat(), incompletos=incompletos)
            self.guardar()
        # los que se ven en la pantalla tienen que estar en lo leído; si falta alguno se agrega y se avisa
        ids = {d["id"] for d in self.docs}
        faltan = [d for d in info.get("pantalla") or [] if d["id"] not in ids
                  and inicio.isoformat() <= d.get("fecha", "") <= hasta.isoformat()]
        if faltan:
            nuevos += self.agregar(faltan)
            incompletos.append({"dia": hasta.isoformat(), "tipo": "documentos que solo salieron en la pantalla",
                                "total": len(faltan), "tomados": len(faltan)})
        self.datos["incompletos"] = incompletos
        self.guardar()
        return {"nuevos": nuevos, "total": len(self.docs), "incompletos": incompletos, "bandeja": info["nombre"]}

    def leer_smartgob(self, sg, t=None) -> dict:
        """Lee la lista de SmartGob (Comunicaciones > Enviados o Mis trámites) desde «desde» (o desde un mes antes de lo último leído)."""
        desde = self.datos.get("desde") or "2019-01-01"
        clave = "leido_sg" if sg.sistema == "SmartGob" else "leido_sgt"
        if self.datos.get(clave) and self.datos.get(clave + "_desde", "9999") <= desde:
            ultimo = dt.date.fromisoformat(self.datos[clave]) - dt.timedelta(days=31)
            inicio = max(desde, ultimo.isoformat())
        else:
            inicio = desde
        docs = sg.enviados(inicio, (lambda i, n, x: t.avisar(i, n, x)) if t is not None else (lambda i, n, x: None))
        otra = self._es_de_otra(docs)
        if otra:
            from piezas.quipux import QuipuxError
            raise QuipuxError(f"En el navegador parece estar abierto el SmartGob de {otra}, no el de {self.persona}. "
                              "Cierre la sesión en SmartGob y entre con el usuario correcto.")
        nuevos = self.agregar(docs)
        self.datos.update({clave: dt.date.today().isoformat(), clave + "_desde": desde})
        self.guardar()
        return {"nuevos": nuevos, "total": sum(1 for d in self.docs if d.get("sistema") == sg.sistema),
                "incompletos": [], "bandeja": sg.bandeja}

    def _es_de_otra(self, pantalla: list[dict]) -> str:
        """Si lo que se ve en Quipux ya se había leído como enviado de OTRA persona, su nombre."""
        ids = {d["id"] for d in pantalla}
        if len(ids) < 3 or ids & {d["id"] for d in self.docs}:
            return ""
        for n in personas():
            if n != self.dir.name:
                suyos = {d["id"] for d in Proyecto(n).docs}
                if len(ids & suyos) * 2 > len(ids):
                    return n
        return ""

    # ---------------------------------------------------------------- 2. clasificar
    def clasificar(self, clf: Clasificador | None = None, todos: bool = False) -> Counter:
        """A cada documento su subserie (o «No corresponde»). Lo corregido a mano no se toca."""
        clf = clf or self.clasificador()
        for d in self.docs:
            if (d.get("corregido") or d.get("clase_fija")) and not todos:
                continue
            r = clf.clasificar(d.get("asunto", ""), self.texto(d))
            d.update(clase=r.clave, confianza=r.confianza, motivo=r.motivo, puntos=r.puntos, segunda=r.segunda)
            if todos:
                d.pop("corregido", None)
        self.guardar()
        return Counter(d.get("clase", "") for d in self.docs)

    def corregir(self, ident: str, clave: str, clf: Clasificador | None = None) -> None:
        clf = clf or self.clasificador()
        for d in self.docs:
            if d["id"] == ident:
                d.update(clase=clave, confianza="alta", motivo="corregido a mano", corregido=True)
                d.pop("clase_fija", None)
                clf.aprender(d.get("asunto", ""), clave)
                break
        self.guardar()

    # ---------------------------------------------------------------- 3. descargar
    def carpeta_bajados(self, d: dict) -> Path:
        return self.dir / "bajados" / str(d["id"])

    def texto(self, d: dict) -> str:
        p = self.carpeta_bajados(d) / "_texto.txt"
        return p.read_text(encoding="utf-8", errors="ignore") if p.exists() else ""

    def por_bajar(self, sistema: str, incluir_dudosos: bool = True) -> list[dict]:
        self.comprobar_carpeta()
        return [d for d in self.docs if d.get("sistema", "Quipux") == sistema and not d.get("ya_esta")
                and (not d.get("bajado") or d.get("anexos_faltan"))
                and (d.get("clase") not in (NO_CORRESPONDE, "", None) or
                     (incluir_dudosos and d.get("clase") == NO_CORRESPONDE and
                      # de un trámite solo se ve el nombre del servicio: hay que leer sus documentos para saber
                      (d.get("confianza") == "baja" or sistema == "SmartGob trámites") and not d.get("corregido")))]

    def descargar(self, q, t=None, incluir_dudosos: bool = True) -> dict:
        """Baja (documento + anexos) los que corresponden y, si se pide, los «No corresponde» dudosos para leer su
        texto. Lo ya bajado no se vuelve a pedir."""
        clf = self.clasificador()
        sistema = getattr(q, "sistema", "Quipux")
        pend = self.por_bajar(sistema, incluir_dudosos)
        hechos, errores = 0, []
        for i, d in enumerate(pend):
            if t is not None:
                t.avisar(i, len(pend), f"Bajando {d.get('numero') or d['id']} ({i + 1} de {len(pend)})")
            carpeta = self.carpeta_bajados(d)
            try:
                carpeta.mkdir(parents=True, exist_ok=True)
                datos, dado = q.descargar(d)
                principal = (rutas.nombre_archivo_seguro(d.get("numero") or str(d["id"]), 80)
                             + (".pdf" if datos[:1024].find(b"%PDF") >= 0 else Path(dado).suffix or ".pdf"))
                (carpeta / principal).write_bytes(datos)
                archivos, sin = [principal], []
                for a in q.anexos(d):
                    try:
                        b, nombre = q.descargar(d, a["codigo"], a.get("arch_tipo", "0"))
                    except Exception as e:  # noqa: BLE001
                        if _hay_que_parar(e):
                            raise
                        sin.append(a.get("nombre") or a["codigo"])
                        errores.append({"numero": d.get("numero"), "error": f"anexo {sin[-1]}: {e}"})
                        continue
                    nom = nombre_corto(a.get("nombre") or nombre or f"anexo_{a['codigo']}", 90)
                    if not Path(nom).suffix and Path(nombre).suffix:
                        nom += Path(nombre).suffix
                    if nom.lower() in {x.lower() for x in archivos}:
                        nom = f"{a['codigo']}_{nom}"
                    (carpeta / nom).write_bytes(b)
                    archivos.append(nom)
                # en un trámite el tema puede estar en cualquiera de sus archivos
                leer = archivos[:6] if sistema == "SmartGob trámites" else [principal]
                texto = "\n".join(texto_pdf(carpeta / a) for a in leer)
                (carpeta / "_texto.txt").write_text(texto, encoding="utf-8")
                d["bajado"], d["anexos_faltan"] = archivos, sin
                d.pop("error", None)
                hechos += 1
                if not d.get("corregido"):           # con el texto se ubica mejor
                    r = clf.clasificar(d.get("asunto", ""), self.texto(d))
                    d.update(clase=r.clave, confianza=r.confianza, motivo=r.motivo, puntos=r.puntos,
                             segunda=r.segunda)
            except Exception as e:  # noqa: BLE001
                if _hay_que_parar(e):
                    self.guardar()
                    raise
                if not q.sesion_viva():
                    from piezas.quipux import QuipuxError
                    self.guardar()
                    raise QuipuxError(f"Se cerró la sesión de {sistema}. Vuelva a entrar en la ventana del navegador y "
                                      "pulse otra vez «Descargar» (sigue desde donde quedó).") from e
                d["error"] = str(e)
                errores.append({"numero": d.get("numero"), "error": str(e)})
            self.guardar()
        return {"bajados": hechos, "errores": errores, "pendientes": len(pend) - hechos}

    # ---------------------------------------------------------------- 4. armar carpetas
    def armar(self, cuadro: Cuadro | None = None, destino: Path | None = None) -> dict:
        """Copia lo bajado a Subsección\\Serie\\Subserie\\Año\\<fecha - número - asunto> y hace el Excel índice.
        Si un documento cambió de subserie, su carpeta (la hizo el programa) se pasa a la nueva; no se borra nada."""
        cuadro = cuadro or cargar_cuadro()
        destino = Path(destino or self.destino)
        self.comprobar_carpeta()
        r = armar_archivo(self.docs, destino, cuadro, lambda d: self.carpeta_bajados(d))
        self.guardar()
        for d in self.docs:
            d.setdefault("enviado_por", self.persona)
        guardar_datos_archivo(destino, self.persona, self.ambito(cuadro), self.docs)
        r["excel"] = hacer_excel(cuadro, self.ambito(cuadro), self.docs, destino / f"INDICE - {self.dir.name}.xlsx",
                                 self.persona, self.datos.get("leido", ""), self.datos.get("incompletos") or [],
                                 self.datos.get("repetidos_carpeta"))
        return r

    # ---------------------------------------------------------------- la carpeta que ya tenía
    def usar_carpeta(self, raiz: str | Path, t=None) -> dict:
        """La persona ya tiene una carpeta archivada: se mira qué Quipux hay ahí (no se repiten ni se bajan) y lo que
        falte se arma en esa misma carpeta. No mueve, cambia ni borra nada de lo que hay."""
        from piezas.quipux import QuipuxError

        from .previa import buscar_quipux, clave_num
        from .revisar import Revision
        raiz = Path(raiz).resolve()
        self._carpeta_valida(raiz)
        datos = leer_datos_archivo(raiz) if (raiz / DATOS_ARCHIVO).exists() else {"docs": []}
        quienes = {q for d in datos["docs"] for q in (d.get("enviado_por") or "").split(" y ") if q}
        if (raiz / "INDICE DE LA UNIDAD.xlsx").exists() or any(not _misma_persona(q, datos["persona"]) for q in quienes):
            raise QuipuxError("Esa carpeta tiene lo de varias personas juntas. Elija la carpeta de una sola persona.")
        if datos.get("persona") and not _misma_persona(datos["persona"], self.persona):
            raise QuipuxError(f"Esa carpeta es de {datos['persona']}, no de {self.persona}.")
        hallados, otros = buscar_quipux(raiz, t, saltar=(YA_NO,))
        cuadro = cargar_cuadro()
        rev = Revision(cuadro, self.ambito(cuadro), raiz, self.clasificador(cuadro))
        indice = {}
        for num, x in hallados.items():
            k = rev.ubicacion(Path(x["ubicacion"])) if x["ubicacion"] != "." else ""
            indice[num] = {**x, "clase": k if k in cuadro.por_clave else ""}
        self._soltar_carpeta()
        # lo que armó este programa: se recupera todo (subserie, corrección), aunque sea otra computadora
        por_id = {d["id"]: d for d in self.docs}
        for x in datos["docs"]:
            rel = x.get("ubicacion") or ""
            if not rel or not os.path.isdir(largo(raiz / rel)):
                continue
            archivos = [a for a in x.get("archivos_en") or sorted(os.listdir(largo(raiz / rel)))
                        if os.path.isfile(largo(raiz / rel / a))]
            if not archivos:
                continue
            d = por_id.get(x["id"])
            if d is None:
                d = {k: v for k, v in x.items() if k not in ("ubicacion", "archivos_en")}
                self.docs.append(d)
                por_id[d["id"]] = d
            if not d.get("bajado") and not d.get("corregido"):
                d.update({k: x[k] for k in ("clase", "confianza", "motivo", "corregido") if k in x}, clase_fija=True)
            if x.get("archivos_en"):
                d["archivos_en"] = archivos
            elif not d.get("bajado"):
                d["bajado"], d["recuperado"] = archivos, True
            d["ubicacion"] = d["ya_esta"] = rel
            d["enviado_por"] = self.persona              # el mismo nombre aunque ahora lo escriba distinto
            indice.pop(clave_num(d.get("numero")), None)
        self.docs.sort(key=lambda d: (d.get("fecha", ""), d.get("hora", ""), d.get("numero", "")), reverse=True)
        self.datos.update(destino=str(raiz), carpeta_previa=str(raiz), en_carpeta=indice,
                          repetidos_carpeta=[[n, hallados[n]["ubicacion"], v] for n, v in sorted(otros.items())])
        self.aplicar_carpeta()
        self.clasificar()
        return self.resumen_carpeta()

    def aplicar_carpeta(self) -> None:
        """Marca los enviados que ya están en la carpeta de la persona (también los que se leen después)."""
        from .previa import clave_num
        indice = self.datos.get("en_carpeta") or {}
        for d in self.docs:
            x = indice.get(clave_num(d.get("numero"))) if not d.get("ya_esta") else None
            if x is None:
                continue
            d.update(ubicacion=x["ubicacion"], ya_esta=x["ubicacion"], archivos_en=list(x["archivos_en"]))
            if x.get("clase") and not d.get("corregido"):
                d.update(clase=x["clase"], confianza="media", motivo="ya estaba en esa carpeta", clase_fija=True)
        self.guardar()

    def comprobar_carpeta(self) -> None:
        """Antes de bajar o armar: que la carpeta siga ahí (una USB sin conectar no es «falta todo»)."""
        previa = self.datos.get("carpeta_previa")
        if not previa:
            return
        if Path(previa) != self.destino:                  # se eligió otro sitio para armar: ya no vale lo marcado
            self._soltar_carpeta()
            self.guardar()
            return
        if not Path(previa).is_dir():
            from piezas.quipux import QuipuxError
            raise QuipuxError(f"No se encuentra la carpeta {previa}. Si está en una USB, conéctela y vuelva a intentar.")

    def resumen_carpeta(self) -> dict:
        return {"carpeta": self.datos.get("carpeta_previa", ""), "leidos": len(self.docs),
                "ya_estan": sum(1 for d in self.docs if d.get("ya_esta")),
                "en_carpeta": len({d["id"] for d in self.docs if d.get("ya_esta") and not d.get("archivos_en")})
                + len(self.datos.get("en_carpeta") or {}),
                "faltan": sum(1 for d in self.docs if falta_revisar(d)),
                "repetidos": len(self.datos.get("repetidos_carpeta") or [])}

    def _soltar_carpeta(self) -> None:
        for d in self.docs:
            if d.pop("ya_esta", None) is None:
                continue
            if d.pop("recuperado", None):
                d.pop("bajado", None)
                d.pop("ubicacion", None)
            if d.pop("archivos_en", None):
                d.pop("ubicacion", None)
            d.pop("clase_fija", None)
        for k in ("carpeta_previa", "en_carpeta", "repetidos_carpeta"):
            self.datos.pop(k, None)

    def _carpeta_valida(self, raiz: Path) -> None:
        from piezas.quipux import QuipuxError
        if not raiz.is_dir():
            raise QuipuxError("No se encuentra esa carpeta.")
        interna = carpeta_personas().resolve()
        if interna.is_relative_to(raiz) or raiz.is_relative_to(interna):
            raise QuipuxError("Esa carpeta es la de trabajo del programa. Elija la carpeta donde están archivados los "
                              "documentos de la persona.")
        for n in personas():
            if n != self.dir.name:
                otra = Proyecto(n).destino.resolve()
                if otra.is_relative_to(raiz) or raiz.is_relative_to(otra):
                    raise QuipuxError(f"En esa carpeta está lo de {n}. Elija una que sea solo de {self.persona}.")


def _misma_persona(a: str, b: str) -> bool:
    """«Persona Uno» y «PERSONA UNO PÉREZ» son la misma."""
    from .cuadro import norm
    x, y = set(norm(a).split()), set(norm(b).split())
    return x <= y or y <= x


def falta_revisar(d: dict) -> bool:
    """Lo que queda por ver: no está en la carpeta de la persona y corresponde (o hay duda)."""
    if d.get("ya_esta"):
        return False
    return d.get("clase") != NO_CORRESPONDE or (d.get("confianza") == "baja" and not d.get("corregido"))


# ------------------------------------------------------------------ el archivo armado
def largo(p: Path) -> str:
    """Windows no deja rutas de más de 260 letras salvo con este prefijo."""
    p = os.path.abspath(str(p))
    return "\\\\?\\" + p if os.name == "nt" and not p.startswith("\\\\") else p


def nombre_corto(nombre: str, maximo: int) -> str:
    """Nombre válido en Windows, cortado sin perder la extensión."""
    n = rutas.nombre_archivo_seguro(nombre, 400)
    base, ext = os.path.splitext(n)
    if len(ext) > 6 or " " in ext:
        base, ext = n, ""
    return (base[:max(8, maximo - len(ext))].rstrip(" .") or "archivo") + ext


def etiqueta_persona(d: dict) -> str:
    """Quién lo envió, para el nombre de la carpeta en el archivo de la unidad."""
    quien = d.get("enviado_por") or ""
    return "VARIAS PERSONAS" if " y " in quien else quien[:24].strip()


def carpeta_de(d: dict, destino: Path, cuadro: Cuadro, con_persona: bool = False) -> Path:
    """Unidad \\ Serie \\ Subserie \\ Año \\ <fecha - número - asunto>, sin pasarse de lo que Windows admite."""
    partes = [nombre_corto(p, 60) for p in cuadro.por_clave[d["clase"]].carpetas()]
    base = Path(destino).joinpath(*partes, (d.get("fecha") or "sin fecha")[:4].strip())
    quien = f"{etiqueta_persona(d)} - " if con_persona else ""
    nombre = f"{d.get('fecha', '')} - {quien}{d.get('numero') or d['id']} - {d.get('asunto', '')}"
    espacio = 245 - len(os.path.abspath(str(base))) - 45                  # 45 para el nombre del archivo
    return base / rutas.nombre_archivo_seguro(nombre, 400)[:min(110, max(45 + len(quien), espacio))].rstrip(" .-")


def _por_que(e: OSError) -> str:
    if isinstance(e, PermissionError):
        return "el archivo o su carpeta están abiertos (ciérrelos y vuelva a intentar)"
    return e.strerror or str(e)


def _mover(viejo: Path, nuevo: Path) -> bool:
    if not os.path.isdir(largo(viejo)) or os.path.exists(largo(nuevo)):
        return False
    os.makedirs(largo(nuevo.parent), exist_ok=True)
    shutil.move(largo(viejo), largo(nuevo))
    return True


def armar_archivo(docs: list[dict], destino: Path, cuadro: Cuadro, origen, con_persona: bool = False) -> dict:
    """Pone en su carpeta cada documento bajado. `origen(d)` = la carpeta donde están sus archivos."""
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    copiados, faltan, movidos, ya, errores = 0, 0, 0, 0, []
    for d in docs:
        if d.get("archivos_en"):             # ya estaba en la carpeta de la persona: se queda donde ella lo puso
            ya += 1
            continue
        try:
            clave, antes = d.get("clase"), d.get("ubicacion")
            if not clave or clave not in cuadro.por_clave:
                if antes and clave == NO_CORRESPONDE:
                    movidos += _mover(destino / antes, destino / YA_NO / Path(antes).name)
                    d.pop("ubicacion", None)
                continue
            if not d.get("bajado"):
                faltan += 1
                continue
            carpeta = carpeta_de(d, destino, cuadro, con_persona)
            nueva = carpeta.relative_to(destino).as_posix()
            if antes and antes != nueva:
                movidos += _mover(destino / antes, carpeta)
            os.makedirs(largo(carpeta), exist_ok=True)
            puestos = []
            for a in d["bajado"]:
                o = Path(origen(d)) / a
                nom = nombre_corto(a, max(24, 250 - len(os.path.abspath(str(carpeta)))))
                if nom.lower() in puestos:
                    nom = f"{len(puestos) + 1}_{nom}"
                puestos.append(nom.lower())
                if os.path.exists(largo(o)) and not os.path.exists(largo(carpeta / nom)):
                    shutil.copy2(largo(o), largo(carpeta / nom))
            d["ubicacion"] = nueva
            copiados += 1
        except OSError as e:             # un documento abierto o bloqueado no detiene a los demás
            errores.append({"numero": d.get("numero") or str(d["id"]), "error": _por_que(e)})
    return {"copiados": copiados, "sin_bajar": faltan, "movidos": movidos, "ya_estaban": ya,
            "errores": errores, "destino": destino}


CAMPOS_ARCHIVO = ("id", "numero", "fecha", "hora", "asunto", "para", "tipo_doc", "referencia", "clase", "confianza",
                  "motivo", "corregido", "ubicacion", "archivos_en", "enviado_por", "destinatario", "sistema")


def guardar_datos_archivo(destino: Path, persona: str, unidad: str, docs: list[dict]) -> Path:
    p = Path(destino) / DATOS_ARCHIVO
    p.write_text(json.dumps({"persona": persona, "unidad": unidad, "docs": [
        {k: d[k] for k in CAMPOS_ARCHIVO if k in d} for d in docs if d.get("ubicacion")
        and not (d.get("archivos_en") and d.get("clase") in (NO_CORRESPONDE, "", None))],
        # los que la persona sacó: al volver a juntar salen también de lo de la unidad
        "fuera": sorted({_num(d) for d in docs if d.get("clase") == NO_CORRESPONDE})},
        ensure_ascii=False, indent=0), encoding="utf-8")
    return p


def leer_datos_archivo(carpeta: str | Path) -> dict:
    p = Path(carpeta) / DATOS_ARCHIVO
    if not p.exists():
        raise ValueError(f"«{Path(carpeta).name}» no es un archivo armado con este programa. Elija la carpeta que hizo "
                         "«Armar carpetas y Excel» (adentro está el Excel INDICE).")
    return json.loads(p.read_text(encoding="utf-8"))


# ------------------------------------------------------------------ 6. juntar para la responsable
def carpeta_unidad(responsable: str) -> Path:
    return rutas.carpeta_trabajo() / "ARCHIVO" / f"UNIDAD - {rutas.nombre_archivo_seguro(responsable, 50)}"


def personas_para_juntar() -> list[dict]:
    """Las personas de esta computadora que ya tienen documentos: [{"persona", "documentos"}] (aunque falte armar)."""
    out = []
    for n in personas():
        p = Proyecto(n)
        k = sum(1 for d in p.docs if d.get("clase") not in (NO_CORRESPONDE, "", None)
                and (d.get("bajado") or d.get("ya_esta")))
        if k:
            out.append({"persona": n, "documentos": k})
    return out


def separar_destinos() -> list[str]:
    """Si dos personas armaron en la MISMA carpeta, la segunda dejó sin registro a la primera (y al juntar faltaba lo
    de una). Cada una pasa a su propia carpeta ahí adentro. No se borra nada. -> las personas que se separaron."""
    por = {}
    for n in personas():
        p = Proyecto(n)
        por.setdefault(os.path.normcase(str(p.destino.resolve())), []).append(p)
    separadas = []
    for ps in por.values():
        if len(ps) < 2:
            continue
        raiz = ps[0].destino
        for p in ps:
            if p.datos.get("carpeta_previa"):              # es SU carpeta de antes: se queda; salen las demás
                continue
            nueva = raiz / p.dir.name
            for d in p.docs:
                if d.get("ubicacion"):
                    try:
                        _mover(raiz / d["ubicacion"], nueva / d["ubicacion"])
                    except OSError:                        # abierto: se vuelve a copiar de lo bajado
                        pass
            indice = f"INDICE - {p.dir.name}.xlsx"
            if (raiz / indice).exists():
                try:
                    nueva.mkdir(parents=True, exist_ok=True)
                    (raiz / indice).replace(nueva / indice)
                except OSError:
                    pass
            p.datos["destino"] = str(nueva)
            p.guardar()
            separadas.append(p.persona)
        viejo = raiz / DATOS_ARCHIVO
        if viejo.exists() and not any(p.destino == raiz for p in ps):
            viejo.replace(raiz / "_datos_archivo_anterior.json")
    return separadas


def trabajo_juntar(t, nombres: list[str], carpetas: list, responsable: str) -> dict:
    """Primero arma (o pone al día) lo de cada persona de esta computadora y después junta todo."""
    from piezas.quipux import QuipuxError
    avisos, listas = [], []
    if len(nombres) > 0:
        separadas = separar_destinos()
        if separadas:
            avisos.append(f"{' y '.join(separadas)} usaban la misma carpeta: ahora cada una tiene la suya.")
    for i, n in enumerate(nombres):
        if t is not None:
            t.avisar(i, len(nombres) + 1, f"Poniendo al día lo de {n}…")
        p = Proyecto(n)
        try:
            r = p.armar()
        except QuipuxError as e:                           # su carpeta está en una USB sin conectar
            avisos.append(f"No se pudo incluir lo de {p.persona}: {e}")
            continue
        if r["sin_bajar"]:
            avisos.append(f"A {p.persona} le faltan {r['sin_bajar']} por descargar (pestaña 4).")
        if r["errores"]:
            avisos.append(f"De {p.persona} no se pudieron copiar {len(r['errores'])}: {r['errores'][0]['numero']}, "
                          f"{r['errores'][0]['error']}.")
        listas.append(p.destino)
    from .carpetas import leer, nombre_completo
    conocidos, sin_ubicar = list(dict.fromkeys(nombres + personas() + [responsable])), 0
    for c in carpetas:                                     # carpetas que ya existían: {"persona", "ruta"}
        ruta = Path(c["ruta"])
        if not ruta.is_dir():
            avisos.append(f"No se encontró {ruta}. Si está en una USB, conéctela y vuelva a juntar.")
            continue
        datos = leer(ruta, nombre_completo(c["persona"], conocidos), t)
        sin_ubicar += sum(1 for d in datos["docs"] if d.get("clase") not in cargar_cuadro().por_clave)
        listas.append((ruta, datos))
    if sin_ubicar:
        avisos.append(f"{sin_ubicar} documentos no están en ninguna carpeta del cuadro y no se reconoció su subserie: "
                      "salen en la hoja NO_CORRESPONDE. Si alguno sí va, póngalo en la carpeta de su subserie y vuelva "
                      "a juntar.")
    if not listas:
        raise QuipuxError(" ".join(avisos) or "No hay nada para juntar.")
    r = juntar(t, listas, responsable)
    r["avisos"] = avisos
    return r


def juntar(t, carpetas: list, responsable: str, destino: Path | None = None) -> dict:
    """La responsable debe tener TODO lo de su unidad (David 24/12/2026): junta los archivos ya armados de cada
    persona (de esta PC o traídos en una USB) en uno solo. Un Quipux que está en los dos queda una vez, con los
    dos nombres en «Enviado por». Los archivos de cada persona quedan como están."""
    cuadro = cargar_cuadro()
    destino = Path(destino or carpeta_unidad(responsable))
    unidades, por_num, repetidos, fuente, fuera = [], {}, 0, {}, set()
    antes = {}
    if (destino / DATOS_ARCHIVO).exists():
        antes = {_num(d): d for d in leer_datos_archivo(destino)["docs"]}
    for c in carpetas:
        c, datos = c if isinstance(c, tuple) else (Path(c), None)       # (carpeta, documentos ya leídos)
        if c.resolve() == destino.resolve():
            continue
        datos = datos or leer_datos_archivo(c)
        if datos.get("unidad") and datos["unidad"] not in unidades:
            unidades.append(datos["unidad"])
        fuera |= set(datos.get("fuera") or [])
        for d in datos["docs"]:
            quien, k = d.get("enviado_por") or datos["persona"], _num(d)
            if k in por_num:
                repetidos += 1
                if quien not in por_num[k]["enviado_por"].split(" y "):
                    por_num[k]["enviado_por"] += f" y {quien}"
                continue
            fuente[k] = c / d["ubicacion"]
            por_num[k] = {**d, "enviado_por": quien}
    # lo juntado otras veces se conserva aunque hoy no se elija esa carpeta
    # (salvo lo que ahora dicen que no corresponde: pasa a «_YA NO CORRESPONDE», no se borra)
    quitados = 0
    for k, d in antes.items():
        if k not in por_num and k in fuera:
            try:
                quitados += _mover(destino / d["ubicacion"], destino / YA_NO / Path(d["ubicacion"]).name)
            except OSError:                                # abierto: queda la carpeta, pero ya no en el índice
                pass
        elif k not in por_num:
            por_num[k], fuente[k] = d, destino / d["ubicacion"]
    docs, perdidos = list(por_num.values()), []
    for i, d in enumerate(docs):
        k = _num(d)
        d["ubicacion"] = (antes.get(k) or {}).get("ubicacion", "")
        origen = largo(fuente[k])
        solo = d.pop("archivos_en", None)                # carpeta hecha a mano: solo los archivos de ese Quipux
        d["bajado"] = sorted(x for x in os.listdir(origen) if os.path.isfile(os.path.join(origen, x))
                             and (not solo or x in solo)) if os.path.isdir(origen) else []
        if not d["bajado"]:
            perdidos.append(d.get("numero") or d["id"])
        if t is not None:
            t.avisar(i, len(docs), f"Juntando {d.get('numero') or d['id']}")
    r = armar_archivo(docs, destino, cuadro, lambda d: fuente[_num(d)], con_persona=True)
    docs.sort(key=lambda d: (d.get("fecha", ""), d.get("numero", "")))
    # si alguna archivó también lo de la otra unidad, el resumen es de toda la dirección
    if (destino / DATOS_ARCHIVO).exists():
        unidades.append(leer_datos_archivo(destino).get("unidad") or "")
    unidades = [u for u in dict.fromkeys(unidades) if u]
    unidad = unidades[0] if unidades else ""
    if len(unidades) > 1:
        unidad = cuadro.direccion_de(unidad)
    r["registro"] = registro.hacer(cuadro, docs, destino, registro.buscar_registros(
        [c for c in (x[0] if isinstance(x, tuple) else Path(x) for x in carpetas) if c.resolve() != destino.resolve()]),
        lambda p: texto_pdf(Path(largo(p))) if p.suffix.lower() == ".pdf" else "", t)
    guardar_datos_archivo(destino, responsable, unidad, docs)
    r["excel"] = hacer_excel(cuadro, unidad, docs, destino / "INDICE DE LA UNIDAD.xlsx", responsable)
    r.update(repetidos=repetidos, quitados=quitados, perdidos=perdidos,
             personas=sorted({x for d in docs for x in d["enviado_por"].split(" y ")}))
    return r


def _num(d: dict) -> str:
    return "".join(str(d.get("numero") or d["id"]).split()).upper()


# ------------------------------------------------------------------ el Excel índice
def hacer_excel(cuadro: Cuadro, unidad: str, docs: list[dict], ruta: Path, persona: str, leido: str = "",
                incompletos: list | None = None, repetidos: list | None = None) -> Path:
    ind = excel.Hoja("INDICE", [("N.º", 6), ("Fecha", 11), ("Número", 26), ("Asunto", 60), ("Para", 34),
                                ("Enviado por", 28), ("Unidad", 28), ("Serie", 26), ("Subserie", 30), ("Confianza", 10),
                                ("Por qué", 40), ("Carpeta", 60), ("Archivos", 8)])
    noc = excel.Hoja("NO_CORRESPONDE", [("Fecha", 11), ("Número", 26), ("Asunto", 70), ("Para", 34),
                                        ("Por qué", 50), ("Confianza", 10)])
    n = 0
    for d in sorted(docs, key=lambda d: (d.get("fecha", ""), d.get("numero", ""))):
        clave = d.get("clase") or ""
        if clave == NO_CORRESPONDE or not clave:
            noc.filas.append([d.get("fecha"), d.get("numero"), d.get("asunto"), d.get("para"),
                              d.get("motivo", "sin clasificar"), d.get("confianza", "")])
            if d.get("confianza") == "baja" or not clave:
                noc.amarillas.update({(len(noc.filas) - 1, j) for j in range(6)})
            continue
        f = cuadro.por_clave.get(clave)
        n += 1
        ind.filas.append([n, d.get("fecha"), d.get("numero"), d.get("asunto"), d.get("para"),
                          d.get("enviado_por") or persona, f.subseccion if f else "", f.serie if f else "", f.subserie if f else clave,
                          d.get("confianza", ""), d.get("motivo", ""), d.get("ubicacion") or "(sin bajar)",
                          len(d.get("archivos_en") or d.get("bajado") or [])])
        if d.get("confianza") == "baja" or not (d.get("bajado") or d.get("ya_esta")):
            ind.amarillas.update({(len(ind.filas) - 1, j) for j in range(13)})
        elif d.get("corregido"):
            ind.azules.update({(len(ind.filas) - 1, j) for j in (7, 8)})
    res = excel.Hoja("RESUMEN", [("Serie", 34), ("Subserie", 40), ("Documentos", 12), ("Desde", 11), ("Hasta", 11),
                                 ("Unidad", 34)])
    for f in cuadro.de_unidad(unidad) if unidad else []:
        ds = [d for d in docs if d.get("clase") == f.clave]
        fechas = sorted(d["fecha"] for d in ds if d.get("fecha"))
        res.filas.append([f.serie, f.subserie, len(ds), fechas[0] if fechas else "", fechas[-1] if fechas else "",
                          f.subseccion])
        if not ds:
            res.amarillas.update({(len(res.filas) - 1, j) for j in range(5)})
    res.filas.append(["", NO_CORRESPONDE, len(noc.filas), "", "", ""])
    pen = excel.Hoja("PENDIENTES", [("Qué", 34), ("Detalle", 80)])
    for x in incompletos or []:
        pen.filas.append(["Puede faltar algún enviado", f"{x['dia']} · {x['tipo']}: se tomaron {x['tomados']} de "
                                                        f"{x['total']}. Revise ese día en Quipux."])
    for d in docs:
        if d.get("error") and not d.get("bajado"):
            pen.filas.append([f"No se bajó {d.get('numero') or d['id']}", d["error"]])
        if d.get("aviso"):
            pen.filas.append([f"Comprobar {d.get('numero')}", d["aviso"]])
        if d.get("anexos_faltan"):
            pen.filas.append([f"Faltan anexos de {d.get('numero') or d['id']}", ", ".join(d["anexos_faltan"])])
    for num, sitio, otros in repetidos or []:
        pen.filas.append([f"Repetido en la carpeta: {num}", f"{sitio}  y también en  {'; '.join(otros)}"])
    info = excel.Hoja("DATOS", [("Dato", 26), ("Valor", 70)], filas=[
        ["Persona", persona], ["Unidad", unidad], ["Leído hasta", leido], ["Documentos", len(docs)],
        ["Corresponden a la unidad", n], ["Hecho", dt.datetime.now().strftime("%Y-%m-%d %H:%M")]])
    hojas = [res, ind, noc, pen, info]
    quienes = sorted({x for d in docs for x in (d.get("enviado_por") or "").split(" y ") if x})
    if len(quienes) > 1:                          # archivo de la unidad: cuánto es de cada una
        por = excel.Hoja("POR PERSONA", [("Unidad y serie", 60), ("Subserie", 40)] + [(q, 22) for q in quienes])
        for f in cuadro.de_unidad(unidad) if unidad else []:
            por.filas.append([f"{f.subseccion} · {f.serie}", f.subserie] + [
                sum(1 for d in docs if d.get("clase") == f.clave and q in (d.get("enviado_por") or "").split(" y "))
                for q in quienes])
        por.filas.append(["", "TOTAL"] + [sum(f[i + 2] for f in por.filas) for i in range(len(quienes))])
        hojas.insert(1, por)
    return excel.guardar_aunque_este_abierto(hojas, ruta)


# ------------------------------------------------------------------ ayudas
MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre")


def _hay_que_parar(e: Exception) -> bool:
    """Lo que no se arregla pasando al siguiente documento: se pulsó Detener o Quipux está saturado."""
    return any(x in str(e) for x in ("Se detuvo", "más despacio"))


def bloques_mensuales(desde: dt.date, hasta: dt.date) -> list[tuple[dt.date, dt.date]]:
    """Del más viejo al más nuevo, un mes calendario por bloque (así «leído hasta» sirve para seguir otro día)."""
    out = []
    a = dt.date(desde.year, desde.month, 1)
    while a <= hasta:
        sig = dt.date(a.year + (a.month == 12), a.month % 12 + 1, 1)
        out.append((max(a, desde), min(sig - dt.timedelta(days=1), hasta)))
        a = sig
    return out


def texto_pdf(ruta: Path, hojas: int = 3) -> str:
    """El texto de las primeras hojas (los PDF de Quipux traen texto; sin OCR)."""
    try:
        import pymupdf
        with pymupdf.open(str(ruta)) as pdf:
            return "\n".join(pdf[i].get_text() for i in range(min(hojas, len(pdf))))[:8000]
    except Exception:  # noqa: BLE001
        return ""


# ------------------------------------------------------------------ trabajos en segundo plano (t = Trabajador)
def conectar(t, con):
    """Espera a que la persona entre a Quipux. `con` es la Conexion o una función que la da (el navegador se abre
    en segundo plano para que la ventana no se congele)."""
    if callable(con):
        con = con()

    def aviso(texto):
        if t is not None:
            t.avisar(0, 1, texto)
    con.esperar_entrada(aviso, parado=lambda: bool(t is not None and getattr(t, "parar", False)))
    return con


def quipux_de(t, con):
    from .bandeja import Quipux
    con = conectar(t, con)
    return Quipux(con.sesion.tab, con.url, parado=lambda: bool(t is not None and getattr(t, "parar", False)),
                  pestanas=con.pestanas)


def trabajo_leer(t, proyecto: Proyecto, con) -> dict:
    q = quipux_de(t, con)
    r = proyecto.leer_enviados(q, t)
    proyecto.aplicar_carpeta()
    r["clases"] = proyecto.clasificar()
    return r


def smartgob_de(t, con, cual: str = "SmartGob"):
    from .smartgob import MisTramites, SmartGob
    clase = SmartGob if cual == "SmartGob" else MisTramites
    con = con() if callable(con) else con
    if con is not None:
        con.lista = clase.cfg
    con = conectar(t, con)
    return clase(con.sesion.tab, parado=lambda: bool(t is not None and getattr(t, "parar", False)),
                    diagnostico=rutas.carpeta_trabajo() / "diagnostico")


def trabajo_leer_smartgob(t, proyecto: Proyecto, con, cual: str = "SmartGob") -> dict:
    r = proyecto.leer_smartgob(smartgob_de(t, con, cual), t)
    proyecto.aplicar_carpeta()
    r["clases"] = proyecto.clasificar()
    return r


def trabajo_descargar_todo(t, proyecto: Proyecto, cons: dict, incluir_dudosos: bool = True) -> dict:
    """Baja lo de Quipux y lo de SmartGob, uno después de otro. Solo se abre el sistema que tenga algo por bajar."""
    r = {"bajados": 0, "errores": [], "pendientes": 0}
    for sistema in ("Quipux", "SmartGob", "SmartGob trámites"):
        if not proyecto.por_bajar(sistema, incluir_dudosos):
            continue
        q = quipux_de(t, cons["Quipux"]) if sistema == "Quipux" else smartgob_de(t, cons["SmartGob"], sistema)
        x = proyecto.descargar(q, t, incluir_dudosos)
        r = {k: r[k] + x[k] for k in r}
    return r


def trabajo_carpeta(t, proyecto: Proyecto, raiz: str) -> dict:
    return proyecto.usar_carpeta(raiz, t)


def trabajo_armar(t, proyecto: Proyecto) -> dict:
    if t is not None:
        t.avisar(0, 1, "Armando carpetas y Excel…")
    if separar_destinos():
        proyecto.datos = Proyecto(proyecto.persona).datos
    return proyecto.armar()


def trabajo_revisar(t, raiz: str, unidad: str, persona: str = "") -> dict:
    from .revisar import Revision
    cuadro = cargar_cuadro()
    p = Proyecto(persona) if persona and (carpeta_personas() / rutas.nombre_archivo_seguro(persona, 60)).exists() else None
    clf = p.clasificador(cuadro) if p else Clasificador(cuadro, unidad, ruta_aprendido())
    rev = Revision(cuadro, clf.unidad, Path(raiz), clf)
    rev.revisar(t)
    docs = p.docs if p else None
    nombre = rutas.nombre_archivo_seguro(f"REVISION CARPETAS - {persona or Path(raiz).name}", 80)
    ruta = rutas.carpeta_trabajo() / "revisiones" / f"{nombre} {dt.datetime.now():%Y-%m-%d %H%M}.xlsx"
    xlsx = rev.excel(ruta, docs)
    return {"revision": rev, "excel": xlsx, "faltan": len(rev.faltan_de_quipux(docs)) if docs else None}


def trabajo_copia(t, rev, destino: str) -> dict:
    return rev.copia_ordenada(Path(destino), t)

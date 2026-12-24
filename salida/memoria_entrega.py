"""Lo que David decide en «Revisar entrega con vista previa» (pedido de David 2026-12-15).

Antes, cada vez que un documento salía mal o «No encontrado», David lo contaba en el chat y se
agregaba una regla nueva al código. Ahora el programa recuerda lo que él decide en la revisión
y lo aplica solo la próxima vez que crea o actualiza la carpeta de entrega:

- «Es este»: el archivo entregado es el correcto -> ya no sale «para revisar».
- «No es este»: ese archivo no se vuelve a usar para esa fila del índice.
- «Usar este» / «Usar otro archivo…»: ese archivo es el documento de la fila.
  Además se aprende la equivalencia de números (el índice dice PCI-DGVI-2025-035 y el archivo
  es PCI-DCP-REF-PAC-2025-035): en otros convenios ese número sale primero entre los
  candidatos.

Se guarda en datos\\memoria_entrega.json (no se pierde al actualizar el programa). Los archivos
se reconocen por su contenido (huella), así que aunque cambien de nombre o de carpeta se sabe
cuál es."""
from __future__ import annotations

import re
from datetime import date
from pathlib import Path
from typing import Callable

ARCHIVO = "memoria_entrega.json"
SI, NO, USAR = "si", "no", "usar"
PARTE = "parte"           # otro archivo del MISMO documento (está partido; David 2026-12-23)
PARTES = "partes"
NO_APLICA = "no_aplica"   # el convenio no prevé ese documento (David 2026-12-22, acta del 013-PSM-2023)
EXTRAS = "extras"         # filas que David agregó a mano en la revisión (David 2026-12-24, kardex 013-PSM-2023)
TEMP_UNIR = "archivador_unir_"     # carpeta temporal de salida/entrega._unirHojas


def _mismaRuta(a: Path, b: Path) -> bool:
    """Misma ruta (en Windows sin importar mayúsculas)."""
    import os
    return os.path.normcase(os.path.abspath(str(a))) == os.path.normcase(os.path.abspath(str(b)))


def claveFila(documento: str) -> str:
    """La fila se reconoce por lo que dice su documento (el número de fila cambia)."""
    from salida.extraer_documento import textoNorm
    return textoNorm(documento or "").strip("_")[:160]


def claveBase(documento: str) -> str:
    """La fila sin sus notas entre paréntesis; '' si lo que queda no la distingue («Oficio»)."""
    from salida.extraer_documento import preparar
    from salida.titulo_documento import palabrasTitulo
    b = preparar(documento, None)
    if not (b.codigos or b.numeros or palabrasTitulo(documento)):
        return ""
    return claveFila(re.sub(r"\s*\([^)]*\)?", " ", documento or ""))


def claveConvenio(convenio: str) -> str:
    return (convenio or "(sin convenio)").strip().upper()


def _codigosNombre(nombre: str) -> list[str]:
    """Códigos fuertes que lleva el nombre de un archivo (GPI-NA-DGVI-2022-736-M)."""
    from salida.extraer_documento import esDebil, preparar
    return [k for k in preparar(Path(nombre).stem.replace("_", " "), None).codigos
            if not esDebil(k)]


class MemoriaEntrega:
    def __init__(self, ruta: str | Path | None = None):
        if ruta is None:
            from ocr.memoria_ocr import carpetaDatos
            ruta = carpetaDatos() / ARCHIVO
        self.ruta = Path(ruta)
        self.datos: dict = {"version": 1, "filas": {}, "alias": {}}
        # si el archivo está dañado no se pisa: se aparta y se usa el respaldo (utilidades/json_seguro)
        from utilidades.json_seguro import leer
        d = leer(self.ruta)
        self.datos["filas"] = dict(d.get("filas", {}) or {})
        self.datos["alias"] = dict(d.get("alias", {}) or {})
        if d.get(EXTRAS):
            self.datos[EXTRAS] = dict(d.get(EXTRAS) or {})
        self._indice: dict[str, list[str]] = {}    # convenio -> filas del índice de ahora

    def guardar(self) -> bool:
        from utilidades.json_seguro import guardar
        return guardar(self.ruta, self.datos)

    # ------------------------------------------------------------------ leer
    def fila(self, convenio: str, documento: str) -> dict | None:
        return self.datos["filas"].get(claveConvenio(convenio), {}).get(self._clave(convenio, documento))

    def usarIndice(self, convenio: str, documentos: list[str]) -> None:
        """Las filas del índice que se está verificando, para reconocer una fila cuya nota cambió."""
        self._indice[claveConvenio(convenio)] = list(documentos)

    def _clave(self, convenio: str, documento: str) -> str:
        """La clave con que está guardada la fila. Al rehacer el índice cambia lo de entre paréntesis
        («Acta de Fiel Cumplimiento (USD 3.254,69)»): sigue siendo la misma fila si es la ÚNICA con ese
        nombre, y su decisión no se pierde."""
        k = claveFila(documento)
        filas = self.datos["filas"].get(claveConvenio(convenio), {})
        base = claveBase(documento)
        indice = self._indice.get(claveConvenio(convenio), [])
        if k in filas or not base or sum(claveBase(d) == base for d in indice) != 1:
            return k
        iguales = [x for x, f in filas.items() if claveBase(f.get("documento") or "") == base]
        return iguales[0] if len(iguales) == 1 else k

    def hayDecisiones(self, convenio: str) -> bool:
        return bool(self.datos["filas"].get(claveConvenio(convenio)))

    def alias(self) -> dict[str, list[str]]:
        return self.datos["alias"]

    @staticmethod
    def _mismo(reg: dict | None, p: Path, huella: Callable[[Path], str]) -> bool:
        """¿Es ese archivo? Por su contenido (tamaño + huella) o, si el contenido cambió, por
        dónde está: el programa guarda el texto del OCR DENTRO del PDF escaneado (OCR una sola
        vez), así que después de decidir el archivo ya no pesa lo mismo ni tiene la misma
        huella, pero sigue siendo el mismo documento (falla real de David 2026-12-17: «Aplicar
        mis decisiones» no cambiaba los amarillos)."""
        if not reg:
            return False
        try:
            if p.stat().st_size == reg.get("tam") and huella(p) == reg.get("huella"):
                return True
        except OSError:
            return False
        ruta = str(reg.get("ruta") or "")
        if not ruta:
            return False
        if _mismaRuta(Path(ruta), p):
            return True
        # hojas unidas de dos archivos: PDF temporal nuevo en cada entrega, con el nombre del
        # original
        return (Path(ruta).parent.name.startswith(TEMP_UNIR) and p.parent.name.startswith(TEMP_UNIR)
                and Path(ruta).name.lower() == p.name.lower())

    def esConfirmado(self, convenio: str, documento: str, p: Path, huella) -> bool:
        f = self.fila(convenio, documento)
        return bool(f) and self._mismo(f.get(SI), p, huella)

    def esRechazado(self, convenio: str, documento: str, p: Path, huella) -> bool:
        f = self.fila(convenio, documento)
        return bool(f) and any(self._mismo(r, p, huella) for r in f.get(NO, []))

    def elegido(self, convenio: str, documento: str) -> dict | None:
        f = self.fila(convenio, documento)
        return f.get(USAR) if f else None

    def ubicarPartes(self, convenio: str, documento: str, archivos: list[Path], huella) -> list[Path]:
        """Los otros archivos que David sumó a la fila (documento partido), en su orden."""
        halladas = [self._ubicar(r, archivos, huella)
                    for r in (self.fila(convenio, documento) or {}).get(PARTES, [])]
        return [p for p in halladas if p is not None]

    def ubicarElegido(self, convenio: str, documento: str, archivos: list[Path],
                      huella) -> Path | None:
        """El archivo elegido entre los que se revisan (aunque haya cambiado de nombre o de
        carpeta); si no está entre ellos pero sigue en su ruta, esa ruta."""
        return self._ubicar(self.elegido(convenio, documento), archivos, huella)

    def _ubicar(self, reg: dict | None, archivos: list[Path], huella) -> Path | None:
        if not reg:
            return None
        por_nombre = [p for p in archivos if p.name.lower() == str(reg.get("nombre", "")).lower()]
        for p in por_nombre + [p for p in archivos if p not in por_nombre]:
            if self._mismo(reg, p, huella):
                return p
        r = Path(reg.get("ruta", ""))
        if reg.get("ruta") and r.is_file() and self._mismo(reg, r, huella):
            return r
        return None

    # ---------------------------------------------------------------- decidir
    def decidir(self, convenio: str, documento: str, accion: str, archivo: Path,
                huella: str, codigos_fila: list[str] = ()) -> None:
        """Anota lo que decidió David para esa fila y ese archivo."""
        archivo = Path(archivo)
        reg = {"nombre": archivo.name, "ruta": str(archivo), "tam": archivo.stat().st_size,
               "huella": huella, "fecha": date.today().isoformat()}
        filas = self.datos["filas"].setdefault(claveConvenio(convenio), {})
        f = filas.setdefault(self._clave(convenio, documento), {"documento": documento})
        mismo = (lambda r: bool(r) and r.get("huella") == huella)
        if accion == SI:
            f[SI] = reg
            f[NO] = [r for r in f.get(NO, []) if not mismo(r)]
        elif accion == NO:
            f[NO] = [r for r in f.get(NO, []) if not mismo(r)] + [reg]
            for k in (SI, USAR):
                if mismo(f.get(k)):
                    f.pop(k)
            f[PARTES] = [r for r in f.get(PARTES, []) if not mismo(r)]
            if not f.get(USAR) and f[PARTES]:
                f[USAR] = f[PARTES].pop(0)
        elif accion == PARTE:
            if not f.get(USAR):
                f[USAR] = reg
            elif not mismo(f[USAR]):
                f[PARTES] = [r for r in f.get(PARTES, []) if not mismo(r)] + [reg]
            f[NO] = [r for r in f.get(NO, []) if not mismo(r)]
        elif accion == USAR:
            f[USAR] = reg
            f.pop(PARTES, None)
            f[NO] = [r for r in f.get(NO, []) if not mismo(r)]
            self._aprenderAlias(codigos_fila, archivo.name)
        else:
            raise ValueError(accion)
        for k in (NO, PARTES):
            if not f.get(k):
                f.pop(k, None)

    def filasAgregadas(self, convenio: str) -> list[dict]:
        """[{"documento", "fecha", "agregada"}] filas que David agregó a mano para ese convenio."""
        return list(self.datos.get(EXTRAS, {}).get(claveConvenio(convenio), []))

    def agregarFila(self, convenio: str, documento: str, fecha: str, archivo: Path, huella: str) -> None:
        """«Agregar documento»: una fila que el programa no detectó, con su archivo. Se conserva al
        «Actualizar carpeta de entrega» (salida/entrega.crearEntrega la suma al índice)."""
        documento = " ".join((documento or "").split())
        lista = self.datos.setdefault(EXTRAS, {}).setdefault(claveConvenio(convenio), [])
        if claveFila(documento) not in [claveFila(x.get("documento", "")) for x in lista]:
            lista.append({"documento": documento, "fecha": (fecha or "").strip(),
                          "agregada": date.today().isoformat()})
        self.decidir(convenio, documento, USAR, archivo, huella)

    def noAplica(self, convenio: str, documento: str) -> dict | None:
        """{"fecha", "observacion"} si David marcó la fila «No aplica»; None si no."""
        return (self.fila(convenio, documento) or {}).get(NO_APLICA)

    def marcarNoAplica(self, convenio: str, documento: str, observacion: str = "") -> None:
        """«No aplica»: la fila no se busca ni cuenta como faltante; se guarda su observación."""
        filas = self.datos["filas"].setdefault(claveConvenio(convenio), {})
        f = filas.setdefault(self._clave(convenio, documento), {"documento": documento})
        f[NO_APLICA] = {"fecha": date.today().isoformat(), "observacion": (observacion or "").strip()}

    def quitarNoAplica(self, convenio: str, documento: str) -> None:
        f = self.fila(convenio, documento)
        if f is not None:
            f.pop(NO_APLICA, None)
            if set(f) <= {"documento"}:
                self.olvidar(convenio, documento)

    def olvidar(self, convenio: str, documento: str) -> None:
        self.datos["filas"].get(claveConvenio(convenio), {}).pop(self._clave(convenio, documento), None)

    def _aprenderAlias(self, codigos_fila: list[str], nombre: str) -> None:
        """El índice dice un número y el archivo elegido lleva otro: se recuerda la pareja."""
        del_archivo = _codigosNombre(nombre)
        for k in codigos_fila or []:
            if not k or any(k in c or c in k for c in del_archivo):
                continue        # el archivo ya lleva ese número: no hay nada que aprender
            lista = self.datos["alias"].setdefault(k, [])
            for c in del_archivo:
                if c not in lista and re.search(r"\d", c):
                    lista.append(c)
            if not lista:
                self.datos["alias"].pop(k, None)

    # ------------------------------------------------------------------ texto
    def texto(self, convenio: str, documento: str) -> str:
        """Lo decidido, en palabras, para la vista previa."""
        f = self.fila(convenio, documento)
        if not f:
            return ""
        partes = []
        if f.get(USAR):
            partes.append(f"Elegiste «{f[USAR]['nombre']}» ({f[USAR]['fecha']}).")
        if f.get(PARTES):
            partes.append("Y además: " + ", ".join(f"«{r['nombre']}»" for r in f[PARTES]) + ".")
        if f.get(SI):
            partes.append(f"Confirmaste «{f[SI]['nombre']}» ({f[SI]['fecha']}).")
        if f.get(NO):
            partes.append("No es: " + ", ".join(f"«{r['nombre']}»" for r in f[NO]) + ".")
        if f.get(NO_APLICA):
            na = f[NO_APLICA]
            partes.append(f"Marcaste «No aplica» ({na['fecha']})"
                          + (f": {na['observacion']}." if na.get("observacion") else "."))
        return " ".join(partes)

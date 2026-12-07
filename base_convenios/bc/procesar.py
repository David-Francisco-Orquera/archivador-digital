"""Lee un archivo de convenio y devuelve su fila para la base de datos."""
from __future__ import annotations

from pathlib import Path

from . import campos, lectura

VERSION_LECTOR = 2  # subir si cambia la forma de leer (así se vuelven a leer los archivos guardados)


def _hay(r: campos.Resultado) -> bool:
    v = r.valores
    return bool(v["numero"] and v["tramo"] and v["parroquia"])


def procesar(ruta: str | Path) -> dict:
    ruta = Path(ruta)
    doc = lectura.leer(ruta)
    if doc.error:
        r = campos.Resultado()
        for c in campos.OBLIGATORIOS:
            r.marcar(c, "no se pudo leer el archivo")
        r.notas.append(doc.error)
        return {"archivo": str(ruta), "tipo": doc.tipo or ruta.suffix.upper().strip("."), **r.a_dict()}
    try:
        if doc.tipo.startswith("Word"):
            texto = doc.todo()
            r = campos.extraer(texto, texto, ruta.name)
        else:
            # primero las 2 primeras hojas y las 3 últimas; si falta algo, unas cuantas más
            r = None
            for ini, fin in ((2, 3), (5, 6)):
                r2 = campos.extraer(doc.inicio(ini), doc.final(fin), ruta.name)
                if r is None or len(r2.revisar) < len(r.revisar):
                    r = r2
                if _hay(r) and "persona" not in r.revisar:
                    break
                if doc.total_hojas <= ini + fin - 2:
                    break
        # beneficiarios: la tabla de frentistas está en las hojas del medio, así que se lee todo el convenio
        campos.contar_beneficiarios(doc.todo(), r, ocr=bool(doc.ocr_hojas))
        if doc.ocr_hojas:
            r.notas.append(f"leído de escaneado (OCR, hojas {', '.join(map(str, sorted(doc.ocr_hojas)))}): "
                           "revise la ortografía de los nombres")
    except Exception as e:  # noqa: BLE001
        r = campos.Resultado()
        for c in campos.OBLIGATORIOS:
            r.marcar(c, "error al leer")
        r.notas.append(f"error al leer: {e}")
    finally:
        doc.cerrar()
    return {"archivo": str(ruta), "tipo": doc.tipo, **r.a_dict()}

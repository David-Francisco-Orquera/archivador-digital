"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python asistente_actores/empaquetar.py"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import EXE, NOMBRE, ULTIMO_DIA, VERSION  # noqa: E402
from piezas.empaquetar import Paquete, armar  # noqa: E402

DESCARGAS = "David-Francisco-Orquera/descargas"
ETIQUETA = "asistente-actores"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable) - SIGM GAD Ibarra

USO
1. Cierre el Excel.
2. Doble clic en {EXE}.exe (no instala nada; ya no hace falta INSTALAR.bat ni la carpeta python).
3. "Elegir Excel..." (por ejemplo ActualizarActores_diciembre.xlsx) y elija la pestaña:
   - DireccionSD: personas sin dirección. La columna "Busqueda" se usa como pista para el mapa
     (aparece resaltada en el panel azul y es la primera búsqueda).
   - DireccionMunicipio: igual que antes.
4. "Abrir el SIGM y empezar". Se abre Edge: inicie sesión y entre a
   Participación Ciudadana > Elecciones Barriales. Aparece el panel azul.
5. Revise el punto en el mapa, elija el barrio y presione USTED Guardar/Actualizar.
   El asistente escribe en ESA pestaña: Longitud, Latitud, Barrio y OK (columnas nuevas al final).
   Los que tienen OK no se vuelven a mostrar. Si cierra, retoma donde iba (cada pestaña por separado).

DONDE QUEDA SU TRABAJO
Documentos\\{NOMBRE}: RESPALDOS (copia del Excel cada vez que empieza), REGISTROS, REPORTES y
RESERVADOS (ponga ahí el Excel de una compañera para no tocar sus personas).

SEGURIDAD
- Nunca presiona Guardar/Actualizar ni Eliminar. Si guarda con la coordenada por defecto NO marca OK.

ACTUALIZAR
Se actualiza solo al abrir (si hay internet). También: doble clic en actualizar.bat.
Funciona hasta el {ULTIMO_DIA}.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "AsistenteActores.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False, recoger_datos=[],
                  incluir_modulos=["playwright.sync_api", "pymupdf"],
                  datos=[(AQUI / "MAPAS", "MAPAS"), (AQUI / "app" / "panel.js", "app")],
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))

"""Arma la carpeta portable (sin consola, con actualizador).  Uso: python <carpeta>/empaquetar.py"""
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
sys.path.insert(0, str(AQUI))
for arriba in (AQUI.parent, AQUI.parent.parent):
    if (arriba / "biblioteca" / "piezas").is_dir():
        sys.path.insert(0, str(arriba / "biblioteca"))
        break

from app import EXE, NOMBRE, VERSION  # noqa: E402
from piezas.empaquetar import Paquete, armar  # noqa: E402

# Repo PRIVADO solo de descargas; el programa lleva una llave de solo lectura (secreto DESCARGAS_LECTURA,
# la pone GitHub al armar). Cambiar ETIQUETA por programa.
DESCARGAS = "David-Francisco-Orquera/descargas"
ETIQUETA = "buscador-sitios"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Primero explore el sitio con el EXPLORADOR DE SITIOS (por ejemplo el link de consulta de documentos
   del Municipio). Este programa NO recorre sitios: busca en lo que el Explorador ya bajó
   (Documentos\\Explorador de sitios).
2. Doble clic en {EXE}.exe (no instala nada). Elija el sitio y dónde buscar (ej. "Búsqueda de Convenios").
3. Escriba lo que recuerde: número, barrio, calle, quién firmó. Encuentra aunque esté escrito distinto:
   «161 dpcyg 2025» = «Nº 161-DPCYG-2025», «033» = «33», sin tildes, palabras a medias o con una letra
   cambiada, en cualquier orden. Salen del más parecido al menos parecido.
4. Doble clic en un resultado: abre el PDF si el Explorador lo bajó. Si no lo bajó, le ofrece pedir
   SOLO ese al sitio (con internet) y lo guarda en Documentos\\{NOMBRE}.
5. "Ver ficha", "Copiar resultados (para pegar a Claude)" y "Guardar en Excel".

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "BuscadorSitios.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))

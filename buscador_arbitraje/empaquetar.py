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
ETIQUETA = "buscador-arbitraje"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Doble clic en {EXE}.exe (no instala nada).
2. Escriba el monto total a repartir y la ganancia mínima, y pulse "Buscar arbitrajes".
3. La tabla muestra los partidos que están en dos o más casas y cuyas cuotas, sumadas, dejan
   ganancia pase lo que pase, con cuánto poner en cada casa. "Inversión y retorno" dice cuánto
   invierte en total y, según el resultado, cuánto cobra y cuánto gana. "Guardar Excel" los guarda.
   "Abrir casas de la apuesta" (o doble clic en la fila) abre las páginas de esas casas en su
   navegador para que USTED haga la apuesta con su cuenta: el programa nunca apuesta.
   Busca fútbol y también otros deportes (baloncesto, tenis y los que muestre cada casa).
   Marque "Buscar solo cada ... min" y el programa vuelve a buscar solo: cuando aparece una surebet
   que no estaba en la búsqueda anterior, suena, la ventana parpadea en la barra de tareas y la
   fila sale en negrita con la palabra NUEVA.
4. "Cuotas a mano..." abre la carpeta para poner cuotas copiadas en .csv (hay un ejemplo).
5. "Casas..." abre casas.json, donde se ve qué casas se leen.

NAVEGADOR
- Bet593, Ecuabet, Sportbet, Latribet, Doradobet, Forbet y 1xBet Ecuador se abren una por una en un navegador dentro del programa (más lento).
- Los anuncios, promociones y ventanas emergentes se cierran solos; en cookies elige lo mínimo.
- Si una casa pide confirmar su edad o aceptar términos, se abre una ventana para que USTED lo
  confirme (el programa no lo hace por usted). "Saltar esta casa" la deja fuera.
- Si una casa pide "no soy un robot", el programa no lo intenta y la salta.
- Si la página no carga cuotas, abre una vez su sección de Fútbol o Deportes.
- Bet593 y Ecuabet usan la plataforma Altenar: el programa entiende sus cuotas directamente.
  Ecuabet sin cuenta solo muestra sus partidos destacados, así que de ella salen pocos.
- Sportbet manda sus datos cifrados: el programa lee las cuotas que se ven en su pantalla.
- Betano bloquea a los programas, Betcris pide cuenta, Novibet cerró en Ecuador y Coolbet está fuera de servicio: no se leen.
- Latribet, Doradobet y Forbet usan Altenar como Bet593; 1xBet manda su lista de fútbol en un formato propio.
- Las casas sin lector propio se leen con un "lector general". Esos arbitrajes salen marcados
  en Revisar: confirme el partido y la cuota en la casa antes de apostar.
- Lo que carga cada casa queda en Documentos\{NOMBRE}\respuestas\<casa> navegador.json.
  Si la casa sale "Sin lector aún", mande ese archivo para hacerle su lector.
- Si una casa sale "No abrió", su red puede estar bloqueando las páginas de apuestas.

AVISOS
- Solo muestra resultados: no apuesta ni entra a ninguna cuenta.
- Las cuotas cambian en segundos: confirme cada cuota en la casa antes de apostar.
- Las casas suelen limitar o cerrar cuentas que hacen arbitraje, y los términos de algunas
  prohíben leer sus cuotas con programas.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "BuscadorArbitraje.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  permitir=["PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets"],   # lector con navegador
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))

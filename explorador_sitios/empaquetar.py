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
ETIQUETA = "explorador-sitios"

LEEME = f"""{NOMBRE.upper()} {VERSION} (portable)

USO
1. Doble clic en {EXE}.exe (no instala nada).
2. Pestaña 1: escriba la dirección del sitio. Si pide clave, marque "Inicio de sesión" y ponga la
   dirección de la página donde se escribe la clave, su usuario y su clave.
3. "Explorar desde cero". Puede "Detener" y otro día "Continuar donde quedó".
4. Todo queda en Documentos\\{NOMBRE}\\<sitio>:
   - paginas\\ y documentos\\ (copias guardadas)
   - MAPA_DEL_SITIO.xlsx (todo lo encontrado; en amarillo lo que no se pudo bajar)
   - PARA_CLAUDE_mapa.md (resumen corto del sitio para pasarle a Claude)
5. Pestaña 2: busque palabras en todo lo guardado (sin importar tildes).
6. Pestaña 2, botón "Revisar lo guardado": revisa lo ya bajado SIN volver a recorrer el sitio
   (pantallas de entrada guardadas por error, vacías, repetidas, sin lista de campos, lo que falta del
   menú). Deja REVISION_LO_GUARDADO.xlsx y, si quiere, deja en la lista SOLO lo malo para
   "Continuar donde quedó".

CONVENIOS Y DOCUMENTOS LEGALES DE IBARRA (pestaña 3)
- Elija Convenios (o Contratos, Ordenanzas... o Todos) y escriba lo que recuerde: número, barrio, calle,
  quién firmó. Encuentra aunque esté escrito distinto: «161 dpcyg 2025» = «Nº 161-DPCYG-2025»,
  «033» = «33», sin tildes, palabras a medias o con una letra cambiada, en cualquier orden.
- La primera vez baja SOLO la lista de títulos del sitio del Municipio (unos segundos); se renueva sola
  cada 3 días o con «Actualizar lista del sitio». No baja todos los PDF.
- Doble clic en un resultado: abre su ficha y baja SOLO ese PDF a
  Documentos\{NOMBRE}\Documentos legales Ibarra\<tipo>.

MODO NAVEGADOR (para sitios con menús de JavaScript, como SmartGob)
- Marque "Modo navegador". El programa abre el sitio con un navegador interno (sin mostrarlo), despliega
  los menús, hace clic en menús, pestañas y enlaces, y guarda lo que aparece.
- Con "Mostrar el navegador" ve por dónde va. Si no puede entrar solo (o el sitio pide entrar de nuevo
  y falla), se abre una ventana: entre usted y pulse "Ya entré"; el recorrido sigue.
- Deja navegador_diagnostico.txt en la carpeta del sitio (qué menús vio y en cuáles hizo clic).
- Puede usar Brave, Chrome o Edge (se ve todo lo que hace).
- Anota los cuadros para llenar, botones y tablas de cada pantalla (hoja "Campos y botones" del Excel).
- En tablas largas solo mira la página 2 y las 2 primeras filas (no las miles de páginas).
- Si una pantalla pide la clave, la pone ahí mismo; si una parte del sitio no deja entrar, la anota y no insiste.
- Botones Ver/Buscar/Descargar: los usa. Editar/Iniciar/Nuevo/Siguiente: le PREGUNTA antes.
- NUNCA pulsa Cerrar sesión, Eliminar, Guardar, Enviar, Aprobar, Firmar, Continuar, ni los Sí/No de avisos.

SEGURIDAD
- Solo LEE el sitio. Nunca abre enlaces de Cerrar sesión, Eliminar, Borrar o Editar.
- Lo que su cuenta no puede ver se anota y se sigue: no fuerza nada.
- La clave se guarda solo en esta PC, cifrada con su cuenta de Windows.
- Los sitios armados con JavaScript (botones sin dirección) se ven incompletos: quedan anotados.

ACTUALIZAR
Doble clic en actualizar.bat (o menú Ayuda > Buscar actualización). Baja la versión nueva, cierra
el programa, cambia los archivos y lo vuelve a abrir. Sus datos (Documentos\\{NOMBRE}) no se tocan.
"""

if __name__ == "__main__":
    armar(Paquete(nombre=EXE, script=AQUI / "ExploradorSitios.pyw", carpeta=AQUI, version=VERSION, titulo=NOMBRE,
                  leeme=LEEME, con_tesseract=False, usa_office=False,
                  permitir=["PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets"],   # modo navegador
                  actualizacion={"repo": DESCARGAS, "etiqueta": ETIQUETA}))

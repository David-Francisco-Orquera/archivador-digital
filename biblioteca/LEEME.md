# Biblioteca de piezas probadas

Código que ya funciona en los programas de David, guardado UNA vez y listo para usar de nuevo.
Cada pieza es código fijo y probado (proceso determinista): un programa nuevo la importa tal cual,
no se vuelve a escribir. Si una pieza necesita un cambio, se mejora AQUÍ, se prueba, y todos los
programas nuevos reciben la mejora.

- Código: `biblioteca/piezas/` (se importa como `from piezas import ...`)
- Programa modelo para empezar uno nuevo: `biblioteca/plantilla_programa/`
- Actualizador de doble clic: `biblioteca/actualizador/`
- Pruebas: `python -m pytest biblioteca/pruebas -q` (también corren solas en GitHub, en Windows)

Los programas que ya existen NO se tocaron: estas piezas son copias. Ellos siguen usando su propio
código hasta que se decida pasarlos a la biblioteca.

## 1. Piezas listas para usar (`biblioteca/piezas/`)

| Pieza | Qué hace | Salió de | Lo usan hoy |
|---|---|---|---|
| `rutas.py` | Carpeta del programa (con o sin .exe), archivos empaquetados, carpeta Documentos real (aunque esté en OneDrive), carpeta de trabajo `Documentos\<Programa>` que no se pierde al actualizar, nombre de archivo seguro, log | Generador de convenios, Base de convenios | todos (cada uno con su copia) |
| `sin_consola.py` | Ejecuta otros programas (Tesseract, LibreOffice, PowerShell) **sin ventana negra**, y los deja anotados para cerrarlos; `abrir(..., visible=True)` para un navegador que la persona tiene que ver | Base de convenios | Base de convenios, Generador |
| `cierre.py` | Cierre **de verdad**: para hilos, termina procesos hijos, cierra Word/Excel abiertos por el programa, suelta archivos; `salida_final()` garantiza que el .exe no queda en segundo plano | regla de David 2026-11-20 (nuevo) | — (programas nuevos) |
| `ocr.py` | OCR en español con Tesseract portable: imagen, página de PDF, o palabras con posición (para tablas); si Tesseract falla deja el porqué en `ocr.ULTIMO_ERROR` | Base de convenios | Base de convenios, Archivador, Generador (memorando) |
| `office.py` | Word/Excel por COM sin mostrarlos y sin dejarlos abiertos; Word→PDF, .doc→.docx y .xls→.xlsx (Word/Excel o LibreOffice), contar páginas, recalcular un .xlsx editado con openpyxl (Excel o LibreOffice) | Generador de convenios, Base de convenios | Generador, Base de convenios, Matriz PP |
| `leer_documentos.py` | Texto de Word (tablas, cuadros de texto, encabezado), PDF con texto y PDF escaneado (OCR solo en las hojas que se piden); buscar archivos en carpetas | Base de convenios | Base de convenios |
| `plantilla_word.py` | Llenar plantillas Word con `{{CAMPO}}` (aunque Word parta el campo), avisar campos sin llenar, juntar varios Word en uno para imprimir | Generador de invitaciones | Invitaciones |
| `excel.py` | Excel con el formato de la casa (encabezado azul, filtros, fila fija, celdas amarillas = revisar, azules = corregido) y leer tablas con títulos arriba | Base de convenios, Registro de Personas | Base de convenios, Registro, Invitaciones |
| `excel_filas.py` | Quitar filas de una hoja **sin romper el libro** (como Excel): corre fórmulas de todo el libro (los SUM se achican, lo quitado queda #REF!), nombres definidos, celdas combinadas, altos de fila, filtro y validaciones | Matriz PP 3.26 (Excel 3) | Matriz PP |
| `scriptcase.py` (+ `scriptcase_prueba.py`) | Sitios hechos con ScriptCase (buscador + tabla larga + ficha + PDF, como los documentos legales del Municipio de Ibarra): reconocer la pantalla, recorrer TODAS las filas (1000 por pedido, con el Referer que exige), abrir la ficha y bajar el PDF de una fila; copia ficticia del sitio para pruebas | Explorador de sitios 3.5 (2026-12-10) | Explorador de sitios, Buscador de sitios, Matriz PP 3.37 (convenios sin tocar el formulario) |
| `busqueda_tolerante.py` | Buscar un registro aunque se escriba distinto: tildes, «Nº», guiones, ceros a la izquierda, número pegado a letras, palabras a medias, juntas o separadas, plural/singular, mal escritas (1-2 letras) o como suenan (Karanki = Caranqui), siglas (GAD ↔ Gobierno Autónomo Descentralizado), fechas («marzo 2021», «12/03/2021»); las palabras raras pesan más; si falta una palabra igual muestra lo más parecido. 16.000 filas: índice ~2 s, búsqueda <0,2 s | Buscador de convenios de Ibarra (2026-12-10) | Buscador de sitios |
| `textos.py` | Cédula de Ecuador (dígito verificador), celular, comparar sin tildes, nombres parecidos, parroquias de Ibarra, barrios, fecha larga en español, Señor./Señora., unir calles | Registro de Personas, Invitaciones | Registro, Invitaciones |
| `letras.py` | Números y dólares en letras (léxico del convenio), formato 397.850,74, fecha de comparecencia | Generador de convenios | Generador |
| `licencia.py` | Bloqueo por días con clave (30 días libres por PC, luego clave; la clave nunca se guarda, solo su huella) | Generador de convenios | Generador |
| `caducidad.py` | Fecha de caducidad: funciona hasta un último día fijo y después no abre (SIN avisos previos, David 2026-12-03; se cierra solo si queda abierto, detecta reloj atrasado y archivo editado). `actualizar.bat` sigue funcionando | regla de David 2026-11-30 (nuevo) | — (programas nuevos por la plantilla; los existentes al sacar su versión nueva) |
| `diagnostico.py` | Autoprueba del .exe con datos ficticios → `logs\diagnostico.txt`; GitHub no publica si falla | todos | todos |
| `ventana_qt.py` | Ventana tipo PySide6: trabajo en segundo plano con barra de progreso, avisos, menú Ayuda (carpeta, diagnóstico, buscar actualización), pedir clave, `arrancar()` con cierre completo | Base de convenios, Invitaciones | — (programas nuevos) |
| `tema_qt.py` | Tema claro / oscuro para ventanas PySide6 (Fusion): una paleta para todo lo que dibuja Qt (menús, avisos, tablas) y los mismos colores (`COLORES`) para hojas de estilo propias; `inicial()` toma el guardado o el de Windows, `aplicar()`, `otro()` | Matriz PP 3.2 | Matriz PP |
| `cdp.py` | Abrir Brave / Chrome / Edge **visible** con perfil propio (la sesión del sitio queda guardada) y manejarlo desde Python sin instalar nada (DevTools): ir a páginas, correr JavaScript, elegir carpeta de descargas, ver las respuestas del sitio, ver y cerrar pestañas nuevas que abra el sitio (`pestanas`, `cerrar_pestana`), cerrar con su árbol de procesos | Explorador de sitios (SmartGob) | Explorador de sitios, Matriz PP 3.4 (pestañas: 3.22) |
| `firefox.py` | Abrir **Firefox** visible con perfil propio y manejarlo desde Python sin instalar nada (WebDriver BiDi, sin geckodriver): ir a páginas, ver pestañas y ventanas que abre el sitio (`contextos`), correr JavaScript con promesas (`evaluar`), cerrar con su árbol de procesos. `PestanaFirefox` tiene la misma forma que `cdp.Pestana.evaluar`. Para sitios que solo andan en Firefox (Quipux) | Matriz PP 3.39 (Quipux) | Matriz PP 3.39 |
| `credenciales.py` | Usuario y clave de cada sitio guardados **solo en esta PC**, cifrados con la cuenta de Windows (DPAPI); la clave nunca queda sin cifrar ni sale de la PC | Explorador de sitios | Explorador de sitios, Matriz PP 3.4 |
| `actualizacion.py` + `actualizador/` | Al abrir, revisa si hay versión nueva y se actualiza sola (`actualizar_al_abrir`, ya en `ventana_qt.arrancar`; sin internet o sin versión nueva sigue al instante; si falla reabre lo de antes sin carteles y no insiste ese día, David 2026-12-03). También con doble clic (`actualizar.bat`) o desde el menú: baja el zip, cierra el programa y sus hijos, espera que se suelten los archivos, reintenta, y si algo falla deja todo como estaba; nunca toca `datos` | regla de David 2026-11-20 (nuevo) | — (programas nuevos) |
| `empaquetar.py` | Arma la carpeta portable con PyInstaller **sin consola**, con Tesseract si hace falta, LEEME, version.txt y el actualizador | todos los empaquetar.py | — (programas nuevos) |

`biblioteca/herramientas/huella_clave.py`: genera la sal y la huella de una clave nueva para `licencia.py`.

## 2. Ya hecho dentro de un programa (copiar de ahí si se necesita)

Son piezas más especializadas que no se pasaron a la biblioteca, pero ya están resueltas:

| Necesidad | Dónde está |
|---|---|
| Encontrar archivos repetidos por contenido (tamaño → trozo → SHA-256), cuarentena con registro para devolver, Papelera | `herramientas/repetidos_motor.py` |
| Mismo documento guardado distinto (texto ≥80 % igual, sin confundir oficios de la misma plantilla) | `herramientas/repetidos_contenido.py` |
| Buscar en carpetas el archivo de cada renglón de un índice (por nombre y por lo que dice el PDF) | `herramientas/buscador_motor.py` |
| Tipo, número y fecha de oficios/actas escaneados (formato Quipux, con nivel de confianza) | `extraccion/metadatos.py` |
| Enderezar páginas escaneadas (giro OSD, inclinación, ruido, binarizado) | `ocr/preprocesado.py` |
| Leer filas resaltadas con marcador en un memorando (foto o PDF) | `generador_convenios/conv/memorando.py` |
| Tablas que vienen como imagen (EMF exacto o PNG con OCR) | `generador_convenios/conv/frentistas.py` |
| Firmas siempre en página impar y hoja anterior llena (medir con Word / LibreOffice / cálculo propio) | `generador_convenios/conv/hojas.py`, `paginado.py` |
| Pantalla web local en Edge (sin internet) que se apaga sola al cerrarla | `generador_convenios/conv/servidor.py` + `web/` |
| Varias personas con copias por USB que se fusionan sin duplicar | `registro_personas/rp/compartir.py` |
| Hojas de asistencia escaneadas: recortar filas, casillas marcadas, dígitos a mano | `registro_personas/rp/hojas.py`, `digitos.py` |
| Leer convenios (número, parroquia, barrio, calle, quien suscribe) | `base_convenios/bc/campos.py` |
| Buscador y Quitar repetidos en tkinter con Python portable (sin instalar nada) | `/mnt/project-files/buscador_indice/codigo_fuente`, `quitar_repetidos/codigo_fuente` |

Si uno de estos se vuelve a necesitar en un segundo programa, se pasa a `piezas/` con sus pruebas.

## 3. Cómo empezar un programa nuevo

1. Copiar `biblioteca/plantilla_programa/` a una carpeta nueva en la raíz del repo (p. ej. `generador_oficios/`).
2. Cambiar `NOMBRE`, `EXE` y `VERSION` en `app/__init__.py` (y revisar `ULTIMO_DIA`: hoy `2026-12-30`), el nombre del `.pyw`, y `ETIQUETA` en `empaquetar.py`.
3. Poner la lógica propia en `app/nucleo.py` (sin ventana, para poder probarla) y la pantalla en `app/ventana.py`.
   Todo lo común se toma de `piezas/`: no se reescribe.
4. Pruebas con datos FICTICIOS en `pruebas/`; el diagnóstico también usa datos ficticios.
5. Copiar `plantilla_programa/workflow_armar.yml` a `.github/workflows/armar-<programa>.yml` y cambiar CARPETA, EXE, ETIQUETA.
6. Al unir a `main`, GitHub arma el zip en Windows, lo prueba (pytest + diagnóstico del .exe + que no quede abierto) y lo publica.

## 4. Reglas que estas piezas ya cumplen

- Nunca ventanas negras de consola (PyInstaller `--noconsole`, todo subprocess por `sin_consola`).
- El programa se cierra de verdad (`cierre` + `ventana_qt.VentanaBase` + `arrancar`).
- Los datos del usuario van en `Documentos\<Programa>`, nunca dentro de la carpeta del programa.
- Actualizador de doble clic que no deja la instalación a medias.
- Ningún dato inventado: lo que no se encuentra queda vacío y amarillo para revisar.
- Las pruebas y el diagnóstico usan datos ficticios, nunca documentos reales.
- Todo programa nuevo trae fecha de caducidad (`ULTIMO_DIA` en `app/__init__.py`, hoy `2026-12-30`).
- Los programas que ya existían reciben la caducidad SOLO cuando se saca una versión nueva de ellos:
  copiar `piezas/caducidad.py` a su paquete y al inicio de su `main()` (después de `--diagnostico`)
  `detener_si_vencio(Caducidad(NOMBRE, "2026-12-30"))`. Si no se actualizan, quedan como están.
- La caducidad NO avisa antes: el programa funciona normal hasta el último día y al día siguiente no abre.
- Todo programa con actualizador revisa al abrir si hay versión nueva y se actualiza solo
  (`ventana_qt.arrancar` lo hace; en otros, `actualizacion.actualizar_al_abrir()` al inicio de `main()`,
  antes de la caducidad). Sin internet sigue con la versión que tiene.
- Nunca se pone en DAVHID.

## Descargas y actualización (repositorio PRIVADO)

Los zips de los programas nuevos se publican en un repositorio PRIVADO solo de descargas
(`David-Francisco-Orquera/descargas`; el código sigue en este repo). Cada programa lleva dentro una
llave de SOLO LECTURA de ese repositorio, así `actualizar.bat` baja la versión nueva sin pedir
contraseña. La llave no sirve para ver el código ni para cambiar nada; si alguien la saca, se crea
otra y se arma de nuevo.

Secretos en este repo (Settings > Secrets and variables > Actions):
- `DESCARGAS_TOKEN`: llave con permiso de escribir en `descargas` (GitHub la usa para publicar).
- `DESCARGAS_LECTURA`: llave de solo lectura de `descargas` (va dentro de cada programa).
La publicación en `descargas` se llama exactamente como la versión ("1.3"): así el programa sabe si hay una nueva.
Si una llave vence, el programa sigue funcionando pero deja de encontrar actualizaciones: crear otra,
cambiar el secreto y volver a armar.

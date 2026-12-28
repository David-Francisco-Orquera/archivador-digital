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
| `sin_consola.py` | Ejecuta otros programas (Tesseract, LibreOffice, PowerShell) **sin ventana negra**, y los deja anotados para cerrarlos | Base de convenios | Base de convenios, Generador |
| `cierre.py` | Cierre **de verdad**: para hilos, termina procesos hijos, cierra Word/Excel abiertos por el programa, suelta archivos; `salida_final()` garantiza que el .exe no queda en segundo plano | regla de David 2026-11-20 (nuevo) | — (programas nuevos) |
| `ocr.py` | OCR en español con Tesseract portable: imagen, página de PDF, o palabras con posición (para tablas) | Base de convenios | Base de convenios, Archivador, Generador (memorando) |
| `office.py` | Word/Excel por COM sin mostrarlos y sin dejarlos abiertos; Word→PDF, .doc→.docx (Word o LibreOffice), contar páginas | Generador de convenios, Base de convenios | Generador, Base de convenios |
| `leer_documentos.py` | Texto de Word (tablas, cuadros de texto, encabezado), PDF con texto y PDF escaneado (OCR solo en las hojas que se piden); buscar archivos en carpetas | Base de convenios | Base de convenios |
| `plantilla_word.py` | Llenar plantillas Word con `{{CAMPO}}` (aunque Word parta el campo), avisar campos sin llenar, juntar varios Word en uno para imprimir | Generador de invitaciones | Invitaciones |
| `excel.py` | Excel con el formato de la casa (encabezado azul, filtros, fila fija, celdas amarillas = revisar, azules = corregido) y leer tablas con títulos arriba | Base de convenios, Registro de Personas | Base de convenios, Registro, Invitaciones |
| `textos.py` | Cédula de Ecuador (dígito verificador), celular, comparar sin tildes, nombres parecidos, parroquias de Ibarra, barrios, fecha larga en español, Señor./Señora., unir calles | Registro de Personas, Invitaciones | Registro, Invitaciones |
| `letras.py` | Números y dólares en letras (léxico del convenio), formato 397.850,74, fecha de comparecencia | Generador de convenios | Generador |
| `licencia.py` | Bloqueo por días con clave (30 días libres por PC, luego clave; la clave nunca se guarda, solo su huella) | Generador de convenios | Generador |
| `caducidad.py` | Fecha de caducidad: funciona hasta un último día fijo y después no abre (SIN avisos previos, David 2026-12-03; se cierra solo si queda abierto, detecta reloj atrasado y archivo editado). `actualizar.bat` sigue funcionando | regla de David 2026-11-30 (nuevo) | — (programas nuevos por la plantilla; los existentes al sacar su versión nueva) |
| `diagnostico.py` | Autoprueba del .exe con datos ficticios → `logs\diagnostico.txt`; GitHub no publica si falla | todos | todos |
| `ventana_qt.py` | Ventana tipo PySide6: trabajo en segundo plano con barra de progreso, avisos, menú Ayuda (carpeta, diagnóstico, buscar actualización), pedir clave, `arrancar()` con cierre completo | Base de convenios, Invitaciones | — (programas nuevos) |
| `actualizacion.py` + `actualizador/` | Al abrir, revisa si hay versión nueva y se actualiza sola (`actualizar_al_abrir`, ya en `ventana_qt.arrancar`; sin internet o sin versión nueva sigue al instante; si falla reabre lo de antes sin carteles y no insiste ese día, David 2026-12-03). También con doble clic (`actualizar.bat`) o desde el menú: baja el zip, cierra el programa y sus hijos, espera que se suelten los archivos, reintenta, y si algo falla deja todo como estaba; nunca toca `datos` | regla de David 2026-11-20 (nuevo) | — (programas nuevos) |
| `sercop.py` | Procesos del portal de compras públicas (API de datos abiertos): buscar por año, palabra y comprador (IBARRA, AMBUQUI…), todas las páginas, lo ya bajado guardado, ~48 consultas por minuto, se detiene al instante; códigos de proceso (MCO-GADAMB-2021-004) y si dos son el mismo | MatrizPP, Archivador («Buscar procesos en el SERCOP», 2026-12-18) | MatrizPP y Archivador (cada uno con su copia) |
| `cdp.py` | Abrir Brave / Chrome / Edge **visible** con perfil propio (la sesión del sitio queda guardada) y manejarlo desde Python sin instalar nada (DevTools): ir a páginas, correr JavaScript, elegir carpeta de descargas, ver las respuestas del sitio, ver y cerrar pestañas nuevas que abra el sitio (`pestanas`, `cerrar_pestana`), cerrar con su árbol de procesos | Explorador de sitios (SmartGob) | Explorador de sitios, Matriz PP 3.4 (pestañas: 3.22) |
| `firefox.py` | Abrir **Firefox** visible con perfil propio y manejarlo desde Python sin instalar nada (WebDriver BiDi, sin geckodriver): ir a páginas, ver pestañas y ventanas que abre el sitio (`contextos`), correr JavaScript con promesas (`evaluar`), cerrar con su árbol de procesos. `PestanaFirefox` tiene la misma forma que `cdp.Pestana.evaluar`. Para sitios que solo andan en Firefox (Quipux) | Matriz PP 3.39 (Quipux) | Matriz PP 3.39 |
| `quipux.py` | **Búsqueda Avanzada de Quipux** con la sesión de la persona (solo lee): espera a que entre en Firefox/Brave/Chrome/Edge (`Conexion`), busca por tema, número, De o Para, año por año y TODAS las páginas (`buscar` + `Consulta`), junta copias «→» y anota quién lo tiene, recorrido de un documento (`recorrido`, lo marca leído), enlace para abrirlo, bajar el PDF y los anexos (`bajar_archivo`, `anexos`, `leer_anexos`). Valores «Todos» probados en el Quipux real (categoría vacía, estado 999) | MatrizPP 3.42 (app/quipux_web.py) | Buscador de Quipux 1.0 (MatrizPP sigue con su copia) |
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
| Resumen e historia de una lista de Quipux sin IA: trámites (se citan o mismo asunto), de qué se habla, quién lo lleva, quién lo tiene ahora, pendientes, historia con recorrido | `buscador_quipux/app/historia.py` |
| Buscar VARIOS temas en Quipux con una sola entrada (lista editable, sigue donde quedó, cada documento una vez) y Excel con una hoja por informe | `buscador_quipux/app/temas.py` |
| Bajar de Quipux el PDF y los anexos de una lista de números (y la lista de lo que firma una persona), seguir donde quedó y armar .zip de menos de 28 MB con su LISTA | `buscador_quipux/app/bajar.py` |
| Fotogramas por cambio de escena sin repetidos (una pasada de ffmpeg + comparación de huellas), cuadro extra donde el que habla señala, mosaicos 3x3 con el minuto marcado, leer subtítulos .srt/.vtt o la pista del video, y transcripción de voz sin internet (faster-whisper, modelo normal o alto) | `analizar_videos/app/nucleo.py` |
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

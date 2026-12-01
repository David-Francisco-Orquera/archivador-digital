# Archivador Digital Portable

Aplicación de escritorio (Windows, portable desde USB, sin permisos de
administrador) que hace OCR de PDFs escaneados, separa cada documento,
extrae tipo / número / fecha y genera un PDF buscable por documento con un
índice en Excel.

## Estado por fases

| Fase | Contenido | Estado |
|------|-----------|--------|
| 1 | Estructura + OCR con preprocesado + PDF con capa de texto | aprobada |
| 2 | Extracción de tipo, número y fecha + pruebas | aprobada |
| 3 | Segmentación de PDFs grandes | aprobada |
| 4 | PDFs individuales + índice Excel | aprobada |
| 5 | Interfaz gráfica (PySide6) + lotes | aprobada |
| 6 | Revisión y corrección (unir / dividir / editar) | lista para revisión |
| 7 | Empaquetado portable con PyInstaller | lista para revisión |
| 8 | Páginas repetidas y orden automático de páginas | lista para revisión |
| 9 | Buscar en el índice y Quitar repetidos integrados (pantallas 5 y 6) | lista para revisión |
| 10 | Revisar escaneado contra la carpeta de entrega (pantalla 7) | lista para revisión |
| 11 | Informe de cierre (pantalla 8): paquete compacto para Claude | lista para revisión |
| 12 | Informe de cierre: Excel REGISTRO MAESTRO pre-llenado | lista para revisión |
| 13 | Informe de cierre: Word del informe desde el Excel maestro | lista para revisión |
| 14 | Informe de cierre: convenio en curso, expedientes por partes (novedades) | lista para revisión |
| 15 | Ordenar carpetas de convenio (pantalla 9): inventario, repetidos, cuarentena, propuesta de orden y cruce de lo nuevo | lista para revisión |

## Estructura del proyecto
```
config/config.json             <- configuración editable (dpi, OCR, preprocesado)
config/reglas/extraccion.json  <- reglas editables de tipo, número y fecha
config/reglas/segmentacion.json <- puntajes y señales para separar documentos
ocr/preprocesado.py            <- rotación OSD, deskew, limpieza, binarización
ocr/motor_ocr.py               <- Tesseract portable con reintentos
ocr/procesador.py              <- OCR de un PDF completo -> PDF buscable
extraccion/metadatos.py        <- tipo / número / fecha con confianza y fragmento
segmentacion/segmentador.py    <- separa un PDF grande en documentos
salida/pdf_capa_texto.py       <- PDF con capa invisible + nombres seguros Windows
salida/lote.py                 <- lote completo: OCR, separación, un PDF por documento
salida/indice_excel.py         <- indice.xlsx (índice, errores, resumen)
gui/ventana.py                 <- ventana: Cargar, Progreso, Resultados, Configuración
gui/trabajador.py              <- procesa el lote en un hilo aparte (no se congela)
gui/buscador.py                <- pantalla Buscar en el índice (motor: herramientas/buscador_motor.py)
gui/repetidos.py               <- pantalla Quitar repetidos (motor: herramientas/repetidos_motor.py)
gui/escaneado.py               <- pantalla Revisar escaneado (motor: salida/escaneado.py)
gui/paquete.py                 <- pantalla Paquete para informe de cierre (motor: salida/paquete_cierre.py)
gui/revision.py                <- pantalla Revisión (vista previa, editar, unir, dividir, mover)
salida/revision.py             <- operaciones de corrección + registro en SQLite
utilidades/diagnostico.py      <- comprueba si el equipo puede usar el programa
empaquetar.py                  <- Fase 7: genera dist_usb/Archivador (portable)
datos/correcciones.sqlite      <- se crea al corregir; sirve para mejorar reglas
archivador.pyw                 <- programa con ventana
Abrir Archivador.bat           <- ABRIR EL PROGRAMA (doble clic)
utilidades/comunes.py          <- rutas relativas a la app (portable) y log
pruebas/                       <- pytest + PDF de ejemplo + demos
tesseract_portable/            <- tesseract.exe + tessdata (spa, eng, osd)
respaldos/                     <- copias del código antes de cada revisión
main.py                        <- línea de comandos (Fases 1 a 4)
Procesar PDF.bat               <- arrastrar PDFs encima para procesarlos (provisional)
```

## Cómo ejecutar en desarrollo
Para usar el programa: doble clic en `Abrir Archivador.bat`. Arrastre PDFs o carpetas a la
ventana, pulse **Procesar** y al final use **Abrir índice Excel** o **Ver resultados**.

```
:: instalar dependencias (solo una vez, en el equipo de desarrollo)
python -m pip install -r requirements.txt

:: procesar un PDF (OCR + PDF buscable) y ver los metadatos detectados
python main.py "datos_prueba\reales\oficio entrega estudios 2021.pdf" --metadatos

:: LOTE COMPLETO (Fase 4): PDFs y/o carpetas -> salida\<nombre_lote>\
python main.py datos_prueba\reales --lote --nombre mi_lote

:: OCR + separar los documentos de un PDF grande
python main.py "datos_prueba\reales\documentación cruzada 11032026_22062026.pdf" --segmentar

:: volver a separar sin repetir el OCR (tras cambiar config\reglas\segmentacion.json)
python main.py "salida\fase1\documentación cruzada 11032026_22062026_ocr_resultados.json"

:: ver la extracción de un PDF ya procesado
python pruebas\demo_fase2.py "salida\fase1\oficio entrega estudios 2021_ocr.pdf"

:: correr las pruebas
python -m pytest pruebas -q
```
Salida: `salida/fase1/<nombre>_ocr.pdf` (buscable con Ctrl+F) y
`salida/fase1/<nombre>_ocr_resultados.json` (texto y confianza por página).
Separación: `salida/fase3/<nombre>_segmentos.json` (documentos, páginas, señales y motivos de revisión).
Log: `logs/archivador.log`.

Estructura de un lote (Fase 4):
```
salida/<nombre_lote>/documentos/        <- un PDF buscable por documento, AAAA-MM-DD_Tipo_Numero.pdf
salida/<nombre_lote>/revision_manual/   <- documentos con algún dato dudoso o faltante
salida/<nombre_lote>/indice.xlsx        <- índice (con enlace a cada PDF), errores y resumen
salida/<nombre_lote>/log.txt            <- registro del lote
salida/<nombre_lote>/lote.json          <- datos para la pantalla de revisión (Fase 6)
salida/<nombre_lote>/_trabajo/          <- PDF buscable completo de cada original + texto OCR
```
Si un PDF está dañado o protegido con contraseña se anota en la hoja Errores y se sigue con los demás.
Los nombres repetidos reciben _(2), _(3); un lote con nombre repetido crea una carpeta nueva.

## Cómo decide los datos (anti-alucinación)
- Número: se busca "Nro./No./N°" + número Quipux en el encabezado. Los números
  citados en el cuerpo ("en atención al Oficio Nro. ...") se guardan como
  referencias y **nunca** se usan como número propio.
- Fecha: gana "Lugar, DD de mes de AAAA" en el encabezado. Fechas de
  recibido/sello/recepción quedan con confianza baja. Fechas imposibles o
  futuras se descartan.
- Si falta un dato o es dudoso: `SIN_NUMERO` / `SIN_FECHA`, el documento va a
  revisión y se guarda el motivo en español.
- Única corrección automática: el sufijo Quipux leído como número por el OCR
  (`-0` -> `-O`). Queda registrado el valor original y la confianza baja a
  media. Se desactiva vaciando `normalizar_sufijo` en `extraccion.json`.

## Revisar escaneado (pantalla 7)
Módulo `salida/escaneado.py`. Se elige el PDF escaneado (solo imagen) que se va armando y la
carpeta de entrega (pantalla 4). Se hace OCR del escaneado (cache por página en
`datos/cache_ocr_escaneado.json`) y cada página de cada documento de la carpeta se compara con
cada página del escaneado por su texto (TF-IDF: el membrete casi no cuenta). Cada página del
escaneado se asigna a una sola página esperada; las vecinas de una página encontrada se aceptan
con menos parecido. Resultado por documento: *Está*, *Incompleto* (faltan páginas), *Revisar*,
*Falta* o *Revisar a mano* (sin texto). Los documentos FÍSICOS / no encontrados del informe de la
entrega (o todo un índice) se buscan por número, fecha y monto. Informe:
`<escaneado>_REVISION.xlsx` (al lado del escaneado); "Juntar faltantes" crea
`<escaneado>_FALTANTES.pdf`. No modifica ningún archivo.

## Paquete para informe de cierre (pantalla 8)
Módulo `salida/paquete_cierre.py`, reglas en `config/reglas/paquete_cierre.json`. Objetivo:
ahorrar tokens al llenar el REGISTRO MAESTRO y el informe de cierre con Claude. Se eligen los
PDF escaneados de la carpeta del convenio; se leen (texto del PDF u OCR con cache en
`datos/cache_ocr_paquete.json`), se quitan páginas repetidas y se separan los documentos con
las mismas piezas del lote. Por documento: tipo, número, fecha, montos (USD/$ y líneas con
palabras de monto), códigos (procesos SERCOP, contratos, RUC) y copias entre PDF. Salida en
`<carpeta>_PAQUETE_CIERRE/`:
- `PAQUETE_PARA_CLAUDE.md`: índice, checklist preliminar A01-A13 (Está / Solo citado / No
  hallado), línea de tiempo, montos y el texto limpio (sin membretes, pies ni ruido de OCR)
  de los documentos clave; planillas, facturas y documentos largos van resumidos (primeras y
  última página + líneas con montos). Se parte en varias partes si es muy grande.
- `TEXTO_COMPLETO.md`: todo el texto, por si Claude pide una página omitida.
- `INDICE_CARPETA.xlsx`: Documentos, Checklist, Montos y Línea de tiempo.
- `<NRO>_00_REGISTRO-MAESTRO_borrador.xlsx` (opcional, marcado por defecto; módulo
  `salida/maestro_cierre.py`): el Excel maestro con las mismas 8 hojas, columnas, listas y
  fórmulas que el usado en los cierres (FICHA, LIQUIDACION, INVENTARIO_DOCS, PENDIENTES_VISITA,
  VISITAS, PROCESOS_OBRAS, LINEA_TIEMPO, OBSERVACIONES). Llena solo lo detectado (convenio,
  beneficiario, fecha, plazo, monto, administrador, certificación, modificatorios, checklist A01-A13,
  documentos adicionales, procesos SERCOP y contratos, línea de tiempo, pendientes y avisos), en
  AMARILLO, con su fuente y estado «Por confirmar». Lo no hallado queda vacío («Por completar»).
  Modalidad A (ejecuta la parroquia) o B (ejecuta el GPI), automática o elegida. Un borrador que el
  usuario ya modificó nunca se reemplaza (se crea `_borrador_2`).
- **Convenio en curso** (módulo `salida/seguimiento_cierre.py`): el expediente suele llegar por
  partes (Financiero, luego Participación, Obras Públicas, el GAD Parroquial…). En la carpeta del
  paquete quedan `SEGUIMIENTO.json` (expedientes agregados, origen, fecha, documentos nuevos y
  estado del checklist) y `_lecturas/` (el texto ya leído de cada PDF, así el PDF original puede
  devolverse). Al elegir el convenio en curso y agregar un expediente: solo se leen los PDF nuevos
  (los ya agregados se reconocen por contenido), el paquete completo se rearma con la misma
  numeración D01… y sale `NOVEDADES_<n>_<origen>.md` con solo lo nuevo: cambios del checklist, datos
  nuevos para el Excel maestro, índice, línea de tiempo y texto de los documentos nuevos (las copias
  de lo que ya se tenía solo se nombran). El Excel maestro que el usuario ya editó no se toca.
- **Paso 2, informe Word** (módulo `salida/informe_cierre.py`, plantilla
  `config/plantillas/informe_cierre.docx` con membrete, pie, estilos y numeración): desde el
  Excel maestro ya completo arma `<NRO>_INFORME_TECNICO_ECONOMICO_borrador.docx` con las
  secciones 1-12 del informe (datos generales, antecedentes, compromisos, condiciones 4.1/4.2,
  plazo, liquidación de plazos, análisis económico 7.1-7.5 según modalidad A o B, avance
  físico, aspecto técnico 9.1/9.2, memoria fotográfica, aclaraciones, conclusiones con el
  reintegro en letras y firmas). Tablas y cifras salen del Excel (las fórmulas se calculan
  aunque el Excel no se haya abierto). Lo que necesita redacción o criterio queda en AMARILLO
  como `[R1 – …]`, y `<NRO>_PARA_CLAUDE_redaccion.md` pide solo esa redacción con los datos
  justos. Un informe borrador ya editado no se reemplaza.
No modifica ningún PDF.

## Ordenar carpetas de convenio (pantalla 9)
Módulo `salida/carpeta_convenio.py`. Se elige la carpeta de un convenio (`33-PSM-2020_AMBUQUI`) o la
carpeta CONVENIOS entera (encuentra también los de `PARROQUIA_…\29-PSM-2020_…`). Lee todos los PDF
(texto u OCR con cache), separa los documentos y los compara entre archivos. Escribe
`<NRO>_INVENTARIO_CARPETA.xlsx` en `00_CONTROL` (Resumen con checklist A01-A13 y dónde está cada uno,
Documentos con estado Único/Repetido y si está dentro de un escaneado grande, Repetidos, Otros
archivos) y, si son varios convenios, `RESUMEN_CONVENIOS.xlsx`. Repetidos: archivo idéntico byte a
byte, o archivo cuyo contenido entero ya está en otro (se conserva el de la subcarpeta numerada). Lo
marcado se mueve a `_REPETIDOS_cuarentena\<fecha>\` con registro (mismo formato que Quitar
repetidos): se puede devolver o borrar para siempre (pide confirmación). Word/Excel no se tocan.
**Propuesta de orden** (`proponerOrden`/`aplicarOrden`) según las carpetas de David: `01_HABILITANTES`
todos los documentos (se separan de escaneados grandes y se copian del expediente de Financiero, que
se queda entero en `05_FINANCIERO`), `00_CONTROL` versiones del Excel maestro, `06_CAMPO` fotos,
`09_INFORME_CIERRE` informes, índices y entregas; las demás carpetas y archivos sueltos se ordenan.
Nombres `AAAA-MM-DD_Tipo_Número.pdf`. **Cruzar documentos nuevos**: compara lo que llegó (otro
expediente, la salida del Archivador) con lo que ya tiene el convenio: «Ya lo tienes en …» o «no lo
tenías, va en …» (opción expediente de Financiero: el archivo entero a 05). Solo se aplica lo
marcado; separar/copiar nunca tocan el original y `_ORDEN_registro.csv` permite deshacer.

## Actualizador (actualizar.bat)
`actualizador/actualizar.bat` + `actualizar.ps1` (mismo actualizador de la biblioteca de piezas) van en el
paquete con `actualizacion.json` y `version.txt` (`empaquetar.agregarActualizador`). Doble clic: baja
Archivador.zip del repo privado de descargas (release `archivador`, con la llave de solo lectura del
secreto DESCARGAS_LECTURA), cierra el programa y sus procesos, cambia los archivos y lo vuelve a abrir;
si algo falla deja todo como estaba. Conserva `datos`, `logs`, `salida`, `respaldos`, mantiene
`config\config.json` y devuelve en `config` lo que la versión nueva no trae (`tipos_aprendidos.json`).
El workflow publica también en el repo de descargas (secreto DESCARGAS_TOKEN).

## Páginas repetidas y orden de páginas
Módulo `segmentacion/ordenador.py`, reglas en `config/reglas/orden_y_repetidas.json`.
- **Repetidas**: se compara el texto OCR (sin las palabras del membrete y el pie),
  los números de la página (montos, cédulas, fechas) y una huella de la imagen.
  Confianza alta: la copia se quita antes de separar (se conserva la primera) y queda
  en la hoja *Páginas quitadas* del índice y en `lote.json`. Confianza media: no se
  quita, el documento va a revisión. Un documento casi igual a otro de otro PDF del
  lote va a revisión (no se quita).
- **Orden**: (1) una página cuyo encabezado Quipux ("Oficio Nro. X" + "Lugar, fecha")
  repite el número de otro documento del mismo PDF pasa a ese documento; (2) "Página
  k de N" / "k/N" ordena las páginas; (3) la página con la despedida o firma va
  después de las demás páginas del mismo oficio (queda para revisión).
- Lo de confianza alta se anota en la columna *Orden y páginas repetidas*; lo de
  confianza media se hace y queda para revisión; lo de confianza baja solo se avisa.
- En **Revisión**: mover la página antes/después, quitar una página o un documento
  repetido y restaurar páginas quitadas. Todo queda en `datos/correcciones.sqlite`.

## Cómo separa los documentos (Fase 3)
Cada página recibe un puntaje de "inicio de documento" (reglas en
`config/reglas/segmentacion.json`): encabezado "Oficio Nro. X" (+4), lugar y
fecha (+2), PARA/ASUNTO/Señor/De mi consideración (+1 c/u, máx. +2),
"Página 1 de N" (+4) y "Página 2 de N" (-6), el mismo número que el documento
en curso, que es el encabezado repetido de Quipux (-5), y página en blanco (-10).
Con 4 o más empieza un documento; con 2 o 3 empieza pero queda para revisión.
Lo demás (anexos, planillas, recortes) se une al documento anterior. Si una
página repite el número pero trae destinatario, se separa como posible copia.

## Revisión y corrección (Fase 6)
En la pantalla **3. Revisión** se ve cada documento con sus páginas. Se puede:
- corregir tipo, número y fecha (**Guardar y marcar como revisado**): el PDF se
  renombra, pasa a `documentos/` y el índice queda con estado *revisado*;
- **unir** un documento con el siguiente, **dividir** en la página elegida, o
  **pasar una página** al documento anterior o siguiente.
Cada cambio regenera los PDF afectados y el `indice.xlsx`, y se anota en
`datos/correcciones.sqlite` (acción, valor anterior y nuevo, y el encabezado OCR)
para crear reglas nuevas en el futuro. Si el índice está abierto en Excel, el
cambio se guarda igual y se pide cerrarlo y pulsar **Actualizar índice**.

## Cómo empaquetar (Fase 7)
En el equipo de desarrollo, con las dependencias instaladas (`pip install -r requirements.txt pyinstaller`):
```
python empaquetar.py
```
Genera `dist_usb\Archivador\` (unos 500 MB) con `Archivador.exe` (PyInstaller
`--onedir`, sin consola), `_internal\` (Python y librerías), `config\`,
`tesseract_portable\` (solo español, OSD e inglés), carpetas vacías `salida\`,
`logs\`, `datos\`, `LEEME.txt` y `Diagnostico.bat`.

## Cómo copiarlo a la USB
1. Copie la carpeta `dist_usb\Archivador` COMPLETA a la USB (recomendado 4 GB o más).
2. En cualquier Windows 10/11 de 64 bits: doble clic en `Archivador.exe`.
   No instala nada, no pide administrador, no usa internet, no escribe en el
   registro ni fuera de su carpeta.
3. En un equipo nuevo, primero `Diagnostico.bat` → `logs\diagnostico.txt`.
4. Si aparece "Windows protegió su PC": *Más información* → *Ejecutar de todas formas*
   (el .exe no está firmado digitalmente).
También funciona sin ventana: `Archivador.exe <pdf o carpeta> --lote --nombre X`.

## Reglas del proyecto
- No modificar código de una fase aprobada sin permiso.
- Los datos dudosos se marcan para revisión; nunca se inventan.
- Los PDFs originales nunca se modifican ni se sobrescriben.

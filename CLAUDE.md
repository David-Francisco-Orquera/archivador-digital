# Guía para trabajar en este repositorio

David no es programador y escribe en español: respuestas cortas, en español, sin jerga.

## Antes de escribir código: usar la biblioteca

`biblioteca/` tiene piezas ya probadas (OCR, Word, Excel, plantillas, cédulas, números en letras,
clave por días, cierre completo, sin consola, ventana tipo, empaquetado, actualizador).
**Leer `biblioteca/LEEME.md` primero.** Si lo que se necesita ya está ahí (sección 1) o dentro de
un programa (sección 2), se usa eso: no se reescribe desde cero.

- Programa NUEVO: partir de `biblioteca/plantilla_programa/` (pasos en LEEME.md, sección 3).
- Algo que falta o hay que mejorar en una pieza: se cambia en `biblioteca/piezas/`, con su prueba
  en `biblioteca/pruebas/`, y se anota en la tabla de LEEME.md.
- Código nuevo que sirva para más de un programa: se pasa a `biblioteca/piezas/` con prueba y fila
  en el catálogo.
- Programas existentes (archivador en la raíz, `registro_personas/`, `generador_convenios/`,
  `invitaciones/`, `base_convenios/`): no refactorizarlos para usar la biblioteca sin que David lo pida.

## Reglas de David (todas las versiones)

- NUNCA ventanas negras de consola: PyInstaller sin consola, todo subprocess con `piezas.sin_consola`.
- Los programas nuevos se cierran de verdad (hilos, procesos hijos, Word/Excel COM, archivos):
  `piezas.cierre` y `ventana_qt.arrancar`.
- Programas nuevos con actualizador de doble clic (`biblioteca/actualizador/`); zips publicados en el
  repo PRIVADO `descargas`, con llave de solo lectura dentro del programa (ver biblioteca/LEEME.md).
  Al abrir revisan solos si hay versión nueva y se actualizan (sin internet siguen con la que tienen).
- Caducidad sin avisos previos: funciona normal hasta el último día y después no abre.
- No pedir confirmación para publicar versiones nuevas: armar el zip apenas esté probado y pasar el
  link con pasos rápidos para actualizar.
- Datos del usuario en `Documentos\<Programa>`; nunca documentos reales, salida, logs ni correcciones en el repo.
- La clave de `licencia.py` nunca se escribe en el código, la memoria ni los mensajes (solo su huella).

## Probar

- Biblioteca: `python -m pytest biblioteca/pruebas -q`
- Cada programa: `python -m pytest <carpeta>/pruebas -q`
- Versiones exactas de librerías: `requisitos_armado.txt` (las de la PC de David).

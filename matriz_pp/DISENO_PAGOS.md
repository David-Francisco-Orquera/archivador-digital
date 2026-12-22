# Tercera matriz: pagos de planillas (SmartGob)

**3.46 (David 22/12, revisión completa; sobre la 3.45 de Quipux y «Revisar mi matriz»):**
- Uniones con su matriz: «Segura» = el MISMO contrato/convenio en la MISMA parroquia (`app/uniones.py`). Solo por
  nombre (barrio + obra) o por código casi igual (DA-UEC-226-125 / DSA-UEC-2026-092) = «Dudosa»: se muestra, nunca
  quita una obra; David la confirma una vez en el tablero (Pagos / Obras) y queda en `datos\uniones_confirmadas.json`.
  `SP-023-PSM-2025` (servicios) ya no se lee como el convenio `023-PSM-2025`.
- Excel 3: cada obra mira solo SU parroquia; si su parroquia no se bajó dice «No se revisó». Columnas: asignado,
  certificado, comprometido, pagado, saldo, qué tan segura es la unión y de qué dato de SmartGob sale cada número.
  Copia fiel: solo los totales escritos pasan a fórmula; lo demás de «Reparar» se avisa en REVISAR.
- Lectura: se comprueba al centavo contra «Total por PARTIDA» y «Total GENERAL»; si falta, el reporte está
  INCOMPLETO y se vuelve a pedir. PDF 2023-2024: el pago neto ya no se completa solo (retención «supuesta» aparte,
  la obra no se quita hasta confirmar). Un Excel de SmartGob de un año con PDF no se suma.
- «Actualizar SmartGob»: solo 2025 en adelante; baja en «actualizando <año>», sigue donde se quedó; al completar,
  lo de antes pasa a «anteriores» y se anota «Cambios <año> ....txt». Revisa año, partidas y que el Excel esté
  entero; lo que no sirve va a «apartados (no sirvieron)» y se pide otra vez. Si se cierra la sesión, pide entrar y
  sigue. La clave NUNCA se guarda (se borra la de versiones anteriores).

**Desde 3.26 (David 18/12): el Excel 3 es una COPIA FIEL de la matriz de parroquias (Excel 1)**, obra por obra
(`app/excel3.py`): cada obra se busca en todo lo bajado de SmartGob (contrato/convenio/proceso escrito en la matriz;
si no, barrio + nombre en la certificación). La fila se quita SOLO si está TODO pagado (último año de cada
contrato: pagado = comprometido; nada solo certificado; sin valor en la matriz en un año más nuevo). Hojas extra:
QUITADAS (pagadas) y ESTADO DE PAGO.
3.27: años CERRADOS (2023, 2024) en PDF «Auxiliar presupuestario de gastos por compromiso» (`app/auxiliar_pdf.py`,
pago neto: retenciones ≤15 % se toman como pagadas; texto en caché en SmartGob\\pdf leidos). SmartGob solo para 2025-2026.
Dos reportes del mismo año y partida que no coinciden → hoja REVISAR. Contrato con LIQUIDACIÓN y todo lo planillado
pagado = pagado. El detalle PAGOS PP SmartGob de abajo se sigue armando al lado.

Estado (3.4): ya funciona con el reporte real de SmartGob «Reporte auxiliar presupuestario de egresos por
certificación y por compromiso» (`app/smartgob.py` lo baja, `app/pagos_smartgob.py` lo lee y arma el Excel
PAGOS PP SmartGob: pestaña por parroquia + DETALLE SMARTGOB + ARRASTRES 2020-2026). La lectura se comprueba
contra el «Total por PARTIDA» del propio reporte (diferencias van a la hoja REVISAR). El esqueleto de abajo
(`app/pagos.py`, Excel PAGOS DE PLANILLAS editable) sigue igual. No se inventa ningún dato de SmartGob.

### Reporte de SmartGob (cómo se lee)
- «Partida: ... - PRESUPUESTO PARTICIPATIVO PARROQUIA X» abre cada parroquia.
- «CERTIFICACIÓN: N» y la fila siguiente: certificado y obra (Información Planificación).
- «COMPROMISO: N» y la fila siguiente: contratista, RUC, contrato (DA-UEC-AAAA-NNN, convenio, STE/SP-PSM) y monto.
- Filas con «CP:» y «CMP:»: devengado (planilla o factura) y pagado (CE = comprobante de egreso; CD del SRI =
  retención del mismo pago). Se unen al compromiso por CMP, si no por CP + RUC.
- Arrastre del año = comprometido en el año − pagado en el año (pasa al siguiente). «Viene de» = contrato de un
  año anterior (o certificación «(2025)» actualizada).

## Para qué sirve
Saber cuánto dinero ya se pagó de verdad en cada obra, y no solo lo priorizado o contratado. Así el
presupuesto es más realista.

## El Excel «PAGOS DE PLANILLAS»
Lleva una fila por planilla. La clave es **contrato + n.º de planilla**. Si no hay contrato, se usa el
proceso SERCOP. Estas son las columnas:

Parroquia · Contrato · Proceso SERCOP · Obra(s) · Contratista · Monto contrato · N.º planilla ·
Tipo (anticipo / avance / liquidación / reajuste) · Período · Valor planilla · Fecha de pago ·
¿Pagada? (Sí / No / Parcial) · Valor pagado · Comprobante SmartGob · Fuente · Revisar

## Cómo se arma y se actualiza
1. `plantilla(p, ruta)` crea el Excel con un renglón por cada contrato que ya cruzó con la matriz. Si
   el Excel ya existe, solo agrega los contratos nuevos y no borra nada.
2. Cuando llega una fuente nueva (el reporte de SmartGob), `fusionar()` la junta con lo que ya había:
   - lo vacío se llena;
   - lo que ya estaba escrito **no se pisa**. Si la fuente dice otra cosa, se anota en «Revisar»;
   - la columna «Fuente» guarda de dónde salió cada dato.
3. `resumen()` da, por contrato y por parroquia, cuánto está contratado, planillado, pagado y el saldo
   por pagar.

## Cómo se une con lo que ya existe
- Contrato → obras: sale del cruce que ya hace el programa (matriz ↔ contratos ↔ SERCOP).
- En el tablero irá un número más («Pagado») y una línea en «De dónde salen los datos»
  (`app/fuentes.py`).
- En el Excel exportado irá una hoja «PAGOS» con el mismo formato del tablero (`formato_tablero.py`).

## Lo que falta saber (cuando llegue el Excel de contexto)
- Cómo exporta SmartGob: columnas, nombres y si trae el número de contrato o solo el del proceso.
- Si un pago parcial viene en una sola fila o en varias.

# Tercera matriz: pagos de planillas (SmartGob)

Estado: esqueleto con pruebas (`app/pagos.py`). Todavía no se muestra en la ventana ni en el tablero.
Falta el Excel real y saber cómo exporta SmartGob. No se inventa ningún dato de SmartGob.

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

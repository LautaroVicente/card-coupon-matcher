# Proceso unificado VISA -> Sistema

## Flujo
1. `Visa 05-2026.pdf` -> `automatizar_cupones_mejorado.py` -> `Visa 05-2026_CUPONES_LIMPIOS.xlsx`
2. `Visa 05-2026_CUPONES_LIMPIOS.xlsx` + `Sistema.xlsx` -> `marcar_cupones_en_sistema.py` -> `Sistema.xlsx` actualizado y `Sistema_marcado.xlsx`

## Reglas bloqueantes
- El total del PDF debe coincidir exactamente con el total extraido.
- Si no coincide, detenerse y revisar filas corridas, columnas desplazadas o montos omitidos.
- Luego debe cumplirse `Total extraido = Total marcado + Total faltante`.
- Nunca marcar un registro con monto distinto.
- Si la cantidad de cupones cambia de forma inesperada, revisar la extraccion antes de seguir.
- Ante montos improbables, filas corridas o matches ambiguos, detenerse y pedir confirmacion.

## Extraccion
- Buscar transacciones desde `Venta ctdo`.
- Detectar fecha, lote, cupon y monto.
- Aceptar filas corridas solo si el fallback conserva esos cuatro campos validos.
- Salidas: `*_CUPONES_LIMPIOS.xlsx`, `*_CUPONES_UNICOS.txt`, `*_INFORME.txt`.

## Marcado en Sistema
- Tarjeta preferida por parametro o por nombre del archivo.
- Desvio maximo para fecha cercana: 5 dias corridos.
- Orden de match: `EXACTO` -> `FECHA_CERCANA` -> `LOTE_DISTINTO` -> `PROBABLE_MISMA_TARJETA` -> `PROBABLE_OTRA_TARJETA`.
- El monto exacto es obligatorio.
- Cada fila de Sistema se usa una sola vez.
- `LOTE_DISTINTO` aplica cuando coinciden monto exacto, cupon y fecha cercana, aunque el registro este cargado en otra tarjeta, solo si existe una unica candidata libre.
- Si `LOTE_DISTINTO` encuentra multiples candidatas, no marcar por desempate manual: reportar como ambiguo.
- Salidas: columnas `J/K` en `Sistema.xlsx` y reporte de no encontrados.

## Cierre
- El proceso solo se considera terminado si ambos cierres dan OK.
- Si un control falla, la corrida no se da por valida.

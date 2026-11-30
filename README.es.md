[English](README.md) | [Español](README.es.md)

# Extractor y Conciliador de Cupones de Tarjetas (`card-coupon-matcher`)

Pipeline automatizado de extracción desde liquidaciones PDF/TXT y cruce contra ERP con controles bloqueantes de cuadre total para **Visa, Mastercard, Cabal, Fiserv y Mercado Pago**.

---

## 1. Contexto y Problema
Las liquidaciones mensuales llegaban en PDFs multipágina o archivos de texto con columnas corridas, líneas resumen y cargos negativos eventuales (Posnet, devoluciones, cargos internacionales). El equipo contable debía pasar y cruzar cupones manualmente contra el libro del ERP (`Sistema.xlsx`).

- **Cuello de botella:** Este control manual llevaba **3 a 4 días laborales (24–32 horas/mes)** por ciclo y exponía a omisiones por filas desalineadas o montos repetidos.

---

## 2. Solución e Implementación
Pipeline en dos etapas con invariantes contables bloqueantes (`docs/UNIFIED_WORKFLOW.md`):

1. **Extracción (`extract_coupons.py`, `extract_coupons_cabal.py`, `extract_coupons_mp.py`):**
   - Lee `.pdf` (`pdfplumber`) o `.txt`, normaliza importes argentinos (`12.500,00`), extrae fecha/lote/cupón y aplica un parser fallback conservador ante corrimientos de columnas.
   - Emite alertas tempranas ante montos negativos o cargos especiales y genera `*_CUPONES_LIMPIOS.xlsx`, `*_CUPONES_UNICOS.txt` y `*_INFORME.txt`.

2. **Cruce Jerárquico contra ERP (`match_coupons_system.py` + `legacy/match_fiserv_bank_legacy.py`):**
   - Empareja 1 a 1 sin aceptar diferencias de importe, en orden estricto: `EXACTO` → `FECHA_CERCANA` (±5 días) → `LOTE_DISTINTO` → `PROBABLE_MISMA_TARJETA` → `PROBABLE_OTRA_TARJETA`.
   - Reporta empates ambiguos sin adivinar, colorea el Excel de salida, crea la hoja `No Encontrados` y valida `Total extraído == Total marcado + Total faltante`.

- **Tecnologías:** Python 3.10+, `pandas`, `openpyxl`, `pdfplumber`, `re`.

---

## 3. Impacto y Resultados
- **Tiempo ahorrado:** Redujo la conciliación mensual de tarjetas de **3–4 días laborales (24–32 horas/mes)** a una ejecución de pocos minutos.
- **Escala comprobada:** Validado en corridas mensuales reales de **3.683 registros conciliados** en sistema con control de cierre automático.

---

## 4. Cómo Usar

```bash
pip install -r requirements.txt

# 1. Generar datos de ejemplo anonimizados
python sample_data/generate_sample_data.py

# 2. Extraer cupones desde el TXT de ejemplo
python extract_coupons.py sample_data/sample_visa_statement.txt

# 3. Cruzar contra el ERP de ejemplo
python match_coupons_system.py sample_visa_statement_CUPONES_LIMPIOS.xlsx sample_data/sample_system.xlsx VISA
```

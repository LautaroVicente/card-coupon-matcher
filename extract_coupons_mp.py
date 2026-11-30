import sys
from pathlib import Path

import pandas as pd


def extraer_cupones_mp(archivo_fuente: str) -> pd.DataFrame:
    df = pd.read_excel(archivo_fuente, sheet_name=0).copy()
    if len(df.columns) < 3:
        raise ValueError("La planilla de Mercado Pago debe tener al menos 3 columnas")

    clean_rows = []
    for _, row in df.iloc[:, :3].iterrows():
        fecha_raw = row.iloc[0]
        op_id_raw = row.iloc[1]
        monto_raw = row.iloc[2]

        dt_val = pd.to_datetime(fecha_raw, errors="coerce")
        date_str = dt_val.strftime("%d/%m/%y") if pd.notna(dt_val) else ""

        op_id_str = ""
        if pd.notna(op_id_raw):
            try:
                op_id_str = str(int(op_id_raw)).strip()
            except Exception:
                op_id_str = str(op_id_raw).strip()

        derived = op_id_str[:3] + op_id_str[-4:] if op_id_str else ""
        lote_val = derived[:-4] if len(derived) > 4 else ""
        cupon_val = derived[-4:] if derived else ""
        monto_val = round(float(monto_raw), 2)

        clean_rows.append(
            {
                "Fecha": date_str,
                "Lote": lote_val,
                "Cupon": cupon_val,
                "Monto": monto_val,
            }
        )

    return pd.DataFrame(clean_rows)


def main():
    print("=== PROCESO DE LIQUIDACION DE MERCADO PAGO ===")

    archivo_fuente_raw = sys.argv[1] if len(sys.argv) >= 2 else "sample_data/mp_settlement_sample.xlsx"
    archivo_sistema = sys.argv[2] if len(sys.argv) >= 3 else "Sistema.xlsx"

    archivo_fuente = Path(archivo_fuente_raw)
    if not archivo_fuente.exists():
        print(f"Error: No existe el archivo {archivo_fuente_raw}")
        sys.exit(1)
    if not Path(archivo_sistema).exists():
        print(f"Error: No existe el archivo {archivo_sistema}")
        sys.exit(1)

    archivo_limpio = f"{archivo_fuente.stem}_CUPONES_LIMPIOS.xlsx"

    print(f"1. Extrayendo cupones desde {archivo_fuente_raw}...")
    df_clean = extraer_cupones_mp(archivo_fuente_raw)
    df_clean.to_excel(archivo_limpio, index=False)
    print(f"   [OK] Archivo de cupones limpios guardado en: {archivo_limpio}")
    print(f"   [OK] Registros extraidos: {len(df_clean)}")
    print(f"   [OK] Total extraido: $ {df_clean['Monto'].fillna(0).sum():,.2f}")

    print("\n2. Ejecutando el proceso de marcado en Sistema.xlsx (Tarjeta: MERCADOPAGO, Modo: STRICT)...")
    sys.argv = [
        "marcar_cupones_en_sistema.py",
        archivo_limpio,
        archivo_sistema,
        "MERCADOPAGO",
        "STRICT",
    ]

    import marcar_cupones_en_sistema

    marcar_cupones_en_sistema.main()

    print("\n=== PROCESO COMPLETADO EXITOSAMENTE ===")


if __name__ == "__main__":
    main()

from datetime import datetime
from pathlib import Path
import openpyxl

OUT = Path(__file__).resolve().parent


def main():
    # 1. Synthetic Visa-style TXT statement (parsed by extract_coupons.py)
    visa_txt = """LIQUIDACION COMERCIO DEMO
Periodo: 08/2026
Venta ctdo  05/08/26   101   4421   12.500,00
Venta ctdo  05/08/26   101   4422    8.350,50
Venta ctdo  06/08/26   102   4490   24.100,00
TOTAL PRESENTADO                     44.950,50
"""
    (OUT / "sample_visa_statement.txt").write_text(visa_txt, encoding="utf-8")

    # 2. Synthetic Cabal-style TXT statement (parsed by extract_coupons_cabal.py)
    cabal_txt = """LIQUIDACION CABAL DEMO
30/08/2026  7952  9623  00/01  34.600,00
30/08/2026  7952  9624  00/01  15.400,00
"""
    (OUT / "sample_cabal_statement.txt").write_text(cabal_txt, encoding="utf-8")

    # 3. Synthetic ERP System workbook (Hoja1 headers on row 6)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja1"
    for _ in range(5):
        ws.append([""] * 9)
    ws.append(["Tarjeta", "Nombre", "Autom", "Terminal", "Lote", "Cupon", "Fecha", "Importe", "Cuota"])
    ws.append([1, "VISA", "S", 1, "101", "4421", datetime(2026, 8, 5, 11, 20), 12500.00, 1])
    ws.append([1, "VISA", "S", 1, "101", "4422", datetime(2026, 8, 5, 14, 10), 8350.50, 1])
    ws.append([1, "VISA", "S", 1, "102", "4490", datetime(2026, 8, 7, 9, 0), 24100.00, 1])
    wb.save(OUT / "sample_system.xlsx")
    print("Generated sample_data for card-coupon-matcher.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
AUTOMATIZADOR DE EXTRACCION DE CUPONES - CABAL
Formato CABAL: DD/MM/YYYY  LOTE(4d)  CUPON(4d)  XX/XX  MONTO

Uso:
  python automatizar_cupones_CABAL.py CABAL_ok.pdf
  python automatizar_cupones_CABAL.py datos_cabal.txt
"""

from __future__ import annotations

import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd


# Linea de transaccion real:   30/01/2026  7952  9623  00/01  34.600,00
# Linea de TOTAL RESUMEN:      30/01/2026  0240  69344448  1  *TOTAL RESUMEN*  34.600,00
# La diferencia es que el campo "tarjeta" tiene 8 digitos en el resumen,
# y la cuota es un numero suelto, no XX/XX. Con el regex XX/XX solo
# matcheamos las lineas reales de cupon.
PATRON_CABAL = re.compile(
    r"^(\d{2}/\d{2}/\d{4})"   # grupo 1 -> fecha DD/MM/YYYY
    r"\s+(\d{4})"              # grupo 2 -> lote 4 digitos
    r"\s+(\d{4})"              # grupo 3 -> cupon 4 digitos
    r"\s+\d{2}/\d{2}"          # cuota XX/XX  (descartada)
    r"\s+([\d\.]+,\d{2})$"     # grupo 4 -> monto con formato argentino
)


def leer_archivo(archivo: str) -> str:
    """Lee TXT o PDF y devuelve el texto completo."""
    print(f"[1/4] Leyendo archivo: {archivo}")

    if archivo.lower().endswith(".pdf"):
        try:
            import pdfplumber
        except ImportError:
            print("ERROR: pdfplumber no instalado. Ejecuta: pip install pdfplumber")
            sys.exit(1)

        contenido = ""
        with pdfplumber.open(archivo) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    contenido += text + "\n"
        print("   OK PDF leido")
        return contenido

    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            with open(archivo, "r", encoding=enc) as f:
                contenido = f.read()
            print(f"   OK TXT leido (encoding {enc})")
            return contenido
        except UnicodeDecodeError:
            continue

    print("ERROR: No se pudo leer el archivo.")
    sys.exit(1)


def extraer_cupones(texto: str) -> pd.DataFrame:
    """Extrae cupones usando el patron CABAL."""
    print("[2/4] Extrayendo cupones...")

    registros = []
    no_match = 0

    for linea in texto.split("\n"):
        linea = linea.strip()
        if not linea:
            continue
        m = PATRON_CABAL.match(linea)
        if m:
            fecha = m.group(1)
            lote = m.group(2)
            cupon = m.group(3)
            monto_str = m.group(4).replace(".", "").replace(",", ".")
            monto = float(monto_str)
            registros.append({"Fecha": fecha, "Lote": lote, "Cupon": cupon, "Monto": monto})
        else:
            no_match += 1

    df = pd.DataFrame(registros)
    print(f"   OK Cupones encontrados  : {len(df)}")
    print(f"   OK Cupones unicos       : {df['Cupon'].nunique() if len(df) else 0}")
    print(f"   OK Total monto          : $ {df['Monto'].sum():,.2f}" if len(df) else "   (sin datos)")
    return df


def generar_salida(df: pd.DataFrame, archivo_entrada: str):
    """Genera Excel, TXT de cupones e informe."""
    print("[3/4] Generando archivos de salida...")

    base = Path(archivo_entrada).stem

    excel_path = f"{base}_CUPONES_LIMPIOS.xlsx"
    df.to_excel(excel_path, index=False, sheet_name="Cupones")
    print(f"   OK {excel_path}")

    lista_path = f"{base}_CUPONES_LISTA.txt"
    with open(lista_path, "w", encoding="utf-8") as f:
        f.write("Fecha|Lote|Cupon|Monto\n")
        for _, row in df.iterrows():
            f.write(f"{row['Fecha']}|{row['Lote']}|{row['Cupon']}|{row['Monto']:.2f}\n")
    print(f"   OK {lista_path}")

    informe_path = f"{base}_INFORME.txt"
    cupones_unicos = sorted(df["Cupon"].unique()) if len(df) else []
    with open(informe_path, "w", encoding="utf-8") as f:
        sep = "=" * 65
        f.write(sep + "\n")
        f.write("INFORME DE EXTRACCION DE CUPONES - CABAL\n")
        f.write(sep + "\n\n")
        f.write(f"Archivo de entrada    : {archivo_entrada}\n")
        f.write(f"Fecha de proceso      : {datetime.now():%Y-%m-%d %H:%M:%S}\n\n")
        f.write("RESULTADOS:\n")
        f.write(f"  Registros extraidos : {len(df)}\n")
        f.write(f"  Cupones unicos      : {len(cupones_unicos)}\n")
        if len(df):
            f.write(f"  Total monto         : $ {df['Monto'].sum():,.2f}\n\n")
        f.write("CUPONES (ordenados):\n")
        for i, c in enumerate(cupones_unicos, 1):
            f.write(f"  {i:4d}. {c}\n")
        f.write("\n" + sep + "\n")
    print(f"   OK {informe_path}")

    return excel_path, lista_path, informe_path


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    print("\n" + "=" * 65)
    print("EXTRACTOR DE CUPONES CABAL  v1.0")
    print("=" * 65 + "\n")

    if len(sys.argv) < 2:
        print("Uso: python automatizar_cupones_CABAL.py archivo.pdf")
        print("  o: python automatizar_cupones_CABAL.py archivo.txt\n")
        sys.exit(1)

    archivo = sys.argv[1]
    if not Path(archivo).exists():
        print(f"ERROR: Archivo no encontrado: {archivo}")
        sys.exit(1)

    texto = leer_archivo(archivo)
    df = extraer_cupones(texto)

    if df.empty:
        print("\nAVISO: No se encontraron cupones. Verifica que el archivo sea un resumen CABAL.")
        sys.exit(1)

    excel, lista, informe = generar_salida(df, archivo)

    print("\n[4/4] OK PROCESO COMPLETADO\n")
    print("=" * 65)
    print("ARCHIVOS GENERADOS:")
    print(f"  1. {excel}")
    print("     -> Tabla Fecha | Lote | Cupon | Monto")
    print(f"  2. {lista}")
    print("     -> Lista Fecha|Lote|Cupon|Monto")
    print(f"  3. {informe}")
    print("     -> Resumen y estadisticas")
    print("=" * 65 + "\n")


if __name__ == "__main__":
    main()

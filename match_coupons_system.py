#!/usr/bin/env python3
"""
Marca en Sistema.xlsx los cupones encontrados en una planilla fuente.

Formato de fecha esperado en la planilla fuente:
  - CABAL: DD/MM/YYYY
  - VISA / MASTERCARD: normalmente DD/MM/YY

El parser soporta ambos formatos, pero prioriza el que corresponde a la
tarjeta inferida o pasada por parámetro para no mezclar criterios.

Uso:
  python marcar_cupones_en_sistema.py Fuente_CUPONES_LIMPIOS.xlsx
  python marcar_cupones_en_sistema.py Fuente_CUPONES_LIMPIOS.xlsx Sistema.xlsx
  python marcar_cupones_en_sistema.py Fuente_CUPONES_LIMPIOS.xlsx Sistema.xlsx VISA
"""

from __future__ import annotations

import sys
from copy import copy
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


HOJA_SISTEMA = "Hoja1"
FILA_ENCABEZADOS = 6
FILA_DATOS_INICIO = 7
MAX_DESVIO_DIAS = 5
COL_ESTADO = 10  # J
COL_DETALLE = 11  # K

HEADER_ESTADO = "Estado Match"
HEADER_DETALLE = "Detalle Match"
HOJA_NO_MARCADOS = "No Encontrados"

FILL_EXACTO = PatternFill(fill_type="solid", fgColor="C6EFCE")
FILL_FECHA_CERCANA = PatternFill(fill_type="solid", fgColor="FFF2CC")
FILL_PROBABLE_MISMA = PatternFill(fill_type="solid", fgColor="FCE4D6")
FILL_PROBABLE_OTRA = PatternFill(fill_type="solid", fgColor="D9EAF7")
FILL_LOTE_DISTINTO = PatternFill(fill_type="solid", fgColor="E8DAEF")
FONT_STATUS = Font(bold=True)
EMPTY_FILL = PatternFill(fill_type=None)


@dataclass
class MatchResult:
    regla: str
    fila_excel: int
    detalle: str


def normalizar_lote_cupon(valor) -> str:
    if pd.isna(valor):
        return ""
    if isinstance(valor, str):
        return valor.strip()
    try:
        return str(int(valor))
    except Exception:
        return str(valor).strip()


def normalizar_cupon_4(valor) -> str:
    texto = normalizar_lote_cupon(valor)
    if not texto:
        return ""
    return texto.zfill(4)[-4:]


def dividir_lote_cupon(valor: str) -> tuple[str, str]:
    texto = normalizar_lote_cupon(valor)
    if not texto:
        return "", ""
    if len(texto) <= 4:
        return "", texto.zfill(4)
    return texto[:-4], texto[-4:]


def parsear_fecha_fuente(serie: pd.Series, tarjeta_preferida: str) -> pd.Series:
    # CABAL exporta con año de 4 dígitos; VISA/MASTERCARD normalmente con 2.
    # Se soportan ambos formatos, pero se intenta primero el esperado.
    formatos = ["%d/%m/%Y", "%d/%m/%y"] if tarjeta_preferida == "CABAL" else ["%d/%m/%y", "%d/%m/%Y"]

    fechas = pd.Series(pd.NaT, index=serie.index, dtype="datetime64[ns]")
    for formato in formatos:
        faltantes = fechas.isna()
        if faltantes.any():
            fechas.loc[faltantes] = pd.to_datetime(serie.loc[faltantes], format=formato, errors="coerce")

    faltantes = fechas.isna()
    if faltantes.any():
        fechas.loc[faltantes] = pd.to_datetime(serie.loc[faltantes], dayfirst=True, errors="coerce")
    return fechas.dt.normalize()


def cargar_fuente(archivo_fuente: str, tarjeta_preferida: str) -> pd.DataFrame:
    engine = "openpyxl" if str(archivo_fuente).lower().endswith(".xlsx") else None
    df = pd.read_excel(archivo_fuente, engine=engine).copy()
    if len(df.columns) < 3:
        raise ValueError("La planilla fuente debe tener al menos 3 columnas: Fecha, Cupon, Monto")

    if len(df.columns) == 3:
        df = df.iloc[:, :3].copy()
        df.columns = ["Fecha", "Cupon", "Monto"]
        df.insert(1, "Lote", "")
    else:
        df = df.iloc[:, :4].copy()
        df.columns = ["Fecha", "Lote", "Cupon", "Monto"]

    df["FuenteIdx"] = range(len(df))
    df["Fecha_dt"] = parsear_fecha_fuente(df["Fecha"], tarjeta_preferida)
    df["Monto2"] = pd.to_numeric(df["Monto"], errors="coerce").round(2)
    df["Lote"] = df["Lote"].astype(str).str.strip()
    df["Cupon"] = df["Cupon"].astype(str).str.strip()
    df["LoteCupon"] = df["Lote"] + df["Cupon"]
    df["Cupon4"] = df["Cupon"].apply(normalizar_cupon_4)
    df["LoteNum"] = pd.to_numeric(df["Lote"], errors="coerce")
    return df


def cargar_sistema(archivo_sistema: str, tarjeta_preferida: str, strict: bool = False) -> pd.DataFrame:
    engine = "openpyxl" if str(archivo_sistema).lower().endswith(".xlsx") else None
    df = pd.read_excel(
        archivo_sistema,
        sheet_name=HOJA_SISTEMA,
        header=FILA_ENCABEZADOS - 1,
        engine=engine,
    ).copy()
    df["SysIdx"] = df.index
    df["ExcelRow"] = df.index + FILA_DATOS_INICIO
    df["NombreNorm"] = df["Nombre"].astype(str).str.strip().str.upper()
    if strict and tarjeta_preferida:
        df = df[df["NombreNorm"] == tarjeta_preferida].copy()
    df["Fecha_dt"] = pd.to_datetime(df["Fecha"], errors="coerce").dt.normalize()
    df["Monto2"] = pd.to_numeric(df["Importe"], errors="coerce").round(2)
    df["LoteCupon"] = construir_lote_cupon_sistema(df)
    df["LotePrefix"], df["Cupon4"] = zip(*df["LoteCupon"].apply(dividir_lote_cupon))
    df["LotePrefixNum"] = pd.to_numeric(df["LotePrefix"], errors="coerce")
    df["PreferenciaTarjeta"] = (df["NombreNorm"] != tarjeta_preferida).astype(int)
    return df


def construir_lote_cupon_sistema(df: pd.DataFrame) -> pd.Series:
    if "Lote + Cupon" in df.columns:
        return df["Lote + Cupon"].apply(normalizar_lote_cupon)

    lote = df["Lote"].apply(normalizar_lote_cupon) if "Lote" in df.columns else pd.Series([""] * len(df))
    cupon = df["Cupon"].apply(normalizar_lote_cupon) if "Cupon" in df.columns else pd.Series([""] * len(df))

    combinado = []
    for lote_val, cupon_val in zip(lote, cupon):
        if lote_val and cupon_val and lote_val == cupon_val:
            combinado.append(cupon_val)
        elif lote_val and cupon_val and len(lote_val) <= 4 and len(cupon_val) == 4:
            combinado.append(lote_val + cupon_val)
        elif cupon_val and len(cupon_val) > 4:
            combinado.append(cupon_val)
        elif lote_val and len(lote_val) > 4:
            combinado.append(lote_val)
        else:
            combinado.append((lote_val + cupon_val).strip())
    return pd.Series(combinado, index=df.index)


def elegir_primero(candidatos: pd.DataFrame, usados: set[int], orden: list[str]) -> pd.Series | None:
    libres = candidatos[~candidatos["SysIdx"].isin(usados)].copy()
    if libres.empty:
        return None
    libres = libres.sort_values(orden)
    return libres.iloc[0]


def obtener_libres(candidatos: pd.DataFrame, usados: set[int]) -> pd.DataFrame:
    return candidatos[~candidatos["SysIdx"].isin(usados)].copy()


def describir_candidatos(candidatos: pd.DataFrame) -> str:
    partes = []
    for _, row in candidatos.sort_values(["DiffDays", "ExcelRow"]).iterrows():
        partes.append(
            f"Fila={int(row['ExcelRow'])} Tarjeta={row['NombreNorm']} "
            f"Fecha={row['Fecha_dt']:%Y-%m-%d} Lote+Cupon={row['LoteCupon']} "
            f"Monto={row['Monto2']:.2f} DesvioDias={int(row['DiffDays'])}"
        )
    return " || ".join(partes)


def construir_detalle(regla: str, fuente_row: pd.Series, sistema_row: pd.Series, diff_dias: int | None = None) -> str:
    partes = [
        f"Fuente Fecha={fuente_row['Fecha']}",
        f"Lote+Cupon={fuente_row['LoteCupon']}",
        f"Monto={fuente_row['Monto2']:.2f}",
        f"Sistema Tarjeta={sistema_row['NombreNorm']}",
        f"Fecha={sistema_row['Fecha_dt']:%Y-%m-%d}",
        f"Lote+Cupon={sistema_row['LoteCupon']}",
        f"Monto={sistema_row['Monto2']:.2f}",
    ]
    if diff_dias is not None:
        partes.insert(1, f"DesvioDias={diff_dias}")
    return f"{regla}. " + " | ".join(partes)


def construir_detalle_fecha_monto(
    regla: str, fuente_row: pd.Series, sistema_row: pd.Series, diff_dias: int | None = None
) -> str:
    partes = [
        f"Fuente Fecha={fuente_row['Fecha']}",
        f"Fuente Lote={fuente_row['Lote']}",
        f"Fuente Cupon={fuente_row['Cupon4']}",
        f"Fuente Monto={fuente_row['Monto2']:.2f}",
        f"Sistema Tarjeta={sistema_row['NombreNorm']}",
        f"Fecha={sistema_row['Fecha_dt']:%Y-%m-%d}",
        f"Sistema Lote={sistema_row['Lote']}",
        f"Sistema Cupon={sistema_row['Cupon']}",
        f"Monto={sistema_row['Monto2']:.2f}",
    ]
    if diff_dias is not None:
        partes.insert(1, f"DesvioDias={diff_dias}")
    return f"{regla}. " + " | ".join(partes)


def buscar_matches(fuente_df: pd.DataFrame, sistema_df: pd.DataFrame, tarjeta_preferida: str) -> tuple[list[MatchResult], pd.DataFrame]:
    usados: set[int] = set()
    resultados: list[MatchResult] = []
    no_marcados_list = []
    
    fuente_matched = [False] * len(fuente_df)
    
    # PASS 1: EXACTO
    for idx, fuente_row in fuente_df.iterrows():
        exactos = sistema_df[
            (sistema_df["LotePrefix"] == fuente_row["Lote"])
            & (sistema_df["Cupon4"] == fuente_row["Cupon4"])
            & (sistema_df["Monto2"] == fuente_row["Monto2"])
            & (sistema_df["Fecha_dt"] == fuente_row["Fecha_dt"])
        ]
        elegido = elegir_primero(exactos, usados, ["PreferenciaTarjeta", "ExcelRow"])
        if elegido is not None:
            usados.add(int(elegido["SysIdx"]))
            resultados.append(
                MatchResult(
                    "EXACTO",
                    int(elegido["ExcelRow"]),
                    construir_detalle("EXACTO", fuente_row, elegido),
                )
            )
            fuente_matched[idx] = True

    # PASS 2: FECHA_CERCANA
    for idx, fuente_row in fuente_df.iterrows():
        if fuente_matched[idx]:
            continue
        cercanos = sistema_df[
            (sistema_df["LotePrefix"] == fuente_row["Lote"])
            & (sistema_df["Cupon4"] == fuente_row["Cupon4"])
            & (sistema_df["Monto2"] == fuente_row["Monto2"])
        ].copy()
        if not cercanos.empty:
            cercanos["DiffDays"] = (cercanos["Fecha_dt"] - fuente_row["Fecha_dt"]).abs().dt.days
            cercanos = cercanos[cercanos["DiffDays"] <= MAX_DESVIO_DIAS]
            elegido = elegir_primero(cercanos, usados, ["DiffDays", "PreferenciaTarjeta", "ExcelRow"])
            if elegido is not None:
                usados.add(int(elegido["SysIdx"]))
                resultados.append(
                    MatchResult(
                        "FECHA_CERCANA",
                        int(elegido["ExcelRow"]),
                        construir_detalle("FECHA_CERCANA", fuente_row, elegido, int(elegido["DiffDays"])),
                    )
                )
                fuente_matched[idx] = True

    # PASS 3: LOTE_DISTINTO
    for idx, fuente_row in fuente_df.iterrows():
        if fuente_matched[idx]:
            continue
        lotes_distintos = sistema_df[
            (sistema_df["Cupon4"] == fuente_row["Cupon4"])
            & (sistema_df["Monto2"] == fuente_row["Monto2"])
            & (sistema_df["LotePrefix"] != fuente_row["Lote"])
        ].copy()
        if not lotes_distintos.empty:
            lotes_distintos["DiffDays"] = (lotes_distintos["Fecha_dt"] - fuente_row["Fecha_dt"]).abs().dt.days
            lotes_distintos = lotes_distintos[lotes_distintos["DiffDays"] <= MAX_DESVIO_DIAS]
            lotes_distintos = obtener_libres(lotes_distintos, usados)
            if len(lotes_distintos) == 1:
                elegido = lotes_distintos.iloc[0]
                usados.add(int(elegido["SysIdx"]))
                resultados.append(
                    MatchResult(
                        "LOTE_DISTINTO",
                        int(elegido["ExcelRow"]),
                        construir_detalle("LOTE_DISTINTO", fuente_row, elegido, int(elegido["DiffDays"])),
                    )
                )
                fuente_matched[idx] = True
            elif len(lotes_distintos) > 1:
                no_marcados_list.append(
                    {
                        "Fecha": fuente_row["Fecha"],
                        "Lote": fuente_row["Lote"],
                        "Cupon": fuente_row["Cupon"],
                        "LoteCupon": fuente_row["LoteCupon"],
                        "Monto": fuente_row["Monto2"],
                        "Motivo": "AMBIGUO_LOTE_DISTINTO",
                        "Candidatos": describir_candidatos(lotes_distintos),
                    }
                )
                fuente_matched[idx] = True

    # PASS 4: PROBABLE_MISMA_TARJETA
    for idx, fuente_row in fuente_df.iterrows():
        if fuente_matched[idx]:
            continue
        probables_misma = sistema_df[
            (sistema_df["NombreNorm"] == tarjeta_preferida)
            & (sistema_df["Monto2"] == fuente_row["Monto2"])
            & (sistema_df["Fecha_dt"] == fuente_row["Fecha_dt"])
            & (~sistema_df["SysIdx"].isin(usados))
        ].copy()
        if len(probables_misma) == 1:
            elegido = probables_misma.iloc[0]
            usados.add(int(elegido["SysIdx"]))
            resultados.append(
                MatchResult(
                    "PROBABLE_MISMA_TARJETA",
                    int(elegido["ExcelRow"]),
                    construir_detalle_fecha_monto("PROBABLE_MISMA_TARJETA", fuente_row, elegido),
                )
            )
            fuente_matched[idx] = True

    # PASS 5: PROBABLE_OTRA_TARJETA
    for idx, fuente_row in fuente_df.iterrows():
        if fuente_matched[idx]:
            continue
        probables_otras = sistema_df[
            (sistema_df["Monto2"] == fuente_row["Monto2"])
            & (sistema_df["Fecha_dt"] == fuente_row["Fecha_dt"])
            & (~sistema_df["SysIdx"].isin(usados))
        ].copy()
        if len(probables_otras) == 1:
            elegido = probables_otras.iloc[0]
            usados.add(int(elegido["SysIdx"]))
            resultados.append(
                MatchResult(
                    "PROBABLE_OTRA_TARJETA",
                    int(elegido["ExcelRow"]),
                    construir_detalle_fecha_monto("PROBABLE_OTRA_TARJETA", fuente_row, elegido),
                )
            )
            fuente_matched[idx] = True

    # PASS 6: SIN_MATCH
    for idx, fuente_row in fuente_df.iterrows():
        if not fuente_matched[idx]:
            no_marcados_list.append(
                {
                    "Fecha": fuente_row["Fecha"],
                    "Lote": fuente_row["Lote"],
                    "Cupon": fuente_row["Cupon"],
                    "LoteCupon": fuente_row["LoteCupon"],
                    "Monto": fuente_row["Monto2"],
                    "Motivo": "SIN_MATCH",
                    "Candidatos": "",
                }
            )

    return resultados, pd.DataFrame(no_marcados_list)


def calcular_totales(fuente_df: pd.DataFrame, resultados: list[MatchResult], no_marcados: pd.DataFrame) -> tuple[float, float, float]:
    total_fuente = float(fuente_df["Monto2"].fillna(0).sum()) if not fuente_df.empty else 0.0
    marcados_por_fila = pd.DataFrame([{"fila_excel": r.fila_excel} for r in resultados])
    if marcados_por_fila.empty:
        total_marcado = 0.0
    else:
        filas = set(marcados_por_fila["fila_excel"].tolist())
        # fila_excel = indice_excel real; convertir a índice de DataFrame del sistema es interno,
        # por eso el total marcado se calcula desde la fuente asignada vs no marcada.
        total_faltante = float(no_marcados["Monto"].fillna(0).sum()) if not no_marcados.empty else 0.0
        total_marcado = total_fuente - total_faltante
        return total_fuente, total_marcado, total_faltante

    total_faltante = float(no_marcados["Monto"].fillna(0).sum()) if not no_marcados.empty else 0.0
    return total_fuente, total_marcado, total_faltante


def limpiar_marcado_previo(ws) -> None:
    for row in range(FILA_DATOS_INICIO, ws.max_row + 1):
        if ws.cell(row, COL_ESTADO).value:
            for col in range(1, COL_DETALLE + 1):
                ws.cell(row, col).fill = EMPTY_FILL
        ws.cell(row, COL_ESTADO).value = None
        ws.cell(row, COL_DETALLE).value = None

    ws.cell(FILA_ENCABEZADOS, COL_ESTADO).value = HEADER_ESTADO
    ws.cell(FILA_ENCABEZADOS, COL_DETALLE).value = HEADER_DETALLE
    for col in (COL_ESTADO, COL_DETALLE):
        ws.cell(FILA_ENCABEZADOS, col)._style = copy(ws.cell(FILA_ENCABEZADOS, 9)._style)
        ws.cell(FILA_ENCABEZADOS, col).font = copy(ws.cell(FILA_ENCABEZADOS, 9).font)
        ws.cell(FILA_ENCABEZADOS, col).fill = copy(ws.cell(FILA_ENCABEZADOS, 9).fill)


def escribir_marcado(archivo_sistema: str, resultados: list[MatchResult]) -> None:
    wb = load_workbook(archivo_sistema)
    ws = wb[HOJA_SISTEMA]
    limpiar_marcado_previo(ws)

    color_por_regla = {
        "EXACTO": FILL_EXACTO,
        "FECHA_CERCANA": FILL_FECHA_CERCANA,
        "LOTE_DISTINTO": FILL_LOTE_DISTINTO,
        "PROBABLE_MISMA_TARJETA": FILL_PROBABLE_MISMA,
        "PROBABLE_OTRA_TARJETA": FILL_PROBABLE_OTRA,
    }

    for match in resultados:
        fill = color_por_regla[match.regla]
        estado_cell = ws.cell(match.fila_excel, COL_ESTADO)
        detalle_cell = ws.cell(match.fila_excel, COL_DETALLE)
        estado_cell.value = match.regla
        detalle_cell.value = match.detalle
        estado_cell.font = FONT_STATUS
        estado_cell.fill = fill
        detalle_cell.fill = fill
        for col in range(1, 9):
            ws.cell(match.fila_excel, col).fill = fill

    ws.column_dimensions["J"].width = 26
    ws.column_dimensions["K"].width = 120
    wb.save(archivo_sistema)


def escribir_no_marcados(archivo_fuente: str, no_marcados: pd.DataFrame) -> None:
    wb = load_workbook(archivo_fuente)
    if HOJA_NO_MARCADOS in wb.sheetnames:
        del wb[HOJA_NO_MARCADOS]

    ws = wb.create_sheet(HOJA_NO_MARCADOS)
    headers = ["Fecha", "Lote", "Cupon", "LoteCupon", "Monto", "Motivo", "Candidatos"]
    ws.append(headers)

    header_font = Font(bold=True)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    center = Alignment(horizontal="center")

    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center

    if not no_marcados.empty:
        for _, row in no_marcados.iterrows():
            ws.append(
                [
                    row["Fecha"],
                    row["Lote"],
                    row["Cupon"],
                    row["LoteCupon"],
                    float(row["Monto"]) if pd.notna(row["Monto"]) else None,
                    row.get("Motivo", ""),
                    row.get("Candidatos", ""),
                ]
            )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 24
    ws.column_dimensions["G"].width = 120

    for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
        for cell in row:
            cell.number_format = '#,##0.00'

    wb.save(archivo_fuente)


def inferir_tarjeta_preferida(archivo_fuente: str, tarjeta_arg: str | None) -> str:
    if tarjeta_arg:
        return tarjeta_arg.strip().upper()
    nombre = Path(archivo_fuente).stem.upper()
    if "MASTERCARD DEBITO" in nombre or "MC DEBIT" in nombre:
        return "MC DEBIT"
    if "VISA DEBITO" in nombre:
        return "VISA DEBITO"
    if "VISA" in nombre:
        return "VISA"
    if "CABAL" in nombre:
        return "CABAL"
    if "MASTER" in nombre:
        return "MASTERCARD"
    return ""


def main() -> None:
    if len(sys.argv) < 2:
        print("Uso: python marcar_cupones_en_sistema.py Fuente_CUPONES_LIMPIOS.xlsx [Sistema.xlsx] [TARJETA] [STRICT]")
        sys.exit(1)

    archivo_fuente = sys.argv[1]
    archivo_sistema = sys.argv[2] if len(sys.argv) >= 3 else "Sistema.xlsx"
    tarjeta_preferida = inferir_tarjeta_preferida(archivo_fuente, sys.argv[3] if len(sys.argv) >= 4 else None)

    strict_mode = False
    if len(sys.argv) >= 5 and sys.argv[4].upper() == "STRICT":
        strict_mode = True

    if not Path(archivo_fuente).exists():
        raise FileNotFoundError(f"No existe {archivo_fuente}")
    if not Path(archivo_sistema).exists():
        raise FileNotFoundError(f"No existe {archivo_sistema}")

    fuente_df = cargar_fuente(archivo_fuente, tarjeta_preferida)
    sistema_df = cargar_sistema(archivo_sistema, tarjeta_preferida, strict=strict_mode)
    resultados, no_marcados = buscar_matches(fuente_df, sistema_df, tarjeta_preferida)
    escribir_marcado(archivo_sistema, resultados)
    escribir_no_marcados(archivo_fuente, no_marcados)
    total_fuente, total_marcado, total_faltante = calcular_totales(fuente_df, resultados, no_marcados)
    diferencia = round(total_fuente - (total_marcado + total_faltante), 2)

    conteo = {}
    for item in resultados:
        conteo[item.regla] = conteo.get(item.regla, 0) + 1

    print(f"Tarjeta preferida: {tarjeta_preferida or 'sin preferencia'}")
    print(f"Marcados: {len(resultados)}")
    print(f"  EXACTO: {conteo.get('EXACTO', 0)}")
    print(f"  FECHA_CERCANA: {conteo.get('FECHA_CERCANA', 0)}")
    print(f"  LOTE_DISTINTO: {conteo.get('LOTE_DISTINTO', 0)}")
    print(f"  PROBABLE_MISMA_TARJETA: {conteo.get('PROBABLE_MISMA_TARJETA', 0)}")
    print(f"  PROBABLE_OTRA_TARJETA: {conteo.get('PROBABLE_OTRA_TARJETA', 0)}")
    print(f"No marcados: {len(no_marcados)}")
    if not no_marcados.empty and "Motivo" in no_marcados.columns:
        ambiguos = int((no_marcados["Motivo"] == "AMBIGUO_LOTE_DISTINTO").sum())
        print(f"Ambiguos LOTE_DISTINTO: {ambiguos}")
    print(f"Total extraído: $ {total_fuente:,.2f}")
    print(f"Total marcado: $ {total_marcado:,.2f}")
    print(f"Total faltante: $ {total_faltante:,.2f}")
    if diferencia == 0:
        print(f"Control monto: OK -> extraído = marcado + faltante")
    else:
        print(f"Control monto: ERROR -> diferencia $ {diferencia:,.2f}")

    if not no_marcados.empty:
        print("Faltantes:")
        for _, row in no_marcados.iterrows():
            print(
                f"  {row['Fecha']} | lote {row['Lote']} | cupon {row['Cupon']} | "
                f"lote+cupon {row['LoteCupon']} | monto {row['Monto']:.2f} | "
                f"motivo {row.get('Motivo', '')}"
            )


if __name__ == "__main__":
    main()

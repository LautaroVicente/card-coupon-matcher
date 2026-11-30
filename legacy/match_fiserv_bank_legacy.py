from __future__ import annotations

from collections import Counter, defaultdict, deque
from dataclasses import dataclass
from datetime import datetime, date
import os
from typing import Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


FISERV_FILE = "Fiserv.xlsx"
FISERV_PREV_FILE = "Fiserv mes anterior.xlsx"
FISERV_MARKED_FILE = "Fiserv_marcado.xlsx"
SISTEMA_FILE = "Sistema.xlsx"
OUTPUT_FILE = "Sistema_marcado.xlsx"
BANK_FILE = "Banco.xlsx"
BANK_REPORT_FILE = "Fiserv_no_banco.xlsx"


GREEN_FILL = PatternFill(fill_type="solid", fgColor="C6EFCE")
YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")
ORANGE_FILL = PatternFill(fill_type="solid", fgColor="FCE4D6")
RED_FILL = PatternFill(fill_type="solid", fgColor="F4CCCC")
TITLE_FILL = PatternFill(fill_type="solid", fgColor="1F4E78")
SECTION_FILL = PatternFill(fill_type="solid", fgColor="D9EAF7")
LABEL_FILL = PatternFill(fill_type="solid", fgColor="F4F8FB")
VALUE_FILL = PatternFill(fill_type="solid", fgColor="FFFFFF")
OK_FILL = PatternFill(fill_type="solid", fgColor="E2F0D9")
WARN_FILL = PatternFill(fill_type="solid", fgColor="FFF2CC")
ALERT_FILL = PatternFill(fill_type="solid", fgColor="FDE9D9")
THIN_BORDER = Border(
    left=Side(style="thin", color="B7C9D6"),
    right=Side(style="thin", color="B7C9D6"),
    top=Side(style="thin", color="B7C9D6"),
    bottom=Side(style="thin", color="B7C9D6"),
)


@dataclass(frozen=True)
class FiservRow:
    row: int
    fecha: date
    lote3: int
    cupon4: int
    combo: int
    monto: float


@dataclass(frozen=True)
class SistemaRow:
    row: int
    fecha: date
    monto: float
    lote_raw: Optional[int]
    cupon_raw: Optional[int]
    solo_cupon: Optional[int]
    combo: Optional[int]
    cupon4: Optional[int]


@dataclass(frozen=True)
class BankRow:
    row: int
    fecha: date
    concepto: str
    monto: float


@dataclass
class MatchResult:
    stage: str
    confidence: str
    fiserv: FiservRow
    sistema: SistemaRow

    @property
    def diff_days(self) -> int:
        return abs((self.sistema.fecha - self.fiserv.fecha).days)


def to_int(value) -> Optional[int]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return int(value)
    digits = "".join(ch for ch in str(value).strip() if ch.isdigit())
    return int(digits) if digits else None


def normalize_header(value) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def header_matches(value: str, expected: str) -> bool:
    return expected in value


def parse_excel_date(value) -> Optional[date]:
    if value in (None, ""):
        return None
    if hasattr(value, "date"):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        text = value.strip()
        tokens = [text] + text.replace("  ", " ").split()
        for token in tokens:
            for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y", "%d/%m/%y"):
                try:
                    return datetime.strptime(token, fmt).date()
                except ValueError:
                    continue
    return None


def find_fiserv_layout() -> Tuple[str, int, Dict[str, int]]:
    wb = load_workbook(FISERV_FILE, data_only=True, read_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(1, min(ws.max_row, 60) + 1):
            headers = [normalize_header(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 12) + 1)]
            columns: Dict[str, int] = {}
            for idx, header in enumerate(headers, start=1):
                if "fecha" not in columns and header_matches(header, "fecha oper"):
                    columns["fecha"] = idx
                elif "lote" not in columns and header == "lote":
                    columns["lote"] = idx
                elif "cupon" not in columns and header == "cupon":
                    columns["cupon"] = idx
                elif "monto" not in columns and header_matches(header, "ventas c/desc"):
                    columns["monto"] = idx
            if len(columns) == 4:
                return sheet_name, r, columns
    raise ValueError("No se encontro una hoja detallada de Fiserv con columnas Fecha/Lote/Cupon/Ventas.")


def find_sistema_layout() -> Tuple[str, int, Dict[str, int]]:
    wb = load_workbook(SISTEMA_FILE, data_only=True, read_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(1, min(ws.max_row, 30) + 1):
            headers = [normalize_header(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 15) + 1)]
            columns: Dict[str, int] = {}
            for idx, header in enumerate(headers, start=1):
                if "tarjeta" not in columns and header == "tarjeta":
                    columns["tarjeta"] = idx
                elif "lote" not in columns and header == "lote":
                    columns["lote"] = idx
                elif "cupon" not in columns and header == "cupon":
                    columns["cupon"] = idx
                elif "fecha" not in columns and header == "fecha":
                    columns["fecha"] = idx
                elif "importe" not in columns and header == "importe":
                    columns["importe"] = idx
                elif "solo_cupon" not in columns and header == "solo cupon":
                    columns["solo_cupon"] = idx
            if all(key in columns for key in ("tarjeta", "lote", "cupon", "fecha", "importe")):
                return sheet_name, r, columns
    raise ValueError("No se encontro una hoja de Sistema con columnas Tarjeta/Lote/Cupon/Fecha/Importe.")


def parse_fiserv_file(path: str) -> List[FiservRow]:
    wb = load_workbook(path, data_only=True)
    sheet_name, header_row, columns = find_fiserv_layout() if path == FISERV_FILE else find_fiserv_layout_from_path(path)
    ws = wb[sheet_name]
    rows: List[FiservRow] = []
    for r in range(header_row + 1, ws.max_row + 1):
        fecha_value = ws.cell(r, columns["fecha"]).value
        fecha = parse_excel_date(fecha_value)
        if fecha is None:
            continue
        
        monto_value = ws.cell(r, columns["monto"]).value
        if monto_value is None:
            continue
            
        if columns.get("lote", -1) != -1:
            lote = to_int(ws.cell(r, columns["lote"]).value) or 0
        else:
            lote = 0
            
        if columns.get("cupon", -1) != -1:
            cupon = to_int(ws.cell(r, columns["cupon"]).value) or 0
        else:
            cupon = 0
            
        monto = round(float(monto_value), 2)
        lote3 = lote % 1000
        cupon4 = cupon % 10000
        rows.append(
            FiservRow(
                row=r,
                fecha=fecha,
                lote3=lote3,
                cupon4=cupon4,
                combo=lote3 * 10000 + cupon4,
                monto=monto,
            )
        )
    return rows


def find_fiserv_layout_from_path(path: str) -> Tuple[str, int, Dict[str, int]]:
    wb = load_workbook(path, data_only=True, read_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(1, min(ws.max_row, 60) + 1):
            headers = [normalize_header(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 12) + 1)]
            columns: Dict[str, int] = {}
            for idx, header in enumerate(headers, start=1):
                if "fecha" not in columns and (header_matches(header, "fecha oper") or header == "fecha"):
                    columns["fecha"] = idx
                elif "lote" not in columns and header == "lote":
                    columns["lote"] = idx
                elif "cupon" not in columns and header == "cupon":
                    columns["cupon"] = idx
                elif "monto" not in columns and (header_matches(header, "ventas c/desc") or header == "importe"):
                    columns["monto"] = idx
            if "fecha" in columns and "monto" in columns:
                if "lote" not in columns:
                    columns["lote"] = -1
                if "cupon" not in columns:
                    columns["cupon"] = -1
                return sheet_name, r, columns
    raise ValueError(f"No se encontro una hoja detallada de Fiserv con columnas Fecha/Lote/Cupon/Ventas en {path}.")


def parse_fiserv() -> List[FiservRow]:
    return parse_fiserv_file(FISERV_FILE)


def parse_sistema() -> List[SistemaRow]:
    wb = load_workbook(SISTEMA_FILE, data_only=True)
    sheet_name, header_row, columns = find_sistema_layout()
    ws = wb[sheet_name]
    rows: List[SistemaRow] = []
    for r in range(header_row + 1, ws.max_row + 1):
        fecha_value = ws.cell(r, columns["fecha"]).value
        monto_value = ws.cell(r, columns["importe"]).value
        if fecha_value is None or monto_value is None:
            continue
        fecha = parse_excel_date(fecha_value)
        if fecha is None:
            continue
        lote_raw = to_int(ws.cell(r, columns["lote"]).value)
        cupon_raw = to_int(ws.cell(r, columns["cupon"]).value)
        solo_cupon_col = columns.get("solo_cupon")
        solo_cupon = to_int(ws.cell(r, solo_cupon_col).value) if solo_cupon_col is not None else None
        combo = cupon_raw if cupon_raw is not None else lote_raw
        cupon4 = solo_cupon if solo_cupon is not None else (combo % 10000 if combo else None)
        rows.append(
            SistemaRow(
                row=r,
                fecha=fecha,
                monto=round(float(monto_value), 2),
                lote_raw=lote_raw,
                cupon_raw=cupon_raw,
                solo_cupon=solo_cupon,
                combo=combo,
                cupon4=cupon4,
            )
        )
    return rows


def parse_bank() -> List[BankRow]:
    wb = load_workbook(BANK_FILE, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows: List[BankRow] = []
    for r in range(2, ws.max_row + 1):
        fecha_value = ws.cell(r, 1).value
        concepto = ws.cell(r, 2).value
        monto_value = ws.cell(r, 7).value
        if monto_value is None:
            monto_value = ws.cell(r, 3).value
        if fecha_value is None or monto_value is None:
            continue
        fecha = parse_excel_date(fecha_value)
        if fecha is None:
            continue
        rows.append(
            BankRow(
                row=r,
                fecha=fecha,
                concepto=str(concepto or ""),
                monto=round(float(monto_value), 2),
            )
        )
    return rows


def hopcroft_karp(left_nodes: List[int], right_nodes: List[int], edges: Dict[int, List[int]]) -> Dict[int, int]:
    inf = 10**9
    pair_u = {u: None for u in left_nodes}
    pair_v = {v: None for v in right_nodes}
    dist: Dict[int, int] = {}

    def bfs() -> bool:
        queue: deque[int] = deque()
        min_dist = inf
        for u in left_nodes:
            if pair_u[u] is None:
                dist[u] = 0
                queue.append(u)
            else:
                dist[u] = inf
        while queue:
            u = queue.popleft()
            if dist[u] >= min_dist:
                continue
            for v in edges.get(u, []):
                mate = pair_v[v]
                if mate is None:
                    min_dist = dist[u] + 1
                elif dist[mate] == inf:
                    dist[mate] = dist[u] + 1
                    queue.append(mate)
        return min_dist != inf

    def dfs(u: int) -> bool:
        for v in edges.get(u, []):
            mate = pair_v[v]
            if mate is None or (dist.get(mate, inf) == dist[u] + 1 and dfs(mate)):
                pair_u[u] = v
                pair_v[v] = u
                return True
        dist[u] = inf
        return False

    while bfs():
        for u in left_nodes:
            if pair_u[u] is None:
                dfs(u)
    return {u: v for u, v in pair_u.items() if v is not None}


def run_stage(
    stage_name: str,
    confidence: str,
    fiserv_ids: Iterable[int],
    sistema_ids: Iterable[int],
    fiserv_by_id: Dict[int, FiservRow],
    sistema_by_id: Dict[int, SistemaRow],
    index_builder,
) -> List[MatchResult]:
    stage_matches: List[MatchResult] = []
    left_nodes: List[int] = []
    right_candidates: set[int] = set()
    edges: Dict[int, List[int]] = {}

    index = index_builder(sistema_ids, sistema_by_id)
    for fid in fiserv_ids:
        frow = fiserv_by_id[fid]
        cands = index(frow)
        if cands:
            left_nodes.append(fid)
            edges[fid] = cands
            right_candidates.update(cands)

    matches = hopcroft_karp(left_nodes, list(right_candidates), edges)
    for fid, sid in matches.items():
        stage_matches.append(
            MatchResult(
                stage=stage_name,
                confidence=confidence,
                fiserv=fiserv_by_id[fid],
                sistema=sistema_by_id[sid],
            )
        )
    return stage_matches


def exact_combo_builder(max_days: int):
    def builder(sistema_ids: Iterable[int], sistema_by_id: Dict[int, SistemaRow]):
        by_key: Dict[tuple[Optional[int], float], List[int]] = defaultdict(list)
        for sid in sistema_ids:
            srow = sistema_by_id[sid]
            by_key[(srow.combo, srow.monto)].append(sid)

        def lookup(frow: FiservRow) -> List[int]:
            out = []
            for sid in by_key.get((frow.combo, frow.monto), []):
                if abs((sistema_by_id[sid].fecha - frow.fecha).days) <= max_days:
                    out.append(sid)
            return out

        return lookup

    return builder


def coupon4_builder(max_days: int):
    def builder(sistema_ids: Iterable[int], sistema_by_id: Dict[int, SistemaRow]):
        by_key: Dict[tuple[Optional[int], float], List[int]] = defaultdict(list)
        for sid in sistema_ids:
            srow = sistema_by_id[sid]
            by_key[(srow.cupon4, srow.monto)].append(sid)

        def lookup(frow: FiservRow) -> List[int]:
            out = []
            for sid in by_key.get((frow.cupon4, frow.monto), []):
                if abs((sistema_by_id[sid].fecha - frow.fecha).days) <= max_days:
                    out.append(sid)
            return out

        return lookup

    return builder


def amount_builder(max_days: int):
    def builder(sistema_ids: Iterable[int], sistema_by_id: Dict[int, SistemaRow]):
        by_amount: Dict[float, List[int]] = defaultdict(list)
        for sid in sistema_ids:
            srow = sistema_by_id[sid]
            by_amount[srow.monto].append(sid)

        def lookup(frow: FiservRow) -> List[int]:
            out = []
            for sid in by_amount.get(frow.monto, []):
                if abs((sistema_by_id[sid].fecha - frow.fecha).days) <= max_days:
                    out.append(sid)
            return out

        return lookup

    return builder


def nearest_amount_candidates(unmatched_fiserv: List[FiservRow], sistema_rows: List[SistemaRow]) -> Dict[int, Optional[SistemaRow]]:
    by_amount: Dict[float, List[SistemaRow]] = defaultdict(list)
    for row in sistema_rows:
        by_amount[row.monto].append(row)

    out: Dict[int, Optional[SistemaRow]] = {}
    for frow in unmatched_fiserv:
        cands = by_amount.get(frow.monto, [])
        if not cands:
            out[frow.row] = None
            continue
        cands = sorted(cands, key=lambda s: (abs((s.fecha - frow.fecha).days), s.row))
        out[frow.row] = cands[0]
    return out


def match_to_bank(
    fiserv_rows: List[FiservRow],
    bank_rows: List[BankRow],
    max_days: int = 7,
    tolerance: float = 5.0,
) -> tuple[Dict[int, BankRow], List[FiservRow], List[BankRow]]:
    matched: Dict[int, BankRow] = {}
    used_bank_rows: set[int] = set()
    unmatched: List[FiservRow] = []

    for frow in sorted(fiserv_rows, key=lambda row: (row.fecha, row.row)):
        candidates = []
        for brow in bank_rows:
            if brow.row in used_bank_rows:
                continue
            days = (brow.fecha - frow.fecha).days
            if 0 <= days <= max_days:
                diff = abs(brow.monto - frow.monto)
                if diff <= tolerance:
                    candidates.append((diff, days, brow))
                    
        if not candidates:
            unmatched.append(frow)
            continue
            
        candidates.sort(key=lambda x: (x[0], x[1], x[2].row))
        best_brow = candidates[0][2]
        matched[frow.row] = best_brow
        used_bank_rows.add(best_brow.row)

    remaining_bank = [brow for brow in bank_rows if brow.row not in used_bank_rows]
    return matched, unmatched, remaining_bank


def write_summary_pair(ws, row: int, label: str, value, value_format: Optional[str] = None, fill: Optional[PatternFill] = None) -> None:
    ws.cell(row, 1).value = label
    ws.cell(row, 2).value = value
    ws.cell(row, 1).fill = LABEL_FILL
    ws.cell(row, 2).fill = fill or VALUE_FILL
    ws.cell(row, 1).font = Font(bold=True, color="1F1F1F")
    ws.cell(row, 2).font = Font(bold=True, color="1F1F1F")
    ws.cell(row, 1).border = THIN_BORDER
    ws.cell(row, 2).border = THIN_BORDER
    ws.cell(row, 1).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row, 2).alignment = Alignment(horizontal="right", vertical="center")
    if value_format:
        ws.cell(row, 2).number_format = value_format


def write_pending_detail_header(ws, row: int) -> None:
    headers = [
        "Fila Fiserv",
        "Fecha",
        "Lote",
        "Cupon",
        "Monto",
        "Estado",
        "Fila Sistema sugerida",
        "Fecha Sistema",
        "Monto Sistema",
    ]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row, col)
        cell.value = header
        cell.fill = SECTION_FILL
        cell.font = Font(bold=True, color="1F1F1F")
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")


def write_pending_detail_row(
    ws,
    row_number: int,
    fiserv_row: FiservRow,
    suggested_row: Optional[SistemaRow],
) -> None:
    values = [
        fiserv_row.row,
        fiserv_row.fecha,
        fiserv_row.lote3,
        fiserv_row.cupon4,
        fiserv_row.monto,
        "Pendiente revisar" if suggested_row is not None else "Sin candidato monto",
        suggested_row.row if suggested_row is not None else None,
        suggested_row.fecha if suggested_row is not None else None,
        suggested_row.monto if suggested_row is not None else None,
    ]
    for col, value in enumerate(values, start=1):
        cell = ws.cell(row_number, col)
        cell.value = value
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = ORANGE_FILL if suggested_row is not None else ALERT_FILL
        if col in (2, 8) and value is not None:
            cell.number_format = "dd/mm/yyyy"
        if col in (5, 9) and value is not None:
            cell.number_format = "#,##0.00"


def build_summary_sheet(
    wb,
    counts: Counter,
    fiserv_total_rows: int,
    matched_rows: int,
    fiserv_total_amount: float,
    marked_total_amount: float,
    diff_total_amount: float,
    review_candidates: Dict[FiservRow, Optional[SistemaRow]],
) -> None:
    summary_name = "Cruce Fiserv"
    if summary_name in wb.sheetnames:
        del wb[summary_name]
    summary = wb.create_sheet(summary_name)

    summary.merge_cells("A1:B1")
    summary["A1"] = "Resumen Cruce Fiserv"
    summary["A1"].fill = TITLE_FILL
    summary["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    summary["A1"].alignment = Alignment(horizontal="center", vertical="center")
    summary["A1"].border = THIN_BORDER

    summary.merge_cells("A2:B2")
    summary["A2"] = "Control de marcacion entre Fiserv y Sistema"
    summary["A2"].fill = SECTION_FILL
    summary["A2"].font = Font(italic=True, color="1F1F1F")
    summary["A2"].alignment = Alignment(horizontal="center", vertical="center")
    summary["A2"].border = THIN_BORDER

    pending_with_amount = sum(1 for candidate in review_candidates.values() if candidate is not None)
    pending_without_amount = sum(1 for candidate in review_candidates.values() if candidate is None)
    status_text = "OK - Total marcado igual a Fiserv" if diff_total_amount == 0 else "REVISAR - Diferencia pendiente"
    status_fill = OK_FILL if diff_total_amount == 0 else ALERT_FILL

    write_summary_pair(summary, 4, "Estado final", status_text, fill=status_fill)
    write_summary_pair(summary, 5, "Total Fiserv", fiserv_total_rows, fill=VALUE_FILL)
    write_summary_pair(summary, 6, "Marcados", matched_rows, fill=VALUE_FILL)
    write_summary_pair(summary, 7, "Exactos", counts["EXACTO"], fill=OK_FILL)
    write_summary_pair(summary, 8, "Cupon4 + monto + fecha", counts["CUPON4"], fill=OK_FILL)
    write_summary_pair(summary, 9, "Monto + fecha", counts["MONTO_FECHA"], fill=WARN_FILL)
    write_summary_pair(summary, 10, "Pendientes revisar", pending_with_amount, fill=WARN_FILL)
    write_summary_pair(summary, 11, "Sin candidato monto", pending_without_amount, fill=ALERT_FILL)
    write_summary_pair(summary, 13, "Monto total Fiserv", fiserv_total_amount, "#,##0.00", VALUE_FILL)
    write_summary_pair(summary, 14, "Monto total marcado", marked_total_amount, "#,##0.00", VALUE_FILL)
    write_summary_pair(summary, 15, "Diferencia", diff_total_amount, "#,##0.00", status_fill)

    detail_start_row = 17
    summary.merge_cells(f"A{detail_start_row}:I{detail_start_row}")
    summary[f"A{detail_start_row}"] = "Detalle de cupones de Fiserv no encontrados en Sistema"
    summary[f"A{detail_start_row}"].fill = SECTION_FILL
    summary[f"A{detail_start_row}"].font = Font(bold=True, color="1F1F1F")
    summary[f"A{detail_start_row}"].alignment = Alignment(horizontal="center", vertical="center")
    summary[f"A{detail_start_row}"].border = THIN_BORDER

    detail_header_row = detail_start_row + 1
    write_pending_detail_header(summary, detail_header_row)

    row = detail_header_row + 1
    for fiserv_row in sorted(review_candidates, key=lambda item: item.row):
        write_pending_detail_row(summary, row, fiserv_row, review_candidates[fiserv_row])
        row += 1

    criteria_title_row = row + 1
    summary.merge_cells(f"A{criteria_title_row}:I{criteria_title_row}")
    summary[f"A{criteria_title_row}"] = "Criterios usados"
    summary[f"A{criteria_title_row}"].fill = SECTION_FILL
    summary[f"A{criteria_title_row}"].font = Font(bold=True, color="1F1F1F")
    summary[f"A{criteria_title_row}"].alignment = Alignment(horizontal="center", vertical="center")
    summary[f"A{criteria_title_row}"].border = THIN_BORDER

    criteria_rows = [
        "1. Exacto: lote + cupon + monto, admitiendo desplazamiento de fecha.",
        "2. Cupon4: cupon final + monto + fecha cercana.",
        "3. Monto + fecha: mismo monto y misma fecha.",
        "4. Los pendientes se revisan solo contra filas libres de Sistema.",
        "5. Los no encontrados quedan detallados en esta hoja y marcados en naranja en Fiserv.",
    ]
    row = criteria_title_row + 1
    for text in criteria_rows:
        summary.merge_cells(f"A{row}:I{row}")
        summary[f"A{row}"] = text
        summary[f"A{row}"].fill = LABEL_FILL
        summary[f"A{row}"].border = THIN_BORDER
        summary[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="center")
        row += 1

    summary.column_dimensions["A"].width = 32
    summary.column_dimensions["B"].width = 14
    summary.column_dimensions["C"].width = 12
    summary.column_dimensions["D"].width = 12
    summary.column_dimensions["E"].width = 14
    summary.column_dimensions["F"].width = 20
    summary.column_dimensions["G"].width = 20
    summary.column_dimensions["H"].width = 14
    summary.column_dimensions["I"].width = 14
    for current_row in range(1, row):
        summary.row_dimensions[current_row].height = 22


def highlight_unmatched_fiserv(unmatched: List[FiservRow]) -> str:
    wb = load_workbook(FISERV_FILE)
    sheet_name, _, _ = find_fiserv_layout()
    ws = wb[sheet_name]
    for fiserv_row in unmatched:
        for col in range(1, ws.max_column + 1):
            ws.cell(fiserv_row.row, col).fill = ORANGE_FILL
    try:
        wb.save(FISERV_FILE)
        return FISERV_FILE
    except PermissionError:
        wb.save(FISERV_MARKED_FILE)
        return FISERV_MARKED_FILE


def highlight_unmatched_current_fiserv(unmatched: List[FiservRow]) -> str:
    wb = load_workbook(FISERV_FILE)
    sheet_name, _, columns = find_fiserv_layout()
    monto_col = columns["monto"]
    ws = wb[sheet_name]
    for fiserv_row in unmatched:
        ws.cell(fiserv_row.row, monto_col).fill = ORANGE_FILL
    try:
        wb.save(FISERV_FILE)
        return FISERV_FILE
    except PermissionError:
        wb.save(FISERV_MARKED_FILE)
        return FISERV_MARKED_FILE


def build_bank_report(
    prev_rows: List[FiservRow],
    current_rows: List[FiservRow],
    bank_rows: List[BankRow],
    max_days: int = 7,
) -> str:
    wb = load_workbook(FISERV_FILE)
    if "Reporte Banco" in wb.sheetnames:
        del wb["Reporte Banco"]
    ws = wb.create_sheet("Reporte Banco")

    all_rows = prev_rows + current_rows
    source_by_row: Dict[int, str] = {row.row: "Mes anterior" for row in prev_rows}
    source_by_row.update({row.row: "Septiembre" for row in current_rows})
    matched, unmatched, remaining_bank = match_to_bank(all_rows, bank_rows, max_days=max_days)

    prev_total = round(sum(row.monto for row in prev_rows), 2)
    cur_total = round(sum(row.monto for row in current_rows), 2)
    total = round(sum(row.monto for row in all_rows), 2)
    matched_total = round(sum(row.monto for row in all_rows if row.row in matched), 2)
    unmatched_total = round(sum(row.monto for row in unmatched), 2)

    ws.merge_cells("A1:I1")
    ws["A1"] = "Detalle de cupones no ingresados al banco"
    ws["A1"].fill = TITLE_FILL
    ws["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A1"].border = THIN_BORDER

    summary = [
        ("Total Fiserv mes anterior", prev_total),
        ("Total Fiserv septiembre", cur_total),
        ("Total Fiserv combinado", total),
        ("Total detectado en banco", matched_total),
        ("Total no ingresado al banco", unmatched_total),
        ("Cupones no ingresados", len(unmatched)),
        ("Movimientos banco sin match", len(remaining_bank)),
    ]
    start = 3
    for idx, (label, value) in enumerate(summary, start=start):
        write_summary_pair(ws, idx, label, value, "#,##0.00" if isinstance(value, float) else None, WARN_FILL if "no ingresado" in label else VALUE_FILL)

    header_row = 12
    headers = [
        "Origen",
        "Fila Fiserv",
        "Fecha Fiserv",
        "Lote Fiserv",
        "Cupon Fiserv",
        "Monto Fiserv",
        "Estado",
        "Fila Banco sugerida",
        "Fecha Banco sugerida",
    ]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(header_row, col)
        cell.value = header
        cell.fill = SECTION_FILL
        cell.font = Font(bold=True, color="1F1F1F")
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    row = header_row + 1
    for frow in sorted(unmatched, key=lambda x: (x.fecha, x.row)):
        bank_match = matched.get(frow.row)
        origin = source_by_row.get(frow.row, "")
        values = [
            origin,
            frow.row,
            frow.fecha,
            frow.lote3,
            frow.cupon4,
            frow.monto,
            "No ingresado",
            bank_match.row if bank_match else None,
            bank_match.fecha if bank_match else None,
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row, col)
            cell.value = value
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = ALERT_FILL
            if col in (3, 9) and value is not None:
                cell.number_format = "dd/mm/yyyy"
            if col == 6 and value is not None:
                cell.number_format = "#,##0.00"
        row += 1

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 12
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 14

    wb.save(BANK_REPORT_FILE)
    return BANK_REPORT_FILE


def apply_marks(
    results: List[MatchResult],
    unmatched: List[FiservRow],
    review_candidates: Dict[FiservRow, Optional[SistemaRow]],
    bank_matched: Dict[int, BankRow] = None,
) -> None:
    wb = load_workbook(SISTEMA_FILE)
    sheet_name, header_row, _ = find_sistema_layout()
    ws = wb[sheet_name]

    new_headers = [
        "Cruce Fiserv",
        "Confianza",
        "Fila Fiserv",
        "Fecha Fiserv",
        "Lote Fiserv",
        "Cupon Fiserv",
        "Monto Fiserv",
        "Tipo Match",
        "Dif Dias",
        "Observacion",
        "Ingreso Banco",
        "Fila Banco",
        "Fecha Banco",
        "Bruto Banco",
        "Dif Dias Banco",
        "Motivo Banco",
    ]
    start_col = 12
    for offset, header in enumerate(new_headers):
        ws.cell(header_row, start_col + offset).value = header

    fill_by_conf = {"ALTA": GREEN_FILL, "MEDIA": YELLOW_FILL}

    for result in results:
        row = result.sistema.row
        ws.cell(row, 12).value = "MARCADO"
        ws.cell(row, 13).value = result.confidence
        ws.cell(row, 14).value = result.fiserv.row % 1000000
        ws.cell(row, 15).value = result.fiserv.fecha
        ws.cell(row, 16).value = result.fiserv.lote3
        ws.cell(row, 17).value = result.fiserv.cupon4
        ws.cell(row, 18).value = result.fiserv.monto
        ws.cell(row, 19).value = result.stage
        ws.cell(row, 20).value = result.diff_days
        ws.cell(row, 21).value = (
            "Coincidencia exacta por lote+cupon"
            if result.stage == "EXACTO"
            else "Coincidencia por cupon4+monto+fecha"
            if result.stage == "CUPON4"
            else "Coincidencia por monto+fecha cercana"
        )
        bank_match = bank_matched.get(result.fiserv.row) if bank_matched else None
        if bank_matched is not None:
            if bank_match:
                ws.cell(row, 22).value = "Sí"
                ws.cell(row, 23).value = bank_match.row
                ws.cell(row, 24).value = bank_match.fecha
                ws.cell(row, 25).value = bank_match.monto
                ws.cell(row, 26).value = abs((bank_match.fecha - result.fiserv.fecha).days)
                ws.cell(row, 27).value = bank_match.concepto
            else:
                ws.cell(row, 22).value = "No ingresado"

        fill = fill_by_conf[result.confidence]
        for col in range(1, 28):
            cell = ws.cell(row, col)
            if bank_matched is not None and not bank_match and col >= 22:
                cell.fill = ALERT_FILL
            elif col <= 21 or bank_matched is not None:
                cell.fill = fill

    fiserv_data = parse_fiserv()

    counts = Counter(result.stage for result in results)
    fiserv_total = round(sum(row.monto for row in fiserv_data), 2)
    marked_total = round(sum(result.fiserv.monto for result in results), 2)
    diff_total = round(fiserv_total - marked_total, 2)
    build_summary_sheet(
        wb=wb,
        counts=counts,
        fiserv_total_rows=len(fiserv_data),
        matched_rows=len(results),
        fiserv_total_amount=fiserv_total,
        marked_total_amount=marked_total,
        diff_total_amount=diff_total,
        review_candidates=review_candidates,
    )

    wb.save(OUTPUT_FILE)


def main() -> None:
    fiserv_rows = parse_fiserv()
    prev_rows_raw = parse_fiserv_file(FISERV_PREV_FILE) if os.path.exists(FISERV_PREV_FILE) else []
    prev_rows = [FiservRow(row=r.row + 1000000, fecha=r.fecha, lote3=r.lote3, cupon4=r.cupon4, combo=r.combo, monto=r.monto) for r in prev_rows_raw]
    
    sistema_rows = parse_sistema()
    bank_rows = parse_bank() if os.path.exists(BANK_FILE) else []
    
    combined_fiserv = prev_rows + fiserv_rows
    fiserv_by_id = {row.row: row for row in combined_fiserv}
    sistema_by_id = {row.row: row for row in sistema_rows}

    remaining_fiserv = set(fiserv_by_id)
    remaining_sistema = set(sistema_by_id)
    all_results: List[MatchResult] = []

    stages = [
        ("EXACTO", "ALTA", exact_combo_builder(9999)),
        ("CUPON4", "ALTA", coupon4_builder(2)),
        ("MONTO_FECHA", "MEDIA", amount_builder(0)),
    ]

    for stage_name, confidence, builder in stages:
        matches = run_stage(
            stage_name,
            confidence,
            sorted(remaining_fiserv),
            sorted(remaining_sistema),
            fiserv_by_id,
            sistema_by_id,
            builder,
        )
        matched_fiserv = {match.fiserv.row for match in matches}
        matched_sistema = {match.sistema.row for match in matches}
        remaining_fiserv -= matched_fiserv
        remaining_sistema -= matched_sistema
        all_results.extend(matches)

    unmatched_combined = [fiserv_by_id[row_id] for row_id in sorted(remaining_fiserv)]
    unmatched_fiserv = [r for r in unmatched_combined if r.row < 1000000]
    unmatched_sistema = [sistema_by_id[row_id] for row_id in sorted(remaining_sistema)]
    review_candidates_by_row = nearest_amount_candidates(unmatched_fiserv, unmatched_sistema)
    review_candidates = {frow: review_candidates_by_row.get(frow.row) for frow in unmatched_fiserv}
    fiserv_output = highlight_unmatched_fiserv(unmatched_fiserv)

    current_output = None
    bank_report = None
    all_bank_matched = {}
    if bank_rows:
        current_bank_pool = bank_rows
        if prev_rows:
            prev_matched, _, current_bank_pool = match_to_bank(prev_rows, current_bank_pool, max_days=7)
            all_bank_matched.update(prev_matched)
        current_matched, unmatched_current, _ = match_to_bank(fiserv_rows, current_bank_pool, max_days=7)
        all_bank_matched.update(current_matched)
        current_output = highlight_unmatched_current_fiserv(unmatched_current)
        bank_report = build_bank_report(prev_rows, fiserv_rows, bank_rows, max_days=7)

    apply_marks(all_results, unmatched_fiserv, review_candidates, bank_matched=all_bank_matched if bank_rows else None)

    counts = Counter(result.stage for result in all_results)
    print(f"Archivo generado: {OUTPUT_FILE}")
    print(f"Fiserv total: {len(fiserv_rows)}")
    print(f"Marcados: {len(all_results)}")
    print(f"Exactos: {counts['EXACTO']}")
    print(f"Cupon4+monto+fecha: {counts['CUPON4']}")
    print(f"Monto+fecha cercana: {counts['MONTO_FECHA']}")
    print(f"Pendientes: {len(unmatched_fiserv)}")
    print(f"Pendientes con mismo monto en Sistema: {sum(1 for v in review_candidates.values() if v is not None)}")
    print(f"Pendientes sin mismo monto en Sistema: {sum(1 for v in review_candidates.values() if v is None)}")
    print(f"Fiserv resaltado guardado en: {fiserv_output}")
    if current_output is not None:
        print(f"Fiserv current marcado por banco guardado en: {current_output}")
    else:
        print("Banco.xlsx no estaba disponible; se omitio el cruce bancario.")
    if bank_report is not None:
        print(f"Reporte banco guardado en: {bank_report}")


if __name__ == "__main__":
    main()

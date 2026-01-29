#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import json
import re
import unicodedata
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable
from xml.etree import ElementTree as ET


NS_MAIN = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_REL = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}

CELL_REF_RE = re.compile(r"([A-Z]+)([0-9]+)")


def excel_col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def slugify(text: str) -> str:
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_").lower()
    return text or "sheet"


def normalize_whitespace(s: str) -> str:
    s = s.replace("\u00a0", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def normalize_header(s: str) -> str:
    s = normalize_whitespace(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower()
    s = re.sub(r"[^a-z0-9]+", "_", s).strip("_")
    if not s:
        return ""
    if s[0].isdigit():
        s = f"col_{s}"
    return s


def make_unique_headers(headers: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for h in headers:
        base = h or "col"
        if base not in seen:
            seen[base] = 1
            out.append(base)
            continue
        seen[base] += 1
        out.append(f"{base}_{seen[base]}")
    return out


def excel_serial_to_date(serial: int) -> str:
    # Excel 1900 date system (with the 1900-02-29 bug baked in); using 1899-12-30 is standard.
    base = dt.date(1899, 12, 30)
    return (base + dt.timedelta(days=int(serial))).isoformat()


def maybe_int_string(x: str) -> str:
    if not x:
        return ""
    # Keep integers without trailing .0
    if re.fullmatch(r"-?\d+(\.0+)?", x):
        return str(int(float(x)))
    return x


def iterparse_shared_strings(z: zipfile.ZipFile) -> list[str]:
    shared: list[str] = []
    with z.open("xl/sharedStrings.xml") as f:
        # We only need <si> text; gather rich text <t> parts.
        for event, elem in ET.iterparse(f, events=("end",)):
            if elem.tag.endswith("}si"):
                texts = []
                for t in elem.findall(".//m:t", NS_MAIN):
                    texts.append(t.text or "")
                shared.append("".join(texts))
                elem.clear()
    return shared


@dataclass(frozen=True)
class WorkbookSheet:
    name: str
    path: str  # zip internal path, e.g. xl/worksheets/sheet1.xml


def read_workbook_sheets(z: zipfile.ZipFile) -> list[WorkbookSheet]:
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))

    rid_to_target: dict[str, str] = {}
    for rel in rels.findall("r:Relationship", NS_REL):
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        rid_to_target[rid] = target

    sheets_node = wb.find("m:sheets", NS_MAIN)
    if sheets_node is None:
        raise RuntimeError("No se encontraron sheets en xl/workbook.xml")

    out: list[WorkbookSheet] = []
    for s in sheets_node.findall("m:sheet", NS_MAIN):
        name = s.attrib.get("name") or "Sheet"
        rid = s.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if not rid:
            continue
        target = rid_to_target.get(rid)
        if not target:
            continue
        if not target.startswith("worksheets/"):
            continue
        out.append(WorkbookSheet(name=name, path=f"xl/{target}"))
    return out


def read_sheet_matrix(
    z: zipfile.ZipFile,
    sheet_path: str,
    shared_strings: list[str],
) -> list[list[str]]:
    rows: dict[int, dict[int, str]] = defaultdict(dict)
    max_row = 0
    max_col = 0

    with z.open(sheet_path) as f:
        current_cell_ref = None
        current_cell_type = None
        inline_text_parts: list[str] | None = None
        for event, elem in ET.iterparse(f, events=("start", "end")):
            tag = elem.tag
            if event == "start" and tag.endswith("}c"):
                current_cell_ref = elem.attrib.get("r")
                current_cell_type = elem.attrib.get("t")
                inline_text_parts = [] if current_cell_type == "inlineStr" else None
                continue

            if current_cell_type == "inlineStr" and event == "end" and tag.endswith("}t") and inline_text_parts is not None:
                inline_text_parts.append(elem.text or "")
                continue

            if event == "end" and tag.endswith("}v") and current_cell_ref:
                raw = elem.text or ""
                if current_cell_type == "s":
                    try:
                        value = shared_strings[int(raw)]
                    except Exception:
                        value = raw
                else:
                    value = raw
                m = CELL_REF_RE.fullmatch(current_cell_ref)
                if m:
                    col = excel_col_to_idx(m.group(1))
                    row = int(m.group(2))
                    rows[row][col] = value
                    max_row = max(max_row, row)
                    max_col = max(max_col, col)
                continue

            if event == "end" and tag.endswith("}c") and current_cell_ref:
                if current_cell_type == "inlineStr" and inline_text_parts is not None:
                    value = "".join(inline_text_parts)
                    m = CELL_REF_RE.fullmatch(current_cell_ref)
                    if m:
                        col = excel_col_to_idx(m.group(1))
                        row = int(m.group(2))
                        rows[row][col] = value
                        max_row = max(max_row, row)
                        max_col = max(max_col, col)
                current_cell_ref = None
                current_cell_type = None
                inline_text_parts = None
                elem.clear()

    matrix: list[list[str]] = []
    for r in range(1, max_row + 1):
        row_dict = rows.get(r, {})
        row = [row_dict.get(c, "") for c in range(1, max_col + 1)]
        # trim trailing empties
        while row and row[-1] == "":
            row.pop()
        matrix.append(row)
    return matrix


def drop_empty_rows(matrix: list[list[str]]) -> list[list[str]]:
    out: list[list[str]] = []
    for row in matrix:
        if any(normalize_whitespace(str(v)) for v in row if v is not None):
            out.append(row)
    return out


def drop_empty_columns(headers: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    if not rows:
        return headers, rows
    col_count = max(len(headers), max((len(r) for r in rows), default=0))
    keep: list[bool] = [False] * col_count
    for i in range(col_count):
        if i < len(headers) and normalize_whitespace(headers[i]):
            keep[i] = True
            continue
        for r in rows:
            if i < len(r) and normalize_whitespace(str(r[i])):
                keep[i] = True
                break
    new_headers = [headers[i] if i < len(headers) else "" for i in range(col_count) if keep[i]]
    new_rows = [[(r[i] if i < len(r) else "") for i in range(col_count) if keep[i]] for r in rows]
    return new_headers, new_rows


def clean_rows(rows: list[list[Any]]) -> list[list[str]]:
    cleaned: list[list[str]] = []
    for row in rows:
        out_row: list[str] = []
        for v in row:
            if v is None:
                out_row.append("")
                continue
            if isinstance(v, str):
                out_row.append(normalize_whitespace(v))
                continue
            out_row.append(normalize_whitespace(str(v)))
        # trim trailing empties
        while out_row and out_row[-1] == "":
            out_row.pop()
        cleaned.append(out_row)
    return cleaned


def write_csv(path: Path, headers: list[str], rows: list[list[str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as f:
        # Many CSV consumers are picky about line endings and column counts.
        w = csv.writer(f, lineterminator="\n")
        w.writerow(headers)
        width = len(headers)
        for r in rows:
            rr = list(r)
            if len(rr) < width:
                rr.extend([""] * (width - len(rr)))
            elif len(rr) > width:
                rr = rr[:width]
            w.writerow(rr)


def dedupe_rows_preserve_order(rows: list[list[str]]) -> list[list[str]]:
    seen: set[tuple[str, ...]] = set()
    out: list[list[str]] = []
    for r in rows:
        key = tuple(r)
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def bundle_filename_for_sheet(sheet_name: str) -> str:
    mapping = {
        "Campeones": "campeones_por_anio.csv",
        "Jug-Campeones": "titulos_por_jugador.csv",
        "Presencias": "equipos_participaciones.csv",
        "LNB": "lnb_jugadores_temporadas.csv",
        "TNA": "tna_jugadores_temporadas.csv",
        "DT": "entrenadores_temporadas.csv",
        "Resultados Torneos": "resultados_torneos_copas.csv",
        "Camisetas Retiradas": "camisetas_retiradas_por_club.csv",
        "Premios LNB": "premios_lnb_por_anio.csv",
        "Hoja2": "premios_jugadores.csv",
        "MAS CAMISETAS": "mas_camisetas_por_jugador.csv",
        "Hoja1": "estadisticas_local_visitante_por_equipo.csv",
    }
    if sheet_name in mapping:
        return mapping[sheet_name]
    return f"{slugify(sheet_name)}.csv"


def sheets_filename_for_sheet(sheet_name: str) -> str:
    # 1:1 exports (original sheet layout), but with descriptive filenames.
    mapping = {
        "Campeones": "campeones_por_anio.csv",
        "Jug-Campeones": "titulos_por_jugador_original.csv",
        "Presencias": "equipos_participaciones.csv",
        "LNB": "lnb_jugadores_temporadas.csv",
        "TNA": "tna_jugadores_temporadas.csv",
        "DT": "entrenadores_temporadas.csv",
        "Resultados": "resultados_lnb_1.csv",
        "Resultados (2)": "resultados_lnb_2.csv",
        "Resultados Torneos": "resultados_torneos_copas.csv",
        "Camisetas Retiradas": "camisetas_retiradas_por_club.csv",
        "Premios LNB": "premios_lnb_por_anio.csv",
        "Hoja2": "premios_jugadores_original.csv",
        "MAS CAMISETAS": "mas_camisetas_por_jugador_original.csv",
        "Hoja1": "estadisticas_local_visitante_por_equipo.csv",
    }
    if sheet_name in mapping:
        return mapping[sheet_name]
    return f"{slugify(sheet_name)}.csv"


def validate_csv(path: Path) -> dict[str, Any]:
    # Basic structural checks: consistent column count, no NUL bytes.
    raw = path.read_bytes()
    has_nul = b"\x00" in raw
    text = raw.decode("utf-8", errors="replace")
    lines = text.splitlines()
    empty_lines = sum(1 for line in lines if not line.strip())

    bad_rows: list[dict[str, Any]] = []
    duplicate_rows_count = 0
    sha256 = hashlib.sha256(raw).hexdigest()
    try:
        with path.open("r", encoding="utf-8", newline="") as f:
            r = csv.reader(f)
            headers = next(r, None)
            expected = len(headers) if headers is not None else 0
            seen: set[str] = set()
            for i, row in enumerate(r, start=2):
                if expected and len(row) != expected:
                    if len(bad_rows) < 25:
                        bad_rows.append({"row": i, "cols": len(row), "expected": expected, "sample": row[:10]})
                    continue
                key = "\x1f".join(row)
                if key in seen:
                    duplicate_rows_count += 1
                else:
                    seen.add(key)
    except Exception as e:
        return {"path": str(path), "ok": False, "error": str(e)}

    ok = (not has_nul) and (not bad_rows)
    return {
        "path": str(path),
        "ok": ok,
        "has_nul": has_nul,
        "empty_lines": empty_lines,
        "sha256": sha256,
        "bad_rows_count": len(bad_rows),
        "bad_rows_sample": bad_rows,
        "duplicate_rows_count": duplicate_rows_count,
    }


def validate_csv_dir(csv_dir: Path, report_path: Path) -> dict[str, Any]:
    report: dict[str, Any] = {"dir": str(csv_dir), "files": [], "ok": True, "identical_files": []}
    by_hash: dict[str, list[str]] = defaultdict(list)
    for p in sorted(csv_dir.glob("*.csv")):
        item = validate_csv(p)
        report["files"].append(item)
        if not item.get("ok", False):
            report["ok"] = False
        h = item.get("sha256")
        if h:
            by_hash[h].append(item["path"])
    for h, paths in by_hash.items():
        if len(paths) > 1:
            report["identical_files"].append({"sha256": h, "paths": sorted(paths)})
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return report


def validate_bundle(bundle_dir: Path, out_dir: Path) -> dict[str, Any]:
    return validate_csv_dir(bundle_dir, out_dir / "validation.json")


def extract_table_by_columns(
    matrix: list[list[str]],
    *,
    start_row_1based: int,
    columns_1based: list[int],
    headers: list[str],
) -> tuple[list[str], list[list[str]]]:
    rows: list[list[str]] = []
    for r in range(start_row_1based - 1, len(matrix)):
        src = matrix[r]
        row = []
        for c in columns_1based:
            row.append(src[c - 1] if c - 1 < len(src) else "")
        rows.append(row)
    return headers, drop_empty_rows(clean_rows(rows))


def extract_with_header_rows(
    matrix: list[list[str]],
    *,
    header_rows_1based: list[int],
    data_start_row_1based: int,
    joiner: str = "_",
) -> tuple[list[str], list[list[str]]]:
    header_parts: list[list[str]] = []
    max_cols = 0
    for hr in header_rows_1based:
        if 1 <= hr <= len(matrix):
            row = matrix[hr - 1]
        else:
            row = []
        header_parts.append(row)
        max_cols = max(max_cols, len(row))

    headers: list[str] = []
    for c in range(max_cols):
        parts = []
        for row in header_parts:
            if c < len(row):
                v = normalize_whitespace(row[c])
                if v:
                    parts.append(v)
        headers.append(joiner.join(parts))

    headers = [normalize_header(h) for h in headers]
    headers = make_unique_headers(headers)

    raw_rows = matrix[data_start_row_1based - 1 :]
    rows = drop_empty_rows(clean_rows(raw_rows))
    headers, rows = drop_empty_columns(headers, rows)
    headers = [h or f"col_{i+1}" for i, h in enumerate(headers)]
    headers = make_unique_headers(headers)
    return headers, rows


def apply_date_conversion(headers: list[str], rows: list[list[str]], date_columns: set[str]) -> list[list[str]]:
    if not rows or not date_columns:
        return rows
    col_idxs = [i for i, h in enumerate(headers) if h in date_columns]
    if not col_idxs:
        return rows
    out: list[list[str]] = []
    for r in rows:
        rr = list(r)
        for idx in col_idxs:
            if idx >= len(rr):
                continue
            v = maybe_int_string(rr[idx])
            if not v or not re.fullmatch(r"-?\d+", v):
                rr[idx] = v
                continue
            serial = int(v)
            # heuristic: typical Excel serials for modern dates
            if 20000 <= serial <= 60000:
                rr[idx] = excel_serial_to_date(serial)
            else:
                rr[idx] = v
        out.append(rr)
    return out


def apply_date_conversion_with_year_guard(
    headers: list[str],
    rows: list[list[str]],
    *,
    date_column: str,
    year_column: str = "anio",
    max_year_delta: int = 1,
) -> list[list[str]]:
    if not rows:
        return rows
    if date_column not in headers or year_column not in headers:
        return apply_date_conversion(headers, rows, {date_column})

    date_idx = headers.index(date_column)
    year_idx = headers.index(year_column)
    out: list[list[str]] = []
    for r in rows:
        rr = list(r)
        if date_idx >= len(rr):
            out.append(rr)
            continue
        year_raw = maybe_int_string(rr[year_idx] if year_idx < len(rr) else "")
        date_raw = maybe_int_string(rr[date_idx])
        if not year_raw or not re.fullmatch(r"\d{4}", year_raw):
            out.append(rr)
            continue
        if not date_raw or not re.fullmatch(r"-?\d+", date_raw):
            rr[date_idx] = date_raw
            out.append(rr)
            continue
        serial = int(date_raw)
        if not (20000 <= serial <= 60000):
            rr[date_idx] = date_raw
            out.append(rr)
            continue

        iso = excel_serial_to_date(serial)
        iso_year = int(iso[:4])
        year = int(year_raw)
        if abs(iso_year - year) > max_year_delta:
            rr[date_idx] = date_raw
        else:
            rr[date_idx] = iso
        out.append(rr)
    return out


def parse_title_entry(entry: str) -> tuple[str, str]:
    entry = normalize_whitespace(entry)
    if not entry:
        return "", ""
    m = re.search(r"(\s+)(\d{2}-\d{2}|\d{4}-\d{4}|\d{2}|\d{4})$", entry)
    if not m:
        return entry, ""
    club = entry[: m.start(1)].strip()
    temp = entry[m.start(2) :].strip()
    return club, temp


def normalize_jug_campeones(headers: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    # Expected shape: [titulos, jugador, titulo_1..titulo_n]
    out_headers = ["titulos", "jugador", "club", "temporada", "titulo_raw"]
    out_rows: list[list[str]] = []
    for r in rows:
        titulos = r[0] if len(r) > 0 else ""
        jugador = r[1] if len(r) > 1 else ""
        for entry in r[2:]:
            entry = normalize_whitespace(entry)
            if not entry:
                continue
            club, temp = parse_title_entry(entry)
            out_rows.append([titulos, jugador, club, temp, entry])
    return out_headers, dedupe_rows_preserve_order(out_rows)


def normalize_camisetas_retiradas(matrix: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    # Columns observed: B=club, C=numero, D=jugador (with grouped club names)
    headers = ["club", "numero", "jugador"]
    rows: list[list[str]] = []
    current_club = ""
    for i, r in enumerate(matrix, start=1):
        if i == 1:
            continue
        b = normalize_whitespace(r[1] if len(r) > 1 else "")
        c = normalize_whitespace(r[2] if len(r) > 2 else "")
        d = normalize_whitespace(r[3] if len(r) > 3 else "")
        if b and "CAMISETAS RETIRADAS" in b.upper():
            continue
        if b:
            current_club = b
        if not current_club and not c and not d:
            continue
        if not c and not d:
            continue
        rows.append([current_club, maybe_int_string(c), d])
    rows = drop_empty_rows(rows)
    return headers, rows


def normalize_mas_camisetas(headers: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    # headers are player names like "MARIANO FIERRO (12)"
    out_headers = ["jugador", "numero", "club"]
    out_rows: list[list[str]] = []
    for col_idx, raw_h in enumerate(headers):
        h = normalize_whitespace(raw_h)
        if not h:
            continue
        m = re.search(r"(?:\((\d+)\)\s*$|_(\d+)$)", h)
        numero = (m.group(1) or m.group(2)) if m else ""
        jugador = re.sub(r"(?:\s*\(\d+\)\s*$|_\d+$)", "", h).strip()
        if "_" in jugador:
            jugador = jugador.replace("_", " ").title()
        for r in rows:
            club = normalize_whitespace(r[col_idx] if col_idx < len(r) else "")
            if club:
                out_rows.append([jugador, numero, club])
    return out_headers, dedupe_rows_preserve_order(out_rows)


def normalize_premios_hoja2(headers: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    # Wide: jugador + multiple award columns with numeric counts (often 1)
    # Keep raw values too so we don't lose information.
    out_headers = ["jugador", "premio", "valor_raw", "cantidad"]
    out_rows: list[list[str]] = []
    for r in rows:
        jugador = r[0] if len(r) > 0 else ""
        for idx, h in enumerate(headers[1:], start=1):
            if idx >= len(r):
                continue
            raw = normalize_whitespace(r[idx])
            if not raw:
                continue
            v = maybe_int_string(raw)
            cantidad = ""
            if re.fullmatch(r"-?\d+", v):
                n = int(v)
                if n > 0:
                    cantidad = str(n)
            out_rows.append([jugador, h, raw, cantidad])
    return out_headers, dedupe_rows_preserve_order(out_rows)


def normalize_resultados_combinados(tables: list[tuple[list[str], list[list[str]]]]) -> tuple[list[str], list[list[str]]]:
    if not tables:
        return [], []
    headers = tables[0][0]
    all_rows: list[list[str]] = []
    for h, rows in tables:
        if h != headers:
            continue
        all_rows.extend(rows)
    # exact-row dedupe preserving order
    seen: set[tuple[str, ...]] = set()
    out_rows: list[list[str]] = []
    for r in all_rows:
        key = tuple(r)
        if key in seen:
            continue
        seen.add(key)
        out_rows.append(r)
    return headers, out_rows


def combine_rows_with_sources(
    tables: list[tuple[str, list[str], list[list[str]]]],
    *,
    sources_column: str = "sources",
    sources_joiner: str = " | ",
) -> tuple[list[str], list[list[str]]]:
    if not tables:
        return [], []
    base_headers = tables[0][1]
    for _, h, _ in tables[1:]:
        if h != base_headers:
            raise RuntimeError("No se pueden combinar resultados: headers distintos entre sheets.")

    sources_by_key: dict[tuple[str, ...], set[str]] = {}
    order: list[tuple[str, ...]] = []
    for source, _, rows in tables:
        for r in rows:
            key = tuple(r)
            if key not in sources_by_key:
                sources_by_key[key] = set()
                order.append(key)
            sources_by_key[key].add(source)

    headers = [*base_headers, sources_column]
    out_rows: list[list[str]] = []
    for key in order:
        sources = sources_joiner.join(sorted(sources_by_key[key]))
        out_rows.append([*key, sources])
    return headers, out_rows


def export_workbook(input_path: Path, out_dir: Path, bundle_dir: Path) -> list[dict[str, Any]]:
    manifest: list[dict[str, Any]] = []
    with zipfile.ZipFile(input_path) as z:
        shared = iterparse_shared_strings(z) if "xl/sharedStrings.xml" in z.namelist() else []
        sheets = read_workbook_sheets(z)

        normalized_outputs: list[tuple[str, list[str], list[list[str]], str]] = []
        resultados_tables: list[tuple[list[str], list[list[str]]]] = []
        resultados_tables_with_source: list[tuple[str, list[str], list[list[str]]]] = []

        for sheet in sheets:
            matrix = read_sheet_matrix(z, sheet.path, shared)

            # Sheet-specific extraction
            if sheet.name == "Campeones":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=2,
                    columns_1based=[2, 4, 5, 6, 7, 8],
                    headers=["competencia", "anio", "campeon", "serie", "subcampeon", "mvp_finales"],
                )
                rows = [
                    r
                    for r in rows
                    if not (
                        normalize_whitespace(r[1] if len(r) > 1 else "").upper() in {"AÑO", "ANO"}
                        or normalize_whitespace(r[2] if len(r) > 2 else "").upper() == "CAMPEÓN"
                        or normalize_whitespace(r[4] if len(r) > 4 else "").upper() == "SUBCAMPEÓN"
                    )
                ]
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Jug-Campeones":
                raw = drop_empty_rows(clean_rows(matrix))
                # infer maximum titles columns
                max_len = max((len(r) for r in raw), default=0)
                title_cols = max(0, max_len - 2)
                headers = ["titulos", "jugador"] + [f"titulo_{i}" for i in range(1, title_cols + 1)]
                rows = []
                for r in raw:
                    base = [r[0] if len(r) > 0 else "", r[1] if len(r) > 1 else ""]
                    titles = [(r[i] if i < len(r) else "") for i in range(2, 2 + title_cols)]
                    rows.append(base + titles)
                headers, rows = drop_empty_columns(headers, rows)
                rows = drop_empty_rows(clean_rows(rows))
                normalized_headers, normalized_rows = normalize_jug_campeones(headers, rows)
                normalized_outputs.append(("jug_campeones_long.csv", normalized_headers, normalized_rows, "normalized"))

            elif sheet.name == "Presencias":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=2,
                    columns_1based=[1, 2, 3, 4],
                    headers=["competencia", "equipo", "primer_anio", "provincia"],
                )
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "LNB":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                rows = apply_date_conversion(headers, rows, {"nacio"})
                rename = {
                    "col": "pais",
                    "col_2c": "t2c",
                    "col_2i": "t2i",
                    "col_3c": "t3c",
                    "col_3i": "t3i",
                    "col_22": "nota",
                }
                headers = [rename.get(h, h) for h in headers]
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "TNA":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                rename = {
                    "col_2c": "t2c",
                    "col_2i": "t2i",
                    "col_3c": "t3c",
                    "col_3i": "t3i",
                }
                headers = [rename.get(h, h) for h in headers]
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "DT":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                rows = apply_date_conversion(headers, rows, {"nacio"})
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Resultados":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=2,
                    columns_1based=[1, 2, 3, 4, 5, 6, 7, 8, 9],
                    headers=["anio", "fase", "zona", "instancia", "nro", "local", "pts_local", "pts_visitante", "visitante"],
                )
                headers, rows = drop_empty_columns(headers, rows)
                resultados_tables.append((headers, rows))
                resultados_tables_with_source.append((sheet.name, headers, rows))
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Resultados (2)":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=2,
                    columns_1based=[1, 2, 3, 4, 5, 6, 7, 8, 9],
                    headers=["anio", "fase", "zona", "instancia", "nro", "local", "pts_local", "pts_visitante", "visitante"],
                )
                headers, rows = drop_empty_columns(headers, rows)
                resultados_tables.append((headers, rows))
                resultados_tables_with_source.append((sheet.name, headers, rows))
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Resultados Torneos":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=2,
                    columns_1based=[1, 2, 3, 4, 5, 6, 7, 8, 9],
                    headers=["anio", "torneo", "instancia", "fecha", "zona", "local", "pts_local", "pts_visitante", "visitante"],
                )
                headers, rows = drop_empty_columns(headers, rows)
                rows = apply_date_conversion_with_year_guard(headers, rows, date_column="fecha", year_column="anio", max_year_delta=1)
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Camisetas Retiradas":
                headers, rows = normalize_camisetas_retiradas(matrix)
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Premios LNB":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                normalized_headers, normalized_rows = headers, rows

            elif sheet.name == "Hoja2":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                normalized_headers, normalized_rows = normalize_premios_hoja2(headers, rows)
                normalized_outputs.append(("premios_hoja2_long.csv", normalized_headers, normalized_rows, "normalized"))

            elif sheet.name == "MAS CAMISETAS":
                headers, rows = extract_with_header_rows(matrix, header_rows_1based=[1], data_start_row_1based=2)
                normalized_headers, normalized_rows = normalize_mas_camisetas(headers, rows)
                normalized_outputs.append(("mas_camisetas_long.csv", normalized_headers, normalized_rows, "normalized"))

            elif sheet.name == "Hoja1":
                headers, rows = extract_table_by_columns(
                    matrix,
                    start_row_1based=3,
                    columns_1based=[2, 4, 6, 7, 8, 10, 11, 12, 14, 15, 16],
                    headers=[
                        "equipo",
                        "temp",
                        "local_pj",
                        "local_pg",
                        "local_pp",
                        "visitante_pj",
                        "visitante_pg",
                        "visitante_pp",
                        "total_pj",
                        "total_pg",
                        "total_pp",
                    ],
                )
                normalized_headers, normalized_rows = headers, rows

            else:
                # Fallback: first non-empty row as header if it looks like a header; otherwise col_*
                cleaned = drop_empty_rows(clean_rows(matrix))
                if not cleaned:
                    continue
                maybe_header = cleaned[0]
                header_like = sum(1 for v in maybe_header if v and not re.fullmatch(r"-?\d+(\.\d+)?", v)) >= 2
                if header_like:
                    # Treat first row as header
                    headers = make_unique_headers([normalize_header(v) for v in maybe_header])
                    rows = cleaned[1:]
                else:
                    max_cols = max((len(r) for r in cleaned), default=0)
                    headers = [f"col_{i}" for i in range(1, max_cols + 1)]
                    rows = cleaned
                headers, rows = drop_empty_columns(headers, rows)
                normalized_headers, normalized_rows = headers, rows

            # Write per-sheet CSV
            out_name = sheets_filename_for_sheet(sheet.name)
            sheet_csv_path = out_dir / "sheets" / out_name
            write_csv(sheet_csv_path, headers, rows)
            manifest.append(
                {
                    "type": "sheet",
                    "sheet": sheet.name,
                    "path": str(sheet_csv_path),
                    "rows": len(rows),
                    "cols": len(headers),
                }
            )

            # Write per-sheet normalized CSV (1:1 coverage for NotebookLM uploads)
            # For results we prefer a single combined file to avoid duplicated sources.
            if sheet.name not in {"Resultados", "Resultados (2)"}:
                normalized_csv_path = bundle_dir / bundle_filename_for_sheet(sheet.name)
                bundle_rows = dedupe_rows_preserve_order(normalized_rows)
                write_csv(normalized_csv_path, normalized_headers, bundle_rows)
                manifest.append(
                    {
                        "type": "bundle",
                        "sheet": sheet.name,
                        "path": str(normalized_csv_path),
                        "rows": len(bundle_rows),
                        "cols": len(normalized_headers),
                    }
                )

        # Combined normalized outputs
        if resultados_tables:
            h, r = normalize_resultados_combinados(resultados_tables)
            if h and r:
                p = out_dir / "normalized" / "resultados_lnb.csv"
                write_csv(p, h, r)
                manifest.append({"type": "normalized", "sheet": "Resultados*", "path": str(p), "rows": len(r), "cols": len(h)})

        if resultados_tables_with_source:
            # Single combined file for NotebookLM, with a provenance column.
            h, r = combine_rows_with_sources(resultados_tables_with_source, sources_column="sources")
            if h and r:
                p = bundle_dir / "resultados_lnb.csv"
                write_csv(p, h, r)
                manifest.append({"type": "bundle", "sheet": "Resultados*", "path": str(p), "rows": len(r), "cols": len(h)})

        for filename, h, r, kind in normalized_outputs:
            p = out_dir / "normalized" / filename
            write_csv(p, h, r)
            manifest.append({"type": kind, "sheet": "", "path": str(p), "rows": len(r), "cols": len(h)})

    manifest_path = out_dir / "manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    validate_bundle(bundle_dir, out_dir)
    validate_csv_dir(out_dir / "sheets", out_dir / "sheets_validation.json")
    return manifest


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Exporta sheets de un XLSX a CSV (limpio + normalizado).")
    p.add_argument("--input", default="LIGA NACIONAL-Jugadores.xlsx", help="Ruta al .xlsx de entrada")
    p.add_argument("--out-dir", default="out", help="Directorio de salida")
    p.add_argument("--bundle-dir", default="", help="Carpeta plana lista para subir a NotebookLM (CSVs normalizados)")
    args = p.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        raise SystemExit(f"No existe el archivo de input: {input_path}")

    out_dir = Path(args.out_dir)
    bundle_dir = Path(args.bundle_dir) if args.bundle_dir else (out_dir / "notebooklm")
    export_workbook(input_path, out_dir, bundle_dir)
    print(f"OK: CSVs generados en {out_dir}/ y bundle en {bundle_dir}/ (validación: {out_dir/'validation.json'})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

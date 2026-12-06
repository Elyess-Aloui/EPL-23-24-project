#!/usr/bin/env python3
"""Clean the EPL 2023-24 CSV archive and export Shots, Manager, and EPL stats workbooks.

Uses only the Python standard library. The archive does not contain manager names;
the Manager workbook is therefore copied (and cleaned) from the supplied reference
project's Manager.xlsx file.
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
XML = f"{{{MAIN_NS}}}"


def clean_header(value: str, index: int) -> str:
    value = re.sub(r"\s+", " ", (value or "").replace("\ufeff", "")).strip()
    return value or f"Column_{index + 1}"


def parse_value(value: str | None) -> Any:
    if value is None:
        return None
    value = value.strip()
    if not value or value.lower() in {"na", "n/a", "null", "none"}:
        return None
    if value.lower() == "true":
        return True
    if value.lower() == "false":
        return False
    # Keep identifiers such as 001 as text; parse standard integer/decimal values.
    if re.fullmatch(r"[-+]?\d+", value):
        try:
            return int(value)
        except ValueError:
            pass
    if re.fullmatch(r"[-+]?(?:\d+\.\d*|\d*\.\d+)(?:[eE][-+]?\d+)?", value):
        try:
            return float(value)
        except ValueError:
            pass
    return value


def read_csv_bytes(payload: bytes) -> tuple[list[str], list[list[Any]], int, int]:
    text = payload.decode("utf-8-sig", errors="replace")
    rows = list(csv.reader(text.splitlines()))
    if not rows:
        return [], [], 0, 0
    raw_headers = rows[0]
    # CSV exports may end with empty delimiter columns. Those are not useful fields.
    while raw_headers and not raw_headers[-1].strip():
        raw_headers.pop()
    headers = [clean_header(h, i) for i, h in enumerate(raw_headers)]
    deduped_headers: list[str] = []
    counts: Counter[str] = Counter()
    for header in headers:
        counts[header] += 1
        deduped_headers.append(header if counts[header] == 1 else f"{header}_{counts[header]}")

    data: list[list[Any]] = []
    seen: set[tuple[Any, ...]] = set()
    source_rows = 0
    for raw in rows[1:]:
        if len(raw) > len(headers):
            # Preserve nonempty extra fields with explicit names rather than discard data.
            for j in range(len(headers), len(raw)):
                headers.append(f"Column_{j + 1}")
                deduped_headers.append(f"Column_{j + 1}")
            for previous in data:
                previous.extend([None] * (len(headers) - len(previous)))
        raw = raw[: len(headers)] + [""] * max(0, len(headers) - len(raw))
        vals = [parse_value(v) for v in raw]
        if not any(v is not None for v in vals):
            continue
        source_rows += 1
        key = tuple(vals)
        if key in seen:
            continue
        seen.add(key)
        data.append(vals)
    return deduped_headers, data, source_rows, source_rows - len(data)


def col_letter(number: int) -> str:
    out = ""
    while number:
        number, rem = divmod(number - 1, 26)
        out = chr(65 + rem) + out
    return out


def xml_text(value: Any) -> str:
    return ("" if value is None else str(value)).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def excel_safe_text(value: Any) -> str:
    value = str(value)
    # Excel cells are limited to 32,767 characters; large embedded image data is omitted upstream.
    return value[:32767]


def cell_xml(ref: str, value: Any, is_header: bool = False) -> str:
    style = ' s="1"' if is_header else ""
    if value is None:
        return f'<c r="{ref}"{style}/>'
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"{style}><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and (value != value or value in (float("inf"), float("-inf"))):
            return f'<c r="{ref}"{style}/>'
        return f'<c r="{ref}"{style}><v>{value}</v></c>'
    text = excel_safe_text(value)
    preserve = ' xml:space="preserve"' if text != text.strip() else ""
    return f'<c r="{ref}" t="inlineStr"{style}><is><t{preserve}>{xml_text(text)}</t></is></c>'


def sheet_xml(headers: list[str], data: list[list[Any]]) -> str:
    rows = ["<row r=\"1\">" + "".join(cell_xml(f"{col_letter(i)}1", h, True) for i, h in enumerate(headers, 1)) + "</row>"]
    for ri, row in enumerate(data, 2):
        row = row[: len(headers)] + [None] * max(0, len(headers) - len(row))
        rows.append(f'<row r="{ri}">' + "".join(cell_xml(f"{col_letter(ci)}{ri}", v) for ci, v in enumerate(row, 1)) + "</row>")
    last_col = col_letter(max(1, len(headers)))
    last_row = max(1, len(data) + 1)
    auto = f'<autoFilter ref="A1:{last_col}{last_row}"/>' if headers and data else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<worksheet xmlns="{MAIN_NS}" xmlns:r="{REL_NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
            f'<sheetFormatPr defaultRowHeight="15"/><sheetData>{"".join(rows)}</sheetData>{auto}</worksheet>')


def write_workbook(path: Path, sheets: list[tuple[str, list[str], list[list[Any]]]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    used: Counter[str] = Counter()
    normalized: list[tuple[str, list[str], list[list[Any]]]] = []
    for name, headers, rows in sheets:
        name = re.sub(r"[\\/*?:\[\]]", "_", name).strip("'")[:31] or "Sheet"
        used[name] += 1
        if used[name] > 1:
            suffix = f"_{used[name]}"
            name = name[: 31 - len(suffix)] + suffix
        normalized.append((name, headers, rows))
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as book:
        book.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1, len(normalized) + 1)) + '</Types>')
        book.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        book.writestr("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + MAIN_NS + '" xmlns:r="' + REL_NS + '"><bookViews><workbookView/></bookViews><sheets>' + ''.join(f'<sheet name="{xml_text(n)}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _, _) in enumerate(normalized, 1)) + '</sheets></workbook>')
        book.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(normalized) + 1)) + f'<Relationship Id="rId{len(normalized)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        book.writestr("xl/styles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="' + MAIN_NS + '"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        for i, (_, headers, rows) in enumerate(normalized, 1):
            book.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(headers, rows))


def read_reference_xlsx(path: Path) -> list[tuple[str, list[str], list[list[Any]]]]:
    """Read sheets from a basic XLSX using the standard library."""
    with zipfile.ZipFile(path) as zf:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            shared = ["".join(t.text or "" for t in si.iter(f"{XML}t")) for si in root.findall(f"{XML}si")]
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        relroot = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rels = {r.attrib["Id"]: r.attrib["Target"] for r in relroot.findall(f"{{{PKG_REL_NS}}}Relationship")}
        result = []
        for sh in wb.findall(f"{XML}sheets/{XML}sheet"):
            target = rels[sh.attrib[f"{{{REL_NS}}}id"]].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            root = ET.fromstring(zf.read(target))
            row_nodes = root.findall(f"{XML}sheetData/{XML}row")
            parsed: list[list[Any]] = []
            for row_node in row_nodes:
                values: dict[int, Any] = {}
                max_col = 0
                for c in row_node.findall(f"{XML}c"):
                    match = re.match(r"([A-Z]+)", c.attrib.get("r", "A1"))
                    col = 0
                    for ch in match.group(1) if match else "A":
                        col = col * 26 + ord(ch) - 64
                    max_col = max(max_col, col)
                    kind = c.attrib.get("t")
                    v = c.find(f"{XML}v")
                    if kind == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter(f"{XML}t"))
                    elif kind == "s" and v is not None:
                        val = shared[int(v.text or "0")]
                    elif kind == "b" and v is not None:
                        val = (v.text == "1")
                    elif v is not None:
                        val = parse_value(v.text)
                    else:
                        val = None
                    values[col] = val
                parsed.append([values.get(i) for i in range(1, max_col + 1)])
            if not parsed:
                continue
            headers = [str(x).strip() if x is not None else f"Column_{i+1}" for i, x in enumerate(parsed[0])]
            seen = set()
            body = []
            for row in parsed[1:]:
                row = row[:len(headers)] + [None] * max(0, len(headers) - len(row))
                row = [v.strip() if isinstance(v, str) else v for v in row]
                if not any(v is not None and v != "" for v in row):
                    continue
                key = tuple(row)
                if key not in seen:
                    seen.add(key)
                    body.append(row)
            result.append((sh.attrib["name"], headers, body))
        return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--archive", type=Path, required=True, help="Path to archive.zip")
    parser.add_argument("--reference-manager", type=Path, required=True, help="Path to the reference project's Manager.xlsx")
    parser.add_argument("--output-dir", type=Path, default=Path("outputs"), help="Folder for the three Excel workbooks")
    args = parser.parse_args()
    if not args.archive.is_file():
        parser.error(f"Archive not found: {args.archive}")
    if not args.reference_manager.is_file():
        parser.error(f"Reference Manager.xlsx not found: {args.reference_manager}")

    csv_tables: dict[str, tuple[list[str], list[list[Any]], int, int]] = {}
    with zipfile.ZipFile(args.archive) as archive:
        for item in archive.infolist():
            if item.is_dir() or not item.filename.lower().endswith(".csv"):
                continue
            # Ignore non-tabular embedded image data if present; CSVs are all treated as data tables.
            csv_tables[Path(item.filename).name] = read_csv_bytes(archive.read(item))

    def table(filename: str) -> tuple[list[str], list[list[Any]]]:
        for key, value in csv_tables.items():
            if key.lower() == filename.lower():
                return value[0], value[1]
        return [], []

    # A flat, analysis-friendly player view using only source fields available in the ZIP.
    total_h, total_rows = table("player_total_scoring_attempts.csv")
    target_h, target_rows = table("player_on_target_scoring_attempts.csv")
    goals_h, goals_rows = table("player_top_scorers.csv")
    def indexes(headers: list[str]) -> dict[str, int]:
        return {h.strip().lower(): i for i, h in enumerate(headers)}
    ti, oi, gi = indexes(total_h), indexes(target_h), indexes(goals_h)
    totals = {str(r[ti["player"]]).casefold(): r for r in total_rows if ti.get("player") is not None and r[ti["player"]] is not None}
    targets = {str(r[oi["player"]]).casefold(): r for r in target_rows if oi.get("player") is not None and r[oi["player"]] is not None}
    goals = {str(r[gi["player"]]).casefold(): r for r in goals_rows if gi.get("player") is not None and r[gi["player"]] is not None}
    all_names = sorted(set(totals) | set(targets) | set(goals))
    shot_headers = ["Player", "Team", "Country", "Shots per 90", "Shots on Target per 90", "Shot Accuracy (%)", "Goals", "Shot Conversion Rate (%)", "Minutes", "Matches"]
    shots: list[list[Any]] = []
    for name in all_names:
        tr, orow, grow = totals.get(name, []), targets.get(name, []), goals.get(name, [])
        def get(row: list[Any], idx: dict[str, int], key: str) -> Any:
            i = idx.get(key.lower())
            return row[i] if i is not None and i < len(row) else None
        # Prefer player/team/name spellings from the shots table; merge on player name.
        shots.append([
            get(tr or orow or grow, ti if tr else oi if orow else gi, "player"),
            get(tr or orow or grow, ti if tr else oi if orow else gi, "team"),
            get(tr or orow or grow, ti if tr else oi if orow else gi, "country"),
            get(tr, ti, "shots per 90"),
            get(orow, oi, "shots on target per 90"),
            get(orow, oi, "shot accuracy (%)"),
            get(grow, gi, "goals"),
            get(tr, ti, "shot conversion rate (%)"),
            get(tr or orow or grow, ti if tr else oi if orow else gi, "minutes"),
            get(tr or orow or grow, ti if tr else oi if orow else gi, "matches"),
        ])
    team_h, team_rows = table("ontarget_scoring_att_team.csv")
    shots_sheets = [("Player Shots", shot_headers, shots), ("Team Shots", team_h, team_rows)]
    write_workbook(args.output_dir / "Shots.xlsx", shots_sheets)

    manager_sheets = read_reference_xlsx(args.reference_manager)
    if not manager_sheets:
        raise ValueError("The reference Manager.xlsx contains no readable worksheets.")
    write_workbook(args.output_dir / "Manager.xlsx", manager_sheets)

    # Keep every source CSV available as a cleaned sheet, plus reference-style summaries.
    stats_sheets: list[tuple[str, list[str], list[list[Any]]]] = []
    used_names: set[str] = set()
    for filename, (headers, rows, _source_count, _dupes) in sorted(csv_tables.items()):
        base = Path(filename).stem.replace("player_", "P_").replace("_team", "_Tm")
        name = re.sub(r"[^A-Za-z0-9 _-]", "_", base)[:31] or "Data"
        candidate, suffix = name, 2
        while candidate.lower() in used_names:
            tail = f"_{suffix}"
            candidate, suffix = name[:31-len(tail)] + tail, suffix + 1
        used_names.add(candidate.lower())
        stats_sheets.append((candidate, headers, rows))

    # Match template's familiar headline tabs when matching source data is available.
    standings_h, standings_rows = table("pl_table_2023_24.csv")
    if standings_h:
        stats_sheets.insert(0, ("Standings", standings_h, standings_rows))
    match_h, match_rows = table("matches_23_24.csv")
    if match_h:
        day_idx = indexes(match_h).get("round")
        if day_idx is not None:
            counts: Counter[Any] = Counter(r[day_idx] for r in match_rows if day_idx < len(r) and r[day_idx] is not None)
            stats_sheets.insert(0, ("Matches played", ["Match Day", "Number of games"], [[k, counts[k]] for k in sorted(counts)]))
    # Add the template's player shots summary with the source's actual per-90 metrics.
    stats_sheets.insert(0, ("Shots & Goals", shot_headers, shots))
    clubs: set[str] = set()
    if "name" in indexes(standings_h):
        ni = indexes(standings_h)["name"]
        clubs.update(str(r[ni]) for r in standings_rows if ni < len(r) and r[ni])
    team_idx = indexes(team_h).get("team")
    if team_idx is not None:
        clubs.update(str(r[team_idx]) for r in team_rows if team_idx < len(r) and r[team_idx])
    if clubs:
        stats_sheets.insert(0, ("Teams", ["Club"], [[club] for club in sorted(clubs)]))
    stats_sheets.insert(0, ("Data quality", ["Source file", "Rows kept", "Duplicate rows removed"], [[name, len(v[1]), v[3]] for name, v in sorted(csv_tables.items())]))
    write_workbook(args.output_dir / "EPL stats.xlsx", stats_sheets)

    print(f"CSV files read: {len(csv_tables)}")
    print(f"Shots workbook: {args.output_dir / 'Shots.xlsx'} ({len(shots)} player rows)")
    print(f"Manager workbook: {args.output_dir / 'Manager.xlsx'} (copied/cleaned from reference project)")
    print(f"EPL stats workbook: {args.output_dir / 'EPL stats.xlsx'} ({len(stats_sheets)} sheets)")
    print("Cleaning: trimmed headers and text, normalized blanks and numbers, removed empty rows and exact duplicate rows.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        raise SystemExit(1)

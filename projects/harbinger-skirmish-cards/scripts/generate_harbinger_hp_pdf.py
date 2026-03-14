from __future__ import annotations

import math
import re
import zipfile
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable
from xml.etree import ElementTree as ET

from pypdf import PageObject, PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

REPO_ROOT = Path(__file__).resolve().parents[3]
PROJECT_ROOT = Path(__file__).resolve().parents[1]
XLSX_PATH = REPO_ROOT / "inputs" / "excel" / "HarbingerCards.xlsx"
SOURCE_PDF_PATH = REPO_ROOT / "inputs" / "pdf" / "Harbinger Skirmish Cards.pdf"
OUTPUT_MD_PATH = PROJECT_ROOT / "HarbingerCards.md"
OUTPUT_PDF_PATH = PROJECT_ROOT / "deliverables" / "Harbinger Skirmish Cards HP.pdf"

NS_MAIN = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_REL = {"rel": "http://schemas.openxmlformats.org/package/2006/relationships"}
CARD_WIDTH = 179.531
CARD_NUMBER_X_OFFSET = 21.885
CARD_NUMBER_Y_OFFSET = 8.044
TEXT_LEFT_INSET = 10.0
BOX_SIZE = 5.0
BOX_GAP = 1.0
BOX_GROUP_GAP = 3.0
BOXES_PER_LINE = 15
BOX_ROW_PITCH = 6.5
BOX_SECTION_GAP = 3.5
BOX_BASELINE_OFFSET = 24.0
BOX_STROKE_WIDTH = 0.6

HEADER_NORMALIZATIONS = {
    "AZ": "Spell Qty 3",
    "BA": "Spell Range 3",
    "BB": "Spell DC 3",
    "BC": "Spell Eff 3",
    "BD": "Spell Lvl 3",
}

UNNAMED_COLUMN_NORMALIZATIONS = {
    ("PicShapeMap", "F"): "ImageStatus",
}

COLUMN_NOTES = {
    "Num": "Printed card number used in the PDF (`01/80` through `80/80`).",
    "Name": "Creature name as printed on the card.",
    "Alig": "Alignment abbreviation.",
    "Price": "Point cost.",
    "Pic": "Image placeholder cell. In the workbook this is a rich-value image cell, not normal text.",
    "Level": "Creature level.",
    "Speed": "Speed value from the source card.",
    "AC": "Armor Class.",
    "HP": "Hit points.",
    "Melee Atk": "Primary melee attack bonus.",
    "Melee Dmg": "Primary melee damage or damage expression.",
    "M Atk2": "Secondary melee attack bonus when a creature has multiple attacks.",
    "Ranged Atk": "Primary ranged attack bonus.",
    "Ranged Dmg": "Primary ranged damage or damage expression.",
    "Mag Atk": "Flag for magical attacks.",
    "Size": "Size abbreviation (`S`, `M`, `L`, `H`).",
    "Type": "Creature type.",
    "SubType": "Creature subtype, if any.",
    "Cmdr Lvl": "Commander rating/level.",
    "Cmdr Effect": "Commander effect text.",
    "U": "Unique flag.",
    "Spec": "Special ability name.",
    "Spec Lvl": "Special ability numeric modifier or rating.",
    "Spec Qty": "Uses/checkbox count associated with the special ability.",
    "Spec Info": "Freeform note for the special ability.",
    "Spell": "Spell name.",
    "Spell Qty": "Spell uses/checkbox count.",
    "Spell Range": "Spell range.",
    "Spell DC": "Spell save DC.",
    "Spell Eff": "Spell effect text.",
    "Spell Lvl": "Spell level.",
}


@dataclass(frozen=True)
class ColumnDef:
    excel_col: str
    raw_header: str
    logical_header: str


@dataclass(frozen=True)
class SheetInfo:
    name: str
    path: str
    row_count: int
    column_count: int


def excel_column_index(column_name: str) -> int:
    value = 0
    for char in column_name:
        value = value * 26 + (ord(char.upper()) - ord("A") + 1)
    return value


def parse_cell_reference(cell_ref: str) -> tuple[str, int]:
    match = re.fullmatch(r"([A-Z]+)(\d+)", cell_ref)
    if not match:
        raise ValueError(f"Unexpected cell reference: {cell_ref}")
    return match.group(1), int(match.group(2))


def parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    values: list[str] = []
    for item in root.findall("main:si", NS_MAIN):
        text = "".join(node.text or "" for node in item.iterfind(".//main:t", NS_MAIN))
        values.append(text)
    return values


def parse_workbook_sheets(zf: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook_root = ET.fromstring(zf.read("xl/workbook.xml"))
    rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_map = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rel_root.findall("rel:Relationship", NS_REL)
    }
    sheets: list[tuple[str, str]] = []
    for sheet in workbook_root.findall("main:sheets/main:sheet", NS_MAIN):
        rel_id = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
        target = rel_map[rel_id]
        sheets.append((sheet.attrib["name"], f"xl/{target}"))
    return sheets


def parse_sheet_rows(
    zf: zipfile.ZipFile, sheet_path: str, shared_strings: list[str]
) -> list[dict[str, object]]:
    root = ET.fromstring(zf.read(sheet_path))
    sheet_data = root.find("main:sheetData", NS_MAIN)
    if sheet_data is None:
        return []
    rows: list[dict[str, object]] = []
    for row in sheet_data.findall("main:row", NS_MAIN):
        values: dict[str, object] = {}
        for cell in row.findall("main:c", NS_MAIN):
            ref = cell.attrib["r"]
            col_name, row_number = parse_cell_reference(ref)
            value_type = cell.attrib.get("t")
            vm = cell.attrib.get("vm")
            value_node = cell.find("main:v", NS_MAIN)
            inline_node = cell.find("main:is", NS_MAIN)
            if value_type == "s" and value_node is not None:
                value: object = shared_strings[int(value_node.text or "0")]
            elif value_type == "inlineStr" and inline_node is not None:
                value = "".join(node.text or "" for node in inline_node.iterfind(".//main:t", NS_MAIN))
            elif value_type == "e" and value_node is not None:
                value = value_node.text or ""
            elif value_node is not None and value_node.text is not None:
                raw = value_node.text
                if re.fullmatch(r"-?\d+", raw):
                    value = int(raw)
                else:
                    try:
                        number = float(raw)
                    except ValueError:
                        value = raw
                    else:
                        value = int(number) if number.is_integer() else number
            else:
                value = None
            values[col_name] = {
                "row": row_number,
                "col": col_name,
                "ref": ref,
                "type": value_type,
                "vm": int(vm) if vm is not None and vm.isdigit() else vm,
                "value": value,
            }
        rows.append(values)
    return rows


def build_column_defs(
    header_row: dict[str, object], all_rows: list[dict[str, object]], sheet_name: str
) -> list[ColumnDef]:
    columns: list[ColumnDef] = []
    all_columns = sorted(
        {col for row in all_rows for col in row.keys()},
        key=excel_column_index,
    )
    for excel_col in all_columns:
        cell = header_row.get(excel_col)
        raw_header = "" if cell is None else str(cell["value"] or "")
        logical_header = HEADER_NORMALIZATIONS.get(excel_col, raw_header)
        if not logical_header:
            logical_header = UNNAMED_COLUMN_NORMALIZATIONS.get((sheet_name, excel_col), f"Unnamed {excel_col}")
        columns.append(ColumnDef(excel_col=excel_col, raw_header=raw_header, logical_header=logical_header))
    return columns


def materialize_rows(
    rows: list[dict[str, object]], columns: list[ColumnDef]
) -> list[dict[str, object]]:
    data_rows: list[dict[str, object]] = []
    for raw_row in rows[1:]:
        if not raw_row:
            continue
        materialized: dict[str, object] = {"_row": next(iter(raw_row.values()))["row"]}
        for column in columns:
            cell = raw_row.get(column.excel_col)
            materialized[column.logical_header] = None if cell is None else cell["value"]
            materialized[f"_{column.excel_col}_meta"] = cell
        data_rows.append(materialized)
    return data_rows


def normalize_note_key(header: str) -> str:
    for prefix in ("Spec Lvl", "Spec Qty", "Spec Info", "Spec", "Spell Qty", "Spell Range", "Spell DC", "Spell Eff", "Spell Lvl", "Spell"):
        if header.startswith(prefix):
            return prefix
    return header


def summarize_counts(rows: Iterable[dict[str, object]], field: str) -> list[tuple[str, int]]:
    counter = Counter(str(row[field]) for row in rows if row.get(field) not in (None, ""))
    return sorted(counter.items(), key=lambda item: (-item[1], item[0]))


def is_non_increasing(values: list[int]) -> bool:
    return all(left >= right for left, right in zip(values, values[1:]))


def build_markdown(
    sheet_infos: list[SheetInfo],
    stats_columns: list[ColumnDef],
    stats_rows: list[dict[str, object]],
    pic_rows: list[dict[str, object]],
) -> str:
    card_count = len(stats_rows)
    prices = [int(row["Price"]) for row in stats_rows if isinstance(row.get("Price"), int)]
    hps = [int(row["HP"]) for row in stats_rows if isinstance(row.get("HP"), int)]
    speeds = [str(row["Speed"]) for row in stats_rows if row.get("Speed") not in (None, "")]
    alignments = summarize_counts(stats_rows, "Alig")
    types = summarize_counts(stats_rows, "Type")
    commander_rows = [row for row in stats_rows if row.get("Cmdr Lvl") not in (None, "")]
    unique_rows = [row for row in stats_rows if row.get("U") not in (None, "")]
    image_missing = [row for row in pic_rows if str(row.get("ImageStatus", "")).upper() not in {"OK", "TRUE", "1"}]

    lines = [
        "# HarbingerCards.xlsx Analysis",
        "",
        f"Generated from `{XLSX_PATH}`.",
        "",
        "## Workbook Summary",
        "",
        f"- Workbook sheets: {', '.join(info.name for info in sheet_infos)}",
        f"- Creature rows in `Stats`: {card_count}",
        f"- `Stats` headers: {len(stats_columns)} columns (`A` through `{stats_columns[-1].excel_col}`)",
        f"- `PicShapeMap` rows: {len(pic_rows)}",
        f"- Price range: {min(prices)} to {max(prices)}",
        f"- HP range: {min(hps)} to {max(hps)}",
        f"- Distinct speed values: {', '.join(sorted(set(speeds), key=lambda item: (len(item), item)))}",
        f"- Workbook row order is {'descending by Price' if is_non_increasing(prices) else 'not simply descending by Price'} and is not card-number order.",
        "",
        "## Sheets",
        "",
        "| Sheet | XML Path | Rows | Columns |",
        "| --- | --- | ---: | ---: |",
    ]
    for info in sheet_infos:
        lines.append(f"| {info.name} | `{info.path}` | {info.row_count} | {info.column_count} |")

    lines.extend(
        [
            "",
            "## Stats Sheet Structure",
            "",
            "### Core Fields (`A:U`)",
            "",
            "| Excel | Workbook Header | Logical Field | Notes |",
            "| --- | --- | --- | --- |",
        ]
    )
    for column in stats_columns[:21]:
        note = COLUMN_NOTES.get(normalize_note_key(column.logical_header), "")
        lines.append(
            f"| {column.excel_col} | {column.raw_header} | {column.logical_header} | {note} |"
        )

    lines.extend(
        [
            "",
            "### Special Ability Slots (`V:AU`)",
            "",
            "| Excel | Workbook Header | Logical Field | Notes |",
            "| --- | --- | --- | --- |",
        ]
    )
    for column in stats_columns[21:48]:
        note = COLUMN_NOTES.get(normalize_note_key(column.logical_header), "")
        lines.append(
            f"| {column.excel_col} | {column.raw_header} | {column.logical_header} | {note} |"
        )

    lines.extend(
        [
            "",
            "### Spell Slots (`AV:BD`)",
            "",
            "| Excel | Workbook Header | Logical Field | Notes |",
            "| --- | --- | --- | --- |",
        ]
    )
    for column in stats_columns[48:]:
        note = COLUMN_NOTES.get(normalize_note_key(column.logical_header), "")
        lines.append(
            f"| {column.excel_col} | {column.raw_header} | {column.logical_header} | {note} |"
        )

    lines.extend(
        [
            "",
            "## Pic/Image Notes",
            "",
            "- `Stats!E2:E81` is not plain text data. Those cells contain rich-value image placeholders that surface as `#VALUE!` plus a `vm` metadata index in the sheet XML.",
            "- `PicShapeMap` is the reliable lookup table for creature art. It maps workbook rows and card numbers to source image paths, plus an unlabeled status column whose values are `OK` in this workbook.",
            f"- Image path existence flags in `PicShapeMap`: {len(pic_rows) - len(image_missing)} present, {len(image_missing)} missing.",
            "- The workbook headers for columns `AZ:BD` are mislabeled as spell-2 subfields. For automation, treat them logically as `Spell Qty 3`, `Spell Range 3`, `Spell DC 3`, `Spell Eff 3`, and `Spell Lvl 3`.",
            "",
            "## Data Notes",
            "",
            f"- Commander creatures: {len(commander_rows)}",
            f"- Unique creatures: {len(unique_rows)}",
            f"- Creatures with subtype populated: {sum(1 for row in stats_rows if row.get('SubType') not in (None, ''))}",
            f"- Creatures with ranged attacks: {sum(1 for row in stats_rows if row.get('Ranged Atk') not in (None, ''))}",
            "",
            "### Alignment Counts",
            "",
            "| Alignment | Count |",
            "| --- | ---: |",
        ]
    )
    for alignment, count in alignments:
        lines.append(f"| {alignment} | {count} |")

    lines.extend(
        [
            "",
            "### Type Counts",
            "",
            "| Type | Count |",
            "| --- | ---: |",
        ]
    )
    for creature_type, count in types:
        lines.append(f"| {creature_type} | {count} |")

    lines.extend(
        [
            "",
            "## Sample Records",
            "",
            "| Num | Name | Price | HP | Type | SubType | Image Path |",
            "| ---: | --- | ---: | ---: | --- | --- | --- |",
        ]
    )
    pic_by_num = {int(row["CardNum"]): row for row in pic_rows if isinstance(row.get("CardNum"), int)}
    for sample_num in (1, 2, 15, 49, 80):
        card = next(row for row in stats_rows if row["Num"] == sample_num)
        pic_row = pic_by_num.get(sample_num, {})
        lines.append(
            f"| {card['Num']} | {card['Name']} | {card['Price']} | {card['HP']} | {card['Type']} | {card.get('SubType') or ''} | {pic_row.get('ImagePath', '')} |"
        )

    lines.extend(
        [
            "",
            "## Recommended Parsing Rules",
            "",
            "- Join rows by `Num` / `CardNum`, not by workbook row order.",
            "- Read `PicShapeMap.ImagePath` instead of trusting the `Pic` cell value.",
            "- Normalize columns `AZ:BD` to the spell-3 logical fields before programmatic use.",
            "- Expect sparse optional fields. Empty cells are common across commander, special-ability, and spell slots.",
        ]
    )
    return "\n".join(lines) + "\n"


def extract_card_number_positions(reader: PdfReader) -> dict[int, list[tuple[int, float, float]]]:
    positions: dict[int, list[tuple[int, float, float]]] = {}
    pattern = re.compile(r"^(\d{1,2})/80$")
    for page_index, page in enumerate(reader.pages):
        content = page.get_contents()
        if content is None:
            continue
        from pypdf.generic import ContentStream

        stream = ContentStream(content, reader)
        text_matrix = None
        for operands, operator in stream.operations:
            if operator == b"Tm":
                text_matrix = operands
            elif operator in (b"Tj", b"TJ") and text_matrix is not None:
                text = operands[0]
                if isinstance(text, list):
                    text = "".join(item for item in text if isinstance(item, str))
                match = pattern.fullmatch(str(text).strip())
                if match:
                    card_num = int(match.group(1))
                    positions.setdefault(page_index, []).append(
                        (card_num, float(text_matrix[4]), float(text_matrix[5]))
                    )
    return positions


def build_overlay_commands(card_positions: list[tuple[int, float, float]], hp_by_num: dict[int, int]) -> bytes:
    commands = [f"q\n{BOX_STROKE_WIDTH:.2f} w\n0 g\n"]
    for card_num, number_x, number_y in sorted(card_positions, key=lambda item: item[0]):
        hp = hp_by_num.get(card_num)
        if not hp:
            continue
        card_left = number_x - CARD_NUMBER_X_OFFSET
        card_bottom = number_y - CARD_NUMBER_Y_OFFSET
        upper_hp = math.ceil(hp / 2)
        lower_hp = hp - upper_hp
        sections = [upper_hp, lower_hp] if lower_hp else [upper_hp]
        section_line_counts = [max(1, math.ceil(section_hp / BOXES_PER_LINE)) for section_hp in sections]
        total_lines = sum(section_line_counts)
        total_height = max(0, total_lines - 1) * BOX_ROW_PITCH + (BOX_SECTION_GAP if len(sections) == 2 else 0)
        current_y = card_bottom + BOX_BASELINE_OFFSET + total_height
        for section_index, section_hp in enumerate(sections):
            remaining = section_hp
            for _ in range(section_line_counts[section_index]):
                line_hp = min(BOXES_PER_LINE, remaining)
                line_width = 0.0
                for box_index in range(line_hp):
                    if box_index:
                        line_width += BOX_GAP
                        if box_index % 5 == 0:
                            line_width += BOX_GROUP_GAP
                    line_width += BOX_SIZE
                line_left = card_left + TEXT_LEFT_INSET
                x = line_left
                for box_index in range(line_hp):
                    commands.append(f"{x:.2f} {current_y:.2f} {BOX_SIZE:.2f} {BOX_SIZE:.2f} re S\n")
                    x += BOX_SIZE
                    if box_index != line_hp - 1:
                        x += BOX_GAP
                        if (box_index + 1) % 5 == 0:
                            x += BOX_GROUP_GAP
                remaining -= line_hp
                current_y -= BOX_ROW_PITCH
            if section_index != len(sections) - 1:
                current_y -= BOX_SECTION_GAP
    commands.append("Q\n")
    return "".join(commands).encode("ascii")


def build_overlay_page(width: float, height: float, commands: bytes) -> PageObject:
    overlay = PageObject.create_blank_page(width=width, height=height)
    stream = DecodedStreamObject()
    stream.set_data(commands)
    overlay[NameObject("/Contents")] = stream
    overlay[NameObject("/Resources")] = DictionaryObject()
    return overlay


def write_pdf_with_hp(cards: list[dict[str, object]]) -> None:
    hp_by_num = {
        int(card["Num"]): int(card["HP"])
        for card in cards
        if isinstance(card.get("Num"), int) and isinstance(card.get("HP"), int)
    }
    reader = PdfReader(str(SOURCE_PDF_PATH))
    writer = PdfWriter()
    positions_by_page = extract_card_number_positions(reader)
    for page_index, page in enumerate(reader.pages):
        overlay_commands = build_overlay_commands(positions_by_page.get(page_index, []), hp_by_num)
        overlay_page = build_overlay_page(
            float(page.mediabox.width),
            float(page.mediabox.height),
            overlay_commands,
        )
        page.merge_page(overlay_page)
        writer.add_page(page)
    OUTPUT_PDF_PATH.parent.mkdir(parents=True, exist_ok=True)
    with OUTPUT_PDF_PATH.open("wb") as file_obj:
        writer.write(file_obj)


def load_workbook_data() -> tuple[list[SheetInfo], list[ColumnDef], list[dict[str, object]], list[dict[str, object]]]:
    with zipfile.ZipFile(XLSX_PATH) as zf:
        shared_strings = parse_shared_strings(zf)
        sheet_pairs = parse_workbook_sheets(zf)
        sheet_infos: list[SheetInfo] = []
        parsed_sheets: dict[str, list[dict[str, object]]] = {}
        for sheet_name, sheet_path in sheet_pairs:
            rows = parse_sheet_rows(zf, sheet_path, shared_strings)
            parsed_sheets[sheet_name] = rows
            max_column = max((excel_column_index(col) for row in rows for col in row), default=0)
            sheet_infos.append(
                SheetInfo(
                    name=sheet_name,
                    path=sheet_path,
                    row_count=len(rows),
                    column_count=max_column,
                )
            )
    stats_columns = build_column_defs(parsed_sheets["Stats"][0], parsed_sheets["Stats"], "Stats")
    pic_columns = build_column_defs(parsed_sheets["PicShapeMap"][0], parsed_sheets["PicShapeMap"], "PicShapeMap")
    stats_rows = materialize_rows(parsed_sheets["Stats"], stats_columns)
    pic_rows = materialize_rows(parsed_sheets["PicShapeMap"], pic_columns)
    return sheet_infos, stats_columns, stats_rows, pic_rows


def main() -> None:
    sheet_infos, stats_columns, stats_rows, pic_rows = load_workbook_data()
    markdown = build_markdown(sheet_infos, stats_columns, stats_rows, pic_rows)
    OUTPUT_MD_PATH.write_text(markdown, encoding="utf-8")
    write_pdf_with_hp(stats_rows)
    print(f"Wrote {OUTPUT_MD_PATH}")
    print(f"Wrote {OUTPUT_PDF_PATH}")


if __name__ == "__main__":
    main()

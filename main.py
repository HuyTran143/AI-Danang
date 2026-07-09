from __future__ import annotations

import argparse
import logging
import math
import re
import sys
import zipfile
from collections import defaultdict
from dataclasses import dataclass
from datetime import UTC, date, datetime, timedelta
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
EXPECTED_COLUMNS = ["STT", "Ngày", "Thời gian", "Trưởng ca", "Nội dung"]
OUTPUT_COLUMNS = ["STT", "Ngày", "Tên phân xưởng", "Nội dung"]


@dataclass
class SheetInfo:
    file_name: str
    sheet_name: str
    sheet_path: str
    used_range: str
    headers: list[str]
    data_rows: int
    column_types: dict[str, set[str]]


@dataclass
class InputRecord:
    source_file: str
    workshop: str
    work_date: str
    start_time: str
    end_time: str
    leader: str
    content: str


def main() -> int:
    configure_console()
    parser = argparse.ArgumentParser(
        description="Tổng hợp báo cáo SCADA từ các file PX*.xlsx và tạo file Excel báo cáo."
    )
    parser.add_argument(
        "--input",
        default=None,
        help="Thư mục chứa file dữ liệu .xlsx. Mặc định dùng ./data nếu có, ngược lại dùng thư mục hiện tại.",
    )
    parser.add_argument(
        "--output-dir",
        default=".",
        help="Thư mục lưu file báo cáo đầu ra. Mặc định là thư mục hiện tại.",
    )
    parser.add_argument(
        "--log-dir",
        default="logs",
        help="Thư mục lưu file log. Mặc định là ./logs.",
    )
    args = parser.parse_args()

    base_dir = Path(__file__).resolve().parent
    run_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    input_dir = Path(args.input).resolve() if args.input else default_input_dir(base_dir)
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    log_dir = Path(args.log_dir).resolve()
    log_file = setup_logging(log_dir, run_timestamp)
    logging.info("Bắt đầu tổng hợp báo cáo SCADA")
    logging.info("Thư mục dữ liệu đầu vào: %s", input_dir)
    logging.info("Thư mục báo cáo đầu ra: %s", output_dir)

    xlsx_files = find_input_files(input_dir)
    logging.info("Tìm thấy %s file .xlsx đầu vào", len(xlsx_files))
    if not xlsx_files:
        message = f"Không tìm thấy file .xlsx trong: {input_dir}"
        logging.error(message)
        print(message)
        return 1

    sheet_infos: list[SheetInfo] = []
    records: list[InputRecord] = []
    warnings: list[str] = []

    for file_path in xlsx_files:
        logging.info("Đang đọc file: %s", file_path.name)
        try:
            workbook = read_xlsx(file_path)
        except Exception as exc:  # noqa: BLE001 - report and continue with other files
            warning = f"Không đọc được {file_path.name}: {exc}"
            warnings.append(warning)
            logging.exception(warning)
            continue

        for sheet_name, sheet_path, used_range, rows in workbook:
            info = describe_sheet(file_path.name, sheet_name, sheet_path, used_range, rows)
            sheet_infos.append(info)
            before_count = len(records)
            records.extend(extract_records(file_path.name, rows, warnings))
            logging.info(
                "Đọc sheet %s (%s), vùng %s, thêm %s bản ghi",
                sheet_name,
                sheet_path,
                used_range,
                len(records) - before_count,
            )

    records.sort(key=lambda row: (row.work_date, workshop_sort_key(row.workshop), row.start_time))
    logging.info("Tổng số bản ghi sau chuẩn hóa: %s", len(records))

    report_rows = build_report_rows(records)
    validate_step_3_rows(report_rows)
    logging.info("Dữ liệu đầu ra đã qua kiểm tra bước 3: %s dòng", len(report_rows))
    output_file = output_dir / f"Baocao_TH_{run_timestamp}.xlsx"
    write_xlsx(output_file, OUTPUT_COLUMNS, report_rows, sheet_name="Bao cao tong hop")
    logging.info("Đã tạo file báo cáo: %s", output_file)
    for warning in warnings:
        logging.warning(warning)

    print_step_1(sheet_infos, len(xlsx_files), warnings)
    print_step_2(records)
    print_step_3(output_file, report_rows, log_file)
    logging.info("Hoàn thành tổng hợp báo cáo SCADA")
    return 0


def configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")


def setup_logging(log_dir: Path, run_timestamp: str) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / f"scada_{run_timestamp}.log"
    logging.basicConfig(
        filename=log_file,
        level=logging.INFO,
        encoding="utf-8",
        format="%(asctime)s | %(levelname)s | %(message)s",
    )
    return log_file


def default_input_dir(base_dir: Path) -> Path:
    data_dir = base_dir / "data"
    return data_dir if data_dir.exists() else base_dir


def find_input_files(input_dir: Path) -> list[Path]:
    return sorted(
        file_path
        for file_path in input_dir.glob("*.xlsx")
        if not file_path.name.startswith("~$")
        and not file_path.name.startswith("Baocao_TH_")
    )


def read_xlsx(file_path: Path) -> list[tuple[str, str, str, list[list[Any]]]]:
    with zipfile.ZipFile(file_path) as archive:
        shared_strings = read_shared_strings(archive)
        sheets = read_sheet_metadata(archive)
        result = []
        for sheet_name, sheet_path in sheets:
            used_range, rows = read_sheet_rows(archive, sheet_path, shared_strings)
            result.append((sheet_name, sheet_path, used_range, rows))
        return result


def read_shared_strings(archive: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in archive.namelist():
        return []

    root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    strings: list[str] = []
    for si in root.findall(f"{{{NS_MAIN}}}si"):
        parts = [node.text or "" for node in si.findall(f".//{{{NS_MAIN}}}t")]
        strings.append("".join(parts))
    return strings


def read_sheet_metadata(archive: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
    rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    rels = {
        rel.attrib["Id"]: normalize_xl_target(rel.attrib["Target"])
        for rel in rels_root.findall(f"{{{NS_PKG_REL}}}Relationship")
    }

    sheets: list[tuple[str, str]] = []
    for sheet in workbook_root.findall(f".//{{{NS_MAIN}}}sheet"):
        rel_id = sheet.attrib.get(f"{{{NS_REL}}}id")
        if not rel_id or rel_id not in rels:
            continue
        sheets.append((sheet.attrib.get("name", "Sheet"), rels[rel_id]))
    return sheets


def normalize_xl_target(target: str) -> str:
    target = target.lstrip("/")
    if target.startswith("xl/"):
        return target
    return f"xl/{target}"


def read_sheet_rows(
    archive: zipfile.ZipFile,
    sheet_path: str,
    shared_strings: list[str],
) -> tuple[str, list[list[Any]]]:
    root = ET.fromstring(archive.read(sheet_path))
    dimension = root.find(f"{{{NS_MAIN}}}dimension")
    used_range = dimension.attrib.get("ref", "") if dimension is not None else ""

    rows_by_number: dict[int, dict[int, Any]] = {}
    max_col = 0
    for row in root.findall(f".//{{{NS_MAIN}}}row"):
        row_num = int(row.attrib.get("r", len(rows_by_number) + 1))
        cells: dict[int, Any] = {}
        for cell in row.findall(f"{{{NS_MAIN}}}c"):
            ref = cell.attrib.get("r", "")
            col_num = column_index(ref)
            max_col = max(max_col, col_num)
            cells[col_num] = cell_value(cell, shared_strings)
        rows_by_number[row_num] = cells

    rows: list[list[Any]] = []
    for row_num in range(1, max(rows_by_number, default=0) + 1):
        cells = rows_by_number.get(row_num, {})
        rows.append([cells.get(col_num, "") for col_num in range(1, max_col + 1)])
    return used_range, rows


def column_index(cell_ref: str) -> int:
    letters = re.sub(r"[^A-Z]", "", cell_ref.upper())
    value = 0
    for letter in letters:
        value = value * 26 + ord(letter) - ord("A") + 1
    return value


def cell_value(cell: ET.Element, shared_strings: list[str]) -> Any:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.findall(f".//{{{NS_MAIN}}}t"))

    value_node = cell.find(f"{{{NS_MAIN}}}v")
    raw_value = value_node.text if value_node is not None else ""
    if raw_value == "":
        return ""

    if cell_type == "s":
        index = int(float(raw_value))
        return shared_strings[index] if 0 <= index < len(shared_strings) else ""
    if cell_type == "b":
        return raw_value == "1"
    if cell_type == "str":
        return raw_value

    try:
        number = float(raw_value)
        return int(number) if number.is_integer() else number
    except ValueError:
        return raw_value


def describe_sheet(
    file_name: str,
    sheet_name: str,
    sheet_path: str,
    used_range: str,
    rows: list[list[Any]],
) -> SheetInfo:
    headers = [str(value).strip() for value in first_non_empty_row(rows)]
    data = rows[1:] if rows else []
    column_types: dict[str, set[str]] = defaultdict(set)

    for row in data:
        for index, header in enumerate(headers):
            value = row[index] if index < len(row) else ""
            if value not in ("", None):
                column_types[header].add(observed_type(value))

    return SheetInfo(
        file_name=file_name,
        sheet_name=sheet_name,
        sheet_path=sheet_path,
        used_range=used_range,
        headers=headers,
        data_rows=sum(1 for row in data if any(cell not in ("", None) for cell in row)),
        column_types=column_types,
    )


def first_non_empty_row(rows: list[list[Any]]) -> list[Any]:
    for row in rows:
        if any(value not in ("", None) for value in row):
            return row
    return []


def observed_type(value: Any) -> str:
    if isinstance(value, bool):
        return "logic"
    if isinstance(value, int):
        return "số nguyên"
    if isinstance(value, float):
        return "số thập phân"
    return "văn bản"


def extract_records(file_name: str, rows: list[list[Any]], warnings: list[str]) -> list[InputRecord]:
    if not rows:
        return []

    headers = [str(value).strip() for value in rows[0]]
    header_map = {normalize_header(header): index for index, header in enumerate(headers)}
    missing = [col for col in EXPECTED_COLUMNS if normalize_header(col) not in header_map]
    if missing:
        warnings.append(f"{file_name}: thiếu cột {', '.join(missing)}")
        return []

    records: list[InputRecord] = []
    workshop = workshop_from_file(file_name)
    for row in rows[1:]:
        if not any(value not in ("", None) for value in row):
            continue

        work_date = format_excel_date(get_cell(row, header_map, "Ngày"))
        start_time = format_excel_time(get_cell(row, header_map, "Thời gian"))
        leader = clean_text(get_cell(row, header_map, "Trưởng ca"))
        content = clean_text(get_cell(row, header_map, "Nội dung"))
        records.append(
            InputRecord(
                source_file=file_name,
                workshop=workshop,
                work_date=work_date,
                start_time=start_time,
                end_time=add_hours(start_time, 8),
                leader=leader or "[trống]",
                content=content or "[trống]",
            )
        )
    return records


def normalize_header(value: str) -> str:
    return re.sub(r"\s+", " ", value.strip().lower())


def get_cell(row: list[Any], header_map: dict[str, int], header: str) -> Any:
    index = header_map[normalize_header(header)]
    return row[index] if index < len(row) else ""


def workshop_from_file(file_name: str) -> str:
    match = re.search(r"PX\s*(\d+)", Path(file_name).stem, flags=re.IGNORECASE)
    if match:
        return f"Phân xưởng {int(match.group(1))}"
    return Path(file_name).stem


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    return str(value).strip()


def format_excel_date(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)):
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).strftime("%Y-%m-%d")

    text = clean_text(value)
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return text


def format_excel_time(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)):
        seconds = round((float(value) % 1) * 24 * 60 * 60)
        hours = (seconds // 3600) % 24
        minutes = (seconds % 3600) // 60
        return f"{hours:02d}:{minutes:02d}"

    text = clean_text(value)
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(text, fmt).strftime("%H:%M")
        except ValueError:
            pass
    return text


def add_hours(time_text: str, hours: int) -> str:
    try:
        parsed = datetime.strptime(time_text, "%H:%M")
    except ValueError:
        return time_text
    return (parsed + timedelta(hours=hours)).strftime("%H:%M")


def workshop_sort_key(workshop: str) -> tuple[int, str]:
    match = re.search(r"(\d+)", workshop)
    return (int(match.group(1)) if match else 999_999, workshop)


def build_report_rows(records: list[InputRecord]) -> list[list[Any]]:
    rows: list[list[Any]] = []
    for index, record in enumerate(records, start=1):
        content = (
            f"Ca {record.start_time}-{record.end_time}; "
            f"Trưởng ca: {record.leader}; "
            f"Nội dung: {record.content}"
        )
        rows.append([index, record.work_date, record.workshop, content])
    return rows


def validate_step_3_rows(rows: list[list[Any]]) -> None:
    for expected_stt, row in enumerate(rows, start=1):
        if len(row) != len(OUTPUT_COLUMNS):
            raise ValueError(
                f"Dòng {expected_stt} của báo cáo có {len(row)} cột, "
                f"không đúng yêu cầu {len(OUTPUT_COLUMNS)} cột."
            )
        if row[0] != expected_stt:
            raise ValueError(f"STT dòng {expected_stt} không liên tục.")
        if not str(row[1]).strip():
            raise ValueError(f"Dòng {expected_stt} thiếu Ngày.")
        if not str(row[2]).strip():
            raise ValueError(f"Dòng {expected_stt} thiếu Tên phân xưởng.")
        content = str(row[3])
        if not re.match(r"^Ca \d{2}:\d{2}-\d{2}:\d{2}; Trưởng ca: .+; Nội dung: .+$", content):
            raise ValueError(f"Dòng {expected_stt} có Nội dung không đúng mẫu bước 3.")


def write_xlsx(output_file: Path, headers: list[str], rows: list[list[Any]], sheet_name: str) -> None:
    with zipfile.ZipFile(output_file, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types_xml())
        archive.writestr("_rels/.rels", root_rels_xml())
        archive.writestr("xl/workbook.xml", workbook_xml(sheet_name))
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml())
        archive.writestr("xl/styles.xml", styles_xml())
        archive.writestr("docProps/core.xml", core_xml())
        archive.writestr("docProps/app.xml", app_xml(sheet_name))
        archive.writestr("xl/worksheets/sheet1.xml", worksheet_xml(headers, rows))


def worksheet_xml(headers: list[str], rows: list[list[Any]]) -> bytes:
    worksheet = ET.Element(
        "worksheet",
        {
            "xmlns": NS_MAIN,
            "xmlns:r": NS_REL,
        },
    )
    dimension = ET.SubElement(worksheet, "dimension")
    dimension.set("ref", f"A1:{column_letter(len(headers))}{len(rows) + 1}")
    sheet_views = ET.SubElement(worksheet, "sheetViews")
    sheet_view = ET.SubElement(sheet_views, "sheetView", {"workbookViewId": "0"})
    ET.SubElement(
        sheet_view,
        "pane",
        {
            "ySplit": "1",
            "topLeftCell": "A2",
            "activePane": "bottomLeft",
            "state": "frozen",
        },
    )
    cols = ET.SubElement(worksheet, "cols")
    widths = [8, 14, 18, 80]
    for index, width in enumerate(widths, start=1):
        ET.SubElement(
            cols,
            "col",
            {
                "min": str(index),
                "max": str(index),
                "width": str(width),
                "customWidth": "1",
            },
        )

    sheet_data = ET.SubElement(worksheet, "sheetData")
    append_xml_row(sheet_data, 1, headers)
    for row_index, row in enumerate(rows, start=2):
        append_xml_row(sheet_data, row_index, row)
    ET.SubElement(
        worksheet,
        "autoFilter",
        {"ref": f"A1:{column_letter(len(headers))}{len(rows) + 1}"},
    )
    ET.SubElement(
        worksheet,
        "pageMargins",
        {
            "left": "0.7",
            "right": "0.7",
            "top": "0.75",
            "bottom": "0.75",
            "header": "0.3",
            "footer": "0.3",
        },
    )
    return xml_bytes(worksheet)


def append_xml_row(sheet_data: ET.Element, row_index: int, values: list[Any]) -> None:
    row = ET.SubElement(sheet_data, "row", {"r": str(row_index)})
    for col_index, value in enumerate(values, start=1):
        cell = ET.SubElement(
            row,
            "c",
            {
                "r": f"{column_letter(col_index)}{row_index}",
                "s": "1" if row_index == 1 else ("2" if col_index == 4 else "0"),
                "t": "inlineStr",
            },
        )
        inline = ET.SubElement(cell, "is")
        text = ET.SubElement(inline, "t")
        text.text = "" if value is None else str(value)


def column_letter(index: int) -> str:
    letters = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return letters


def xml_bytes(root: ET.Element) -> bytes:
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def content_types_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>"""


def root_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""


def workbook_xml(sheet_name: str) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">
  <sheets>
    <sheet name="{escape_attr(sheet_name)}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""


def workbook_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""


def styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
</styleSheet>"""


def core_xml() -> str:
    now = datetime.now(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>SCADA main.py</dc:creator>
  <cp:lastModifiedBy>SCADA main.py</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>"""


def app_xml(sheet_name: str) -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Python</Application>
  <TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>{escape_attr(sheet_name)}</vt:lpstr></vt:vector></TitlesOfParts>
</Properties>"""


def escape_attr(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace('"', "&quot;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def print_step_1(sheet_infos: list[SheetInfo], total_files: int, warnings: list[str]) -> None:
    successful_files = len({info.file_name for info in sheet_infos})
    print("\n=== Bước 1: Cấu trúc file hiện tại ===")
    print(f"Đã tìm thấy {total_files} file .xlsx, đọc thành công {successful_files} file.")
    print_table(
        ["File", "Sheet", "Vùng dữ liệu", "Số dòng dữ liệu", "Cột"],
        [
            [
                info.file_name,
                info.sheet_name,
                info.used_range,
                info.data_rows,
                ", ".join(info.headers),
            ]
            for info in sheet_infos
        ],
    )

    print("\nKiểu dữ liệu quan sát được:")
    type_rows = []
    combined: dict[str, set[str]] = defaultdict(set)
    for info in sheet_infos:
        for col, types in info.column_types.items():
            combined[col].update(types)
    for col in EXPECTED_COLUMNS:
        type_rows.append([col, ", ".join(sorted(combined.get(col, {"[trống]"}))), ""])
    print_table(["Cột", "Kiểu dữ liệu quan sát được", "Ghi chú"], type_rows)

    if warnings:
        print("\nLưu ý:")
        for warning in warnings:
            print(f"- {warning}")


def print_step_2(records: list[InputRecord]) -> None:
    grouped: dict[str, list[InputRecord]] = defaultdict(list)
    for record in records:
        grouped[record.work_date].append(record)

    print("\n=== Bước 2: Tổng hợp nội dung công việc theo ngày ===")
    print(f"Tổng số bản ghi: {len(records)}; số ngày được tổng hợp: {len(grouped)}.")
    print(
        "Tổng hợp từ các trường đầu vào: Ngày, Thời gian, Trưởng ca, Nội dung và tên phân xưởng suy ra từ tên file."
    )

    summary_rows = []
    for work_date in sorted(grouped):
        rows = grouped[work_date]
        workshops = sorted({row.workshop for row in rows}, key=workshop_sort_key)
        content = " | ".join(
            f"{row.workshop} {row.start_time}: {row.leader} - {row.content}" for row in rows
        )
        summary_rows.append([work_date, len(rows), ", ".join(workshops), content])
    print_table(
        ["Ngày", "Số bản ghi", "Phân xưởng có báo cáo", "Nội dung tổng hợp"],
        summary_rows,
        max_width=80,
    )


def print_step_3(output_file: Path, rows: list[list[Any]], log_file: Path) -> None:
    print("\n=== Bước 3: File Excel báo cáo tổng hợp ===")
    structure_rows = [
        ["STT", "Số thứ tự", "Đánh số liên tục sau khi sắp xếp"],
        ["Ngày", "Ngày làm việc", "Chuẩn hóa yyyy-mm-dd"],
        ["Tên phân xưởng", "Phân xưởng nguồn", "Suy ra từ tên file PX*.xlsx"],
        [
            "Nội dung",
            "Nội dung báo cáo",
            "Ca HH:MM-HH:MM; Trưởng ca: <tên>; Nội dung: <nội dung gốc>",
        ],
    ]
    print_table(["Cột", "Ý nghĩa", "Quy tắc tạo dữ liệu"], structure_rows)
    print(f"\nĐã tạo file: {output_file}")
    print(f"File log: {log_file}")
    print("\nMột số dòng đầu:")
    print_table(OUTPUT_COLUMNS, rows[:5], max_width=90)


def print_table(headers: list[Any], rows: list[list[Any]], max_width: int = 50) -> None:
    prepared = [[clip(cell, max_width) for cell in headers]]
    prepared.extend([[clip(cell, max_width) for cell in row] for row in rows])
    widths = [
        max(len(str(row[index])) for row in prepared)
        for index in range(len(headers))
    ]
    line = "| " + " | ".join(str(headers[index]).ljust(widths[index]) for index in range(len(headers))) + " |"
    sep = "| " + " | ".join("-" * widths[index] for index in range(len(headers))) + " |"
    print(line)
    print(sep)
    for row in prepared[1:]:
        print("| " + " | ".join(str(row[index]).ljust(widths[index]) for index in range(len(headers))) + " |")


def clip(value: Any, max_width: int) -> str:
    text = "" if value is None else str(value)
    return text if len(text) <= max_width else text[: max_width - 3] + "..."


if __name__ == "__main__":
    sys.exit(main())

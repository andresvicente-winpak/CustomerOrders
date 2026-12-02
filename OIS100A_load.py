import pandas as pd
import openpyxl
import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
TRANSLATION_DIR = BASE_DIR / "translation tables"
TEMPLATE_PATH = BASE_DIR / "OIS100A.xlsx"
TRANSFORMATIONS_PATH = BASE_DIR / "transformations.xlsx"
SELECTED_WORKBOOK = None
APPLIED_TRANSFORMATIONS_SHEET = "Applied Transformations"
BLANK_OUTPUT_FIELDS = {"CONO"}

SOURCE_PREFIX_LENGTH = {
    "OOHEAD": 2,
    "OOLINE": 2,
    "OOCHRG": 2,
}

MANIFEST_COLUMNS = [
    "Source Table",
    "Target SDT Sheet",
    "Target Field",
    "Source Field",
    "Value Source",
    "Transformation Type",
    "Transformation Details",
    "Lookup Workbook",
    "Lookup Sheet",
    "Lookup Key Column(s)",
    "Lookup Result Column",
    "Included In Output",
    "Implementation ID",
]

def source_mapping(
    source_table,
    target_sheet,
    target_field,
    source_field,
    transform_type="Direct copy",
    details="Copy source value as text.",
    lookup_workbook="",
    lookup_sheet="",
    lookup_key_columns="",
    lookup_result_column="",
    implementation_id="",
):
    return {
        "source_table": source_table,
        "target_sheet": target_sheet,
        "target_field": target_field,
        "source_field": source_field,
        "value_source": "Source field",
        "transform_type": transform_type,
        "details": details,
        "lookup_workbook": lookup_workbook,
        "lookup_sheet": lookup_sheet,
        "lookup_key_columns": lookup_key_columns,
        "lookup_result_column": lookup_result_column,
        "included": "Yes",
        "implementation_id": implementation_id,
    }

def static_mapping(source_table, target_sheet, target_field, static_key, details):
    return {
        "source_table": source_table,
        "target_sheet": target_sheet,
        "target_field": target_field,
        "source_field": "",
        "static_key": static_key,
        "value_source": "Static value",
        "transform_type": "Static",
        "details": details,
        "lookup_workbook": "",
        "lookup_sheet": "",
        "lookup_key_columns": "",
        "lookup_result_column": "",
        "included": "Yes",
        "implementation_id": f"static_{target_field.lower()}",
    }

LINE_MAPPINGS = [
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "CONO", "OBCONO"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "ORNO", "OBORNO"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "ITNO", "OBITNO"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "ORQT", "OBORQT"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "SAPR", "OBSAPR"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "WHLO", "OBWHLO"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "DWDT", "OBDWDT"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "PONR", "OBPONR"),
    source_mapping("OOLINE", "API_OIS100MI_AddBatchLine", "POSX", "OBPOSX"),
    source_mapping(
        "OOLINE",
        "API_OIS100MI_AddBatchLine",
        "ALUN",
        "OBALUN",
        transform_type="Rule",
        details="If OBALUN is FT, output KFT. Otherwise keep OBALUN.",
        implementation_id="line_alt_uom_ft_to_kft",
    ),
    source_mapping(
        "OOLINE",
        "API_OIS100MI_AddBatchLine",
        "SACD",
        "OBSACD",
        transform_type="Conditional rule",
        details="If OBALUN is FT and OBSACD is greater than 999, output 1. Otherwise keep OBSACD.",
        implementation_id="line_sales_price_quantity_max",
    ),
]

CHARGE_MAPPINGS = [
    source_mapping("OOCHRG", "API_OIS100MI_AddBatchHeadChg", "CONO", "OECONO"),
    source_mapping("OOCHRG", "API_OIS100MI_AddBatchHeadChg", "ORNO", "OEORNO"),
    source_mapping(
        "OOCHRG",
        "API_OIS100MI_AddBatchHeadChg",
        "CRID",
        "OECRID",
        transform_type="Lookup table",
        details="Translate Movex charge type to M3 charge type. If no lookup match exists, keep OECRID.",
        lookup_workbook="Date Conversion Charge Types.xlsx",
        lookup_sheet="Translation",
        lookup_key_columns="OLD",
        lookup_result_column="NEW",
        implementation_id="charge_type_lookup",
    ),
    source_mapping("OOCHRG", "API_OIS100MI_AddBatchHeadChg", "CRAM", "OECRAM"),
    source_mapping("OOCHRG", "API_OIS100MI_AddBatchHeadChg", "CRD0", "OECRD0"),
    source_mapping("OOCHRG", "API_OIS100MI_AddBatchHeadChg", "CUCD", "OECUCD"),
]

TEXT_MAPPINGS = [
    source_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "ORNO", "OAORNO"),
    source_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "PARM", "PARM"),
    source_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "PONR", "PONR"),
    static_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "CONO", "global_cono", "Use the first OACONO value from OOHEAD."),
    static_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "TYPE", "text_type", "Always output 1."),
    static_mapping("OOTEXT", "API_OIS100MI_AddBatchText", "TYTR", "text_tytr", "Always output 2."),
]

def get_unique_filename(base_path):
    if not os.path.exists(base_path):
        return base_path
    
    filename, extension = os.path.splitext(base_path)
    counter = 1
    while os.path.exists(f"{filename}_rev{counter}{extension}"):
        counter += 1
    return f"{filename}_rev{counter}{extension}"

def normalize_column_name(value):
    return re.sub(r"\s+", " ", str(value).strip()).lower()

def is_blank(value):
    return pd.isna(value) or str(value).strip() == ""

def normalize_lookup_key(value):
    if is_blank(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def powershell_quote(value):
    return "'" + str(value).replace("'", "''") + "'"

def excel_cell_text(cell):
    # pandas ignores numeric display masks, so retain zero-padded codes here.
    if cell.data_type == "n" and cell.value is not None:
        mask = cell.number_format.split(";", 1)[0]
        if re.fullmatch(r"0+", mask) and float(cell.value).is_integer():
            return format(int(cell.value), f"0{len(mask)}d")
    return output_text_value(cell.value)

def read_excel_as_text(path, **kwargs):
    """Retain literal text and numeric codes displayed with zero padding."""
    if Path(path).suffix.lower() not in {".xlsx", ".xlsm"}:
        return pd.read_excel(path, **kwargs)

    with pd.ExcelFile(path, engine="openpyxl") as excel:
        df = pd.read_excel(excel, **kwargs)
        sheet = kwargs.get("sheet_name", 0)
        sheet_name = excel.sheet_names[sheet] if isinstance(sheet, int) else sheet
        ws = excel.book[sheet_name]
        header_row = kwargs.get("header", 0)
        for row_index, cells in enumerate(ws.iter_rows(min_row=header_row + 2)):
            if row_index >= len(df):
                break
            for column_index, cell in enumerate(cells):
                if column_index >= len(df.columns):
                    break
                if cell.data_type == "n" and cell.value is not None:
                    df.iat[row_index, column_index] = excel_cell_text(cell)
        return df

def read_excel_with_lock_fallback(path, **kwargs):
    kwargs.setdefault("dtype", str)
    kwargs.setdefault("keep_default_na", False)

    try:
        return read_excel_as_text(path, **kwargs)
    except PermissionError:
        with tempfile.NamedTemporaryFile(suffix=Path(path).suffix, delete=False) as temp_file:
            temp_path = Path(temp_file.name)
        try:
            try:
                shutil.copy2(path, temp_path)
            except PermissionError:
                command = (
                    f"Copy-Item -LiteralPath {powershell_quote(path)} "
                    f"-Destination {powershell_quote(temp_path)} -Force"
                )
                subprocess.run(
                    [
                        "powershell",
                        "-NoProfile",
                        "-Command",
                        command,
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                )
            return read_excel_as_text(temp_path, **kwargs)
        finally:
            try:
                temp_path.unlink(missing_ok=True)
            except PermissionError:
                pass

def load_workbook_with_lock_fallback(path, **kwargs):
    try:
        return openpyxl.load_workbook(path, **kwargs)
    except PermissionError:
        with tempfile.NamedTemporaryFile(suffix=Path(path).suffix, delete=False) as temp_file:
            temp_path = Path(temp_file.name)
        try:
            try:
                shutil.copy2(path, temp_path)
            except PermissionError:
                command = (
                    f"Copy-Item -LiteralPath {powershell_quote(path)} "
                    f"-Destination {powershell_quote(temp_path)} -Force"
                )
                subprocess.run(
                    [
                        "powershell",
                        "-NoProfile",
                        "-Command",
                        command,
                    ],
                    check=True,
                    capture_output=True,
                    text=True,
                )
            return openpyxl.load_workbook(temp_path, **kwargs)
        finally:
            try:
                temp_path.unlink(missing_ok=True)
            except PermissionError:
                pass

def load_conversion_fields(path, sheet_name):
    df = read_excel_with_lock_fallback(path, sheet_name=sheet_name)
    columns = {normalize_column_name(col): col for col in df.columns}
    field_col = columns.get("m3 field name")
    conversion_col = columns.get("conversion input")

    if not field_col or not conversion_col:
        raise ValueError(f"Missing required columns in {path.name} sheet {sheet_name}")

    output_fields = []
    conversion_yes = df[conversion_col].astype(str).str.strip().str.lower().eq("yes")
    for field in df.loc[conversion_yes, field_col].dropna():
        field_name = str(field).strip().upper()
        if field_name:
            output_fields.append(field_name)
    return output_fields

def build_prefixed_field_map(source_sheet, source_fields):
    prefix_length = SOURCE_PREFIX_LENGTH[source_sheet]
    return {source_field[prefix_length:]: source_field for source_field in source_fields}

def build_header_mappings(head_fields):
    entries = []
    target_field_overrides = {
        "OAORNO": "OFNO",
    }
    transform_details = {
        "OAORNO": {
            "details": "Copy Movex order number OAORNO to target OFNO.",
            "implementation_id": "header_orno_to_ofno",
        },
        "OAORTP": {
            "transform_type": "Lookup table",
            "details": "Translate Movex order type to M3 order type. If no lookup match exists, keep OAORTP.",
            "lookup_workbook": "OOTYPE.xlsb",
            "lookup_sheet": "Translation",
            "lookup_key_columns": "OLD",
            "lookup_result_column": "NEW",
            "implementation_id": "order_type_lookup",
        },
        "OATEDL": {
            "transform_type": "Multi-key lookup table",
            "details": "Translate delivery terms using OATEDL plus OALNCD. If no lookup match exists, keep OATEDL.",
            "lookup_workbook": "delivery terms.xlsx",
            "lookup_sheet": "Sheet1",
            "lookup_key_columns": "Old OATEDL, Old OALNCD",
            "lookup_result_column": "New TEDL",
            "implementation_id": "delivery_terms_lookup",
        },
        "OAFACI": {
            "transform_type": "Conditional rule",
            "details": "If OAFACI is 200, output 260. Otherwise keep OAFACI.",
            "implementation_id": "header_faci_200_to_260",
        },
        "OACRTP": {
            "transform_type": "Fixed override",
            "details": "Always output 01.",
            "implementation_id": "header_crtp_fixed_01",
        },
        "OATAXC": {
            "transform_type": "Lookup table",
            "details": "Translate Movex order type to M3 order type. If no lookup match exists, keep OATAXC.",
            "lookup_workbook": "CRS130-Tax Code-TAXC2.xlsx",
            "lookup_sheet": "Translation",
            "lookup_key_columns": "OLD",
            "lookup_result_column": "NEW",
            "implementation_id": "header_taxc_000_to_not",
        },
    }

    for source_field in head_fields:
        target_field = target_field_overrides.get(
            source_field,
            source_field[SOURCE_PREFIX_LENGTH["OOHEAD"]:],
        )
        details = transform_details.get(source_field, {})
        entries.append(
            source_mapping(
                "OOHEAD",
                "API_OIS100MI_AddBatchHead",
                target_field,
                source_field,
                transform_type=details.get("transform_type", "Direct copy"),
                details=details.get("details", "Copy source value as text."),
                lookup_workbook=details.get("lookup_workbook", ""),
                lookup_sheet=details.get("lookup_sheet", ""),
                lookup_key_columns=details.get("lookup_key_columns", ""),
                lookup_result_column=details.get("lookup_result_column", ""),
                implementation_id=details.get("implementation_id", ""),
            )
        )
    return entries

def mappings_to_field_map(entries):
    return {
        entry["target_field"]: entry["source_field"]
        for entry in entries
        if entry.get("source_field")
    }

def mappings_to_static_values(entries, static_values):
    return {
        entry["target_field"]: static_values[entry["static_key"]]
        for entry in entries
        if entry.get("value_source") == "Static value"
    }

def mappings_to_transforms(entries, transform_handlers):
    transforms = {}
    for entry in entries:
        implementation_id = entry.get("implementation_id")
        source_field = entry.get("source_field")
        if implementation_id in transform_handlers and source_field:
            transforms[source_field] = transform_handlers[implementation_id]
    return transforms

def write_transformation_manifest(path, entries):
    wb = openpyxl.load_workbook(path)
    if APPLIED_TRANSFORMATIONS_SHEET in wb.sheetnames:
        del wb[APPLIED_TRANSFORMATIONS_SHEET]

    ws = wb.create_sheet(APPLIED_TRANSFORMATIONS_SHEET, 0)
    ws.append(MANIFEST_COLUMNS)

    for entry in entries:
        ws.append([
            entry.get("source_table", ""),
            entry.get("target_sheet", ""),
            entry.get("target_field", ""),
            entry.get("source_field", ""),
            entry.get("value_source", ""),
            entry.get("transform_type", ""),
            entry.get("details", ""),
            entry.get("lookup_workbook", ""),
            entry.get("lookup_sheet", ""),
            entry.get("lookup_key_columns", ""),
            entry.get("lookup_result_column", ""),
            entry.get("included", ""),
            entry.get("implementation_id", ""),
        ])

    header_fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E78")
    header_font = openpyxl.styles.Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = openpyxl.styles.Alignment(vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = {
        "A": 14,
        "B": 34,
        "C": 14,
        "D": 14,
        "E": 14,
        "F": 22,
        "G": 70,
        "H": 34,
        "I": 16,
        "J": 26,
        "K": 20,
        "L": 16,
        "M": 28,
    }
    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    wb.save(path)

def load_translation_table(path):
    df = read_excel_with_lock_fallback(path, sheet_name="Translation")
    columns = {normalize_column_name(col): col for col in df.columns}
    old_col = columns.get("old")
    new_col = columns.get("new")

    if not old_col or not new_col:
        raise ValueError(f"Translation table {path.name} must include Old and New columns")

    lookup = {}
    for _, row in df.iterrows():
        old_value = row[old_col]
        new_value = row[new_col]
        if is_blank(old_value) or is_blank(new_value):
            continue
        lookup[normalize_lookup_key(old_value)] = new_value
    return lookup

def load_multi_key_translation_table(path, old_columns, new_column, sheet_name=0):
    df = read_excel_with_lock_fallback(path, sheet_name=sheet_name)
    columns = {normalize_column_name(col): col for col in df.columns}
    old_source_columns = []

    for old_column in old_columns:
        source_column = columns.get(normalize_column_name(old_column))
        if not source_column:
            raise ValueError(f"Translation table {path.name} is missing column {old_column}")
        old_source_columns.append(source_column)

    new_source_column = columns.get(normalize_column_name(new_column))
    if not new_source_column:
        raise ValueError(f"Translation table {path.name} is missing column {new_column}")

    lookup = {}
    for _, row in df.iterrows():
        key = tuple(normalize_lookup_key(row[col]) for col in old_source_columns)
        new_value = row[new_source_column]
        if any(not value for value in key) or is_blank(new_value):
            continue
        lookup[key] = new_value
    return lookup

def translate_value(value, lookup):
    key = normalize_lookup_key(value)
    if not key:
        return value
    return lookup.get(key, value)

def translate_delivery_terms(value, row, lookup):
    key = (normalize_lookup_key(value), normalize_lookup_key(row.get("OALNCD")))
    if any(not key_part for key_part in key):
        return value
    return lookup.get(key, value)

def translate_sales_price_quantity(value, row):
    alt_unit = normalize_lookup_key(row.get("OBALUN")).upper()
    if alt_unit != "FT":
        return value

    try:
        quantity = float(str(value).replace(",", "").strip())
    except ValueError:
        return value

    if quantity > 999:
        return 1
    return value

def output_text_value(value):
    if pd.isna(value):
        return ""
    return str(value)

def write_text_cell(ws, row, column, value):
    cell = ws.cell(row=row, column=column)
    cell.number_format = "@"
    cell.value = output_text_value(value)
    # Setting the value can infer a formula or Excel error; force literal text.
    cell.data_type = "s"

def populate_all_sheets():
    OUTPUT_DIR.mkdir(exist_ok=True)

    # File definitions
    files = {
        'head': INPUT_DIR / "OOHEAD_dump.xlsx",
        'line': INPUT_DIR / "OOLINE_dump.xlsx",
        'chrg': INPUT_DIR / "OOCHRG_dump.xlsx",
        'text': INPUT_DIR / "OOTEXT_dump.xlsx",
        'sdt': TEMPLATE_PATH,
        'transformations': TRANSFORMATIONS_PATH,
        'ootype': TRANSLATION_DIR / "OOTYPE.xlsb",
        'delivery_terms': TRANSLATION_DIR / "delivery terms.xlsx",
        'charge_types': TRANSLATION_DIR / "Date Conversion Charge Types.xlsx",
    }

    # Verify all files exist
    for key, path in files.items():
        if not os.path.exists(path):
            raise FileNotFoundError(f"Missing required file: {path}")

    # Load SDT Workbook
    wb = load_workbook_with_lock_fallback(files['sdt'])

    # Load Dumps into DataFrames
    df_head = read_excel_with_lock_fallback(files['head'])
    df_line = read_excel_with_lock_fallback(files['line'])
    df_chrg = read_excel_with_lock_fallback(files['chrg'])
    df_text = read_excel_with_lock_fallback(files['text'])

    # Load transformation metadata and lookup tables
    head_fields = load_conversion_fields(files['transformations'], "OOHEAD")
    ootype_lookup = load_translation_table(files['ootype'])
    delivery_terms_lookup = load_multi_key_translation_table(
        files['delivery_terms'],
        old_columns=("Old OATEDL", "Old OALNCD"),
        new_column="New TEDL",
    )
    charge_type_lookup = load_translation_table(files['charge_types'])

    # Get CONO from Header (used for the Text sheet)
    global_cono = df_head['OACONO'].iloc[0] if not df_head.empty else ""

    header_mappings = build_header_mappings(head_fields)
    static_values = {
        "global_cono": global_cono,
        "text_type": 1,
        "text_tytr": 2,
    }
    transform_handlers = {
        "order_type_lookup": lambda value, row: translate_value(value, ootype_lookup),
        "delivery_terms_lookup": lambda value, row: translate_delivery_terms(value, row, delivery_terms_lookup),
        "header_faci_200_to_260": lambda value, row: "260" if normalize_lookup_key(value) == "200" else value,
        "header_crtp_fixed_01": lambda value, row: "01",
        "header_taxc_000_to_not": lambda value, row: {"000": "NOT","001": "TAX",}.get(normalize_lookup_key(value), value),
        "line_alt_uom_ft_to_kft": lambda value, row: "KFT" if normalize_lookup_key(value).upper() == "FT" else value,
        "line_sales_price_quantity_max": translate_sales_price_quantity,
        "charge_type_lookup": lambda value, row: translate_value(value, charge_type_lookup),
    }
    all_mappings = header_mappings + LINE_MAPPINGS + CHARGE_MAPPINGS + TEXT_MAPPINGS
    write_transformation_manifest(files['transformations'], all_mappings)

    configs = [
        {
            'name': 'Header',
            'df': df_head,
            'sheet': 'API_OIS100MI_AddBatchHead',
            'map': mappings_to_field_map(header_mappings),
            'transforms': mappings_to_transforms(header_mappings, transform_handlers),
        },
        {
            'name': 'Line',
            'df': df_line,
            'sheet': 'API_OIS100MI_AddBatchLine',
            'map': mappings_to_field_map(LINE_MAPPINGS),
            'transforms': mappings_to_transforms(LINE_MAPPINGS, transform_handlers),
        },
        {
            'name': 'Charge',
            'df': df_chrg,
            'sheet': 'API_OIS100MI_AddBatchHeadChg',
            'map': mappings_to_field_map(CHARGE_MAPPINGS),
            'transforms': mappings_to_transforms(CHARGE_MAPPINGS, transform_handlers),
        },
        {
            'name': 'Text',
            'df': df_text,
            'sheet': 'API_OIS100MI_AddBatchText',
            'map': mappings_to_field_map(TEXT_MAPPINGS),
            'statics': mappings_to_static_values(TEXT_MAPPINGS, static_values),
        }
    ]

    for config in configs:
        if config['sheet'] not in wb.sheetnames:
            print(f"Skipping {config['name']}: Sheet not found.")
            continue

        ws = wb[config['sheet']]

        # Include existing template values and otherwise unused output cells.
        # Rows 1-3 contain the template's field names and instructions.
        last_data_row = max(ws.max_row, 3 + len(config['df']))
        for cells in ws.iter_rows(min_row=4, max_row=last_data_row):
            for cell in cells:
                write_text_cell(ws, cell.row, cell.column, excel_cell_text(cell))

        # Use Column Header Technical Names from Row 1
        col_lookup = {}
        for cell in ws[1]:
            if cell.value:
                col_lookup[str(cell.value).strip().upper()] = cell.column

        transforms = config.get('transforms', {})

        # Start data entry at row 4
        for i, row in config['df'].iterrows():
            target_row = 4 + i

            # 1. Write Mapped Data
            for sdt_col, src_col in config['map'].items():
                sdt_key = sdt_col.upper()
                if sdt_key in BLANK_OUTPUT_FIELDS:
                    continue
                if src_col in config['df'].columns and sdt_key in col_lookup:
                    val = row[src_col]
                    transform = transforms.get(src_col)
                    if transform:
                        val = transform(val, row)
                    write_text_cell(ws, target_row, col_lookup[sdt_key], val)

            # 2. Write Static Data
            if 'statics' in config:
                for sdt_col, stat_val in config['statics'].items():
                    sdt_key = sdt_col.upper()
                    if sdt_key in BLANK_OUTPUT_FIELDS:
                        continue
                    if sdt_key in col_lookup:
                        write_text_cell(ws, target_row, col_lookup[sdt_key], stat_val)

            for sdt_key in BLANK_OUTPUT_FIELDS:
                if sdt_key in col_lookup:
                    write_text_cell(ws, target_row, col_lookup[sdt_key], "")

        print(f"Successfully populated {config['name']} ({len(config['df'])} rows)")

    # Final Save with Revision Versioning
    base_output = OUTPUT_DIR / "OIS100A_Populated.xlsx"
    final_path = get_unique_filename(base_output)

    wb.save(final_path)
    print(f"Processing Complete! File Created: {final_path}")
    return Path(final_path)


def newest_output_workbook():
    candidates = [
        path for path in OUTPUT_DIR.glob("*.xlsx")
        if path.is_file() and path.name.upper().startswith("OIS100")
    ]
    if not candidates:
        raise FileNotFoundError("No OIS100 workbook found in output. Run option 1 first.")
    return max(candidates, key=lambda path: (path.stat().st_mtime_ns, path.name))


def field_column(ws, field, rightmost=False):
    columns = [cell.column for cell in ws[1]
               if str(cell.value or "").strip().upper() == field]
    if not columns:
        raise ValueError(f"{ws.title} is missing field {field} in row 1.")
    if len(columns) > 1 and not rightmost:
        raise ValueError(f"{ws.title} has multiple {field} columns; cannot choose safely.")
    return columns[-1] if rightmost else columns[0]


def order_number(cell):
    if cell.data_type in {"f", "e"}:
        raise ValueError(f"{cell.parent.title}!{cell.coordinate} contains a formula or Excel error. "
                         "Replace it with the actual order number and retry.")
    return excel_cell_text(cell).strip()


def save_workbook_safely(wb, path):
    """Keep a backup and replace the workbook only after a complete save."""
    backup_dir = path.parent / "backups"
    backup_dir.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup = backup_dir / f"{path.stem}_{stamp}{path.suffix}"
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".ois100_", suffix=".xlsx",
                                     delete=False) as handle:
        temporary = Path(handle.name)
    try:
        wb.save(temporary)
        shutil.copy2(path, backup)
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)
    return backup


def copy_temp_order_numbers():
    path = SELECTED_WORKBOOK if SELECTED_WORKBOOK is not None else newest_output_workbook()
    print(f"Using workbook: {path}")
    # Require write access: a fallback copy must never hide a locked destination.
    wb = openpyxl.load_workbook(path)
    try:
        header_name = "API_OIS100MI_AddBatchHead"
        if header_name not in wb.sheetnames:
            raise ValueError(f"Missing sheet {header_name}.")
        head = wb[header_name]
        original_column = field_column(head, "OFNO")
        returned_column = field_column(head, "ORNO", rightmost=True)
        replacements = {}
        for row in range(4, head.max_row + 1):
            returned = order_number(head.cell(row, returned_column))
            if not returned:
                continue
            original = order_number(head.cell(row, original_column))
            if not original:
                raise ValueError(f"Header row {row} has a temporary ORNO but no original OFNO.")
            if original in replacements and replacements[original] != returned:
                raise ValueError(f"Original order {original} has conflicting temporary order numbers.")
            replacements[original] = returned
        if not replacements:
            print("No returned ORNO values in AddBatchHead yet. Run the header API, save "
                  "the workbook, then choose option 2 again.")
            return None
        if len(set(replacements.values())) != len(replacements):
            raise ValueError("Different original orders share a temporary ORNO. Check the header results.")
        for original, returned in replacements.items():
            if returned in replacements and returned != original:
                raise ValueError("Temporary order numbers overlap original order numbers. "
                                 "Cannot safely distinguish orders on a repeat run.")

        targets = ["API_OIS100MI_AddBatchHeadChg", "API_OIS100MI_AddBatchLine","API_OIS100MI_AddBatchText", "API_OIS100MI_Confirm","API_OIS100MI_DelBatchHead"]
        # Validate the full layout before making changes.
        columns = {}
        for name in targets:
            if name not in wb.sheetnames:
                raise ValueError(f"Missing sheet {name}. No changes saved.")
            columns[name] = field_column(wb[name], "ORNO")

        total = 0
        returned_numbers = set(replacements.values())
        for name in targets:
            ws = wb[name]
            column = columns[name]
            changed = 0
            unmatched = 0
            existing = set()
            for row in range(4, ws.max_row + 1):
                cell = ws.cell(row, column)
                current = order_number(cell)
                if not current:
                    continue
                if current in replacements:
                    needs_update = (cell.value != replacements[current]
                                    or cell.data_type != "s" or cell.number_format != "@")
                    write_text_cell(ws, row, column, replacements[current])
                    changed += needs_update
                    existing.add(replacements[current])
                elif current in returned_numbers:
                    needs_update = (cell.value != current or cell.data_type != "s"
                                    or cell.number_format != "@")
                    write_text_cell(ws, row, column, current)
                    changed += needs_update
                    existing.add(current)
                else:
                    unmatched += 1
            if name == "API_OIS100MI_Confirm":
                # Confirm starts empty in the template. Add one row per returned order.
                for returned in replacements.values():
                    if returned not in existing:
                        row = max(4, ws.max_row + 1)
                        if ws.max_row == 4 and all(c.value is None for c in ws[4]):
                            row = 4
                        for col in range(1, ws.max_column + 1):
                            write_text_cell(ws, row, col, "")
                        write_text_cell(ws, row, column, returned)
                        existing.add(returned)
                        changed += 1
            print(f"{name}: {changed} rows updated; {unmatched} unmatched rows left unchanged.")
            total += changed
        if not total:
            print("Order numbers are already up to date. No file changes needed.")
            return path
        backup = save_workbook_safely(wb, path)
        print(f"Copied temporary numbers for {len(replacements)} orders. Saved: {path}")
        print(f"Backup: {backup}")
        return path
    finally:
        wb.close()


def select_workbook_dialog():
    """Choose the workbook and use its folder for processing and new output."""
    global SELECTED_WORKBOOK, OUTPUT_DIR
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    try:
        filename = filedialog.askopenfilename(
            parent=root,
            title="Select the OIS100 workbook to process",
            initialdir=str(OUTPUT_DIR if OUTPUT_DIR.is_dir() else BASE_DIR),
            filetypes=[("Excel workbook", "*.xlsx")],
        )
    finally:
        root.destroy()
    if not filename:
        print("No workbook selected. Goodbye.")
        return False
    path = Path(filename).resolve()
    if not path.is_file() or path.suffix.lower() != ".xlsx":
        raise ValueError("Select an existing .xlsx workbook.")
    if path.name.startswith("~$"):
        raise ValueError("Select the workbook itself, rather than Excel's temporary lock file.")
    SELECTED_WORKBOOK = path
    OUTPUT_DIR = path.parent
    print(f"Working directory: {OUTPUT_DIR}")
    print(f"Selected workbook: {SELECTED_WORKBOOK.name}")
    return True


def main():
    global SELECTED_WORKBOOK
    try:
        if not select_workbook_dialog():
            return
    except (Exception, KeyboardInterrupt) as exc:
        print(f"Could not select a workbook: {exc}")
        return
    while True:
        print("\nOIS100 order loader")
        print(f"Workbook: {SELECTED_WORKBOOK}")
        print("1. Create output files")
        print("2. Copy temp order numbers")
        print("3. Quit")
        try:
            choice = input("Choose 1, 2 or 3: ").strip()
            if choice == "3":
                print("Goodbye.")
                return
            if choice == "1":
                created = populate_all_sheets()
                if created is not None:
                    SELECTED_WORKBOOK = created
            elif choice == "2":
                copy_temp_order_numbers()
            else:
                print("Please enter 1, 2 or 3.")
        except EOFError:
            print("\nInput closed. Goodbye.")
            return
        except KeyboardInterrupt:
            print("\nCancelled. Returning to the menu; choose 3 to quit.")
        except PermissionError as exc:
            print(f"Cannot access the workbook. Close it in Excel, check folder permissions, "
                  f"and retry. Details: {exc}")
        except Exception as exc:
            print(f"Operation could not complete: {exc}")
            print("Correct the file or input issue and try again from the menu.")

if __name__ == "__main__":
    main()

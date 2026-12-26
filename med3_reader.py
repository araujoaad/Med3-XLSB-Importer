from pathlib import Path
from collections import OrderedDict
import json

SECTION_TITLES = [
    "Espacos e pe-direito",
    "Paredes exteriores (clockwise a partir do topo do desenho)",
    "Envidracados exteriores",
    "Portas exteriores",
    "Coberturas e pavimentos exteriores",
    "Paredes para ENU",
    "Portas para ENU",
    "Pavimentos para ENU",
    "Coberturas para ENU",
    "Envidracados para ENU",
    "Terreno",
    "PTL's",
]

def _clean(value):
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        return value if value else None
    return value

def read_med3(path):
    """Lê o livro de origem e devolve secções com cabeçalhos e registos."""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(path)

    rows = []
    suffix = path.suffix.lower()

    if suffix == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise RuntimeError("Para ler .xls instale xlrd: pip install xlrd") from exc
        book = xlrd.open_workbook(str(path), formatting_info=False)
        if "Medicoes" not in book.sheet_names():
            raise ValueError("Não foi encontrada a folha 'Medicoes'.")
        sheet = book.sheet_by_name("Medicoes")
        for r in range(sheet.nrows):
            rows.append([_clean(sheet.cell_value(r, c)) for c in range(sheet.ncols)])
    elif suffix in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        book = load_workbook(path, data_only=True, read_only=True)
        if "Medicoes" not in book.sheetnames:
            raise ValueError("Não foi encontrada a folha 'Medicoes'.")
        sheet = book["Medicoes"]
        for row in sheet.iter_rows(values_only=True):
            rows.append([_clean(v) for v in row])
    else:
        raise ValueError("Formato não suportado. Escolha .xls ou .xlsx.")

    sections = OrderedDict()
    current = None
    for row_number, row in enumerate(rows, start=1):
        first = row[0] if row else None
        if isinstance(first, str):
            title = first.strip()
            if title in SECTION_TITLES:
                current = title
                sections[current] = {
                    "source_start_row": row_number,
                    "headers": None,
                    "records": []
                }
                continue
        if current is None:
            continue
        values = [v for v in row if v is not None]
        if not values:
            continue
        section = sections[current]
        if section["headers"] is None:
            section["headers"] = row
            continue
        # Ignore repeated blank lines; retain each data row with original Excel row.
        if any(v is not None for v in row):
            section["records"].append({
                "source_row": row_number,
                "values": row
            })

    # Remove sections that only contain their title/header or are genuinely empty.
    result = OrderedDict()
    for name, section in sections.items():
        result[name] = section
    return result

def export_json(sections, destination):
    payload = {"source": "Med3", "sections": sections}
    Path(destination).write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8"
    )

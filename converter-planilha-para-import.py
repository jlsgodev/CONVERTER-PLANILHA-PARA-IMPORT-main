#!/usr/bin/env python3
"""
Converte packing lists de fornecedores chineses para o formato de importação do sistema.
Formatos suportados:
  A — Colunas padrão (JE-2, JE-7, JE-8): cabeçalhos na linha 2, dados da linha 3
  B — Label:valor (XE-11): células com "车架号：YW..." (dois-pontos fullwidth)
"""
import argparse
import re
import sys
from pathlib import Path

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side
except ImportError:
    sys.exit("Erro: instale as dependências com: pip install openpyxl xlrd")

COLOR_MAP = {
    "红色": "Red",   "红": "Red",
    "绿色": "Green", "绿": "Green",
    "白色": "White", "白": "White",
    "黑色": "Black", "黑": "Black",
    "蓝色": "Blue",  "蓝": "Blue",
    "酒红色": "Wine Red", "酒红": "Wine Red",
    "银灰色": "Silver Gray", "银灰": "Silver Gray",
    "金属灰色": "Metallic Gray", "金属灰": "Metallic Gray",
    "橙色": "Orange", "橙": "Orange",
    "咖啡色": "Coffee", "咖啡": "Coffee", "咖": "Coffee",
    "黄色": "Yellow", "黄": "Yellow",
    "碳纤黑": "Black carbon fiber", "黑碳纤": "Black carbon fiber",
    "英国旗": "UK Flag", "UKFLAG": "UK Flag",
}

ENGLISH_COLORS = {
    "Red", "Green", "White", "Black", "Blue", "Wine Red",
    "Silver Gray", "Metallic Gray", "Orange", "Coffee",
    "Yellow", "Black carbon fiber", "UK Flag", "ORANGE",
    "Metallic Gray", "WINE RED", "SILVER GRAY",
}

# Cores em inglês de planilhas já traduzidas (Formato C) → forma canônica.
# Chaves em minúsculas para correspondência case-insensitive.
COLOR_EN_ALIASES = {
    "metallic gray":      "Metallic",
    "metallic grey":      "Metallic",
    "silver gray":        "Silver",
    "silver grey":        "Silver",
    "wine red":           "Red",
    "black carbon fiber": "Carbon",
    "blackish green":     "Green",
    # Cores já canônicas — apenas normaliza a capitalização (ex.: "ORANGE" → "Orange")
    "red": "Red", "green": "Green", "white": "White", "black": "Black",
    "blue": "Blue", "silver": "Silver", "metallic": "Metallic",
    "orange": "Orange", "coffee": "Coffee", "yellow": "Yellow",
    "carbon": "Carbon", "uk flag": "UK Flag",
}

# Cabeçalho do Formato C (planilha já no layout de saída) → campo interno
PREFORMATTED_HEADERS = {
    "型号": "model", "箱号": "box", "车架号": "vin",
    "电机号": "motor", "颜色": "color",
}

# Palavras que indicam linha de acessório/configuração, não veículo
SKIP_KEYWORDS = {"battery", "bateria", "电池", "配件", "accessories", "parts"}

# Palavras no título da aba que indicam ser uma aba de acessórios
ACCESSORY_SHEET_KEYWORDS = {"配件", "accessories", "parts", "配件清单"}

# Regex para extrair modelo do prefixo do chassi (ex: JE-2EV26... → JE-2)
MODEL_FROM_VIN_RE = re.compile(r'^([A-Z]+-\d+)(?=[A-Z])', re.IGNORECASE)
# Regex para extrair modelo do título (ex: "XE-11 第5批" → "XE-11")
MODEL_FROM_TITLE_RE = re.compile(r'\b([A-Z]+-\d+)\b')


def translate_color(value: str | None) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    upper = text.upper()
    for eng in ENGLISH_COLORS:
        if upper == eng.upper():
            return "UK Flag" if upper == "UKFLAG" else text
    return COLOR_MAP.get(text, text)


def fmt_box(value) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    if s and not s.endswith("#"):
        s += "#"
    return s


def extract_model_from_vin(vin: str) -> str | None:
    m = MODEL_FROM_VIN_RE.match(str(vin).strip())
    return m.group(1).upper() if m else None


def extract_model_from_title(title: str) -> str | None:
    m = MODEL_FROM_TITLE_RE.search(str(title))
    return m.group(1).upper() if m else None


def is_valid_vin(vin) -> bool:
    """Chassi real: pelo menos 8 chars, tem dígito e tem letra ASCII."""
    s = str(vin).strip()
    return (
        len(s) >= 8
        and any(c.isdigit() for c in s)
        and any(c.isascii() and c.isalpha() for c in s)
    )


def is_vehicle_row(values: list) -> bool:
    joined = " ".join(str(v).lower() for v in values if v)
    return not any(kw in joined for kw in SKIP_KEYWORDS)


def is_section_header(row_values: list) -> tuple[bool, str | None]:
    """Retorna (True, novo_modelo) se a linha é um cabeçalho de seção como 'JE-8迪卡'."""
    non_empty = [v for v in row_values if v is not None]
    if len(non_empty) != 1:
        return False, None
    cell = str(non_empty[0]).strip()
    m = MODEL_FROM_TITLE_RE.match(cell)
    if m:
        return True, m.group(1).upper()
    return False, None


# ---------------------------------------------------------------------------
# Detecção e leitura por formato
# ---------------------------------------------------------------------------

def is_vehicle_sheet(ws) -> bool:
    """Retorna False se a aba é de acessórios. Presença de '车架号' nas primeiras linhas confirma veículo."""
    for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
        for cell in row:
            if cell and "车架" in str(cell):
                return True
    return False


def detect_format(ws) -> str:
    """Retorna 'B' se as células de dados têm padrão 'label：valor', senão 'A'."""
    for row in ws.iter_rows(min_row=3, max_row=5, values_only=True):
        for cell in row:
            if cell and "：" in str(cell):
                return "B"
    return "A"


def find_preformatted_header(ws):
    """Formato C: localiza a linha de cabeçalho com 型号 + 车架号 e mapeia campo→coluna."""
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=3, values_only=True), 1):
        colmap = {}
        for col_idx, cell in enumerate(row):
            field = PREFORMATTED_HEADERS.get(str(cell).strip() if cell else "")
            if field:
                colmap[field] = col_idx
        if "model" in colmap and "vin" in colmap:
            return row_idx, colmap
    return None


def read_format_c(ws, header_row: int, colmap: dict, default_model: str | None) -> list[dict]:
    """Formato C: planilha já no layout de saída; colunas localizadas pelo nome do cabeçalho."""
    rows_out = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        values = list(row)

        def cell(field):
            i = colmap.get(field, -1)
            return values[i] if 0 <= i < len(values) else None

        vin = cell("vin")
        if not vin or not is_valid_vin(vin):
            continue

        color = translate_color(cell("color"))
        color = COLOR_EN_ALIASES.get(color.lower(), color)

        model = cell("model")
        rows_out.append({
            "model": str(model).strip() if model else (extract_model_from_vin(str(vin)) or default_model or ""),
            "box":   fmt_box(cell("box")),
            "vin":   str(vin).strip(),
            "motor": str(cell("motor")).strip() if cell("motor") else "",
            "color": color,
        })
    return rows_out


def parse_label_value(cell_text: str) -> str:
    """Extrai valor de 'label：valor' ou retorna o texto inteiro."""
    if "：" in str(cell_text):
        return str(cell_text).split("：", 1)[1].strip()
    return str(cell_text).strip()


def read_format_a(ws, default_model: str | None) -> list[dict]:
    """
    Formato A: linha 1 = título, linha 2 = cabeçalhos, dados da linha 3.
    Cabeçalhos: 车架号(0), 电机号(1), 电池号(2), 生产日期(3), 颜色(4), 箱号(5), 备注(6)
    """
    title = ""
    rows_out = []
    current_model = default_model

    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i == 1:
            title = str(row[0]) if row[0] else ""
            if not current_model:
                current_model = extract_model_from_title(title)
            continue
        if i == 2:
            continue  # cabeçalhos

        values = list(row)
        if not any(v is not None for v in values):
            continue

        # Detecta troca de modelo (linha com só uma célula contendo modelo)
        is_header, new_model = is_section_header(values)
        if is_header:
            current_model = new_model
            continue

        vin    = values[0]
        motor  = values[1]
        color  = values[4]
        box    = values[5]

        if not vin or not is_valid_vin(vin):
            continue
        if not is_vehicle_row(values):
            continue

        model = extract_model_from_vin(str(vin)) or current_model or ""

        rows_out.append({
            "model": model,
            "box":   fmt_box(box),
            "vin":   str(vin).strip(),
            "motor": str(motor).strip() if motor else "",
            "color": translate_color(color),
        })

    return rows_out


def read_format_b(ws, default_model: str | None) -> list[dict]:
    """
    Formato B (label：valor): linha 1 = título, linha 2 = cabeçalhos ignorados,
    dados da linha 3 com células 'label：valor'.
    """
    title = ""
    rows_out = []
    current_model = default_model

    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i == 1:
            title = str(row[0]) if row[0] else ""
            if not current_model:
                current_model = extract_model_from_title(title)
            continue
        if i == 2:
            continue  # cabeçalhos

        values = list(row)
        if not any(v is not None for v in values):
            continue

        # Monta dicionário de label→valor para cada célula
        kv = {}
        for cell in values:
            if cell is None:
                continue
            text = str(cell).strip()
            if "：" in text:
                key, val = text.split("：", 1)
                kv[key.strip()] = val.strip()

        vin   = kv.get("车架号", "")
        motor = kv.get("电机号", "")
        color = kv.get("颜色", "")
        box   = kv.get("箱号", "")

        if not vin:
            continue

        rows_out.append({
            "model": current_model or "",
            "box":   fmt_box(box),
            "vin":   vin,
            "motor": motor,
            "color": translate_color(color),
        })

    return rows_out


# ---------------------------------------------------------------------------
# Escrita da planilha de saída
# ---------------------------------------------------------------------------

THIN = Side(style="thin", color="000000")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

COL_WIDTHS = {"A": 14, "B": 16, "C": 28, "D": 28, "E": 22}


def write_output(records: list[dict], output_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Import"

    headers = ["型号", "箱号", "车架号", "电机号", "颜色"]
    ws.append(headers)

    for col in range(1, 6):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(name="SimSun", size=24, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    ws.row_dimensions[1].height = 55

    for col_letter, width in COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    for r_idx, rec in enumerate(records, 2):
        ws.cell(r_idx, 1, rec["model"])
        ws.cell(r_idx, 2, rec["box"])
        ws.cell(r_idx, 3, rec["vin"])
        ws.cell(r_idx, 4, rec["motor"])
        ws.cell(r_idx, 5, rec["color"])
        for col in range(1, 6):
            cell = ws.cell(r_idx, col)
            cell.font = Font(name="Arial", size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER

    ws.freeze_panes = "A2"
    wb.save(output_path)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Converte packing list chinês para o formato de importação do sistema."
    )
    parser.add_argument("input", help="Arquivo .xlsx de entrada")
    parser.add_argument("--model", default=None, help="Modelo forçado (ex: XE-11) quando não detectável")
    parser.add_argument("--output", default=None, help="Arquivo .xlsx de saída (padrão: <entrada>_import.xlsx)")
    args = parser.parse_args()

    input_path = Path(args.input)
    if not input_path.exists():
        sys.exit(f"Erro: arquivo não encontrado: {input_path}")

    output_path = Path(args.output) if args.output else input_path.with_name(input_path.stem + "_import.xlsx")

    wb = openpyxl.load_workbook(input_path, data_only=True)

    all_records = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        non_empty = sum(1 for row in ws.iter_rows(values_only=True) if any(v is not None for v in row))
        if non_empty < 3:
            continue

        if not is_vehicle_sheet(ws):
            print(f"  Aba '{sheet_name}': ignorada (acessórios)")
            continue

        pre = find_preformatted_header(ws)
        if pre:
            fmt = "C"
            records = read_format_c(ws, pre[0], pre[1], args.model)
        else:
            fmt = detect_format(ws)
            if fmt == "B":
                records = read_format_b(ws, args.model)
            else:
                records = read_format_a(ws, args.model)

        if records:
            print(f"  Aba '{sheet_name}' [{fmt}]: {len(records)} veículos")
            all_records.extend(records)

    if not all_records:
        sys.exit("Nenhum veículo encontrado. Verifique o arquivo de entrada.")

    write_output(all_records, output_path)
    print(f"\nGerado: {output_path} ({len(all_records)} registros)")


if __name__ == "__main__":
    main()

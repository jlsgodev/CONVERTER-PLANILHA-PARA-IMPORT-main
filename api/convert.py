"""
Vercel Python serverless function — POST /api/convert
Receives: JSON { file: "<base64 xlsx>", model: "<optional override>" }
Returns:  JSON { filename, file_b64, stats: { total, models, accessories } }
"""
from __future__ import annotations

import base64
import datetime
import io
import json
import re
from collections import defaultdict
from http.server import BaseHTTPRequestHandler

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side

# ============================================================
# Constants
# ============================================================

COLOR_MAP: dict[str, str] = {
    "红色": "Red",        "红": "Red",
    "绿色": "Green",      "绿": "Green",
    "白色": "White",      "白": "White",
    "黑色": "Black",      "黑": "Black",
    "蓝色": "Blue",       "蓝": "Blue",
    "酒红色": "Red",      "酒红": "Red",
    "银灰色": "Silver",         "银灰": "Silver",
    "金属灰色": "Metallic",     "金属灰": "Metallic",
    "军绿色": "Green",    "军绿": "Green",
    "橙色": "Orange",     "橙": "Orange",  "ORANGE": "Orange",
    "咖啡色": "Coffee",   "咖啡": "Coffee", "咖": "Coffee",
    "黄色": "Yellow",     "黄": "Yellow",
    "碳纤黑": "Carbon", "黑碳纤": "Carbon",
    "英国旗": "UK Flag",  "UKFLAG": "UK Flag",
}

# Supplier English color variants (already-translated sheets, e.g. HE-15) → canonical.
# Keyed lowercase for case-insensitive matching ("SILVER GRAY", "Silver Gray", …).
COLOR_EN_ALIASES: dict[str, str] = {
    "metallic gray":      "Metallic",
    "metallic grey":      "Metallic",
    "silver gray":        "Silver",
    "silver grey":        "Silver",
    "wine red":           "Red",
    "black carbon fiber": "Carbon",
    "blackish green":     "Green",
}

# Maps lowercase English color names → canonical form (handles already-English inputs)
_EN_NORMALIZE: dict[str, str] = {v.lower(): v for v in COLOR_MAP.values()}
_EN_NORMALIZE.update(COLOR_EN_ALIASES)

# Known translated color values — used to detect untranslated colors in warnings
_KNOWN_EN_COLORS: frozenset[str] = frozenset(COLOR_MAP.values())

MODEL_FROM_VIN_RE  = re.compile(r"^([A-Z]+-\d+)(?=[A-Z\d])", re.IGNORECASE)
MODEL_FROM_TEXT_RE = re.compile(r"([A-Z]+-\d+)",              re.IGNORECASE)

_THIN   = Side(style="thin", color="000000")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_COL_WIDTHS = {"A": 14, "B": 16, "C": 28, "D": 28, "E": 22}

ACCESSORY_HEADER_NAME  = {"配件名称", "规格名称", "品名"}
ACCESSORY_HEADER_UNIT  = {"单位"}
ACCESSORY_HEADER_QTY   = {"数量"}

# ── Format C — pre-formatted sheets (already in output layout, e.g. HE-15) ──
# Header text → internal field. Columns located by name, not position, so the
# parser tolerates reordering and extra columns (净重/毛重/尺寸 are ignored).
PREFORMATTED_HEADERS: dict[str, str] = {
    "型号": "model",
    "箱号": "box",
    "车架号": "vin",
    "电机号": "motor",
    "颜色": "color",
}

# ── Parts translation ────────────────────────────────────────
PARTS_MAP: dict[str, dict[str, str]] = {
    # Controls & Steering
    "转把":         {"en": "Throttle grip",            "pt": "Punho do acelerador"},
    "油门":         {"en": "Throttle",                 "pt": "Acelerador"},
    "刹把":         {"en": "Brake lever",              "pt": "Manete de freio"},
    "刹把（左）":   {"en": "Brake lever (left)",       "pt": "Manete de freio (esquerdo)"},
    "左刹把":       {"en": "Left brake lever",         "pt": "Manete de freio esquerdo"},
    "右刹把":       {"en": "Right brake lever",        "pt": "Manete de freio direito"},
    "开关":         {"en": "Switch",                   "pt": "Interruptor"},
    "三合一开关":   {"en": "3-in-1 switch",            "pt": "Interruptor três em um"},
    "把手":         {"en": "Handle grip",              "pt": "Punho"},
    "车把":         {"en": "Handlebar",                "pt": "Guidão"},
    # Body panels
    "前泥板":       {"en": "Front fender",             "pt": "Paralama dianteiro"},
    "前泥板（黑）": {"en": "Front fender (black)",     "pt": "Paralama dianteiro (preto)"},
    "后挡泥板":     {"en": "Rear fender",              "pt": "Paralama traseiro"},
    "挡泥板":       {"en": "Fender",                   "pt": "Paralama"},
    "前头罩":       {"en": "Front fairing",            "pt": "Carenagem frontal"},
    "前头罩（黑）": {"en": "Front fairing (black)",    "pt": "Carenagem frontal (preta)"},
    "车壳":         {"en": "Body shell",               "pt": "Carenagem"},
    "外壳":         {"en": "Cover panel",              "pt": "Tampa"},
    "侧盖":         {"en": "Side cover",               "pt": "Tampa lateral"},
    "后盖":         {"en": "Rear cover",               "pt": "Tampa traseira"},
    # Suspension & Frame
    "前叉":         {"en": "Front fork",               "pt": "Garfo dianteiro"},
    "前减震":       {"en": "Front shock absorber",     "pt": "Amortecedor dianteiro"},
    "后减震":       {"en": "Rear shock absorber",      "pt": "Amortecedor traseiro"},
    "减震器":       {"en": "Shock absorber",           "pt": "Amortecedor"},
    "车架":         {"en": "Frame",                    "pt": "Quadro"},
    # Seating
    "鞍座":         {"en": "Saddle",                   "pt": "Selim"},
    "坐垫":         {"en": "Seat",                     "pt": "Banco"},
    "座垫":         {"en": "Seat cushion",             "pt": "Almofada do banco"},
    # Hardware & Fasteners
    "合页":         {"en": "Hinge",                    "pt": "Dobradiça"},
    "螺丝":         {"en": "Screw",                    "pt": "Parafuso"},
    "螺母":         {"en": "Nut",                      "pt": "Porca"},
    "垫圈":         {"en": "Washer",                   "pt": "Arruela"},
    "螺栓":         {"en": "Bolt",                     "pt": "Parafuso sextavado"},
    # Lights
    "尾灯":         {"en": "Tail light",               "pt": "Lanterna traseira"},
    "后尾灯":       {"en": "Rear tail light",          "pt": "Lanterna traseira"},
    "前灯":         {"en": "Headlight",                "pt": "Farol dianteiro"},
    "大灯":         {"en": "Main headlight",           "pt": "Farol principal"},
    "车灯":         {"en": "Vehicle light",            "pt": "Farol"},
    "转向灯":       {"en": "Turn signal",              "pt": "Seta"},
    "方向灯":       {"en": "Turn signal",              "pt": "Indicador de direção"},
    "制动灯":       {"en": "Brake light",              "pt": "Luz de freio"},
    "牌照灯":       {"en": "License plate light",      "pt": "Luz da placa"},
    "灯泡":         {"en": "Light bulb",               "pt": "Lâmpada"},
    # Electrical
    "电机":         {"en": "Motor",                    "pt": "Motor"},
    "电池":         {"en": "Battery",                  "pt": "Bateria"},
    "控制器":       {"en": "Controller",               "pt": "Controlador"},
    "仪表":         {"en": "Instrument cluster",       "pt": "Painel de instrumentos"},
    "仪表盘":       {"en": "Dashboard",                "pt": "Painel"},
    "仪表罩":       {"en": "Instrument cover",         "pt": "Tampa do painel"},
    "显示屏":       {"en": "Display",                  "pt": "Display"},
    "充电器":       {"en": "Charger",                  "pt": "Carregador"},
    "线束":         {"en": "Wiring harness",           "pt": "Chicote elétrico"},
    "保险丝":       {"en": "Fuse",                     "pt": "Fusível"},
    "熔断丝":       {"en": "Fuse",                     "pt": "Fusível"},
    "喇叭":         {"en": "Horn",                     "pt": "Buzina"},
    "钥匙":         {"en": "Key",                      "pt": "Chave"},
    "接线盒":       {"en": "Junction box",             "pt": "Caixa de conexão"},
    "继电器":       {"en": "Relay",                    "pt": "Relé"},
    # Wheels, Brakes & Drive
    "轮胎":         {"en": "Tire",                     "pt": "Pneu"},
    "内胎":         {"en": "Inner tube",               "pt": "Câmara de ar"},
    "车轮":         {"en": "Wheel",                    "pt": "Roda"},
    "轮毂":         {"en": "Hub",                      "pt": "Cubo de roda"},
    "轮辋":         {"en": "Rim",                      "pt": "Aro"},
    "辐条":         {"en": "Spoke",                    "pt": "Raio"},
    "刹车片":       {"en": "Brake pad",                "pt": "Pastilha de freio"},
    "制动片":       {"en": "Brake pad",                "pt": "Pastilha de freio"},
    "碟刹":         {"en": "Disc brake",               "pt": "Freio a disco"},
    "鼓刹":         {"en": "Drum brake",               "pt": "Freio a tambor"},
    "刹车盘":       {"en": "Brake disc",               "pt": "Disco de freio"},
    "链条":         {"en": "Chain",                    "pt": "Corrente"},
    "链盒":         {"en": "Chain guard",              "pt": "Protetor de corrente"},
    # Stands & Accessories
    "脚架":         {"en": "Stand",                    "pt": "Descanso"},
    "中支架":       {"en": "Center stand",             "pt": "Descanso central"},
    "边支架":       {"en": "Side stand",               "pt": "Descanso lateral"},
    "侧撑":         {"en": "Side stand",               "pt": "Descanso lateral"},
    "脚踏":         {"en": "Footrest",                 "pt": "Descanso de pé"},
    "踏板":         {"en": "Footboard",                "pt": "Estribo"},
    "后架":         {"en": "Rear rack",                "pt": "Bagageiro"},
    "货架":         {"en": "Rack",                     "pt": "Rack"},
    "后视镜":       {"en": "Rear view mirror",         "pt": "Espelho retrovisor"},
    "反光镜":       {"en": "Rear view mirror",         "pt": "Espelho retrovisor"},
    "车锁":         {"en": "Lock",                     "pt": "Trava"},
    "头锁":         {"en": "Head lock",                "pt": "Trava de direção"},
    "反射器":       {"en": "Reflector",                "pt": "Refletor"},
    "挡风板":           {"en": "Windshield",                    "pt": "Para-brisa"},
    "电门锁":           {"en": "Ignition lock",                 "pt": "Chave de ignição"},
    # Brakes & cables
    "套锁":             {"en": "Key & lock set",                "pt": "Jogo de fechadura"},
    "刹车灯":           {"en": "Brake light",                   "pt": "Luz de freio"},
    "刹车感应线":       {"en": "Brake sensor cable",            "pt": "Cabo sensor de freio"},
    "前后刹整套":       {"en": "Front & rear brake set",        "pt": "Kit de freios diant. e tras."},
    "前后刹车线":       {"en": "Front & rear brake cables",     "pt": "Cabos de freio diant. e tras."},
    "后刹车线":         {"en": "Rear brake cable",              "pt": "Cabo de freio traseiro"},
    "后刹车灯":         {"en": "Rear brake light",              "pt": "Luz de freio traseira"},
    # Panels & fenders
    "前面板":           {"en": "Front panel",                   "pt": "Painel frontal"},
    "前面板黑":         {"en": "Front panel (black)",           "pt": "Painel frontal (preto)"},
    "后面板":           {"en": "Rear panel",                    "pt": "Painel traseiro"},
    "前围泥板":         {"en": "Front surround fender",         "pt": "Paralama frontal envolvente"},
    "后内泥板":         {"en": "Inner rear fender",             "pt": "Paralama traseiro interno"},
    "后泥板":           {"en": "Rear fender",                   "pt": "Paralama traseiro"},
    "车体泥板":         {"en": "Body fender",                   "pt": "Paralama da carroceria"},
    "后装饰板":         {"en": "Rear decorative panel",         "pt": "Painel decorativo traseiro"},
    "后连接":           {"en": "Rear connector panel",          "pt": "Painel conector traseiro"},
    "护板前段":         {"en": "Front body panel section",      "pt": "Seção frontal do painel"},
    "护板后段":         {"en": "Rear body panel section",       "pt": "Seção traseira do painel"},
    "护板":             {"en": "Side panel",                    "pt": "Protetor lateral"},
    "左右护板":         {"en": "Left & right side panels",      "pt": "Painéis laterais E/D"},
    "左右边条":         {"en": "Left & right side strips",      "pt": "Tiras laterais E/D"},
    "右边条":           {"en": "Right side strip",              "pt": "Tira lateral direita"},
    "左边条":           {"en": "Left side strip",               "pt": "Tira lateral esquerda"},
    "边条":             {"en": "Side strip",                    "pt": "Tira lateral"},
    "座下护板":         {"en": "Under-seat panel",              "pt": "Painel sob o banco"},
    "座桶前围":         {"en": "Front seat bucket panel",       "pt": "Painel frontal da caçamba"},
    # Windshield
    "挡风罩":           {"en": "Windshield cover",              "pt": "Para-brisa"},
    "前挡风面板":       {"en": "Front windshield panel",        "pt": "Painel para-brisa dianteiro"},
    "前挡风":           {"en": "Front windshield",              "pt": "Para-brisa dianteiro"},
    "挡风饰件":         {"en": "Windshield trim",               "pt": "Acabamento do para-brisa"},
    # Footrests & stands
    "搁脚":             {"en": "Footrest",                      "pt": "Apoio de pé"},
    "前硌脚":           {"en": "Front footpeg",                 "pt": "Descanso de pé dianteiro"},
    "硌脚":             {"en": "Footpeg",                       "pt": "Descanso de pé"},
    "后脚踏板":         {"en": "Rear footboard",                "pt": "Estribo traseiro"},
    "后搁脚":           {"en": "Rear footrest",                 "pt": "Apoio de pé traseiro"},
    "侧踢弹簧+螺丝":   {"en": "Kickstand spring + screw",      "pt": "Mola suporte lateral + parafuso"},
    "侧踢":             {"en": "Kickstand",                     "pt": "Suporte lateral"},
    # Bearings & mechanical
    "八件碗":           {"en": "8-piece bearing set",           "pt": "Conjunto de 8 rolamentos"},
    "平叉护板":         {"en": "Swingarm guard",                "pt": "Protetor do braço oscilante"},
    # Backrest
    "靠背支架":         {"en": "Backrest bracket",              "pt": "Suporte do encosto"},
    "靠背壳":           {"en": "Backrest shell",                "pt": "Carcaça do encosto"},
    "后靠背":           {"en": "Rear backrest",                 "pt": "Encosto traseiro"},
    # Wheels
    "前轮":             {"en": "Front wheel",                   "pt": "Roda dianteira"},
    "后轮":             {"en": "Rear wheel",                    "pt": "Roda traseira"},
    # Tools & accessories
    "工具兜":           {"en": "Tool bag",                      "pt": "Bolsa de ferramentas"},
    "工具箱小件":       {"en": "Toolbox small parts",           "pt": "Peças pequenas caixa ferramentas"},
    "工具箱":           {"en": "Toolbox",                       "pt": "Caixa de ferramentas"},
    "车筐":             {"en": "Basket",                        "pt": "Cesto"},
    "筐支架":           {"en": "Basket bracket",                "pt": "Suporte do cesto"},
    "挂钩":             {"en": "Hook",                          "pt": "Gancho"},
    "衣架盖板":         {"en": "Coat hook cover",               "pt": "Tampa do gancho de roupa"},
    "号码盖":           {"en": "VIN cover",                     "pt": "Tampa do número"},
    "面板圆灯饰件":     {"en": "Panel round light trim",        "pt": "Acabamento luz redonda do painel"},
    "装饰板链接":       {"en": "Decorative panel connector",    "pt": "Conector do painel decorativo"},
    # Alarms, horns
    "三合一喇叭":       {"en": "3-in-1 horn",                   "pt": "Buzina três em um"},
    "铁喇叭":           {"en": "Metal horn",                    "pt": "Buzina metálica"},
    "报警器":           {"en": "Alarm",                         "pt": "Alarme"},
    "转换器":           {"en": "Converter",                     "pt": "Conversor"},
    # Instrument & electrical covers
    "仪表罩":           {"en": "Instrument cluster cover",       "pt": "Tampa do painel de instrumentos"},
    "电池桶":           {"en": "Battery compartment",            "pt": "Compartimento da bateria"},
    "电池盒":           {"en": "Battery box",                    "pt": "Caixa da bateria"},
    "控制器盒":         {"en": "Controller box",                 "pt": "Caixa do controlador"},
    # Footboards
    "脚踏板":           {"en": "Footboard",                      "pt": "Estribo"},
    # Universal mirror
    "反光镜通用JE-2-7-8": {"en": "Universal rear view mirror",   "pt": "Espelho retrovisor universal"},
    # Color-prefixed items
    "白色护板":         {"en": "White side panel",              "pt": "Protetor lateral branco"},
    "黑色护板":         {"en": "Black side panel",              "pt": "Protetor lateral preto"},
    "蓝色后连接":       {"en": "Blue rear connector panel",     "pt": "Painel conector traseiro azul"},
    "黑色后连接":       {"en": "Black rear connector panel",    "pt": "Painel conector traseiro preto"},
    "黑色后备箱盖":     {"en": "Black storage box lid",         "pt": "Tampa do compartimento preta"},
    "黑色左边护板":     {"en": "Black left side panel",         "pt": "Painel lateral esquerdo preto"},
    "后备箱盖":         {"en": "Storage box lid",               "pt": "Tampa do compartimento"},
    "左边护板":         {"en": "Left side panel",               "pt": "Painel lateral esquerdo"},
    "方鹰蓝护板":       {"en": "Eagle-style blue panel",        "pt": "Painel azul modelo Águia"},
}

PARTS_QUALIFIERS: dict[str, dict[str, str]] = {
    # Parenthetical qualifiers
    "（左）": {"en": " (left)",    "pt": " (esquerdo)"},
    "（右）": {"en": " (right)",   "pt": " (direito)"},
    "（黑）": {"en": " (black)",   "pt": " (preto)"},
    "（白）": {"en": " (white)",   "pt": " (branco)"},
    "（红）": {"en": " (red)",     "pt": " (vermelho)"},
    "（蓝）": {"en": " (blue)",    "pt": " (azul)"},
    "（绿）": {"en": " (green)",   "pt": " (verde)"},
    "（灰）": {"en": " (gray)",    "pt": " (cinza)"},
    "（前）": {"en": " (front)",   "pt": " (dianteiro)"},
    "（后）": {"en": " (rear)",    "pt": " (traseiro)"},
    "总成":   {"en": " assembly",  "pt": " conjunto"},
    # Bare direction suffixes (no parentheses)
    "左":     {"en": " left",      "pt": " esquerdo"},
    "右":     {"en": " right",     "pt": " direito"},
    # Bare color suffixes (no parentheses)
    "白色":   {"en": " White",     "pt": " Branco"},
    "黑色":   {"en": " Black",     "pt": " Preto"},
    "红色":   {"en": " Red",       "pt": " Vermelho"},
    "蓝色":   {"en": " Blue",      "pt": " Azul"},
    "绿色":   {"en": " Green",     "pt": " Verde"},
    "灰色":   {"en": " Gray",      "pt": " Cinza"},
    "白":     {"en": " White",     "pt": " Branco"},
    "黑":     {"en": " Black",     "pt": " Preto"},
    "红":     {"en": " Red",       "pt": " Vermelho"},
    "蓝":     {"en": " Blue",      "pt": " Azul"},
    "绿":     {"en": " Green",     "pt": " Verde"},
    "灰":     {"en": " Gray",      "pt": " Cinza"},
    "奶酪白": {"en": " Cream White", "pt": " Branco Creme"},
}

# Suffix-based matching: spec appears BEFORE the part name (e.g. "48V30A充电器")
PARTS_SUFFIX_MAP: dict[str, dict[str, str]] = {
    "充电器": {"en": "Charger",    "pt": "Carregador"},
}

# Chinese unit → Portuguese BR abbreviation
UNITS_MAP: dict[str, str] = {
    "付": "jg",   # jogo (set/pair of matched parts)
    "副": "jg",   # jogo
    "套": "kit",  # kit/conjunto
    "组": "jg",   # conjunto
    "对": "par",  # par
    "只": "pç",   # peça
    "个": "pç",   # peça
    "件": "pç",   # peça
    "支": "pç",   # peça (stick-like)
    "条": "pç",   # peça (strip-like)
    "根": "pç",   # peça (rod-like)
    "块": "pç",   # peça (block-like)
    "片": "pç",   # peça (flat)
    "米": "m",    # metro
    "卷": "rl",   # rolo
    "张": "fl",   # folha
    "包": "pct",  # pacote
    "袋": "saco", # saco
    "箱": "cx",   # caixa
    "盒": "cx",   # caixa
    "瓶": "fr",   # frasco
}

# Strips model prefix(es) like "JE-7", "BE-4", "JE-2.JE-7", "JE-7、JE-2"
_MODEL_PREFIX_RE = re.compile(r'^(?:[A-Z]+-\d+(?:-\d+)?[.,、，]?\s*)+', re.IGNORECASE)

# ============================================================
# Part name translation — CC ≤ 4
# ============================================================

def _translate_with_qualifier(base_key: str, suffix: str) -> dict[str, str]:  # CC: 1
    base = PARTS_MAP[base_key]
    qual = PARTS_QUALIFIERS.get(suffix, {"en": suffix, "pt": suffix})
    return {"en": base["en"] + qual["en"], "pt": base["pt"] + qual["pt"]}


def _translate_by_prefix(name: str) -> "dict[str, str] | None":   # CC: 3
    for key in sorted(PARTS_MAP, key=len, reverse=True):
        if name.startswith(key):
            return _translate_with_qualifier(key, name[len(key):])
    return None


def _translate_by_suffix(name: str) -> "dict[str, str] | None":   # CC: 3
    for key in sorted(PARTS_SUFFIX_MAP, key=len, reverse=True):
        if name.endswith(key):
            spec = name[:-len(key)].strip().rstrip("/").strip()
            base = PARTS_SUFFIX_MAP[key]
            sfx  = f" ({spec})" if spec else ""
            return {"en": base["en"] + sfx, "pt": base["pt"] + sfx}
    return None


def _find_translation(name: str, extra=None) -> "dict[str, str] | None":   # CC: 3
    if extra:
        hit = extra.get(name)
        if hit:
            return hit
    exact = PARTS_MAP.get(name)
    if exact:
        return exact
    by_prefix = _translate_by_prefix(name)
    if by_prefix:
        return by_prefix
    return _translate_by_suffix(name)


def translate_part(name: str, extra=None) -> dict[str, str]:       # CC: 3
    result = _find_translation(name, extra)
    if result:
        return result
    stripped = _MODEL_PREFIX_RE.sub("", name).strip()
    if stripped == name or not stripped:
        return {"en": name, "pt": name}
    return _find_translation(stripped, extra) or {"en": name, "pt": name}


def translate_unit(unit: str) -> str:                              # CC: 3
    if not unit:
        return unit
    exact = UNITS_MAP.get(unit)
    if exact:
        return exact
    for key in sorted(UNITS_MAP, key=len, reverse=True):
        if unit.startswith(key):
            return UNITS_MAP[key]  # drop any trailing qualifier — belongs in part name
    return unit

# ============================================================
# Primitive helpers — CC ≤ 2
# ============================================================

def translate_color(value, extra=None) -> str:              # CC: 2
    if value is None:
        return ""
    text = str(value).strip()
    if extra:
        hit = extra.get(text)
        if hit:
            return hit
    return COLOR_MAP.get(text) or _EN_NORMALIZE.get(text.lower(), text)


def format_box(value) -> str:                               # CC: 3
    if value is None:
        return ""
    s = str(int(value)) if isinstance(value, float) and value.is_integer() else str(value).strip()
    return s if not s or s.endswith("#") else s + "#"


def model_from_vin(vin: str) -> str | None:                 # CC: 1
    m = MODEL_FROM_VIN_RE.match(vin.strip())
    return m.group(1).upper() if m else None


def model_from_text(text: str) -> str | None:               # CC: 1
    m = MODEL_FROM_TEXT_RE.search(text)
    return m.group(1).upper() if m else None


def is_valid_vin(vin) -> bool:                              # CC: 3
    s = str(vin).strip()
    return (
        len(s) >= 8
        and any(c.isdigit() for c in s)
        and any(c.isascii() and c.isalpha() for c in s)
    )

# ============================================================
# Sheet detection — CC ≤ 2
# ============================================================

def is_vehicle_sheet(ws) -> bool:                           # CC: 2
    for row in ws.iter_rows(min_row=1, max_row=3, values_only=True):
        if any(cell and "车架" in str(cell) for cell in row):
            return True
    return False


def detect_format(ws) -> str:                               # CC: 2
    for row in ws.iter_rows(min_row=3, max_row=5, values_only=True):
        if any(cell and "：" in str(cell) for cell in row):
            return "B"
    return "A"


def find_preformatted_header(ws) -> "tuple[int, dict[str, int]] | None":  # CC: 3
    """Format C: locate the header row carrying 型号 + 车架号 and map field→column."""
    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=3, values_only=True), 1):
        colmap: dict[str, int] = {}
        for col_idx, cell in enumerate(row):
            field = PREFORMATTED_HEADERS.get(str(cell).strip() if cell else "")
            if field:
                colmap[field] = col_idx
        if "model" in colmap and "vin" in colmap:
            return row_idx, colmap
    return None

# ============================================================
# Row helpers — CC ≤ 3
# ============================================================

def as_section_header(row_values: list) -> str | None:      # CC: 2
    non_empty = [v for v in row_values if v is not None]
    if len(non_empty) != 1:
        return None
    return model_from_text(str(non_empty[0]))


def parse_row_a(values: list, current_model: str | None, extra_colors=None) -> dict | None:  # CC: 3
    vin   = values[0] if len(values) > 0 else None
    motor = values[1] if len(values) > 1 else None
    color = values[4] if len(values) > 4 else None
    box   = values[5] if len(values) > 5 else None

    if not vin or not is_valid_vin(vin):
        return None

    return {
        "model": model_from_vin(str(vin)) or current_model or "",
        "box":   format_box(box),
        "vin":   str(vin).strip(),
        "motor": str(motor).strip() if motor else "",
        "color": translate_color(color, extra_colors),
    }


def _extract_acc_note(text: str) -> str:                    # CC: 2
    for sep in ("售后件：", "售后件:"):
        if sep in text:
            return text.split(sep, 1)[1].strip()
    return ""


def parse_row_c(values: list, colmap: dict[str, int], default_model: str | None, extra_colors=None) -> dict | None:  # CC: 3
    def cell(field: str):
        i = colmap.get(field, -1)
        return values[i] if 0 <= i < len(values) else None

    vin = cell("vin")
    if not vin or not is_valid_vin(vin):
        return None

    model = cell("model")
    return {
        "model": str(model).strip() if model else (model_from_vin(str(vin)) or default_model or ""),
        "box":   format_box(cell("box")),
        "vin":   str(vin).strip(),
        "motor": str(cell("motor")).strip() if cell("motor") else "",
        "color": translate_color(cell("color"), extra_colors),
    }


def parse_row_b(values: list, current_model: str | None, extra_colors=None) -> dict | None:  # CC: 3
    kv: dict[str, str] = {}
    acc_note = ""
    for cell in values:
        if not cell:
            continue
        text = str(cell)
        note = _extract_acc_note(text)
        if note:
            acc_note = note
        elif "：" in text:
            key, val = text.split("：", 1)
            kv[key.strip()] = val.strip()

    vin = kv.get("车架号", "")
    if not vin or not is_valid_vin(vin):
        return None

    rec: dict = {
        "model": current_model or "",
        "box":   format_box(kv.get("箱号", "")),
        "vin":   vin,
        "motor": kv.get("电机号", ""),
        "color": translate_color(kv.get("颜色", ""), extra_colors),
    }
    if acc_note:
        rec["acc_note"] = acc_note
    return rec

# ============================================================
# Sheet reader — CC: 4
# ============================================================

def read_vehicle_sheet(ws, default_model: str | None, extra_colors=None) -> list[dict]:
    pre = find_preformatted_header(ws)
    if pre:
        header_row, colmap = pre
        records: list[dict] = []
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            rec = parse_row_c(list(row), colmap, default_model, extra_colors)
            if rec:
                records.append(rec)
        return records

    fmt           = detect_format(ws)
    current_model = default_model
    records = []

    for idx, row in enumerate(ws.iter_rows(values_only=True), 1):
        if idx == 1:
            if not current_model:
                current_model = model_from_text(str(row[0] or ""))
            continue
        if idx == 2:
            continue

        values    = list(row)
        new_model = as_section_header(values)
        if new_model:
            current_model = new_model
            continue

        rec = parse_row_b(values, current_model, extra_colors) if fmt == "B" else parse_row_a(values, current_model, extra_colors)
        if rec:
            records.append(rec)

    return records

# ============================================================
# Accessory reader — CC: 4
# ============================================================

def _find_acc_headers(ws) -> list[dict]:                    # CC: 4
    """Return all column-group header dicts found in the first valid header row."""
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
        groups: list[dict] = []
        cur: dict[str, int] = {}
        for col_idx, cell in enumerate(row):
            text = str(cell).strip() if cell else ""
            if text in ACCESSORY_HEADER_NAME:
                if "name" in cur and "qty" in cur:
                    groups.append({"row": row_idx, **cur})
                cur = {"name": col_idx}
            elif text in ACCESSORY_HEADER_UNIT:
                cur["unit"] = col_idx
            elif text in ACCESSORY_HEADER_QTY:
                cur["qty"]  = col_idx
        if "name" in cur and "qty" in cur:
            groups.append({"row": row_idx, **cur})
        if groups:
            return groups
    return []


def _acc_entry(row: tuple, h: dict, extra_parts=None) -> "dict | None":  # CC: 2
    name = row[h["name"]] if len(row) > h["name"] else None
    qty  = row[h["qty"]]  if len(row) > h["qty"]  else None
    if not (name and qty and isinstance(qty, (int, float)) and qty > 0):
        return None
    u_col = h.get("unit", -1)
    unit  = row[u_col] if 0 <= u_col < len(row) else None
    raw   = str(name).strip()
    t     = translate_part(raw, extra_parts)
    return {
        "name":    raw,
        "name_en": t["en"],
        "name_pt": t["pt"],
        "unit":    translate_unit(str(unit).strip()) if unit else "",
        "qty":     int(qty),
    }


def read_accessory_sheet(ws, extra_parts=None) -> "tuple[int, list[dict]]":  # CC: 4
    """Returns (num_column_groups, accessories). More groups = more model coverage."""
    headers = _find_acc_headers(ws)
    if not headers:
        return 0, []
    accessories: list[dict] = []
    for row in ws.iter_rows(min_row=headers[0]["row"] + 1, values_only=True):
        for h in headers:
            rec = _acc_entry(row, h, extra_parts)
            if rec:
                accessories.append(rec)
    return len(headers), accessories

# ============================================================
# Stats builder — CC: 2
# ============================================================

def _dedupe_accessories(accessories: list[dict]) -> list[dict]:  # CC: 3
    merged: dict[tuple, dict] = {}
    for a in accessories:
        key = (a["name"], a["unit"])
        if key in merged:
            merged[key]["qty"] += a["qty"]
        else:
            merged[key] = {**a}
    return list(merged.values())


# ============================================================
# Data integrity checks — CC ≤ 4
# ============================================================

def _check_duplicates(vehicles: list[dict]) -> list[str]:       # CC: 3
    seen: dict[str, int] = {}
    for v in vehicles:
        seen[v["vin"]] = seen.get(v["vin"], 0) + 1
    dups = [
        f"VIN duplicado: {vin} (aparece {n}×)"
        for vin, n in seen.items() if n > 1
    ]
    if len(dups) > 5:
        extra = len(dups) - 5
        return dups[:5] + [f"… e mais {extra} VIN(s) duplicado(s)"]
    return dups


def _check_missing_fields(vehicles: list[dict]) -> list[str]:   # CC: 4
    counts = {"model": 0, "box": 0, "motor": 0, "color": 0}
    for v in vehicles:
        for f in counts:
            if not v.get(f):
                counts[f] += 1
    labels = {
        "model": "modelo identificado",
        "box":   "número de caixa",
        "motor": "número de motor",
        "color": "cor definida",
    }
    return [
        f"{n} registro(s) sem {labels[f]}"
        for f, n in counts.items() if n > 0
    ]


def _check_unknown_colors(vehicles: list[dict], extra_en=None) -> list[str]:  # CC: 2
    known = _KNOWN_EN_COLORS | frozenset(extra_en or [])
    unknown: dict[str, int] = {}
    for v in vehicles:
        c = v.get("color", "")
        if c and c not in known:
            unknown[c] = unknown.get(c, 0) + 1
    return [
        f"Cor não reconhecida: \"{c}\" ({n} veículo(s)) — adicionar ao mapa de cores"
        for c, n in unknown.items()
    ]


def build_warnings(vehicles: list[dict], extra_en=None) -> list[str]:  # CC: 1
    return _check_duplicates(vehicles) + _check_missing_fields(vehicles) + _check_unknown_colors(vehicles, extra_en)


def _collect_acc_boxes(vehicles: list[dict]) -> list[dict]:  # CC: 2
    seen: set[str] = set()
    result: list[dict] = []
    for v in vehicles:
        note = v.get("acc_note", "")
        if note and v["box"] not in seen:
            seen.add(v["box"])
            result.append({"box": v["box"], "note": note})
    return result


def build_stats(vehicles: list[dict], accessories: list[dict], extra_en=None) -> dict:  # CC: 2
    models: dict = defaultdict(lambda: {"count": 0, "colors": defaultdict(int)})
    for v in vehicles:
        models[v["model"]]["count"] += 1
        models[v["model"]]["colors"][v["color"]] += 1

    return {
        "total": len(vehicles),
        "models": {
            m: {"count": d["count"], "colors": dict(d["colors"])}
            for m, d in models.items()
        },
        "accessories": _dedupe_accessories(accessories),
        "acc_boxes":   _collect_acc_boxes(vehicles),
        "warnings":    build_warnings(vehicles, extra_en),
    }

# ============================================================
# Workbook builder — CC: 2
# ============================================================

def _style_header(cell) -> None:                            # CC: 1
    cell.font      = Font(name="SimSun", size=24, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border    = _BORDER


def _style_data(cell) -> None:                              # CC: 1
    cell.font      = Font(name="Arial", size=11)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border    = _BORDER


def build_workbook(vehicles: list[dict]) -> bytes:          # CC: 2
    wb = Workbook()
    ws = wb.active
    ws.title = "Import"

    ws.append(["型号", "箱号", "车架号", "电机号", "颜色"])
    for col in range(1, 6):
        _style_header(ws.cell(row=1, column=col))
    ws.row_dimensions[1].height = 55

    for letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width

    for row_idx, rec in enumerate(vehicles, 2):
        ws.cell(row_idx, 1, rec["model"])
        ws.cell(row_idx, 2, rec["box"])
        ws.cell(row_idx, 3, rec["vin"])
        ws.cell(row_idx, 4, rec["motor"])
        ws.cell(row_idx, 5, rec["color"])
        for col in range(1, 6):
            _style_data(ws.cell(row_idx, col))

    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ============================================================
# Filename generator — CC: 2
# ============================================================

def suggest_filename(vehicles: list[dict]) -> str:          # CC: 2
    models    = sorted({v["model"] for v in vehicles if v["model"]})
    model_str = "+".join(models) if models else "UNKNOWN"
    date_str  = datetime.date.today().strftime("%Y-%m-%d")
    return f"{model_str}_{date_str}.xlsx"

# ============================================================
# Main processor — CC: 3
# ============================================================

def _process_sheets(wb, default_model: str, extra_colors=None, extra_parts=None) -> "tuple[list[dict], list[tuple[int, list[dict]]]]":  # CC: 4
    vehicles: list[dict] = []
    acc_candidates: list[tuple] = []
    for sheet_name in wb.sheetnames:
        ws        = wb[sheet_name]
        non_empty = sum(1 for r in ws.iter_rows(values_only=True) if any(v is not None for v in r))
        if non_empty < 3:
            continue
        if is_vehicle_sheet(ws):
            vehicles.extend(read_vehicle_sheet(ws, default_model or None, extra_colors))
            # Also scan the same sheet for an embedded accessories section
            # (e.g. 配件明细 block appended below the vehicle rows)
            n_grp, accs = read_accessory_sheet(ws, extra_parts)
            if accs:
                acc_candidates.append((n_grp, accs))
        else:
            n_grp, accs = read_accessory_sheet(ws, extra_parts)
            if accs:
                acc_candidates.append((n_grp, accs))
    return vehicles, acc_candidates


def _best_accessories(candidates: list) -> list[dict]:       # CC: 2
    """Pick the sheet with the most column groups (most model coverage), then most items."""
    if not candidates:
        return []
    return max(candidates, key=lambda c: (c[0], len(c[1])))[1]


def process_file(file_bytes: bytes, default_model: str = "", custom_colors=None, custom_parts=None) -> dict:  # CC: 2
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    vehicles, acc_candidates = _process_sheets(wb, default_model, custom_colors, custom_parts)
    if not vehicles:
        raise ValueError("Nenhum veículo encontrado. Verifique o formato do arquivo.")
    extra_en = set(custom_colors.values()) if custom_colors else None
    return {
        "filename": suggest_filename(vehicles),
        "file_b64": base64.b64encode(build_workbook(vehicles)).decode(),
        "stats":    build_stats(vehicles, _best_accessories(acc_candidates), extra_en),
        "preview":  [
            {"model": v["model"], "box": v["box"], "vin": v["vin"], "motor": v["motor"], "color": v["color"]}
            for v in vehicles[:20]
        ],
    }

# ============================================================
# HTTP Handler — CC: 3
# ============================================================

class handler(BaseHTTPRequestHandler):

    def do_OPTIONS(self) -> None:                           # CC: 1
        self._respond(200, None)

    def do_POST(self) -> None:                              # CC: 3
        length = int(self.headers.get("Content-Length", 0))
        body   = self.rfile.read(length)
        try:
            payload    = json.loads(body)
            file_bytes = base64.b64decode(payload["file"])
            result     = process_file(
                    file_bytes,
                    payload.get("model", ""),
                    payload.get("custom_colors") or None,
                    payload.get("custom_parts") or None,
                )
            self._respond(200, result)
        except (KeyError, ValueError) as exc:
            self._respond(400, {"error": str(exc)})
        except Exception as exc:
            self._respond(500, {"error": f"Erro interno: {exc}"})

    def _respond(self, status: int, data: dict | None) -> None:  # CC: 1
        self.send_response(status)
        self.send_header("Access-Control-Allow-Origin",  "*")
        self.send_header("Access-Control-Allow-Methods", "POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.send_header("Content-Type", "application/json")
        self.end_headers()
        if data is not None:
            self.wfile.write(json.dumps(data, ensure_ascii=False).encode())

    def log_message(self, *_) -> None:                     # CC: 1
        pass  # suppress Vercel default request logs

# CLAUDE.md — Converter Planilha para Import

## O que este projeto faz

Converte planilhas de packing list recebidas de fornecedores chineses para o formato de importação do sistema interno (5 colunas: 型号, 箱号, 车架号, 电机号, 颜色).

Disponível como web app (Vercel) e como script CLI.

## Arquivos principais

- `api/convert.py` — função serverless Vercel (POST /api/convert); contém toda a lógica de parsing e tradução
- `converter-planilha-para-import.py` — CLI local equivalente
- `index.html` / `style.css` / `script.js` — frontend da web app
- `sw.js` / `manifest.json` — suporte PWA

## Formato de saída esperado

Colunas fixas, nessa ordem:

| 型号 (Modelo) | 箱号 (Caixa) | 车架号 (Chassi) | 电机号 (Motor) | 颜色 (Cor) |
|---|---|---|---|---|
| JE-7 | 540# | JE-7EV25-11-0767 | LM60V1000W2601090076 | Red |

- Cores **sempre em inglês** (nunca em chinês)
- Número de caixa sempre com sufixo `#` (ex: `540#`)
- Modelo derivado do prefixo do chassi ou do título da planilha

## Formatos de entrada conhecidos

### Formato A — Colunas padrão (JE-2, JE-7, JE-8, BE-4)

- Linha 1: título do embarque
- Linha 2: cabeçalhos: `车架号, 电机号, 电池号, 生产日期, 颜色, 箱号, 备注`
- Dados a partir da linha 3
- Modelo inferido do prefixo do chassi: `JE-2EV26-...` → `JE-2`
- Uma planilha pode conter múltiplos modelos (seção nova indicada por célula com nome do modelo)
- Acessórios em aba dedicada com colunas `配件名称 / 单位 / 数量`

### Formato B — Label:valor (XE-11, R2W)

- Linha 1: título do embarque
- Linha 2: cabeçalhos (ignorar)
- Células de dados têm formato `车架号：YW2026041001` (separador `：` fullwidth)
- Modelo extraído do título da planilha: `XE-11 第5批` → `XE-11`
- Acessórios embutidos na coluna `备注` da linha do veículo: `售后件：工作服10件`
  - Detectados pela chave `售后件` (fullwidth `：` ou halfwidth `:`)
  - Retornados como `acc_boxes` nos stats (caixa + texto livre)

### Formato C — Pré-formatado / já no layout de saída (HE-15)

- Linha 1: **cabeçalhos** `型号, 箱号, 车架号, 电机号, 颜色, 净重, 毛重, 尺寸` (pode ter colunas extras de peso/dimensão)
- Dados a partir da **linha 2**
- A planilha já vem praticamente no formato de saída; colunas localizadas pelo **nome do cabeçalho** (não por posição), tolerando reordenação e colunas extras
- Modelo já vem na coluna `型号` (ex: `HE-15`); chassi começa com `R2W`
- Cores **já vêm em inglês**, porém em forma descritiva (`Metallic Gray`, `SILVER GRAY`, `Wine Red`, `Black carbon fiber`, `Blackish Green`) → normalizadas para o canônico via `COLOR_EN_ALIASES` (case-insensitive)
- Detecção: linha de cabeçalho contendo `型号` **e** `车架号` (ver `find_preformatted_header`); tem prioridade sobre A/B

## Lógica de extração do modelo

1. Tenta regex `^([A-Z]+-\d+)(?=[A-Z\d])` sobre o chassi → captura `JE-2`, `JE-7`, `HE-15`, etc.
2. Se não encontrar (chassi começa com `YW`, `R2W`, etc.), extrai do título via regex `([A-Z]+-\d+)`
3. Fallback: pede ao usuário via argumento `--model`

## Mapa de cores (chinês → inglês)

```
红色/红 → Red
绿色/绿 → Green
白色/白 → White
黑色/黑 → Black
蓝色/蓝 → Blue
酒红/酒红色 → Red
银灰/银灰色 → Silver
金属灰/金属灰色 → Metallic
军绿/军绿色 → Green
橙色/橙 → Orange
咖/咖啡色 → Coffee
碳纤黑 → Carbon
英国旗/UKFLAG → UK Flag
```

Cores já em inglês (Formato C) normalizadas para o canônico via `COLOR_EN_ALIASES`:

```text
Metallic Gray / Metallic Grey → Metallic
Silver Gray / SILVER GRAY     → Silver
Wine Red                      → Red
Black carbon fiber            → Carbon
Blackish Green                → Green
```

## Stats retornados pela API

```json
{
  "total": 108,
  "models": { "XE-11": { "count": 108, "colors": { "Red": 53, "Coffee": 55 } } },
  "accessories": [],
  "acc_boxes": [
    { "box": "425#", "note": "工作服10件" },
    { "box": "439#", "note": "电机霍尔30个，碟刹盘+螺丝，转把10套" }
  ],
  "warnings": []
}
```

- `accessories` — lista deduplicada de peças de abas estruturadas (Formato A)
- `acc_boxes` — caixas com peças avulsas embutidas (Formato B)

## Seleção da aba de acessórios (Formato A)

Quando há múltiplas abas com peças, `_best_accessories` prefere a aba com **mais grupos de colunas** (= mais modelos cobertos). Exemplo: aba com 4 grupos (JE-8 + BE-4 + JE-7 + JE-2) vence sobre aba com 1 grupo sequencial.

## Tradução de peças

Pipeline: exacto → prefixo+qualificador → sufixo → strip-de-modelo → retry.

Partes não traduzidas aparecem em itálico na UI (`part-unknown`), indicando que precisam ser adicionadas ao dicionário em `PARTS_MAP`.

## Unidades de medida (chinês → PT-BR)

```
付/副/组 → jg    套 → kit    对 → par
只/个/件/支/条/根/块/片 → pç
米 → m    卷 → rl    张 → fl
包 → pct    袋 → saco    箱/盒 → cx    瓶 → fr
```

Sufixos após a unidade são descartados (ex: `只（左）` → `pç`).

## Dependências

```text
openpyxl   # leitura/escrita xlsx
```

Instalar: `pip install openpyxl`

## Como rodar o CLI

```bash
python3 converter-planilha-para-import.py <arquivo_entrada.xlsx> [--model XE-11] [--output saida.xlsx]
```

## Arquivos de referência

- `modelo-a-seguir.xlsx` — exemplo do formato de saída correto (formato WPS/xls legado)
- `IMPORT-PADRAO-SISTEMA-2.xlsx` — template vazio com os cabeçalhos corretos

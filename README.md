# Scooter Import Converter

Conversor de packing lists de fornecedores chineses para o formato de importação do sistema interno.

Disponível como **web app** (Vercel) e como **script CLI**.

---

## O problema

Fornecedores enviam planilhas em formatos variados: colunas em ordens diferentes, cores em chinês, número de caixa sem `#`, modelo ausente ou só no título. O sistema de importação exige exatamente 5 colunas em formato padronizado.

---

## Web app

Deploy automático via Vercel a partir da branch `main`.

### Funcionalidades

- Upload por drag-and-drop ou clique (`.xlsx`)
- Detecção automática do formato e do modelo
- Resumo visual: total de veículos, modelos, cores, tipos de peça
- Tabela de detalhamento por modelo e cor
- **Caixas com peças avulsas** — lista de caixas com acessórios embutidos (formato XE-11)
- **Lista de acessórios** — peças avulsas de abas dedicadas (formato JE-2), com tradução PT/EN
- Alertas de VINs duplicados e campos faltantes
- Download do `.xlsx` convertido, pronto para importar
- PWA — instalável no celular e desktop

### Estrutura de arquivos

```
index.html          Interface principal
style.css           Estilos (design tokens dark, responsivo)
script.js           Lógica do frontend
manifest.json       Manifesto PWA
sw.js               Service worker (cache offline)
icon.svg / *.png    Ícones
api/
  convert.py        Função serverless Vercel (POST /api/convert)
vercel.json         Configuração do deploy
requirements.txt    Dependências Python (openpyxl)
```

---

## Formato de saída

5 colunas fixas, nessa ordem:

| 型号  | 箱号  | 车架号              | 电机号                 | 颜色  |
|-------|-------|---------------------|------------------------|-------|
| JE-7  | 540#  | JE-7EV25-11-0767    | LM60V1000W2601090076   | Red   |

---

## Formatos de entrada suportados

### Formato A — Colunas padrão (JE-2, JE-7, JE-8, BE-4)

- Linha 1: título do embarque
- Linha 2: cabeçalhos `车架号, 电机号, 电池号, 生产日期, 颜色, 箱号, 备注`
- Dados a partir da linha 3
- Modelo inferido do prefixo do chassi: `JE-2EV26-03-0485` → `JE-2`
- Pode conter múltiplos modelos (seções separadas por célula com nome do modelo)
- Acessórios em aba dedicada com colunas `配件名称 / 单位 / 数量`

### Formato B — Label:valor (XE-11, R2W)

- Células com separador fullwidth: `车架号：YW2026041001`
- Modelo extraído do título: `XE-11 第5批` → `XE-11`
- Acessórios embutidos na linha do veículo: `售后件：工作服10件`
- O número da caixa é exibido junto ao conteúdo para facilitar a descarga

---

## CLI (uso local)

```bash
pip install openpyxl

# Conversão básica (modelo detectado automaticamente)
python3 converter-planilha-para-import.py entrada.xlsx

# Especificar modelo manualmente
python3 converter-planilha-para-import.py entrada.xlsx --model XE-11

# Especificar arquivo de saída
python3 converter-planilha-para-import.py entrada.xlsx --output saida.xlsx
```

---

## Arquivos de referência

| Arquivo                        | Uso                                              |
|--------------------------------|--------------------------------------------------|
| `modelo-a-seguir.xlsx`         | Exemplo real de saída correta (formato WPS/xls)  |
| `IMPORT-PADRAO-SISTEMA-2.xlsx` | Template vazio com os cabeçalhos do sistema      |

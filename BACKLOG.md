# Backlog de Melhorias

> Histórico: Sprint "UX" (histórico LocalStorage, preview, traduções customizadas)
> e a recognição do **Formato C** (planilha pré-formatada HE-15) já estão concluídas.
> Este roadmap é prospectivo.

## Sprint 1 — Fundação & dívida técnica (alto valor, baixo esforço)

| # | Item | Por quê | Esforço | Status |
|---|------|---------|---------|--------|
| 1 | **`.gitignore` + remover `.pyc` rastreados** | `api/__pycache__/*.pyc` e `tests/__pycache__/*.pyc` estavam versionados, gerando diffs ruidosos. | Baixo | ✅ |
| 2 | **Unificar lógica API ↔ CLI** | `api/convert.py` e `converter-planilha-para-import.py` são duplicatas que já divergiram (cores: API usa `Red/Silver/Metallic/Carbon`; CLI usava `Wine Red/Silver Gray/...`). Extrair um `core.py` compartilhado. | Médio | ⬜ |
| 3 | **Corrigir docs de arquivos de referência** | README e CLAUDE.md citam `modelo-a-seguir.xlsx` e `IMPORT-PADRAO-SISTEMA-2.xlsx`, que não existem no repo. Adicionar os arquivos ou remover as citações. | Baixo | ⬜ |

**Critério de pronto:** um único mapa de cores/peças; cache fora do git; docs batem com o repositório.

## Sprint 2 — Robustez de parsing (escala de formatos)

| # | Item | Por quê | Esforço |
|---|------|---------|---------|
| 4 | **Generalizar detecção por cabeçalho (unificar A e C)** | O Formato C localiza colunas pelo nome do cabeçalho — mais robusto que posição fixa do Formato A. Migrar A para a mesma estratégia reduz formatos especiais. | Médio |
| 5 | **Capturar metadados do nome do arquivo** | `2026年4月 第23柜 HE-15` carrega mês e nº do container (`第23柜`), hoje ignorados. Úteis no nome de saída e na rastreabilidade. | Baixo |
| 6 | **Dicionário de cores/peças em arquivo versionado** | `COLOR_MAP`/`PARTS_MAP`/`COLOR_EN_ALIASES` embutidos no código exigem deploy. Mover a base para `data/*.json`. | Médio |

**Critério de pronto:** adicionar um formato/cor novo sem alterar a lógica de parsing.

## Sprint 3 — Qualidade & confiança

| # | Item | Por quê | Esforço |
|---|------|---------|---------|
| 7 | **Fixtures reais anonimizados nos testes** | Os testes geram planilhas sintéticas; não cobrem peculiaridades reais (colunas extras, `SILVER GRAY`). Commitar amostras anonimizadas de A/B/C. | Médio |
| 8 | **Validação da saída contra o template do sistema** | Garantir que o `.xlsx` gerado bate exatamente com o template (5 colunas, ordem, headers). Teste de regressão. | Baixo |
| 9 | **Cobertura: VINs duplicados, cores desconhecidas, multi-modelo** | `build_warnings` tem pouco teste. Travar comportamento antes de refatorar (Sprint 1 #2). | Médio |

## Sprint 4 — Funcionalidades

| # | Item | Por quê | Esforço |
|---|------|---------|---------|
| 10 | **Upload de múltiplos arquivos → saída única** | Um container às vezes vem em arquivos separados (JE-2 + XE-11 + HE-15). | Alto |
| 11 | **Aba de peças na planilha de saída** | Exportar acessórios no mesmo `.xlsx` que vai pro sistema. | Médio |
| 12 | **Lista de acessórios para impressão** | Na descarga do container precisa de papel, não tela. | Baixo |

## Sprint 5 — Visão / fora do escopo imediato

- Processamento 100% client-side (js-xlsx) → PWA offline sem servidor
- Comparar "previsto vs recebido" por container
- Etiquetas / QR code por caixa
- Integração direta com o sistema de importação via API

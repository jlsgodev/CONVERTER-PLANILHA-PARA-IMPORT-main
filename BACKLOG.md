# Backlog de Melhorias

## Sprint 1 — Operacional (alto valor, baixa complexidade)

| # | Ideia | Por quê | Complexidade |
|---|-------|---------|--------------|
| 1 | **Lista de acessórios para impressão** | Na descarga do container você precisa de papel na mão, não de tela | Baixa |
| 2 | **Cores desconhecidas aparecem nos Warnings** | Hoje uma cor chinesa nova passa silenciosa; o importador entra com erros | Baixa |
| 3 | **Contagem de caixas com acessórios no stat card** | Hoje o 4º card mostra "Tipos de Peça" — mas para XE-11 (acc_boxes) não aparece nada | Baixa |

## Sprint 2 — UX ✅ (concluída)

| # | Ideia | Por quê | Complexidade |
|---|-------|---------|--------------|
| 4 | **Histórico de conversões** (LocalStorage) | Evita reprocessar o mesmo arquivo; útil para rastreabilidade | Média |
| 5 | **Preview da planilha convertida** (primeiras 20 linhas) | Confirmar visualmente antes de baixar, sem abrir Excel | Média |
| 6 | **Adicionar cores/peças customizadas via UI** | Novos modelos vêm com cores novas; hoje exige deploy para atualizar o mapa | Média |

## Sprint 3 — Escala (alto valor, maior esforço)

| # | Ideia | Por quê | Complexidade |
|---|-------|---------|--------------|
| 7 | **Upload de múltiplos arquivos** (merge em saída única) | Um container às vezes tem JE-2 + XE-11 em arquivos separados | Alta |
| 8 | **Processamento client-side** (via js-xlsx no browser) | Elimina dependência do servidor; funciona 100% offline via PWA | Alta |
| 9 | **Aba de peças na planilha de saída** | Exportar a lista de acessórios no mesmo `.xlsx` que vai para o sistema | Média |

## Fora do escopo (avaliar no futuro)

- Comparar "previsto vs recebido" por container
- Geração de etiquetas / QR code por caixa
- Integração direta com o sistema de importação via API

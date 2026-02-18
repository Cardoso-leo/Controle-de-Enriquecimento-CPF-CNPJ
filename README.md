# Controle de Enriquecimento CPF/CNPJ

Este projeto automatiza a análise e o controle de envios de CPFs/CNPJs para enriquecimento de dados. Ele identifica documentos repetidos em múltiplos arquivos, calcula o desperdício financeiro gerado por consultas duplicadas e gera relatórios detalhados para ajudar na tomada de decisão e otimização de custos.

## Funcionalidades

- Leitura automática de arquivos CSV e TXT com diferentes separadores (vírgula, ponto e vírgula, tabulação)
- Limpeza dos documentos CPF/CNPJ, removendo caracteres não numéricos
- Análise da quantidade total de envios, documentos únicos e repetições (duplicados)
- Cálculo do custo total e estimativa de desperdício financeiro baseado no custo por consulta
- Geração de relatório Excel com:
  - Resumo Executivo
  - Detalhes dos CPFs/CNPJs duplicados
  - Resumo por arquivo de origem

## Configuração

1. Atualize as variáveis de configuração no arquivo `main.py` (ou nome que escolher):
   - `CAMINHO_DA_PASTA_ENTRADA`: caminho da pasta onde estão os arquivos de entrada (CSV/TXT)
   - `PASTA_SAIDA`: caminho da pasta onde será salvo o relatório gerado
   - `NOME_DA_COLUNA`: nome exato da coluna contendo CPFs/CNPJs nos arquivos (ex: `CpfCnpj`)
   - `CUSTO_POR_CONSULTA`: custo em reais por consulta feita

2. Instale as dependências:
   ```bash
   pip install pandas openpyxl

import pandas as pd
import os
from glob import glob
from datetime import datetime

# ==========================================
# CONFIGURAÇÕES - substitua pelos seus caminhos reais localmente
# ==========================================

CAMINHO_DA_PASTA_ENTRADA = r"pasta_de_entrada"  # ex: caminho da pasta onde estão seus arquivos CSV/TXT
PASTA_SAIDA = r"pasta_de_saida"                 # ex: caminho da pasta onde quer salvar o relatório

NOME_DA_COLUNA = "CpfCnpj"
CUSTO_POR_CONSULTA = 0.12

# ==========================================
# FUNÇÃO PARA LER ARQUIVOS COM DIFERENTES SEPARADORES
# ==========================================

def ler_arquivo(caminho):
    # tenta vírgula
    try:
        df = pd.read_csv(caminho, sep=',', dtype=str)
        if NOME_DA_COLUNA in df.columns:
            return df
    except:
        pass
    
    # tenta ponto e vírgula
    try:
        df = pd.read_csv(caminho, sep=';', dtype=str)
        if NOME_DA_COLUNA in df.columns:
            return df
    except:
        pass

    # tenta tabulação
    try:
        df = pd.read_csv(caminho, sep='\t', dtype=str)
        if NOME_DA_COLUNA in df.columns:
            return df
    except:
        pass

    return None

# ==========================================
# LENDO ARQUIVOS
# ==========================================

arquivos = glob(os.path.join(CAMINHO_DA_PASTA_ENTRADA, "*.*"))

lista_dfs = []

for arquivo in arquivos:
    if arquivo.lower().endswith((".csv", ".txt")):
        df = ler_arquivo(arquivo)
        
        if df is None:
            print(f"Erro ao ler ou coluna '{NOME_DA_COLUNA}' não encontrada em: {arquivo}")
            continue
        
        df = df[[NOME_DA_COLUNA]].copy()
        df["arquivo_origem"] = os.path.basename(arquivo)
        
        lista_dfs.append(df)

if not lista_dfs:
    raise Exception("Nenhum arquivo válido encontrado.")

df_total = pd.concat(lista_dfs, ignore_index=True)

# ==========================================
# LIMPEZA DOCUMENTO
# ==========================================

df_total[NOME_DA_COLUNA] = (
    df_total[NOME_DA_COLUNA]
    .str.replace(r"\D", "", regex=True)
    .str.strip()
)

df_total = df_total[df_total[NOME_DA_COLUNA] != ""]

# ==========================================
# ANÁLISE GERAL
# ==========================================

total_envios = len(df_total)
docs_unicos = df_total[NOME_DA_COLUNA].nunique()

contagem = (
    df_total
    .groupby(NOME_DA_COLUNA)
    .size()
    .reset_index(name="quantidade")
)

duplicados = contagem[contagem["quantidade"] > 1].copy()
duplicados["excesso_envios"] = duplicados["quantidade"] - 1
total_excesso = duplicados["excesso_envios"].sum()

# ==========================================
# CÁLCULO FINANCEIRO
# ==========================================

custo_total = total_envios * CUSTO_POR_CONSULTA
custo_desperdicio = total_excesso * CUSTO_POR_CONSULTA
percentual_desperdicio = (total_excesso / total_envios) * 100 if total_envios > 0 else 0

# ==========================================
# RESUMO POR ARQUIVO
# ==========================================

resumo_arquivo = (
    df_total
    .groupby("arquivo_origem")[NOME_DA_COLUNA]
    .count()
    .reset_index(name="quantidade_envios")
)

# ==========================================
# RELATÓRIO
# ==========================================

data_execucao = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
nome_arquivo_saida = f"relatorio_enriquecimento_{data_execucao}.xlsx"
caminho_saida = os.path.join(PASTA_SAIDA, nome_arquivo_saida)

resumo = pd.DataFrame({
    "Indicador": [
        "Total de consultas enviadas",
        "CPFs/CNPJs únicos",
        "Consultas repetidas (excesso)",
        "Percentual de desperdício (%)",
        "Custo total das consultas (R$)",
        "Custo desperdiçado (R$)",
        "Economia potencial eliminando duplicados (R$)"
    ],
    "Valor": [
        total_envios,
        docs_unicos,
        total_excesso,
        round(percentual_desperdicio, 2),
        round(custo_total, 2),
        round(custo_desperdicio, 2),
        round(custo_desperdicio, 2)
    ]
})

duplicados_detalhado = df_total.merge(
    duplicados[[NOME_DA_COLUNA, "quantidade", "excesso_envios"]],
    on=NOME_DA_COLUNA,
    how="inner"
).sort_values(NOME_DA_COLUNA)

with pd.ExcelWriter(caminho_saida, engine="openpyxl") as writer:
    resumo.to_excel(writer, sheet_name="Resumo Executivo", index=False)
    duplicados_detalhado.to_excel(writer, sheet_name="CPFs_CNPJs_Duplicados", index=False)
    resumo_arquivo.to_excel(writer, sheet_name="Resumo_por_Arquivo", index=False)

print("\n========== RESUMO EXECUTIVO ==========")
print(f"Total de consultas: {total_envios}")
print(f"Documentos únicos: {docs_unicos}")
print(f"Repetições (excesso): {total_excesso}")
print(f"Desperdício percentual: {percentual_desperdicio:.2f}%")
print(f"Custo total: R$ {custo_total:,.2f}")
print(f"Custo desperdiçado: R$ {custo_desperdicio:,.2f}")
print(f"\nRelatório salvo em:\n{caminho_saida}")

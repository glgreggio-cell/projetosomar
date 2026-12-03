from pathlib import Path

import pandas as pd

# ==============================================================================
# 1. CONFIGURAÇÕES DOS CRITÉRIOS DE PAREAMENTO (BASELINE 2019)
# ==============================================================================
# Entrada gerada pelo script 02 em projeto-somar/dados-processados.
# Os nomes dos arquivos de saída da Etapa 2 permanecem inalterados.
PASTA_SCRIPT = Path(__file__).resolve().parent
PASTA_PROJETO = PASTA_SCRIPT.parent
PASTA_DADOS_PROCESSADOS = PASTA_PROJETO / "dados-processados"
PASTA_DADOS_PROCESSADOS.mkdir(parents=True, exist_ok=True)
ARQUIVO_ENTRADA = PASTA_DADOS_PROCESSADOS / "etapa2_INSExCENSO.xlsx"
COLUNA_PORTE = "QT_MAT_MED"

LIMIAR_DELTA_INSE = 0.05
APENAS_PORTE_POSITIVO = True  # Remove escolas com 0 ou nulo na coluna de porte

# Critério de porte da escola
MODO_TAMANHO = "percentual"  # Opções: "percentual" ou "dp"
TOL_PERCENTUAL = 0.50        # ±50% em relação à escola SOMAR
TOL_DP = 0.50                # ±0,5 desvio padrão da amostra elegível em 2019

# ==============================================================================
# 2. CARREGAR BASE E FILTRAR 2019
# ==============================================================================
df = pd.read_excel(ARQUIVO_ENTRADA)
df.columns = df.columns.str.strip().str.upper()

if COLUNA_PORTE not in df.columns:
    raise KeyError(
        f"A coluna '{COLUNA_PORTE}' não existe em '{ARQUIVO_ENTRADA}'. "
        f"Colunas disponíveis: {list(df.columns)}"
    )

df_2019 = df[df["ANO"] == 2019].copy()
df_2019["CO_ESCOLA"] = (
    df_2019["CO_ESCOLA"]
    .astype(str)
    .str.strip()
    .str.replace(r"\.0$", "", regex=True)
    .astype(int)
)
df_2019[COLUNA_PORTE] = pd.to_numeric(df_2019[COLUNA_PORTE], errors="coerce")
df_2019["INSE_VALOR_ABSOLUTO"] = pd.to_numeric(
    df_2019["INSE_VALOR_ABSOLUTO"], errors="coerce"
)

if APENAS_PORTE_POSITIVO:
    df_2019 = df_2019[df_2019[COLUNA_PORTE] > 0].copy()

dp_porte = df_2019[COLUNA_PORTE].std()
print(f"Amostra elegível em 2019: {len(df_2019)} escolas | DP {COLUNA_PORTE}: {dp_porte:.1f}")

# ==============================================================================
# 3. ESCOLAS DE REFERÊNCIA DO PROJETO SOMAR
# ==============================================================================
escolas_somar = [
    (31001881, "etapa3_similares_francisco_menezes_filho.xlsx"),
    (31253413, "etapa3_similares_maria_andrade_resende.xlsx"),
    (31010359, "etapa3_similares_coronel_adelino_castelo_branco.xlsx"),
]
codigos_somar = {co for co, _ in escolas_somar}

# ==============================================================================
# 4. CALCULAR SIMILARIDADE (INSE + PORTE) E GERAR PLANILHAS DA ETAPA 2
# ==============================================================================
for co_ref, arquivo_saida in escolas_somar:
    ref_rows = df_2019[df_2019["CO_ESCOLA"] == co_ref]
    if ref_rows.empty:
        raise ValueError(f"Escola {co_ref} não encontrada na base elegível de 2019.")

    ref = ref_rows.iloc[0]
    inse_ref = ref["INSE_VALOR_ABSOLUTO"]
    porte_ref = ref[COLUNA_PORTE]

    # Exclui as outras escolas do SOMAR para não entrarem como controle
    outras_somar = codigos_somar - {co_ref}
    similares = df_2019[~df_2019["CO_ESCOLA"].isin(outras_somar)].copy()

    similares["EH_SOMAR"] = similares["CO_ESCOLA"].apply(
        lambda x: "Sim" if x == co_ref else "Não"
    )

    similares["DELTA_INSE"] = (
        (similares["INSE_VALOR_ABSOLUTO"] - inse_ref).abs().round(2)
    )
    similares["DELTA_PORTE"] = (similares[COLUNA_PORTE] - porte_ref).abs()
    similares["DELTA_PORTE_PCT"] = (
        (similares[COLUNA_PORTE] - porte_ref).abs() / porte_ref
    ).round(4)

    if MODO_TAMANHO == "percentual":
        mask_tamanho = similares["DELTA_PORTE_PCT"] <= TOL_PERCENTUAL
        desc_tam = f"±{int(TOL_PERCENTUAL * 100)}%"
    else:
        mask_tamanho = similares["DELTA_PORTE"] <= (TOL_DP * dp_porte)
        desc_tam = f"±{TOL_DP} DP ({TOL_DP * dp_porte:.0f} alunos)"

    mask_inse = similares["DELTA_INSE"] < LIMIAR_DELTA_INSE
    similares = (
        similares[mask_inse & mask_tamanho]
        .sort_values(
            by=["EH_SOMAR", "DELTA_INSE", "DELTA_PORTE_PCT", "NOME_ESCOLA"],
            ascending=[False, True, True, True],
        )
        .reset_index(drop=True)
    )

    caminho_saida = PASTA_DADOS_PROCESSADOS / arquivo_saida
    similares.to_excel(caminho_saida, index=False)
    n_controles = (similares["EH_SOMAR"] == "Não").sum()
    print(
        f"{ref['NOME_ESCOLA']} (INSE {inse_ref:.2f} | {COLUNA_PORTE} {int(porte_ref)}) -> "
        f"{n_controles} controles ({desc_tam}) salvos em '{caminho_saida}'"
    )

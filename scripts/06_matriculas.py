from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. CONFIGURAÇÕES E CAMINHOS DO PROJETO (ALINHADOS AO SCRIPT 05)
# ==============================================================================
PASTA_SCRIPT = Path(__file__).resolve().parent
PASTA_RAIZ = PASTA_SCRIPT.parent
PASTA_DADOS_BRUTOS = PASTA_RAIZ / "dados-brutos"
PASTA_DADOS_PROCESSADOS = PASTA_RAIZ / "dados-processados"
PASTA_FIGURAS = PASTA_RAIZ / "figuras"

PASTA_DADOS_PROCESSADOS.mkdir(parents=True, exist_ok=True)
PASTA_FIGURAS.mkdir(parents=True, exist_ok=True)

ARQUIVO_BASE_GERAL = "etapa2_INSExCENSO.xlsx"
ARQUIVO_SAIDA_EXCEL = PASTA_DADOS_PROCESSADOS / "etapa5_comparacao_matriculas_inse.xlsx"
GRAFICO_01_RETENCAO = PASTA_FIGURAS / "etapa6_graf01_retencao_total.png"
GRAFICO_02_COMPOSICAO = PASTA_FIGURAS / "etapa6_graf02_composicao_em_eja.png"
GRAFICO_03_TRAJETORIA = PASTA_FIGURAS / "etapa6_graf03_trajetoria_base100.png"

APENAS_COM_EM_2019 = True
DELTA_INSE_MAX = 0.05
TOL_TAMANHO_PCT = 0.50

ANOS = [2019, 2021, 2023, 2025]
ANO_BASE = 2019
ANO_FINAL = 2025
JANELAS = [(2019, 2021), (2021, 2023), (2023, 2025), (2019, 2025)]

GRUPOS = [
    {
        "co_escola": 31010359,
        "nome_curto": "EE Cel. Adelino Castelo Branco",
        "tag": "Cel. Adelino",
        "col_flag": "PAR_CEL_ADELINO",
        "aba": "Cel_Adelino",
        "cor_pares": "#1f77b4",
    },
    {
        "co_escola": 31001881,
        "nome_curto": "EE Francisco Menezes Filho",
        "tag": "Francisco Menezes",
        "col_flag": "PAR_FRANCISCO_MENEZES",
        "aba": "Francisco_Menezes",
        "cor_pares": "#2ca02c",
    },
    {
        "co_escola": 31253413,
        "nome_curto": "EE Maria Andrade Resende",
        "tag": "Maria Andrade",
        "col_flag": "PAR_MARIA_ANDRADE",
        "aba": "Maria_Andrade",
        "cor_pares": "#9467bd",
    },
]


# ==============================================================================
# 2. FUNÇÕES AUXILIARES
# ==============================================================================
def localizar_arquivo(
    nome_arquivo: str,
    pastas: list[Path],
    buscar_subpastas: bool = False,
) -> Path:
    encontrados_disponiveis = []

    for pasta in pastas:
        if not pasta.exists():
            continue
        direto = pasta / nome_arquivo
        if direto.exists():
            return direto

        busca = pasta.rglob(nome_arquivo) if buscar_subpastas else pasta.glob(nome_arquivo)
        encontrado = next(busca, None)
        if encontrado is not None:
            return encontrado

        padrao = "**/*.xls*" if buscar_subpastas else "*.xls*"
        encontrados_disponiveis.extend(
            str(p.relative_to(PASTA_RAIZ))
            for p in pasta.glob(padrao)
            if not p.name.startswith("~$")
        )

    locais = ", ".join(str(p) for p in pastas)
    sugestao = (
        "\nPlanilhas encontradas:\n  - "
        + "\n  - ".join(sorted(set(encontrados_disponiveis)))
        if encontrados_disponiveis
        else "\nNenhuma planilha (.xls/.xlsx) encontrada nesses diretórios."
    )
    raise FileNotFoundError(
        f"Arquivo '{nome_arquivo}' não encontrado em [{locais}].{sugestao}"
    )


def limpar_codigo_escola(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
        errors="coerce",
    )


def pct_seguro(numerador: float, denominador: float, casas: int = 1) -> float:
    if pd.isna(numerador) or pd.isna(denominador) or denominador == 0:
        return np.nan
    return round((numerador / denominador) * 100.0, casas)


def resumir_grupo(df_sub: pd.DataFrame, nome_grupo: str, tipo: str) -> dict:
    """Calcula métricas agregadas e médias individuais para uma escola ou grupo."""
    c_tot_0, c_tot_1 = f"QT_MAT_TOTAL_{ANO_BASE}", f"QT_MAT_TOTAL_{ANO_FINAL}"
    c_med_0, c_med_1 = f"QT_MAT_MED_{ANO_BASE}", f"QT_MAT_MED_{ANO_FINAL}"
    c_eja_0, c_eja_1 = f"QT_MAT_EJA_{ANO_BASE}", f"QT_MAT_EJA_{ANO_FINAL}"
    c_ins_0, c_ins_1 = f"INSE_VALOR_ABSOLUTO_{ANO_BASE}", f"INSE_VALOR_ABSOLUTO_{ANO_FINAL}"

    sub_val = df_sub.dropna(subset=[c_tot_0, c_tot_1]).copy()

    tot_0, tot_1 = sub_val[c_tot_0].sum(), sub_val[c_tot_1].sum()
    med_0, med_1 = sub_val[c_med_0].sum(), sub_val[c_med_1].sum()
    eja_0, eja_1 = sub_val[c_eja_0].sum(), sub_val[c_eja_1].sum()

    tinha_eja_0 = sub_val[c_eja_0] > 0
    zerou_eja = tinha_eja_0 & (sub_val[c_eja_1] == 0)
    n_tinha_eja = int(tinha_eja_0.sum())
    n_zerou_eja = int(zerou_eja.sum())

    sub_inse = df_sub.dropna(subset=[c_ins_0, c_ins_1])
    inse_0 = sub_inse[c_ins_0].mean() if len(sub_inse) else np.nan
    inse_1 = sub_inse[c_ins_1].mean() if len(sub_inse) else np.nan

    col_ret_ind = f"RET_TOTAL_{ANO_BASE}_{ANO_FINAL}_PCT"

    return {
        "Grupo": nome_grupo,
        "Tipo": tipo,
        "N_Escolas_2019": int(len(df_sub)),
        f"N_Escolas_Pareadas_{ANO_BASE}_{ANO_FINAL}": int(len(sub_val)),
        f"EM_{ANO_BASE}": int(round(med_0)),
        f"EM_{ANO_FINAL}": int(round(med_1)),
        f"Var_EM_{ANO_BASE}_{ANO_FINAL}_PCT": pct_seguro(med_1 - med_0, med_0, 1),
        f"EJA_{ANO_BASE}": int(round(eja_0)),
        f"EJA_{ANO_FINAL}": int(round(eja_1)),
        f"Var_EJA_{ANO_BASE}_{ANO_FINAL}_PCT": pct_seguro(eja_1 - eja_0, eja_0, 1),
        f"Total_EM_EJA_{ANO_BASE}": int(round(tot_0)),
        f"Total_EM_EJA_{ANO_FINAL}": int(round(tot_1)),
        f"Delta_Total_{ANO_BASE}_{ANO_FINAL}": int(round(tot_1 - tot_0)),
        f"Retencao_Total_Agregada_{ANO_FINAL}_vs_{ANO_BASE}_PCT": pct_seguro(tot_1, tot_0, 1),
        f"Retencao_Total_Media_Ind_{ANO_FINAL}_vs_{ANO_BASE}_PCT": (
            round(sub_val[col_ret_ind].mean(), 1) if len(sub_val) else np.nan
        ),
        f"Part_EJA_{ANO_BASE}_PCT": pct_seguro(eja_0, tot_0, 1),
        f"Part_EJA_{ANO_FINAL}_PCT": pct_seguro(eja_1, tot_1, 1),
        f"N_Com_EJA_{ANO_BASE}": n_tinha_eja,
        f"N_Zerou_EJA_{ANO_FINAL}": n_zerou_eja,
        f"Pct_Zerou_EJA_{ANO_FINAL}": pct_seguro(n_zerou_eja, n_tinha_eja, 1),
        f"INSE_Medio_{ANO_BASE}": round(inse_0, 2) if pd.notna(inse_0) else np.nan,
        f"INSE_Medio_{ANO_FINAL}": round(inse_1, 2) if pd.notna(inse_1) else np.nan,
        f"Delta_INSE_{ANO_BASE}_{ANO_FINAL}": (
            round(inse_1 - inse_0, 2) if (pd.notna(inse_0) and pd.notna(inse_1)) else np.nan
        ),
    }


def estilizar_planilha(wb) -> None:
    """Aplica cabeçalho visual, congelamento de painel, autofiltro, largura e destaque SOMAR."""
    fill_header = PatternFill("solid", fgColor="1F4E78")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fill_somar = PatternFill("solid", fgColor="FCE4D6")
    font_somar = Font(name="Calibri", size=10, bold=True, color="7F2F00")
    fill_zebra = PatternFill("solid", fgColor="F5F7FA")
    font_body = Font(name="Calibri", size=10, color="111111")

    borda_fina = Side(border_style="thin", color="D9D9D9")
    border_cell = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)

    for ws in wb.worksheets:
        max_row = ws.max_row
        max_col = ws.max_column
        if max_row < 1 or max_col < 1:
            continue

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max_row}"

        headers = [ws.cell(1, c).value for c in range(1, max_col + 1)]
        idx_tipo = next(
            (i + 1 for i, h in enumerate(headers) if h in ("GRUPO_AMOSTRA", "EH_SOMAR", "Tipo")),
            None,
        )

        ws.row_dimensions[1].height = 28
        for c in range(1, max_col + 1):
            cell = ws.cell(1, c)
            cell.fill = fill_header
            cell.font = font_header
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border_cell

        for r in range(2, max_row + 1):
            valor_flag = str(ws.cell(r, idx_tipo).value) if idx_tipo else ""
            eh_destaque = valor_flag in ("SOMAR", "Sim")

            for c in range(1, max_col + 1):
                cell = ws.cell(r, c)
                header = str(headers[c - 1] or "")
                cell.border = border_cell

                if eh_destaque:
                    cell.fill = fill_somar
                    cell.font = font_somar
                else:
                    if r % 2 == 1:
                        cell.fill = fill_zebra
                    cell.font = font_body

                if isinstance(cell.value, (int, float)) and not pd.isna(cell.value):
                    if header == "CO_ESCOLA" or header.startswith("ID_"):
                        cell.number_format = "0"
                    elif "DELTA_MAT_MED_PCT" in header:
                        cell.number_format = "0.0%"
                    elif "PCT" in header.upper():
                        cell.number_format = "0.0"
                    elif "INSE" in header.upper() and "QTD" not in header.upper():
                        cell.number_format = "0.00"
                    else:
                        cell.number_format = "#,##0"

        for c in range(1, max_col + 1):
            letra = get_column_letter(c)
            comprimentos = [
                len(str(ws.cell(r, c).value))
                for r in range(1, min(max_row, 200) + 1)
                if ws.cell(r, c).value is not None
            ]
            largura = min(max(comprimentos, default=10) + 3, 42)
            ws.column_dimensions[letra].width = max(largura, 11)


# ==============================================================================
# 3. CARREGAR BASE E MONTAR PAINEL LONGITUDINAL
# ==============================================================================
caminho_geral = localizar_arquivo(
    ARQUIVO_BASE_GERAL,
    pastas=[PASTA_DADOS_PROCESSADOS],
)
print("Lendo base:", caminho_geral)

df_raw = pd.read_excel(caminho_geral)
df_raw.columns = df_raw.columns.astype(str).str.strip().str.upper()

col_id = "CO_ESCOLA" if "CO_ESCOLA" in df_raw.columns else "CO_ENTIDADE"
df_raw["CO_ESCOLA"] = limpar_codigo_escola(df_raw[col_id])
df_raw = df_raw.dropna(subset=["CO_ESCOLA"]).copy()
df_raw["CO_ESCOLA"] = df_raw["CO_ESCOLA"].astype(int)
df_raw["ANO"] = pd.to_numeric(df_raw["ANO"], errors="coerce")

cols_num = [
    "QTD_ALUNOS_INSE",
    "INSE_VALOR_ABSOLUTO",
    "QT_MAT_MED",
    "QT_MAT_PROF",
    "QT_MAT_PROF_TEC",
    "QT_MAT_EJA",
]
for col in cols_num:
    if col in df_raw.columns:
        df_raw[col] = pd.to_numeric(df_raw[col], errors="coerce")

df_raw["QT_MAT_TOTAL"] = df_raw["QT_MAT_MED"].fillna(0) + df_raw["QT_MAT_EJA"].fillna(0)
df_raw["PCT_EJA"] = np.where(
    df_raw["QT_MAT_TOTAL"] > 0,
    (df_raw["QT_MAT_EJA"].fillna(0) / df_raw["QT_MAT_TOTAL"] * 100.0).round(1),
    np.nan,
)

df_2019 = df_raw[df_raw["ANO"] == ANO_BASE].copy()
if APENAS_COM_EM_2019:
    df_2019 = df_2019[df_2019["QT_MAT_MED"] > 0].copy()
df_2019 = df_2019.drop_duplicates(subset=["CO_ESCOLA"]).reset_index(drop=True)

col_nome = "NOME_ESCOLA" if "NOME_ESCOLA" in df_2019.columns else "NO_ENTIDADE"
col_mun = "NOME_MUNICIPIO" if "NOME_MUNICIPIO" in df_2019.columns else None

cols_id_base = [
    c for c in ["CO_ESCOLA", col_nome, col_mun, "ID_AREA", "INSE_CLASSIFICACAO"]
    if c is not None and c in df_2019.columns
]
df_base = df_2019[cols_id_base].rename(
    columns={"INSE_CLASSIFICACAO": f"INSE_CLASSIFICACAO_{ANO_BASE}"}
)

anos_presentes = [a for a in ANOS if a in set(df_raw["ANO"].dropna().astype(int))]
metricas_pivot = [
    m
    for m in [
        "QT_MAT_MED",
        "QT_MAT_EJA",
        "QT_MAT_TOTAL",
        "PCT_EJA",
        "QT_MAT_PROF",
        "QT_MAT_PROF_TEC",
        "INSE_VALOR_ABSOLUTO",
        "QTD_ALUNOS_INSE",
    ]
    if m in df_raw.columns
]

if not anos_presentes or not metricas_pivot:
    raise ValueError(
        f"Sem dados para pivotar. anos_presentes={anos_presentes}, metricas_pivot={metricas_pivot}"
    )

df_piv = (
    df_raw[df_raw["ANO"].isin(anos_presentes)]
    .pivot_table(index="CO_ESCOLA", columns="ANO", values=metricas_pivot, aggfunc="first")
)
df_piv.columns = [f"{metrica}_{int(ano)}" for metrica, ano in df_piv.columns]
df_piv = df_piv.reset_index()

for metrica in metricas_pivot:
    for ano in anos_presentes:
        col_ma = f"{metrica}_{int(ano)}"
        if col_ma not in df_piv.columns:
            df_piv[col_ma] = np.nan

df_master = df_base.merge(df_piv, on="CO_ESCOLA", how="left")

for a0, a1 in JANELAS:
    if a0 not in anos_presentes or a1 not in anos_presentes:
        continue

    for prefixo, tag in [
        ("QT_MAT_MED", "MED"),
        ("QT_MAT_EJA", "EJA"),
        ("QT_MAT_TOTAL", "TOTAL"),
    ]:
        c0, c1 = f"{prefixo}_{a0}", f"{prefixo}_{a1}"
        df_master[f"DELTA_{tag}_{a0}_{a1}"] = df_master[c1] - df_master[c0]
        df_master[f"VAR_{tag}_{a0}_{a1}_PCT"] = np.where(
            df_master[c0] > 0,
            ((df_master[c1] - df_master[c0]) / df_master[c0] * 100.0).round(1),
            np.nan,
        )

    df_master[f"RET_MED_{a0}_{a1}_PCT"] = np.where(
        df_master[f"QT_MAT_MED_{a0}"] > 0,
        (df_master[f"QT_MAT_MED_{a1}"] / df_master[f"QT_MAT_MED_{a0}"] * 100.0).round(1),
        np.nan,
    )
    df_master[f"RET_TOTAL_{a0}_{a1}_PCT"] = np.where(
        df_master[f"QT_MAT_TOTAL_{a0}"] > 0,
        (df_master[f"QT_MAT_TOTAL_{a1}"] / df_master[f"QT_MAT_TOTAL_{a0}"] * 100.0).round(1),
        np.nan,
    )

    ci0, ci1 = f"INSE_VALOR_ABSOLUTO_{a0}", f"INSE_VALOR_ABSOLUTO_{a1}"
    df_master[f"DELTA_INSE_{a0}_{a1}"] = (df_master[ci1] - df_master[ci0]).round(2)

c_eja_base, c_eja_fim = f"QT_MAT_EJA_{ANO_BASE}", f"QT_MAT_EJA_{ANO_FINAL}"
df_master[f"ZEROU_EJA_{ANO_FINAL}"] = np.where(
    df_master[c_eja_base].isna() | df_master[c_eja_fim].isna(),
    "Sem dado",
    np.where(
        (df_master[c_eja_base] > 0) & (df_master[c_eja_fim] == 0),
        "Sim",
        np.where(df_master[c_eja_base] > 0, "Não", "Não tinha EJA"),
    ),
)


# ==============================================================================
# 4. APLICAR FILTRO DE PAREAMENTO E CONSTRUIR AS ABAS
# ==============================================================================
codigos_somar = {g["co_escola"] for g in GRUPOS}
mask_somar_geral = df_master["CO_ESCOLA"].isin(codigos_somar)
df_nao_somar = df_master[~mask_somar_geral]

df_master["EH_SOMAR_GERAL"] = np.where(mask_somar_geral, "Sim", "Não")
flags_por_escola = {co: [] for co in df_master["CO_ESCOLA"]}

resumo_grupos = []
resumo_evo = []
abas_detalhe = {}

col_inse_ref = f"INSE_VALOR_ABSOLUTO_{ANO_BASE}"
col_mat_ref = f"QT_MAT_MED_{ANO_BASE}"

for cfg in GRUPOS:
    co_ref = cfg["co_escola"]
    focal_rows = df_master[df_master["CO_ESCOLA"] == co_ref]
    if focal_rows.empty:
        raise ValueError(
            f"Escola SOMAR {co_ref} ({cfg['nome_curto']}) não encontrada no baseline {ANO_BASE}."
        )

    ref = focal_rows.iloc[0]
    inse_ref = ref[col_inse_ref]
    mat_ref = ref[col_mat_ref]

    delta_inse = (df_master[col_inse_ref] - inse_ref).abs().round(2)
    delta_mat_pct = ((df_master[col_mat_ref] - mat_ref).abs() / mat_ref).round(4)

    mask_focal = df_master["CO_ESCOLA"] == co_ref
    mask_pares = (
        (~mask_somar_geral)
        & (delta_inse < DELTA_INSE_MAX)
        & (delta_mat_pct <= TOL_TAMANHO_PCT)
    )

    df_master[cfg["col_flag"]] = np.where(
        mask_focal, "SOMAR (Focal)", np.where(mask_pares, "Sim", "Não")
    )
    for co_par in df_master.loc[mask_pares, "CO_ESCOLA"]:
        flags_por_escola[co_par].append(cfg["tag"])

    df_sub = df_master[mask_focal | mask_pares].copy()
    df_sub.insert(0, "EH_SOMAR", np.where(df_sub["CO_ESCOLA"] == co_ref, "Sim", "Não"))
    df_sub.insert(1, "DELTA_INSE", delta_inse[mask_focal | mask_pares])
    df_sub.insert(2, "DELTA_MAT_MED_PCT", delta_mat_pct[mask_focal | mask_pares])
    df_sub = df_sub.sort_values(
        by=["EH_SOMAR", "DELTA_INSE", "DELTA_MAT_MED_PCT"],
        ascending=[False, True, True],
    ).reset_index(drop=True)
    abas_detalhe[cfg["aba"]] = df_sub

    stat_somar = resumir_grupo(focal_rows, f"{cfg['tag']} (SOMAR)", "SOMAR")
    stat_pares = resumir_grupo(df_master[mask_pares], f"Pares — {cfg['tag']}", "Pares Filtrados")
    resumo_grupos.extend([stat_somar, stat_pares])

    stat_geral = resumir_grupo(df_nao_somar, "Geral não-SOMAR", "Amostra Geral")
    k_ret = f"Retencao_Total_Agregada_{ANO_FINAL}_vs_{ANO_BASE}_PCT"
    k_var_em = f"Var_EM_{ANO_BASE}_{ANO_FINAL}_PCT"
    k_d_inse = f"Delta_INSE_{ANO_BASE}_{ANO_FINAL}"

    resumo_evo.append(
        {
            "Escola_SOMAR": cfg["nome_curto"],
            "N_Pares_Filtro": int(mask_pares.sum()),
            "N_Geral_NaoSOMAR_Pareado": stat_geral[f"N_Escolas_Pareadas_{ANO_BASE}_{ANO_FINAL}"],
            f"Ret_Total_{ANO_FINAL}_SOMAR_PCT": stat_somar[k_ret],
            f"Ret_Total_{ANO_FINAL}_Pares_PCT": stat_pares[k_ret],
            f"Ret_Total_{ANO_FINAL}_Geral_PCT": stat_geral[k_ret],
            f"Dif_Ret_vs_Pares_pp": round(stat_somar[k_ret] - stat_pares[k_ret], 1),
            f"Dif_Ret_vs_Geral_pp": round(stat_somar[k_ret] - stat_geral[k_ret], 1),
            f"Var_EM_{ANO_BASE}_{ANO_FINAL}_SOMAR_PCT": stat_somar[k_var_em],
            f"Var_EM_{ANO_BASE}_{ANO_FINAL}_Pares_PCT": stat_pares[k_var_em],
            f"Var_EM_{ANO_BASE}_{ANO_FINAL}_Geral_PCT": stat_geral[k_var_em],
            f"Zerou_EJA_{ANO_FINAL}_SOMAR": focal_rows[f"ZEROU_EJA_{ANO_FINAL}"].iloc[0],
            f"Pct_Pares_Zerou_EJA_{ANO_FINAL}": stat_pares[f"Pct_Zerou_EJA_{ANO_FINAL}"],
            f"Pct_Geral_Zerou_EJA_{ANO_FINAL}": stat_geral[f"Pct_Zerou_EJA_{ANO_FINAL}"],
            f"Delta_INSE_{ANO_BASE}_{ANO_FINAL}_SOMAR": stat_somar[k_d_inse],
            f"Delta_INSE_{ANO_BASE}_{ANO_FINAL}_Pares": stat_pares[k_d_inse],
            f"Delta_INSE_{ANO_BASE}_{ANO_FINAL}_Geral": stat_geral[k_d_inse],
        }
    )

resumo_grupos.append(
    resumir_grupo(df_nao_somar, "Amostra Geral (não-SOMAR)", "Amostra Geral")
)

df_master["PARES_QUE_INTEGRA"] = df_master["CO_ESCOLA"].map(
    lambda co: "; ".join(flags_por_escola[co]) if flags_por_escola[co] else ""
)
df_master["GRUPO_AMOSTRA"] = np.where(
    mask_somar_geral,
    "SOMAR",
    np.where(df_master["PARES_QUE_INTEGRA"] != "", "Par Filtrado", "Amostra Geral"),
)

cols_prioritarias = [
    c
    for c in [
        "CO_ESCOLA",
        col_nome,
        col_mun,
        "GRUPO_AMOSTRA",
        "PARES_QUE_INTEGRA",
        "PAR_CEL_ADELINO",
        "PAR_FRANCISCO_MENEZES",
        "PAR_MARIA_ANDRADE",
        f"INSE_VALOR_ABSOLUTO_{ANO_BASE}",
        f"INSE_VALOR_ABSOLUTO_{ANO_FINAL}",
        f"DELTA_INSE_{ANO_BASE}_{ANO_FINAL}",
        f"QT_MAT_MED_{ANO_BASE}",
        f"QT_MAT_MED_{ANO_FINAL}",
        f"QT_MAT_EJA_{ANO_BASE}",
        f"QT_MAT_EJA_{ANO_FINAL}",
        f"QT_MAT_TOTAL_{ANO_BASE}",
        f"QT_MAT_TOTAL_{ANO_FINAL}",
        f"RET_TOTAL_{ANO_BASE}_{ANO_FINAL}_PCT",
        f"ZEROU_EJA_{ANO_FINAL}",
    ]
    if c is not None and c in df_master.columns
]
cols_restantes = [c for c in df_master.columns if c not in cols_prioritarias]
df_master = df_master[cols_prioritarias + cols_restantes]

ordem_grupo = {"SOMAR": 0, "Par Filtrado": 1, "Amostra Geral": 2}
df_master["_ord"] = df_master["GRUPO_AMOSTRA"].map(ordem_grupo)
sort_cols = ["_ord", col_nome] if col_mun is None else ["_ord", col_mun, col_nome]
df_master = df_master.sort_values(by=sort_cols).drop(columns=["_ord"]).reset_index(drop=True)


# ==============================================================================
# 5. EXPORTAR EXCEL FORMATADO
# ==============================================================================
df_resumo_grupos = pd.DataFrame(resumo_grupos)
df_resumo_evo = pd.DataFrame(resumo_evo)

with pd.ExcelWriter(ARQUIVO_SAIDA_EXCEL, engine="openpyxl") as writer:
    df_resumo_grupos.to_excel(writer, sheet_name="Resumo_Grupos", index=False)
    df_resumo_evo.to_excel(writer, sheet_name="Resumo_Evo", index=False)
    df_master.to_excel(writer, sheet_name="Amostra_Geral", index=False)
    for nome_aba, df_det in abas_detalhe.items():
        df_det.to_excel(writer, sheet_name=nome_aba, index=False)

    estilizar_planilha(writer.book)

print(f"\nPlanilha salva com sucesso em: {ARQUIVO_SAIDA_EXCEL}")
print(f"\nResumo de retenção total (EM + EJA, {ANO_FINAL} vs. {ANO_BASE}):")
print(
    df_resumo_grupos[
        [
            "Grupo",
            f"N_Escolas_Pareadas_{ANO_BASE}_{ANO_FINAL}",
            f"Total_EM_EJA_{ANO_BASE}",
            f"Total_EM_EJA_{ANO_FINAL}",
            f"Retencao_Total_Agregada_{ANO_FINAL}_vs_{ANO_BASE}_PCT",
            f"Pct_Zerou_EJA_{ANO_FINAL}",
        ]
    ].to_string(index=False)
)


# ==============================================================================
# 6. GERAÇÃO DOS GRÁFICOS
# ==============================================================================
anos_plot = [
    a for a in ANOS
    if f"QT_MAT_TOTAL_{a}" in df_master.columns and df_master[f"QT_MAT_TOTAL_{a}"].notna().any()
]
if not anos_plot:
    anos_plot = [ANO_BASE, ANO_FINAL]

# ------------------------------------------------------------------------------
# GRÁFICO 1: BARRAS HORIZONTAIS — RETENÇÃO DE MATRÍCULAS TOTAIS
# ------------------------------------------------------------------------------
itens_g1 = []
for cfg in GRUPOS:
    sub_s = df_master[df_master["CO_ESCOLA"] == cfg["co_escola"]]
    sub_p = df_master[df_master[cfg["col_flag"]] == "Sim"].dropna(
        subset=[f"QT_MAT_TOTAL_{ANO_BASE}", f"QT_MAT_TOTAL_{ANO_FINAL}"]
    )

    t0_s, t1_s = sub_s[f"QT_MAT_TOTAL_{ANO_BASE}"].sum(), sub_s[f"QT_MAT_TOTAL_{ANO_FINAL}"].sum()
    t0_p, t1_p = sub_p[f"QT_MAT_TOTAL_{ANO_BASE}"].sum(), sub_p[f"QT_MAT_TOTAL_{ANO_FINAL}"].sum()

    itens_g1.append({
        "label": f"{cfg['tag']} (SOMAR)",
        "ret": (t1_s / t0_s) * 100.0 if t0_s else np.nan,
        "var": ((t1_s - t0_s) / t0_s) * 100.0 if t0_s else np.nan,
        "detalhe": f"{int(round(t0_s))} → {int(round(t1_s))}",
        "cor": "#d62728",
        "destaque": True,
    })
    itens_g1.append({
        "label": f"Pares — {cfg['tag']} (n={len(sub_p)})",
        "ret": (t1_p / t0_p) * 100.0 if t0_p else np.nan,
        "var": ((t1_p - t0_p) / t0_p) * 100.0 if t0_p else np.nan,
        "detalhe": "agregado",
        "cor": cfg["cor_pares"],
        "destaque": False,
    })

sub_g = df_nao_somar.dropna(subset=[f"QT_MAT_TOTAL_{ANO_BASE}", f"QT_MAT_TOTAL_{ANO_FINAL}"])
t0_g, t1_g = sub_g[f"QT_MAT_TOTAL_{ANO_BASE}"].sum(), sub_g[f"QT_MAT_TOTAL_{ANO_FINAL}"].sum()
itens_g1.append({
    "label": f"Amostra Geral não-SOMAR (n={len(sub_g)})",
    "ret": (t1_g / t0_g) * 100.0 if t0_g else np.nan,
    "var": ((t1_g - t0_g) / t0_g) * 100.0 if t0_g else np.nan,
    "detalhe": "agregado",
    "cor": "#616161",
    "destaque": False,
})

fig, ax = plt.subplots(figsize=(10.5, 5.6), dpi=180)
y_pos = np.arange(len(itens_g1))
ax.barh(
    y_pos,
    [x["ret"] for x in itens_g1],
    color=[x["cor"] for x in itens_g1],
    alpha=0.88,
    edgecolor=["#660000" if x["destaque"] else "none" for x in itens_g1],
    linewidth=1.2,
    height=0.62,
)
ax.axvline(100, color="#333333", linestyle="--", linewidth=1.2, alpha=0.8)
ax.text(
    100.8,
    len(itens_g1) - 0.55,
    f"100% (nível de {ANO_BASE})",
    fontsize=8.5,
    color="#444444",
    fontstyle="italic",
    va="bottom",
)

for i, item in enumerate(itens_g1):
    if pd.isna(item["ret"]):
        continue
    txt = f" {item['ret']:.1f}%  ({item['var']:+.1f}%)"
    if item["destaque"]:
        txt += f"  [{item['detalhe']} alunos]"
    ax.text(
        item["ret"] + 0.8,
        i,
        txt,
        va="center",
        ha="left",
        fontsize=9,
        fontweight="bold" if item["destaque"] else "normal",
        color="#7f0000" if item["destaque"] else "#222222",
    )

ax.set_yticks(y_pos)
ax.set_yticklabels([x["label"] for x in itens_g1], fontsize=9.5)
for tick, item in zip(ax.get_yticklabels(), itens_g1):
    if item["destaque"]:
        tick.set_fontweight("bold")
        tick.set_color("#990000")

ax.invert_yaxis()
ax.set_xlim(0, 140)
ax.set_xlabel(
    f"Matrículas totais (EM + EJA) em {ANO_FINAL} como % de {ANO_BASE}",
    fontsize=10.5,
    fontweight="bold",
)
ax.set_title(
    f"Retenção de Matrículas Totais (EM + EJA) — {ANO_FINAL} vs. {ANO_BASE}\n"
    "Escolas SOMAR vs. Pares Filtrados e Amostra Geral",
    fontsize=12,
    fontweight="bold",
    pad=12,
)
ax.grid(True, axis="x", alpha=0.25)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
plt.savefig(GRAFICO_01_RETENCAO, dpi=180, bbox_inches="tight")
plt.close(fig)
print(f"Gráfico salvo: {GRAFICO_01_RETENCAO}")

# ------------------------------------------------------------------------------
# GRÁFICO 2: BARRAS EMPILHADAS — COMPOSIÇÃO EM REGULAR vs. EJA NAS 3 SOMAR
# ------------------------------------------------------------------------------
fig, axes = plt.subplots(1, 3, figsize=(15.5, 5.2), dpi=180, sharey=True)
x_pos = np.arange(len(anos_plot))
ymax_global = max(
    float(
        df_master.loc[
            df_master["CO_ESCOLA"] == g["co_escola"],
            [f"QT_MAT_TOTAL_{a}" for a in anos_plot],
        ].max().max()
    )
    for g in GRUPOS
)
ymax_global = max(ymax_global, 100.0)

for ax, cfg in zip(axes, GRUPOS):
    ref = df_master[df_master["CO_ESCOLA"] == cfg["co_escola"]].iloc[0]
    meds = [0.0 if pd.isna(ref[f"QT_MAT_MED_{a}"]) else float(ref[f"QT_MAT_MED_{a}"]) for a in anos_plot]
    ejas = [0.0 if pd.isna(ref[f"QT_MAT_EJA_{a}"]) else float(ref[f"QT_MAT_EJA_{a}"]) for a in anos_plot]
    tots = [m + e for m, e in zip(meds, ejas)]

    ax.bar(
        x_pos, meds, width=0.52, color="#1f77b4", edgecolor="#0d3b66",
        alpha=0.9, label="Ensino Médio Regular"
    )
    for i, (m_val, e_val) in enumerate(zip(meds, ejas)):
        if e_val > 0:
            ax.bar(
                i, e_val, bottom=m_val, width=0.52,
                color="#f2a900", edgecolor="#8a5a00", alpha=0.9,
                label="EJA" if i == 0 else None,
            )

    for i, (m_val, e_val, t_val) in enumerate(zip(meds, ejas, tots)):
        if m_val > 0:
            ax.text(
                i, m_val / 2, f"{int(round(m_val))}",
                ha="center", va="center", color="white", fontsize=9, fontweight="bold"
            )
        if e_val >= 35:
            ax.text(
                i, m_val + e_val / 2, f"{int(round(e_val))}",
                ha="center", va="center", color="#3d2600", fontsize=8.5, fontweight="bold"
            )
        elif e_val > 0:
            ax.text(
                i, m_val + e_val / 2, f"{int(round(e_val))}",
                ha="center", va="center", color="#3d2600", fontsize=7.5, fontweight="bold"
            )
        ax.text(
            i, t_val + ymax_global * 0.02, f"Total: {int(round(t_val))}",
            ha="center", va="bottom", color="#111111", fontsize=9, fontweight="bold"
        )
        if e_val == 0 and anos_plot[i] >= 2023:
            ax.text(
                i, t_val + ymax_global * 0.07, "EJA = 0",
                ha="center", va="bottom", color="#b71c1c", fontsize=8, fontweight="bold"
            )

    var_tot = ((tots[-1] - tots[0]) / tots[0] * 100) if tots[0] else 0.0
    if 2021 in anos_plot and 2023 in anos_plot:
        pos_2022 = anos_plot.index(2021) + 0.5
        ax.axvline(pos_2022, color="#555555", linestyle=":", linewidth=1.2, alpha=0.85)
        ax.text(
            pos_2022 + 0.05, ymax_global * 1.13, "Início SOMAR\n(2022) →",
            fontsize=7.8, color="#555555", fontstyle="italic", va="top"
        )

    ax.set_xticks(x_pos)
    ax.set_xticklabels([str(a) for a in anos_plot], fontsize=9.5, fontweight="bold")
    ax.set_title(
        f"{cfg['tag']}\n(Total {str(ANO_BASE)[-2:]}→{str(ANO_FINAL)[-2:]}: {var_tot:+.1f}%)",
        fontsize=11,
        fontweight="bold",
        pad=10,
    )
    ax.set_ylim(0, ymax_global * 1.22)
    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

axes[0].set_ylabel("Número de Matrículas (alunos)", fontsize=10.5, fontweight="bold")
handles, labels = axes[0].get_legend_handles_labels()
fig.legend(
    handles, labels, loc="lower center", ncol=2,
    fontsize=10, frameon=True, bbox_to_anchor=(0.5, -0.02)
)
fig.suptitle(
    "Evolução da Composição de Matrículas (EM Regular vs. EJA) — Escolas SOMAR",
    fontsize=13,
    fontweight="bold",
    y=0.99,
)
plt.tight_layout(rect=[0, 0.06, 1, 0.93])
plt.savefig(GRAFICO_02_COMPOSICAO, dpi=180, bbox_inches="tight")
plt.close(fig)
print(f"Gráfico salvo: {GRAFICO_02_COMPOSICAO}")

# ------------------------------------------------------------------------------
# GRÁFICO 3: TRAJETÓRIA EM ÍNDICE — SOMAR vs. PARES vs. GERAL
# ------------------------------------------------------------------------------
fig, axes = plt.subplots(1, 3, figsize=(15.5, 5.2), dpi=180, sharey=True)

y_geral_idx = []
for a in anos_plot:
    sub_a = df_nao_somar.dropna(subset=[f"QT_MAT_TOTAL_{ANO_BASE}", f"QT_MAT_TOTAL_{a}"])
    den_g = sub_a[f"QT_MAT_TOTAL_{ANO_BASE}"].sum()
    y_geral_idx.append((sub_a[f"QT_MAT_TOTAL_{a}"].sum() / den_g) * 100.0 if den_g else np.nan)

for ax, cfg in zip(axes, GRUPOS):
    ref = df_master[df_master["CO_ESCOLA"] == cfg["co_escola"]].iloc[0]
    pares_df = df_master[df_master[cfg["col_flag"]] == "Sim"]

    for _, row in pares_df.iterrows():
        base_r = row[f"QT_MAT_TOTAL_{ANO_BASE}"]
        if pd.notna(base_r) and base_r > 0:
            vals = [
                (row[f"QT_MAT_TOTAL_{a}"] / base_r) * 100.0
                if pd.notna(row[f"QT_MAT_TOTAL_{a}"])
                else np.nan
                for a in anos_plot
            ]
            ax.plot(
                anos_plot, vals, color=cfg["cor_pares"], alpha=0.18,
                linewidth=1.0, marker="o", markersize=3, zorder=2
            )

    y_pares_idx = []
    for a in anos_plot:
        sub_p = pares_df.dropna(subset=[f"QT_MAT_TOTAL_{ANO_BASE}", f"QT_MAT_TOTAL_{a}"])
        den_p = sub_p[f"QT_MAT_TOTAL_{ANO_BASE}"].sum()
        y_pares_idx.append((sub_p[f"QT_MAT_TOTAL_{a}"].sum() / den_p) * 100.0 if den_p else np.nan)

    base_s = ref[f"QT_MAT_TOTAL_{ANO_BASE}"]
    y_somar_idx = [
        (ref[f"QT_MAT_TOTAL_{a}"] / base_s) * 100.0
        if (pd.notna(base_s) and base_s > 0 and pd.notna(ref[f"QT_MAT_TOTAL_{a}"]))
        else np.nan
        for a in anos_plot
    ]

    ax.axhline(100, color="#999999", linestyle="-", linewidth=0.8, alpha=0.5, zorder=1)
    ax.plot(
        anos_plot, y_geral_idx, color="#616161", linewidth=1.8, linestyle=":",
        marker="^", markersize=5, alpha=0.85, label="Amostra geral não-SOMAR", zorder=3
    )
    ax.plot(
        anos_plot, y_pares_idx, color=cfg["cor_pares"], linewidth=2.5, linestyle="--",
        marker="s", markersize=6.8, label=f"Pares filtrados (n={len(pares_df)})", zorder=4
    )
    ax.plot(
        anos_plot, y_somar_idx, color="#d62728", linewidth=2.8, marker="o", markersize=8,
        markeredgecolor="black", markeredgewidth=0.8, label=f"{cfg['tag']} (SOMAR)", zorder=6
    )

    for a, vs, vp in zip(anos_plot, y_somar_idx, y_pares_idx):
        if a == ANO_BASE:
            continue
        if pd.notna(vs):
            ax.annotate(
                f"{vs:.1f}", (a, vs), textcoords="offset points",
                xytext=(0, -15 if (pd.isna(vp) or vs < vp) else 9),
                ha="center", fontsize=8.2, fontweight="bold", color="#990000", zorder=7
            )
        if pd.notna(vp):
            ax.annotate(
                f"{vp:.1f}", (a, vp), textcoords="offset points",
                xytext=(0, 9 if (pd.isna(vs) or vp >= vs) else -15),
                ha="center", fontsize=8.2, fontweight="bold", color=cfg["cor_pares"], zorder=7
            )

    ax.axvline(2022, color="#555555", linestyle=":", linewidth=1.2, alpha=0.85)
    ax.text(
        2022.07, 47, "Início SOMAR\n(2022) →",
        fontsize=7.8, color="#555555", fontstyle="italic", va="bottom"
    )

    ax.set_xticks(anos_plot)
    ax.set_xticklabels([str(a) for a in anos_plot], fontsize=9.5, fontweight="bold")
    ax.set_title(cfg["tag"], fontsize=11.5, fontweight="bold", pad=8)
    ax.set_ylim(44, 142)
    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", fontsize=8, frameon=True, framealpha=0.92)

axes[0].set_ylabel(f"Índice de Matrículas Totais ({ANO_BASE} = 100)", fontsize=10.5, fontweight="bold")
fig.suptitle(
    f"Trajetória das Matrículas Totais (EM + EJA) — Índice Base {ANO_BASE} = 100",
    fontsize=13,
    fontweight="bold",
    y=0.99,
)
plt.tight_layout(rect=[0, 0, 1, 0.94])
plt.savefig(GRAFICO_03_TRAJETORIA, dpi=180, bbox_inches="tight")
plt.close(fig)
print(f"Gráfico salvo: {GRAFICO_03_TRAJETORIA}")

print("Todos os 3 gráficos gerados com sucesso!")
from pathlib import Path
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import shutil
import subprocess
import zipfile
from pathlib import Path

# ==============================================================================
# 1. CONFIGURAÇÕES E CAMINHOS DO PROJETO
# ==============================================================================
PASTA_SCRIPT = Path(__file__).resolve().parent
PASTA_RAIZ = PASTA_SCRIPT.parent
PASTA_DADOS_BRUTOS = PASTA_RAIZ / "dados-brutos"
PASTA_DADOS_PROCESSADOS = PASTA_RAIZ / "dados-processados"
PASTA_FIGURAS = PASTA_RAIZ / "figuras"

PASTA_DADOS_PROCESSADOS.mkdir(parents=True, exist_ok=True)
PASTA_FIGURAS.mkdir(parents=True, exist_ok=True)

ARQUIVO_BASE_GERAL = "etapa2_INSExCENSO.xlsx"
ARQUIVO_IDEB = "divulgacao_ensino_medio_escolas_2025.xlsx"
URL_IDEB = "https://download.inep.gov.br/ideb/resultados/divulgacao_ensino_medio_escolas_2025.zip"
PASTA_IDEB = PASTA_DADOS_BRUTOS / "ideb"  # <-- ajuste o nome exato, se necessário
ARQUIVO_SAIDA_EXCEL = PASTA_DADOS_PROCESSADOS / "etapa5_comparacao_ideb.xlsx"
GRAFICO_SAIDA_DECOMP = PASTA_FIGURAS / "etapa5_decomposicao_ideb_2023_2025.png"

# Critérios de pareamento (alinhados aos scripts 03 e 04)
APENAS_COM_EM_2019 = True   # True -> mantém apenas escolas com QT_MAT_MED > 0 em 2019
DELTA_INSE_MAX = 0.05       # |Δ INSE| < 0,05
TOL_TAMANHO_PCT = 0.50      # ±50% de QT_MAT_MED em relação à escola focal

# Opções de cálculo e visualização
CRESCIMENTO_PAREADO = True  # True -> média dos deltas individuais de quem tem nota nos 2 anos
MOSTRAR_MEDIA_GERAL = True  # True -> adiciona linha cinza pontilhada da amostra geral no gráfico

# Anos lidos da planilha do IDEB (inclui 2017 para deltas/janelas pré-2019, se existir na base)
ANOS_LEITURA_IDEB = [2017, 2019, 2021, 2023, 2025]
# Anos exibidos nos gráficos de trajetória (ano-base 2019 em diante)
ANOS_GRAFICO = [2019, 2021, 2023, 2025]

GRUPOS = [
    {
        "co_escola": 31010359,
        "nome_curto": "EE Cel. Adelino Castelo Branco",
        "tag": "Cel. Adelino",
        "col_flag": "PAR_CEL_ADELINO",
        "aba": "Cel_Adelino",
        "cor_pares": "#2ca02c",
        "grafico_ideb": "etapa5_ideb_01_cel_adelino.png",
        "grafico_componentes": "etapa5_saeb_aprov_01_cel_adelino.png",
    },
    {
        "co_escola": 31001881,
        "nome_curto": "EE Francisco Menezes Filho",
        "tag": "Francisco Menezes",
        "col_flag": "PAR_FRANCISCO_MENEZES",
        "aba": "Francisco_Menezes",
        "cor_pares": "#7e57c2",
        "grafico_ideb": "etapa5_ideb_02_francisco_menezes.png",
        "grafico_componentes": "etapa5_saeb_aprov_02_francisco_menezes.png",
    },
    {
        "co_escola": 31253413,
        "nome_curto": "EE Maria Andrade Resende",
        "tag": "Maria Andrade",
        "col_flag": "PAR_MARIA_ANDRADE",
        "aba": "Maria_Andrade",
        "cor_pares": "#ff7f0e",
        "grafico_ideb": "etapa5_ideb_03_maria_andrade.png",
        "grafico_componentes": "etapa5_saeb_aprov_03_maria_andrade.png",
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
            str(p.relative_to(PASTA_RAIZ)) for p in pasta.glob(padrao)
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


def para_numero(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str)
        .str.strip()
        .str.replace(",", ".", regex=False)
        .replace({"-": np.nan, "ND": np.nan, "": np.nan, "nan": np.nan, "None": np.nan}),
        errors="coerce",
    )


def limpar_codigo_escola(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
        errors="coerce",
    )


def calcular_delta_grupo(df_sub: pd.DataFrame, a0: int, a1: int) -> tuple[float, int]:
    col_d = f"DELTA_IDEB_{a0}_{a1}"
    if CRESCIMENTO_PAREADO:
        val = df_sub[col_d].mean()
        n = int(df_sub[col_d].notna().sum())
    else:
        c0, c1 = f"VL_OBSERVADO_{a0}", f"VL_OBSERVADO_{a1}"
        val = df_sub[c1].mean() - df_sub[c0].mean()
        n = min(int(df_sub[c0].notna().sum()), int(df_sub[c1].notna().sum()))
    return val, n

def garantir_planilha_ideb(
    url: str = URL_IDEB,
    pasta_destino: Path = PASTA_IDEB,
    nome_esperado: str = ARQUIVO_IDEB,
) -> Path:
    pasta_destino.mkdir(parents=True, exist_ok=True)

    # 1. Se a planilha já estiver extraída, reutiliza sem baixar novamente
    ja_existe = next(pasta_destino.rglob(nome_esperado), None)
    if ja_existe is not None:
        return ja_existe

    caminho_zip = pasta_destino / Path(url).name

    # 2. Baixa o .zip com curl.exe (evita o alias do PowerShell e trata SSL do gov.br)
    if not caminho_zip.exists() or caminho_zip.stat().st_size == 0:
        curl_bin = shutil.which("curl.exe") or shutil.which("curl")
        if curl_bin is None:
            raise RuntimeError("Executável 'curl' não encontrado no PATH.")

        print(f"Baixando IDEB via curl para {caminho_zip}...")
        cmd_base = [
            curl_bin,
            "-fL",
            "--retry", "3",
            "--ssl-no-revoke",
            "-A", "Mozilla/5.0",
            "-o", str(caminho_zip),
            url,
        ]
        res = subprocess.run(cmd_base, capture_output=True, text=True)
        if res.returncode != 0:
            print("Aviso: falha na validação SSL do INEP; tentando novamente com -k...")
            cmd_insecure = cmd_base[:2] + ["-k"] + cmd_base[2:]
            res = subprocess.run(cmd_insecure, capture_output=True, text=True)
            if res.returncode != 0:
                if caminho_zip.exists():
                    caminho_zip.unlink()
                raise RuntimeError(f"Erro ao baixar IDEB via curl:\n{res.stderr}")

    # 3. Extrai o .zip em dados-brutos/ideb/
    print(f"Extraindo {caminho_zip.name}...")
    with zipfile.ZipFile(caminho_zip, "r") as zf:
        zf.extractall(pasta_destino)

    # 4. Localiza a planilha extraída (mesmo se o .zip criar subpasta ou variar o nome)
    planilha = next(pasta_destino.rglob(nome_esperado), None)
    if planilha is None:
        planilhas = sorted(
            p for p in pasta_destino.rglob("*.xls*") if not p.name.startswith("~$")
        )
        if len(planilhas) == 1:
            planilha = planilhas[0]
        else:
            encontradas = [str(p.relative_to(pasta_destino)) for p in planilhas]
            raise FileNotFoundError(
                f"'{nome_esperado}' não encontrado após extrair {caminho_zip.name}. "
                f"Planilhas no zip: {encontradas}"
            )

    return planilha

# ==============================================================================
# 3. CARREGAR AMOSTRA GERAL (BASELINE 2019) E BASE DO IDEB
# ==============================================================================
caminho_geral = localizar_arquivo(
    ARQUIVO_BASE_GERAL,
    pastas=[PASTA_DADOS_PROCESSADOS],
)
caminho_ideb = garantir_planilha_ideb()
print("Lendo base geral:", caminho_geral)
print("Lendo IDEB:", caminho_ideb)

df_geral = pd.read_excel(caminho_geral)
df_geral.columns = df_geral.columns.astype(str).str.strip().str.upper()

# Normaliza coluna de código da escola
col_id = "CO_ESCOLA" if "CO_ESCOLA" in df_geral.columns else "CO_ENTIDADE"
df_geral["CO_ESCOLA"] = limpar_codigo_escola(df_geral[col_id])
df_geral = df_geral.dropna(subset=["CO_ESCOLA"]).copy()
df_geral["CO_ESCOLA"] = df_geral["CO_ESCOLA"].astype(int)

# Filtra baseline 2019 (1 linha por escola)
df_2019 = df_geral[df_geral["ANO"] == 2019].copy()
df_2019["QT_MAT_MED"] = pd.to_numeric(df_2019["QT_MAT_MED"], errors="coerce")
df_2019["INSE_VALOR_ABSOLUTO"] = pd.to_numeric(
    df_2019["INSE_VALOR_ABSOLUTO"], errors="coerce"
)

if APENAS_COM_EM_2019:
    df_2019 = df_2019[df_2019["QT_MAT_MED"] > 0].copy()

df_2019 = df_2019.drop_duplicates(subset=["CO_ESCOLA"]).reset_index(drop=True)

# Carrega planilha do IDEB (cabeçalho técnico na linha 10 -> header=9)
df_ideb = pd.read_excel(caminho_ideb, sheet_name=0, header=9)
df_ideb.columns = df_ideb.columns.astype(str).str.strip().str.upper()
df_ideb["ID_ESCOLA"] = limpar_codigo_escola(df_ideb["ID_ESCOLA"])
df_ideb = df_ideb.dropna(subset=["ID_ESCOLA"]).copy()
df_ideb["ID_ESCOLA"] = df_ideb["ID_ESCOLA"].astype(int)

anos_leitura_disp = [a for a in ANOS_LEITURA_IDEB if f"VL_OBSERVADO_{a}" in df_ideb.columns]
anos_grafico_disp = [a for a in ANOS_GRAFICO if a in anos_leitura_disp]

prefixos = [
    "VL_OBSERVADO",
    "VL_NOTA_MEDIA",
    "VL_INDICADOR_REND",
    "VL_NOTA_MATEMATICA",
    "VL_NOTA_PORTUGUES",
]
cols_metricas = [
    f"{p}_{a}"
    for p in prefixos
    for a in anos_leitura_disp
    if f"{p}_{a}" in df_ideb.columns
]
for col in cols_metricas:
    df_ideb[col] = para_numero(df_ideb[col])

df_ideb = df_ideb[["ID_ESCOLA"] + cols_metricas].drop_duplicates(subset=["ID_ESCOLA"])

# Cruzamento da amostra geral completa com o IDEB
df_master = df_2019.merge(
    df_ideb, left_on="CO_ESCOLA", right_on="ID_ESCOLA", how="left"
).drop(columns=["ID_ESCOLA"])

# Deltas individuais do IDEB por escola
pares_anos = [(2017, 2019), (2019, 2023), (2019, 2025)]
for a0, a1 in pares_anos:
    c0, c1 = f"VL_OBSERVADO_{a0}", f"VL_OBSERVADO_{a1}"
    if c0 in df_master.columns and c1 in df_master.columns:
        df_master[f"DELTA_IDEB_{a0}_{a1}"] = (df_master[c1] - df_master[c0]).round(2)

# Decomposição individual do IDEB por escola: Δ(N*P) = P_medio * ΔN + N_medio * ΔP
JANELAS_DECOMP = [(2017, 2025), (2019, 2025), (2023, 2025)]
for a0, a1 in JANELAS_DECOMP:
    n0_col, n1_col = f"VL_NOTA_MEDIA_{a0}", f"VL_NOTA_MEDIA_{a1}"
    p0_col, p1_col = f"VL_INDICADOR_REND_{a0}", f"VL_INDICADOR_REND_{a1}"
    if not all(c in df_master.columns for c in [n0_col, n1_col, p0_col, p1_col]):
        continue

    n0, n1 = df_master[n0_col], df_master[n1_col]
    p0, p1 = df_master[p0_col], df_master[p1_col]

    d_n = n1 - n0
    d_p = p1 - p0
    efeito_n = ((p0 + p1) / 2.0) * d_n
    efeito_p = ((n0 + n1) / 2.0) * d_p
    d_ideb_exato = efeito_n + efeito_p

    df_master[f"DELTA_NOTA_{a0}_{a1}"] = d_n.round(3)
    df_master[f"DELTA_APROV_PP_{a0}_{a1}"] = (d_p * 100).round(2)
    df_master[f"EFEITO_NOTA_{a0}_{a1}"] = efeito_n.round(3)
    df_master[f"EFEITO_APROV_{a0}_{a1}"] = efeito_p.round(3)
    df_master[f"PCT_APROV_{a0}_{a1}"] = np.where(
        d_ideb_exato.abs() > 1e-6, (efeito_p / d_ideb_exato * 100).round(1), np.nan
    )


# ==============================================================================
# 4. APLICAR FILTRO DE PAREAMENTO, MARCAR AMOSTRA E GERAR GRÁFICOS DO IDEB
# ==============================================================================
codigos_somar = {g["co_escola"] for g in GRUPOS}
mask_somar_geral = df_master["CO_ESCOLA"].isin(codigos_somar)

# Base de referência da Amostra Geral (todas as não-SOMAR)
df_nao_somar = df_master[~mask_somar_geral]
y_geral_media = [df_nao_somar[f"VL_OBSERVADO_{a}"].mean() for a in anos_grafico_disp]

# Marcações na tabela geral
df_master["EH_SOMAR_GERAL"] = np.where(mask_somar_geral, "Sim", "Não")
flags_por_escola = {co: [] for co in df_master["CO_ESCOLA"]}

resumo_linhas = []
abas_detalhe = {}

for cfg in GRUPOS:
    co_ref = cfg["co_escola"]
    focal_rows = df_master[df_master["CO_ESCOLA"] == co_ref]
    if focal_rows.empty:
        raise ValueError(
            f"Escola SOMAR {co_ref} ({cfg['nome_curto']}) não encontrada na base de 2019."
        )

    ref = focal_rows.iloc[0]
    inse_ref = ref["INSE_VALOR_ABSOLUTO"]
    mat_ref = ref["QT_MAT_MED"]

    # Calcula deltas de pareamento para toda a amostra em relação à focal
    delta_inse = (df_master["INSE_VALOR_ABSOLUTO"] - inse_ref).abs().round(2)
    delta_mat_pct = ((df_master["QT_MAT_MED"] - mat_ref).abs() / mat_ref).round(4)

    mask_focal = df_master["CO_ESCOLA"] == co_ref
    mask_pares = (
        (~mask_somar_geral)
        & (delta_inse < DELTA_INSE_MAX)
        & (delta_mat_pct <= TOL_TAMANHO_PCT)
    )

    # Coluna de destaque na Amostra Geral
    df_master[cfg["col_flag"]] = np.where(
        mask_focal, "SOMAR (Focal)", np.where(mask_pares, "Sim", "Não")
    )
    for co_par in df_master.loc[mask_pares, "CO_ESCOLA"]:
        flags_por_escola[co_par].append(cfg["tag"])

    # Monta aba individual (focal + pares filtrados) com deltas de pareamento
    df_sub = df_master[mask_focal | mask_pares].copy()
    df_sub["EH_SOMAR"] = np.where(df_sub["CO_ESCOLA"] == co_ref, "Sim", "Não")
    df_sub["DELTA_INSE"] = delta_inse[mask_focal | mask_pares]
    df_sub["DELTA_MAT_MED_PCT"] = delta_mat_pct[mask_focal | mask_pares]
    df_sub = df_sub.sort_values(
        by=["EH_SOMAR", "DELTA_INSE", "DELTA_MAT_MED_PCT"],
        ascending=[False, True, True],
    ).reset_index(drop=True)
    abas_detalhe[cfg["aba"]] = df_sub

    # Estatísticas para Resumo_Evo e gráfico
    pares_df = df_master[mask_pares]
    linha = {
        "Escola_SOMAR": cfg["nome_curto"],
        "N_Pares_Filtro": int(mask_pares.sum()),
        "N_Amostra_Geral_NaoSOMAR": int(len(df_nao_somar)),
    }

    y_somar, y_pares, n_validos = [], [], []
    for a in anos_grafico_disp:
        col = f"VL_OBSERVADO_{a}"
        v_somar = ref[col]
        v_pares = pares_df[col].mean()
        v_geral = df_nao_somar[col].mean()
        n_val = int(pares_df[col].notna().sum())

        linha[f"IDEB_{a}_SOMAR"] = round(v_somar, 2) if pd.notna(v_somar) else np.nan
        linha[f"IDEB_{a}_Pares"] = round(v_pares, 2) if pd.notna(v_pares) else np.nan
        linha[f"IDEB_{a}_Geral"] = round(v_geral, 2) if pd.notna(v_geral) else np.nan
        linha[f"N_Pares_{a}"] = n_val

        y_somar.append(v_somar)
        y_pares.append(v_pares)
        n_validos.append(n_val)

    for a0, a1 in pares_anos:
        col_d = f"DELTA_IDEB_{a0}_{a1}"
        if col_d not in df_master.columns:
            continue

        d_somar = ref[col_d]
        d_pares, n_evo = calcular_delta_grupo(pares_df, a0, a1)
        d_geral, _ = calcular_delta_grupo(df_nao_somar, a0, a1)

        evo_pares = d_somar - d_pares if (pd.notna(d_somar) and pd.notna(d_pares)) else np.nan
        evo_geral = d_somar - d_geral if (pd.notna(d_somar) and pd.notna(d_geral)) else np.nan

        linha[f"Delta_{a0}_{a1}_SOMAR"] = round(d_somar, 2) if pd.notna(d_somar) else np.nan
        linha[f"Delta_{a0}_{a1}_Pares"] = round(d_pares, 2) if pd.notna(d_pares) else np.nan
        linha[f"Delta_{a0}_{a1}_Geral"] = round(d_geral, 2) if pd.notna(d_geral) else np.nan
        linha[f"Evo_vs_Pares_{a0}_{a1}"] = round(evo_pares, 2) if pd.notna(evo_pares) else np.nan
        linha[f"Evo_vs_Geral_{a0}_{a1}"] = round(evo_geral, 2) if pd.notna(evo_geral) else np.nan
        linha[f"N_Pares_Evo_{a0}_{a1}"] = n_evo

    resumo_linhas.append(linha)

    # --------------------------------------------------------------------------
    # GRÁFICO DE TRAJETÓRIA DO IDEB (SOMAR vs. PARES vs. AMOSTRA GERAL)
    # --------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(10, 6), dpi=200)

    # 1) Linhas individuais dos pares ao fundo
    for _, row in pares_df.iterrows():
        vals = [row[f"VL_OBSERVADO_{a}"] for a in anos_grafico_disp]
        ax.plot(
            anos_grafico_disp,
            vals,
            color=cfg["cor_pares"],
            alpha=0.22,
            linewidth=1.1,
            marker="o",
            markersize=3.5,
            zorder=2,
        )

    # 2) Média da amostra geral (referência ampla)
    if MOSTRAR_MEDIA_GERAL:
        ax.plot(
            anos_grafico_disp,
            y_geral_media,
            color="#616161",
            linewidth=1.8,
            linestyle=":",
            marker="^",
            markersize=5.5,
            alpha=0.85,
            label=f"Média da amostra geral não-SOMAR (n = {len(df_nao_somar)})",
            zorder=3,
        )

    # 3) Média dos pares filtrados
    ax.plot(
        anos_grafico_disp,
        y_pares,
        color=cfg["cor_pares"],
        linewidth=2.6,
        linestyle="--",
        marker="s",
        markersize=7.5,
        label=f"Média dos pares filtrados — |Δ INSE| < 0,05 e ±50% (n = {len(pares_df)})",
        zorder=4,
    )

    # 4) Escola SOMAR focal
    ax.plot(
        anos_grafico_disp,
        y_somar,
        color="#d62728",
        linewidth=3.0,
        marker="o",
        markersize=8.5,
        markeredgecolor="black",
        markeredgewidth=0.9,
        label=f"{cfg['nome_curto']} (SOMAR)",
        zorder=6,
    )

    # Rótulos de valor nos pontos SOMAR e Média dos Pares
    for a, vs, vp in zip(anos_grafico_disp, y_somar, y_pares):
        if pd.notna(vs):
            ax.annotate(
                f"{vs:.1f}",
                (a, vs),
                textcoords="offset points",
                xytext=(0, 9),
                ha="center",
                fontsize=9,
                fontweight="bold",
                color="#990000",
                zorder=7,
            )
        if pd.notna(vp):
            offset_y = -15 if (pd.notna(vs) and vp <= vs) else 9
            ax.annotate(
                f"{vp:.1f}",
                (a, vp),
                textcoords="offset points",
                xytext=(0, offset_y),
                ha="center",
                fontsize=8.5,
                fontweight="bold",
                color=cfg["cor_pares"],
                zorder=7,
            )

    y_lo, y_hi = ax.get_ylim()
    y_lo_pad = max(0, y_lo - 0.35)
    y_hi_pad = y_hi + 0.45
    ax.set_ylim(y_lo_pad, y_hi_pad)

    ax.axvline(2022, color="#555555", linestyle=":", linewidth=1.3, alpha=0.8)
    ax.text(
        2022.08,
        y_lo_pad + 0.15,
        "Início SOMAR →",
        fontsize=8.5,
        color="#555555",
        fontstyle="italic",
        va="bottom",
    )

    ax.set_xticks(anos_grafico_disp)
    ax.set_xticklabels(
        [f"{a}\n(n={n})" for a, n in zip(anos_grafico_disp, n_validos)], fontsize=9.5
    )
    ax.set_ylabel("IDEB Observado (Ensino Médio)", fontsize=11, fontweight="bold")
    ax.set_xlabel("Ano (n = nº de pares filtrados com IDEB divulgado)", fontsize=10, fontweight="bold")
    ax.set_title(
        f"Trajetória do IDEB — {cfg['nome_curto']} vs. Pares",
        fontsize=12,
        fontweight="bold",
        pad=12,
    )

    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", fontsize=8.8, frameon=True, framealpha=0.94)

    caminho_png = PASTA_FIGURAS / cfg["grafico_ideb"]
    plt.tight_layout()
    plt.savefig(caminho_png, dpi=200)
    plt.close(fig)
    print(f"Gráfico salvo: {caminho_png}")


# ==============================================================================
# 4B. RESUMO E GRÁFICO DA DECOMPOSIÇÃO DO IDEB (SAEB vs. APROVAÇÃO)
# ==============================================================================
linhas_decomp = []
for a0, a1 in JANELAS_DECOMP:
    en_col = f"EFEITO_NOTA_{a0}_{a1}"
    ep_col = f"EFEITO_APROV_{a0}_{a1}"
    dp_col = f"DELTA_APROV_PP_{a0}_{a1}"
    dn_col = f"DELTA_NOTA_{a0}_{a1}"
    if en_col not in df_master.columns:
        continue

    def resumir_sub(sub_df: pd.DataFrame, nome_grupo: str, tipo: str) -> dict:
        valid = sub_df.dropna(subset=[en_col, ep_col])
        en = valid[en_col].mean()
        ep = valid[ep_col].mean()
        tot = en + ep
        pct_n = (en / tot * 100) if (pd.notna(tot) and abs(tot) > 1e-6) else np.nan
        pct_p = (ep / tot * 100) if (pd.notna(tot) and abs(tot) > 1e-6) else np.nan
        return {
            "Janela": f"{a0}→{a1}",
            "Grupo": nome_grupo,
            "Tipo": tipo,
            "N_IDEB_Valido": len(valid),
            "Delta_IDEB_Exato": round(tot, 2) if pd.notna(tot) else np.nan,
            "Efeito_Nota_pts": round(en, 2) if pd.notna(en) else np.nan,
            "Efeito_Aprov_pts": round(ep, 2) if pd.notna(ep) else np.nan,
            "Pct_Nota": round(pct_n, 1) if pd.notna(pct_n) else np.nan,
            "Pct_Aprov": round(pct_p, 1) if pd.notna(pct_p) else np.nan,
            "Delta_Nota_SAEB": round(valid[dn_col].mean(), 2) if len(valid) else np.nan,
            "Delta_Aprov_pp": round(sub_df[dp_col].mean(), 1) if sub_df[dp_col].notna().any() else np.nan,
            "N_Aprov_Valido": int(sub_df[dp_col].notna().sum()),
        }

    for cfg in GRUPOS:
        df_focal = df_master[df_master["CO_ESCOLA"] == cfg["co_escola"]]
        df_pares = df_master[df_master[cfg["col_flag"]] == "Sim"]
        linhas_decomp.append(resumir_sub(df_focal, cfg["nome_curto"], "SOMAR"))
        linhas_decomp.append(resumir_sub(df_pares, f"Pares — {cfg['tag']}", "Pares Filtrados"))

    linhas_decomp.append(
        resumir_sub(df_master[~mask_somar_geral], "Amostra Geral (não-SOMAR)", "Amostra Geral")
    )

df_decomp = pd.DataFrame(linhas_decomp)

# Gráfico de decomposição (barras empilhadas) para a janela 2023→2025
df_plot = df_decomp[df_decomp["Janela"] == "2023→2025"].dropna(subset=["Delta_IDEB_Exato"])
if not df_plot.empty:
    fig, ax = plt.subplots(figsize=(10.5, 5.8), dpi=200)
    y_pos = np.arange(len(df_plot))

    ax.barh(
        y_pos,
        df_plot["Efeito_Aprov_pts"],
        color="#f2a900",
        edgecolor="#8a5a00",
        alpha=0.88,
        label="Efeito Aprovação (Indicador de Rendimento — P)",
    )
    # Empilha se ambos tiverem o mesmo sinal; se tiverem sinais opostos, parte do zero
    mesmo_sinal = (df_plot["Efeito_Aprov_pts"] * df_plot["Efeito_Nota_pts"]) > 0
    left_nota = np.where(mesmo_sinal, df_plot["Efeito_Aprov_pts"], 0.0)
    ax.barh(
        y_pos,
        df_plot["Efeito_Nota_pts"],
        left=left_nota,
        color="#1f77b4",
        edgecolor="#0d3b66",
        alpha=0.90,
        label="Efeito Aprendizagem (Nota SAEB — N)",
    )

    ax.axvline(0, color="black", linewidth=0.9)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(df_plot["Grupo"], fontsize=9.5)
    ax.invert_yaxis()
    ax.set_xlabel("Contribuição para a variação do IDEB 2023 → 2025 (pontos)", fontsize=10.5, fontweight="bold")
    ax.set_title(
        "Decomposição do crescimento do IDEB (2023 → 2025)\nQuanto veio de Aprovação vs. ganho real de Nota SAEB",
        fontsize=12,
        fontweight="bold",
        pad=12,
    )
    ax.grid(True, axis="x", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=9, frameon=True)

    plt.tight_layout()
    plt.savefig(GRAFICO_SAIDA_DECOMP, dpi=200)
    plt.close(fig)
    print(f"Gráfico salvo: {GRAFICO_SAIDA_DECOMP}")


# ==============================================================================
# 5. FINALIZAR COLUNAS DE DESTAQUE NA AMOSTRA GERAL E EXPORTAR EXCEL
# ==============================================================================
df_master["PARES_QUE_INTEGRA"] = df_master["CO_ESCOLA"].map(
    lambda co: "; ".join(flags_por_escola[co]) if flags_por_escola[co] else ""
)
df_master["GRUPO_AMOSTRA"] = np.where(
    mask_somar_geral,
    "SOMAR",
    np.where(df_master["PARES_QUE_INTEGRA"] != "", "Par Filtrado", "Amostra Geral"),
)

col_nome = "NOME_ESCOLA" if "NOME_ESCOLA" in df_master.columns else "NO_ENTIDADE"
col_mun = "NOME_MUNICIPIO" if "NOME_MUNICIPIO" in df_master.columns else None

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
        "INSE_VALOR_ABSOLUTO",
        "QT_MAT_MED",
    ]
    if c is not None and c in df_master.columns
]
cols_restantes = [c for c in df_master.columns if c not in cols_prioritarias]
df_master = df_master[cols_prioritarias + cols_restantes]

ordem_grupo = {"SOMAR": 0, "Par Filtrado": 1, "Amostra Geral": 2}
df_master["_ord"] = df_master["GRUPO_AMOSTRA"].map(ordem_grupo)
sort_cols = ["_ord", col_nome] if col_mun is None else ["_ord", col_mun, col_nome]
df_master = df_master.sort_values(by=sort_cols).drop(columns=["_ord"]).reset_index(drop=True)

df_resumo = pd.DataFrame(resumo_linhas)

with pd.ExcelWriter(ARQUIVO_SAIDA_EXCEL, engine="openpyxl") as writer:
    df_resumo.to_excel(writer, sheet_name="Resumo_Evo", index=False)
    df_decomp.to_excel(writer, sheet_name="Decomposicao_IDEB", index=False)
    df_master.to_excel(writer, sheet_name="Amostra_Geral", index=False)
    for nome_aba, df_det in abas_detalhe.items():
        df_det.to_excel(writer, sheet_name=nome_aba, index=False)

print(f"\nPlanilha consolidada salva em: {ARQUIVO_SAIDA_EXCEL}")
print(
    "Contagem na aba Amostra_Geral:\n",
    df_master["GRUPO_AMOSTRA"].value_counts().to_string(),
)


# ==============================================================================
# 6. GRÁFICOS DE COMPONENTES: NOTA SAEB E TAXA DE APROVAÇÃO
# ==============================================================================
def plotar_painel_componente(
    ax, cfg, ref, pares_df, df_geral_ref, anos_plot,
    prefixo, titulo_painel, ylabel,
    multiplicar=1.0, fmt="{:.2f}", sufixo=""
):
    anos_validos = [a for a in anos_plot if f"{prefixo}_{a}" in df_geral_ref.columns]
    y_somar = [ref[f"{prefixo}_{a}"] * multiplicar if pd.notna(ref[f"{prefixo}_{a}"]) else np.nan for a in anos_validos]
    y_pares = [pares_df[f"{prefixo}_{a}"].mean() * multiplicar for a in anos_validos]
    y_geral = [df_geral_ref[f"{prefixo}_{a}"].mean() * multiplicar for a in anos_validos]
    n_val   = [int(pares_df[f"{prefixo}_{a}"].notna().sum()) for a in anos_validos]

    for _, row in pares_df.iterrows():
        vals = [row[f"{prefixo}_{a}"] * multiplicar if pd.notna(row[f"{prefixo}_{a}"]) else np.nan for a in anos_validos]
        ax.plot(anos_validos, vals, color=cfg["cor_pares"], alpha=0.20, linewidth=1.0, marker="o", markersize=3, zorder=2)

    if MOSTRAR_MEDIA_GERAL:
        ax.plot(
            anos_validos, y_geral, color="#616161", linewidth=1.8, linestyle=":",
            marker="^", markersize=5, alpha=0.85,
            label=f"Amostra geral não-SOMAR (n={len(df_geral_ref)})", zorder=3
        )

    ax.plot(
        anos_validos, y_pares, color=cfg["cor_pares"], linewidth=2.5, linestyle="--",
        marker="s", markersize=7,
        label=f"Média dos pares filtrados (n={len(pares_df)})", zorder=4
    )

    ax.plot(
        anos_validos, y_somar, color="#d62728", linewidth=2.8, marker="o", markersize=8,
        markeredgecolor="black", markeredgewidth=0.8,
        label=f"{cfg['tag']} (SOMAR)", zorder=6
    )

    for a, vs, vp in zip(anos_validos, y_somar, y_pares):
        if pd.notna(vs):
            ax.annotate(
                f"{fmt.format(vs)}{sufixo}", (a, vs), textcoords="offset points",
                xytext=(0, 8), ha="center", fontsize=8.5, fontweight="bold", color="#990000", zorder=7
            )
        if pd.notna(vp):
            offset_y = -14 if (pd.notna(vs) and vp <= vs) else 8
            ax.annotate(
                f"{fmt.format(vp)}{sufixo}", (a, vp), textcoords="offset points",
                xytext=(0, offset_y), ha="center", fontsize=8, fontweight="bold", color=cfg["cor_pares"], zorder=7
            )

    y_lo, y_hi = ax.get_ylim()
    pad = (y_hi - y_lo) * 0.12 if y_hi > y_lo else 0.5
    ax.set_ylim(max(0, y_lo - pad), y_hi + pad * 1.2)
    y_lo_new, _ = ax.get_ylim()

    ax.axvline(2022, color="#555555", linestyle=":", linewidth=1.2, alpha=0.8)
    ax.text(2022.08, y_lo_new + pad * 0.15, "Início SOMAR (2022) →", fontsize=8, color="#555555", fontstyle="italic", va="bottom")

    ax.set_xticks(anos_validos)
    ax.set_xticklabels([f"{a}\n(n={n})" for a, n in zip(anos_validos, n_val)], fontsize=9)
    ax.set_ylabel(ylabel, fontsize=10, fontweight="bold")
    ax.set_xlabel("Ano (n = pares com dado)", fontsize=9)
    ax.set_title(titulo_painel, fontsize=11, fontweight="bold", pad=8)
    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


for cfg in GRUPOS:
    ref = df_master[df_master["CO_ESCOLA"] == cfg["co_escola"]].iloc[0]
    pares_df = df_master[df_master[cfg["col_flag"]] == "Sim"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(14, 5.5), dpi=180)

    plotar_painel_componente(
        ax1, cfg, ref, pares_df, df_nao_somar, anos_grafico_disp,
        prefixo="VL_NOTA_MEDIA",
        titulo_painel="Aprendizagem — Nota Média SAEB (0 a 10)",
        ylabel="Nota Média Padronizada (SAEB)",
        multiplicar=1.0, fmt="{:.2f}", sufixo=""
    )
    plotar_painel_componente(
        ax2, cfg, ref, pares_df, df_nao_somar, anos_grafico_disp,
        prefixo="VL_INDICADOR_REND",
        titulo_painel="Fluxo Escolar — Taxa de Aprovação (%)",
        ylabel="Indicador de Rendimento (%)",
        multiplicar=100.0, fmt="{:.1f}", sufixo="%"
    )

    handles, labels = ax1.get_legend_handles_labels()
    fig.legend(handles, labels, loc="lower center", ncol=3, fontsize=9.5, frameon=True, bbox_to_anchor=(0.5, -0.02))
    fig.suptitle(f"Componentes do IDEB — {cfg['nome_curto']} vs. Pares", fontsize=13, fontweight="bold", y=0.98)
    plt.tight_layout(rect=[0, 0.06, 1, 0.94])

    caminho_saeb_aprov = PASTA_FIGURAS / cfg["grafico_componentes"]
    plt.savefig(caminho_saeb_aprov, dpi=180, bbox_inches="tight")
    plt.close(fig)
    print(f"Gráfico salvo: {caminho_saeb_aprov}")
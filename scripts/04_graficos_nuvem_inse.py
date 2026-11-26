from pathlib import Path
from matplotlib.patches import Rectangle
import matplotlib.pyplot as plt
import pandas as pd

# ==============================================================================
# OPÇÕES RÁPIDAS
# ==============================================================================
# True  -> mantém apenas escolas com Ensino Médio em 2019 (QT_MAT_MED > 0)
# False -> inclui todas as escolas da base em 2019 (quem não tem EM fica em X = 0)
APENAS_COM_EM_2019 = True

# Critérios de pareamento (mesmos do rank_inse.py)
DELTA_INSE_MAX = 0.05
TOL_TAMANHO_PCT = 0.50  # ±50% de QT_MAT_MED em relação à escola focal

# True -> desenha um retângulo tracejado marcando a zona de elegibilidade
DESENHAR_JANELA = True

# ==============================================================================
# 1. LOCALIZAR E LER A PLANILHA CONSOLIDADA
# ==============================================================================
pasta_script = Path(__file__).resolve().parent
pastas_busca = [
    pasta_script,
    Path.home() / "Downloads",
    Path.home() / "Desktop",
    Path.home() / "OneDrive" / "Desktop",
]

arquivo = next(
    (
        f
        for p in pastas_busca
        if p.exists()
        for f in p.glob("etapa3_INSExCENSO.xlsx")
    ),
    None,
)
if arquivo is None:
    raise FileNotFoundError(
        "Planilha 'etapa3_INSExCENSO.xlsx' não encontrada na pasta do script, Downloads ou Desktop."
    )

print("Lendo:", arquivo)
df_completo = pd.read_excel(arquivo)
df_completo.columns = df_completo.columns.str.strip().str.upper()

# Filtra apenas o ano-base de 2019 (baseline antes da intervenção)
df = df_completo[df_completo["ANO"] == 2019].copy()

# Garante compatibilidade caso a coluna de nome se chame NOME_ESCOLA ou NO_ENTIDADE
col_nome = "NOME_ESCOLA" if "NOME_ESCOLA" in df.columns else "NO_ENTIDADE"
df["_nome_norm"] = df[col_nome].astype(str).str.strip().str.upper()

df["_x"] = pd.to_numeric(df["QT_MAT_MED"], errors="coerce")
df["_y"] = pd.to_numeric(df["INSE_VALOR_ABSOLUTO"], errors="coerce")
df = df.dropna(subset=["_x", "_y"]).copy()

if APENAS_COM_EM_2019:
    df = df[df["_x"] > 0].copy()

# Escala idêntica nos 3 gráficos para facilitar comparação entre slides
x_min, x_max = df["_x"].min(), df["_x"].max()
y_min, y_max = df["_y"].min(), df["_y"].max()
x_pad = (x_max - x_min) * 0.06
y_pad = (y_max - y_min) * 0.09
xlim = (-55 if x_min == 0 else max(0, x_min - x_pad), x_max + x_pad)
ylim = (y_min - y_pad, y_max + y_pad)

# ==============================================================================
# 2. CONFIGURAÇÃO DAS ESCOLAS DO SOMAR (3 ARQUIVOS SEPARADOS)
# ==============================================================================
graficos = [
    {
        "nome": "EE CORONEL ADELINO CASTELO BRANCO",
        "nome_curto": "EE Cel. Adelino Castelo Branco",
        "cor_pares": "#2ca02c",  # Verde
        "borda_pares": "#145a14",
        "arquivo": "nuvem_01_cel_adelino.png",
    },
    {
        "nome": "EE FRANCISCO MENEZES FILHO",
        "nome_curto": "EE Francisco Menezes Filho",
        "cor_pares": "#b388eb",  # Roxo claro
        "borda_pares": "#5e35b1",
        "arquivo": "nuvem_02_francisco_menezes.png",
    },
    {
        "nome": "EE MARIA ANDRADE RESENDE",
        "nome_curto": "EE Maria Andrade Resende",
        "cor_pares": "#ff7f0e",  # Laranja
        "borda_pares": "#a64b00",
        "arquivo": "nuvem_03_maria_andrade.png",
    },
]

nomes_somar = {g["nome"] for g in graficos}
mask_somar = df["_nome_norm"].isin(nomes_somar)

# ==============================================================================
# 3. GERAR E SALVAR OS GRÁFICOS
# ==============================================================================
for cfg in graficos:
    nome_focal = cfg["nome"]
    focal = df[df["_nome_norm"] == nome_focal]
    if focal.empty:
        raise ValueError(
            f"Escola '{nome_focal}' não encontrada em 2019 (verifique se ela possui QT_MAT_MED > 0 caso APENAS_COM_EM_2019=True)."
        )

    fx = focal.iloc[0]["_x"]
    fy = focal.iloc[0]["_y"]

    mask_focal = df["_nome_norm"] == nome_focal

    # Pares de controle: não são SOMAR, |Δ INSE| < 0,05 e porte dentro de ±50%
    mask_inse = (df["_y"] - fy).abs().round(2) < DELTA_INSE_MAX
    mask_tamanho = ((df["_x"] - fx).abs() / fx).round(4) <= TOL_TAMANHO_PCT
    mask_pares = (~mask_somar) & mask_inse & mask_tamanho

    rotulo_pares = (
        f"Pares 2019 — |Δ INSE| < 0,05 e ±{int(TOL_TAMANHO_PCT * 100)}% EM "
        f"(n = {mask_pares.sum()})"
    )

    mask_demais = ~(mask_focal | mask_pares)

    fig, ax = plt.subplots(figsize=(10.5, 7), dpi=200)

    # Janela tracejada delimitando o critério de pareamento (INSE x Porte)
    if DESENHAR_JANELA:
        lim_x_inf = max(0, fx * (1 - TOL_TAMANHO_PCT))
        lim_x_sup = fx * (1 + TOL_TAMANHO_PCT)
        janela = Rectangle(
            (lim_x_inf, fy - DELTA_INSE_MAX),
            lim_x_sup - lim_x_inf,
            2 * DELTA_INSE_MAX,
            facecolor=cfg["cor_pares"],
            edgecolor=cfg["borda_pares"],
            linestyle="--",
            linewidth=1.0,
            alpha=0.10,
            zorder=1,
        )
        ax.add_patch(janela)

    # 1) Demais escolas da amostra em cinza claro transparente (ao fundo)
    ax.scatter(
        df.loc[mask_demais, "_x"],
        df.loc[mask_demais, "_y"],
        s=50,
        color="#9e9e9e",
        alpha=0.28,
        edgecolors="none",
        label=f"Demais escolas da amostra (n = {mask_demais.sum()})",
        zorder=2,
    )

    # 2) Pares da escola focal aprovados nos dois critérios
    ax.scatter(
        df.loc[mask_pares, "_x"],
        df.loc[mask_pares, "_y"],
        s=90,
        color=cfg["cor_pares"],
        edgecolor=cfg["borda_pares"],
        linewidth=0.95,
        alpha=0.92,
        label=rotulo_pares,
        zorder=4,
    )

    # 3) Escola SOMAR focal em vermelho (sempre acima dos demais pontos)
    ax.scatter(
        [fx],
        [fy],
        s=165,
        color="#d62728",
        edgecolor="black",
        linewidth=1.3,
        label=f"{cfg['nome_curto']} (SOMAR)",
        zorder=6,
    )

    ax.set_xlim(xlim)
    ax.set_ylim(ylim)
    ax.set_xlabel(
        "Nº de alunos matriculados no Ensino Médio em 2019 (QT_MAT_MED)",
        fontsize=11,
        fontweight="bold",
    )
    ax.set_ylabel(
        "Score no INSE 2019 (INSE_VALOR_ABSOLUTO)",
        fontsize=11,
        fontweight="bold",
    )
    ax.set_title(
        f"Pareamento 2019 — {cfg['nome_curto']} (EM 2019: {int(round(fx))} | INSE: {fy:.2f})\n"
        f"Amostra completa no gráfico (n = {len(df)} escolas)",
        fontsize=12.5,
        fontweight="bold",
        pad=12,
    )

    ax.grid(True, alpha=0.22)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=9, frameon=True, framealpha=0.94)

    caminho_saida = pasta_script / cfg["arquivo"]
    plt.tight_layout()
    plt.savefig(caminho_saida, dpi=200)
    plt.close(fig)
    print(
        f"Salvo: {caminho_saida} | Pares: {mask_pares.sum()} | Demais: {mask_demais.sum()}"
    )

print("Concluído! Os arquivos PNG foram salvos em:", pasta_script)
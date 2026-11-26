import io
from pathlib import Path
import re
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. CONFIGURAÇÕES E PADRÕES DE ARQUIVOS
# ==============================================================================
ARQ_ETAPA4 = "etapa4_comparacao_ideb.xlsx"
SAIDA_EXCEL = "etapa6_icg.xlsx"

PADROES_ICG = {
    2019: ["*ICG*2019*.*", "*COMPLEXIDADE*2019*.*"],
    2021: ["*ICG*2021*.*", "*COMPLEXIDADE*2021*.*"],
    2023: ["*ICG*2023*.*", "*COMPLEXIDADE*2023*.*"],
}

GRUPOS_SOMAR = [
    {
        "co_escola": 31010359,
        "nome_completo": "EE Cel. Adelino Castelo Branco",
        "tag": "Cel. Adelino",
        "slug": "01_cel_adelino",
        "col_flag": "PAR_CEL_ADELINO",
        "cor_pares": "#1f77b4",
    },
    {
        "co_escola": 31001881,
        "nome_completo": "EE Francisco Menezes Filho",
        "tag": "Francisco Menezes",
        "slug": "02_francisco_menezes",
        "col_flag": "PAR_FRANCISCO_MENEZES",
        "cor_pares": "#2ca02c",
    },
    {
        "co_escola": 31253413,
        "nome_completo": "EE Maria Andrade Resende",
        "tag": "Maria Andrade",
        "slug": "03_maria_andrade",
        "col_flag": "PAR_MARIA_ANDRADE",
        "cor_pares": "#9467bd",
    },
]

pasta_script = Path(__file__).resolve().parent
pastas_busca = [
    pasta_script,
    Path.home() / "Downloads",
    Path.home() / "Desktop",
    Path.home() / "OneDrive" / "Desktop",
]


# ==============================================================================
# 2. FUNÇÕES AUXILIARES DE LEITURA E SALVAMENTO SEGURO
# ==============================================================================
def salvar_figura(fig: plt.Figure, caminho: Path, dpi: int = 180) -> None:
    """Renderiza em memória e grava em disco para evitar Errno 22 no Windows/OneDrive."""
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight")
    buf.seek(0)
    with open(str(caminho), "wb") as f:
        f.write(buf.read())
    plt.close(fig)


def localizar_arquivo(padroes: str | list[str]) -> Path:
    if isinstance(padroes, str):
        padroes = [padroes]
    for padrao in padroes:
        for pasta in pastas_busca:
            if not pasta.exists():
                continue
            for arq in sorted(pasta.glob(padrao)):
                if (
                    arq.is_file()
                    and not arq.name.startswith("~$")
                    and arq.suffix.lower() in (".xlsx", ".xls", ".csv")
                ):
                    return arq
    raise FileNotFoundError(f"Arquivo não encontrado para os padrões: {padroes}")


def limpar_codigo(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
        errors="coerce",
    )


def carregar_icg_anual(caminho: Path, ano: int, max_scan: int = 25) -> pd.DataFrame:
    """Lê planilha do ICG do INEP localizando automaticamente o cabeçalho."""
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xls"):
        xls = pd.ExcelFile(caminho)
        aba = [s for s in xls.sheet_names if "DICION" not in s.upper()][0]
        preview = pd.read_excel(xls, sheet_name=aba, header=None, nrows=max_scan)
        header_row = 0
        for idx, row in preview.iterrows():
            vals = [str(v).strip().upper() for v in row.tolist() if pd.notna(v)]
            if "CO_ENTIDADE" in vals or "CO_ESCOLA" in vals or "ID_ESCOLA" in vals:
                header_row = idx
                break
        df = pd.read_excel(xls, sheet_name=aba, skiprows=header_row)
    else:
        for enc in ("latin1", "utf-8-sig"):
            try:
                with open(caminho, "r", encoding=enc) as f:
                    linhas = [f.readline() for _ in range(max_scan)]
                sep = ";" if ";" in "".join(linhas) else ","
                header_row = 0
                for idx, linha in enumerate(linhas):
                    up = linha.upper()
                    if "CO_ENTIDADE" in up or "CO_ESCOLA" in up or "ID_ESCOLA" in up:
                        header_row = idx
                        break
                df = pd.read_csv(caminho, sep=sep, encoding=enc, skiprows=header_row, low_memory=False)
                break
            except Exception:
                continue

    df.columns = [re.sub(r"\s+", "_", str(c).strip().upper()) for c in df.columns]
    for cand in ("CO_ENTIDADE", "CO_ESCOLA", "ID_ESCOLA"):
        if cand in df.columns:
            df = df.rename(columns={cand: "CO_ESCOLA"})
            break

    df["CO_ESCOLA"] = limpar_codigo(df["CO_ESCOLA"]).astype("Int64")
    df = df.dropna(subset=["CO_ESCOLA"]).drop_duplicates(subset=["CO_ESCOLA"]).copy()

    col_icg = next(
        (c for c in df.columns if "COMPLEX" in c or c.startswith("ICG") or "NIVEL" in c),
        None,
    )
    if col_icg is None:
        raise KeyError(f"Coluna de ICG não encontrada em {caminho.name}. Colunas: {list(df.columns)}")

    raw = df[col_icg].astype(str).str.strip()
    nivel_num = pd.to_numeric(raw.str.extract(r"([1-6])")[0], errors="coerce")

    return pd.DataFrame({
        "CO_ESCOLA": df["CO_ESCOLA"],
        "ANO": ano,
        "ICG_NIVEL": nivel_num,
    })


# ==============================================================================
# 3. CARREGAR GRUPOS + IDEB DA ETAPA 4 E CRUZAR COM ICG (2019, 2021, 2023)
# ==============================================================================
cam_e4 = localizar_arquivo(ARQ_ETAPA4)
print("Lendo grupos e IDEB da Etapa 4:", cam_e4)

df_e4 = pd.read_excel(cam_e4, sheet_name="Amostra_Geral")
df_e4.columns = df_e4.columns.astype(str).str.strip().str.upper()
df_e4["CO_ESCOLA"] = limpar_codigo(df_e4["CO_ESCOLA"]).astype("Int64")

cols_base = [
    c for c in [
        "CO_ESCOLA",
        "NOME_ESCOLA",
        "NOME_MUNICIPIO",
        "GRUPO_AMOSTRA",
        "PARES_QUE_INTEGRA",
        "PAR_CEL_ADELINO",
        "PAR_FRANCISCO_MENEZES",
        "PAR_MARIA_ANDRADE",
        "VL_OBSERVADO_2019",
        "VL_OBSERVADO_2021",
        "VL_OBSERVADO_2023",
        "VL_OBSERVADO_2025",
        "DELTA_IDEB_2019_2023",
        "DELTA_IDEB_2019_2025",
    ]
    if c in df_e4.columns
]
base = df_e4[cols_base].copy()
escolas_estudo = set(base["CO_ESCOLA"].dropna().tolist())

dfs_icg = []
for ano, pads in PADROES_ICG.items():
    arq = localizar_arquivo(pads)
    print(f"Lendo ICG {ano}: {arq.name}")
    d = carregar_icg_anual(arq, ano)
    dfs_icg.append(d[d["CO_ESCOLA"].isin(escolas_estudo)])

piv_icg = pd.concat(dfs_icg, ignore_index=True).pivot(
    index="CO_ESCOLA", columns="ANO", values="ICG_NIVEL"
)
piv_icg.columns = [f"ICG_{int(a)}" for a in piv_icg.columns]

base = base.merge(piv_icg.reset_index(), on="CO_ESCOLA", how="left")
base["VARIACAO_ICG_2019_2023"] = (base["ICG_2023"] - base["ICG_2019"]).round(2)
base["DELTA_IDEB_2023_2025"] = (base["VL_OBSERVADO_2025"] - base["VL_OBSERVADO_2023"]).round(2)

nomes_curtos = {
    31010359: "Cel. Adelino",
    31001881: "Francisco Menezes",
    31253413: "Maria Andrade",
}
base["NOME_CURTO"] = base["CO_ESCOLA"].map(nomes_curtos).fillna(base["NOME_ESCOLA"])


# ==============================================================================
# 4. RESUMOS POR GRUPO E POR FAIXA DE VARIAÇÃO DO ICG
# ==============================================================================
def resumir_icg(sub: pd.DataFrame, nome: str, tipo: str) -> dict:
    return {
        "Grupo": nome,
        "Tipo": tipo,
        "N_Escolas": int(len(sub)),
        "ICG_2019": round(sub["ICG_2019"].mean(), 2),
        "ICG_2021": round(sub["ICG_2021"].mean(), 2),
        "ICG_2023": round(sub["ICG_2023"].mean(), 2),
        "Variacao_ICG_2019_2023": round(sub["VARIACAO_ICG_2019_2023"].mean(), 2),
        "Delta_IDEB_2019_2023": round(sub["DELTA_IDEB_2019_2023"].mean(), 2),
        "Delta_IDEB_2023_2025": round(sub["DELTA_IDEB_2023_2025"].mean(), 2),
    }


linhas = []
for cfg in GRUPOS_SOMAR:
    linhas.append(
        resumir_icg(base[base["CO_ESCOLA"] == cfg["co_escola"]], f"{cfg['tag']} (SOMAR)", "SOMAR")
    )
    linhas.append(
        resumir_icg(base[base[cfg["col_flag"]] == "Sim"], f"Pares — {cfg['tag']}", "Pares Filtrados")
    )

df_geral = base[base["GRUPO_AMOSTRA"] != "SOMAR"]
linhas.append(resumir_icg(df_geral, "Amostra Geral não-SOMAR", "Amostra Geral"))
df_resumo = pd.DataFrame(linhas)

sub_faixa = base.dropna(subset=["VARIACAO_ICG_2019_2023"]).copy()
sub_faixa["FAIXA_ICG"] = np.where(
    sub_faixa["VARIACAO_ICG_2019_2023"] < 0,
    "1. Reduziu ICG (ΔICG < 0)",
    np.where(
        sub_faixa["VARIACAO_ICG_2019_2023"] == 0,
        "2. Manteve ICG (ΔICG = 0)",
        "3. Aumentou ICG (ΔICG > 0)",
    ),
)

df_faixas = (
    sub_faixa.groupby(["GRUPO_AMOSTRA", "FAIXA_ICG"], as_index=False)
    .agg(
        N_Escolas=("CO_ESCOLA", "count"),
        Media_Delta_ICG=("VARIACAO_ICG_2019_2023", "mean"),
        N_Com_IDEB_19_23=("DELTA_IDEB_2019_2023", "count"),
        Media_Delta_IDEB_19_23=("DELTA_IDEB_2019_2023", "mean"),
        N_Com_IDEB_23_25=("DELTA_IDEB_2023_2025", "count"),
        Media_Delta_IDEB_23_25=("DELTA_IDEB_2023_2025", "mean"),
    )
    .round(2)
)

print("\n--- RESUMO DO ICG POR GRUPO (2019 → 2023) ---")
print(df_resumo.to_string(index=False))
print("\n--- RESUMO POR FAIXA DE VARIAÇÃO DO ICG (QUADRANTES) ---")
print(df_faixas.to_string(index=False))


# ==============================================================================
# 5. EXPORTAR EXCEL FORMATADO (COM AS 3 ABAS)
# ==============================================================================
caminho_xlsx = pasta_script / SAIDA_EXCEL
with pd.ExcelWriter(str(caminho_xlsx), engine="openpyxl") as writer:
    df_resumo.to_excel(writer, sheet_name="Resumo_ICG", index=False)
    df_faixas.to_excel(writer, sheet_name="Resumo_Por_Faixa_ICG", index=False)
    base.drop(columns=["NOME_CURTO"]).to_excel(writer, sheet_name="Base_Escolas_ICG", index=False)

    wb = writer.book
    fill_h = PatternFill("solid", fgColor="1F4E78")
    font_h = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fill_s = PatternFill("solid", fgColor="FCE4D6")
    font_s = Font(name="Calibri", size=10, bold=True, color="7F2F00")
    fill_z = PatternFill("solid", fgColor="F5F7FA")
    borda = Side(border_style="thin", color="D9D9D9")
    border = Border(left=borda, right=borda, top=borda, bottom=borda)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
        idx_tipo = next((i + 1 for i, h in enumerate(headers) if h in ("GRUPO_AMOSTRA", "Tipo")), None)
        ws.row_dimensions[1].height = 28

        for c in range(1, ws.max_column + 1):
            cell = ws.cell(1, c)
            cell.fill = fill_h
            cell.font = font_h
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        for r in range(2, ws.max_row + 1):
            eh_somar = idx_tipo and str(ws.cell(r, idx_tipo).value) == "SOMAR"
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                cell.border = border
                if eh_somar:
                    cell.fill = fill_s
                    cell.font = font_s
                elif r % 2 == 1:
                    cell.fill = fill_z

        for c in range(1, ws.max_column + 1):
            letra = get_column_letter(c)
            larg = [
                len(str(ws.cell(r, c).value))
                for r in range(1, min(ws.max_row, 150) + 1)
                if ws.cell(r, c).value is not None
            ]
            ws.column_dimensions[letra].width = min(max(larg, default=10) + 3, 38)

print(f"\nPlanilha salva em: {caminho_xlsx}")


# ==============================================================================
# 6. GRÁFICOS DE EVOLUÇÃO DO ICG (ESCOLA SOMAR × PARES × AMOSTRA GERAL)
# ==============================================================================
anos = [2019, 2021, 2023]
icg_geral = [df_geral[f"ICG_{a}"].mean() for a in anos]


def desenhar_grafico_escola(ax, cfg: dict, mostrar_ylabel: bool = True) -> None:
    ref = base[base["CO_ESCOLA"] == cfg["co_escola"]].iloc[0]
    pares = base[base[cfg["col_flag"]] == "Sim"]

    icg_somar = [ref[f"ICG_{a}"] for a in anos]
    icg_pares = [pares[f"ICG_{a}"].mean() for a in anos]

    ax.plot(
        anos,
        icg_geral,
        color="#7f7f7f",
        linestyle=":",
        marker="^",
        markersize=6.5,
        linewidth=1.9,
        label=f"Amostra Geral não-SOMAR (n={len(df_geral)})",
    )
    ax.plot(
        anos,
        icg_pares,
        color=cfg["cor_pares"],
        linestyle="--",
        marker="s",
        markersize=7.0,
        linewidth=2.3,
        label=f"Pares Filtrados (n={len(pares)})",
    )
    ax.plot(
        anos,
        icg_somar,
        color="#d62728",
        linestyle="-",
        marker="o",
        markersize=8.5,
        linewidth=2.8,
        label=f"{cfg['tag']} (SOMAR)",
    )

    ax.axvline(2022, color="#444444", linestyle=":", linewidth=1.1, alpha=0.8)
    ax.text(2022.05, 6.22, "Início SOMAR (2022)", fontsize=7.8, color="#444444", style="italic")

    for a, vs, vp in zip(anos, icg_somar, icg_pares):
        if pd.notna(vs):
            ax.annotate(
                f"{vs:.0f}",
                (a, vs),
                textcoords="offset points",
                xytext=(0, 8),
                ha="center",
                fontsize=9,
                fontweight="bold",
                color="#990000",
            )
        if pd.notna(vp):
            ax.annotate(
                f"{vp:.2f}",
                (a, vp),
                textcoords="offset points",
                xytext=(0, -14),
                ha="center",
                fontsize=8,
                color=cfg["cor_pares"],
            )

    delta_s = ref["VARIACAO_ICG_2019_2023"]
    delta_p = pares["VARIACAO_ICG_2019_2023"].mean()
    subtitulo = (
        f"Δ ICG (19→23): SOMAR {delta_s:+.2f} | Pares {delta_p:+.2f}"
        if pd.notna(delta_s)
        else f"Δ ICG (19→23): Pares {delta_p:+.2f}"
    )

    ax.set_xticks(anos)
    ax.set_xticklabels(["2019", "2021", "2023"], fontsize=9.5)
    ax.set_ylim(1.5, 6.5)
    ax.set_yticks([2, 3, 4, 5, 6])
    ax.set_title(f"{cfg['nome_completo']}\n({subtitulo})", fontsize=10.5, fontweight="bold", pad=10)
    if mostrar_ylabel:
        ax.set_ylabel("Nível de Complexidade de Gestão (ICG 1 a 6)", fontsize=9.8, fontweight="bold")
    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower left", fontsize=8.2, frameon=True)


# 6.1 Gráficos individuais de trajetória do ICG
for cfg in GRUPOS_SOMAR:
    fig, ax = plt.subplots(figsize=(7.6, 5.0), dpi=180)
    desenhar_grafico_escola(ax, cfg, mostrar_ylabel=True)
    plt.tight_layout()
    arq_ind = pasta_script / f"etapa6_icg_{cfg['slug']}.png"
    salvar_figura(fig, arq_ind)
    print(f"Gráfico individual salvo: {arq_ind.name}")

# 6.2 Painel conjunto com as 3 escolas lado a lado
fig, axes = plt.subplots(1, 3, figsize=(16.5, 5.2), dpi=180, sharey=True)
for idx, cfg in enumerate(GRUPOS_SOMAR):
    desenhar_grafico_escola(axes[idx], cfg, mostrar_ylabel=(idx == 0))

fig.suptitle(
    "Evolução do Índice de Complexidade de Gestão (ICG): Escolas SOMAR × Pares × Amostra Geral (2019–2023)",
    fontsize=12.5,
    fontweight="bold",
    y=1.02,
)
plt.tight_layout()
arq_painel = pasta_script / "etapa6_icg_painel_3_escolas.png"
salvar_figura(fig, arq_painel)
print(f"Painel conjunto salvo: {arq_painel.name}")


# ==============================================================================
# 7. GRÁFICOS DE QUADRANTES (Δ ICG × Δ IDEB)
# ==============================================================================
def plotar_quadrantes(
    df_in: pd.DataFrame,
    col_y: str,
    titulo: str,
    rotulo_y: str,
    nome_arquivo: str,
    offsets_somar: dict,
) -> None:
    sub = df_in.dropna(subset=["VARIACAO_ICG_2019_2023", col_y]).copy()

    rng = np.random.default_rng(42)
    jitter = rng.uniform(-0.14, 0.14, size=len(sub))
    sub["X_PLOT"] = np.where(
        sub["GRUPO_AMOSTRA"] == "SOMAR",
        sub["VARIACAO_ICG_2019_2023"],
        sub["VARIACAO_ICG_2019_2023"] + jitter,
    )

    m_somar = sub["GRUPO_AMOSTRA"] == "SOMAR"
    m_par = sub["GRUPO_AMOSTRA"] == "Par Filtrado"
    m_geral = sub["GRUPO_AMOSTRA"] == "Amostra Geral"

    fig, ax = plt.subplots(figsize=(10.8, 6.6), dpi=180)

    ax.axvspan(-2.6, 0, ymin=0.5, ymax=1.0, color="#eaf7ee", alpha=0.55, zorder=0)
    ax.axhline(0, color="#333333", linestyle="--", linewidth=1.2, alpha=0.8, zorder=1)
    ax.axvline(0, color="#333333", linestyle="--", linewidth=1.2, alpha=0.8, zorder=1)

    ax.scatter(
        sub.loc[m_geral, "X_PLOT"],
        sub.loc[m_geral, col_y],
        color="#8c8c8c",
        alpha=0.45,
        s=40,
        label=f"Amostra Geral não-SOMAR (n={m_geral.sum()})",
        zorder=2,
    )
    ax.scatter(
        sub.loc[m_par, "X_PLOT"],
        sub.loc[m_par, col_y],
        color="#1f77b4",
        alpha=0.90,
        s=72,
        edgecolor="white",
        linewidth=0.8,
        label=f"Pares Filtrados (n={m_par.sum()})",
        zorder=4,
    )
    ax.scatter(
        sub.loc[m_somar, "X_PLOT"],
        sub.loc[m_somar, col_y],
        color="#d62728",
        s=155,
        edgecolor="black",
        linewidth=1.2,
        label=f"Escolas SOMAR (n={m_somar.sum()})",
        zorder=6,
    )

    for _, row in sub[m_somar].iterrows():
        co = int(row["CO_ESCOLA"])
        dx, dy = offsets_somar.get(co, (10, 8))
        texto = (
            f"{row['NOME_CURTO']}\n"
            f"(ΔICG = {row['VARIACAO_ICG_2019_2023']:+.0f} | ΔIDEB = {row[col_y]:+.2f})"
        )
        ax.annotate(
            texto,
            (row["X_PLOT"], row[col_y]),
            textcoords="offset points",
            xytext=(dx, dy),
            fontsize=8.5,
            fontweight="bold",
            color="#800000",
            bbox=dict(boxstyle="round,pad=0.28", fc="#fff3f3", ec="#d62728", lw=0.9),
            arrowprops=dict(arrowstyle="-", color="#d62728", lw=0.8),
            zorder=7,
        )

    max_y = max(abs(sub[col_y].min()), abs(sub[col_y].max())) * 1.25
    max_y = max(max_y, 1.2)
    ax.set_ylim(-max_y, max_y)
    ax.set_xlim(-2.55, 2.55)
    ax.set_xticks([-2, -1, 0, 1, 2])
    ax.set_xticklabels(
        ["-2\n(Reduziu muito)", "-1\n(Reduziu)", "0\n(Estável)", "+1\n(Aumentou)", "+2\n(Aumentou muito)"],
        fontsize=9,
    )

    estilo_q = dict(fontsize=8.3, style="italic", alpha=0.85)
    ax.text(-2.45, max_y * 0.91, "Q2: Simplificou gestão (ΔICG < 0)\ne subiu o IDEB (ΔIDEB > 0)", color="#1b5e20", fontweight="bold", va="top", **estilo_q)
    ax.text(2.45, max_y * 0.91, "Q1: Aumentou complexidade (ΔICG > 0)\ne subiu o IDEB (ΔIDEB > 0)", color="#444444", ha="right", va="top", **estilo_q)
    ax.text(-2.45, -max_y * 0.91, "Q3: Simplificou gestão (ΔICG < 0)\ne caiu o IDEB (ΔIDEB < 0)", color="#555555", va="bottom", **estilo_q)
    ax.text(2.45, -max_y * 0.91, "Q4: Aumentou complexidade (ΔICG > 0)\ne caiu o IDEB (ΔIDEB < 0)", color="#555555", ha="right", va="bottom", **estilo_q)

    ax.set_xlabel("Variação do Índice de Complexidade de Gestão — Δ ICG (2019 → 2023)", fontsize=10, fontweight="bold", labelpad=8)
    ax.set_ylabel(rotulo_y, fontsize=10, fontweight="bold")
    ax.set_title(titulo, fontsize=11.8, fontweight="bold", pad=12)
    ax.grid(True, alpha=0.22)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)

    plt.tight_layout()
    caminho_png = pasta_script / nome_arquivo
    salvar_figura(fig, caminho_png)
    print(f"Gráfico de quadrantes salvo: {caminho_png.name}")


# Quadrante 1: Δ ICG (2019→2023) vs. Δ IDEB (2019→2023) — Destaque Cel. Adelino
plotar_quadrantes(
    df_in=base,
    col_y="DELTA_IDEB_2019_2023",
    titulo="Quadrantes: Variação da Complexidade de Gestão (Δ ICG) × Variação do IDEB (2019–2023)",
    rotulo_y="Variação do IDEB Observado (2019 → 2023)",
    nome_arquivo="etapa6_quadrante_01_delta_ideb_19_23.png",
    offsets_somar={
        31010359: (14, 14),
    },
)

# Quadrante 2: Δ ICG (2019→2023) vs. Δ IDEB (2023→2025) — Todas as 3 escolas SOMAR
plotar_quadrantes(
    df_in=base,
    col_y="DELTA_IDEB_2023_2025",
    titulo="Quadrantes: Enxugamento da Gestão (Δ ICG 19–23) × Evolução Seguinte do IDEB (2023–2025)",
    rotulo_y="Variação do IDEB Observado (2023 → 2025)",
    nome_arquivo="etapa6_quadrante_02_todas_somar_ideb_23_25.png",
    offsets_somar={
        31010359: (12, -26),
        31001881: (14, 10),
        31253413: (14, -22),
    },
)

print("\nEtapa 6 concluída com sucesso!")
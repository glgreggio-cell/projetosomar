import io
from pathlib import Path
import re
import shutil
import subprocess
import unicodedata
import zipfile

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. CONFIGURAÇÕES GERAIS E CAMINHOS DO REPOSITÓRIO
# ==============================================================================
URLS_ICG = {
    2019: "https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2019/ICG_2019_ESCOLAS.zip",
    2021: "https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2021/ICG_2021_ESCOLAS.zip",
    2023: "https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2023/ICG_2023_ESCOLAS.zip",
    2025: "https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2025/ICG_2025_ESCOLAS.zip",
}
ANOS_ICG = sorted(URLS_ICG.keys())

# Raiz do repositório (sobe um nível a partir de scripts/)
PASTA_RAIZ = Path(__file__).resolve().parent.parent
PASTA_DADOS_BRUTOS = PASTA_RAIZ / "dados-brutos"
PASTA_ICG = PASTA_DADOS_BRUTOS / "icg"
PASTA_DADOS_PROCESSADOS = PASTA_RAIZ / "dados-processados"
PASTA_FIGURAS = PASTA_RAIZ / "figuras"

CAMINHO_ETAPA5 = PASTA_DADOS_PROCESSADOS / "etapa5_comparacao_ideb.xlsx"
CAMINHO_SAIDA_EXCEL = PASTA_DADOS_PROCESSADOS / "etapa7_icg.xlsx"

PADROES_ICG = {
    ano: [f"*ICG*{ano}*.*", f"*COMPLEXIDADE*{ano}*.*", f"*icg*{ano}*.*"]
    for ano in ANOS_ICG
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


# ==============================================================================
# 2. UTILITÁRIOS DE TEXTO, DOWNLOAD DIRETO DO INEP (CURL) E SALVAMENTO SEGURO
# ==============================================================================
def normalizar_texto(texto: str) -> str:
    sem_acento = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", sem_acento).strip().upper()


def salvar_figura(fig: plt.Figure, caminho: Path, dpi: int = 180) -> None:
    """Renderiza em memória e grava em disco para evitar Errno 22 no Windows/OneDrive."""
    caminho.parent.mkdir(parents=True, exist_ok=True)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight")
    buf.seek(0)
    with open(str(caminho), "wb") as f:
        f.write(buf.read())
    plt.close(fig)


def baixar_bytes(url: str, timeout: int = 180) -> bytes:
    """Faz download via curl com User-Agent de navegador e fallback SSL/HTTP2."""
    curl_bin = shutil.which("curl") or shutil.which("curl.exe")
    if not curl_bin:
        raise FileNotFoundError("Executável 'curl' não encontrado no PATH do sistema.")

    cmd_base = [
        curl_bin,
        "-sS",
        "-L",
        "-f",
        "--compressed",
        "--connect-timeout", "30",
        "--max-time", str(timeout),
        "--retry", "3",
        "--retry-delay", "2",
        "-A", (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
        ),
    ]

    flags_extras: list[str] = []
    for _ in range(3):
        res = subprocess.run(cmd_base + flags_extras + [url], capture_output=True, check=False)
        if res.returncode == 0:
            return res.stdout

        stderr_txt = res.stderr.decode("utf-8", errors="replace").strip()

        if res.returncode in (16, 92) and "--http1.1" not in flags_extras:
            print(f"  [Aviso] Erro HTTP/2 em {url}; tentando novamente com HTTP/1.1.")
            flags_extras.append("--http1.1")
            continue

        if (
            res.returncode in (35, 51, 60, 77)
            or "SSL" in stderr_txt.upper()
            or "CERTIFICATE" in stderr_txt.upper()
        ) and "-k" not in flags_extras:
            print(f"  [Aviso] Falha SSL em {url}; tentando novamente sem verificação (-k).")
            flags_extras.append("-k")
            continue

        raise RuntimeError(
            f"Falha ao baixar via curl (código {res.returncode}) em {url}:\n  {stderr_txt}"
        )

    raise RuntimeError(f"Não foi possível concluir o download via curl em {url}.")


def localizar_icg_no_repo(ano: int) -> Path | None:
    """Procura a planilha do ICG exclusivamente dentro de dados-brutos/ do repositório."""
    pastas_icg = [PASTA_ICG, PASTA_ICG / str(ano), PASTA_DADOS_BRUTOS]
    for pasta in pastas_icg:
        if not pasta.exists():
            continue
        for padrao in PADROES_ICG[ano]:
            for arq in sorted(pasta.glob(padrao)):
                if (
                    arq.is_file()
                    and not arq.name.startswith("~$")
                    and arq.suffix.lower() in (".xlsx", ".xls", ".csv")
                ):
                    return arq
    return None


def extrair_planilha_de_zip(zip_bytes: bytes, ano: int, destino_dir: Path) -> Path:
    """Extrai a planilha de dados (.xlsx/.xls/.csv) de dentro do ZIP do INEP."""
    destino_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        membros = [
            m
            for m in zf.namelist()
            if not m.endswith("/")
            and "__MACOSX" not in m
            and not Path(m).name.startswith("~$")
            and Path(m).suffix.lower() in (".xlsx", ".xls", ".csv")
        ]
        if not membros:
            raise RuntimeError(f"Nenhuma planilha encontrada no ZIP do ICG {ano}. Conteúdo: {zf.namelist()}")

        def pontuar_membro(nome: str) -> int:
            n = normalizar_texto(nome)
            s = 0
            if "ESCOLA" in n:
                s += 10
            if "ICG" in n or "COMPLEX" in n:
                s += 5
            if "DICION" in n or "LEIA" in n:
                s -= 20
            return s

        membros.sort(key=pontuar_membro, reverse=True)
        escolhido = membros[0]
        ext = Path(escolhido).suffix.lower()
        arq_saida = destino_dir / f"ICG_{ano}_ESCOLAS{ext}"
        with zf.open(escolhido) as src, open(arq_saida, "wb") as dst:
            dst.write(src.read())
        return arq_saida


def garantir_arquivos_icg(anos: list[int]) -> dict[int, Path]:
    """Localiza em dados-brutos/icg/ ou baixa diretamente dos links oficiais do INEP."""
    arquivos: dict[int, Path] = {}
    PASTA_ICG.mkdir(parents=True, exist_ok=True)

    for ano in anos:
        arq_local = localizar_icg_no_repo(ano)
        if arq_local is not None:
            print(f"ICG {ano} encontrado em: {arq_local.relative_to(PASTA_RAIZ)}")
            arquivos[ano] = arq_local
            continue

        url = URLS_ICG[ano]
        print(f"Baixando ICG {ano} de: {url}")
        conteudo = baixar_bytes(url)

        if url.lower().split("?")[0].endswith(".zip"):
            arq_extraido = extrair_planilha_de_zip(conteudo, ano, PASTA_ICG)
            print(f"  Extraído para: {arq_extraido.relative_to(PASTA_RAIZ)}")
            arquivos[ano] = arq_extraido
        else:
            ext = Path(url.split("?")[0]).suffix.lower() or ".xlsx"
            arq_salvo = PASTA_ICG / f"ICG_{ano}_ESCOLAS{ext}"
            arq_salvo.write_bytes(conteudo)
            print(f"  Salvo em: {arq_salvo.relative_to(PASTA_RAIZ)}")
            arquivos[ano] = arq_salvo

    return arquivos


# ==============================================================================
# 3. FUNÇÕES DE LEITURA DAS PLANILHAS DO ICG
# ==============================================================================
def limpar_codigo(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
        errors="coerce",
    )


def linha_eh_cabecalho_escola(valores: list[str]) -> bool:
    norm = [normalizar_texto(v) for v in valores]
    return any(
        v in ("CO_ENTIDADE", "CO_ESCOLA", "ID_ESCOLA", "CODIGO DA ESCOLA", "CODIGO_DA_ESCOLA")
        or ("CODIGO" in v and "ESCOLA" in v)
        for v in norm
    )


def carregar_icg_anual(caminho: Path, ano: int, max_scan: int = 30) -> pd.DataFrame:
    """Lê planilha do ICG do INEP localizando automaticamente cabeçalho e colunas."""
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xls"):
        xls = pd.ExcelFile(caminho)
        abas_validas = [s for s in xls.sheet_names if "DICION" not in normalizar_texto(s)]
        aba = abas_validas[0] if abas_validas else xls.sheet_names[0]
        preview = pd.read_excel(xls, sheet_name=aba, header=None, nrows=max_scan)
        header_row = 0
        for idx, row in preview.iterrows():
            vals = [str(v) for v in row.tolist() if pd.notna(v)]
            if linha_eh_cabecalho_escola(vals):
                header_row = int(idx)
                break
        df = pd.read_excel(xls, sheet_name=aba, skiprows=header_row)
    else:
        df = None
        for enc in ("latin1", "utf-8-sig", "utf-8"):
            try:
                with open(caminho, "r", encoding=enc) as f:
                    linhas = [f.readline() for _ in range(max_scan)]
                sep = ";" if ";" in "".join(linhas) else ","
                header_row = 0
                for idx, linha in enumerate(linhas):
                    if linha_eh_cabecalho_escola(linha.split(sep)):
                        header_row = idx
                        break
                df = pd.read_csv(caminho, sep=sep, encoding=enc, skiprows=header_row, low_memory=False)
                break
            except Exception:
                continue
        if df is None:
            raise RuntimeError(f"Não foi possível ler o CSV: {caminho}")

    df.columns = [re.sub(r"\s+", "_", normalizar_texto(c)) for c in df.columns]

    col_escola = next(
        (
            c
            for c in df.columns
            if c in ("CO_ENTIDADE", "CO_ESCOLA", "ID_ESCOLA", "CODIGO_DA_ESCOLA")
            or ("CODIGO" in c and "ESCOLA" in c)
        ),
        None,
    )
    if col_escola is None:
        raise KeyError(f"Coluna de código da escola não encontrada em {caminho.name}. Colunas: {list(df.columns)}")
    df = df.rename(columns={col_escola: "CO_ESCOLA"})

    df["CO_ESCOLA"] = limpar_codigo(df["CO_ESCOLA"]).astype("Int64")
    df = df.dropna(subset=["CO_ESCOLA"]).drop_duplicates(subset=["CO_ESCOLA"]).copy()

    col_icg = next(
        (c for c in df.columns if "COMPLEX" in c or c.startswith("ICG") or "_ICG" in c),
        None,
    )
    if col_icg is None:
        col_icg = next((c for c in df.columns if "NIVEL" in c), None)
    if col_icg is None:
        raise KeyError(f"Coluna de ICG não encontrada em {caminho.name}. Colunas: {list(df.columns)}")

    raw = df[col_icg].astype(str).str.strip()
    nivel_num = pd.to_numeric(raw.str.extract(r"([1-6])")[0], errors="coerce")

    return pd.DataFrame(
        {
            "CO_ESCOLA": df["CO_ESCOLA"],
            "ANO": ano,
            "ICG_NIVEL": nivel_num,
        }
    )


# ==============================================================================
# 4. CARREGAR GRUPOS + IDEB DA ETAPA 5 E CRUZAR COM ICG (2019, 2021, 2023, 2025)
# ==============================================================================
if not CAMINHO_ETAPA5.exists():
    raise FileNotFoundError(
        f"Arquivo da Etapa 5 não encontrado no caminho esperado:\n  {CAMINHO_ETAPA5}"
    )
print(f"Lendo grupos e IDEB da Etapa 5: {CAMINHO_ETAPA5.relative_to(PASTA_RAIZ)}")

df_e5 = pd.read_excel(CAMINHO_ETAPA5, sheet_name="Amostra_Geral")
df_e5.columns = df_e5.columns.astype(str).str.strip().str.upper()
df_e5["CO_ESCOLA"] = limpar_codigo(df_e5["CO_ESCOLA"]).astype("Int64")

cols_base = [
    c
    for c in [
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
    if c in df_e5.columns
]
base = df_e5[cols_base].copy()
escolas_estudo = set(base["CO_ESCOLA"].dropna().tolist())

arquivos_icg = garantir_arquivos_icg(ANOS_ICG)
dfs_icg = []
for ano in ANOS_ICG:
    arq = arquivos_icg[ano]
    print(f"Lendo ICG {ano}: {arq.relative_to(PASTA_RAIZ)}")
    d = carregar_icg_anual(arq, ano)
    dfs_icg.append(d[d["CO_ESCOLA"].isin(escolas_estudo)])

piv_icg = pd.concat(dfs_icg, ignore_index=True).pivot(
    index="CO_ESCOLA", columns="ANO", values="ICG_NIVEL"
)
piv_icg.columns = [f"ICG_{int(a)}" for a in piv_icg.columns]

base = base.merge(piv_icg.reset_index(), on="CO_ESCOLA", how="left")
for ano in ANOS_ICG:
    col = f"ICG_{ano}"
    if col not in base.columns:
        base[col] = np.nan

# Variações do ICG
base["VARIACAO_ICG_2019_2023"] = (base["ICG_2023"] - base["ICG_2019"]).round(2)
base["VARIACAO_ICG_2023_2025"] = (base["ICG_2025"] - base["ICG_2023"]).round(2)
base["VARIACAO_ICG_2019_2025"] = (base["ICG_2025"] - base["ICG_2019"]).round(2)

# Garante os deltas do IDEB (recalcula caso não venham prontos na Etapa 5)
if "DELTA_IDEB_2019_2023" not in base.columns and {"VL_OBSERVADO_2019", "VL_OBSERVADO_2023"}.issubset(base.columns):
    base["DELTA_IDEB_2019_2023"] = (base["VL_OBSERVADO_2023"] - base["VL_OBSERVADO_2019"]).round(2)
if "DELTA_IDEB_2019_2025" not in base.columns and {"VL_OBSERVADO_2019", "VL_OBSERVADO_2025"}.issubset(base.columns):
    base["DELTA_IDEB_2019_2025"] = (base["VL_OBSERVADO_2025"] - base["VL_OBSERVADO_2019"]).round(2)
if {"VL_OBSERVADO_2023", "VL_OBSERVADO_2025"}.issubset(base.columns):
    base["DELTA_IDEB_2023_2025"] = (base["VL_OBSERVADO_2025"] - base["VL_OBSERVADO_2023"]).round(2)
else:
    base["DELTA_IDEB_2023_2025"] = np.nan

nomes_curtos = {cfg["co_escola"]: cfg["tag"] for cfg in GRUPOS_SOMAR}
base["NOME_CURTO"] = base["CO_ESCOLA"].map(nomes_curtos).fillna(base["NOME_ESCOLA"])


# ==============================================================================
# 5. RESUMOS POR GRUPO E POR FAIXA DE VARIAÇÃO DO ICG
# ==============================================================================
def media_segura(serie: pd.Series) -> float:
    val = serie.mean()
    return round(float(val), 2) if pd.notna(val) else np.nan


def resumir_icg(sub: pd.DataFrame, nome: str, tipo: str) -> dict:
    return {
        "Grupo": nome,
        "Tipo": tipo,
        "N_Escolas": int(len(sub)),
        "ICG_2019": media_segura(sub["ICG_2019"]),
        "ICG_2021": media_segura(sub["ICG_2021"]),
        "ICG_2023": media_segura(sub["ICG_2023"]),
        "ICG_2025": media_segura(sub["ICG_2025"]),
        "Variacao_ICG_2019_2023": media_segura(sub["VARIACAO_ICG_2019_2023"]),
        "Variacao_ICG_2023_2025": media_segura(sub["VARIACAO_ICG_2023_2025"]),
        "Variacao_ICG_2019_2025": media_segura(sub["VARIACAO_ICG_2019_2025"]),
        "Delta_IDEB_2019_2023": media_segura(sub["DELTA_IDEB_2019_2023"]),
        "Delta_IDEB_2023_2025": media_segura(sub["DELTA_IDEB_2023_2025"]),
        "Delta_IDEB_2019_2025": media_segura(sub["DELTA_IDEB_2019_2025"]),
    }


def resumir_por_faixa(df_in: pd.DataFrame, col_var_icg: str) -> pd.DataFrame:
    sub = df_in.dropna(subset=[col_var_icg]).copy()
    sub["FAIXA_ICG"] = np.where(
        sub[col_var_icg] < 0,
        "1. Reduziu ICG (ΔICG < 0)",
        np.where(
            sub[col_var_icg] == 0,
            "2. Manteve ICG (ΔICG = 0)",
            "3. Aumentou ICG (ΔICG > 0)",
        ),
    )
    return (
        sub.groupby(["GRUPO_AMOSTRA", "FAIXA_ICG"], as_index=False)
        .agg(
            N_Escolas=("CO_ESCOLA", "count"),
            Media_Delta_ICG=(col_var_icg, "mean"),
            N_Com_IDEB_19_23=("DELTA_IDEB_2019_2023", "count"),
            Media_Delta_IDEB_19_23=("DELTA_IDEB_2019_2023", "mean"),
            N_Com_IDEB_23_25=("DELTA_IDEB_2023_2025", "count"),
            Media_Delta_IDEB_23_25=("DELTA_IDEB_2023_2025", "mean"),
            N_Com_IDEB_19_25=("DELTA_IDEB_2019_2025", "count"),
            Media_Delta_IDEB_19_25=("DELTA_IDEB_2019_2025", "mean"),
        )
        .round(2)
    )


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

df_faixas_19_23 = resumir_por_faixa(base, "VARIACAO_ICG_2019_2023")
df_faixas_19_25 = resumir_por_faixa(base, "VARIACAO_ICG_2019_2025")

print("\n--- RESUMO DO ICG POR GRUPO (2019 → 2025) ---")
print(df_resumo.to_string(index=False))
print("\n--- RESUMO POR FAIXA DE VARIAÇÃO DO ICG (2019 → 2023) ---")
print(df_faixas_19_23.to_string(index=False))
print("\n--- RESUMO POR FAIXA DE VARIAÇÃO DO ICG (2019 → 2025) ---")
print(df_faixas_19_25.to_string(index=False))


# ==============================================================================
# 6. EXPORTAR EXCEL FORMATADO EM dados-processados/
# ==============================================================================
PASTA_DADOS_PROCESSADOS.mkdir(parents=True, exist_ok=True)
with pd.ExcelWriter(str(CAMINHO_SAIDA_EXCEL), engine="openpyxl") as writer:
    df_resumo.to_excel(writer, sheet_name="Resumo_ICG", index=False)
    df_faixas_19_23.to_excel(writer, sheet_name="Faixas_ICG_2019_2023", index=False)
    df_faixas_19_25.to_excel(writer, sheet_name="Faixas_ICG_2019_2025", index=False)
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

print(f"\nPlanilha salva em: {CAMINHO_SAIDA_EXCEL.relative_to(PASTA_RAIZ)}")


# ==============================================================================
# 7. GRÁFICOS DE EVOLUÇÃO DO ICG EM figuras/
# ==============================================================================
icg_geral = [df_geral[f"ICG_{a}"].mean() for a in ANOS_ICG]


def desenhar_grafico_escola(ax, cfg: dict, mostrar_ylabel: bool = True) -> None:
    ref = base[base["CO_ESCOLA"] == cfg["co_escola"]].iloc[0]
    pares = base[base[cfg["col_flag"]] == "Sim"]

    icg_somar = [ref[f"ICG_{a}"] for a in ANOS_ICG]
    icg_pares = [pares[f"ICG_{a}"].mean() for a in ANOS_ICG]

    ax.plot(
        ANOS_ICG,
        icg_geral,
        color="#7f7f7f",
        linestyle=":",
        marker="^",
        markersize=6.5,
        linewidth=1.9,
        label=f"Amostra Geral não-SOMAR (n={len(df_geral)})",
    )
    ax.plot(
        ANOS_ICG,
        icg_pares,
        color=cfg["cor_pares"],
        linestyle="--",
        marker="s",
        markersize=7.0,
        linewidth=2.3,
        label=f"Pares Filtrados (n={len(pares)})",
    )
    ax.plot(
        ANOS_ICG,
        icg_somar,
        color="#d62728",
        linestyle="-",
        marker="o",
        markersize=8.5,
        linewidth=2.8,
        label=f"{cfg['tag']} (SOMAR)",
    )

    ax.axvline(2022, color="#444444", linestyle=":", linewidth=1.1, alpha=0.8)
    ax.text(2022.06, 6.22, "Início SOMAR (2022)", fontsize=7.8, color="#444444", style="italic")

    for a, vs, vp in zip(ANOS_ICG, icg_somar, icg_pares):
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

    delta_s = ref["VARIACAO_ICG_2019_2025"]
    delta_p = pares["VARIACAO_ICG_2019_2025"].mean()
    partes_sub = []
    if pd.notna(delta_s):
        partes_sub.append(f"SOMAR {delta_s:+.2f}")
    if pd.notna(delta_p):
        partes_sub.append(f"Pares {delta_p:+.2f}")
    subtitulo = f"Δ ICG (19→25): {' | '.join(partes_sub)}" if partes_sub else "Evolução 2019–2025"

    ax.set_xticks(ANOS_ICG)
    ax.set_xticklabels([str(a) for a in ANOS_ICG], fontsize=9.5)
    ax.set_ylim(1.5, 6.5)
    ax.set_yticks([2, 3, 4, 5, 6])
    ax.set_title(f"{cfg['nome_completo']}\n({subtitulo})", fontsize=10.5, fontweight="bold", pad=10)
    if mostrar_ylabel:
        ax.set_ylabel("Nível de Complexidade de Gestão (ICG 1 a 6)", fontsize=9.8, fontweight="bold")
    ax.grid(True, axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower left", fontsize=8.2, frameon=True)


# 7.1 Gráficos individuais de trajetória do ICG
for cfg in GRUPOS_SOMAR:
    fig, ax = plt.subplots(figsize=(8.0, 5.0), dpi=180)
    desenhar_grafico_escola(ax, cfg, mostrar_ylabel=True)
    plt.tight_layout()
    arq_ind = PASTA_FIGURAS / f"etapa7_icg_{cfg['slug']}.png"
    salvar_figura(fig, arq_ind)
    print(f"Gráfico individual salvo: {arq_ind.relative_to(PASTA_RAIZ)}")

# 7.2 Painel conjunto com as 3 escolas lado a lado
fig, axes = plt.subplots(1, 3, figsize=(17.2, 5.2), dpi=180, sharey=True)
for idx, cfg in enumerate(GRUPOS_SOMAR):
    desenhar_grafico_escola(axes[idx], cfg, mostrar_ylabel=(idx == 0))

fig.suptitle(
    "Evolução do Índice de Complexidade de Gestão (ICG): Escolas SOMAR × Pares × Amostra Geral (2019–2025)",
    fontsize=12.5,
    fontweight="bold",
    y=1.02,
)
plt.tight_layout()
arq_painel = PASTA_FIGURAS / "etapa7_icg_painel_3_escolas.png"
salvar_figura(fig, arq_painel)
print(f"Painel conjunto salvo: {arq_painel.relative_to(PASTA_RAIZ)}")


# ==============================================================================
# 8. GRÁFICOS DE QUADRANTES (Δ ICG × Δ IDEB) EM figuras/
# ==============================================================================
def plotar_quadrantes(
    df_in: pd.DataFrame,
    col_x: str,
    col_y: str,
    titulo: str,
    rotulo_x: str,
    rotulo_y: str,
    nome_arquivo: str,
    offsets_somar: dict,
) -> None:
    sub = df_in.dropna(subset=[col_x, col_y]).copy()
    if sub.empty:
        print(f"  [Aviso] Sem dados válidos para {nome_arquivo} ({col_x} × {col_y}); gráfico pulado.")
        return

    rng = np.random.default_rng(42)
    jitter = rng.uniform(-0.14, 0.14, size=len(sub))
    sub["X_PLOT"] = np.where(
        sub["GRUPO_AMOSTRA"] == "SOMAR",
        sub[col_x],
        sub[col_x] + jitter,
    )

    m_somar = sub["GRUPO_AMOSTRA"] == "SOMAR"
    m_par = sub["GRUPO_AMOSTRA"] == "Par Filtrado"
    m_geral = sub["GRUPO_AMOSTRA"] == "Amostra Geral"

    max_x_int = max(2, int(np.ceil(max(abs(sub[col_x].min()), abs(sub[col_x].max())))))
    lim_x = max_x_int + 0.55

    fig, ax = plt.subplots(figsize=(10.8, 6.6), dpi=180)

    ax.axvspan(-lim_x - 0.05, 0, ymin=0.5, ymax=1.0, color="#eaf7ee", alpha=0.55, zorder=0)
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
            f"(ΔICG = {row[col_x]:+.0f} | ΔIDEB = {row[col_y]:+.2f})"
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
    ax.set_xlim(-lim_x, lim_x)

    ticks_x = list(range(-max_x_int, max_x_int + 1))
    rotulos_tick = {
        -2: "-2\n(Reduziu muito)",
        -1: "-1\n(Reduziu)",
        0: "0\n(Estável)",
        1: "+1\n(Aumentou)",
        2: "+2\n(Aumentou muito)",
    }
    ax.set_xticks(ticks_x)
    ax.set_xticklabels([rotulos_tick.get(t, f"{t:+d}") for t in ticks_x], fontsize=9)

    estilo_q = dict(fontsize=8.3, style="italic", alpha=0.85)
    pos_x_txt = lim_x - 0.10
    ax.text(-pos_x_txt, max_y * 0.91, "Q2: Simplificou gestão (ΔICG < 0)\ne subiu o IDEB (ΔIDEB > 0)", color="#1b5e20", fontweight="bold", va="top", **estilo_q)
    ax.text(pos_x_txt, max_y * 0.91, "Q1: Aumentou complexidade (ΔICG > 0)\ne subiu o IDEB (ΔIDEB > 0)", color="#444444", ha="right", va="top", **estilo_q)
    ax.text(-pos_x_txt, -max_y * 0.91, "Q3: Simplificou gestão (ΔICG < 0)\ne caiu o IDEB (ΔIDEB < 0)", color="#555555", va="bottom", **estilo_q)
    ax.text(pos_x_txt, -max_y * 0.91, "Q4: Aumentou complexidade (ΔICG > 0)\ne caiu o IDEB (ΔIDEB < 0)", color="#555555", ha="right", va="bottom", **estilo_q)

    ax.set_xlabel(rotulo_x, fontsize=10, fontweight="bold", labelpad=8)
    ax.set_ylabel(rotulo_y, fontsize=10, fontweight="bold")
    ax.set_title(titulo, fontsize=11.8, fontweight="bold", pad=12)
    ax.grid(True, alpha=0.22)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)

    plt.tight_layout()
    caminho_png = PASTA_FIGURAS / nome_arquivo
    salvar_figura(fig, caminho_png)
    print(f"Gráfico de quadrantes salvo: {caminho_png.relative_to(PASTA_RAIZ)}")


# Quadrante 1: Δ ICG (2019→2023) vs. Δ IDEB (2019→2023)
plotar_quadrantes(
    df_in=base,
    col_x="VARIACAO_ICG_2019_2023",
    col_y="DELTA_IDEB_2019_2023",
    titulo="Quadrantes: Variação da Complexidade de Gestão (Δ ICG) × Variação do IDEB (2019–2023)",
    rotulo_x="Variação do Índice de Complexidade de Gestão — Δ ICG (2019 → 2023)",
    rotulo_y="Variação do IDEB Observado (2019 → 2023)",
    nome_arquivo="etapa7_quadrante_01_delta_ideb_19_23.png",
    offsets_somar={
        31010359: (14, 14),
        31001881: (14, -18),
        31253413: (-95, 14),
    },
)

# Quadrante 2: Δ ICG (2019→2023) vs. Δ IDEB (2023→2025)
plotar_quadrantes(
    df_in=base,
    col_x="VARIACAO_ICG_2019_2023",
    col_y="DELTA_IDEB_2023_2025",
    titulo="Quadrantes: Enxugamento da Gestão (Δ ICG 19–23) × Evolução Seguinte do IDEB (2023–2025)",
    rotulo_x="Variação do Índice de Complexidade de Gestão — Δ ICG (2019 → 2023)",
    rotulo_y="Variação do IDEB Observado (2023 → 2025)",
    nome_arquivo="etapa7_quadrante_02_icg_19_23_ideb_23_25.png",
    offsets_somar={
        31010359: (12, -26),
        31001881: (14, 10),
        31253413: (14, -22),
    },
)

# Quadrante 3: Δ ICG (2019→2025) vs. Δ IDEB (2019→2025) — Ciclo completo
plotar_quadrantes(
    df_in=base,
    col_x="VARIACAO_ICG_2019_2025",
    col_y="DELTA_IDEB_2019_2025",
    titulo="Quadrantes: Variação da Complexidade de Gestão (Δ ICG) × Variação do IDEB (2019–2025)",
    rotulo_x="Variação do Índice de Complexidade de Gestão — Δ ICG (2019 → 2025)",
    rotulo_y="Variação do IDEB Observado (2019 → 2025)",
    nome_arquivo="etapa7_quadrante_03_ciclo_completo_19_25.png",
    offsets_somar={
        31010359: (14, 14),
        31001881: (14, -22),
        31253413: (-95, 14),
    },
)

# Quadrante 4: Δ ICG (2023→2025) vs. Δ IDEB (2023→2025) — Biênio recente
plotar_quadrantes(
    df_in=base,
    col_x="VARIACAO_ICG_2023_2025",
    col_y="DELTA_IDEB_2023_2025",
    titulo="Quadrantes: Variação Recente da Gestão (Δ ICG) × Variação do IDEB (2023–2025)",
    rotulo_x="Variação do Índice de Complexidade de Gestão — Δ ICG (2023 → 2025)",
    rotulo_y="Variação do IDEB Observado (2023 → 2025)",
    nome_arquivo="etapa7_quadrante_04_bienio_23_25.png",
    offsets_somar={
        31010359: (12, -26),
        31001881: (14, 10),
        31253413: (14, -22),
    },
)

print("\nEtapa 7 concluída com sucesso!")
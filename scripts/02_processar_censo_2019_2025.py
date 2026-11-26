import csv
import io
from pathlib import Path
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import pandas as pd

# ==============================================================================
# 1. CONFIGURAÇÕES E ARQUIVOS DE ENTRADA / SAÍDA
# ==============================================================================
ARQ_ETAPA1 = "etapa1_amostra_geral_inse_2019_2021_2023.xlsx"

# Aceita tanto .csv quanto .xlsx para qualquer ano (procura automaticamente nas pastas)
PADROES_CENSO_ANUAL = {
    2019: ["microdados_edbas_2019.*"],
    2021: ["microdados_edbas_2021.*"],
    2023: ["microdados_edbas_2023.*"],
    2025: ["Tabela_Matricula_2025_V2.*", "microdados_edbas_2025.*"],
}

SAIDA_ETAPA3 = "etapa3_INSExCENSO.xlsx"
SAIDA_CENSO_2025 = "censo_2025_filtrado.xlsx"
SAIDA_GRAFICO = "grafico_matriculas_somar.png"

# Colunas de matrículas (gerais + detalhamento por turno/etapa)
COLUNAS_MATRICULAS = [
    "QT_MAT_BAS",
    "QT_MAT_MED",
    "QT_MAT_PROF",
    "QT_MAT_PROF_TEC",
    "QT_MAT_EJA",
    "QT_MAT_EJA_FUND",
    "QT_MAT_EJA_MED",
    "QT_MAT_MED_D",
    "QT_MAT_MED_N",
    "QT_MAT_MED_INT",
    "QT_MAT_EJA_N",
    "QT_MAT_EJA_INT",
]

# Colunas dos 3 scores temáticos e razões de trabalho
COLUNAS_INFRA = [
    "IN_BIBLIOTECA_SALA_LEITURA",
    "IN_LABORATORIO_CIENCIAS",
    "IN_LABORATORIO_INFORMATICA",
    "IN_QUADRA_ESPORTES",
    "IN_REFEITORIO",
    "IN_AUDITORIO",
    "IN_INTERNET_APRENDIZAGEM",
    "QT_COMP_ALUNO",
]

COLUNAS_TRABALHO = [
    "IN_SALA_PROFESSOR",
    "IN_BANHEIRO_FUNCIONARIOS",
    "IN_PROF_COORDENADOR",
    "IN_PROF_PEDAGOGIA",
    "IN_PROF_PSICOLOGO",
    "IN_PROF_ASSIST_SOCIAL",
    "QT_TUR_MED",
    "QT_DOC_MED",
]

COLUNAS_GESTAO = [
    "IN_ORGAO_CONSELHO_ESCOLAR",
    "IN_ORGAO_ASS_PAIS_MESTRES",
    "IN_ORGAO_GREMIO_ESTUDANTIL",
    "TP_PROPOSTA_PEDAGOGICA",
    "IN_EXAME_SELECAO",
    "IN_CONVENIADA_PP",
]

COLUNAS_META_CENSO = [
    "NU_ANO_CENSO",
    "SG_UF",
    "CO_UF",
    "NO_MUNICIPIO",
    "CO_MUNICIPIO",
    "NO_ENTIDADE",
    "CO_ENTIDADE",
    "TP_DEPENDENCIA",
    "TP_LOCALIZACAO",
]

COLUNAS_NUMERICAS = (
    COLUNAS_MATRICULAS
    + COLUNAS_INFRA
    + COLUNAS_TRABALHO
    + COLUNAS_GESTAO
    + ["NU_ANO_CENSO", "CO_UF", "CO_MUNICIPIO", "TP_DEPENDENCIA", "TP_LOCALIZACAO"]
)
COLS_ALVO_LEITURA = set(COLUNAS_META_CENSO + COLUNAS_NUMERICAS)

pasta_script = Path(__file__).resolve().parent
pastas_busca = [
    pasta_script,
    Path.home() / "Downloads",
    Path.home() / "Desktop",
    Path.home() / "OneDrive" / "Desktop",
]


# ==============================================================================
# 2. FUNÇÕES AUXILIARES DE LEITURA (BAIXO USO DE MEMÓRIA)
# ==============================================================================
def localizar_arquivo(padroes: str | list[str]) -> Path | None:
    if isinstance(padroes, str):
        padroes = [padroes]
    for padrao in padroes:
        for pasta in pastas_busca:
            if not pasta.exists():
                continue
            for arq in sorted(pasta.glob(padrao)):
                if arq.is_file() and not arq.name.startswith("~$"):
                    return arq
    return None


def limpar_codigo_int(valor) -> int | None:
    if valor is None or (isinstance(valor, float) and np.isnan(valor)):
        return None
    s = str(valor).strip()
    if not s or s.lower() == "nan":
        return None
    if s.endswith(".0"):
        s = s[:-2]
    try:
        return int(float(s))
    except ValueError:
        return None


def limpar_serie_codigo(serie: pd.Series) -> pd.Series:
    return pd.to_numeric(
        serie.astype(str).str.strip().str.replace(r"\.0$", "", regex=True),
        errors="coerce",
    )


def detectar_csv_config(caminho: Path) -> tuple[str, str]:
    for enc in ("latin1", "utf-8-sig"):
        try:
            with open(caminho, "r", encoding=enc) as f:
                amostra = f.read(16384)
            primeira_linha = amostra.splitlines()[0]
            if ";" in primeira_linha:
                return enc, ";"
            if "\t" in primeira_linha:
                return enc, "\t"
            if "," in primeira_linha:
                return enc, ","
            dialect = csv.Sniffer().sniff(amostra, delimiters=";\t,")
            return enc, dialect.delimiter
        except Exception:
            continue
    return "latin1", ";"


def ler_censo_xlsx_streaming(caminho: Path, codigos_alvo: set[int]) -> pd.DataFrame:
    print(f"  Lendo Excel em modo streaming: {caminho.name}")
    wb = openpyxl.load_workbook(str(caminho), read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)

    header_map = {}
    for _ in range(1, 16):
        try:
            row = next(rows_iter)
        except StopIteration:
            break
        if row is None:
            continue
        cols_norm = [str(c).strip().upper() if c is not None else "" for c in row]
        if "CO_ENTIDADE" in cols_norm:
            header_map = {nome: idx for idx, nome in enumerate(cols_norm) if nome}
            break

    if not header_map:
        wb.close()
        raise ValueError(f"Coluna 'CO_ENTIDADE' não encontrada nas 15 primeiras linhas de {caminho.name}.")

    cols_validas = [c for c in COLS_ALVO_LEITURA if c in header_map]
    idxs_validos = [header_map[c] for c in cols_validas]
    idx_co = header_map["CO_ENTIDADE"]

    registros = []
    for row in rows_iter:
        if row is None or idx_co >= len(row):
            continue
        co = limpar_codigo_int(row[idx_co])
        if co is not None and co in codigos_alvo:
            registros.append([row[i] if i < len(row) else None for i in idxs_validos])

    wb.close()
    return pd.DataFrame(registros, columns=cols_validas)


def ler_censo_csv_chunks(caminho: Path, codigos_alvo: set[int], chunksize: int = 100_000) -> pd.DataFrame:
    enc, sep = detectar_csv_config(caminho)
    print(f"  Lendo CSV em blocos: {caminho.name} (sep={repr(sep)}, enc={enc})")

    partes = []
    leitor = pd.read_csv(
        str(caminho),
        sep=sep,
        encoding=enc,
        usecols=lambda c: str(c).strip().upper() in COLS_ALVO_LEITURA,
        chunksize=chunksize,
        low_memory=False,
    )
    for chunk in leitor:
        chunk.columns = chunk.columns.astype(str).str.strip().str.upper()
        chunk["CO_ENTIDADE"] = limpar_serie_codigo(chunk["CO_ENTIDADE"])
        chunk = chunk.dropna(subset=["CO_ENTIDADE"]).copy()
        chunk["CO_ENTIDADE"] = chunk["CO_ENTIDADE"].astype(int)
        filtrado = chunk[chunk["CO_ENTIDADE"].isin(codigos_alvo)]
        if not filtrado.empty:
            partes.append(filtrado)

    if not partes:
        return pd.DataFrame(columns=list(COLS_ALVO_LEITURA))
    return pd.concat(partes, ignore_index=True)


def carregar_censo_ano(caminho: Path, ano: int, codigos_alvo: set[int]) -> pd.DataFrame:
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        df = ler_censo_xlsx_streaming(caminho, codigos_alvo)
    elif ext in (".csv", ".txt", ".tsv"):
        df = ler_censo_csv_chunks(caminho, codigos_alvo)
    else:
        raise ValueError(f"Formato não suportado para {caminho.name}: {ext}")

    df.columns = [c.strip().upper() for c in df.columns]
    df["CO_ESCOLA"] = limpar_serie_codigo(df["CO_ENTIDADE"]).astype("Int64")
    df = df.dropna(subset=["CO_ESCOLA"]).drop_duplicates(subset=["CO_ESCOLA"]).copy()
    df["ANO"] = ano

    for col in COLUNAS_NUMERICAS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    return df


# ==============================================================================
# 3. CARREGAR AMOSTRA DA ETAPA 1 E LER TODOS OS ANOS DO CENSO
# ==============================================================================
cam_e1 = localizar_arquivo(ARQ_ETAPA1)
if cam_e1 is None:
    raise FileNotFoundError(f"Arquivo '{ARQ_ETAPA1}' não encontrado.")

print("Lendo amostra da Etapa 1:", cam_e1)
df_etapa1 = pd.read_excel(str(cam_e1), sheet_name="Sheet1")
df_etapa1.columns = df_etapa1.columns.str.strip().str.upper()
df_etapa1["CO_ESCOLA"] = limpar_serie_codigo(df_etapa1["CO_ESCOLA"]).astype("Int64")
df_etapa1["ANO"] = pd.to_numeric(df_etapa1["ANO"], errors="coerce").astype("Int64")

codigos_estudo = set(df_etapa1["CO_ESCOLA"].dropna().astype(int).tolist())
print(f"Total de escolas na amostra: {len(codigos_estudo)}")

lista_anuais = []
df_2025_recorte = None

for ano, padroes in PADROES_CENSO_ANUAL.items():
    arq = localizar_arquivo(padroes)
    if arq is None:
        print(f"AVISO: Arquivo do Censo {ano} não encontrado ({padroes}). Pulando {ano}.")
        continue
    df_ano = carregar_censo_ano(arq, ano, codigos_estudo)
    print(f"  -> {ano}: {len(df_ano)} escolas filtradas.")
    lista_anuais.append(df_ano)
    if ano == 2025:
        df_2025_recorte = df_ano.copy()

df_censo = pd.concat(lista_anuais, ignore_index=True, sort=False)

# ==============================================================================
# 4. CALCULAR SCORES TEMÁTICOS E INDICADORES DE TRABALHO (2019–2025)
# ==============================================================================
def somar_binarios(df: pd.DataFrame, cols: list[str]) -> pd.Series:
    presentes = [c for c in cols if c in df.columns]
    if not presentes:
        return pd.Series(np.nan, index=df.index)
    todos_nulos = df[presentes].isna().all(axis=1)
    soma = df[presentes].eq(1).sum(axis=1).astype(float)
    return soma.where(~todos_nulos, np.nan)


df_censo["SCORE_INFRA_PEDAGOGICA"] = somar_binarios(
    df_censo,
    [
        "IN_BIBLIOTECA_SALA_LEITURA",
        "IN_LABORATORIO_CIENCIAS",
        "IN_LABORATORIO_INFORMATICA",
        "IN_QUADRA_ESPORTES",
        "IN_REFEITORIO",
        "IN_AUDITORIO",
        "IN_INTERNET_APRENDIZAGEM",
    ],
)

df_censo["SCORE_COND_TRABALHO"] = somar_binarios(
    df_censo,
    [
        "IN_SALA_PROFESSOR",
        "IN_BANHEIRO_FUNCIONARIOS",
        "IN_PROF_COORDENADOR",
        "IN_PROF_PEDAGOGIA",
        "IN_PROF_PSICOLOGO",
        "IN_PROF_ASSIST_SOCIAL",
    ],
)

score_orgaos = somar_binarios(
    df_censo,
    [
        "IN_ORGAO_CONSELHO_ESCOLAR",
        "IN_ORGAO_ASS_PAIS_MESTRES",
        "IN_ORGAO_GREMIO_ESTUDANTIL",
    ],
)
if "TP_PROPOSTA_PEDAGOGICA" in df_censo.columns:
    ppp_ok = df_censo["TP_PROPOSTA_PEDAGOGICA"].eq(1).astype(float)
    ppp_ok = ppp_ok.where(df_censo["TP_PROPOSTA_PEDAGOGICA"].notna(), np.nan)
    df_censo["SCORE_GESTAO_DEMOCRATICA"] = score_orgaos + ppp_ok
else:
    df_censo["SCORE_GESTAO_DEMOCRATICA"] = score_orgaos

if {"QT_MAT_MED", "QT_TUR_MED"}.issubset(df_censo.columns):
    df_censo["ALUNOS_POR_TURMA_MED"] = np.where(
        df_censo["QT_TUR_MED"] > 0,
        (df_censo["QT_MAT_MED"] / df_censo["QT_TUR_MED"]).round(1),
        np.nan,
    )

if {"QT_MAT_MED", "QT_DOC_MED"}.issubset(df_censo.columns):
    df_censo["ALUNOS_POR_DOCENTE_MED"] = np.where(
        df_censo["QT_DOC_MED"] > 0,
        (df_censo["QT_MAT_MED"] / df_censo["QT_DOC_MED"]).round(1),
        np.nan,
    )

if {"QT_MAT_BAS", "QT_COMP_ALUNO"}.issubset(df_censo.columns):
    df_censo["COMP_POR_100_ALUNOS"] = np.where(
        df_censo["QT_MAT_BAS"] > 0,
        (df_censo["QT_COMP_ALUNO"] / df_censo["QT_MAT_BAS"] * 100).round(1),
        np.nan,
    )

# ==============================================================================
# 5. INTEGRAR COM A ETAPA 1 (PRESERVANDO METADADOS DA ESCOLA EM TODOS OS ANOS)
# ==============================================================================
# Metadados cadastrais fixos por escola (para preencher também o ano de 2025)
cols_cadastro_fixo = [
    c for c in [
        "CO_ESCOLA",
        "NOME_ESCOLA",
        "NOME_MUNICIPIO",
        "GRUPO_AMOSTRA",
        "PARES_QUE_INTEGRA",
        "PAR_CEL_ADELINO",
        "PAR_FRANCISCO_MENEZES",
        "PAR_MARIA_ANDRADE",
        "ID_AREA",
    ]
    if c in df_etapa1.columns
]
cadastro_escolas = df_etapa1[cols_cadastro_fixo].drop_duplicates(subset=["CO_ESCOLA"])

# Variáveis anuais do INSE (2019, 2021, 2023)
cols_inse_anuais = [c for c in df_etapa1.columns if c not in cols_cadastro_fixo or c in ("CO_ESCOLA", "ANO")]
inse_anual = df_etapa1[cols_inse_anuais].copy()

df_final = (
    df_censo.merge(cadastro_escolas, on="CO_ESCOLA", how="inner")
    .merge(inse_anual, on=["CO_ESCOLA", "ANO"], how="left")
    .sort_values(by=["CO_ESCOLA", "ANO"])
    .reset_index(drop=True)
)

# Salva recorte isolado de 2025 (se 2025 foi processado)
if df_2025_recorte is not None:
    cam_2025 = pasta_script / SAIDA_CENSO_2025
    df_2025_recorte.to_excel(str(cam_2025), index=False)
    print(f"Recorte 2025 salvo em: {cam_2025.name} ({len(df_2025_recorte)} registros)")

# Salva base longitudinal consolidada (2019, 2021, 2023 e 2025)
cam_e3 = pasta_script / SAIDA_ETAPA3
df_final.to_excel(str(cam_e3), index=False)
print(f"Base consolidada salva em: {cam_e3.name} ({len(df_final)} registros | anos: {sorted(df_final['ANO'].unique().tolist())})")

# ==============================================================================
# 6. GRÁFICO DE EVOLUÇÃO DAS MATRÍCULAS (2019 – 2025)
# ==============================================================================
cols_plot_mat = [c for c in ["QT_MAT_MED", "QT_MAT_PROF", "QT_MAT_PROF_TEC", "QT_MAT_EJA"] if c in df_final.columns]
df_grafico = df_final.groupby("ANO")[cols_plot_mat].sum()

nomes_amigaveis = {
    "QT_MAT_MED": "Ensino Médio",
    "QT_MAT_PROF": "Educação Profissional",
    "QT_MAT_PROF_TEC": "Profissional Técnica",
    "QT_MAT_EJA": "EJA",
}
df_grafico = df_grafico.rename(columns=nomes_amigaveis)

fig, ax = plt.subplots(figsize=(10.5, 6), dpi=180)
df_grafico.plot(kind="bar", ax=ax, width=0.8, colormap="viridis")

for container in ax.containers:
    ax.bar_label(container, fmt="%.0f", padding=3, fontsize=8.5)

ano_max = int(df_final["ANO"].max())
ax.set_title(f"Evolução das Matrículas na Amostra SOMAR (2019 - {ano_max})", fontsize=13.5, pad=15)
ax.set_xlabel("Ano do Censo", fontsize=11)
ax.set_ylabel("Total de Matrículas", fontsize=11)
ax.tick_params(axis="x", rotation=0)
ax.grid(axis="y", linestyle="--", alpha=0.7)
ax.legend(title="Modalidade de Ensino", bbox_to_anchor=(1.02, 1), loc="upper left")
plt.tight_layout()

buf = io.BytesIO()
fig.savefig(buf, format="png", dpi=180, bbox_inches="tight")
buf.seek(0)
with open(str(pasta_script / SAIDA_GRAFICO), "wb") as f:
    f.write(buf.read())
plt.close(fig)
print(f"Gráfico salvo em: {SAIDA_GRAFICO}")
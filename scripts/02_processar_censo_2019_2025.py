import csv
import fnmatch
import re
import shutil
import subprocess
import ssl
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

# ==============================================================================
# 1. CONFIGURAÇÕES, URLS OFICIAIS DO INEP E CAMINHOS DO PROJETO
# ==============================================================================
ANOS_CENSO = [2019, 2021, 2023, 2025]

URL_PAGINA_MICRODADOS_INEP = (
    "https://www.gov.br/inep/pt-br/acesso-a-informacao/dados-abertos/"
    "microdados/censo-escolar"
)
# Endereços oficiais listados pelo Inep. O link de 2025 termina em _ antes de .zip.
URLS_CENSO_OFICIAIS = {
    2019: "https://download.inep.gov.br/dados_abertos/microdados_censo_escolar_2019.zip",
    2021: "https://download.inep.gov.br/dados_abertos/microdados_censo_escolar_2021.zip",
    2023: "https://download.inep.gov.br/dados_abertos/microdados_censo_escolar_2023.zip",
    2025: "https://download.inep.gov.br/dados_abertos/microdados_censo_escolar_2025_.zip",
}

ARQ_ETAPA1 = "etapa1_amostra_geral_inse_2019_2021_2023.xlsx"

# Padrões case-insensitive aceitos (nomes oficiais do INEP + nomes legados)
PADROES_CENSO_ANUAL = {
    2019: ["microdados_ed_basica_2019.*", "microdados_edbas_2019.*"],
    2021: ["microdados_ed_basica_2021.*", "microdados_edbas_2021.*"],
    2023: ["microdados_ed_basica_2023.*", "microdados_edbas_2023.*"],
    2025: [
        "Tabela_Matricula_2025*.*",
        "microdados_ed_basica_2025.*",
        "microdados_edbas_2025.*",
    ],
}
PADROES_ESCOLA_2025 = ["Tabela_Escola_2025*.*"]

SAIDA_ETAPA2_BASE = "etapa2_INSExCENSO.xlsx"
SAIDA_CENSO_2025 = "censo_2025_filtrado.xlsx"

PASTA_SCRIPT = Path(__file__).resolve().parent
PASTA_PROJETO = PASTA_SCRIPT.parent

PASTA_DADOS_BRUTOS = PASTA_PROJETO / "dados-brutos" / "censo-escolar"
PASTA_ZIPS = PASTA_DADOS_BRUTOS / "zips"
PASTA_DADOS_PROCESSADOS = PASTA_PROJETO / "dados-processados"

PASTA_DADOS_BRUTOS.mkdir(parents=True, exist_ok=True)
PASTA_ZIPS.mkdir(parents=True, exist_ok=True)
PASTA_DADOS_PROCESSADOS.mkdir(parents=True, exist_ok=True)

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

# Infraestrutura e equipamentos vigentes (substitui a obsoleta QT_COMP_ALUNO)
COLUNAS_EQUIP_ALUNO = [
    "QT_DESKTOP_ALUNO",
    "QT_COMP_PORTATIL_ALUNO",
    "QT_TABLET_ALUNO",
]

COLUNAS_INFRA = [
    "IN_BIBLIOTECA_SALA_LEITURA",
    "IN_LABORATORIO_CIENCIAS",
    "IN_LABORATORIO_INFORMATICA",
    "IN_QUADRA_ESPORTES",
    "IN_REFEITORIO",
    "IN_AUDITORIO",
    "IN_INTERNET_APRENDIZAGEM",
    *COLUNAS_EQUIP_ALUNO,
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

EXTENSOES_DADOS = {".csv", ".xlsx", ".xlsm", ".tsv", ".txt"}
TERMOS_IGNORAR = ("suplemento", "curso_tecnico", "cursos_tecnicos", "dicionario", "leia", "readme")
HEADERS_HTTP = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}


# ==============================================================================
# 2. DOWNLOAD E EXTRAÇÃO AUTOMÁTICA DOS MICRODADOS DO INEP
# ==============================================================================
def abrir_url(url: str, timeout: int = 120):
    req = urllib.request.Request(url, headers=HEADERS_HTTP)
    try:
        return urllib.request.urlopen(req, timeout=timeout)
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, ssl.SSLError) or "CERTIFICATE_VERIFY_FAILED" in str(exc):
            print("  Aviso SSL ao conectar no servidor do INEP; tentando novamente sem verificação de cadeia.")
            ctx = ssl._create_unverified_context()
            return urllib.request.urlopen(req, timeout=timeout, context=ctx)
        raise


def descobrir_url_censo_na_pagina(ano: int) -> str | None:
    try:
        with abrir_url(URL_PAGINA_MICRODADOS_INEP, timeout=60) as resp:
            html = resp.read().decode("utf-8", errors="ignore")
    except Exception as exc:
        print(f"  Não foi possível consultar a página oficial do INEP: {exc}")
        return None

    links = re.findall(r'https?://[^\s"\'<>]+\.zip', html, flags=re.IGNORECASE)
    candidatos = [
        lnk for lnk in links
        if str(ano) in lnk and ("censo" in lnk.lower() or "ed_basica" in lnk.lower())
    ]
    return candidatos[0] if candidatos else None


def baixar_arquivo(url: str, destino: Path) -> None:
    """Baixa um arquivo usando curl.exe, retentativas e validação de ZIP."""
    destino.parent.mkdir(parents=True, exist_ok=True)
    parcial = destino.with_suffix(destino.suffix + ".part")

    if parcial.exists():
        parcial.unlink()

    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError(
            "Não encontrei curl.exe no PATH. Confirme no PowerShell que o comando "
            "curl.exe está disponível."
        )

    comando = [
        curl,
        "--location",
        "--fail",
        "--retry", "5",
        "--retry-all-errors",
        "--retry-delay", "5",
        "--connect-timeout", "30",
        "--speed-limit", "1024",
        "--speed-time", "120",
        "--progress-bar",
        "--show-error",
        "--user-agent", HEADERS_HTTP["User-Agent"],
        "--output", str(parcial),
        url,
    ]

    print(f"  Baixando com curl.exe: {url}")
    # Não capturamos a saída: assim, a barra de progresso e os erros do curl
    # aparecem no terminal enquanto o arquivo está sendo baixado.
    resultado = subprocess.run(comando, check=False)

    if resultado.returncode != 0:
        if parcial.exists():
            parcial.unlink()
        raise RuntimeError(
            f"curl.exe falhou ao baixar o arquivo (código {resultado.returncode}). "
            "Veja a mensagem exibida pelo curl acima."
        )

    if not parcial.exists() or parcial.stat().st_size == 0:
        raise RuntimeError("curl.exe terminou, mas o arquivo baixado está vazio.")

    if not zipfile.is_zipfile(parcial):
        parcial.unlink()
        raise RuntimeError(
            "O download não parece ser um ZIP válido. O arquivo parcial foi removido."
        )

    parcial.replace(destino)
    print(
        f"  Download concluído: {destino.name} "
        f"({destino.stat().st_size / (1024 * 1024):.1f} MB)"
    )

def extrair_tabelas_do_zip(caminho_zip: Path, pasta_destino: Path) -> list[Path]:
    pasta_destino.mkdir(parents=True, exist_ok=True)
    extraidos = []
    with zipfile.ZipFile(caminho_zip, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            nome_interno = info.filename
            if "__MACOSX" in nome_interno:
                continue
            nome_base = Path(nome_interno).name
            if not nome_base or nome_base.startswith(".") or nome_base.startswith("~$"):
                continue
            ext = Path(nome_base).suffix.lower()
            if ext not in EXTENSOES_DADOS:
                continue
            if any(termo in nome_base.lower() for termo in TERMOS_IGNORAR):
                continue

            destino = pasta_destino / nome_base
            if not destino.exists() or destino.stat().st_size != info.file_size:
                print(f"  Extraindo: {nome_base}")
                with zf.open(info, "r") as src, open(destino, "wb") as dst:
                    shutil.copyfileobj(src, dst, length=1024 * 1024)
            extraidos.append(destino)
    return extraidos


def localizar_por_padroes(pastas: list[Path], padroes: list[str]) -> Path | None:
    for padrao in padroes:
        p_low = padrao.lower()
        for pasta in pastas:
            if not pasta.exists():
                continue
            candidatos = []
            for arq in pasta.iterdir():
                if not arq.is_file():
                    continue
                nome_low = arq.name.lower()
                if arq.name.startswith("~$") or arq.suffix.lower() not in EXTENSOES_DADOS:
                    continue
                if any(termo in nome_low for termo in TERMOS_IGNORAR):
                    continue
                if fnmatch.fnmatch(nome_low, p_low):
                    candidatos.append(arq)
            if candidatos:
                # Ordena de forma decrescente para priorizar versões mais novas (ex.: _V2)
                candidatos.sort(key=lambda p: p.name.lower(), reverse=True)
                return candidatos[0]
    return None


def garantir_dados_censo_ano(ano: int) -> tuple[Path, Path | None]:
    pasta_ano = PASTA_DADOS_BRUTOS / str(ano)
    pastas_busca = [pasta_ano, PASTA_SCRIPT]

    arq_principal = localizar_por_padroes(pastas_busca, PADROES_CENSO_ANUAL[ano])
    if arq_principal is None:
        caminho_zip = PASTA_ZIPS / f"microdados_censo_escolar_{ano}.zip"
        if not caminho_zip.exists() or not zipfile.is_zipfile(caminho_zip):
            if caminho_zip.exists():
                caminho_zip.unlink()
            url = URLS_CENSO_OFICIAIS[ano]
            try:
                baixar_arquivo(url, caminho_zip)
            except Exception as exc:
                print(f"  Falha na URL padrão de {ano} ({exc}). Buscando link atualizado no portal do INEP...")
                url_alt = descobrir_url_censo_na_pagina(ano)
                if not url_alt:
                    raise RuntimeError(
                        f"Não foi possível baixar o Censo Escolar {ano}. "
                        f"Confira {URL_PAGINA_MICRODADOS_INEP} e tente novamente. "
                        f"O ZIP deve ficar em {PASTA_ZIPS}. Erro: {exc}"
                    ) from exc
                if url_alt == url:
                    raise RuntimeError(
                        f"O link oficial do Censo {ano} foi localizado, mas o download "
                        f"falhou após as tentativas automáticas do curl.exe. Verifique "
                        f"a conexão e tente rodar o script novamente. Link: {url}"
                    ) from exc
                baixar_arquivo(url_alt, caminho_zip)

        extrair_tabelas_do_zip(caminho_zip, pasta_ano)
        arq_principal = localizar_por_padroes(pastas_busca, PADROES_CENSO_ANUAL[ano])

        # Fallback: se o INEP alterou o nome interno do CSV no ZIP, pega o maior CSV extraído
        if arq_principal is None and pasta_ano.exists():
            arquivos_validos = [
                f for f in pasta_ano.iterdir()
                if f.is_file() and f.suffix.lower() in EXTENSOES_DADOS
                and not any(t in f.name.lower() for t in TERMOS_IGNORAR)
            ]
            if arquivos_validos:
                arq_principal = max(arquivos_validos, key=lambda f: f.stat().st_size)

    if arq_principal is None:
        raise FileNotFoundError(
            f"Nenhum arquivo de dados encontrado para o Censo {ano} em {pasta_ano}."
        )

    arq_complementar = None
    if ano == 2025:
        cand_escola = localizar_por_padroes(pastas_busca, PADROES_ESCOLA_2025)
        if cand_escola is not None and cand_escola.resolve() != arq_principal.resolve():
            arq_complementar = cand_escola

    return arq_principal, arq_complementar


# ==============================================================================
# 3. FUNÇÕES AUXILIARES DE LEITURA (BAIXO USO DE MEMÓRIA)
# ==============================================================================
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


def ler_censo_xlsx_streaming(
    caminho: Path, codigos_alvo: set[int], cols_desejadas: set[str]
) -> pd.DataFrame:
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
        raise ValueError(
            f"Coluna 'CO_ENTIDADE' não encontrada nas 15 primeiras linhas de {caminho.name}."
        )

    cols_validas = [c for c in cols_desejadas if c in header_map]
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


def ler_censo_csv_chunks(
    caminho: Path, codigos_alvo: set[int], cols_desejadas: set[str], chunksize: int = 100_000
) -> pd.DataFrame:
    enc, sep = detectar_csv_config(caminho)
    print(f"  Lendo CSV em blocos: {caminho.name} (sep={repr(sep)}, enc={enc})")

    partes = []
    leitor = pd.read_csv(
        str(caminho),
        sep=sep,
        encoding=enc,
        usecols=lambda c: str(c).strip().upper() in cols_desejadas,
        chunksize=chunksize,
        low_memory=False,
    )
    for chunk in leitor:
        chunk.columns = chunk.columns.astype(str).str.strip().str.upper()
        if "CO_ENTIDADE" not in chunk.columns:
            raise ValueError(f"Coluna 'CO_ENTIDADE' não encontrada em {caminho.name}.")
        chunk["CO_ENTIDADE"] = limpar_serie_codigo(chunk["CO_ENTIDADE"])
        chunk = chunk.dropna(subset=["CO_ENTIDADE"]).copy()
        chunk["CO_ENTIDADE"] = chunk["CO_ENTIDADE"].astype(int)
        filtrado = chunk[chunk["CO_ENTIDADE"].isin(codigos_alvo)]
        if not filtrado.empty:
            partes.append(filtrado)

    if not partes:
        return pd.DataFrame(columns=["CO_ENTIDADE"])
    return pd.concat(partes, ignore_index=True)


def ler_tabela_censo(
    caminho: Path, codigos_alvo: set[int], cols_desejadas: set[str]
) -> pd.DataFrame:
    ext = caminho.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        df = ler_censo_xlsx_streaming(caminho, codigos_alvo, cols_desejadas)
    elif ext in (".csv", ".txt", ".tsv"):
        df = ler_censo_csv_chunks(caminho, codigos_alvo, cols_desejadas)
    else:
        raise ValueError(f"Formato não suportado para {caminho.name}: {ext}")

    df.columns = [c.strip().upper() for c in df.columns]
    df["CO_ESCOLA"] = limpar_serie_codigo(df["CO_ENTIDADE"]).astype("Int64")
    df = df.dropna(subset=["CO_ESCOLA"]).copy()
    duplicadas = df["CO_ESCOLA"].duplicated().sum()
    if duplicadas > 0:
        print(f"  Aviso: {duplicadas} linhas duplicadas de CO_ESCOLA em {caminho.name} (mantendo a primeira).")
        df = df.drop_duplicates(subset=["CO_ESCOLA"])
    return df


def carregar_censo_ano(
    caminho_principal: Path,
    ano: int,
    codigos_alvo: set[int],
    caminho_complementar: Path | None = None,
) -> pd.DataFrame:
    df = ler_tabela_censo(caminho_principal, codigos_alvo, COLS_ALVO_LEITURA)

    # Em 2025, se o pacote separar matrículas e dados da escola, incorpora as colunas faltantes
    if caminho_complementar is not None:
        cols_faltantes = (COLS_ALVO_LEITURA - set(df.columns)) | {"CO_ENTIDADE"}
        if len(cols_faltantes) > 1:
            print(f"  Complementando {ano} com tabela de escolas: {caminho_complementar.name}")
            df_comp = ler_tabela_censo(caminho_complementar, codigos_alvo, cols_faltantes)
            cols_novas = [c for c in df_comp.columns if c not in df.columns]
            if cols_novas:
                df = df.merge(df_comp[["CO_ESCOLA"] + cols_novas], on="CO_ESCOLA", how="outer")

    df["ANO"] = pd.Series(ano, index=df.index, dtype="Int64")
    if "NU_ANO_CENSO" not in df.columns:
        df["NU_ANO_CENSO"] = ano
    else:
        df["NU_ANO_CENSO"] = df["NU_ANO_CENSO"].fillna(ano)

    for col in COLUNAS_NUMERICAS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    return df


# ==============================================================================
# 4. CARREGAR AMOSTRA DA ETAPA 1 E PROCESSAR TODOS OS ANOS DO CENSO
# ==============================================================================
cam_e1 = PASTA_DADOS_PROCESSADOS / ARQ_ETAPA1

if not cam_e1.exists():
    raise FileNotFoundError(
        f"Arquivo '{ARQ_ETAPA1}' não encontrado em {PASTA_DADOS_PROCESSADOS}. "
        "Confirme se o script 01 salvou a planilha nessa pasta e com esse nome."
    )

print("Lendo amostra da Etapa 1:", cam_e1.name)
df_etapa1 = pd.read_excel(str(cam_e1), sheet_name=0)
df_etapa1.columns = df_etapa1.columns.str.strip().str.upper()
df_etapa1["CO_ESCOLA"] = limpar_serie_codigo(df_etapa1["CO_ESCOLA"]).astype("Int64")
df_etapa1["ANO"] = pd.to_numeric(df_etapa1["ANO"], errors="coerce").astype("Int64")

codigos_estudo = set(df_etapa1["CO_ESCOLA"].dropna().astype(int).tolist())
print(f"Total de escolas únicas na amostra: {len(codigos_estudo)}")

lista_anuais = []
df_2025_recorte = None

for ano in ANOS_CENSO:
    print(f"\n[Censo Escolar {ano}]")
    arq_principal, arq_comp = garantir_dados_censo_ano(ano)
    df_ano = carregar_censo_ano(arq_principal, ano, codigos_estudo, arq_comp)
    print(f"  -> {ano}: {len(df_ano)} escolas filtradas.")
    lista_anuais.append(df_ano)
    if ano == 2025:
        df_2025_recorte = df_ano.copy()

if not lista_anuais:
    raise RuntimeError("Nenhum arquivo do Censo Escolar pôde ser carregado.")

df_censo = pd.concat(lista_anuais, ignore_index=True, sort=False)

# ==============================================================================
# 5. CALCULAR SCORES TEMÁTICOS E INDICADORES DE TRABALHO (2019–2025)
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

# Total de equipamentos de informática para alunos (desktops + portáteis + tablets)
cols_equip_presentes = [c for c in COLUNAS_EQUIP_ALUNO if c in df_censo.columns]
if cols_equip_presentes:
    todos_nulos_eq = df_censo[cols_equip_presentes].isna().all(axis=1)
    df_censo["QT_COMP_ALUNO_TOTAL"] = (
        df_censo[cols_equip_presentes].fillna(0).sum(axis=1).where(~todos_nulos_eq, np.nan)
    )
    if "QT_MAT_BAS" in df_censo.columns:
        df_censo["COMP_POR_100_ALUNOS"] = np.where(
            (df_censo["QT_MAT_BAS"] > 0) & df_censo["QT_COMP_ALUNO_TOTAL"].notna(),
            (df_censo["QT_COMP_ALUNO_TOTAL"] / df_censo["QT_MAT_BAS"] * 100).round(1),
            np.nan,
        )

# ==============================================================================
# 6. INTEGRAR COM A ETAPA 1 E SALVAR BASES CONSOLIDADAS
# ==============================================================================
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
    if c in df_etapa1.columns and (c == "CO_ESCOLA" or c not in df_censo.columns)
]
cadastro_escolas = (
    df_etapa1.sort_values(by=["CO_ESCOLA", "ANO"], ascending=[True, False])[cols_cadastro_fixo]
    .drop_duplicates(subset=["CO_ESCOLA"])
)

# Variáveis anuais do INSE (evitando colisão de colunas com o Censo)
cols_inse_anuais = [
    c for c in df_etapa1.columns
    if c in ("CO_ESCOLA", "ANO") or (c not in cols_cadastro_fixo and c not in df_censo.columns)
]
inse_anual = df_etapa1[cols_inse_anuais].drop_duplicates(subset=["CO_ESCOLA", "ANO"]).copy()

df_final = (
    df_censo.merge(cadastro_escolas, on="CO_ESCOLA", how="inner")
    .merge(inse_anual, on=["CO_ESCOLA", "ANO"], how="left")
    .sort_values(by=["CO_ESCOLA", "ANO"])
    .reset_index(drop=True)
)

# Preenche eventuais lacunas cadastrais de identificação entre anos da mesma escola
cols_id_preencher = [
    c for c in [
        "SG_UF",
        "CO_UF",
        "NO_MUNICIPIO",
        "CO_MUNICIPIO",
        "NO_ENTIDADE",
        "TP_DEPENDENCIA",
        "TP_LOCALIZACAO",
    ]
    if c in df_final.columns
]
for col in cols_id_preencher:
    df_final[col] = df_final.groupby("CO_ESCOLA")[col].transform(lambda s: s.ffill().bfill())

print("\nSalvando arquivos de saída...")

# 1) Recorte isolado de 2025
if df_2025_recorte is not None:
    cam_2025 = PASTA_DADOS_PROCESSADOS / SAIDA_CENSO_2025
    df_2025_recorte.to_excel(str(cam_2025), index=False)
    print(f"  -> {cam_2025.name} ({len(df_2025_recorte)} registros)")

# 2) Base 2 principal completa 2019–2025.
# Os scripts que precisam de um ano específico devem filtrar a coluna ANO.
cam_etapa2 = PASTA_DADOS_PROCESSADOS / SAIDA_ETAPA2_BASE
df_final.to_excel(str(cam_etapa2), index=False)
print(
    f"  -> {cam_etapa2.name} ({len(df_final)} registros | "
    f"anos: {sorted(df_final['ANO'].dropna().astype(int).unique().tolist())})"
)

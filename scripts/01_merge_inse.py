import time
import unicodedata
import urllib.error
import urllib.request
from pathlib import Path

import pandas as pd

# Raiz do repositório (/projeto-somar)
BASE_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = BASE_DIR / 'dados-brutos'
PROC_DIR = BASE_DIR / 'dados-processados'

RAW_DIR.mkdir(parents=True, exist_ok=True)
PROC_DIR.mkdir(parents=True, exist_ok=True)

# Links diretos do INEP (com fallback para diferença de maiúsculas/minúsculas)
URLS_INSE = {
    'INSE_2019_escolas.xlsx': [
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2019/nivel_socioeconomico/INSE_2019_ESCOLAS.xlsx',
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2019/nivel_socioeconomico/INSE_2019_escolas.xlsx',
    ],
    'INSE_2021_escolas.xlsx': [
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2021/nivel_socioeconomico/INSE_2021_escolas.xlsx',
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2021/nivel_socioeconomico/INSE_2021_ESCOLAS.xlsx',
    ],
    'INSE_2023_escolas.xlsx': [
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2023/nivel_socioeconomico/INSE_2023_escolas.xlsx',
        'https://download.inep.gov.br/informacoes_estatisticas/indicadores_educacionais/2023/nivel_socioeconomico/INSE_2023_ESCOLAS.xlsx',
    ],
}


def garantir_arquivo(nome_arquivo, urls, tentativas=3):
    destino = RAW_DIR / nome_arquivo
    if destino.exists():
        print(f'Usando arquivo em cache: {destino.name}')
        return destino

    ultimo_erro = None
    for url in urls:
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        for tentativa in range(1, tentativas + 1):
            try:
                print(f'Baixando {nome_arquivo} ({tentativa}/{tentativas}): {url}')
                with urllib.request.urlopen(req, timeout=120) as resp, open(destino, 'wb') as f:
                    while chunk := resp.read(1024 * 256):
                        f.write(chunk)
                return destino
            except urllib.error.HTTPError as e:
                ultimo_erro = e
                destino.unlink(missing_ok=True)
                if e.code == 404:
                    break  # tenta a próxima URL candidata
                time.sleep(3)
            except Exception as e:
                ultimo_erro = e
                destino.unlink(missing_ok=True)
                time.sleep(5)

    raise RuntimeError(
        f'Não foi possível baixar {nome_arquivo}. Último erro: {ultimo_erro}\n'
        f'Se o INEP alterou o nome do arquivo na aba correspondente, copie o link '
        f'direto na página do INEP ou salve o arquivo manualmente em: {destino}'
    )


def norm(texto):
    return ''.join(
        c for c in unicodedata.normalize('NFKD', str(texto).upper().strip())
        if not unicodedata.combining(c)
    )


# 39 municípios das SREs Metropolitana A, B e C
muns_sre_metro = {
    norm(m) for m in [
        'Barão de Cocais', 'Belo Horizonte', 'Belo Vale', 'Bom Jesus do Amparo',
        'Bonfim', 'Brumadinho', 'Caeté', 'Catas Altas', 'Crucilândia', 'Moeda',
        'Nova Lima', 'Nova União', 'Piedade dos Gerais', 'Raposos', 'Rio Acima',
        'Rio Manso', 'Sabará', 'Santa Bárbara',
        'Betim', 'Contagem', 'Esmeraldas', 'Ibirité', 'Igarapé', 'Juatuba',
        'Mateus Leme', 'Mário Campos', 'Sarzedo', 'São Joaquim de Bicas',
        'Confins', 'Jaboticatubas', 'Lagoa Santa', 'Morro do Pilar',
        'Pedro Leopoldo', 'Ribeirão das Neves', 'Santa Luzia',
        'Santana do Riacho', 'São José da Lapa', 'Taquaraçu de Minas', 'Vespasiano'
    ]
}

arq19 = garantir_arquivo('INSE_2019_escolas.xlsx', URLS_INSE['INSE_2019_escolas.xlsx'])
arq21 = garantir_arquivo('INSE_2021_escolas.xlsx', URLS_INSE['INSE_2021_escolas.xlsx'])
arq23 = garantir_arquivo('INSE_2023_escolas.xlsx', URLS_INSE['INSE_2023_escolas.xlsx'])

df19 = pd.read_excel(arq19, sheet_name='INSE_2019')
df21 = pd.read_excel(arq21, sheet_name='INSE_ESC_2021')
df23 = pd.read_excel(arq23, sheet_name='INSE_ESC_2023')


def preparar(df, ano):
    uf_mg = pd.to_numeric(df['CO_UF'], errors='coerce') == 31
    if ano == 2019:
        out = df[uf_mg & (df['TP_DEPENDENCIA'] == 2)].copy()
    else:
        out = df[uf_mg & (df['TP_TIPO_REDE'] == 2)].copy().rename(columns={
            'ID_ESCOLA': 'CO_ESCOLA',
            'NO_ESCOLA': 'NOME_ESCOLA',
            'NO_MUNICIPIO': 'NOME_MUNICIPIO',
            'TP_CAPITAL': 'ID_AREA',
            'MEDIA_INSE': 'INSE_VALOR_ABSOLUTO',
        })

    out['ANO'] = ano
    out['MUN_NORM'] = out['NOME_MUNICIPIO'].apply(norm)
    out = out[out['MUN_NORM'].isin(muns_sre_metro)].copy()

    for col in ['CO_ESCOLA', 'ID_AREA', 'QTD_ALUNOS_INSE']:
        out[col] = out[col].astype(int)

    colunas = [
        'ANO', 'CO_ESCOLA', 'NOME_ESCOLA', 'NOME_MUNICIPIO',
        'ID_AREA', 'QTD_ALUNOS_INSE', 'INSE_VALOR_ABSOLUTO', 'INSE_CLASSIFICACAO'
    ]
    return out[colunas]


df_amostra = (
    pd.concat([preparar(df19, 2019), preparar(df21, 2021), preparar(df23, 2023)], ignore_index=True)
    .sort_values(by=['ANO', 'NOME_MUNICIPIO', 'NOME_ESCOLA'])
    .reset_index(drop=True)
)

saida = PROC_DIR / 'etapa1_amostra_geral_inse_2019_2021_2023.xlsx'
df_amostra.to_excel(saida, index=False)
print(f'Concluído! {len(df_amostra)} linhas salvas em: {saida}')
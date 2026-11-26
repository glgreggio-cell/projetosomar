import pandas as pd
import unicodedata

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

df19 = pd.read_excel('INSE_2019_escolas.xlsx', sheet_name='INSE_2019')
df21 = pd.read_excel('INSE_2021_escolas.xlsx', sheet_name='INSE_ESC_2021')
df23 = pd.read_excel('INSE_2023_escolas.xlsx', sheet_name='INSE_ESC_2023')

def preparar(df, ano):
    if ano == 2019:
        out = df[df['TP_DEPENDENCIA'] == 2].copy()
    else:
        out = df[df['TP_TIPO_REDE'] == 2].copy().rename(columns={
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

df_amostra.to_excel('etapa1_amostra_geral_inse_2019_2021_2023.xlsx', index=False)
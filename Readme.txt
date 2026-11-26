# Avaliação Empírica do Projeto SOMAR (Minas Gerais)

Este repositório reúne os códigos em Python, bases consolidadas e visualizações utilizados na análise comparativa das três escolas estaduais sob gestão do Projeto SOMAR em Minas Gerais (EE Cel. Adelino Castelo Branco, EE Francisco Menezes Filho e EE Maria Andrade Resende) frente a grupos de escolas pares e à rede estadual da Região Metropolitana de Belo Horizonte (2019–2025).

## Desenho Metodológico e Etapas de Execução

1. Padronização do INSE (`01_merge_inse.py`): limpeza, normalização de cabeçalhos (2019, 2021 e 2023) e filtragem das escolas da rede estadual de Minas Gerais.
2. Extração e Indicadores do Censo Escolar (`02_processar_censo_2019_2025.py`): cruzamento longitudinal (2019, 2021, 2023 e 2025) de matrículas por modalidade/turno, indicadores de infraestrutura pedagógica, condições de trabalho docente e gestão democrática.
3. Pareamento por Nível Socioeconômico e Porte (`03_pareamento_inse_porte.py`): seleção das escolas pares na RMBH com perfil socioeconômico equivalente (ΔINSE<0,05 em 2019) e porte escolar dentro da faixa de ±50% das matrículas de Ensino Médio da respectiva unidade SOMAR.S
4. Análise Exploratória de Porte e INSE (`04_graficos_nuvem_inse.py`): gráficos de dispersão detalhando o comportamento das matrículas e do INSE após a definição dos pares.
5. Decomposição do IDEB (`05_ideb_decomposicao.py`): cruzamento com os resultados do IDEB e decomposição entre variação de desempenho (SAEB) e indicador de rendimento (aprovação).
6. Trade-offs de Matrículas e Seleção (`06_tradeoffs_matriculas.py`): avaliação da retração de matrículas (Ensino Médio regular, EJA e Educação Profissional) e teste de correlação com o perfil socioeconômico do alunado.
7. Complexidade de Gestão × IDEB (`07_icg_quadrantes.py`): cruzamento com o Índice de Complexidade de Gestão (ICG/INEP) e análise de quadrantes (ΔICG x ΔIDEB).

## Bases de Dados Utilizadas

Por limite de tamanho do GitHub, os microdados brutos originais do INEP não estão armazenados neste repositório, mas podem ser obtidos gratuitamente no portal de dados abertos do INEP:
* INSE por Escola: edições 2019, 2021 e 2023.
* Microdados do Censo Escolar: edições 2019, 2021, 2023 e Matrículas 2025.
* Indicadores Educacionais (ICG) e IDEB por escola (2019–2025).

As planilhas consolidadas e já filtradas para a amostra do estudo (`etapa4_comparacao_ideb.xlsx` e `etapa6_icg.xlsx`) estão disponíveis diretamente neste repositório.
Projeto Somar — Perfil socioeconômico, desempenho e matrículas em escolas estaduais de MG

Pipeline em Python que compara as três escolas estaduais afetadas pelo projeto Somar com escolas "pares" da rede estadual, pareadas por nível socioeconômico (INSE) e porte (matrículas do Ensino Médio) na linha de base de 2019.

Escolas do Somar analisadas

Escola	Código INEP
EE Coronel Adelino Castelo Branco	31010359
EE Francisco Menezes Filho	31001881
EE Maria Andrade Resende	31253413

Pergunta de pesquisa: há elevação das condições socioeconômicas dos estudantes nas escolas afetadas pelo Somar? De onde vem a variação do IDEB nessas escolas (nota do Saeb × taxa de aprovação)? E o que acontece com as matrículas?

1. Requisitos
Python 3.10 ou superior (os scripts usam a sintaxe str | None).
curl disponível no PATH (curl.exe no Windows). Os scripts 02, 05 e 07 baixam arquivos do INEP por ele.
Conexão com a internet na primeira execução e espaço em disco: os microdados do Censo Escolar de 4 anos são pesados (alguns GB entre ZIPs e arquivos extraídos).

Bibliotecas:

bash
pip install pandas numpy openpyxl matplotlib

Recomendado usar um ambiente virtual: python -m venv .venv e depois .venv\Scripts\activate (Windows) ou source .venv/bin/activate (Linux/macOS).

2. Estrutura de pastas

Os scripts localizam tudo a partir da pasta onde estão, subindo um nível. Por isso eles precisam ficar dentro de uma subpasta (por exemplo scripts/):

projeto-somar/
├── scripts/                 <- coloque aqui os 7 arquivos .py
│   ├── 01_merge_inse.py
│   ├── 02_processar_censo_2019_2025.py
│   ├── 03_pareamento_inse_porte.py
│   ├── 04_graficos_nuvem_inse.py
│   ├── 05_ideb_decomposicao.py
│   ├── 06_matriculas.py
│   └── 07_icg_quadrantes.py
├── dados-brutos/            <- criada automaticamente (downloads do INEP)
│   ├── censo-escolar/
│   ├── ideb/
│   └── icg/
├── dados-processados/       <- criada automaticamente (planilhas .xlsx)
└── figuras/                 <- criada automaticamente (gráficos .png)

Não é preciso criar dados-brutos/, dados-processados/ e figuras/: os scripts criam o que faltar.

3. Ordem de execução

Execute a partir da pasta scripts/, na ordem numérica. Cada script lê o que o anterior gerou.

bash
cd projeto-somar/scripts
python 01_merge_inse.py
python 02_processar_censo_2019_2025.py
python 03_pareamento_inse_porte.py
python 04_graficos_nuvem_inse.py
python 05_ideb_decomposicao.py
python 06_matriculas.py
python 07_icg_quadrantes.py
Resumo do fluxo
01 INSE (2019/2021/2023) ──► etapa1_amostra_geral_inse_2019_2021_2023.xlsx
                                      │
02 Censo Escolar (2019–2025) ─────────┴──► etapa2_INSExCENSO.xlsx  (base central)
                                                   │
                  ┌────────────────┬───────────────┼────────────────┐
                  ▼                ▼               ▼                ▼
                 03               04              05               06
         pareamento INSE     nuvens INSE×EM   IDEB + decomp.   matrículas
         × porte (xlsx)        (png)         ──► etapa5_...xlsx   (xlsx + png)
                                                   │
                                                   ▼
                                                  07 ICG + quadrantes
4. O que cada script faz
01_merge_inse.py — Amostra INSE
Baixa do INEP as planilhas do INSE por escola de 2019, 2021 e 2023 (com cache em dados-brutos/).
Filtra escolas estaduais de MG nos 39 municípios das SREs Metropolitanas A, B e C.
Padroniza as colunas entre os anos e empilha tudo.
Saída: dados-processados/etapa1_amostra_geral_inse_2019_2021_2023.xlsx
02_processar_censo_2019_2025.py — Censo Escolar
Baixa os microdados do Censo Escolar de 2019, 2021, 2023 e 2025 (ZIPs em dados-brutos/censo-escolar/zips/) e extrai as tabelas.
Filtra apenas as escolas da amostra da etapa 1.
Calcula indicadores: matrículas (EM, EJA, total), scores de infraestrutura pedagógica, condições de trabalho e gestão democrática, alunos por turma e por docente no EM, computadores por 100 alunos.
Saídas: etapa2_INSExCENSO.xlsx (base central, 2019–2025) e censo_2025_filtrado.xlsx.
Demorado: é o passo mais lento por causa dos downloads e da leitura dos microdados.
03_pareamento_inse_porte.py — Pares de cada escola do Somar
Usa 2019 como linha de base. Para cada escola do Somar, seleciona controles com |Δ INSE| < 0,05 e porte do EM dentro de ±50% (coluna QT_MAT_MED).
As outras duas escolas do Somar são excluídas dos controles.
Saídas: etapa3_similares_francisco_menezes_filho.xlsx, etapa3_similares_maria_andrade_resende.xlsx, etapa3_similares_coronel_adelino_castelo_branco.xlsx.
04_graficos_nuvem_inse.py — Nuvens de dispersão
Gráficos de dispersão matrículas no EM × INSE (2019), com a janela de pareamento tracejada, os pares destacados e a escola do Somar em vermelho.
Saídas (figuras/): nuvem_01_cel_adelino.png, nuvem_02_francisco_menezes.png, nuvem_03_maria_andrade.png.
05_ideb_decomposicao.py — IDEB e sua decomposição
Baixa a planilha de divulgação do IDEB do Ensino Médio por escola (2025) para dados-brutos/ideb/.
Cruza com a base da etapa 2 e aplica o mesmo critério de pareamento.
Decompõe a variação do IDEB entre efeito da nota (Saeb) e efeito da aprovação (rendimento): Δ(N·P) = P̄·ΔN + N̄·ΔP.
Saídas: dados-processados/etapa5_comparacao_ideb.xlsx (abas Resumo_Evo, Decomposicao_IDEB, Amostra_Geral e uma aba por escola) e gráficos etapa5_*.png em figuras/.
06_matriculas.py — Retenção de matrículas
Compara a evolução das matrículas (EM, EJA e total) entre 2019 e 2025 nas escolas do Somar e nos pares, com janelas 2019–21, 2021–23, 2023–25 e 2019–25, junto com a variação do INSE.
Saídas: dados-processados/etapa5_comparacao_matriculas_inse.xlsx e três gráficos em figuras/: etapa6_graf01_retencao_total.png, etapa6_graf02_composicao_em_eja.png, etapa6_graf03_trajetoria_base100.png.
07_icg_quadrantes.py — Complexidade de Gestão (ICG)
Baixa o ICG (Indicador de Complexidade da Gestão) de 2019, 2021, 2023 e 2025 para dados-brutos/icg/.
Lê a aba Amostra_Geral de etapa5_comparacao_ideb.xlsx (por isso o script 05 precisa ter rodado antes).
Gera resumos por grupo, faixas de variação do ICG e gráficos de quadrantes.
Saídas: dados-processados/etapa7_icg.xlsx e os gráficos em figuras/.
5. Parâmetros que você pode ajustar

Ficam no topo de cada script.

Parâmetro	Onde	Padrão	O que faz
LIMIAR_DELTA_INSE / DELTA_INSE_MAX	03, 04, 05, 06	0.05	Diferença máxima de INSE para ser par
TOL_PERCENTUAL / TOL_TAMANHO_PCT	03, 04, 05, 06	0.50	Tolerância de porte (±50% de QT_MAT_MED)
MODO_TAMANHO	03	"percentual"	Alternativa: "dp" (desvio padrão)
APENAS_COM_EM_2019	04, 05, 06	True	Mantém só escolas com EM em 2019
CRESCIMENTO_PAREADO	05	True	Média dos deltas individuais (só quem tem nota nos dois anos)
ANOS_CENSO	02	[2019, 2021, 2023, 2025]	Edições do Censo processadas

Atenção: os critérios de pareamento estão repetidos nos scripts 03, 04, 05 e 06. Se mudar o limite em um, mude nos outros para manter a consistência entre tabelas e gráficos.

6. Problemas comuns
FileNotFoundError pedindo etapa1_...xlsx ou etapa2_INSExCENSO.xlsx: o script anterior não foi executado, ou você está rodando fora da estrutura scripts/ com as pastas ao lado.
Falha de download (INEP): os links do INEP mudam de vez em quando. Baixe o arquivo manualmente e coloque-o na pasta indicada na mensagem de erro (dados-brutos/, dados-brutos/censo-escolar/zips/, dados-brutos/ideb/ ou dados-brutos/icg/). O script usa o arquivo local em vez de baixar de novo.
curl não encontrado: instale o curl ou adicione-o ao PATH. No Windows, confirme com curl.exe --version no PowerShell.
Erro de SSL no servidor do INEP: os scripts tentam automaticamente de novo sem verificação de certificado.
Planilha do IDEB com nome diferente: em 05_ideb_decomposicao.py, ajuste ARQUIVO_IDEB e PASTA_IDEB.
Erro ao salvar figura no Windows/OneDrive (Errno 22): o script 07 já contorna isso; se acontecer nos demais, rode o projeto fora de uma pasta sincronizada.
Excel aberto: feche as planilhas .xlsx de saída antes de rodar de novo, senão o Windows bloqueia a gravação.
7. Fontes dos dados (INEP)
INSE por escola (2019, 2021, 2023)
Microdados do Censo Escolar (2019, 2021, 2023, 2025)
IDEB por escola, Ensino Médio (divulgação de 2025)
ICG por escola (2019, 2021, 2023, 2025)

Todos são dados abertos do INEP e baixados automaticamente pelos scripts.

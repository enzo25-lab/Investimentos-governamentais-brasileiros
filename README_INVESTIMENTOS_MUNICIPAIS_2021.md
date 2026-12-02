# Investimentos dos governos municipais brasileiros — 2021

Pipeline reproduzível em **R** para o projeto de atualização da **Matriz Insumo-Produto de Santa Catarina (MIP-SC)**. O objetivo é reconstruir, a partir dos dados da **Matriz de Saldos Contábeis (MSC)** do Siconfi, a planilha nacional de despesas municipais classificadas no **Grupo de Natureza da Despesa 4 (GND 4 — Investimentos)**, com valores empenhados, liquidados e pagos.

Este repositório documenta e consolida a **rotina de produção** dos Scripts 01–11 usados no projeto. O pipeline principal é um arquivo R independente; não é necessário executar manualmente os scripts históricos. Os diagnósticos exploratórios anteriores foram sintetizados em verificações essenciais, mas **nem todos os testes históricos nem uma conciliação RREO nacional foram reexecutados no pipeline novo**.

## Arquivos do projeto

```text
Investimento muncipios/
├── 06_Scripts/
│   └── 00_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.R
├── 02_Dicionarios/
│   ├── DICIONARIO_CLASSIFICACOES_MUNICIPAIS_2021.csv
│   ├── TRADUTOR_SUBELEMENTOS_MUNICIPAIS_REFERENCIA_2021.csv
│   ├── CONTROLE_REFERENCIA_MUNICIPIOS_2021.csv
│   ├── CONTROLE_REFERENCIA_UF_2021.csv
│   ├── CONTROLE_REFERENCIA_FUNCAO_2021.csv
│   ├── CONTROLE_REFERENCIA_UF_NATUREZA_2021.csv
│   └── METODOLOGIA_REFERENCIA_MUNICIPAL_2021.csv
├── 01_Dados_Brutos/             # gerado localmente; ignorado pelo Git
├── 03_Dados_Tratados/           # checkpoints .rds; ignorados pelo Git
├── 04_Auditoria/                # gerado localmente; ignorado pelo Git
├── 05_Resultados_Finais/        # gerado localmente; ignorado pelo Git
├── 07_Logs_e_Caches/           # gerado localmente; ignorado pelo Git
├── README.md
└── .gitignore
```

**Importante:** a grafia da pasta local `Investimento muncipios` foi preservada por compatibilidade com o projeto do RStudio, inclusive o erro de digitação existente no nome. Ela pode ser alterada usando a variável `MIP_MUNICIPIOS_RAIZ`.

## Resultado de referência

O arquivo fornecido como referência foi `INVESTIMENTOS_MUNICIPAIS_BRASIL_2021_FINAL_SUBELEMENTOS_PREENCHIDOS(3).xlsx`. A referência **não é uma base inteiramente observada para todas as prefeituras**: municípios com menos de 12 meses válidos não têm valores anuais publicados no consolidado.

| Indicador da referência | Resultado |
|---|---:|
| Prefeituras no cadastro histórico | 5.568 |
| Prefeituras com 12 meses válidos | 5.412 |
| Prefeituras completas com registros de investimento | 5.400 |
| Prefeituras completas sem linhas GND 4 nas contas selecionadas | 12 |
| Prefeituras incompletas, sem total anual no Excel | 156 |
| Linhas da aba `Investimentos_Detalhados` | 127.730 |
| Colunas dessa aba | 23 |
| UFs da tabela detalhada | 26 (DF não incluído) |
| Grupos UF × função | 637 |
| Empenhado, R$ | 55.536.601.217,29 |
| Liquidado, R$ | 40.192.752.281,68 |
| Pago, R$ | 37.780.372.733,1879 (precisão do arquivo de referência) |

O valor pago apresenta frações inferiores a centavo na planilha fornecida. A rotina **não arredonda nem altera os valores individuais** para forçar um total.

### Abas do Excel de saída

A mesma ordem e os mesmos nomes das cinco abas de referência são preservados:

1. `Investimentos_Detalhados`: 23 colunas, com identificação, função/subfunção, natureza, modalidade, elemento/subelemento e os três estágios de execução.
2. `Resumo_UF`: contagem de registros e municípios com linhas, mais empenhado, liquidado e pago.
3. `Resumo_Municipios`: um registro por município no cadastro, com os valores ausentes onde a cobertura é incompleta.
4. `Resumo_Funcao`: total por UF e função, com descrição e número de municípios.
5. `Metodologia`: observações históricas contidas no Excel de referência.

O Excel é exportado com **visual neutro**, sem coloração azul/vermelha, não elimina registros negativos e mantém códigos IBGE/naturezas como texto.

## Instalação

Utilize **R 4.1 ou posterior** (para suportar o operador `|>`) e RStudio de 64 bits. Instale os pacotes de produção:

```r
install.packages(c('dplyr', 'tidyr', 'readr', 'writexl'))
```

Apenas para **novas consultas** da API, será necessário também o pacote `tesouror`, na versão compatível com `get_msc_orcamentaria`. Essa opção é desnecessária se os arquivos RDS originais já estão salvos no computador.

## Reproduzir a planilha de referência — opção recomendada

**Não refaça a coleta nacional.** Copie o conteúdo deste pacote para a pasta já existente do projeto e preserve os checkpoints anuais gerados anteriormente em:

```text
03_Dados_Tratados/Script04_Por_Municipio/<UF>/MUNICIPIO_<codigo_IBGE>_2021.rds
```

No RStudio:

```r
Sys.setenv(MIP_MUNICIPIOS_MODO = 'REPRODUZIR')
Sys.setenv(MIP_MUNICIPIOS_RAIZ =
  'C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios')

source('C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios/06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.R',
       encoding = 'UTF-8')
```

No modo padrão, o script **somente lê** os arquivos RDS; não chama a API, não modifica os arquivos originais e não utiliza os dados faltantes como zeros. Se não houver cobertura suficiente ou se as estatísticas divergirem, ele gera um Excel de auditoria e **interrompe antes de criar o Excel final**.

### Arquivos exatos gerados

**Planilha final a enviar após a execução:**

```text
C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios/05_Resultados_Finais/INVESTIMENTOS_MUNICIPAIS_BRASIL_2021_FINAL_SUBELEMENTOS_PREENCHIDOS.xlsx
```

**Auditoria a enviar junto:**

```text
C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios/04_Auditoria/AUDITORIA_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.xlsx
```

**Atenção:** os arquivos de saída existentes **não são sobrescritos**. Antes de reexecutar, mova ou renomeie versões anteriores para evitar substituir uma entrega validada.

## Coleta opcional para um ambiente sem checkpoints

Somente se for necessário recuperar dados, altere o modo:

```r
Sys.setenv(MIP_MUNICIPIOS_MODO = 'COLETAR')
source('C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios/06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.R',
       encoding = 'UTF-8')
```

A rotina tenta reaproveitar caches mensais originais e o piloto de Florianópolis/Joinville/Blumenau. Para meses sem cache válido, consulta a MSC (MSCC, classe 6, `period_change`, ano 2021) via `tesouror`, mantém os dados brutos da extração mensal em RDS e constrói o checkpoint anual de cada município. Respostas vazias, incompletas ou inválidas **não são interpretadas como zero contábil**. Consulte o log em `07_Logs_e_Caches/Pipeline_Unificado`.

O modo `COLETAR` pode mudar a cobertura originalmente observada (5.412 municípios). Por padrão, **a validação contra a referência permanece ativa**, e o pipeline não emitirá uma suposta réplica idêntica se a nova coleta alterar valores ou cobertura. Para uma atualização de pesquisa, é preciso revisar deliberadamente o manifesto de referência, as checagens e os limites de inferência antes de publicar nova versão.

## Tratamento contábil e classificações

A extração seleciona naturezas completas de oito dígitos iniciadas em `44`, associadas ao GND 4. Os valores são reconstruídos a partir da **diferença crédito menos débito** dos movimentos contábeis das sete contas usadas no Script 04:

```text
Empenhado = 622130100 + 622130200 + 622130300 + 622130400
            + 622130500 + 622130600 + 622130700
Liquidado = 622130300 + 622130400 + 622130700
Pago      = 622130400
```

Essas expressões são aplicadas aos **movimentos líquidos**, e não a saldos brutos arbitrariamente somados. O agrupamento é anual, por município, código agregado de órgão, função, subfunção e natureza de despesa; os negativos são mantidos. As contas e a regra foram reproduzidas dos scripts municipais fornecidos e não substituem uma auditoria PCASP/RREO independente.

Os dicionários CSV foram **extraídos do próprio Excel final fornecido como referência**, não gerados por consulta a uma base normativa externa. A correspondência de subelemento é feita por **UF + natureza completa**, pois códigos municipais podem ter significados locais. Isso permite reproduzir descrições já registradas no Excel, mas **não constitui prova de que essas descrições são uniformemente válidas em todos os municípios de uma UF**.

Na referência, **90.957 linhas têm descrição de subelemento específico**, **31.467** apresentam subelemento `00` e **5.306** linhas com subelemento específico permanecem sem descrição. O pipeline não inventa as 5.306 descrições ausentes.

O campo `orgao_responsavel` contém o **código agregado da MSC**, não um nome confirmado de secretaria ou unidade gestora. Os identificadores territoriais referem-se à prefeitura declarante, não necessariamente ao município de execução física de todas as despesas.

## Auditoria e limitações

O relatório `AUDITORIA_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.xlsx` confere:

- número de registros, cobertura 12/12, municípios sem linhas e grupos por função;
- identidade entre os três estágios de execução e as sete contas originais de cada checkpoint;
- totais por município e UF frente à planilha de referência;
- 637 agrupamentos de UF × função e 1.146 agrupamentos de UF × natureza da despesa;
- duplicidade de chaves contábeis e divergências na tradução de subelementos;
- lançamentos negativos e códigos específicos ainda sem descrição.

**Não há conciliação nacional integral com o RREO neste pipeline.** As investigações dos scripts históricos identificaram municípios com 12 meses válidos e sem investimentos nas contas da MSC, inclusive divergências com RREO. Essa limitação permanece. Também não se deve interpretar automaticamente GND 4 como **formação bruta de capital fixo**, nem somar transferências entre esferas do governo sem controlar dupla contagem.

## Relação com os scripts históricos

| Scripts do projeto | Etapa no pipeline unificado |
|---|---|
| 01–03: estrutura, piloto e confronto preliminar RREO | Estrutura de pastas, parâmetros de coleta e verificações reproduzíveis; o piloto histórico não é novamente executado por padrão |
| 04 corrigido: coleta nacional rápida | Leitura dos caches e checkpoints, com coleta opcional e reconstrução das sete contas |
| 05: recuperação de pendências | Nova consulta apenas para meses ausentes, **somente em modo COLETAR** |
| 06: tradutores e consolidação | Montagem das 23 colunas e agregação nacional |
| 07–09: auditorias dirigidas | Checagens de integridade e documentação; **diagnósticos históricos amostrais e de RREO não são repetidos integralmente** |
| 10: revisão de classificações | Traduções reproduzidas do Excel de referência, sem imputações e com preservação de negativos |
| 11: fechamento | Comparações com os controles, exportação das cinco abas e auditoria separada |
| Preenchimento posterior dos subelementos | Arquivo CSV `TRADUTOR_SUBELEMENTOS_MUNICIPAIS_REFERENCIA_2021.csv` (extraído do Excel final) |

## Fontes e documentação

- Tesouro Nacional — API Siconfi: https://apidatalake.tesouro.gov.br/docs/siconfi/
- MTO 2021: https://www1.siop.planejamento.gov.br/mto/doku.php/mto2021:cap4
- Portaria MOG 42/1999 e alterações: https://www.legisweb.com.br/legislacao/?id=182092
- Arquivo final de referência e scripts históricos fornecidos no contexto do projeto MIP-SC.

### Validação da entrega deste repositório

O código e os dicionários foram examinados estruturalmente, e os manifestos foram extraídos diretamente do arquivo Excel fornecido. **A rotina R unificada ainda não foi executada neste ambiente** (sem R e sem o cache local dos 5.568 municípios); o primeiro teste end-to-end deve ocorrer no RStudio do projeto. Se ocorrer uma divergência, envie o arquivo de auditoria, sem alterar manualmente os dados para forçar a aprovação.

# Investimentos-governamentais-brasileiros
Investimentos desagregados do governo brasileiro em nível municipal, estadual e federal no ano de 2021.
[README.md](https://github.com/user-attachments/files/35754398/README.md)
# Investimentos federais de 2021 — Pipeline reproduzível (MIP-SC)

Este repositório reúne em **um único script R** a coleta, o tratamento, a conciliação contábil, a tradução de classificações e a exportação dos investimentos orçamentários da União em **2021**, classificados no **Grupo de Natureza da Despesa 4 (GND 4 — Investimentos)**. A fonte primária é a **Matriz de Saldos Contábeis (MSC) orçamentária do Siconfi**, consultada diretamente por API.

O pipeline substitui a sequência de Scripts 01–12 usada durante o desenvolvimento. Os testes exploratórios, as versões que apresentaram erros e os diagnósticos intermediários foram consolidados em uma única execução com controles automáticos. A coleta utiliza o método de consulta que funcionou no **Script 02B corrigido**.

> **Escopo:** despesas orçamentárias do exercício de 2021. O total inclui aplicações diretas e outras modalidades, como transferências. Portanto, **não equivale automaticamente à formação bruta de capital fixo federal**, nem ao investimento realizado em Santa Catarina. O código de órgão da MSC não indica, por si só, a localização do investimento.

## 1. Conteúdo do repositório

```text
Investimentos federais/
├── README.md
├── .gitignore
├── 02_Dicionarios/
│   ├── TRADUTOR_SUBELEMENTOS_FEDERAIS_2021.xlsx
│   └── DICIONARIO_CLASSIFICACOES_FEDERAIS_2021.csv
└── 06_Scripts/
    └── 00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R
```

As pastas `01_Dados_Brutos`, `03_Dados_Tratados`, `04_Auditoria` e `05_Resultados_Finais` são criadas automaticamente. Seus conteúdos são gerados durante a execução e **não precisam ser enviados ao GitHub**. O arquivo `.gitignore` já trata essa exclusão.

O tradutor de subelementos contém **18 códigos específicos**, com descrições documentadas em classificador federal de **2017**. O dicionário contém as **28 funções, 78 subfunções, 12 modalidades e 23 elementos** usados na versão consolidada. As descrições históricas **não foram integralmente reconfirmadas para 2021**: o uso deve preservar essa ressalva.

## 2. Requisitos

- R e RStudio (recomendado R 4.1 ou posterior);
- Conexão com a internet para a **primeira** execução completa;
- Pacotes R: `httr`, `jsonlite`, `data.table`, `readxl`, `openxlsx`.

Para instalar as dependências no RStudio:

```r
install.packages(c("httr", "jsonlite", "data.table", "readxl", "openxlsx"))
```

## 3. Configuração e execução

O pipeline utiliza por padrão a **pasta de trabalho atual** (`getwd()`), isto é, a raiz do repositório. Isso evita publicar caminhos pessoais no GitHub. Para executar em outra pasta, use `--raiz` ou configure a variável de ambiente `MIP_FEDERAL_RAIZ`. Exemplo genérico de caminho Windows:

```text
C:\Users\SEU_USUARIO\Desktop\Projeto atualização da MIP\R\Investimentos federais
```

### Opção A — RStudio (mais simples)

Abra o RStudio, ajuste a pasta de trabalho para a raiz do repositório e execute:

```r
setwd("C:/Users/SEU_USUARIO/Desktop/Projeto atualização da MIP/R/Investimentos federais")
source("06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R")
```

O modo padrão é `completo`: **reutiliza os arquivos do cache validado**, baixa somente o que faltar e segue até o Excel final.

### Opção B — Reprocessar só os dados já coletados, sem internet

Se os arquivos originais do Script 02B estiverem completos em `01_Dados_Brutos/SICONFI_MSC_FEDERAL_2021_CORRIGIDO`, execute no **terminal** da pasta do projeto:

```bash
Rscript "06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R" --modo=cache
```

Esse é o modo recomendado para **reproduzir a base a partir do cache existente**. A execução interromperá com erro se faltar alguma página.

### Opção C — Clonar o repositório e coletar novamente

```bash
Rscript "06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R" --modo=completo --raiz="C:/caminho/para/Investimentos federais"
```

A API é consultada em páginas de até 1.000 registros, respeitando um intervalo mínimo de **1,3 segundo** entre chamadas. Há tentativas de repetição em falhas transitórias e salvamento por página, permitindo retomada após interrupções. Os dados brutos são preservados; não há necessidade de refazer páginas válidas.

**Controle de reprodutibilidade:** por padrão, `--controles-estritos=sim` exige os quantitativos encontrados na versão original da coleta de 2021. Se o Tesouro revisar as séries históricas, a rotina interromperá a exportação em vez de afirmar falsamente que o resultado é idêntico. Para investigar uma nova versão da API, pode-se executar com `--controles-estritos=nao`, mantendo **obrigatória** a conciliação com o RREO; documente qualquer divergência antes de substituir a base de referência.

## 4. O que o pipeline faz

1. **Extrai a MSC federal:** `id_ente=1`, `an_referencia=2021`, `co_tipo_matriz=MSCC`, `id_tv=period_change`, classes contábeis 5 e 6 e os 12 meses do ano; salva todas as páginas em RDS e verifica offsets, quantidade e identificação da resposta.
2. **Seleciona candidatos ao GND 4:** mantém naturezas completas de oito dígitos cujo segundo dígito é `4`, sem somar prematuramente as diferentes contas contábeis.
3. **Concilia os estágios da despesa:** separa movimentos credores e devedores e utiliza a regra anual de encerramento identificada nos scripts originais.
4. **Confronta os totais com o RREO:** compara empenhado, liquidado e pago do exercício com a edição republicada do RREO da União, dezembro de 2021, incluindo despesas intraorçamentárias.
5. **Agrega sem perder dimensões:** preserva órgão, função, subfunção, natureza, fonte, ano da fonte, marcador educação/saúde e complemento da fonte, além da contagem de registros da MSC.
6. **Traduz códigos:** aplica correspondência exata das classificações e dos 18 subelementos específicos; desdobramentos terminados em `00` permanecem sem descrição específica.
7. **Entrega um Excel neutro:** dados detalhados e resumos, com filtros, cabeçalhos simples, sem preenchimentos azuis/vermelhos, sem valores negativos coloridos, além de uma planilha de auditoria separada.

### Regra contábil aplicada

Com movimentos líquidos `C - D` das contas de execução do crédito empenhado:

| Indicador | Contas selecionadas |
|---|---|
| Empenhado | `622130400` + `622130500` + `622130600` + `622130700` |
| Liquidado | `622130400` + `622130700` |
| Pago | `622130400` |

Essas regras reproduziram numericamente os totais oficiais de 2021 dentro do arredondamento do RREO, que publica os dados em milhares de reais. **Não somar novamente as contas 6.3.x de restos a pagar de exercícios anteriores.** A conciliação nacional não valida automaticamente cada linha desagregada; a interpretação deve respeitar o PCASP e a natureza dos registros da MSC.

## 5. Arquivos produzidos

O arquivo principal a utilizar e enviar após rodar o pipeline é:

**Nome exato:** `INVESTIMENTOS_FEDERAIS_BRASIL_2021_CONSOLIDADO_FINAL.xlsx`

**Pasta:**

```text
<RAIZ_DO_PROJETO>\05_Resultados_Finais
```

O relatório de conferência é:

**Nome exato:** `AUDITORIA_PIPELINE_FEDERAL_2021.xlsx`

**Pasta:** `04_Auditoria` na mesma raiz.

O log chama-se `LOG_PIPELINE_FEDERAL_2021.txt`, também em `04_Auditoria`. Os dados tratados ficam em `03_Dados_Tratados` e as respostas originais da API em `01_Dados_Brutos/SICONFI_MSC_FEDERAL_2021_CORRIGIDO`.

### Abas do Excel final

| Aba | Conteúdo |
|---|---|
| `Investimentos_Detalhados` | Despesa por combinação das dimensões originais e valores empenhados, liquidados e pagos |
| `Resumo_Orgao` | Investimentos por **código agregado** de órgão da MSC |
| `Resumo_Natureza` | Despesas por natureza, modalidade, elemento e subelemento |
| `Resumo_Funcao` | Investimentos por função |
| `Resumo_Modalidade` | Investimentos por modalidade de aplicação |
| `Metodologia` | Fonte, regras e limitações |

**Diferença intencional em relação ao arquivo `INVESTIMENTOS_FEDERAIS_2021_FINAL_FINAL.xlsx`:** a versão mais antiga tinha **cinco abas e 23 colunas** no detalhe, mas perdeu dimensões de rastreabilidade na reorganização. O pipeline gera uma versão **mais completa**, com a aba `Resumo_Orgao` e as colunas `ano_fonte_recursos`, `educacao_saude`, `complemento_fonte` e `registros_msc`. Os valores financeiros não são alterados. Portanto, não se espera identidade binária nem a mesma ordem de linhas/abas com aquele arquivo antigo.

## 6. Valores de controle da execução de referência

| Indicador | Valor |
|---|---:|
| Consultas mensais / por classe | 24 (12 meses × 2 classes) |
| Páginas recuperadas | 1.094 |
| Registros contábeis brutos | 1.082.474 |
| Registros candidatos ao GND 4 | 134.737 |
| Registros consolidados | 2.125 |
| Naturezas distintas | 61 |
| Registros com subelemento específico | 1.126 |
| Registros sem desdobramento (`00`) | 999 |
| Empenhado | R$ 46.126.852.711,63 |
| Liquidado | R$ 17.127.036.784,43 |
| Pago | R$ 16.885.924.760,56 |

Os valores de referência acima refletem a extração histórica auditada anteriormente. O script verifica esses controles, reconstrói os resumos e interrompe a entrega se a diferença em relação ao **RREO** ultrapassar R$ 1.000.

## 7. Limitações metodológicas

- Os 18 rótulos específicos são baseados em classificador federal de **2017**; a continuidade textual de todas as nomenclaturas em **2021 ainda precisa de validação histórica individual**.
- Os `999` registros com subelemento `00` **não podem ser tratados como subelemento identificado**.
- O código `poder_orgao` retornado pela MSC é uma identificação agregada na fonte; não substitui cadastro detalhado de unidades orçamentárias/gestoras.
- A base não informa de forma inequívoca **UF ou município de realização** do investimento.
- O GND 4 compreende despesas em diversas **modalidades de aplicação**, incluindo transferências. A integração com investimentos estaduais e municipais deve tratar a possibilidade de dupla contagem de transferências.
- O recorte corresponde à **despesa orçamentária do exercício**; não devem ser somados, por fora, pagamentos de restos a pagar de exercícios anteriores.
- A conciliação agregada com o RREO **não prova** que todos os subdetalhamentos por função, órgão ou natureza foram validados externamente.

## 8. Fontes e referências

- [Documentação da API Siconfi](https://apidatalake.tesouro.gov.br/docs/siconfi/).
- [Endpoint MSC orçamentária](https://apidatalake.tesouro.gov.br/ords/siconfi/tt/msc_orcamentaria).
- [RREO da União — dezembro de 2021 (republicação)](https://cdn.tesouro.gov.br/sistemas-internos/apex/producao/sistemas/thot/arquivos/publicacoes/42574_1335100/RREOdez2021%20%28republicac%C2%B8a~o%29.pdf), Anexo 1 (valores em R$ mil).
- [Classificação orçamentária da despesa — União, 2017](https://proplad.furg.br/images/Clasifica%C3%A7%C3%A3o_Or%C3%A7ament%C3%A1ria_da_Despesa_2017.pdf) (base histórica dos subelementos; vigência textual para 2021 pendente).

## 9. Testes e reprodutibilidade

O código foi consolidado e suas entradas/dicionários foram comparados com os arquivos fornecidos do projeto. **Não foi possível executar a rotina completa em R neste ambiente**, nem fazer uma nova extração da API daqui. A validação operacional definitiva deve ser feita no RStudio com o cache de 2021, verificando os arquivos de saída e o log.

Se ocorrer erro, não altere os RDS brutos para contornar a verificação: preserve o log e investigue a causa. Os resultados devem ser divulgados com as ressalvas metodológicas acima.

[README.md](https://github.com/user-attachments/files/35754672/README.md)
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

[README.md](https://github.com/user-attachments/files/35755207/README.md)
# Investimentos estaduais do Brasil — 2021 | Pipeline unificado (MIP-SC)

Repositório de reprodução da base de **despesas orçamentárias classificadas como investimentos (GND 4)** dos governos estaduais e do Distrito Federal em 2021, preparada para a atualização da Matriz Insumo-Produto de Santa Catarina (MIP-SC).

O projeto unifica as operações que determinaram a **planilha de referência** `INVESTIMENTOS_ESTADUAIS_BRASIL_2021_SUBELEMENTOS_COMPLEMENTADOS(2).xlsx`, desenvolvidas ao longo dos Scripts 01 a 26. O novo pipeline foi organizado como uma rotina única, com dicionários versionados, conferências de integridade e exportações reproduzíveis. **A equivalência com a planilha de referência depende de executar o pipeline com as mesmas fontes, versões e caches históricos de 2021.**

> **Status metodológico:** base *consolidada com ressalvas*. Os testes aritméticos internos e a comparação com uma planilha anterior **não são prova de cobertura integral ou de conciliação oficial** das 27 UFs. Há ressalvas para Ceará, Rio Grande do Sul e outras divergências em relação ao RREO.

## 1. Produto esperado

| Característica | Referência |
|---|---:|
| Ano | 2021 |
| Unidades da Federação | 27 |
| Registros detalhados | 12.555 |
| Registros provenientes do CE (fonte parcial) | 6.551 |
| Registros das demais 26 UFs | 6.004 |
| Colunas na tabela detalhada | 28 |
| Abas | 5 |
| Total empenhado (R$) | 75.336.540.785,47 |
| Total liquidado (R$) | 47.000.815.152,30 |
| Total pago (R$) | 42.348.736.358,59 |

As cinco abas do Excel são `Investimentos_Detalhados`, `Resumo_UF`, `Resumo_Funcao`, `Resumo_Modalidade` e `Metodologia`. A ordem e o nome das 28 colunas são definidos em `04_Auditoria/Referencias_2021/ESQUEMA_REFERENCIA_2021.csv`.

Os valores acima são **os valores observados na planilha enviada**, e não estimativas independentes do total integral da despesa de investimento dos estados.

## 2. Estrutura do repositório

```text
Investimento/
├── 06_Scripts/
│   └── 00_PIPELINE_UNIFICADO_INVESTIMENTOS_ESTADUAIS_2021.R
├── 02_Dicionarios/
│   ├── DICIONARIO_CLASSIFICACOES_ESTADUAIS_2021.csv
│   └── TRADUTOR_SUBELEMENTOS_ESTADUAIS_2021.csv
├── 04_Auditoria/
│   └── Referencias_2021/
│       ├── CONTROLE_REFERENCIA_UF_2021.csv
│       ├── CONTROLE_REFERENCIA_FUNCAO_2021.csv
│       ├── CONTROLE_REFERENCIA_MODALIDADE_2021.csv
│       ├── CONTROLE_REFERENCIA_NATUREZA_2021.csv
│       ├── CONTROLE_REFERENCIA_ORGAO_2021.csv
│       ├── METODOLOGIA_REFERENCIA_2021.csv
│       └── ESQUEMA_REFERENCIA_2021.csv
├── README.md
└── .gitignore
```

Os arquivos brutos não são incluídos no ZIP nem devem ser versionados automaticamente no GitHub. Eles permanecem no computador em `01_Dados_Brutos`. O CSV parcial de CE deve ser obtido e mantido com a sua origem documentada.

## 3. Pré-requisitos

- R 4.1 ou posterior (usa `|>`), RStudio recomendado.
- Pacotes R: `dplyr`, `tidyr`, `readr`, `readxl` e `openxlsx`.
- Pacote `tesouror` **somente** para a coleta opcional de caches não encontrados.
- Acesso aos **312 caches mensais da MSC** das 26 UFs processadas pela MSC, exceto CE. O formato esperado é `list(dados=<data.frame>, meta=<list>)`, conforme Scripts 08/10.
- Arquivo `CE_2021_INVESTIMENTOS_RECUPERACAO_PARCIAL.csv`, na raiz `Investimento/`, utilizado nos Scripts 11/18. **Ele é parcial; não foi inventado nem reconstruído pela rotina.**

Instale os pacotes necessários, uma única vez:

```r
install.packages(c("dplyr", "tidyr", "readr", "readxl", "openxlsx"))
# Se for utilizar MODO COLETAR:
install.packages("tesouror")
```

### Pastas de dados necessárias

```text
Investimento/
├── 01_Dados_Brutos/
│   └── Estaduais_2021/
│       ├── GND4_11_2021_01.rds
│       ├── ...
│       └── GND4_53_2021_12.rds
└── CE_2021_INVESTIMENTOS_RECUPERACAO_PARCIAL.csv
```

Os arquivos SC `01_Dados_Brutos/MSC_SC_2021_01.rds` até `_12.rds` também são reconhecidos como alternativa de leitura se o respectivo cache mensal `GND4_42_2021_MM.rds` faltar. **Um arquivo ausente ou inválido de outro estado nunca é tratado como zero.**

## 4. Como executar no RStudio

Extraia o ZIP mantendo a estrutura de subpastas dentro de:

`C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento`

Execute a partir de qualquer pasta:

```r
Sys.setenv(MIP_ESTADOS_RAIZ =
  "C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento")
Sys.setenv(MIP_ESTADOS_MODO = "CACHE")

source(file.path(Sys.getenv("MIP_ESTADOS_RAIZ"),
  "06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_ESTADUAIS_2021.R"),
  encoding = "UTF-8")
```

**Modos disponíveis:** `CACHE` (padrão, reconstrói a partir dos caches existentes sem API); `COLETAR` (reconsulta via `tesouror` somente caches ausentes/inválidos, preservando os existentes); `PROCESSADO` (modo auxiliar para verificar uma base intermediária já gerada, `03_Dados_Tratados/INVESTIMENTOS_ESTADUAIS_2021_SCRIPT18_CORRIGIDO.csv`, dispensando o processamento mensal). **Somente CACHE/COLETAR efetivamente refazem os estágios contábeis a partir dos dados mensais.** O modo `PROCESSADO` não deve ser descrito como reprodução integral desde a fonte bruta.

Se um cache inválido já existir em disco, o modo `COLETAR` **não o sobrescreve silenciosamente**. Faça uma cópia do original, investigue o problema e somente então substitua ou mova esse arquivo para outra pasta.

## 5. Metodologia resumida

### 5.1 MSC dos demais estados e DF

A rotina lê 12 meses por UF, da MSC Orçamentária do Tesouro Nacional/Siconfi, `MSCC`, classe contábil `6`, `period_change`, com filtro de despesas cuja natureza inicia por `44` (investimentos, GND 4). Usa os movimentos com **crédito positivo e débito negativo** nas contas contábeis do grupo 6.2.2.1.3:

| Estágio | Saldo anual das contas contábeis |
|---|---|
| Empenhado | `622130100` + `622130200` + `622130300` + `622130400` + `622130500` + `622130600` + `622130700` |
| Liquidado | `622130300` + `622130400` + `622130700` |
| Pago | `622130400` |

Os valores são agrupados por `ano`, `UF`, `poder_orgao`, `funcao`, `subfuncao` e `natureza_despesa`, seguindo a lógica central do Script 10. Mantêm-se as modalidades de transferência, valores negativos e anomalias de classificação para auditoria. **As três colunas são estágios da mesma execução orçamentária e nunca devem ser somadas entre si.** Pagamentos de restos a pagar de exercícios anteriores não são automaticamente abrangidos.

### 5.2 Ceará (CE)

Para CE, a fonte utilizada na referência foi uma exportação **parcial** do portal Ceará Transparente, recuperada de um arquivo anterior. A rotina aplica o filtro de ano e grupo `INVESTIMENTOS` e agrega por secretaria, órgão, função, subfunção, programa, ação, região, natureza textual e fonte de recursos, como no Script 18. Os códigos MSC indisponíveis são deixados em branco.

**A fonte CE não se torna integral porque as 6.551 linhas e seus valores reproduziram a planilha de referência.** O CSV histórico de origem continua obrigatório para reprodução; sem ele, o pipeline bloqueia a publicação.

### 5.3 Dicionários

Os dois CSVs de `02_Dicionarios` foram extraídos **das classificações já presentes no Excel final enviado**, exclusivamente para reproduzir sua nomenclatura. **Não equivalem a validação histórica independente em atos normativos oficiais**. O tradutor dos subelementos usa a chave `UF + natureza_despesa` (código completo), para preservar diferenças de denominação que aparecem na própria referência. Não são imputadas descrições quando não há correspondência.

### 5.4 Auditoria e RREO

O pipeline compara, antes de liberar o arquivo final, as somas e quantidades de registros por **UF, função, modalidade, natureza da despesa e órgão** com os controles derivados do arquivo de referência. As verificações são feitas a centavos, com tolerância agregada de R$ 0,05 para efeitos de aritmética de ponto flutuante.

Quando disponível, o arquivo `03_Dados_Tratados/INVESTIMENTOS_ESTADUAIS_2021_SCRIPT15_CONCILIACAO_RREO.xlsx` permite incluir o confronto histórico com o RREO na auditoria. O Excel analítico **não é alterado para forçar conciliação**. Comparar a MSC com o RREO exige verificar escopo institucional, linhas regulares/intraorçamentárias e competência; diferenças pequenas não certificam conformidade.

Se alguma referência divergir, **a auditoria é gerada e o Excel final não é publicado**. Verifique o relatório antes de modificar qualquer fonte ou código.

## 6. Saídas: nomes e pastas exatos

| Arquivo | Pasta | Uso |
|---|---|---|
| `INVESTIMENTOS_ESTADUAIS_BRASIL_2021_SUBELEMENTOS_COMPLEMENTADOS.xlsx` | `05_Resultados_Finais/` | **Excel final a enviar para conferência** |
| `AUDITORIA_PIPELINE_UNIFICADO_INVESTIMENTOS_ESTADUAIS_2021.xlsx` | `04_Auditoria/` | **Auditoria a enviar para conferência** |
| `INVESTIMENTOS_ESTADUAIS_BRASIL_2021_DETALHADOS_REPRODUZIDOS.csv` | `05_Resultados_Finais/` | Base analítica CSV |
| `INVESTIMENTOS_ESTADUAIS_BRASIL_2021_DETALHADOS_REPRODUZIDOS.rds` | `05_Resultados_Finais/` | Objeto R reproduzido |

Todos os caminhos são relativos à pasta-raiz `Investimento` informada na configuração `MIP_ESTADOS_RAIZ`. O Excel é gerado em **estilo neutro** (sem azul ou números negativos em vermelho); a aparência visual não precisa ser idêntica à do arquivo recebido, mas as 5 abas e a sequência das 28 colunas são preservadas.

## 7. Limitações que permanecem

- **CE**: a exportação detalhada é parcial. A base não representa o total exaustivo do estado.
- **RS**: os Scripts 21–23 examinaram a fonte da CAGE, a MSC e o RREO; persistem diferenças relativas às fases, competência e restos a pagar. O pipeline **não transforma o diagnóstico em ajuste financeiro automático**.
- **AP, AL, RN, AC**: divergências relevantes com o RREO permanecem pendentes de verificação de abrangência e classificação.
- **AL**: a ocorrência de natureza `44900299`/elemento `02` continua registrada, sem classificação inventada.
- **Órgãos/território**: `poder_orgao` da MSC pode ser um código agregado, não uma secretaria específica; a UF indica o governo declarante, não necessariamente o território beneficiado pelo investimento.
- **Investimento GND 4** não é automaticamente igual à formação bruta de capital fixo e inclui modalidades de transferência.
- Os testes de reprodução são **testes internos contra uma referência**, não auditoria independente das fontes oficiais.

## 8. Como os Scripts 01–26 foram incorporados

| Fase histórica | Papel no pipeline unificado |
|---|---|
| 01–06 | Exploração e testes com SC; o cálculo contábil definitivo substitui os testes preliminares |
| 07–10 | Teste de extração e coleta nacional; leitura e verificação de caches, cálculo das contas `622130100`–`700` |
| 11–14 | Integração do CE, seleção das 28 colunas, dicionários, preservação de dados e resumos |
| 15–16 | Confronto diagnóstico com RREO, sem substituição de valores |
| 17–20 | Consolidação dos valores, recuperação do detalhamento CE e complementações textuais |
| 21–23 | Auditoria investigativa RS/CAGE/MSC/RREO — **não incorporada como recálculo de valores**, pois não alterou a base de referência |
| 24–26 | Controles agregados, restrições metodológicas e recuperação de dimensões CE; substituídos por comparações reprodutíveis |

Em outras palavras, a rotina nova **reproduz a transformação que conduz ao Excel**, não executa novamente cada diagnóstico exploratório histórico. Reexecutar toda a investigação CAGE do RS exigiria os ZIPs originais e um projeto de auditoria adicional.

## 9. Testes e política de publicação

Foram conferidos o esquema do Excel de referência, as 12.555 linhas, os dicionários e os controles exportados. **Este ambiente não dispõe de execução R nem dos 312 caches e CSV CE usados em seu computador; portanto, a execução ponta a ponta ainda precisa ser testada no RStudio.** Não publique o script como validado em produção antes da execução e da conferência dos dois arquivos finais.

Fontes documentadas nos scripts históricos:

- [Siconfi / Tesouro Nacional](https://siconfi.tesouro.gov.br/siconfi/index.jsf)
- [MTO 2021 — natureza da despesa](https://www1.siop.planejamento.gov.br/mto/doku.php/mto2021:cap4)
- [Ceará Transparente](https://cearatransparente.ce.gov.br/)
- [CAGE/RS — despesas do Estado em 2021](https://dados.rs.gov.br/dataset/despesas-do-estado-em-2021)

---

**Projeto MIP-SC — base de investimentos dos estados em 2021.** Reprodução com rastreabilidade e limitações explicitadas.



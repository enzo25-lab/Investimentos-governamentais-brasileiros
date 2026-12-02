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



# ==============================================================================
# PIPELINE UNIFICADO — INVESTIMENTOS FEDERAIS, 2021 | PROJETO MIP-SC
# ==============================================================================
# Origem: Siconfi / Matriz de Saldos Contabeis orcamentaria (MSCC), Uniao,
# ano-base 2021, classes 5 e 6, tipo de valor "period_change".
# Construcao consolidada dos procedimentos validados nos Scripts 01–12.
# OBSERVACAO: os Scripts 02 e 02A eram tentativas/diagnosticos; a extracao
# operacional aqui segue o Script 02B corrigido.
#
# MODO padrao = completo: usa cache local valido e consulta a API somente
# para paginas/blocos faltantes. MODO cache = NAO acessa a API.
#
# Rscript 06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R \
#         --modo=cache
# Rscript 06_Scripts/00_PIPELINE_UNIFICADO_INVESTIMENTOS_FEDERAIS_2021.R \
#         --modo=completo --raiz="C:/.../Investimentos federais"
#
# REQUER: 02_Dicionarios/TRADUTOR_SUBELEMENTOS_FEDERAIS_2021.xlsx
#         02_Dicionarios/DICIONARIO_CLASSIFICACOES_FEDERAIS_2021.csv
#
# RESULTADOS PRINCIPAIS (nomes EXATOS):
#   05_Resultados_Finais/INVESTIMENTOS_FEDERAIS_BRASIL_2021_CONSOLIDADO_FINAL.xlsx
#   04_Auditoria/AUDITORIA_PIPELINE_FEDERAL_2021.xlsx
#
# O Excel final conserva as classificacoes e valores originais, usa estilo
# neutro e RECUPERA as dimensoes ano_fonte_recursos, educacao_saude,
# complemento_fonte e registros_msc que se perderam em uma versao de layout.
# Nao atribui UF de destino ou nome de orgao nao identificado na MSC.
# Nao presume validacao historica das descricoes do classificador de 2017.
# ==============================================================================

# ---- CONFIGURACAO -------------------------------------------------------------
RAIZ_PADRAO <- getwd()  # execute na raiz do repositorio; use --raiz para outro diretorio
args <- commandArgs(trailingOnly = TRUE)
ler_arg <- function(prefixo, padrao) {
  z <- args[startsWith(args, paste0(prefixo, "="))]
  if (length(z) > 1L) stop("Argumento repetido: ", prefixo)
  if (!length(z)) return(padrao)
  substring(z, nchar(prefixo) + 2L)
}
RAIZ <- normalizePath(ler_arg("--raiz", Sys.getenv("MIP_FEDERAL_RAIZ", RAIZ_PADRAO)),
                      winslash = "/", mustWork = FALSE)
MODO <- tolower(ler_arg("--modo", "completo"))
if (!MODO %in% c("completo", "cache"))
  stop("--modo deve ser 'completo' ou 'cache'.")
# Padrao estrito: impede que uma versao revisada da API seja apresentada
# como reproducao EXATA da base originalmente auditada.
ESTRITO <- tolower(ler_arg("--controles-estritos", "sim")) == "sim"
ANO <- 2021L
ENTE <- 1L
MATRIZ <- "MSCC"
ENDPOINT <- "https://apidatalake.tesouro.gov.br/ords/siconfi/tt/msc_orcamentaria"
CLASSES <- c(5L, 6L)
MESES <- seq_len(12L)
TIPO_VALOR <- "period_change"
TAMANHO_PAGINA <- 1000L
INTERVALO_API <- 1.3
TENTATIVAS <- 5L

DIR_RAW <- file.path(RAIZ, "01_Dados_Brutos", "SICONFI_MSC_FEDERAL_2021_CORRIGIDO")
DIR_DIC <- file.path(RAIZ, "02_Dicionarios")
DIR_TRAT <- file.path(RAIZ, "03_Dados_Tratados")
DIR_AUD <- file.path(RAIZ, "04_Auditoria")
DIR_FINAL <- file.path(RAIZ, "05_Resultados_Finais")
for (p in c(DIR_RAW, DIR_DIC, DIR_TRAT, DIR_AUD, DIR_FINAL,
            file.path(RAIZ, "06_Scripts"))) {
  dir.create(p, showWarnings = FALSE, recursive = TRUE)
}
ARQ_TRAD <- file.path(DIR_DIC, "TRADUTOR_SUBELEMENTOS_FEDERAIS_2021.xlsx")
ARQ_DIC <- file.path(DIR_DIC, "DICIONARIO_CLASSIFICACOES_FEDERAIS_2021.csv")
ARQ_CANDIDATOS <- file.path(DIR_TRAT, "FEDERAL_2021_GND4_CANDIDATOS_CONTABEIS.rds")
ARQ_AGREGADO <- file.path(DIR_TRAT, "INVESTIMENTOS_FEDERAIS_2021_CONSOLIDADOS_PIPELINE.rds")
ARQ_FINAL <- file.path(DIR_FINAL, "INVESTIMENTOS_FEDERAIS_BRASIL_2021_CONSOLIDADO_FINAL.xlsx")
ARQ_AUD <- file.path(DIR_AUD, "AUDITORIA_PIPELINE_FEDERAL_2021.xlsx")
ARQ_LOG <- file.path(DIR_AUD, "LOG_PIPELINE_FEDERAL_2021.txt")
for (p in c("httr", "jsonlite", "data.table", "readxl", "openxlsx")) {
  if (!requireNamespace(p, quietly = TRUE)) {
    stop("Pacote R ausente: ", p,
         ". Instale com: install.packages('", p, "')")
  }
}
if (!file.exists(ARQ_TRAD)) stop("Tradutor nao encontrado: ", ARQ_TRAD)
if (!file.exists(ARQ_DIC)) stop("Dicionario nao encontrado: ", ARQ_DIC)

logar <- function(...) {
  mensagem <- paste(format(Sys.time(), "%Y-%m-%d %H:%M:%S"),
                    paste(..., collapse = " "), sep = " | ")
  cat(mensagem, "\n")
  cat(mensagem, "\n", file = ARQ_LOG, append = TRUE)
}
logar("INICIO", "MODO=", MODO, "ESTRITO=", ESTRITO, "RAIZ=", RAIZ)

# ---- AUXILIARES DE INTEGRIDADE ------------------------------------------------
normalizar <- function(x) {
  z <- trimws(as.character(x))
  z[z %in% c("", "NA", "NULL", "null", "None") | is.na(z)] <- NA_character_
  sub("\\.0+$", "", z)
}
codigo <- function(x, digitos = NA_integer_) {
  z <- normalizar(x)
  if (is.finite(digitos)) {
    valido <- !is.na(z)
    z[valido] <- paste0(strrep("0", pmax(0L, digitos - nchar(z[valido]))), z[valido])
  }
  z
}
valor_numerico <- function(x) suppressWarnings(as.numeric(normalizar(x)))
sem_descricao <- function(x) is.na(x) | !nzchar(trimws(as.character(x)))
quase <- function(a, b, tolerancia = 0.02) {
  is.finite(a) && is.finite(b) && abs(a - b) <= tolerancia
}
salvar_rds_atomico <- function(obj, destino) {
  temp <- paste0(destino, ".tmp")
  saveRDS(obj, temp, compress = "gzip")
  if (file.exists(destino)) file.remove(destino)
  if (!file.rename(temp, destino)) stop("Falha ao salvar: ", destino)
}

# ---- EXTRACAO SICONFI COM RETOMADA (02B) --------------------------------------
ultimo_acesso <- as.POSIXct("2000-01-01", tz = "UTC")
consultar_api <- function(parametros) {
  for (tentativa in seq_len(TENTATIVAS)) {
    espera <- INTERVALO_API - as.numeric(difftime(Sys.time(), ultimo_acesso, units = "secs"))
    if (is.finite(espera) && espera > 0) Sys.sleep(espera)
    ultimo_acesso <<- Sys.time()
    retorno <- tryCatch(
      httr::GET(ENDPOINT, query = parametros, httr::timeout(120),
                httr::user_agent("MIP-SC / federal 2021 / pipeline reproduzivel")),
      error = function(e) e)
    if (!inherits(retorno, "error")) {
      status <- httr::status_code(retorno)
      if (status == 200L) {
        obj <- tryCatch(jsonlite::fromJSON(
          httr::content(retorno, as = "text", encoding = "UTF-8"),
          simplifyVector = FALSE), error = function(e) e)
        if (!inherits(obj, "error") && is.list(obj) && is.list(obj$items)) {
          return(list(metodo = "GET_QUERY_02B", params = parametros,
                      url = as.character(retorno$url), status = status, obj = obj))
        }
        problema <- if (inherits(obj, "error")) conditionMessage(obj) else "JSON sem items"
      } else {
        problema <- paste("HTTP", status)
        if (!status %in% c(429L, 500L, 502L, 503L, 504L))
          stop("Requisicao rejeitada: ", problema,
               " | parametros: ", paste(unlist(parametros), collapse = "/"))
      }
    } else {
      problema <- conditionMessage(retorno)
    }
    logar("Tentativa", tentativa, "falhou:", problema)
    if (tentativa < TENTATIVAS) Sys.sleep(min(30, 2^tentativa))
  }
  stop("Falha persistente na API: ", problema)
}
validar_pagina <- function(resposta, parametros, arquivo) {
  if (!is.list(resposta) || !identical(resposta$metodo, "GET_QUERY_02B") ||
      !identical(resposta$params, parametros) ||
      !identical(as.integer(resposta$status), 200L) ||
      !is.list(resposta$obj$items) || !length(resposta$obj$items)) {
    stop("Cache da pagina invalido ou vazio: ", arquivo)
  }
  itens <- resposta$obj$items
  for (item in itens) {
    if (!is.null(item$cod_ibge) && normalizar(item$cod_ibge) != as.character(ENTE))
      stop("Ente inesperado em: ", arquivo)
    if (!is.null(item$exercicio) && normalizar(item$exercicio) != as.character(ANO))
      stop("Exercicio inesperado em: ", arquivo)
    if (!is.null(item$mes_referencia) &&
        suppressWarnings(as.integer(item$mes_referencia)) != parametros$me_referencia)
      stop("Mes inesperado em: ", arquivo)
  }
  invisible(TRUE)
}
extrair_bloco <- function(mes, classe) {
  chave <- sprintf("MSC_%d_%02d_CL%d_%s", ANO, mes, classe, TIPO_VALOR)
  pasta <- file.path(DIR_RAW, chave)
  dir.create(pasta, showWarnings = FALSE, recursive = TRUE)
  fim <- file.path(pasta, "CONCLUIDO.rds")
  if (MODO == "cache" && !file.exists(fim))
    stop("Marcador ausente no modo cache: ", fim)
  pagina <- 1L; offset <- 0L; total <- 0L
  repeat {
    par <- list(id_ente = ENTE, an_referencia = ANO,
                me_referencia = as.integer(mes), co_tipo_matriz = MATRIZ,
                classe_conta = as.integer(classe), id_tv = TIPO_VALOR,
                limit = TAMANHO_PAGINA, offset = as.integer(offset))
    arquivo <- file.path(pasta, sprintf("pagina_%06d.rds", pagina))
    if (file.exists(arquivo)) {
      resposta <- readRDS(arquivo)
    } else {
      if (MODO == "cache") stop("Pagina ausente no modo cache: ", arquivo)
      resposta <- consultar_api(par)
      validar_pagina(resposta, par, arquivo)
      salvar_rds_atomico(resposta, arquivo)
    }
    validar_pagina(resposta, par, arquivo)
    n <- length(resposta$obj$items)
    total <- total + n
    mais <- isTRUE(resposta$obj$hasMore) ||
      identical(tolower(as.character(resposta$obj$hasMore)), "true")
    if (!mais) break
    if (n != TAMANHO_PAGINA)
      stop("Pagina intermediaria com tamanho inesperado em ", arquivo)
    offset <- offset + n
    pagina <- pagina + 1L
    if (pagina > 100000L) stop("Limite de seguranca de paginacao excedido")
  }
  paginas_no_disco <- list.files(pasta, pattern = "^pagina_[0-9]{6}\\.rds$", full.names = TRUE)
  if (length(paginas_no_disco) != pagina)
    stop("Paginas no disco diferentes das recuperadas para ", chave)
  if (file.exists(fim)) {
    meta <- readRDS(fim)
    if (!identical(meta$chave, chave) ||
        as.integer(meta$registros) != total ||
        as.integer(meta$paginas) != pagina || meta$status != "CONCLUIDO")
      stop("Marcador de conclusao diverge dos arquivos: ", fim)
  } else {
    salvar_rds_atomico(list(chave = chave, mes = mes, classe = classe,
                            paginas = pagina, registros = total,
                            status = "CONCLUIDO", metodo = "GET_QUERY_02B",
                            fim = Sys.time()), fim)
  }
  logar(chave, ":", total, "registros |", pagina, "paginas | OK")
  data.table::data.table(mes = mes, classe = classe,
                         registros = total, paginas = pagina,
                         status = "OK", pasta_cache = pasta)
}

controles_api <- data.table::rbindlist(lapply(MESES, function(m)
  data.table::rbindlist(lapply(CLASSES, function(c) extrair_bloco(m, c)))))
if (nrow(controles_api) != 24L || any(controles_api$status != "OK"))
  stop("A extracao nao retornou os 24 blocos completos")
BRUTOS <- sum(controles_api$registros)
if (ESTRITO && BRUTOS != 1082474L)
  stop("Total bruto mudou em relacao a referencia (1.082.474): ", BRUTOS,
       ". Revise a API antes de desativar os controles estritos.")

# ---- LEITURA DOS CACHES E SELECAO GND 4 (SCRIPTS 03/04) -----------------------
partes <- list(); k_parte <- 0L; registros_lidos <- 0L
for (mes in MESES) for (classe in CLASSES) {
  chave <- sprintf("MSC_%d_%02d_CL%d_%s", ANO, mes, classe, TIPO_VALOR)
  pasta <- file.path(DIR_RAW, chave)
  arquivos <- sort(list.files(pasta, pattern = "^pagina_[0-9]{6}\\.rds$", full.names = TRUE))
  for (i in seq_along(arquivos)) {
    resp <- readRDS(arquivos[[i]])
    itens <- resp$obj$items
    DT <- data.table::rbindlist(lapply(itens, as.list), fill = TRUE)
    registros_lidos <- registros_lidos + nrow(DT)
    if (!"natureza_despesa" %in% names(DT))
      stop("natureza_despesa ausente em: ", arquivos[[i]])
    nat <- codigo(DT$natureza_despesa)
    filtro <- !is.na(nat) & grepl("^[0-9]{8}$", nat) & substr(nat, 2, 2) == "4"
    DT <- DT[which(filtro)]
    if (nrow(DT)) {
      DT[, `:=`(mes_consulta = mes, classe_consulta = classe,
                pagina_origem = i)]
      k_parte <- k_parte + 1L
      partes[[k_parte]] <- DT
    }
  }
}
if (registros_lidos != BRUTOS) stop("Divergencia entre cache e leitura da MSC")
if (!length(partes)) stop("Nenhum registro de GND 4 encontrado")
raw_gnd <- data.table::rbindlist(partes, use.names = TRUE, fill = TRUE)
rm(partes); gc(verbose = FALSE)
GND4 <- nrow(raw_gnd)
if (ESTRITO && GND4 != 134737L)
  stop("Candidatos GND 4 diferentes da referencia (134.737): ", GND4)
campos_base <- c("conta_contabil", "natureza_despesa", "natureza_conta", "valor")
if (length(setdiff(campos_base, names(raw_gnd))))
  stop("Campos contabeis ausentes: ", paste(setdiff(campos_base, names(raw_gnd)), collapse = ", "))
raw_gnd[, valor_num := valor_numerico(valor)]
if (any(!is.finite(raw_gnd$valor_num))) stop("Valores GND 4 invalidos")
saveRDS(raw_gnd, ARQ_CANDIDATOS, compress = "xz")
logar("GND4 candidatos:", GND4)

# ---- REGRA CONTABIL DOS ESTAGIOS (SCRIPTS 05–09) ------------------------------
raw_gnd[, `:=`(conta = codigo(conta_contabil),
               natureza = codigo(natureza_despesa),
               lado = toupper(normalizar(natureza_conta)))]
if (any(!raw_gnd$lado %in% c("C", "D"))) stop("natureza_conta diferente de C ou D")
if (!identical(sort(unique(raw_gnd$mes_consulta)), 1:12))
  stop("Nao ha cobertura dos 12 meses")
mapa_contas <- data.table::data.table(
  conta = c("622130400", "622130500", "622130600", "622130700"),
  descricao = c("Credito empenhado liquidado pago",
                "Inscritos em RP nao processados a liquidar",
                "Inscritos em RP nao processados em liquidacao",
                "Inscritos em RP processados liquidados"),
  coef_empenhado = c(1L, 1L, 1L, 1L),
  coef_liquidado = c(1L, 0L, 0L, 1L),
  coef_pago = c(1L, 0L, 0L, 0L))
SEL <- raw_gnd[conta %in% mapa_contas$conta]
if (!identical(sort(unique(SEL$conta)), sort(mapa_contas$conta)))
  stop("Falta alguma conta de encerramento da despesa")
SEL <- merge(SEL, mapa_contas, by = "conta", all.x = TRUE, sort = FALSE)
SEL[, movimento_liquido := data.table::fifelse(lado == "C", valor_num, -valor_num)]
SEL[, valor_empenhado := movimento_liquido * coef_empenhado]
SEL[, valor_liquidado := movimento_liquido * coef_liquidado]
SEL[, valor_pago := movimento_liquido * coef_pago]

rreo <- data.table::data.table(
  estagio = c("Empenhado", "Liquidado", "Pago"),
  rreo_reais = c(46126852000, 17127037000, 16885925000))
calc <- data.table::data.table(
  estagio = c("Empenhado", "Liquidado", "Pago"),
  msc_reais = c(sum(SEL$valor_empenhado),
                sum(SEL$valor_liquidado), sum(SEL$valor_pago)))
confronto <- merge(calc, rreo, by = "estagio", sort = FALSE)
confronto[, `:=`(diferenca = msc_reais - rreo_reais,
                 conciliado = abs(msc_reais - rreo_reais) <= 1000)]
if (any(!confronto$conciliado)) {
  print(confronto)
  stop("MSC nao concilia com RREO (tolerancia de R$ 1.000). Saida final nao sera criada.")
}

# A agregacao usa as OITO dimensoes da origem. Nao reduzir chaves aqui:
# linhas aparentemente duplicadas na planilha antiga diferem em educacao_saude.
chaves <- c("poder_orgao", "funcao", "subfuncao", "natureza",
            "fonte_recursos", "ano_fonte_recursos", "educacao_saude",
            "complemento_fonte")
obrigatorias <- c("poder_orgao", "funcao", "subfuncao", "natureza", "fonte_recursos")
if (length(setdiff(obrigatorias, names(SEL))))
  stop("Dimensoes essenciais ausentes: ", paste(setdiff(obrigatorias, names(SEL)), collapse = ", "))
for (campo in setdiff(chaves, names(SEL))) {
  SEL[, (campo) := NA_character_]
  logar("ALERTA: coluna opcional ausente na fonte:", campo)
}
base <- SEL[, .(valor_empenhado = sum(valor_empenhado),
                valor_liquidado = sum(valor_liquidado),
                valor_pago = sum(valor_pago),
                registros_msc = .N), by = chaves]
if (any(!is.finite(base$valor_empenhado)) ||
    any(!is.finite(base$valor_liquidado)) ||
    any(!is.finite(base$valor_pago))) stop("Valores agregados invalidos")
if (ESTRITO && nrow(base) != 2125L)
  stop("Linhas consolidadas diferem da referencia (2.125): ", nrow(base))
if (!quase(sum(base$valor_empenhado), sum(SEL$valor_empenhado)) ||
    !quase(sum(base$valor_liquidado), sum(SEL$valor_liquidado)) ||
    !quase(sum(base$valor_pago), sum(SEL$valor_pago)))
  stop("Totais do detalhe nao fecham com as contas contabeis")
saveRDS(base, ARQ_AGREGADO, compress = "xz")

# ---- TRADUTORES E CLASSIFICACOES (SCRIPTS 10–12) ------------------------------
dic <- data.table::fread(ARQ_DIC, sep = ";", encoding = "UTF-8",
                         colClasses = "character", na.strings = c("", "NA"))
campos_dic <- c("classificacao", "codigo", "descricao", "origem", "fonte_url")
if (length(setdiff(campos_dic, names(dic)))) stop("Estrutura inesperada do dicionario")
dic[, `:=`(classificacao = normalizar(classificacao), codigo = normalizar(codigo),
           descricao = normalizar(descricao))]
if (anyDuplicated(dic[, paste(classificacao, codigo, sep = ":")]))
  stop("Dicionario com pares classificacao/codigo duplicados")
trad <- data.table::as.data.table(readxl::read_excel(
  ARQ_TRAD, sheet = "Tradutor_Federal_2021", col_types = "text"))
campos_trad <- c("natureza_despesa", "elemento", "subelemento", "descricao_preenchida", "fonte")
if (length(setdiff(campos_trad, names(trad)))) stop("Estrutura inesperada do tradutor")
trad[, natureza_despesa := codigo(natureza_despesa)]
trad[, elemento := codigo(elemento, 2L)]
trad[, subelemento := codigo(subelemento, 2L)]
if (anyDuplicated(trad$natureza_despesa) ||
    any(!grepl("^[0-9]{8}$", trad$natureza_despesa)) ||
    any(substr(trad$natureza_despesa, 5, 6) != trad$elemento) ||
    any(substr(trad$natureza_despesa, 7, 8) != trad$subelemento) ||
    any(trad$subelemento == "00")) stop("Tradutor de subelementos invalido")
if (ESTRITO && nrow(trad) != 18L) stop("Tradutor diferente da referencia de 18 codigos")

base[, natureza_despesa := codigo(natureza)]
base[, `:=`(funcao = codigo(funcao, 2L),
            subfuncao = codigo(subfuncao, 3L),
            elemento = substr(natureza_despesa, 5, 6),
            subelemento = substr(natureza_despesa, 7, 8),
            modalidade = substr(natureza_despesa, 3, 4))]
if (any(!grepl("^[0-9]{8}$", base$natureza_despesa)) ||
    any(substr(base$natureza_despesa, 2, 2) != "4"))
  stop("Naturezas de despesa incorretas ou fora do GND 4")

rotular <- function(tipo, chaves) {
  filtro <- dic[classificacao == tipo]
  mapa <- setNames(as.character(filtro$descricao), as.character(filtro$codigo))
  resultado <- unname(mapa[chaves])
  faltas <- unique(chaves[!is.na(chaves) & (is.na(resultado) | !nzchar(resultado))])
  if (length(faltas))
    stop("Codigo(s) sem descricao no dicionario [", tipo, "]: ", paste(faltas, collapse = ", "))
  as.character(resultado)
}
base[, descricao_funcao := rotular("funcao", funcao)]
base[, descricao_subfuncao := rotular("subfuncao", subfuncao)]
base[, descricao_modalidade := rotular("modalidade", modalidade)]
base[, descricao_elemento := rotular("elemento", elemento)]
chaves_trad <- match(base$natureza_despesa, trad$natureza_despesa)
base[, descricao_subelemento := as.character(trad$descricao_preenchida[chaves_trad])]
base[subelemento == "00", descricao_subelemento := NA_character_]
if (any(base$subelemento != "00" & sem_descricao(base$descricao_subelemento)))
  stop("Existem subelementos especificos sem descricao no tradutor")
if (ESTRITO && sum(base$subelemento != "00") != 1126L)
  stop("Cobertura de subelementos diferente da referencia: ", sum(base$subelemento != "00"))

base[, `:=`(ano = ANO, esfera = "Federal", codigo_ente = "1", ente = "União",
            orgao_responsavel = codigo(poder_orgao),
            tipo_identificacao_orgao = paste(
              "Código agregado da MSC; não equivale necessariamente ao nome",
              "de uma unidade gestora"),
            grupo_despesa = "Investimentos (GND 4)")]
# Preserve a ordem e as dimensoes originalmente coletadas. NAO somar de novo
# as linhas apos remover uma coluna de identificacao.
colunas <- c(
  "ano", "esfera", "codigo_ente", "ente", "orgao_responsavel",
  "tipo_identificacao_orgao", "poder_orgao", "funcao", "descricao_funcao",
  "subfuncao", "descricao_subfuncao", "grupo_despesa", "natureza_despesa",
  "modalidade", "descricao_modalidade", "elemento", "descricao_elemento",
  "subelemento", "descricao_subelemento", "fonte_recursos",
  "ano_fonte_recursos", "educacao_saude", "complemento_fonte",
  "valor_empenhado", "valor_liquidado", "valor_pago", "registros_msc")
detalhe <- base[, ..colunas]
data.table::setorder(detalhe, orgao_responsavel, funcao, subfuncao,
                     natureza_despesa, fonte_recursos, ano_fonte_recursos,
                     educacao_saude, complemento_fonte)

# ---- RESUMOS, CONTROLES E ESTILO NEUTRO ---------------------------------------
resumir <- function(colunas_grupo) {
  resultado <- detalhe[, .(registros = .N,
      empenhado = sum(valor_empenhado),
      liquidado = sum(valor_liquidado),
      pago = sum(valor_pago)), by = colunas_grupo]
  data.table::setorderv(resultado, colunas_grupo)
  resultado
}
resumo_orgao <- resumir("orgao_responsavel")
resumo_natureza <- resumir(c("natureza_despesa", "modalidade", "descricao_modalidade",
  "elemento", "descricao_elemento", "subelemento", "descricao_subelemento"))
resumo_funcao <- resumir(c("funcao", "descricao_funcao"))
resumo_modalidade <- resumir(c("modalidade", "descricao_modalidade"))

# Compor os demonstrativos contabeis de conferencia no arquivo de auditoria.
por_conta <- SEL[, .(registros = .N,
                      creditos = sum(valor_num[lado == "C"]),
                      debitos = sum(valor_num[lado == "D"]),
                      empenhado = sum(valor_empenhado),
                      liquidado = sum(valor_liquidado),
                      pago = sum(valor_pago)), by = .(conta, descricao)]
por_conta[, liquido := creditos - debitos]
data.table::setorder(por_conta, conta)

somas <- vapply(c("valor_empenhado", "valor_liquidado", "valor_pago"),
  function(col) sum(detalhe[[col]]), numeric(1))
for (res in list(resumo_orgao, resumo_natureza, resumo_funcao, resumo_modalidade)) {
  for (par in list(c("empenhado", "valor_empenhado"),
                   c("liquidado", "valor_liquidado"), c("pago", "valor_pago"))) {
    if (!quase(sum(res[[par[[1]]]]), somas[[par[[2]]]]))
      stop("Um resumo nao concilia: ", par[[1]])
  }
}
if (sum(detalhe$registros_msc) != nrow(SEL))
  stop("Contagem de registros MSC nao preservada")

status <- data.table::data.table(
  verificacao = c("Blocos MSC", "Paginas MSC", "Registros brutos",
    "Candidatos GND 4", "Registros de contas selecionadas", "Linhas detalhadas",
    "Naturezas distintas", "Registros com subelemento especifico",
    "Registros sem desdobramento", "Codigos traduzidos", "Empenhado (R$)",
    "Liquidado (R$)", "Pago (R$)", "Concilia com RREO",
    "Resumos fecham", "Validacao historica classificador 2021"),
  resultado = c(24L, sum(controles_api$paginas), BRUTOS, GND4, nrow(SEL),
    nrow(detalhe), data.table::uniqueN(detalhe$natureza_despesa),
    sum(detalhe$subelemento != "00"), sum(detalhe$subelemento == "00"),
    nrow(trad), round(somas[["valor_empenhado"]], 2),
    round(somas[["valor_liquidado"]], 2), round(somas[["valor_pago"]], 2),
    "SIM (tolerancia R$ 1000)", "SIM", "PENDENTE: classificador STN de 2017"))
metodologia <- data.table::data.table(
  tema = c("Fonte", "Exercicio", "Ente", "Recorte", "Consulta",
           "Empenho", "Liquidacao", "Pagamento", "Referencia externa",
           "Transferencias", "Restos a pagar", "Abrangencia geografica",
           "Orgao responsavel", "Subelementos", "Classificacao historica",
           "Consolidacao", "Dimensoes preservadas", "Estilo", "Reproducibilidade"),
  observacao = c(
    "Siconfi (MSC orcamentaria): https://apidatalake.tesouro.gov.br/ords/siconfi/tt/msc_orcamentaria",
    "2021", "Uniao; id_ente=1", "Grupo 4 (investimentos), natureza completa de 8 digitos",
    "MSCC, classes 5 e 6, period_change, 12 meses; cada pagina armazenada em RDS",
    "Liquidos C-D das contas 622130400, 622130500, 622130600 e 622130700",
    "Liquidos C-D de 622130400 e 622130700", "Liquido C-D de 622130400",
    "RREO da Uniao dezembro/2021 republicado, incluindo exceto e intraorcamentarias",
    "Modalidades de transferencias nao equivalem automaticamente a investimento federal direto",
    "Inscricao em RP de 2021 integra o metodo; execucao de RP de exercicios anteriores nao foi somada",
    "A fonte nao identifica automaticamente a UF de realizacao do investimento",
    "Codigo agregado em poder_orgao; nao inferir nomes de ministerios ou unidades gestoras",
    "Codigo 00 indica ausencia de desdobramento especifico; permanece sem descricao",
    "Tradutor especifico baseado em classificador da Uniao de 2017; vigencia textual em 2021 nao verificada integralmente",
    "Uma linha por combinacao original de oito dimensoes; sem exclusao de registros negativos",
    "Preservados ano_fonte_recursos, educacao_saude, complemento_fonte e registros_msc",
    "Excel neutro: sem preenchimentos azuis/vermelhos e sem negativos coloridos",
    "Pipeline autonomo: uma rotina de API, contabilidade, dicionarios e Excel"))

# Importante: preparar TUDO e validar antes de salvar o Excel final.
planilhas_finais <- list(
  Investimentos_Detalhados = detalhe,
  Resumo_Orgao = resumo_orgao,
  Resumo_Natureza = resumo_natureza,
  Resumo_Funcao = resumo_funcao,
  Resumo_Modalidade = resumo_modalidade,
  Metodologia = metodologia)
planilhas_auditoria <- list(
  Controle_Final = status,
  Controle_Extracao = controles_api,
  Confronto_RREO = confronto,
  Composicao_Contas = por_conta,
  Tradutor_Subelementos = trad,
  Dicionario_Classificacoes = dic)

salvar_excel_neutro <- function(abas, destino) {
  wb <- openxlsx::createWorkbook()
  titulo <- openxlsx::createStyle(textDecoration = "bold")
  financeiro <- openxlsx::createStyle(numFmt = "#,##0.00;-#,##0.00")
  for (nm in names(abas)) {
    d <- as.data.frame(abas[[nm]], stringsAsFactors = FALSE)
    openxlsx::addWorksheet(wb, nm)
    openxlsx::writeData(wb, sheet = nm, x = d, withFilter = TRUE,
                        colNames = TRUE, rowNames = FALSE)
    openxlsx::addStyle(wb, nm, style = titulo, rows = 1,
                       cols = seq_len(ncol(d)), gridExpand = TRUE)
    openxlsx::freezePane(wb, nm, firstRow = TRUE)
    for (j in seq_along(names(d))) {
      coluna <- names(d)[j]
      largura <- if (grepl("descricao|observacao|metodologia|verificacao|situacao|fonte_url|tipo_identificacao", coluna)) 42 else 19
      openxlsx::setColWidths(wb, nm, cols = j, widths = largura)
      if (coluna %in% c("valor_empenhado", "valor_liquidado", "valor_pago",
                        "empenhado", "liquidado", "pago", "msc_reais",
                        "rreo_reais", "diferenca", "creditos", "debitos",
                        "liquido", "valor_rreomil")) {
        if (nrow(d)) openxlsx::addStyle(wb, nm, style = financeiro,
          rows = seq.int(2L, nrow(d) + 1L), cols = j, gridExpand = TRUE,
          stack = TRUE)
      }
    }
  }
  temporario <- paste0(destino, ".tmp.xlsx")
  openxlsx::saveWorkbook(wb, temporario, overwrite = TRUE)
  if (file.exists(destino)) file.remove(destino)
  if (!file.rename(temporario, destino))
    stop("Falha ao mover workbook para ", destino)
}

# A auditoria e salva antes; o Excel final so e gerado se TODAS as checagens
# anteriores passarem. A extracao e dados originais nunca sao sobrescritos.
salvar_excel_neutro(planilhas_auditoria, ARQ_AUD)
salvar_excel_neutro(planilhas_finais, ARQ_FINAL)
logar("FIM. Detalhe:", nrow(detalhe), "| traduzidos:",
      sum(detalhe$subelemento != "00"), "| totais:",
      paste(sprintf("%.2f", somas), collapse = " / "))
cat("\nPIPELINE CONCLUIDO COM SUCESSO\n",
    "EXCEL FINAL: ", ARQ_FINAL, "\n",
    "AUDITORIA: ", ARQ_AUD, "\n",
    "LOG: ", ARQ_LOG, "\n", sep = "")

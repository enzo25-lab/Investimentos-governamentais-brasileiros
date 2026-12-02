# ==============================================================================
# MIP-SC | PIPELINE UNIFICADO | INVESTIMENTOS MUNICIPAIS DO BRASIL - 2021
# ==============================================================================
# OBJETIVO: reproduzir a planilha de referencia do projeto a partir dos
# checkpoints anuais da MSC municipal, com opcao de recuperar caches ausentes.
# Este arquivo e autonomo: NAO executa/source os scripts historicos 01-11.
# Dicionarios/manifestos CSV devem estar em 02_Dicionarios (incluidos no ZIP).
#
# MODO PADRAO: REPRODUZIR = SOMENTE LEITURA dos checkpoints existentes;
#               NAO consulta API, NAO altera checkpoint e NAO exclui dados.
# MODO OPCIONAL: COLETAR = reconstrucao pontual de entes com checkpoint ausente
#               ou incompleto, reutilizando caches mensais antes da API.
#               Pode atualizar o universo e diferir do snapshot de referencia.
#
# REGRA DOS 7 CONTROLES, conforme Script 04 corrigido:
#   E = soma(622130100,200,300,400,500,600,700) (movimentos liquidos C-D)
#   L = soma(622130300,400,700)
#   P = 622130400
# NAO somar RREO como substituto, NAO remover negativos, NAO imputar dados.
#
# EXCEL FINAL (ENVIAR):
#   05_Resultados_Finais/INVESTIMENTOS_MUNICIPAIS_BRASIL_2021_FINAL_SUBELEMENTOS_PREENCHIDOS.xlsx
# AUDITORIA (ENVIAR):
#   04_Auditoria/AUDITORIA_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.xlsx
# ==============================================================================

RAIZ <- Sys.getenv('MIP_MUNICIPIOS_RAIZ',
  unset='C:/Users/10766048977/Desktop/Projeto atualização da MIP/R/Investimento muncipios')
MODO <- toupper(Sys.getenv('MIP_MUNICIPIOS_MODO', unset='REPRODUZIR'))
VALIDAR_REFERENCIA <- TRUE            # exige reproducao integral do Excel fornecido
AUDITAR_CACHES_MENSAIS <- FALSE       # TRUE: le caches mensais de todos os completos
RECONSULTAR_API <- FALSE              # manter FALSE para proteger dados ja coletados
PAUSA_API <- 1.2                      # chamadas sequenciais ao pacote tesouror
TENTATIVAS_API <- 3L
TOLERANCIA <- 0.10                    # R$; comparacoes entre planilhas de ponto flutuante
ANO <- 2021L

if(!MODO %in% c('REPRODUZIR','COLETAR')) stop('MODO invalido: ',MODO)
if(RECONSULTAR_API) stop('RECONSULTAR_API=TRUE nao e suportado nesta versao segura.')
if(!dir.exists(RAIZ)) stop('Pasta raiz inexistente: ',RAIZ)
DIR_DIC <- file.path(RAIZ,'02_Dicionarios')
DIR_TRAT <- file.path(RAIZ,'03_Dados_Tratados')
DIR_ANUAL <- file.path(DIR_TRAT,'Script04_Por_Municipio')
DIR_MENSAL <- file.path(RAIZ,'01_Dados_Brutos','MSC_2021','Nacional')
DIR_PILOTO <- file.path(RAIZ,'01_Dados_Brutos','MSC_2021','Piloto_03_Municipios')
DIR_AUD <- file.path(RAIZ,'04_Auditoria')
DIR_FIN <- file.path(RAIZ,'05_Resultados_Finais')
DIR_LOG <- file.path(RAIZ,'07_Logs_e_Caches','Pipeline_Unificado')
for(p in c(DIR_AUD,DIR_FIN,DIR_LOG,DIR_ANUAL))
  dir.create(p,recursive=TRUE,showWarnings=FALSE)

ARQ_FINAL <- file.path(DIR_FIN,
 'INVESTIMENTOS_MUNICIPAIS_BRASIL_2021_FINAL_SUBELEMENTOS_PREENCHIDOS.xlsx')
ARQ_AUD <- file.path(DIR_AUD,
 'AUDITORIA_PIPELINE_UNIFICADO_INVESTIMENTOS_MUNICIPAIS_2021.xlsx')
ARQ_LOG <- file.path(DIR_LOG,'LOG_PIPELINE_UNIFICADO_2021.txt')
ARQ_CAD <- file.path(DIR_DIC,'CONTROLE_REFERENCIA_MUNICIPIOS_2021.csv')
ARQ_DIC <- file.path(DIR_DIC,'DICIONARIO_CLASSIFICACOES_MUNICIPAIS_2021.csv')
ARQ_SUB <- file.path(DIR_DIC,'TRADUTOR_SUBELEMENTOS_MUNICIPAIS_REFERENCIA_2021.csv')
ARQ_UF <- file.path(DIR_DIC,'CONTROLE_REFERENCIA_UF_2021.csv')
ARQ_FUN <- file.path(DIR_DIC,'CONTROLE_REFERENCIA_FUNCAO_2021.csv')
ARQ_NAT <- file.path(DIR_DIC,'CONTROLE_REFERENCIA_UF_NATUREZA_2021.csv')
ARQ_MET <- file.path(DIR_DIC,'METODOLOGIA_REFERENCIA_MUNICIPAL_2021.csv')
for(p in c(ARQ_CAD,ARQ_DIC,ARQ_SUB,ARQ_UF,ARQ_FUN,ARQ_NAT,ARQ_MET))
  if(!file.exists(p)) stop('Arquivo de apoio obrigatorio ausente: ',p)

PACOTES <- c('dplyr','tidyr','readr','writexl')
if(MODO=='COLETAR') PACOTES <- c(PACOTES,'tesouror')
faltam <- PACOTES[!vapply(PACOTES,requireNamespace,logical(1),quietly=TRUE)]
if(length(faltam)) stop('Instale pacotes no RStudio: install.packages(c(',
  paste(sprintf('"%s"',faltam),collapse=', '),'))')
options(scipen=999)

logar <- function(...) {
  msg <- paste0(format(Sys.time(),'%Y-%m-%d %H:%M:%S'),' | ',paste(...,collapse=''))
  message(msg)
  cat(msg,'\n',file=ARQ_LOG,append=TRUE)
}
ler_csv <- function(p) as.data.frame(readr::read_csv(p,
    col_types=readr::cols(.default=readr::col_character()),show_col_types=FALSE),
    stringsAsFactors=FALSE)
codigo <- function(x,n=NULL) {
  y <- trimws(as.character(x)); y[is.na(x)|y %in% c('','NA','NULL','<NA>')] <- NA_character_
  y <- sub('\\.0+$','',y)
  if(!is.null(n)) {
    ind <- !is.na(y) & grepl('^[0-9]+$',y) & nchar(y)<=n
    y[ind] <- sprintf(paste0('%0',n,'d'),as.integer(y[ind]))
  }
  y
}
numero <- function(x,campo='valor') {
  if(!length(x)) return(numeric(0))
  y <- suppressWarnings(as.numeric(as.character(x)))
  if(any(!is.finite(y))) stop('Valor numerico invalido: ',campo)
  y
}
igual <- function(a,b,tol=TOLERANCIA) {
  (is.na(a)&is.na(b)) | (is.finite(a)&is.finite(b)&abs(a-b)<=tol)
}
exportar_seguro <- function(abas,destino) {
  if(file.exists(destino)) stop('Para proteger a entrega anterior, mova/renomeie: ',destino)
  temp <- tempfile('MIP_MUN_',tmpdir=dirname(destino),fileext='.xlsx')
  on.exit(if(file.exists(temp)) unlink(temp),add=TRUE)
  writexl::write_xlsx(abas,path=temp,format_headers=FALSE,use_zip64=FALSE)
  if(!file.exists(temp)||file.info(temp)$size<=0) stop('Excel temporario nao foi gerado')
  if(!file.rename(temp,destino)) stop('Falha ao salvar: ',destino)
}
salvar_checkpoint <- function(x,p) {
  dir.create(dirname(p),recursive=TRUE,showWarnings=FALSE)
  tmp <- tempfile('MIP_RDS_',tmpdir=dirname(p),fileext='.rds')
  on.exit(if(file.exists(tmp)) unlink(tmp),add=TRUE)
  saveRDS(x,tmp,compress='gzip')
  if(file.exists(p)) {
    bak <- paste0(p,'.backup_',format(Sys.time(),'%Y%m%d_%H%M%S'))
    if(!file.rename(p,bak)) stop('Nao consegui preservar backup de ',p)
  }
  if(!file.rename(tmp,p)) stop('Nao consegui gravar ',p)
}

REFERENCIA <- ler_csv(ARQ_CAD)
DIC <- ler_csv(ARQ_DIC)
SUB <- ler_csv(ARQ_SUB)
REF_UF <- ler_csv(ARQ_UF)
REF_FUN <- ler_csv(ARQ_FUN)
REF_NAT <- ler_csv(ARQ_NAT)
MET <- ler_csv(ARQ_MET)
if(!all(c('codigo_ibge','municipio','uf','completo_12_meses','linhas_detalhe',
          'valor_empenhado','valor_liquidado','valor_pago') %in% names(REFERENCIA)))
  stop('Manifesto de referencia alterado')
if(!all(c('tipo','codigo','descricao') %in% names(DIC))) stop('Dicionario incompleto')
if(!all(c('uf','natureza_despesa','descricao_subelemento') %in% names(SUB)))
  stop('Tradutor de subelementos incompleto')
REFERENCIA$codigo_ibge <- codigo(REFERENCIA$codigo_ibge,7)
REFERENCIA$uf <- toupper(REFERENCIA$uf)
if(nrow(REFERENCIA)!=5568L || anyDuplicated(REFERENCIA$codigo_ibge) ||
   anyNA(REFERENCIA$codigo_ibge) ||
   sum(REFERENCIA$completo_12_meses=='1')!=5412L)
  stop('Manifesto nao representa o universo de referencia (5568/5412)')
if(anyDuplicated(paste(DIC$tipo,DIC$codigo,sep='|'))) stop('Dicionario com chaves duplicadas')
if(anyDuplicated(paste(SUB$uf,SUB$natureza_despesa,sep='|')))
  stop('Tradutor UF x natureza com chaves duplicadas')
if(!identical(names(MET),c('topico','observacao'))) stop('Metodologia alterada')

CONTAS <- sprintf('622130%d00',1:7)
VALORES <- c('valor_empenhado','valor_liquidado','valor_pago')
CHAVES <- c('ano','uf','codigo_ibge_ente','municipio','poder_orgao',
            'funcao','subfuncao','natureza_despesa')
COLUNAS_FINAL <- c('ano','uf','codigo_uf','codigo_ibge','municipio',
 'orgao_responsavel','tipo_identificacao_orgao','poder_orgao',
 'funcao','descricao_funcao','subfuncao','descricao_subfuncao',
 'grupo_despesa','natureza_despesa','modalidade','descricao_modalidade',
 'elemento','descricao_elemento','subelemento','descricao_subelemento',VALORES)
STATUS_OK <- c('OK_API','OK_CACHE','OK_PILOTO')
OBRIG_CACHE <- c('exercicio','mes_referencia','cod_ibge','natureza_despesa',
 'conta_contabil','natureza_conta','tipo_valor','valor','poder_orgao','funcao','subfuncao')

# ----------------------------------------------------------------------------
# ETAPA A - REAPROVEITAR CACHES OU, SOMENTE EM COLETAR, RECONSTRUIR CHECKPOINTS
# ----------------------------------------------------------------------------
path_anual <- function(e) file.path(DIR_ANUAL,e$uf,
  sprintf('MUNICIPIO_%s_%d.rds',e$codigo_ibge,ANO))
path_mensal <- function(e,m) file.path(DIR_MENSAL,substr(e$codigo_ibge,1,2),
  sprintf('MSC_GND4_%s_%d_%02d.rds',e$codigo_ibge,ANO,m))
path_piloto <- function(e,m) file.path(DIR_PILOTO,
  sprintf('MSC_GND4_%s_%d_%02d.rds',e$codigo_ibge,ANO,m))
validar_mes <- function(x,e,m) {
  if(!is.list(x) || !is.data.frame(x$dados) || !is.list(x$meta)) return(FALSE)
  z <- x$dados; meta <- x$meta
  if(!all(OBRIG_CACHE %in% names(z)) ||
     !identical(codigo(meta$codigo_ibge,7),e$codigo_ibge) ||
     !identical(as.integer(meta$ano),ANO) ||
     !identical(as.integer(meta$mes),as.integer(m)) ||
     !identical(as.character(meta$status),'OK') ||
     !isTRUE(as.numeric(meta$n_original)>0)) return(FALSE)
  if(nrow(z)) {
    if(any(as.integer(z$exercicio)!=ANO) ||
       any(as.integer(z$mes_referencia)!=m) ||
       any(codigo(z$cod_ibge,7)!=e$codigo_ibge)) return(FALSE)
    nat <- codigo(z$natureza_despesa,8)
    if(anyNA(nat) || any(!grepl('^44[0-9]{6}$',nat))) return(FALSE)
  }
  TRUE
}
ler_mes <- function(e,m) {
  for(p in c(path_mensal(e,m),path_piloto(e,m))) {
    if(!file.exists(p)) next
    x <- tryCatch(readRDS(p),error=function(er) er)
    if(inherits(x,'error')||!validar_mes(x,e,m))
      stop('Cache mensal existente, mas invalido; auditar SEM apagar: ',p)
    return(x)
  }
  NULL
}
ultimo_acesso <- as.POSIXct('2000-01-01',tz='UTC')
consulta_mes <- function(e,m) {
  if(MODO!='COLETAR') return(NULL)
  p <- path_mensal(e,m)
  if(file.exists(p)) stop('Nao sobrescrever cache existente: ',p)
  dir.create(dirname(p),recursive=TRUE,showWarnings=FALSE)
  for(t in seq_len(TENTATIVAS_API)) {
    intervalo <- PAUSA_API-as.numeric(difftime(Sys.time(),ultimo_acesso,units='secs'))
    if(is.finite(intervalo) && intervalo>0) Sys.sleep(intervalo)
    ultimo_acesso <<- Sys.time()
    res <- tryCatch(tesouror::get_msc_orcamentaria(
      id_ente=as.integer(e$codigo_ibge),an_referencia=ANO,me_referencia=as.integer(m),
      co_tipo_matriz='MSCC',classe_conta=6,id_tv='period_change',
      use_cache=FALSE,max_rows=Inf,verbose=FALSE),error=function(err) err)
    if(inherits(res,'error')) {
      logar('API falhou: ',e$codigo_ibge,' mes ',m,' | ',conditionMessage(res))
    } else if(is.data.frame(res) && nrow(res)>0 &&
              !isTRUE(attr(res,'partial')) && all(OBRIG_CACHE %in% names(res)) &&
              !anyNA(res$cod_ibge) && !anyNA(res$exercicio) && !anyNA(res$mes_referencia) &&
              all(codigo(res$cod_ibge,7)==e$codigo_ibge) &&
              all(as.integer(res$exercicio)==ANO) &&
              all(as.integer(res$mes_referencia)==m)) {
      nat <- codigo(res$natureza_despesa,8)
      filtro <- !is.na(nat) & grepl('^44[0-9]{6}$',nat)
      z <- res[filtro,,drop=FALSE]
      z$natureza_despesa <- nat[filtro]
      z$ano <- rep(ANO,nrow(z));z$mes <- rep(m,nrow(z))
      z$codigo_ibge_ente <- rep(e$codigo_ibge,nrow(z))
      z$municipio <- rep(e$municipio,nrow(z));z$uf <- rep(e$uf,nrow(z))
      obj <- list(dados=z,meta=list(codigo_ibge=e$codigo_ibge,ano=ANO,
        mes=m,status='OK',n_original=nrow(res),data_coleta=as.character(Sys.time())))
      if(!validar_mes(obj,e,m)) stop('Resposta invalida apos filtragem: ',e$codigo_ibge)
      salvar_checkpoint(obj,p)
      return(obj)
    } else logar('Resposta API vazia/parcial/incoerente: ',e$codigo_ibge,' mes ',m)
    if(t<TENTATIVAS_API) Sys.sleep(3*t)
  }
  NULL
}
montar_detalhe_municipal <- function(meses,e) {
  z <- Filter(function(x) !is.null(x) && nrow(x$dados)>0L,meses)
  if(!length(z)) return(data.frame())
  bruto <- dplyr::bind_rows(lapply(z,function(x) x$dados))
  if(!nrow(bruto)) return(data.frame())
  bruto$ano <- ANO; bruto$uf <- e$uf
  bruto$codigo_ibge_ente <- e$codigo_ibge
  bruto$municipio <- e$municipio
  bruto$conta_contabil <- codigo(bruto$conta_contabil,9)
  bruto$natureza_despesa <- codigo(bruto$natureza_despesa,8)
  bruto$funcao <- codigo(bruto$funcao,2)
  bruto$subfuncao <- codigo(bruto$subfuncao,3)
  bruto$poder_orgao <- codigo(bruto$poder_orgao)
  bruto$tipo_valor <- as.character(bruto$tipo_valor)
  mov <- bruto[bruto$conta_contabil %in% CONTAS & bruto$tipo_valor=='period_change',,drop=FALSE]
  if(!nrow(mov)) return(data.frame())
  mov$valor <- numero(mov$valor,'MSC valor')
  lados <- as.character(mov$natureza_conta)
  if(anyNA(lados)||any(!lados %in% c('C','D'))) stop('MSC com natureza de conta invalida: ',e$codigo_ibge)
  mov$valor_assinado <- ifelse(lados=='C',mov$valor,-mov$valor)
  por_conta <- mov |>
    dplyr::group_by(dplyr::across(dplyr::all_of(CHAVES)),conta_contabil) |>
    dplyr::summarise(saldo=sum(valor_assinado),.groups='drop')
  largo <- tidyr::pivot_wider(por_conta,names_from=conta_contabil,
                               values_from=saldo,values_fill=0)
  for(c in CONTAS) if(!c %in% names(largo)) largo[[c]] <- 0
  largo$valor_empenhado <- rowSums(as.data.frame(largo[,CONTAS,drop=FALSE]))
  largo$valor_liquidado <- largo[['622130300']]+largo[['622130400']]+largo[['622130700']]
  largo$valor_pago <- largo[['622130400']]
  largo$modalidade <- substr(largo$natureza_despesa,3,4)
  largo$elemento <- substr(largo$natureza_despesa,5,6)
  largo$subelemento <- substr(largo$natureza_despesa,7,8)
  largo$grupo_despesa <- 'Investimentos (GND 4)'
  largo$fonte <- 'SICONFI / MSC MSCC classe 6; period_change'
  largo$situacao <- 'PRELIMINAR: validar RREO 2021'
  colunas <- c(CHAVES,'grupo_despesa','modalidade','elemento','subelemento',
               VALORES,CONTAS,'fonte','situacao')
  largo <- as.data.frame(largo[,colunas,drop=FALSE])
  largo <- largo[order(largo$codigo_ibge_ente,largo$funcao,largo$subfuncao,
                largo$natureza_despesa,largo$poder_orgao),,drop=FALSE]
  if(anyDuplicated(largo[,CHAVES,drop=FALSE])) stop('Chaves duplicadas: ',e$codigo_ibge)
  largo
}
recuperar_checkpoint <- function(e) {
  if(MODO!='COLETAR') return(NULL)
  meses <- vector('list',12L); cob <- vector('list',12L)
  for(m in 1:12) {
    obj <- ler_mes(e,m)
    origem <- if(!is.null(obj)) 'OK_CACHE' else 'FALHA_API'
    if(is.null(obj)) {obj <- consulta_mes(e,m);if(!is.null(obj)) origem <- 'OK_API'}
    meses[[m]] <- obj
    cob[[m]] <- data.frame(codigo_ibge=e$codigo_ibge,municipio=e$municipio,uf=e$uf,
      ano=ANO,mes=m,status=origem,
      registros_resposta=if(is.null(obj)) NA_integer_ else as.integer(obj$meta$n_original),
      registros_gnd4=if(is.null(obj)) NA_integer_ else nrow(obj$dados),
      observacao=if(is.null(obj)) 'sem resposta valida' else '',stringsAsFactors=FALSE)
  }
  cobertura <- dplyr::bind_rows(cob)
  det <- montar_detalhe_municipal(meses,e)
  completo <- all(cobertura$status %in% STATUS_OK)
  resumo <- data.frame(codigo_ibge=e$codigo_ibge,municipio=e$municipio,uf=e$uf,
   meses_ok=sum(cobertura$status %in% STATUS_OK),
   meses_falha=sum(!cobertura$status %in% STATUS_OK),
   linhas_detalhe=nrow(det),
   valor_empenhado=if(completo) sum(det$valor_empenhado) else NA_real_,
   valor_liquidado=if(completo) sum(det$valor_liquidado) else NA_real_,
   valor_pago=if(completo) sum(det$valor_pago) else NA_real_,
   status=if(completo) 'COBERTURA_12_MESES_PRELIMINAR' else 'INCOMPLETO',
   stringsAsFactors=FALSE)
  obj <- list(codigo_ibge=e$codigo_ibge,ano=ANO,cobertura=cobertura,
    resumo=resumo,detalhe=det,mensal=data.frame(),gerado_em=as.character(Sys.time()))
  salvar_checkpoint(obj,path_anual(e))
  obj
}

# ----------------------------------------------------------------------------
# ETAPA B - CONFERIR OS CHECKPOINTS E CONSTRUIR A BASE NACIONAL
# ----------------------------------------------------------------------------
padronizar_detalhe <- function(d,e) {
  necess <- c(CHAVES,VALORES,CONTAS)
  faltam <- setdiff(necess,names(d))
  if(length(faltam)) stop('Detalhe de ',e$codigo_ibge,' sem: ',paste(faltam,collapse=', '))
  z <- as.data.frame(d[,unique(c(necess,'municipio')),drop=FALSE],stringsAsFactors=FALSE)
  z$ano <- numero(z$ano,'ano')
  z$uf <- toupper(trimws(as.character(z$uf)))
  z$codigo_ibge_ente <- codigo(z$codigo_ibge_ente,7)
  z$natureza_despesa <- codigo(z$natureza_despesa,8)
  z$funcao <- codigo(z$funcao,2)
  z$subfuncao <- codigo(z$subfuncao,3)
  z$poder_orgao <- codigo(z$poder_orgao)
  for(v in c(VALORES,CONTAS)) z[[v]] <- numero(z[[v]],v)
  if(anyNA(z$ano)||any(z$ano!=ANO)||any(z$uf!=e$uf)||
     any(z$codigo_ibge_ente!=e$codigo_ibge)||
     anyNA(z$natureza_despesa)||any(!grepl('^44[0-9]{6}$',z$natureza_despesa)))
    stop('Codigo/ente/ano/natureza incorretos em ',e$codigo_ibge)
  if(anyDuplicated(z[,CHAVES,drop=FALSE])) stop('Detalhe com chave repetida em ',e$codigo_ibge)
  calc <- list(valor_empenhado=rowSums(z[,CONTAS,drop=FALSE]),
    valor_liquidado=z[['622130300']]+z[['622130400']]+z[['622130700']],
    valor_pago=z[['622130400']])
  for(v in VALORES) if(any(abs(calc[[v]]-z[[v]])>0.011))
    stop('Regra das contas nao concilia para ',e$codigo_ibge,' / ',v)
  z$municipio <- e$municipio
  z
}

logar('INICIO: ',MODO,' | 5568 municipios historicos')
status <- vector('list',nrow(REFERENCIA)); blocos <- list(); k<-0L
for(i in seq_len(nrow(REFERENCIA))) {
  e <- REFERENCIA[i,,drop=FALSE]
  if(i==1L || i%%250L==0L) logar('CHECKPOINTS: ',i,' / ',nrow(REFERENCIA))
  p <- path_anual(e)
  obj <- if(file.exists(p)) tryCatch(readRDS(p),error=function(err) err) else NULL
  if(inherits(obj,'error') || (!is.null(obj) &&
    (!is.list(obj)||!is.data.frame(obj$cobertura)||!is.data.frame(obj$detalhe)||
     !is.data.frame(obj$resumo)||!identical(codigo(obj$codigo_ibge,7),e$codigo_ibge))))
      stop('Checkpoint invalido; nao sobrescrever automaticamente: ',p)
  if(MODO=='COLETAR' && (is.null(obj) ||
       !isTRUE(nrow(obj$cobertura)==12L &&
         all(as.character(obj$cobertura$status) %in% STATUS_OK))))
    obj <- recuperar_checkpoint(e)
  meses_ok <- 0L;det_linhas<-NA_integer_;res_fin<-rep(NA_real_,3L)
  names(res_fin)<-VALORES
  if(!is.null(obj)) {
    cob <- obj$cobertura
    if(!all(c('mes','status') %in% names(cob))) stop('Cobertura invalida: ',p)
    ms <- suppressWarnings(as.integer(as.character(cob$mes)))
    if(nrow(cob)!=12L||anyNA(ms)||!setequal(ms,1:12)||anyDuplicated(ms))
      stop('Checkpoint nao possui 12 meses unicos: ',p)
    meses_ok <- sum(as.character(cob$status) %in% STATUS_OK)
    det_linhas <- nrow(obj$detalhe)
    if(meses_ok==12L) {
      if(nrow(obj$detalhe)) {
        z <- padronizar_detalhe(obj$detalhe,e)
        k<-k+1L;blocos[[k]]<-z
        res_fin <- vapply(VALORES,function(v) sum(z[[v]]),numeric(1))
      } else res_fin <- stats::setNames(rep(0,3),VALORES)
      # Confronto com o resumo do checkpoint, SE presente e numerico.
      if(nrow(obj$resumo)!=1L || !all(VALORES %in% names(obj$resumo)))
        stop('Resumo ausente/invalido: ',p)
      for(v in VALORES) {
        esperado <- suppressWarnings(as.numeric(as.character(obj$resumo[[v]][1])))
        if(!is.finite(esperado)||!igual(res_fin[[v]],esperado,0.011))
          stop('Detalhe diverge do resumo anual em ',e$codigo_ibge,' / ',v)
      }
    }
  }
  status[[i]] <- data.frame(codigo_ibge=e$codigo_ibge,municipio=e$municipio,uf=e$uf,
    arquivo_checkpoint=file.exists(p),meses_ok=meses_ok,
    completo=meses_ok==12L,linhas_detalhe=if(meses_ok==12L) as.integer(det_linhas) else NA_integer_,
    valor_empenhado=res_fin[[1]],valor_liquidado=res_fin[[2]],valor_pago=res_fin[[3]],
    stringsAsFactors=FALSE)
}
STATUS <- dplyr::bind_rows(status)
if(!length(blocos)) stop('Nenhum municipio completo com detalhamento')
RAW <- dplyr::bind_rows(blocos);rm(blocos);gc(verbose=FALSE)
if(anyDuplicated(RAW[,CHAVES,drop=FALSE])) stop('Chaves nacionais duplicadas')

# Auditoria opcional: reler dados mensais de TODOS os municipios completos.
if(AUDITAR_CACHES_MENSAIS) {
  logar('AUDITANDO CACHES MENSAIS DOS MUNICIPIOS COMPLETOS')
  for(i in which(STATUS$completo)) {
    e <- REFERENCIA[i,,drop=FALSE]
    for(m in 1:12) if(is.null(ler_mes(e,m)))
      stop('Mes aceito no checkpoint, mas cache mensal ausente: ',e$codigo_ibge,' / ',m)
  }
}

# ----------------------------------------------------------------------------
# ETAPA C - TRADUCAO DOCUMENTADA E ORDENACAO IDENTICA AO EXCEL DE REFERENCIA
# ----------------------------------------------------------------------------
RAW$modalidade <- substr(RAW$natureza_despesa,3,4)
RAW$elemento <- substr(RAW$natureza_despesa,5,6)
RAW$subelemento <- substr(RAW$natureza_despesa,7,8)
for(tipo in c('funcao','subfuncao','modalidade','elemento')) {
  d <- DIC[DIC$tipo==tipo,,drop=FALSE]
  mapa <- stats::setNames(d$descricao,d$codigo)
  RAW[[paste0('descricao_',tipo)]] <- unname(mapa[RAW[[tipo]]])
}
chave_base <- paste(RAW$uf,RAW$natureza_despesa,sep='|')
chave_trad <- paste(SUB$uf,SUB$natureza_despesa,sep='|')
idx_sub <- match(chave_base,chave_trad)
RAW$descricao_subelemento <- SUB$descricao_subelemento[idx_sub]
# IMPORTANTE: o dicionario reflete as DESCRICOES DO EXCEL recebido;
# nao e certificacao de que cada subelemento municipal vale nacionalmente.
RAW$descricao_subelemento[is.na(RAW$descricao_subelemento)|
  trimws(RAW$descricao_subelemento)==''] <- NA_character_
RAW$grupo_despesa <- 'Investimentos (GND 4)'
RAW$orgao_responsavel <- RAW$poder_orgao
RAW$tipo_identificacao_orgao <- 'Codigo agregado da MSC; nao e nome de secretaria'
RAW$codigo_ibge <- RAW$codigo_ibge_ente
RAW$codigo_uf <- substr(RAW$codigo_ibge,1,2)
TABELA <- as.data.frame(RAW[,COLUNAS_FINAL,drop=FALSE])
TABELA <- TABELA[order(TABELA$uf,TABELA$codigo_ibge,TABELA$funcao,
  TABELA$subfuncao,TABELA$natureza_despesa,TABELA$poder_orgao),,drop=FALSE]
rownames(TABELA)<-NULL
rm(RAW);gc(verbose=FALSE)

# ----------------------------------------------------------------------------
# ETAPA D - RESUMOS NAS CINCO ABAS EXATAS DO ARQUIVO DE REFERENCIA
# ----------------------------------------------------------------------------
RES_UF <- TABELA |>
  dplyr::group_by(uf) |>
  dplyr::summarise(registros=dplyr::n(),municipios=dplyr::n_distinct(codigo_ibge),
    empenhado=sum(valor_empenhado),liquidado=sum(valor_liquidado),
    pago=sum(valor_pago),.groups='drop') |>
  dplyr::arrange(uf)
RES_MUN <- as.data.frame(STATUS[,c('codigo_ibge','municipio','uf',VALORES),drop=FALSE])
RES_FUN <- TABELA |>
  dplyr::group_by(uf,funcao,descricao_funcao) |>
  dplyr::summarise(registros=dplyr::n(),municipios=dplyr::n_distinct(codigo_ibge),
    valor_empenhado=sum(valor_empenhado),valor_liquidado=sum(valor_liquidado),
    valor_pago=sum(valor_pago),.groups='drop') |>
  dplyr::arrange(uf,funcao)

# ----------------------------------------------------------------------------
# ETAPA E - CONFRONTO COM SNAPSHOT DE REFERENCIA E AUDITORIA DE INTEGRIDADE
# ----------------------------------------------------------------------------
CONTROLE <- STATUS[,c('codigo_ibge','municipio','uf','completo','linhas_detalhe',VALORES)]
CONTROLE$ref_completo <- REFERENCIA$completo_12_meses=='1'
CONTROLE$ref_linhas <- suppressWarnings(as.integer(REFERENCIA$linhas_detalhe))
CONTROLE$check_cobertura <- CONTROLE$completo==CONTROLE$ref_completo
CONTROLE$check_linhas <- (is.na(CONTROLE$ref_linhas) & is.na(CONTROLE$linhas_detalhe)) |
  (!is.na(CONTROLE$ref_linhas) & !is.na(CONTROLE$linhas_detalhe) &
   CONTROLE$linhas_detalhe==CONTROLE$ref_linhas)
for(v in VALORES) {
  ref <- suppressWarnings(as.numeric(REFERENCIA[[v]]))
  CONTROLE[[paste0('ref_',v)]] <- ref
  CONTROLE[[paste0('check_',v)]] <- igual(CONTROLE[[v]],ref)
}
CONTROLE$check_tudo <- with(CONTROLE,check_cobertura & check_linhas &
  check_valor_empenhado & check_valor_liquidado & check_valor_pago)

CHECKS <- data.frame(
  verificacao=c('Cadastro de municipios','Cobertura completa 12/12','Municipios sem cobertura completa',
    'Completos sem linhas GND4','Municipios completos com linhas',
    'Registros detalhados','UFs com registros','Grupos UF x funcao','Grupos UF x natureza',
    'Classificacao GND4','Descricoes codificadas correspondem ao tradutor',
    'Duplicidades de chave','Municipios iguais a referencia',
    'Soma empenhado vs referencia (R$)','Soma liquidado vs referencia (R$)',
    'Soma pago vs referencia (R$)'),
  observado=c(nrow(STATUS),sum(STATUS$completo),sum(!STATUS$completo),
    sum(STATUS$completo&STATUS$linhas_detalhe==0,na.rm=TRUE),
    sum(STATUS$completo&STATUS$linhas_detalhe>0,na.rm=TRUE),
    nrow(TABELA),nrow(RES_UF),nrow(RES_FUN),length(unique(paste(TABELA$uf,TABELA$natureza_despesa))),
    sum(grepl('^44[0-9]{6}$',TABELA$natureza_despesa)),
    sum(!is.na(idx_sub)),
    sum(duplicated(TABELA[,c('ano','uf','codigo_ibge','poder_orgao','funcao','subfuncao','natureza_despesa')])),
    sum(CONTROLE$check_tudo,na.rm=TRUE),
    sum(TABELA$valor_empenhado),sum(TABELA$valor_liquidado),sum(TABELA$valor_pago)),
  esperado=c(5568,5412,156,12,5400,127730,26,637,1146,127730,127730,0,5568,
    55536601217.29,40192752281.68,37780372733.1879),
  stringsAsFactors=FALSE)
CHECKS$status <- ifelse(abs(as.numeric(CHECKS$observado)-as.numeric(CHECKS$esperado))<=
    ifelse(grepl('Soma ',CHECKS$verificacao),TOLERANCIA,0),'OK','DIVERGENCIA')

COMP_UF <- dplyr::left_join(as.data.frame(RES_UF),
  REF_UF,by='uf',suffix=c('_gerado','_ref'))
for(v in c('registros','municipios','empenhado','liquidado','pago')) {
  gerado <- suppressWarnings(as.numeric(COMP_UF[[paste0(v,'_gerado')]]))
  esperado <- suppressWarnings(as.numeric(COMP_UF[[paste0(v,'_ref')]]))
  COMP_UF[[paste0('check_',v)]] <- igual(gerado,esperado,
    if(v %in% c('registros','municipios')) 0 else TOLERANCIA)
}
COMP_UF$check_tudo <- with(COMP_UF,check_registros & check_municipios &
  check_empenhado & check_liquidado & check_pago)

# A auditoria nao se limita a totais nacionais: compara grupos por funcao
# (637 grupos) e por natureza completa (1146 grupos) contra a referencia.
COMP_FUN <- dplyr::full_join(as.data.frame(RES_FUN),REF_FUN,
  by=c('uf','funcao'),suffix=c('_gerado','_ref'))
iguais_texto <- function(a,b) (is.na(a)&is.na(b)) |
  (!is.na(a)&!is.na(b)&as.character(a)==as.character(b))
COMP_FUN$check_descricao <- iguais_texto(COMP_FUN$descricao_funcao_gerado,
                                        COMP_FUN$descricao_funcao_ref)
for(v in c('registros','municipios','valor_empenhado','valor_liquidado','valor_pago')) {
  a <- suppressWarnings(as.numeric(COMP_FUN[[paste0(v,'_gerado')]]))
  b <- suppressWarnings(as.numeric(COMP_FUN[[paste0(v,'_ref')]]))
  COMP_FUN[[paste0('check_',v)]] <- igual(a,b,
    if(v %in% c('registros','municipios')) 0 else TOLERANCIA)
}
COMP_FUN$check_tudo <- with(COMP_FUN,check_descricao & check_registros &
  check_municipios & check_valor_empenhado & check_valor_liquidado & check_valor_pago)

RES_NAT <- TABELA |>
  dplyr::group_by(uf,natureza_despesa) |>
  dplyr::summarise(registros=dplyr::n(),valor_empenhado=sum(valor_empenhado),
    valor_liquidado=sum(valor_liquidado),valor_pago=sum(valor_pago),.groups='drop')
COMP_NAT <- dplyr::full_join(as.data.frame(RES_NAT),REF_NAT,
  by=c('uf','natureza_despesa'),suffix=c('_gerado','_ref'))
for(v in c('registros','valor_empenhado','valor_liquidado','valor_pago')) {
  a <- suppressWarnings(as.numeric(COMP_NAT[[paste0(v,'_gerado')]]))
  b <- suppressWarnings(as.numeric(COMP_NAT[[paste0(v,'_ref')]]))
  COMP_NAT[[paste0('check_',v)]] <- igual(a,b,
    if(v=='registros') 0 else TOLERANCIA)
}
COMP_NAT$check_tudo <- with(COMP_NAT,check_registros &
  check_valor_empenhado & check_valor_liquidado & check_valor_pago)

ALERTAS <- TABELA[is.na(TABELA$descricao_subelemento) & TABELA$subelemento!='00',
                   c('uf','codigo_ibge','natureza_despesa','subelemento'),drop=FALSE]
ALERTAS <- unique(ALERTAS)
NEG <- TABELA[TABELA$valor_empenhado<0 | TABELA$valor_liquidado<0 |
              TABELA$valor_pago<0,
              c('uf','codigo_ibge','natureza_despesa',VALORES),drop=FALSE]
RES_AUD <- data.frame(
  item=c('Fonte','Exercicio','Escopo','Modo','Consulta API efetuada',
   'Municipios referencia','Completos referencia','Incompletos referencia',
   'Detalhe referencia','Regra E','Regra L','Regra P','Subelementos','RREO',
   'Cuidado economico','GitHub'),
  descricao=c('MSC Siconfi municipal, classe 6, MSCC, period_change',
   '2021','Prefeituras (nao DF nem Fernando de Noronha)',MODO,
   if(MODO=='COLETAR') 'Apenas caches ausentes/incompletos, se necessario' else 'NAO',
   '5568','5412','156','127730',
   'C-D: soma de 622130100 a 622130700',
   'C-D: 622130300 + 622130400 + 622130700',
   'C-D: 622130400',
   'Descricao recuperada do Excel final informado pelo pesquisador; nao garante validade nacional dos desdobramentos',
   'A conciliacao nacional RREO nao foi comprovada por este pipeline',
   'GND4 nao e automaticamente formacao bruta de capital fixo; separar transferencias',
   'Nao publicar caches, credenciais nem resultados brutos sem revisar tamanho/licenca'),
  stringsAsFactors=FALSE)
AUDITORIA <- list(Indicadores=CHECKS,
  Controle_Municipios=CONTROLE,
  Confronto_UF=COMP_UF,
  Confronto_Funcao=COMP_FUN,
  Confronto_Natureza=COMP_NAT,
  Subelementos_Sem_Descricao=ALERTAS,
  Valores_Negativos=NEG,
  Metodologia=RES_AUD)
# A auditoria e sempre exportada, mesmo que a validacao nao passe.
exportar_seguro(AUDITORIA,ARQ_AUD)
logar('AUDITORIA: ',ARQ_AUD)

if(VALIDAR_REFERENCIA && (any(CHECKS$status!='OK') ||
  any(!CONTROLE$check_tudo) || any(!COMP_UF$check_tudo) ||
  any(!COMP_FUN$check_tudo) || any(!COMP_NAT$check_tudo) ||
  nrow(RES_UF)!=26L || nrow(RES_FUN)!=637L)) {
  print(CHECKS)
  stop('O pipeline NAO reproduziu integralmente o snapshot. ',
       'EXCEL FINAL NAO FOI CRIADO. Envie a auditoria: ',ARQ_AUD)
}

EXCEL_FINAL <- list(Investimentos_Detalhados=TABELA,
  Resumo_UF=as.data.frame(RES_UF),
  Resumo_Municipios=RES_MUN,
  Resumo_Funcao=as.data.frame(RES_FUN),
  Metodologia=MET)
if(!identical(names(EXCEL_FINAL),c('Investimentos_Detalhados','Resumo_UF',
  'Resumo_Municipios','Resumo_Funcao','Metodologia')))
  stop('Abas finais inesperadas')
if(!identical(names(TABELA),COLUNAS_FINAL)) stop('Ordem das 23 colunas foi alterada')
logar('EXPORTANDO EXCEL FINAL, ESTILO NEUTRO DO EXCEL')
exportar_seguro(EXCEL_FINAL,ARQ_FINAL)
cat('\n===============================================\n')
cat('PIPELINE UNIFICADO MUNICIPAL CONCLUIDO\n')
cat('Municipios: ',nrow(STATUS),' | completos: ',sum(STATUS$completo),
    ' | linhas: ',nrow(TABELA),'\n',sep='')
cat('Empenhado (R$): ',sprintf('%.2f',sum(TABELA$valor_empenhado)),'\n',sep='')
cat('Liquidado (R$): ',sprintf('%.2f',sum(TABELA$valor_liquidado)),'\n',sep='')
cat('Pago (R$): ',sprintf('%.2f',sum(TABELA$valor_pago)),'\n',sep='')
cat('EXCEL EXATO A ENVIAR: ',ARQ_FINAL,'\n',sep='')
cat('AUDITORIA EXATA A ENVIAR: ',ARQ_AUD,'\n',sep='')
cat('===============================================\n')

#!/bin/bash

# Garante que o script pare se qualquer comando falhar
set -e

# --- Opções de execução ---
NO_EXPORT=false
EXPORT_ONLY=false
AUDIT_ONLY=false
UPDATE_DATABASE=false
RETRY_FAILS=false
TIPO_ATUALIZACAO=""
RESTORE_BY=""
INDEX_SHEET=""
while [ "$#" -gt 0 ]; do
  case "$1" in
    --no-export)
      NO_EXPORT=true
      ;;
    --only-export|--export)
      EXPORT_ONLY=true
      ;;
    --retry-fails)
      RETRY_FAILS=true
      ;;
    --update-database)
      UPDATE_DATABASE=true
      ;;
    --kit|--fabricados|--fabricado|--produtos)
      if [ -n "$TIPO_ATUALIZACAO" ]; then
        echo "ERRO: escolha apenas uma opção entre --kit, --fabricados e --produtos."
        exit 2
      fi
      UPDATE_DATABASE=true
      TIPO_ATUALIZACAO="${1#--}"
      if [ "$TIPO_ATUALIZACAO" = fabricado ]; then
        TIPO_ATUALIZACAO=fabricados
      fi
      ;;
    --audit)
      AUDIT_ONLY=true
      ;;
    --restore-by)
      if [ "$#" -lt 2 ] || ! [[ "$2" =~ ^[A-Za-z0-9_]+$ ]]; then
        echo "ERRO: --restore-by exige uma empresa válida."
        exit 2
      fi
      RESTORE_BY="${2^^}"
      shift
      ;;
    --index-sheet)
      if [ "$#" -lt 2 ] || ! [[ "$2" =~ ^[1-9][0-9]*$ ]]; then
        echo "ERRO: --index-sheet exige um número inteiro maior ou igual a 1."
        exit 2
      fi
      INDEX_SHEET="$2"
      shift
      ;;
    *)
      echo "ERRO: opção não reconhecida: $1"
      echo "Uso: $0 [--audit|--export] [--no-export] [--restore-by EMPRESA [--index-sheet N]]"
      echo "Uso: $0 [--update-database] [--kit|--fabricados|--produtos]"
      echo "Uso: $0 --retry-fails"
      exit 2
      ;;
  esac
  shift
done

if [ "$RETRY_FAILS" = true ] && { [ "$UPDATE_DATABASE" = true ] || [ "$NO_EXPORT" = true ] || [ "$EXPORT_ONLY" = true ] || [ "$AUDIT_ONLY" = true ] || [ -n "$RESTORE_BY" ] || [ -n "$INDEX_SHEET" ]; }; then
  echo "ERRO: use --retry-fails sem outras opções."
  exit 2
fi

if [ "$UPDATE_DATABASE" = true ] && { [ "$NO_EXPORT" = true ] || [ "$EXPORT_ONLY" = true ] || [ "$AUDIT_ONLY" = true ] || [ -n "$RESTORE_BY" ] || [ -n "$INDEX_SHEET" ]; }; then
  echo "ERRO: a atualização direta não pode ser combinada com --no-export, --export, --audit ou opções de retomada."
  exit 2
fi

if [ -n "$INDEX_SHEET" ] && [ -z "$RESTORE_BY" ]; then
  echo "ERRO: --index-sheet só pode ser usado junto com --restore-by EMPRESA."
  exit 2
fi

if [ "$NO_EXPORT" = true ] && [ "$EXPORT_ONLY" = true ]; then
  echo "ERRO: --no-export e --export não podem ser usados juntos."
  exit 2
fi

if [ "$EXPORT_ONLY" = true ] && [ "$AUDIT_ONLY" = true ]; then
  echo "ERRO: --export e --audit não podem ser usados juntos."
  exit 2
fi

if { [ "$EXPORT_ONLY" = true ] || [ "$AUDIT_ONLY" = true ]; } && { [ -n "$RESTORE_BY" ] || [ -n "$INDEX_SHEET" ]; }; then
  echo "ERRO: --export e --audit não podem ser combinados com opções de retomada."
  exit 2
fi

# --- Execução exclusiva ---
# O descritor permanece aberto até o fim deste processo, inclusive durante o
# Node, a sincronização e a importação. Assim dois agendamentos não disputam
# a pasta "trabalho" nem interrompem evidências de diagnóstico.
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" &> /dev/null && pwd)"
LOCK_FILE="$SCRIPT_DIR/.run_backup.lock"
exec 9>"$LOCK_FILE"
if ! /usr/bin/flock -n 9; then
  echo "ERRO: já existe uma execução de backup em andamento (lock: $LOCK_FILE)."
  echo "A nova execução foi cancelada para não disputar a pasta de trabalho."
  exit 1
fi

# --- Importação das planilhas consolidadas ---
IMPORT_IPS=("192.168.15.121")
CHUNK_SIZE="1000"
CONTENT_TYPE="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TIPOS_PLANILHA=(produtos kit fabricados)
NOMES_PLANILHA=('Produtos Geral (Backup).xlsx' 'Composicao Geral (Backup).xlsx' 'Fabricados Geral (Backup).xlsx')
PARAMETROS_IMPORTACAO=("chunkSize=${CHUNK_SIZE}" "chunkSize=${CHUNK_SIZE}&tipo=COMPOSICAO" "tipo=FABRICADO")

IMPORTACOES_PENDENTES="$SCRIPT_DIR/.importacoes-pendentes"
DIRETORIO_TEMPORARIO=""
LOTE_EM_PREPARACAO=""
LINK_EM_PREPARACAO=""

limpar_temporarios() {
    if [ -n "$DIRETORIO_TEMPORARIO" ]; then
        rm -rf -- "$DIRETORIO_TEMPORARIO"
    fi
    if [ -n "$LOTE_EM_PREPARACAO" ] &&
        [ "$(readlink "$IMPORTACOES_PENDENTES/atual" || true)" != "${LOTE_EM_PREPARACAO##*/}" ]; then
        rm -rf -- "$LOTE_EM_PREPARACAO"
    fi
    if [ -n "$LINK_EM_PREPARACAO" ]; then
        rm -f -- "$LINK_EM_PREPARACAO"
    fi
}
trap limpar_temporarios EXIT
trap 'exit 130' INT
trap 'exit 143' TERM

enviar_lote() {
    local lote="$1" ip indice nome planilha parametros resposta status
    local falhou=false
    for ip in "${IMPORT_IPS[@]}"; do
        for indice in "${!NOMES_PLANILHA[@]}"; do
            nome="${NOMES_PLANILHA[indice]}"
            parametros="${PARAMETROS_IMPORTACAO[indice]}"
            if [ "$indice" -eq 0 ] && [ -f "$lote/$ip/Produtos Simples.xlsx" ]; then
                nome='Produtos Simples.xlsx'
                parametros+="&tipo=PRODUTOS_SIMPLES"
            fi
            planilha="$lote/$ip/$nome"
            [ -f "$planilha" ] || continue
            echo "Enviando '$nome' para $ip..."
            if resposta=$(curl --silent --show-error --connect-timeout 15 --write-out $'\n%{http_code}' \
                -X POST "http://${ip}:9774/importar-produtos?${parametros}" \
                -H "Content-Type: ${CONTENT_TYPE}" --data-binary "@$planilha"); then
                status="${resposta##*$'\n'}"
                printf '%s\n' "${resposta%$'\n'*}"
                if [[ "$status" =~ ^2[0-9]{2}$ ]]; then
                    rm -- "$planilha"
                    echo "Envio para $ip concluído."
                    continue
                fi
                echo "Resposta HTTP $status de $ip." >&2
            fi
            echo "ERRO: envio pendente de '$nome' para $ip." >&2
            falhou=true
        done
    done

    if [ "$falhou" = true ]; then
        echo "Planilhas pendentes em '$lote'. Use $0 --retry-fails." >&2
        return 1
    fi
    rm -- "$IMPORTACOES_PENDENTES/atual"
    rm -rf -- "$lote"
}

preparar_e_enviar_planilhas() {
    local diretorio="$1" filtro="$2" ip indice planilha nome lote_anterior
    local -a planilhas=()

    for indice in "${!TIPOS_PLANILHA[@]}"; do
        if [ "$filtro" != todos ] && [ "$filtro" != "${TIPOS_PLANILHA[indice]}" ]; then
            continue
        fi
        if [ "$UPDATE_DATABASE" = true ]; then
            planilha="$diretorio/${NOMES_PLANILHA[indice]}"
            if [ ! -s "$planilha" ]; then
                echo "ERRO: planilha temporária ausente ou vazia: $planilha." >&2
                return 1
            fi
        else
            planilha=$(find "$diretorio" -type f -name "${NOMES_PLANILHA[indice]}" -printf '%T@ %p\n' |
                sort -n | tail -1 | cut -d' ' -f2-)
            if [ -z "$planilha" ]; then
                echo "AVISO: planilha '${NOMES_PLANILHA[indice]}' ausente em '$diretorio'. Pulando envio."
                continue
            fi
        fi
        planilhas[indice]="$planilha"
    done
    if [ "${#planilhas[@]}" -eq 0 ]; then
        return 0
    fi

    mkdir -m 700 -p -- "$IMPORTACOES_PENDENTES"
    LOTE_EM_PREPARACAO=$(mktemp -d "$IMPORTACOES_PENDENTES/lote.XXXXXXXX")
    for ip in "${IMPORT_IPS[@]}"; do
        mkdir -- "$LOTE_EM_PREPARACAO/$ip"
        for indice in "${!planilhas[@]}"; do
            nome="${NOMES_PLANILHA[indice]}"
            if [ "$filtro" = produtos ]; then
                nome='Produtos Simples.xlsx'
            fi
            cp -- "${planilhas[indice]}" "$LOTE_EM_PREPARACAO/$ip/$nome"
        done
    done

    # Publica o lote completo antes do primeiro POST. O lock serializa
    # criação, envio e retomada, e a troca do link é atômica.
    lote_anterior=$(readlink "$IMPORTACOES_PENDENTES/atual" || true)
    LINK_EM_PREPARACAO="$LOTE_EM_PREPARACAO.link"
    ln -s -- "${LOTE_EM_PREPARACAO##*/}" "$LINK_EM_PREPARACAO"
    mv -Tf -- "$LINK_EM_PREPARACAO" "$IMPORTACOES_PENDENTES/atual"
    LINK_EM_PREPARACAO=""
    local lote="$LOTE_EM_PREPARACAO"
    LOTE_EM_PREPARACAO=""
    if [[ "$lote_anterior" =~ ^lote\.[[:alnum:]]{8}$ ]]; then
        echo "Substituindo pendências da importação anterior pelo novo lote."
        rm -rf -- "$IMPORTACOES_PENDENTES/$lote_anterior"
    fi
    enviar_lote "$lote"
}

if [ "$RETRY_FAILS" = true ]; then
    if [ ! -L "$IMPORTACOES_PENDENTES/atual" ]; then
        echo "Nenhum envio pendente para retentar."
        exit 0
    fi
    LOTE_PENDENTE=$(readlink "$IMPORTACOES_PENDENTES/atual")
    if ! [[ "$LOTE_PENDENTE" =~ ^lote\.[[:alnum:]]{8}$ ]] ||
        [ ! -d "$IMPORTACOES_PENDENTES/$LOTE_PENDENTE" ]; then
        echo "ERRO: lote pendente não encontrado em '$IMPORTACOES_PENDENTES'." >&2
        exit 1
    fi
    enviar_lote "$IMPORTACOES_PENDENTES/$LOTE_PENDENTE"
    echo "Reenvio das planilhas pendentes concluído."
    exit 0
fi

ENV_FILE="$SCRIPT_DIR/.env"
if [ ! -f "$ENV_FILE" ]; then
  echo "ERRO: arquivo .env não encontrado em $SCRIPT_DIR. Copie .env.example para .env e preencha as credenciais."
  exit 1
fi

# Nunca use `source` para ler o .env: senhas com espaços ou caracteres do
# shell seriam interpretadas como comandos. O Node aplica a sintaxe de .env e
# retornamos somente os parâmetros não sensíveis necessários ao orquestrador.
if ! CONFIGURACAO_MULTIEMPRESA="$(node --env-file="$ENV_FILE" -e '
  console.log(process.env.EMPRESAS || "");
  console.log(process.env.EMPRESA_MASTER || "");
  console.log(process.env.MULTIEMPRESA || "");
  console.log(process.env.ONLY_PRODUCT || "");
')"; then
  echo "ERRO: não foi possível ler o arquivo .env. Verifique sua sintaxe."
  exit 1
fi

mapfile -t CONFIGURACAO_LINHAS <<< "$CONFIGURACAO_MULTIEMPRESA"
EMPRESAS="${CONFIGURACAO_LINHAS[0]}"
EMPRESA_MASTER="${CONFIGURACAO_LINHAS[1]}"
MULTIEMPRESA="${CONFIGURACAO_LINHAS[2]}"
ONLY_PRODUCT="${CONFIGURACAO_LINHAS[3]}"

if [ -z "${EMPRESAS:-}" ] || [ -z "${EMPRESA_MASTER:-}" ] || [ -z "${MULTIEMPRESA:-}" ]; then
  echo "ERRO: preencha EMPRESAS, EMPRESA_MASTER e MULTIEMPRESA no arquivo .env."
  exit 1
fi

IFS=',' read -r -a EMPRESAS_CONFIGURADAS <<< "$EMPRESAS"
EMPRESAS_ORDENADAS=("$EMPRESA_MASTER")
MASTER_ENCONTRADA=false
for EMPRESA in "${EMPRESAS_CONFIGURADAS[@]}"; do
  EMPRESA="${EMPRESA//[[:space:]]/}"
  [ -z "$EMPRESA" ] && continue
  if [ "$EMPRESA" = "$EMPRESA_MASTER" ]; then
    MASTER_ENCONTRADA=true
  else
    EMPRESAS_ORDENADAS+=("$EMPRESA")
  fi
done

if [ "$MASTER_ENCONTRADA" != true ]; then
  echo "ERRO: EMPRESA_MASTER ($EMPRESA_MASTER) deve constar em EMPRESAS."
  exit 1
fi

if [ -n "$RESTORE_BY" ]; then
  RESTORE_ENCONTRADA=false
  for EMPRESA in "${EMPRESAS_ORDENADAS[@]}"; do
    [ "$EMPRESA" = "$RESTORE_BY" ] && RESTORE_ENCONTRADA=true
  done
  if [ "$RESTORE_ENCONTRADA" != true ]; then
    echo "ERRO: a empresa informada em --restore-by ($RESTORE_BY) não consta em EMPRESAS."
    exit 2
  fi
fi

empresa_eh_only_product() {
  local empresa_procurada="$1"
  local empresa_configurada
  IFS=',' read -r -a EMPRESAS_ONLY_PRODUCT <<< "${ONLY_PRODUCT:-}"
  for empresa_configurada in "${EMPRESAS_ONLY_PRODUCT[@]}"; do
    empresa_configurada="${empresa_configurada//[[:space:]]/}"
    [ "$empresa_configurada" = "$empresa_procurada" ] && return 0
  done
  return 1
}

if [ "$UPDATE_DATABASE" = true ]; then
    TIPO_ATUALIZACAO="${TIPO_ATUALIZACAO:-todos}"
    DIRETORIO_TEMPORARIO=$(mktemp -d)

    echo "Atualização direta do banco com a empresa master $EMPRESA_MASTER ($TIPO_ATUALIZACAO)."
    cd "$SCRIPT_DIR"
    node app.js --empresa "$EMPRESA_MASTER" --importar-em "$DIRETORIO_TEMPORARIO" "$TIPO_ATUALIZACAO"
    preparar_e_enviar_planilhas "$DIRETORIO_TEMPORARIO" "$TIPO_ATUALIZACAO"
    echo "Atualização do banco concluída."
    exit 0
fi

# --- Configuração de Caminhos ---
ORIGEM_LOCAL_BASE="$SCRIPT_DIR/Backup"
DESTINO_REDE_BASE="/mnt/DEPARTAMENTOS/INFORMATICA/Backup Tiny/Backups"

if { [ "$EXPORT_ONLY" = true ] || [ "$AUDIT_ONLY" = true ]; } && { [ ! -d "$ORIGEM_LOCAL_BASE" ] || [ -z "$(ls -A "$ORIGEM_LOCAL_BASE")" ]; }; then
  echo "ERRO: não há conteúdo em '$ORIGEM_LOCAL_BASE' para processar."
  exit 1
fi

# --- SUDO cron-safe (nunca pede senha) ---
# Sempre use caminho absoluto do sudo (cron pode ter PATH diferente)
SUDO="/usr/bin/sudo -n"

# Falha rápido caso sudo NOPASSWD não esteja disponível (evita travar no cron)
# NÃO use "true" aqui — ele não está na whitelist e dá falso negativo.
if [ "$NO_EXPORT" != true ] && ! $SUDO /usr/bin/rsync --version >/dev/null 2>&1; then
  echo "ERRO: sudo NOPASSWD não está valendo neste contexto (sem TTY)."
  echo "Dica: verifique /etc/sudoers.d/tiny-backup e teste: sudo -n /usr/bin/rsync --version"
  exit 1
fi

echo "========================================================"
echo "Robô de Backup e Organização do Tiny ERP"
echo "Data: $(date)"
echo "========================================================"

# --- Etapa 1: Gerar o backup local com Node.js ---
if [ "$EXPORT_ONLY" = true ] || [ "$AUDIT_ONLY" = true ]; then
    if [ "$AUDIT_ONLY" = true ]; then
        echo -e "\n>>> ETAPA 1: Downloads ignorados (--audit).\n"
    else
        echo -e "\n>>> ETAPA 1: Geração local ignorada (--export).\n"
    fi
else
    echo -e "\n>>> ETAPA 1: Gerando backup do dia (Node.js)\n"
    cd "$SCRIPT_DIR"

    echo "Executando o navegador em modo headless (configuração fixa)."
    INICIAR_EXECUCAO=true
    if [ -n "$RESTORE_BY" ]; then
        INICIAR_EXECUCAO=false
    fi
    for EMPRESA in "${EMPRESAS_ORDENADAS[@]}"; do
        if [ -n "$RESTORE_BY" ] && [ "$EMPRESA" = "$RESTORE_BY" ]; then
            INICIAR_EXECUCAO=true
        fi
        if [ "$INICIAR_EXECUCAO" != true ]; then
            echo "Pulando empresa já concluída antes de --restore-by: $EMPRESA"
            continue
        fi

        ARGUMENTOS_NODE=(app.js --empresa "$EMPRESA")
        if [ "$EMPRESA" = "$RESTORE_BY" ]; then
            ARGUMENTOS_NODE+=(--restore)
            [ -n "$INDEX_SHEET" ] && ARGUMENTOS_NODE+=(--index-sheet "$INDEX_SHEET")
        fi
        if [ "$EMPRESA" = "$EMPRESA_MASTER" ]; then
            echo "Iniciando backup completo da empresa master: $EMPRESA"
            node "${ARGUMENTOS_NODE[@]}"
        elif empresa_eh_only_product "$EMPRESA"; then
            echo "Iniciando backup somente de Produtos da empresa: $EMPRESA"
            node "${ARGUMENTOS_NODE[@]}" --only_prod
        else
            echo "Iniciando backup completo da empresa: $EMPRESA"
            node "${ARGUMENTOS_NODE[@]}"
        fi
    done
fi

if [ "$EXPORT_ONLY" != true ]; then
    echo -e "\n>>> ETAPA DE AUDITORIA: Consolidando Produtos das empresas configuradas.\n"
    node "$SCRIPT_DIR/app.js" --audit
else
    echo -e "\n>>> ETAPA DE AUDITORIA: Ignorada (--export).\n"
fi

if [ "$NO_EXPORT" = true ]; then
    echo "\n>>> Exportação desativada: os backups foram mantidos em '$ORIGEM_LOCAL_BASE'."
    echo "========================================================"
    echo "✅ Processo concluído sem envio ao compartilhamento de rede."
    echo "========================================================"
    exit 0
fi

# --- Etapa 2: Sincronizar o backup local com a rede ---
echo -e "\n>>> ETAPA 2: Sincronizando backup local com a rede\n"

if [ ! -d "$ORIGEM_LOCAL_BASE" ] || [ -z "$(ls -A "$ORIGEM_LOCAL_BASE")" ]; then
    echo "AVISO: Diretório de backup local '$ORIGEM_LOCAL_BASE' está vazio ou não existe. Pulando sincronização."
else
    echo "Movendo e limpando o conteúdo de '$ORIGEM_LOCAL_BASE' para '$DESTINO_REDE_BASE'..."
    $SUDO /usr/bin/rsync -av --remove-source-files "$ORIGEM_LOCAL_BASE/" "$DESTINO_REDE_BASE/"
    echo "Sincronização e limpeza local concluídas."

    # --- AJUSTE FINAL: Garante a remoção completa da pasta de origem ---
    echo "Removendo o diretório de trabalho local '$ORIGEM_LOCAL_BASE'..."
    rm -rf "$ORIGEM_LOCAL_BASE"
    echo "Limpeza local finalizada."
fi

# --- Etapa 3: Organizar e arquivar backups na rede ---
echo -e "\n>>> ETAPA 3: Verificando e arquivando backups na rede\n"

ANO_ATUAL=$(date +%Y)
MES_ATUAL=$(date +%m)

# Encontra todas as pastas diárias (DD.MM.AAAA) e mensais (Mês MM-AAAA)
PASTAS_DIARIAS=$($SUDO /usr/bin/find "$DESTINO_REDE_BASE" -maxdepth 1 -type d -regextype posix-extended -regex ".*/[0-9]{2}\.[0-9]{2}\.[0-9]{4}$" -printf "%f\n")
PASTAS_MENSAIS=$($SUDO /usr/bin/find "$DESTINO_REDE_BASE" -maxdepth 1 -type d -regextype posix-extended -regex ".*/Mês [0-9]{2}-[0-9]{4}$" -printf "%f\n")

# --- Bloco A: Arquiva meses passados do ANO CORRENTE ---
if [ -n "$PASTAS_DIARIAS" ]; then
    echo "Verificando pastas diárias do ano corrente..."
    while IFS= read -r PASTA_DIA; do
        MES_PASTA=$(echo "$PASTA_DIA" | cut -d. -f2)
        ANO_PASTA=$(echo "$PASTA_DIA" | cut -d. -f3)

        if [ "$ANO_PASTA" -eq "$ANO_ATUAL" ] && [ "$MES_PASTA" -lt "$MES_ATUAL" ]; then
            PASTA_MES_ARQUIVO="Mês ${MES_PASTA}-${ANO_PASTA}"
            CAMINHO_ARQUIVO_MES="$DESTINO_REDE_BASE/$PASTA_MES_ARQUIVO"
            echo "Arquivando dia do mês anterior (ano corrente): '$PASTA_DIA' -> '$PASTA_MES_ARQUIVO'"
            $SUDO /usr/bin/mkdir -p "$CAMINHO_ARQUIVO_MES"
            $SUDO /usr/bin/mv "$DESTINO_REDE_BASE/$PASTA_DIA" "$CAMINHO_ARQUIVO_MES/"
        fi
    done <<< "$PASTAS_DIARIAS"
fi

# --- Bloco B: Agrupa tudo de ANOS ANTERIORES ---
echo "Verificando itens de anos anteriores para arquivamento geral..."
# Junta as duas listas (diárias e mensais) para verificação
ALL_PASTAS=$(printf "%s\n%s" "$PASTAS_DIARIAS" "$PASTAS_MENSAIS")

if [ -n "$ALL_PASTAS" ]; then
    while IFS= read -r PASTA; do
        # Extrai o ano. Funciona para "DD.MM.AAAA" e "Mês MM-AAAA"
        ANO_PASTA=$(echo "$PASTA" | grep -o '[0-9]\{4\}')

        if [[ -n "$ANO_PASTA" && "$ANO_PASTA" -lt "$ANO_ATUAL" ]]; then
            PASTA_ANO_ARQUIVO="Backups de ${ANO_PASTA}"
            CAMINHO_ARQUIVO_ANO="$DESTINO_REDE_BASE/$PASTA_ANO_ARQUIVO"
            echo "Arquivando item de ano anterior: '$PASTA' -> '$PASTA_ANO_ARQUIVO'"
            $SUDO /usr/bin/mkdir -p "$CAMINHO_ARQUIVO_ANO"
            $SUDO /usr/bin/mv "$DESTINO_REDE_BASE/$PASTA" "$CAMINHO_ARQUIVO_ANO/"
        fi
    done <<< "$ALL_PASTAS"
fi

echo "Organização da rede concluída."

# --- Etapa 4: Enviar somente o backup completo da empresa master aos servidores ---
echo -e "\n>>> ETAPA 4: Localizando backup da empresa master para envio ao servidor\n"

# Formato da pasta do dia: DD.MM.AAAA (ex.: 10.12.2025)
DATA_HOJE_DIR="$(date +'%d.%m.%Y')"
BACKUP_HOJE_DIR="${DESTINO_REDE_BASE}/${DATA_HOJE_DIR}"
DIRETORIO_BACKUP_MASTER="$(find "$BACKUP_HOJE_DIR" -mindepth 1 -maxdepth 1 -type d -name 'Backup *' -print 2>/dev/null | grep -F " [$EMPRESA_MASTER]" | head -n 1)"

if [ -n "$DIRETORIO_BACKUP_MASTER" ] && [ -d "$DIRETORIO_BACKUP_MASTER" ]; then
    echo "Diretório de backup da empresa master: $DIRETORIO_BACKUP_MASTER"
    preparar_e_enviar_planilhas "$DIRETORIO_BACKUP_MASTER" todos
else
    echo "AVISO: Nenhum backup da empresa master '$EMPRESA_MASTER' foi encontrado em '$BACKUP_HOJE_DIR'. Pulando envio das planilhas."
fi

echo "========================================================"
echo "✅ Processo completo!"
echo "========================================================"

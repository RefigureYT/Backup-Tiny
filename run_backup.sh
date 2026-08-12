#!/bin/bash

# Garante que o script pare se qualquer comando falhar
set -e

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

# --- SUDO cron-safe (nunca pede senha) ---
# Sempre use caminho absoluto do sudo (cron pode ter PATH diferente)
SUDO="/usr/bin/sudo -n"

# Falha rápido caso sudo NOPASSWD não esteja disponível (evita travar no cron)
# NÃO use "true" aqui — ele não está na whitelist e dá falso negativo.
if ! $SUDO /usr/bin/rsync --version >/dev/null 2>&1; then
  echo "ERRO: sudo NOPASSWD não está valendo neste contexto (sem TTY)."
  echo "Dica: verifique /etc/sudoers.d/tiny-backup e teste: sudo -n /usr/bin/rsync --version"
  exit 1
fi

# --- Configuração de Caminhos ---
ORIGEM_LOCAL_BASE="$SCRIPT_DIR/Backup"
DESTINO_REDE_BASE="/mnt/DEPARTAMENTOS/INFORMATICA/Backup Tiny/Backups"

echo "========================================================"
echo "Robô de Backup e Organização do Tiny ERP"
echo "Data: $(date)"
echo "========================================================"

# --- Etapa 1: Gerar o backup local com Node.js ---
echo -e "\n>>> ETAPA 1: Gerando backup do dia (Node.js)\n"
cd "$SCRIPT_DIR"

# -------------------------------------------------------------------
# !!! DESCOMENTE A LINHA ABAIXO PARA A EXECUÇÃO NORMAL DO SCRIPT !!!
if [ "${BACKUP_TINY_HEADLESS:-false}" = "true" ]; then
    echo "Executando o navegador em modo headless (BACKUP_TINY_HEADLESS=true)."
    node app.js
else
    if ! command -v xvfb-run >/dev/null 2>&1; then
        echo "ERRO: BACKUP_TINY_HEADLESS não é true e o modo visível precisa do xvfb-run."
        echo "Instale o pacote Xvfb (por exemplo: sudo apt install xvfb) ou defina BACKUP_TINY_HEADLESS=true."
        exit 1
    fi

    echo "Executando o navegador visível em um display virtual Xvfb."
    xvfb-run -a --server-args='-screen 0 1920x1080x24' node app.js
fi
# -------------------------------------------------------------------
# echo "!!! AVISO: Execução do 'node app.js' pulada para fins de teste."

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

# --- Etapa 4: Localizar planilhas de backup e enviar para o servidor ---
echo -e "\n>>> ETAPA 4: Localizando planilhas de backup para envio ao servidor\n"

# Formato da pasta do dia: DD.MM.AAAA (ex.: 10.12.2025)
DATA_HOJE_DIR="$(date +'%d.%m.%Y')"
BACKUP_HOJE_DIR="${DESTINO_REDE_BASE}/${DATA_HOJE_DIR}"

# Config do endpoint
IMPORT_URL_BASE="http://192.168.15.121:9774/importar-produtos"
CHUNK_SIZE="1000"
CONTENT_TYPE="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

if [ -d "$BACKUP_HOJE_DIR" ]; then
    echo "Diretório de backup de hoje: $BACKUP_HOJE_DIR"
    echo

    # =========================================================
    # 1) PRODUTOS
    # =========================================================
    PLANILHA_PRODUTOS=$(find "$BACKUP_HOJE_DIR" \
        -type f \
        -name 'Produtos Geral (Backup).xlsx' \
        -printf '%T@ %p\n' \
        | sort -n \
        | tail -1 \
        | cut -d' ' -f2-)

    if [ -z "$PLANILHA_PRODUTOS" ]; then
        echo "AVISO: Nenhuma planilha 'Produtos Geral (Backup).xlsx' encontrada em '$BACKUP_HOJE_DIR'. Pulando envio de PRODUTOS."
    else
        echo "Planilha de PRODUTOS encontrada:"
        echo "  $PLANILHA_PRODUTOS"
        echo "Enviando PRODUTOS para o servidor de importação..."

        curl -X POST "${IMPORT_URL_BASE}?chunkSize=${CHUNK_SIZE}" \
          -H "Content-Type: ${CONTENT_TYPE}" \
          --data-binary "@${PLANILHA_PRODUTOS}"

        echo "✅ Envio de PRODUTOS concluído."
        echo
    fi

    # =========================================================
    # 2) COMPOSIÇÃO (KITS)
    # =========================================================
    PLANILHA_COMPOSICAO=$(find "$BACKUP_HOJE_DIR" \
        -type f \
        -name 'Composicao Geral (Backup).xlsx' \
        -printf '%T@ %p\n' \
        | sort -n \
        | tail -1 \
        | cut -d' ' -f2-)

    if [ -z "$PLANILHA_COMPOSICAO" ]; then
        echo "AVISO: Nenhuma planilha 'Composicao Geral (Backup).xlsx' encontrada em '$BACKUP_HOJE_DIR'. Pulando envio de COMPOSICAO."
    else
        echo "Planilha de COMPOSICAO encontrada:"
        echo "  $PLANILHA_COMPOSICAO"
        echo "Enviando COMPOSICAO para o servidor de importação..."

        curl -X POST "${IMPORT_URL_BASE}?chunkSize=${CHUNK_SIZE}&tipo=COMPOSICAO" \
          -H "Content-Type: ${CONTENT_TYPE}" \
          --data-binary "@${PLANILHA_COMPOSICAO}"

        echo "✅ Envio de COMPOSICAO concluído."
        echo
    fi

    # =========================================================
    # 3) FABRICADOS
    # =========================================================
    PLANILHA_FABRICADOS=$(find "$BACKUP_HOJE_DIR" \
        -type f \
        -name 'Fabricados Geral (Backup).xlsx' \
        -printf '%T@ %p\n' \
        | sort -n \
        | tail -1 \
        | cut -d' ' -f2-)

    if [ -z "$PLANILHA_FABRICADOS" ]; then
        echo "AVISO: Nenhuma planilha 'Fabricados Geral (Backup).xlsx' encontrada em '$BACKUP_HOJE_DIR'. Pulando envio de FABRICADOS."
    else
        echo "Planilha de FABRICADOS encontrada:"
        echo "  $PLANILHA_FABRICADOS"
        echo "Enviando FABRICADOS para o servidor de importação..."

        curl -X POST "${IMPORT_URL_BASE}?tipo=FABRICADO" \
          -H "Content-Type: ${CONTENT_TYPE}" \
          --data-binary "@${PLANILHA_FABRICADOS}"

        echo "✅ Envio de FABRICADOS concluído."
        echo
    fi

else
    echo "AVISO: Diretório de backup de hoje '$BACKUP_HOJE_DIR' não existe. Pulando envio das planilhas."
fi

echo "========================================================"
echo "✅ Processo completo!"
echo "========================================================"

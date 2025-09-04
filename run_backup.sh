#!/bin/bash

# Garante que o script pare se qualquer comando falhar
set -e

# --- Configuração de Caminhos ---
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" &> /dev/null && pwd)"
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
node app.js
# -------------------------------------------------------------------
# echo "!!! AVISO: Execução do 'node app.js' pulada para fins de teste."

# --- Etapa 2: Sincronizar o backup local com a rede ---
echo -e "\n>>> ETAPA 2: Sincronizando backup local com a rede\n"

if [ ! -d "$ORIGEM_LOCAL_BASE" ] || [ -z "$(ls -A "$ORIGEM_LOCAL_BASE")" ]; then
    echo "AVISO: Diretório de backup local '$ORIGEM_LOCAL_BASE' está vazio ou não existe. Pulando sincronização."
else
    echo "Movendo e limpando o conteúdo de '$ORIGEM_LOCAL_BASE' para '$DESTINO_REDE_BASE'..."
    sudo rsync -av --remove-source-files "$ORIGEM_LOCAL_BASE/" "$DESTINO_REDE_BASE/"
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
PASTAS_DIARIAS=$(sudo find "$DESTINO_REDE_BASE" -maxdepth 1 -type d -regextype posix-extended -regex ".*/[0-9]{2}\.[0-9]{2}\.[0-9]{4}$" -printf "%f\n")
PASTAS_MENSAIS=$(sudo find "$DESTINO_REDE_BASE" -maxdepth 1 -type d -regextype posix-extended -regex ".*/Mês [0-9]{2}-[0-9]{4}$" -printf "%f\n")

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
            sudo mkdir -p "$CAMINHO_ARQUIVO_MES"
            sudo mv "$DESTINO_REDE_BASE/$PASTA_DIA" "$CAMINHO_ARQUIVO_MES/"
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
            sudo mkdir -p "$CAMINHO_ARQUIVO_ANO"
            sudo mv "$DESTINO_REDE_BASE/$PASTA" "$CAMINHO_ARQUIVO_ANO/"
        fi
    done <<< "$ALL_PASTAS"
fi

echo "Organização da rede concluída."
echo "========================================================"
echo "✅ Processo completo!"
echo "========================================================"

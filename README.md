# Robô de Backup do Tiny ERP para Jaú Pesca

## 📖 Visão Geral

Este projeto consiste em um robô de automação para realizar backups de dados críticos do **Tiny ERP**. O sistema foi desenvolvido para garantir a segurança e a integridade das informações da **Jaú Pesca**, executando cópias de segurança de forma periódica e organizada.

O robô é composto por dois scripts principais:
1.  `app.js`: Um script Node.js que utiliza a biblioteca **Puppeteer** para navegar no sistema Tiny ERP, extrair, processar e organizar localmente os relatórios de **Produtos** e **Composição de Kits**.
2.  `run_backup.sh`: Um script Shell (Bash) que atua como orquestrador. Ele executa o `app.js`, move os backups gerados para um compartilhamento de rede seguro e realiza a manutenção e o arquivamento dos backups antigos.

O sistema é projetado para rodar em um servidor Linux dedicado e ser agendado para execução automática, garantindo backups consistentes sem intervenção manual.

---

## ✨ Funcionalidades Principais

-   **Extração Automatizada:** Faz login no Tiny ERP e baixa sistematicamente todas as planilhas de produtos e composição de kits.
-   **Processamento de Dados:** Converte arquivos `.xls` para `.xlsx` e consolida múltiplas planilhas em arquivos mestres.
-   **Estrutura de Pastas Inteligente:** Organiza os backups em uma hierarquia clara na rede: `ANO/MÊS/DIA/(MANHÃ ou TARDE)`.
-   **Arquivamento Automático:** Move backups de meses e anos anteriores para pastas de arquivo, mantendo o diretório principal sempre limpo e organizado.
-   **Limpeza de Recursos:** Apaga os arquivos temporários do servidor local após a transferência bem-sucedida para a rede, otimizando o espaço em disco.
-   **Agendamento:** Configurado para rodar duas vezes ao dia (6h e 18h) via **Cron**, garantindo cópias de segurança atualizadas.

---

## 🛠️ Pré-requisitos

Para que o robô funcione corretamente, o servidor Linux deve ter os seguintes componentes instalados:

1.  **Node.js e NPM:** Para executar o script `app.js`.
    ```bash
    sudo apt update
    sudo apt install nodejs npm
    ```
2.  **Dependências do Puppeteer:** O Puppeteer precisa de algumas bibliotecas para renderizar as páginas web.
    ```bash
    sudo apt install -y gconf-service libasound2 libatk1.0-0 libc6 libcairo2 libcups2 libdbus-1-3 libexpat1 libfontconfig1 libgcc1 libgconf-2-4 libgdk-pixbuf2.0-0 libglib2.0-0 libgtk-3-0 libnspr4 libpango-1.0-0 libpangocairo-1.0-0 libstdc++6 libx11-6 libx11-xcb1 libxcb1 libxcomposite1 libxcursor1 libxdamage1 libxext6 libxfixes3 libxi6 libxrandr2 libxrender1 libxss1 libxtst6 ca-certificates fonts-liberation libappindicator1 libnss3 lsb-release xdg-utils wget
    ```
3.  **CIFS Utilities:** Para montar o compartilhamento de rede do Windows Server.
    ```bash
    sudo apt install cifs-utils
    ```

---

## ⚙️ Guia de Configuração

Siga estes passos para configurar o ambiente do zero.

### 1. Clonar ou Copiar o Projeto

Transfira os arquivos do projeto para um diretório no servidor. Ex: `/home/desenvolvedor/Backup-Tiny`.

### 2. Instalar Dependências do Node.js

Navegue até a pasta do projeto e execute:
```bash
npm install
```

### 3. Configurar Credenciais

O script `app.js` foi refatorado para usar um arquivo `creds.json`. Crie este arquivo na raiz do projeto com o seguinte conteúdo, substituindo pelos dados de acesso corretos:

**creds.json**
```json
{
  "usuario_tiny": "seu_usuario_de_backup@empresa.com",
  "senha_tiny": "SuaSenhaSuperSecreta"
}
```

### 4. Configurar o Compartilhamento de Rede (`fstab`)

Para que o servidor tenha acesso permanente à pasta de rede, edite o arquivo `/etc/fstab`.

1.  **Crie um arquivo de credenciais da rede:**
    ```bash
    sudo nano /etc/samba/credentials
    ```
    Adicione o conteúdo (usuário e senha para acessar o compartilhamento do Windows):
    ```
    username=gestaoti
    password=SenhaDoUsuarioDeRede
    ```
    Proteja este arquivo:
    ```bash
    sudo chmod 600 /etc/samba/credentials
    ```

2.  **Adicione a linha de montagem ao `/etc/fstab`:**
    ```bash
    sudo nano /etc/fstab
    ```
    Adicione a seguinte linha no final do arquivo, ajustando o IP e o UID/GID se necessário (use o comando `id seu_usuario` para descobrir seu UID/GID):
    ```
    //192.168.15.254/depto$ /mnt/DEPARTAMENTOS cifs credentials=/etc/samba/credentials,uid=1000,gid=1000,file_mode=0775,dir_mode=0775,iocharset=utf8,vers=3.0 0 0
    ```

3.  **Teste a montagem:**
    ```bash
    sudo mount -a
    ```
    Se nenhum erro aparecer, a montagem foi bem-sucedida.

### 5. Configurar a Automação (`cron`)

1.  **Permita a execução sem senha (Sudoers):**
    Execute `sudo visudo` e adicione a linha abaixo no final, usando o caminho absoluto para o script:
    ```
    # Permite que o usuário 'desenvolvedor' execute o script de backup sem senha
    desenvolvedor ALL=(ALL) NOPASSWD: /home/desenvolvedor/Backup-Tiny/run_backup.sh
    ```

2.  **Agende a tarefa no Cron:**
    Execute `crontab -e` e adicione a linha abaixo para rodar o script todos os dias às 6h e 18h, salvando a saída em um arquivo de log.
    ```
    0 6,18 * * * /home/desenvolvedor/Backup-Tiny/run_backup.sh >> /home/desenvolvedor/Backup-Tiny/backup.log 2>&1
    ```

---

### 6. Modo do navegador

Por compatibilidade com o fluxo original validado manualmente, o navegador abre
**visível** por padrão (`BACKUP_TINY_HEADLESS=false`). Em um servidor sem
interface gráfica, o `run_backup.sh` mantém esse modo usando um display virtual
e exige que o pacote `xvfb` — que fornece o comando `xvfb-run` — esteja
instalado:

```bash
sudo apt-get update && sudo apt-get install -y xvfb
```

Como alternativa, o Chromium pode rodar sem janela. Defina a variável no
ambiente que inicia o backup. Para um processo já cadastrado no PM2:

```bash
BACKUP_TINY_HEADLESS=true pm2 restart backup-tiny --update-env
pm2 save
```

Para um agendamento no `cron`, coloque a variável antes do comando do backup:

```cron
0 6,18 * * * BACKUP_TINY_HEADLESS=true /caminho/absoluto/run_backup.sh >> /caminho/absoluto/backup.log 2>&1
```

Para voltar ao modo visível no PM2, reinicie com
`BACKUP_TINY_HEADLESS=false pm2 restart backup-tiny --update-env` e execute
`pm2 save`. No cron, remova a atribuição ou use
`BACKUP_TINY_HEADLESS=false`. O log registra o modo escolhido; a variável não
contém credenciais.

---

## 🚀 Execução Manual

Para testar o processo a qualquer momento, navegue até a pasta do projeto e execute o script orquestrador:
```bash
./run_backup.sh
```
**Observação:** Certifique-se de que o script `run_backup.sh` tenha permissão de execução:
```bash
chmod +x run_backup.sh
```

---

## 📂 Estrutura de Arquivos de Backup

O resultado final na pasta de rede (`/mnt/DEPARTAMENTOS/INFORMATICA/Backup Tiny/Backups`) terá a seguinte estrutura:

```
Backups/
├── Backups de 2024/
│   ├── Mês 12-2024/
│   │   └── 31.12.2024/
│   └── ...
├── Mês 08-2025/
│   ├── 01.08.2025/
│   └── ...
├── 01.09.2025/
│   ├── Backup 1 (MANHÃ)/
│   │   ├── Produtos/
│   │   │   ├── Planilha Consolidada/
│   │   │   └── Planilhas Individuais/
│   │   └── Composição/
│   │       ├── ...
│   └── Backup 2 (TARDE)/
│       ├── ...
└── ... (outros dias do mês corrente)
```

# Robô de Backup do Tiny ERP para Jaú Pesca

## Contexto para agentes de IA

Antes de iniciar uma tarefa, consulte o [registro de contexto e decisões](docs/how_do/contexto-e-decisoes.md). Atualize esse registro a cada interação com os pedidos, decisões, motivos, datas, exemplos relevantes, ações, evidências e pendências, para preservar a continuidade entre agentes.

## 📖 Visão Geral

Este projeto consiste em um robô de automação para realizar backups de dados críticos do **Tiny ERP**. O sistema foi desenvolvido para garantir a segurança e a integridade das informações da **Jaú Pesca**, executando cópias de segurança de forma periódica e organizada.

O robô é composto por dois scripts principais:

1. `app.js`: usa **Puppeteer** para entrar no Tiny ERP, baixar e consolidar Produtos, Composição de Kits e Fabricados.
2. `run_backup.sh`: orquestra as empresas, gera a auditoria, sincroniza os arquivos com o compartilhamento de rede e arquiva backups antigos.

Ao final, a Etapa 4 envia as planilhas consolidadas da empresa master para
`192.168.15.121` e depois para `187.41.119.29`, ambos na porta `9774`, no endpoint
`/importar-produtos`. Para cada servidor, a ordem é Produtos, Composição e
Fabricados. Os destinos estão na lista `IMPORT_IPS` em `run_backup.sh`.
Com `--no-export`, essa etapa também é ignorada.

O sistema é projetado para rodar em um servidor Linux dedicado e ser agendado para execução automática, garantindo backups consistentes sem intervenção manual.

---

## ✨ Funcionalidades Principais

-   **Extração Multiempresa:** Processa a empresa master primeiro e depois as demais empresas definidas no `.env`.
-   **Downloads Seletivos:** Empresas em `ONLY_PRODUCT` baixam somente Produtos para reduzir o tempo da execução.
-   **Processamento de Dados:** Converte arquivos `.xls` para `.xlsx` e consolida múltiplas planilhas em arquivos mestres.
-   **Auditoria de Produtos:** Gera um relatório compacto de divergências entre a empresa master e as empresas auditadas.
-   **Estrutura de Pastas Inteligente:** Organiza os backups por data, período e empresa.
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

O script usa as credenciais e a configuração multiempresa do arquivo `.env`, que não é versionado. Copie o modelo e preencha os dados de acesso:

```bash
cp .env.example .env
```

As variáveis disponíveis estão documentadas em [.env.example](.env.example):

| Variável | Finalidade |
| --- | --- |
| `EMPRESAS` | Lista de empresas que participam do backup, separadas por vírgula. |
| `EMPRESA_MASTER` | Empresa executada primeiro, sempre com backup completo e usada na importação no banco. |
| `MULTIEMPRESA` | `true` para uma senha compartilhada; `false` para senhas por empresa. |
| `USUARIO_<EMPRESA>` | Usuário do Tiny de cada empresa. |
| `SENHA_MULTIEMPRESA` | Senha usada quando `MULTIEMPRESA=true`. |
| `SENHA_<EMPRESA>` | Senha individual usada quando `MULTIEMPRESA=false`. |
| `AUDITORIA` | Empresas incluídas na comparação da auditoria. A master deve estar na lista. |
| `ONLY_PRODUCT` | Empresas que baixarão somente Produtos. A master continua completa. |

Ao executar `./run_backup.sh`, a empresa master é processada primeiro. Cada
backup é salvo como `Backup 1 (MANHÃ) [EMPRESA]` ou `Backup 2 (TARDE) [EMPRESA]`.

### Execução, auditoria e depuração

O fluxo normal baixa todas as empresas, gera a auditoria e exporta o resultado:

```bash
./run_backup.sh
```

Use `--no-export` para executar os downloads e a auditoria, mas manter os
arquivos localmente em `Backup/`:

```bash
./run_backup.sh --no-export
```

Use `--audit` para pular os downloads, criar novamente a auditoria com o que
já existe em `Backup/` e exportar o resultado. Se `Backup/` estiver vazio ou
se faltar uma empresa configurada em `AUDITORIA`, a execução é interrompida:

```bash
./run_backup.sh --audit
```

Combine `--audit` e `--no-export` para gerar somente o relatório local:

```bash
./run_backup.sh --audit --no-export
```

Use `--export` para pular downloads e auditoria, exportando apenas o conteúdo
existente em `Backup/`. `--only-export` permanece como alias compatível:

```bash
./run_backup.sh --export
```

O relatório é salvo como `Auditoria de Produtos Manhã.xlsx` ou `Auditoria de
Produtos Tarde.xlsx` na pasta do dia. Ele não replica todas as planilhas de
Produtos: contém somente achados, em abas de resumo, SKU/nome vazios,
duplicidades, produtos faltando ou extras, nomes divergentes e estoque
negativo. Cada linha informa a empresa, SKU, ID, origem e número da linha.

Se uma execução falhar, use `--restore-by EMPRESA` para iniciar pela empresa
que falhou, sem repetir as anteriores. O diretório `trabalho` é preservado
nessa primeira empresa e as páginas já baixadas são ignoradas automaticamente:

```bash
./run_backup.sh --restore-by AT
```

Para retomar Produtos a partir de uma página específica, inclua
`--index-sheet N`. As páginas anteriores precisam existir em `trabalho`; isso
evita consolidar um backup incompleto. O índice corresponde à ordem exibida no
log, por exemplo `[9/20]`:

```bash
./run_backup.sh --restore-by AT --index-sheet 9
```

As opções `--export` e `--audit` não podem ser combinadas entre si, nem com
`--restore-by` ou `--index-sheet`. `--export` também não pode ser combinado
com `--no-export`.

### Atualizar o banco sem salvar backup no SRVAD

O modo direto usa somente a conta definida em `EMPRESA_MASTER` (JP na
configuração da Jaú Pesca). Ele baixa e consolida as planilhas em uma pasta
temporária local, envia para as duas APIs de importação na ordem configurada
e limpa a pasta de downloads ao terminar.
O modo dispensa auditoria, sincronização e arquivamento no SRVAD.

| Comando | O que atualiza |
| --- | --- |
| `./run_backup.sh --update-database` | Produtos, composição dos kits e estrutura dos fabricados. |
| `./run_backup.sh --kit` | Composição dos kits. |
| `./run_backup.sh --fabricados` | Estrutura dos produtos fabricados. |
| `./run_backup.sh --produtos` | Insere ou atualiza produtos simples por ID e preserva as demais classes e os registros ausentes da planilha. |

Os seletores também podem ser usados com `--update-database`, um por vez.
`--fabricado` é um alias de `--fabricados`. O modo direto é incompatível com
`--no-export`, `--export`, `--audit` e as opções de retomada.

Para usar `--produtos`, publique nos dois servidores a versão do
`Import-DB-Tiny-To-Postgres` que aceita `tipo=PRODUTOS_SIMPLES`. A API
confere a coluna Tipo do Produto antes de inserir ou atualizar os registros.
### Reenviar planilhas pendentes

```bash
./run_backup.sh --retry-fails
```

O comando usa as planilhas já consolidadas do último lote de importação,
tanto no modo direto quanto no backup normal. Cada planilha é registrada
por destino. Quando a API confirma o envio com HTTP 2xx, a cópia daquele
destino é removida. Se um envio falhar, o robô tenta os demais e mantém
as planilhas pendentes em `.importacoes-pendentes/` para reenvio.

O reenvio funciona sem novo download do Tiny e sem acessar o compartilhamento
do SRVAD. Use a opção sozinha. Quando outro lote chega à etapa de importação,
ele substitui o anterior. Para recuperar o lote existente, rode
`--retry-fails` antes de iniciar uma nova importação.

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

1.  **Permita os comandos de sincronização sem senha (Sudoers):**
    Execute `sudo visudo` e permita os binários utilizados pelo script:
    ```
    desenvolvedor ALL=(root) NOPASSWD: /usr/bin/rsync, /usr/bin/find, /usr/bin/mkdir, /usr/bin/mv
    ```
    Ajuste o usuário e valide essa permissão conforme a política do servidor.

2.  **Agende a tarefa no Cron:**
    Execute `crontab -e` e adicione a linha abaixo para rodar o script todos os dias às 6h e 18h, salvando a saída em um arquivo de log.
    ```
    0 6,18 * * * /home/desenvolvedor/Backup-Tiny/run_backup.sh >> /home/desenvolvedor/Backup-Tiny/backup.log 2>&1
    ```

---

### 6. Modo do navegador

O Chromium sempre é iniciado em modo **headless**. Essa configuração não
depende de `DISPLAY`, Xvfb nem da variável `BACKUP_TINY_HEADLESS`, sendo
adequada ao servidor sem interface gráfica. A inicialização também usa
`--disable-gpu` para evitar dependência de aceleração gráfica.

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
│   ├── Auditoria de Produtos Manhã.xlsx
│   ├── Backup 1 (MANHÃ) [JP]/
│   │   ├── Produtos/
│   │   │   ├── Planilha Consolidada/
│   │   │   └── Planilhas Individuais/
│   │   └── Composição/
│   │       ├── ...
│   ├── Backup 1 (MANHÃ) [LT]/
│   │   └── Produtos/
│   └── Backup 2 (TARDE) [JP]/
│       ├── ...
└── ... (outros dias do mês corrente)
```

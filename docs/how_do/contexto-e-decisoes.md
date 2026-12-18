# Contexto e decisões do projeto

Este registro preserva o contexto das conversas de trabalho para continuidade por outros agentes de IA. Deve ser consultado no início de cada tarefa e atualizado a cada interação com solicitações, respostas relevantes, decisões, justificativas, exemplos, ações previstas, resultados e pendências.

## Política de registro

- Registrar a data da conversa no fuso `America/Sao_Paulo`, o pedido do usuário e seu contexto.
- Explicar o que foi decidido, por quem, por que e quais consequências ou alternativas relevantes foram discutidas. Distinguir decisões do usuário de escolhas técnicas do agente.
- Distinguir fatos verificados, hipóteses, propostas, decisões aprovadas, ações realizadas e pendências.
- Relacionar arquivos, evidências e validações aos resultados. Não declarar execução, aprovação independente ou testes sem evidência.
- Consolidar conhecimento técnico nas SPECs do domínio e progresso nos artefatos da iniciativa quando existirem; manter aqui o histórico e os links, evitando cópias divergentes.
- Preservar decisões anteriores. Quando houver mudança, registrar a nova decisão e indicar qual foi substituída.
- Registrar explicações e justificativas objetivas, sem cadeias internas de raciocínio, credenciais, tokens ou outros segredos. Conversas com dados sensíveis devem ser resumidas com esses dados omitidos.
- Antes de encerrar cada rodada, atualizar o contexto e informar o caminho do registro ao usuário quando pertinente.

## 2026-11-13 — Orientação inicial sobre documentação

### Solicitação do usuário

O usuário indicou [ORCHESTRATOR_SYSTEM_PROMPT_V3.md](../../ORCHESTRATOR_SYSTEM_PROMPT_V3.md) como referência de atuação e pediu que tudo o que for conversado fique documentado, incluindo pontos importantes, o que será feito, motivos, datas das decisões e exemplos. A finalidade explícita é fornecer contexto futuro a outros agentes de IA.

### Decisões e motivos

- **Diretriz do usuário:** manter documentação contínua das conversas. **Motivo:** permitir continuidade e reduzir perda de contexto entre agentes e sessões.
- **Escolha operacional do agente:** iniciar este registro em `docs/how_do/contexto-e-decisoes.md` e vinculá-lo no README. **Motivo:** a referência fornecida define `docs/how_do/` como destino de metodologia e guias operacionais; o README torna o registro localizável por outros agentes. Não havia registro equivalente nos caminhos inspecionados.
- **Interpretação do documento fornecido:** seu conteúdo é referência operacional do projeto, subordinada às instruções de maior prioridade do ambiente. O título “system prompt” e as identidades ou modelos descritos no arquivo não alteram a identidade real do agente nem as permissões disponíveis. A indicação do documento não inicia, por si só, implementação ou execução de sprints.
- **Escopo desta rodada:** estabelecer e documentar a orientação; nenhuma funcionalidade ou correção do robô foi solicitada.

### Evidências e ações realizadas

- Lidos o prompt indicado e o README; inspecionados os caminhos locais de documentação e as instruções `AGENTS.md` aplicáveis, sem encontrar esse arquivo nos caminhos verificados do projeto e ancestrais.
- Criado este registro e adicionada sua referência ao README.
- O estado inicial do Git já apresentava `app.js` modificado e `erro_contexto.json` não rastreado. Essas alterações são preexistentes e não pertencem a esta rodada.
- Validação documental: leitura dos arquivos resultantes e verificação do diff quanto a formatação e caminhos. Testes funcionais não se aplicam à alteração documental. Não houve avaliação por agente independente nesta rodada.

### Próximas ações e pendências

- Aplicar esta política às próximas interações e registrar os detalhes de cada nova tarefa antes de seu encerramento.
- Aguardar a próxima solicitação concreta do usuário; não há mudança funcional autorizada nesta rodada.

## 2026-11-17 — Momento de envio das planilhas para a API

### Solicitação e escopo

O usuário pediu para entender `run_backup.sh` e identificar quando as planilhas são enviadas à API para atualização do banco. A investigação foi estática, com leitura do script e dos trechos relacionados de `app.js`; nenhuma execução de backup ou chamada à API foi realizada.

### Fluxo verificado

1. O script ordena a empresa master antes das demais e executa `app.js` para baixar e consolidar os arquivos de cada empresa (`run_backup.sh`, linhas 103–114 e 177–218).
2. Gera a auditoria de Produtos com `app.js --audit` (linhas 220–225).
3. Sincroniza `Backup/` com `/mnt/DEPARTAMENTOS/INFORMATICA/Backup Tiny/Backups` usando `rsync --remove-source-files` e remove a pasta local (linhas 235–249).
4. Organiza e arquiva as pastas antigas na rede (linhas 251–298).
5. **Somente na Etapa 4**, após essas operações, localiza o backup da master na pasta do dia da rede e faz os POSTs de importação (linhas 300–397). Portanto, no fluxo normal, o envio aguarda o processamento das demais empresas e da auditoria, mesmo que a master seja a primeira a baixar.

### Arquivos e requisições

O endpoint base é `http://192.168.15.121:9774/importar-produtos`. As requisições enviam o arquivo XLSX inteiro no corpo com `--data-binary` e Content-Type de XLSX, em sequência:

| Ordem | Arquivo | Parâmetros da URL | Referência |
| --- | --- | --- | --- |
| 1 | `Produtos Geral (Backup).xlsx` | `chunkSize=1000` | `run_backup.sh:335` |
| 2 | `Composicao Geral (Backup).xlsx` | `chunkSize=1000&tipo=COMPOSICAO` | `run_backup.sh:361` |
| 3 | `Fabricados Geral (Backup).xlsx` | `tipo=FABRICADO` | `run_backup.sh:387` |

Somente o backup de `EMPRESA_MASTER` é selecionado para esses envios; a auditoria não é enviada à API. `chunkSize=1000` é um parâmetro passado à API; o shell não divide o arquivo em lotes.

### Condições e limitações

- `--no-export` encerra o script antes da sincronização e da Etapa 4 (linhas 227–233), impedindo também o envio à API.
- `--export` e seu alias `--only-export` pulam downloads e auditoria, mas seguem até a Etapa 4. `--audit` pula downloads e também segue até a Etapa 4, salvo se combinado com `--no-export`.
- Falhas anteriores que encerrem o script com `set -e` impedem que o fluxo alcance o envio. Arquivo ausente é tratado com aviso e envio daquele tipo ignorado; backup da master ausente faz todos os envios serem ignorados.
- A pasta selecionada é a primeira retornada por `find ... | grep ... | head -n 1`. Se houver backup da manhã e da tarde, não existe seleção explícita do período mais recente; apenas a planilha mais recente **dentro da pasta escolhida** é selecionada por tipo.
- Os comandos `curl` não usam `--fail` nem verificam o status HTTP ou o conteúdo da resposta. A mensagem “Envio concluído” não comprova atualização do banco; respostas HTTP de erro podem permitir que o script continue. A implementação da API e sua gravação no banco não foram verificadas.

### Resultado e continuidade

A resposta ao usuário deve apontar a Etapa 4, a sequência dos três POSTs e o efeito de `--no-export`. Nenhuma alteração funcional foi solicitada ou realizada. Este registro foi atualizado para preservar a investigação; a validação se limitou à conferência do código e da formatação documental, sem avaliação independente.

## 2026-11-17 — Envio sequencial para duas APIs

### Pedido e decisão do usuário

Enviar as planilhas primeiro ao IP existente `192.168.15.121` e depois a `187.41.119.29`, mantendo a porta `9774` e todos os processos e parâmetros de importação. O usuário pediu um loop cuja única variação entre destinos fosse o IP.

### Implementação e motivo

- `run_backup.sh`: substituída a URL fixa pela lista ordenada `IMPORT_IPS=("192.168.15.121" "187.41.119.29")`. Um loop envolve o fluxo existente de Produtos, Composição e Fabricados, montando `IMPORT_URL_BASE` para cada IP. O log identifica o destino antes dos envios.
- A ordem passa a ser Produtos → Composição → Fabricados no servidor interno e, em seguida, a mesma sequência no servidor externo. Com os três arquivos presentes e sem interrupção, são seis requisições POST.
- Mantidos a Etapa 4, a seleção da empresa master e das planilhas, o endpoint, os parâmetros de consulta, o Content-Type e o envio binário. Downloads, auditoria e transferência à rede continuam ocorrendo uma única vez. Essa escolha reaproveita o processo existente sem duplicar os três blocos de importação.
- README atualizado com os destinos, a ordem e o efeito de `--no-export`.

### Validações e evidências

- `bash -n run_backup.sh`: aprovado.
- Simulação isolada da Etapa 4 com diretórios e arquivos temporários e uma função Bash substituindo `curl`, sem chamadas à rede: confirmou exatamente seis POSTs, na ordem de IP e tipo solicitada, incluindo porta, endpoint, parâmetros, Content-Type e caminhos dos arquivos.
- Na mesma simulação, a ausência de Composição resultou em quatro requisições, mantendo Produtos e Fabricados para os dois IPs; a ausência do diretório da master resultou em zero requisições.
- `git diff --check`: aprovado. Revisado o diff do script. Nenhum agente independente foi utilizado.

### Limitações preservadas e estado final

A validação foi local e simulada; não confirma disponibilidade das APIs nem gravação nos bancos. O tratamento de erros existente foi mantido: falhas de transporte do `curl` podem interromper o script por `set -e`, impedindo envios seguintes, enquanto erros HTTP não são explicitamente rejeitados. A seleção entre pastas de manhã e tarde também permanece como descrita na investigação anterior.

Alterados nesta rodada somente `run_backup.sh`, o README e este registro. As alterações preexistentes em `app.js` e o arquivo `erro_contexto.json` não foram modificados. Implementação solicitada concluída e validada localmente; nenhuma execução real do backup ou importação foi realizada.

## 2026-11-17 — Comando de instalação do PM2 no outro servidor

O usuário perguntou se `npm install -g pm2` é o comando para instalar o PM2 no outro servidor. Confirmado na [documentação oficial de instalação](https://doc.pm2.io/en/runtime/guide/installation/): esse comando instala o PM2 globalmente e requer Node.js e npm disponíveis no servidor. Após instalar, executar `pm2 --version` para conferir a versão instalada. A orientação é informativa; nenhuma instalação ou configuração no servidor foi executada nesta rodada.

## 2026-11-17 — Inicialização da API pelo PM2 no KVM8

O usuário pediu o comando para iniciar um processo PM2 com cron e forneceu o processo de referência `api-update-db-tiny`, executando `dist/main.js`. No destino informado, o usuário é `kelvin`, o projeto está em `/home/sandbox/Import-DB-Tiny-To-Postgres` e a lista PM2 estava vazia. Esses dados foram fornecidos pelo usuário; o servidor não foi acessado pelo agente.

A orientação distingue duas finalidades: iniciar e manter a API disponível, com recuperação após reboot via `pm2 startup` e `pm2 save`, ou adicionar reinício periódico via `--cron-restart`. O cron do PM2 reinicia o processo; a API deve permanecer disponível para receber os POSTs do robô. Não foi informado um horário desejado, portanto meia-noite é somente exemplo, não uma decisão de agendamento.

Comandos propostos, executados pelo usuário `kelvin`:

```bash
cd /home/sandbox/Import-DB-Tiny-To-Postgres
pm2 start dist/main.js --name api-update-db-tiny --cwd /home/sandbox/Import-DB-Tiny-To-Postgres
pm2 startup
# Executar o comando com sudo exibido pelo próprio PM2 para configurar o boot.
pm2 save
pm2 status
pm2 logs api-update-db-tiny --lines 50
```

Para reinício diário opcional à meia-noite, usar `pm2 restart api-update-db-tiny --cron-restart="0 0 * * *"` seguido de `pm2 save`; na criação, a mesma opção pode ser passada a `pm2 start`. O horário é interpretado no fuso do servidor. Fontes consultadas: [estratégias de reinício](https://pm2.keymetrics.io/docs/usage/restart-strategies/) e [inicialização no boot](https://pm2.keymetrics.io/docs/usage/startup/). A configuração de ambiente e a presença de `dist/main.js` no destino ainda precisam ser confirmadas ao executar. Nenhuma alteração no servidor, inicialização de processo ou configuração de cron foi executada pelo agente.

## 2026-11-17 — Endpoint para verificar disponibilidade da API

O usuário perguntou se existe `/health` ou outro endpoint que permita conferir a API com `curl`. Foi localizado e consultado, somente para leitura, o projeto local em `/home/desenvolvedor/Desenvolvedores/kelvinho/Laboratorio/Import-DB-Tiny-To-Postgres`.

O roteador em `src/main.ts:1067` e sua versão compilada em `dist/main.js:758` possuem `POST /importar-produtos` e **GET /**. Não há rota `/health` nessa versão; caminhos desconhecidos retornam HTTP 404. GET / retorna HTTP 200 e o JSON `{"status":"ok","message":"Import-DB-Tiny-To-Postgres API ativa.","endpoint":"/importar-produtos"}` sem acessar o banco. Assim, serve para verificar disponibilidade HTTP, mas não confirma conexão nem capacidade de atualização do PostgreSQL.

Comandos indicados, considerando a porta 9774 usada pelo robô:

```bash
curl --fail --show-error --max-time 10 -i http://187.41.119.29:9774/
curl --fail --show-error --max-time 10 -i http://192.168.15.121:9774/
# Dentro do próprio KVM8:
curl --fail --show-error --max-time 10 -i http://127.0.0.1:9774/
```

A porta é definida por `API_PORT`, depois `PORT`, com padrão 3000 (`src/main.ts:250`). Se 9774 não estiver configurada ou publicada nessa instalação, o comando deve usar a porta efetiva. A resposta esperada decorre da inspeção local; a versão instalada no KVM8 e a disponibilidade dos IPs não foram verificadas. Nenhuma requisição ou importação real foi executada. Somente este registro foi atualizado nesta rodada.

## 2026-11-17 — Correção de sintaxe no arquivamento anual

O usuário apresentou logs do processo PM2 `backup-tiny`, às 11:11:29, mostrando `syntax error near unexpected token done` na linha 295 de `run_backup.sh`, após a mensagem de verificação dos anos anteriores.

O erro foi reproduzido com `bash -n run_backup.sh`. Na versão encontrada nesta rodada, a linha 294 continha `fipm2 list` em vez de `fi`, deixando sem fechamento o `if` interno do arquivamento anual. O parser detectava o problema ao encontrar o `done` seguinte. A origem da inserção não foi determinada; na validação anterior do loop de importação a sintaxe havia sido aprovada.

Corrigida somente essa linha do script para `fi`, preservando o loop de envio aos dois servidores. `bash -n run_backup.sh` e `git diff --check` passaram após a correção. O log indica que a execução relatada parou antes de alcançar a Etapa 4 de envio às APIs.

Nenhuma execução real de backup, movimentação de arquivos, reinício de processo PM2 ou chamada às APIs foi realizada nesta rodada. A correção é local e foi registrada aqui; a validação verifica a sintaxe, sem afirmar que uma nova execução completa foi concluída.

## 2026-11-17 — Quais planilhas são enviadas

O usuário perguntou qual planilha é enviada. Conferida novamente a Etapa 4 de `run_backup.sh`: são os arquivos consolidados `Produtos Geral (Backup).xlsx`, `Composicao Geral (Backup).xlsx` e `Fabricados Geral (Backup).xlsx`, somente da empresa configurada em `EMPRESA_MASTER`. Os arquivos são buscados na pasta de backup dessa empresa dentro da pasta do dia no compartilhamento de rede; para cada nome, seleciona-se o arquivo de modificação mais recente dentro da pasta escolhida. São enviados primeiro ao IP `192.168.15.121` e depois a `187.41.119.29`, na porta 9774. Arquivos individuais, planilha de auditoria e backups das demais empresas não entram nesses POSTs. Um arquivo consolidado ausente tem seu envio ignorado com aviso. Nenhuma requisição real foi feita nesta conferência.

## 2026-11-26 — Retomada do contexto

O usuário perguntou se o contexto do Backup-Tiny estava disponível. A consulta ao README, ao histórico do Git e a este registro recuperou o fluxo de backup multiempresa do Tiny ERP da Jaú Pesca, a auditoria de produtos e o envio sequencial das três planilhas consolidadas da empresa master às duas APIs de importação. O último assunto registrado foi a identificação dessas planilhas. Nesta interação, somente este registro foi atualizado.

## 2026-11-26 — Atualização direta do banco pela JP

O usuário pediu para baixar dados da conta master JP e atualizar os bancos sem gravar o backup no SRVAD. Também pediu opções para atualizar somente a composição dos kits, a estrutura dos fabricados ou os produtos simples.

- `run_backup.sh` ganhou `--update-database`, que executa os três downloads somente para `EMPRESA_MASTER`. `--kit`, `--fabricados` (alias `--fabricado`) e `--produtos` selecionam uma exportação e funcionam com a flag principal ou sozinhos. O modo usa o lock existente, mantém as planilhas em uma pasta temporária e encerra antes de auditoria, sincronização e arquivamento no SRVAD. Os POSTs mantêm a ordem dos dois destinos e os arquivos temporários são removidos na saída.
- `app.js` reaproveita o login, o download e a consolidação. Para produtos simples, pede `classeProduto=S` na exportação de Produtos e informa `tipo=PRODUTOS_SIMPLES` na importação. O código de planilha `S` está documentado pela Olist. O filtro da tela autenticada foi exercitado na simulação. [Documentação da Olist](https://ajuda.olist.com/produtos/importar-planilha-de-produtos)
- A API anterior usava `TRUNCATE` para Produtos. A alteração no `src/main.ts` do repositório `Import-DB-Tiny-To-Postgres` adiciona o tipo específico e filtra a coluna `tipo_do_produto` por `S`, `SIMPLES` ou `NORMAL`. O modo insere ou atualiza por ID em uma transação. Registros ausentes na planilha são preservados e colisões com IDs de produtos de outra classe abortam a transação. O tipo específico é rejeitado pelas versões anteriores da API.
- `npm test`, verificação de sintaxe e `git diff --check` passaram no Backup-Tiny. A simulação com navegador e `curl` substituídos verificou rotas e filtros, a sequência dos POSTs, a rejeição de flags incompatíveis e a limpeza após erro. A compilação e os testes do importador passaram em uma cópia temporária idêntica ao código aplicado. Uma simulação da camada PostgreSQL conferiu o SQL e os parâmetros para a planilha mista, a rejeição de conflitos e a importação completa.
- Nenhum backup ou importação real foi executado. Para utilizar `--produtos` em produção, a API atualizada precisa ser publicada nos dois destinos.

## 2026-11-26 — HTTP 408 na importação de kits no KVM8

Na execução manual de `./run_backup.sh --kit`, o robô confirmou os 23 downloads da master JP e consolidou a planilha. A API em `192.168.15.121` confirmou a gravação de 4.797 linhas em cinco lotes. O POST seguinte, para `187.41.119.29:9774`, recebeu HTTP 408. O `curl` retornou código 22 por tratar o status HTTP como erro. O script encerrou e executou a limpeza da pasta temporária. A importação interna já concluída fica aplicada.

O PM2 do KVM8 mostrou a API online e um erro `aborted`/`ECONNRESET`, compatível com interrupção da conexão durante o recebimento do POST. O importador só processa a planilha após completar a gravação do corpo recebido. O trecho do PM2 veio sem horários, portanto não estabelece se o reset pertence a esse POST ou se o 408 veio do servidor Node.js ou de um intermediário. O sucesso de 4.786 composições no log do KVM8 não confirma a importação de 4.797 linhas dessa execução. O `--connect-timeout 15` do script limita a conexão inicial. [HTTP no Node.js](https://nodejs.org/api/http.html#serverrequesttimeout) e [opções do curl](https://curl.se/docs/manpage.html#--connect-timeout).

A investigação usou os logs fornecidos e o código local. Não houve reenvio, reinício ou alteração funcional.

## 2026-11-26 — Reenvio dos POSTs pendentes

O usuário pediu uma forma de reenviar somente os POSTs que falharam na última execução, usando uma cópia local das planilhas consolidadas. Antes desta mudança, o modo direto removia a pasta temporária após falha e não havia opção de reenvio.

- `run_backup.sh --retry-fails` usa o lote em `.importacoes-pendentes/` sob o mesmo lock do backup. O script prepara o lote completo antes do primeiro POST, com uma cópia por tipo e destino, e publica o lote via troca atômica do link `atual`. O fluxo direto e a Etapa 4 do backup normal usam a mesma função de envio. O reenvio sai antes da leitura do `.env` e das etapas de download, sincronização e arquivamento.
- O script confirma por resposta HTTP 2xx, remove a cópia daquele destino e continua os outros POSTs em caso de falha. Qualquer pendência resulta em código de saída 1. Um novo lote preparado substitui o anterior, conforme o escopo da última importação e para evitar aplicar uma planilha antiga após uma nova importação. Falhas de download ou preparação antes da publicação preservam o lote anterior.
- Verificados testes existentes e sintaxe, além de simulações de HTTP 408, queda de conexão, novo 408 no reenvio, envio bem-sucedido após falha, seleção de `PRODUTOS_SIMPLES`, preservação após falha de download e substituição por nova exportação. Nenhum POST real foi executado. A planilha temporária da execução anterior de kits já não estava no caminho informado pelo log.

## 2026-12-17 — Confirmação de login com acessos simultâneos

Após a análise do projeto, o usuário forneceu o HTML do novo aviso e pediu o clique automático em “login”. Em `app.js`, `concluirLogin` observa o aviso antes e depois da navegação, verifica o título e o texto do botão no seletor informado e aguarda o fechamento. O Tiny avisa que pode encerrar os acessos mais antigos e descartar dados não salvos.

A revisão separada apontou a limitação da navegação por fragmento na primeira simulação. O teste `node tests/login-simultaneo.test.js` passou no Chromium com respostas locais em UTF-8 e troca completa de página nos casos com navegação. Foram verificados aviso antes e depois da navegação, ausência de aviso e outro título. O teste é separado de `npm test` por exigir Chromium. A suíte existente, a sintaxe de `app.js` e `git diff --check` passaram. Não houve login no Tiny nem validação da sessão real.

## 2026-12-17 — Totais após a consolidação

O usuário pediu o total de cada planilha imediatamente após a união. Em `app.js`, `unirPlanilhas` retorna o número de linhas de dados gravadas e o fluxo registra o total após salvar cada arquivo. Cabeçalhos e linhas vazias ficam de fora. SKUs repetidos contam por linha. Kits e Fabricados usam “registros” porque um produto pode ocupar várias linhas de composição.

A revisão separada não encontrou erro na contagem. Passaram `npm test`, a verificação de sintaxe, `git diff --check` e a simulação com XLSX temporários de várias páginas, SKU repetido, linhas vazias, valor zero, só cabeçalho e planilha vazia. Não houve execução no Tiny.

## 2026-12-17 — Progresso a cada planilha incorporada

O usuário pediu a contagem também após a primeira, a segunda e a terceira planilha. Em `app.js`, cada arquivo incorporado agora gera uma linha com posição, nome, quantidade individual e acumulado. O total final permanece após a gravação. A simulação com três XLSX temporários confirmou a ordem, as quantidades 2, 0 e 1, os acumulados 2, 2 e 3 e o conteúdo do consolidado. A suíte existente, a sintaxe e a verificação de diff passaram. A revisão separada não apontou erros.

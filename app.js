// app.js

const puppeteer = require('puppeteer');
const fs = require('fs').promises;
const path = require('path');
const xlsx = require('xlsx');

// --- CONFIGURAÇÕES ---
const ENV_FILE = path.resolve(__dirname, '.env');
const LOGIN_URL = 'https://erp.tiny.com.br/login/';

// "PRODUTOS_URL" e "COMPOSICAO_URL" podem mudar dependendo da empresa, leve isso em consideração!
const PRODUTOS_URL = "https://erp.tiny.com.br/exportacao_produtos?criterio=opc-ativo&pesquisa=&pagina=1&idTag=0&tipoCadastroProduto=P&classeProduto=&idCategoria=0&tipoOrdenacao=&idEcommerce=-1&produtoSemDadosFiscais=&dataAtualizacaoKitPsq=&idComponenteKit=0&dataAtualizacaoProdutoPsq=&idNaoEcommerce=-1&idFornecedorFiltro=0&idMarca=0&codigoNcm=&campoPesquisa=nenhum&produtosSemNcm=";
const COMPOSICAO_URL = "https://erp.tiny.com.br/exportacao_kits_fabricados?criterio=opc-ativo&pesquisa=&pagina=1&idTag=0&tipoCadastroProduto=P&classeProduto=K&idCategoria=0&tipoOrdenacao=&idEcommerce=-1&produtoSemDadosFiscais=&dataAtualizacaoKitPsq=&idComponenteKit=0&dataAtualizacaoProdutoPsq=&idNaoEcommerce=-1&idFornecedorFiltro=0&idMarca=0&codigoNcm=&campoPesquisa=nenhum&produtosSemNcm=";
const FABRICADOS_URL = "https://erp.tiny.com.br/exportacao_kits_fabricados?criterio=opc-ativo&pesquisa=&pagina=1&idTag=0&tipoCadastroProduto=P&classeProduto=F&idCategoria=0&tipoOrdenacao=&idEcommerce=-1&produtoSemDadosFiscais=&dataAtualizacaoKitPsq=&idComponenteKit=0&dataAtualizacaoProdutoPsq=&idNaoEcommerce=-1&idFornecedorFiltro=0&idMarca=0&codigoNcm=&campoPesquisa=nenhum&produtosSemNcm=";

const WORK_DIR = path.resolve(__dirname, 'trabalho');
// Caminho final dos backups, conforme sua alteração
const BACKUP_DIR = path.resolve(__dirname, 'Backup'); // Salva na pasta local do projeto

const NAVIGATION_RETRY_ATTEMPTS = 3;
const NAVIGATION_RETRY_DELAY_MS = 5000;
const DOWNLOAD_LIST_WAIT_TIMEOUT_MS = 120 * 1000;
const DOWNLOAD_LIST_MAX_ATTEMPTS = 5;
const DOWNLOAD_CONFIRM_TIMEOUT_MS = 120 * 1000;
const DOWNLOAD_POLL_INTERVAL_MS = 500;
const LOGIN_FIELD_TIMEOUT_MS = 10 * 1000;
const RECENT_NETWORK_EVENTS_LIMIT = 30;
const SELECTOR_POLL_TIMEOUT_MS = 5000;
let sequenciaDeEventoDeRede = 0;
// O ERP recomenda espaçar a geração dos arquivos. A espera começa somente
// depois que a página atual foi gravada e renomeada com sucesso.
const DOWNLOAD_INTERVAL_MS = 20 * 1000;

const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

function urlParaLog(url) {
    if (/^(data|blob):/i.test(url)) return '<recurso embutido>';
    try {
        const parsed = new URL(url);
        if (parsed.origin === 'null') return '<recurso não HTTP>';
        return `${parsed.origin}${parsed.pathname}`;
    } catch (_) {
        return '<URL indisponível>';
    }
}

function registrarEventoLimitado(lista, evento) {
    lista.push({ sequencia: ++sequenciaDeEventoDeRede, ...evento });
    if (lista.length > RECENT_NETWORK_EVENTS_LIMIT) lista.splice(0, lista.length - RECENT_NETWORK_EVENTS_LIMIT);
}

function instalarDiagnosticosDeRede(page) {
    const eventos = [];
    page.on('requestfailed', request => registrarEventoLimitado(eventos, {
        tipo: 'requestfailed', metodo: request.method(), url: urlParaLog(request.url()),
        erro: request.failure()?.errorText || 'erro desconhecido',
    }));
    page.on('response', response => registrarEventoLimitado(eventos, {
        tipo: 'response', status: response.status(), url: urlParaLog(response.url()),
    }));
    return eventos;
}

function ehFalhaTransitóriaDeRede(evento) {
    return evento.tipo === 'requestfailed' && /ERR_NETWORK_CHANGED|ERR_CONNECTION_RESET|ERR_CONNECTION_CLOSED|ERR_CONNECTION_TIMED_OUT|ERR_TIMED_OUT/.test(evento.erro || '');
}

async function aguardarSeletorOuFalhaDeRede(page, seletor, timeout, eventosDeRede) {
    const limite = Date.now() + timeout;
    const sequenciaInicial = eventosDeRede.at(-1)?.sequencia || 0;
    let ultimoErro;
    while (Date.now() < limite) {
        try {
            return await page.waitForSelector(seletor, { timeout: Math.min(SELECTOR_POLL_TIMEOUT_MS, limite - Date.now()) });
        } catch (error) {
            if (error.name !== 'TimeoutError') throw error;
            ultimoErro = error;
            const falha = eventosDeRede.find(evento => evento.sequencia > sequenciaInicial && ehFalhaTransitóriaDeRede(evento));
            if (falha) throw new Error(`Recurso da página falhou com ${falha.erro}; não aguardando seletor indefinidamente.`, { cause: error });
        }
    }
    throw ultimoErro || new Error(`Tempo esgotado aguardando ${seletor}.`);
}

async function registrarEstadoDaPagina(page, contexto, error, eventosDeRede = []) {
    let estado = { url: '<indisponível>', titulo: '<indisponível>', readyState: '<indisponível>' };
    try {
        estado = await page.evaluate(() => ({
            url: location.href, titulo: document.title, readyState: document.readyState,
            temUsername: Boolean(document.querySelector('#username')),
            temPassword: Boolean(document.querySelector('#password')),
        }));
    } catch (erroDeDiagnostico) {
        estado.erroAoLerDom = erroDeDiagnostico.message;
    }
    console.warn(`[diagnóstico] ${contexto}: ${JSON.stringify({
        url: urlParaLog(estado.url), titulo: String(estado.titulo).slice(0, 160),
        readyState: estado.readyState, temUsername: estado.temUsername, temPassword: estado.temPassword,
        erro: error?.message, eventosDeRedeRecentes: eventosDeRede.slice(-8),
    })}`);
}

function criarTimestampDoLote(data = new Date()) {
    return [
        data.getFullYear(),
        String(data.getMonth() + 1).padStart(2, '0'),
        String(data.getDate()).padStart(2, '0'),
        String(data.getHours()).padStart(2, '0'),
        String(data.getMinutes()).padStart(2, '0'),
        String(data.getSeconds()).padStart(2, '0'),
    ].join('_');
}

function ehDownloadParcial(arquivo) {
    return /\.(crdownload|part|tmp)$/i.test(arquivo);
}

function ehPlanilha(arquivo) {
    // A exportação do Tiny é Excel. Não aceite CSV (ou outro arquivo criado
    // por uma aba/pop-up) como se fosse uma página do lote.
    return /\.xlsx?$/i.test(arquivo);
}

function nomeDaPagina(prefixo, timestampDoLote, numero, extensao) {
    if (!/^[a-z0-9_-]+$/i.test(prefixo) || !/^[a-z0-9_-]+$/i.test(String(numero))) {
        throw new Error(`Número de página inválido recebido do Tiny: ${numero}`);
    }
    return `${prefixo}${timestampDoLote}_page_${numero}${extensao.toLowerCase()}`;
}

// Mantidas exportáveis para os testes e para diagnosticar eventos CDP quando
// disponíveis. A confirmação principal continua sendo o snapshot do disco.
function classificarEventosDeDownload(eventos) {
    const porGuid = new Map();
    for (const evento of eventos) {
        const guid = evento.guid;
        if (!guid) continue;
        const atual = porGuid.get(guid) || { iniciou: false, estados: [] };
        if (evento.tipo === 'downloadWillBegin' || evento.tipo === 'pageDownloadWillBegin') atual.iniciou = true;
        if (evento.tipo === 'downloadProgress' || evento.tipo === 'pageDownloadProgress') atual.estados.push(evento.estado);
        porGuid.set(guid, atual);
    }
    const itens = [...porGuid.values()];
    const todosExplicitamenteCancelados = itens.length > 0 && itens.every(item =>
        item.iniciou && item.estados.length > 0 && item.estados.at(-1) === 'canceled'
    );
    return {
        todosExplicitamenteCancelados,
        podeRepetirSemArtefatos: itens.length === 0 || todosExplicitamenteCancelados,
    };
}

function podeRepetirDownloadSemDuplicar(artefatos, classificacao) {
    return artefatos.length === 0 && classificacao.podeRepetirSemArtefatos;
}

async function listarDownloadsNovos(arquivosAntes, workDir = WORK_DIR) {
    const arquivos = await fs.readdir(workDir);
    return arquivos.filter(arquivo => !arquivosAntes.has(arquivo));
}

function ordenarPlanilhasPorPagina(arquivos) {
    return [...arquivos].sort((a, b) => {
        const paginaA = /_page_(\d+)\.xlsx$/i.exec(a);
        const paginaB = /_page_(\d+)\.xlsx$/i.exec(b);
        if (paginaA && paginaB) {
            const diferenca = Number(paginaA[1]) - Number(paginaB[1]);
            if (diferenca !== 0) return diferenca;
        }
        // Arquivos fora do padrão continuam previsíveis para compatibilidade
        // com lotes antigos, mas nunca alteram a ordem numérica page_N.
        return a.localeCompare(b);
    });
}

function selecionarPlanilhaNova(arquivosNovos, descricao) {
    const planilhas = arquivosNovos.filter(ehPlanilha);
    if (planilhas.length !== 1) {
        throw new Error(`${descricao}: esperada exatamente uma planilha .xls/.xlsx nova; encontradas ${planilhas.length}.`);
    }
    return planilhas[0];
}

async function renomearPaginaBaixada(workDir, arquivoBaixado, prefixo, timestampDoLote, numero) {
    if (!ehPlanilha(arquivoBaixado)) {
        throw new Error(`Arquivo baixado inválido para a página ${numero}: ${arquivoBaixado}`);
    }
    const extensao = path.extname(arquivoBaixado);
    const nomeFinal = nomeDaPagina(prefixo, timestampDoLote, numero, extensao);
    const origem = path.join(workDir, arquivoBaixado);
    const destino = path.join(workDir, nomeFinal);
    try {
        await fs.access(destino);
        throw new Error(`Página ${numero}: o destino ${nomeFinal} já existe.`);
    } catch (error) {
        if (error.code !== 'ENOENT') throw error;
    }
    await fs.rename(origem, destino);
    return nomeFinal;
}

async function listarPlanilhasParaMesclagem(workDir, prefixo, quantidadeEsperada) {
    const arquivos = (await fs.readdir(workDir))
        .filter(arquivo => arquivo.startsWith(prefixo) && /\.xlsx$/i.test(arquivo));
    if (arquivos.length === 0) {
        throw new Error(`Nenhuma planilha encontrada para o prefixo "${prefixo}". Consolidação cancelada.`);
    }
    if (Number.isInteger(quantidadeEsperada) && arquivos.length !== quantidadeEsperada) {
        throw new Error(`Foram baixadas ${arquivos.length}/${quantidadeEsperada} planilhas para "${prefixo}". Consolidação cancelada.`);
    }
    return ordenarPlanilhasPorPagina(arquivos);
}

/**
 * O Tiny não informa um nome de arquivo estável. Por isso, cada clique é
 * confirmado no diretório de download antes que o próximo seja permitido.
 */
async function aguardarUmDownloadConcluido(arquivosAntes, descricao, workDir = WORK_DIR, eventosDeDownload = [], indiceInicialDosEventos = 0, eventosDeRede = [], indiceInicialDosEventosDeRede = 0) {
    const inicio = Date.now();
    while (Date.now() - inicio < DOWNLOAD_CONFIRM_TIMEOUT_MS) {
        const novos = await listarDownloadsNovos(arquivosAntes, workDir);
        const parciais = novos.filter(ehDownloadParcial);
        const planilhas = novos.filter(ehPlanilha);

        if (planilhas.length > 1) {
            throw new Error(`${descricao}: foram encontrados múltiplos arquivos novos (${planilhas.join(', ')}). Backup cancelado para evitar páginas duplicadas.`);
        }

        if (planilhas.length === 1 && parciais.length === 0) {
            const arquivo = planilhas[0];
            const caminho = path.join(workDir, arquivo);
            const tamanhoInicial = (await fs.stat(caminho)).size;
            await delay(DOWNLOAD_POLL_INTERVAL_MS);
            const novosAposEstabilizar = await listarDownloadsNovos(arquivosAntes, workDir);
            const planilhasAposEstabilizar = novosAposEstabilizar.filter(ehPlanilha);
            const haParcial = novosAposEstabilizar.some(ehDownloadParcial);
            const tamanhoFinal = (await fs.stat(caminho)).size;

            if (planilhasAposEstabilizar.length > 1) {
                throw new Error(`${descricao}: mais de um arquivo foi concluído para o mesmo clique. Backup cancelado.`);
            }
            if (planilhasAposEstabilizar[0] === arquivo && !haParcial && tamanhoInicial === tamanhoFinal) {
                return arquivo;
            }
        }
        await delay(DOWNLOAD_POLL_INTERVAL_MS);
    }
    const novos = await listarDownloadsNovos(arquivosAntes, workDir);
    const eventosDoClique = eventosDeDownload.slice(indiceInicialDosEventos);
    const classificacao = classificarEventosDeDownload(eventosDoClique);
    console.error(`[diagnóstico] download não confirmado: ${JSON.stringify({
        descricao, arquivosNovos: novos, parciais: novos.filter(ehDownloadParcial),
        eventosCDP: eventosDoClique, classificacao, respostasOuFalhasDaAcao: eventosDeRede.slice(indiceInicialDosEventosDeRede),
        repeticaoAutomatica: false,
    })}`);
    throw new Error(`${descricao}: download não foi confirmado após ${DOWNLOAD_CONFIRM_TIMEOUT_MS / 1000}s. Página faltante; a consolidação foi cancelada sem repetir o clique para evitar duplicidade.`);
}

async function navegarComTentativas(page, url, descricao, options, { seletorEsperado, timeoutSeletor, eventosDeRede = [] } = {}) {
    let ultimoErro;
    for (let tentativa = 1; tentativa <= NAVIGATION_RETRY_ATTEMPTS; tentativa++) {
        try {
            const resposta = await page.goto(url, options);
            if (seletorEsperado) await aguardarSeletorOuFalhaDeRede(page, seletorEsperado, timeoutSeletor, eventosDeRede);
            return resposta;
        } catch (error) {
            ultimoErro = error;
            await registrarEstadoDaPagina(page, `falha ao acessar ${descricao} (tentativa ${tentativa}/${NAVIGATION_RETRY_ATTEMPTS})`, error, eventosDeRede);
            if (tentativa === NAVIGATION_RETRY_ATTEMPTS) break;
            console.warn(`Falha ao acessar ${descricao}; nova navegação em ${NAVIGATION_RETRY_DELAY_MS / 1000}s (${tentativa}/${NAVIGATION_RETRY_ATTEMPTS}).`);
            await delay(NAVIGATION_RETRY_DELAY_MS);
        }
    }
    throw ultimoErro;
}

async function aguardarLinksDeDownload(page, seletor, tipo, url, eventosDeRede = []) {
    for (let tentativa = 1; tentativa <= DOWNLOAD_LIST_MAX_ATTEMPTS; tentativa++) {
        try {
            await aguardarSeletorOuFalhaDeRede(page, seletor, DOWNLOAD_LIST_WAIT_TIMEOUT_MS, eventosDeRede);
            return true;
        } catch (error) {
            await registrarEstadoDaPagina(page, `links de ${tipo} ausentes (tentativa ${tentativa}/${DOWNLOAD_LIST_MAX_ATTEMPTS})`, error, eventosDeRede);
            if (tentativa === DOWNLOAD_LIST_MAX_ATTEMPTS) throw new Error(`Os links de download de ${tipo} não carregaram após ${DOWNLOAD_LIST_MAX_ATTEMPTS} tentativas. A consolidação foi cancelada.`);
            console.log(`Links de download de ${tipo} ausentes; carregando novamente a URL original (${tentativa}/${DOWNLOAD_LIST_MAX_ATTEMPTS})...`);
            await navegarComTentativas(page, url, `a exportação de ${tipo}`, { waitUntil: 'domcontentloaded', timeout: 3 * 1000 * 60 }, { eventosDeRede });
        }
    }
}

// --- Funções de Limpeza, Credenciais, Download e União (sem alterações) ---
async function limparDiretorioDeTrabalho() { /* ...código igual ao anterior... */ }
async function getCredentials() { /* ...código igual ao anterior... */ }
async function baixarArquivosDaPagina(page, url, tipo) { /* ...código igual ao anterior... */ }
async function converterXlsParaXlsx() { /* ...código igual ao anterior... */ }
async function unirPlanilhas(prefixo, arquivoSaida) { /* ...código igual ao anterior... */ }

/**
 * Cria a estrutura de pastas e move os arquivos do dia para o backup final.
 */
function criarNomeDoPeriodoDoBackup(data = new Date(), nomeDoBackup = null, empresa = null) {
    const periodo = data.getHours() < 12 ? "Backup 1 (MANHÃ)" : "Backup 2 (TARDE)";
    if (empresa) return `${periodo} [${empresa}]`;
    return nomeDoBackup ? `${periodo} - ${nomeDoBackup}` : periodo;
}

function obterEmpresasDeAuditoria(env = process.env) {
    const empresas = (env.AUDITORIA || env.EMPRESAS || '')
        .split(',')
        .map(empresa => empresa.trim().toUpperCase())
        .filter(Boolean);
    if (empresas.length === 0) {
        throw new Error('Defina AUDITORIA ou EMPRESAS no arquivo ".env" para gerar a auditoria.');
    }
    return [...new Set(empresas)];
}

const CABECALHOS_DE_AUDITORIA = ['Tipo do achado', 'Empresa', 'SKU original', 'SKU normalizado', 'ID do produto', 'Nome', 'Estoque', 'Arquivo de origem', 'Aba de origem', 'Linha de origem', 'Detalhe / evidência'];
const ALIASES_DE_COLUNAS = {
    id: ['id', 'id produto', 'codigo', 'codigo produto'],
    sku: ['sku', 'codigo (sku)', 'codigo sku', 'referencia'],
    nome: ['nome', 'nome produto', 'descricao', 'produto'],
    estoque: ['estoque', 'saldo', 'saldo estoque', 'quantidade estoque'],
};

function textoDaAuditoria(valor) {
    return valor === null || valor === undefined || String(valor).trim() === '' ? null : String(valor).trim();
}

function normalizarCabecalho(valor) {
    return String(valor).trim().toLocaleLowerCase('pt-BR').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
}

function normalizarSku(valor) {
    return textoDaAuditoria(valor)?.toLocaleUpperCase('pt-BR') || null;
}

function normalizarNome(valor) {
    return textoDaAuditoria(valor)?.replace(/\s+/g, ' ').toLocaleUpperCase('pt-BR') || null;
}

function converterEstoque(valor) {
    if (typeof valor === 'number') return Number.isFinite(valor) ? valor : null;
    const texto = textoDaAuditoria(valor);
    if (!texto) return null;
    const compacto = texto.replace(/\s/g, '');
    const normalizado = compacto.includes(',') ? compacto.replace(/\./g, '').replace(',', '.') : compacto;
    const numero = Number(normalizado);
    return Number.isFinite(numero) ? numero : null;
}

function localizarColunasDeAuditoria(cabecalho) {
    const disponiveis = new Map(cabecalho.map((valor, indice) => [normalizarCabecalho(valor), indice]));
    const colunas = {};
    for (const [campo, aliases] of Object.entries(ALIASES_DE_COLUNAS)) {
        const indice = aliases.map(alias => disponiveis.get(alias)).find(Number.isInteger);
        if (!Number.isInteger(indice)) {
            throw new Error(`Não foi possível mapear a coluna "${campo}". Cabeçalhos encontrados: ${cabecalho.join(', ')}.`);
        }
        colunas[campo] = indice;
    }
    return colunas;
}

function agruparPorSku(linhas) {
    const grupos = new Map();
    for (const linha of linhas) {
        if (!linha.skuNormalizado) continue;
        const grupo = grupos.get(linha.skuNormalizado) || [];
        grupo.push(linha);
        grupos.set(linha.skuNormalizado, grupo);
    }
    return grupos;
}

function criarAchado(tipo, empresa, linhas, detalhe, linhasRelacionadas = []) {
    return { tipo, empresa, linhas, detalhe, linhasRelacionadas };
}

function linhasDoAchado(achados) {
    return achados.flatMap(achado => achado.linhas.map(linha => [
        achado.tipo, achado.empresa, linha.sku, linha.skuNormalizado, linha.id, linha.nome,
        linha.estoque, linha.arquivo, linha.aba, linha.numeroDaLinha,
        `${achado.detalhe}${achado.linhasRelacionadas.length ? ` Referência: ${achado.linhasRelacionadas.map(item => `${item.id || 'sem ID'}@${item.numeroDaLinha}`).join(', ')}` : ''}`,
    ]));
}

function adicionarAbaDeAuditoria(workbook, nome, achados) {
    const linhas = linhasDoAchado(achados);
    const aba = xlsx.utils.aoa_to_sheet([CABECALHOS_DE_AUDITORIA, ...linhas]);
    aba['!autofilter'] = { ref: `A1:K${Math.max(1, linhas.length + 1)}` };
    aba['!cols'] = CABECALHOS_DE_AUDITORIA.map(cabecalho => ({ wch: Math.max(14, cabecalho.length + 2) }));
    xlsx.utils.book_append_sheet(workbook, aba, nome);
}

async function gerarAuditoriaDeProdutos({ backupDir = BACKUP_DIR, empresas, empresaMaster = 'JP', data = new Date() } = {}) {
    if (!Array.isArray(empresas) || empresas.length === 0 || !empresas.includes(empresaMaster)) {
        throw new Error('A empresa master deve constar na lista de empresas da auditoria.');
    }
    const dataHoje = `${String(data.getDate()).padStart(2, '0')}.${String(data.getMonth() + 1).padStart(2, '0')}.${data.getFullYear()}`;
    const periodo = criarNomeDoPeriodoDoBackup(data);
    const pastaDoDia = path.join(backupDir, dataHoje);
    const linhasPorEmpresa = Object.fromEntries(empresas.map(empresa => [empresa, []]));

    for (const empresa of empresas) {
        const arquivo = path.join(pastaDoDia, `${periodo} [${empresa}]`, 'Produtos', 'Planilha Consolidada', 'Produtos Geral (Backup).xlsx');
        try { await fs.access(arquivo); } catch (error) {
            if (error.code === 'ENOENT') throw new Error(`A planilha consolidada de Produtos da empresa ${empresa} não foi encontrada em "${arquivo}".`);
            throw error;
        }
        const workbook = xlsx.readFile(arquivo);
        const aba = workbook.SheetNames[0];
        if (!aba) throw new Error(`A planilha consolidada de Produtos da empresa ${empresa} não possui abas.`);
        const linhas = xlsx.utils.sheet_to_json(workbook.Sheets[aba], { header: 1, defval: null });
        const colunas = localizarColunasDeAuditoria(linhas[0] || []);
        linhas.slice(1).forEach((linha, indice) => {
            if (!linha.some(valor => textoDaAuditoria(valor) !== null)) return;
            linhasPorEmpresa[empresa].push({
                empresa, arquivo, aba, numeroDaLinha: indice + 2,
                id: textoDaAuditoria(linha[colunas.id]), sku: textoDaAuditoria(linha[colunas.sku]),
                skuNormalizado: normalizarSku(linha[colunas.sku]), nome: textoDaAuditoria(linha[colunas.nome]),
                nomeNormalizado: normalizarNome(linha[colunas.nome]), estoque: converterEstoque(linha[colunas.estoque]),
            });
        });
    }

    const indices = Object.fromEntries(empresas.map(empresa => [empresa, agruparPorSku(linhasPorEmpresa[empresa])]));
    const achados = [];
    for (const empresa of empresas) {
        for (const linha of linhasPorEmpresa[empresa]) {
            if (!linha.sku) achados.push(criarAchado('SEM_SKU', empresa, [linha], 'SKU vazio; não participa de cruzamento.'));
            if (!linha.nome) achados.push(criarAchado('SEM_NOME', empresa, [linha], 'Nome vazio.'));
            if (linha.estoque !== null && linha.estoque < 0) achados.push(criarAchado('ESTOQUE_NEGATIVO', empresa, [linha], 'Estoque numérico negativo.'));
        }
        for (const [sku, linhas] of indices[empresa]) {
            if (linhas.length > 1) achados.push(criarAchado(empresa === empresaMaster ? 'SKU_DUPLICADO_NA_MASTER' : 'SKU_DUPLICADO_NA_MESMA_EMPRESA', empresa, linhas, `SKU ${sku} ocorre ${linhas.length} vezes.`));
        }
    }
    const satelites = empresas.filter(empresa => empresa !== empresaMaster);
    for (const [sku, linhasDaMaster] of indices[empresaMaster]) {
        if (linhasDaMaster.length !== 1) continue;
        for (const satelite of satelites) {
            const linhasDaSatelite = indices[satelite].get(sku) || [];
            if (linhasDaSatelite.length === 0) achados.push(criarAchado(`SKU_AUSENTE_EM_${satelite}`, empresaMaster, linhasDaMaster, `SKU único da ${empresaMaster} ausente em ${satelite}.`));
            else if (linhasDaSatelite.length === 1 && linhasDaMaster[0].nomeNormalizado !== linhasDaSatelite[0].nomeNormalizado) achados.push(criarAchado('NOME_DIVERGENTE', satelite, linhasDaSatelite, `Nome diverge da ${empresaMaster}.`, linhasDaMaster));
        }
    }
    for (const satelite of satelites) {
        for (const [sku, linhas] of indices[satelite]) {
            if (!indices[empresaMaster].has(sku)) achados.push(criarAchado(`SKU_EXTRA_EM_${satelite}`, satelite, linhas, `SKU ausente da ${empresaMaster}.`));
        }
    }

    const nomeDoArquivo = `Auditoria de Produtos ${data.getHours() < 12 ? 'Manhã' : 'Tarde'}.xlsx`;
    const arquivoDeSaida = path.join(pastaDoDia, nomeDoArquivo);
    const relatorio = xlsx.utils.book_new();
    const contagens = achados.reduce((acumulado, achado) => ({ ...acumulado, [achado.tipo]: (acumulado[achado.tipo] || 0) + 1 }), {});
    const resumo = xlsx.utils.aoa_to_sheet([
        ['Campo', 'Valor'], ['Data/hora', data.toISOString()], ['Empresa master', empresaMaster],
        ['Empresas auditadas', empresas.join(', ')], ['Linhas lidas', empresas.map(empresa => `${empresa}: ${linhasPorEmpresa[empresa].length}`).join(' | ')],
        ['Total de achados', achados.length], ['Observação', 'Relatório de auditoria. Nenhum cadastro foi alterado.'],
        ...Object.entries(contagens),
    ]);
    resumo['!autofilter'] = { ref: `A1:B${7 + Object.keys(contagens).length}` };
    resumo['!cols'] = [{ wch: 32 }, { wch: 90 }];
    xlsx.utils.book_append_sheet(relatorio, resumo, 'RESUMO');
    adicionarAbaDeAuditoria(relatorio, 'SEM_SKU', achados.filter(achado => achado.tipo === 'SEM_SKU'));
    adicionarAbaDeAuditoria(relatorio, 'SEM_NOME', achados.filter(achado => achado.tipo === 'SEM_NOME'));
    for (const empresa of empresas) adicionarAbaDeAuditoria(relatorio, `DUPLICADOS_${empresa}`, achados.filter(achado => achado.empresa === empresa && (achado.tipo === 'SKU_DUPLICADO_NA_MASTER' || achado.tipo === 'SKU_DUPLICADO_NA_MESMA_EMPRESA')));
    for (const satelite of satelites) adicionarAbaDeAuditoria(relatorio, `FALTANDO_${satelite}`, achados.filter(achado => achado.tipo === `SKU_AUSENTE_EM_${satelite}`));
    for (const satelite of satelites) adicionarAbaDeAuditoria(relatorio, `EXTRA_${satelite}`, achados.filter(achado => achado.tipo === `SKU_EXTRA_EM_${satelite}`));
    adicionarAbaDeAuditoria(relatorio, 'NOME_DIVERGENTE', achados.filter(achado => achado.tipo === 'NOME_DIVERGENTE'));
    adicionarAbaDeAuditoria(relatorio, 'ESTOQUE_NEGATIVO', achados.filter(achado => achado.tipo === 'ESTOQUE_NEGATIVO'));
    xlsx.writeFile(relatorio, arquivoDeSaida);
    return { arquivo: arquivoDeSaida, empresas: [...empresas], totalDeLinhas: Object.values(linhasPorEmpresa).reduce((total, linhas) => total + linhas.length, 0), totalDeAchados: achados.length };
}

async function organizarBackupDoDia({ onlyProd = false, nomeDoBackup = null, empresa } = {}) {
    console.log("\nOrganizando backup do dia...");
    const agora = new Date();
    const dataHoje = `${String(agora.getDate()).padStart(2, '0')}.${String(agora.getMonth() + 1).padStart(2, '0')}.${agora.getFullYear()}`;
    const pastaDoPeriodo = criarNomeDoPeriodoDoBackup(agora, nomeDoBackup, empresa);

    const destinoProdutosIndividuais = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Produtos", "Planilhas Individuais");
    const destinoProdutosConsolidada = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Produtos", "Planilha Consolidada");
    const destinoComposicaoIndividuais = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Composição", "Planilhas Individuais");
    const destinoComposicaoConsolidada = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Composição", "Planilha Consolidada");
    const destinoFabricadosIndividuais = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Fabricados", "Planilhas Individuais");
    const destinoFabricadosConsolidada = path.join(BACKUP_DIR, dataHoje, pastaDoPeriodo, "Fabricados", "Planilha Consolidada");

    await fs.mkdir(destinoProdutosIndividuais, { recursive: true });
    await fs.mkdir(destinoProdutosConsolidada, { recursive: true });
    if (!onlyProd) {
        await fs.mkdir(destinoComposicaoIndividuais, { recursive: true });
        await fs.mkdir(destinoComposicaoConsolidada, { recursive: true });
        await fs.mkdir(destinoFabricadosIndividuais, { recursive: true });
        await fs.mkdir(destinoFabricadosConsolidada, { recursive: true });
    }

    const arquivos = await fs.readdir(WORK_DIR);
    for (const arquivo of arquivos) {
        const origem = path.join(WORK_DIR, arquivo);
        let destino;

        if (arquivo.startsWith('produtos_')) {
            destino = path.join(destinoProdutosIndividuais, arquivo);
        } else if (arquivo.startsWith('composicao_fabricados_kits_')) {
            destino = path.join(destinoComposicaoIndividuais, arquivo);
        } else if (arquivo.startsWith('fabricados_')) {
            destino = path.join(destinoFabricadosIndividuais, arquivo);
        } else if (arquivo === 'Produtos Geral (Backup).xlsx') {
            destino = path.join(destinoProdutosConsolidada, arquivo);
        } else if (arquivo === 'Composicao Geral (Backup).xlsx') {
            destino = path.join(destinoComposicaoConsolidada, arquivo);
        } else if (arquivo === 'Fabricados Geral (Backup).xlsx') {
            destino = path.join(destinoFabricadosConsolidada, arquivo);
        }

        if (destino) {
            await fs.rename(origem, destino);
            console.log(`Movido: ${arquivo} -> ${path.dirname(destino)}`);
        }
    }
}

/**
 * NOVA FUNÇÃO: Organiza os backups antigos em pastas de Mês e Ano.
 */
async function organizarBackupsAntigos() {
    console.log("\nVerificando e organizando arquivos de backup antigos...");
    const hoje = new Date();
    const anoAtual = hoje.getFullYear();
    const mesAtual = hoje.getMonth() + 1;

    const entradas = await fs.readdir(BACKUP_DIR, { withFileTypes: true });
    const pastasDiarias = entradas.filter(e => e.isDirectory() && /^\d{2}\.\d{2}\.\d{4}$/.test(e.name));

    for (const pastaDiaria of pastasDiarias) {
        const [dia, mes, ano] = pastaDiaria.name.split('.').map(Number);

        // Ignora pastas do mês atual
        if (ano === anoAtual && mes === mesAtual) {
            continue;
        }

        const origem = path.join(BACKUP_DIR, pastaDiaria.name);
        let destinoFinal;

        if (ano < anoAtual) {
            // Ano anterior: move para Backup/AAAA/Mês MM-AAAA/
            const pastaAno = path.join(BACKUP_DIR, String(ano));
            const pastaMes = path.join(pastaAno, `Mês ${String(mes).padStart(2, '0')}-${ano}`);
            destinoFinal = path.join(pastaMes, pastaDiaria.name);
            await fs.mkdir(pastaMes, { recursive: true });
        } else {
            // Mês anterior (mesmo ano): move para Backup/Mês MM-AAAA/
            const pastaMes = path.join(BACKUP_DIR, `Mês ${String(mes).padStart(2, '0')}-${ano}`);
            destinoFinal = path.join(pastaMes, pastaDiaria.name);
            await fs.mkdir(pastaMes, { recursive: true });
        }

        console.log(`Arquivando backup antigo: ${pastaDiaria.name} -> ${path.dirname(destinoFinal)}`);
        await fs.rename(origem, destinoFinal);
    }
    console.log("Organização de backups antigos concluída.");
}

function lerOpcoesDeExecucao(args = process.argv.slice(2)) {
    const opcoes = { onlyProd: false, nomeDoBackup: null, empresa: null, restaurar: false, indexSheet: null, audit: false };

    for (let indice = 0; indice < args.length; indice++) {
        const arg = args[indice];
        if (arg === '--only_prod' || arg === '--only-prod') {
            opcoes.onlyProd = true;
        } else if (arg === '--audit') {
            opcoes.audit = true;
        } else if (arg === '--restore') {
            opcoes.restaurar = true;
        } else if (arg === '--importar-em') {
            const diretorio = args[++indice];
            if (!diretorio || !path.isAbsolute(diretorio)) {
                throw new Error('--importar-em exige o caminho absoluto de um diretório temporário.');
            }
            opcoes.importarEm = diretorio;
            const tipo = args[++indice];
            if (!['todos', 'kit', 'fabricados', 'produtos'].includes(tipo)) {
                throw new Error('--importar-em exige um tipo: todos, kit, fabricados ou produtos.');
            }
            opcoes.tipoImportacao = tipo;
        } else if (arg === '--index-sheet') {
            const indexSheet = Number(args[++indice]);
            if (!Number.isSafeInteger(indexSheet) || indexSheet < 1) {
                throw new Error('O valor de --index-sheet deve ser um número inteiro maior ou igual a 1.');
            }
            opcoes.indexSheet = indexSheet;
        } else if (arg === '--empresa') {
            const empresa = args[++indice]?.trim().toUpperCase();
            if (!empresa || !/^[A-Z0-9_]+$/.test(empresa)) {
                throw new Error('O valor de --empresa deve conter apenas letras maiúsculas, números ou sublinhados.');
            }
            opcoes.empresa = empresa;
        } else if (arg === '--name') {
            const nome = args[++indice];
            if (!nome || /^\s*$/.test(nome) || /[\\/\0-\x1F]/.test(nome) || nome === '.' || nome === '..') {
                throw new Error('O valor de --name deve ser um nome de pasta não vazio e não pode conter barras.');
            }
            opcoes.nomeDoBackup = nome.trim();
        } else {
            throw new Error(`Opção não reconhecida: ${arg}. Use --empresa EMPRESA [--only_prod] [--restore] [--index-sheet N].`);
        }
    }

    if (!opcoes.audit && !opcoes.empresa) {
        throw new Error('Informe a empresa com --empresa EMPRESA.');
    }
    if (opcoes.audit && (opcoes.empresa || opcoes.onlyProd || opcoes.restaurar || opcoes.indexSheet !== null)) {
        throw new Error('--audit não pode ser combinado com opções de download.');
    }
    if (opcoes.indexSheet !== null && !opcoes.restaurar) {
        throw new Error('--index-sheet só pode ser usado junto com --restore.');
    }
    if (opcoes.importarEm && (opcoes.audit || opcoes.onlyProd || opcoes.restaurar || opcoes.nomeDoBackup)) {
        throw new Error('--importar-em não pode ser combinado com opções de backup ou auditoria.');
    }

    return opcoes;
}

const BOTAO_LOGIN_SIMULTANEO = '#bs-modal-ui-popup > div > div > div > div.modal-footer > button.btn.btn-primary';

async function concluirLogin(page, esperaAposNavegacao = 10000) {
    const entrar = await page.waitForSelector('::-p-text(Entrar)');
    const controle = new AbortController();
    const aguardarModal = (timeout, signal) => page.waitForFunction(seletor => {
        const botao = document.querySelector(seletor);
        const titulo = botao?.closest('.modal-content')?.querySelector('.modal-title');
        if (!titulo?.textContent.includes('limite de acessos simultâneos')) return false;
        return botao.textContent.trim().toLowerCase() === 'login' && !botao.disabled &&
            botao.checkVisibility({ visibilityProperty: true }) && botao.getClientRects().length > 0 && botao;
    }, { timeout, signal }, BOTAO_LOGIN_SIMULTANEO);

    let botao;
    try {
        // O aviso pode bloquear a primeira navegação ou aparecer na página seguinte.
        [botao] = await Promise.all([
            Promise.race([
                page.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 60000, signal: controle.signal })
                    .then(() => null),
                aguardarModal(60000, controle.signal),
            ]),
            entrar.click(),
        ]);
    } finally {
        controle.abort();
    }
    if (!botao) {
        try {
            botao = await aguardarModal(esperaAposNavegacao);
        } catch (erro) {
            if (erro instanceof puppeteer.TimeoutError) return;
            throw erro;
        }
    }
    await botao.click();
    await page.waitForSelector(BOTAO_LOGIN_SIMULTANEO, { hidden: true, timeout: 30000 });
    console.log('Login confirmado no aviso de acessos simultâneos.');
}

/**
 * Função principal que orquestra todo o processo.
 */
async function main() {
    let browser;
    let page;
    let importarEm;
    try {
        const opcoes = lerOpcoesDeExecucao();
        const { onlyProd, nomeDoBackup, empresa, restaurar, indexSheet, audit, tipoImportacao } = opcoes;
        importarEm = opcoes.importarEm;
        const workDir = importarEm || WORK_DIR;
        if (audit) {
            process.loadEnvFile(ENV_FILE);
            const resultado = await gerarAuditoriaDeProdutos({
                empresas: obterEmpresasDeAuditoria(),
                empresaMaster: process.env.EMPRESA_MASTER?.trim().toUpperCase(),
            });
            console.log(`Auditoria de Produtos criada: ${resultado.arquivo} (${resultado.totalDeLinhas} linhas; ${resultado.totalDeAchados} achados; empresas: ${resultado.empresas.join(', ')}).`);
            return;
        }
        if (importarEm) {
            if ((await fs.readdir(workDir)).length > 0) {
                throw new Error('O diretório temporário de importação deve estar vazio.');
            }
        } else if (restaurar) {
            console.log(`Retomando backup da empresa ${empresa}${indexSheet ? ` a partir da planilha ${indexSheet}` : ''}.`);
            await fs.mkdir(WORK_DIR, { recursive: true });
        } else {
            await limparDiretorioDeTrabalho();
        }
        const { usuario_tiny, senha_tiny } = getCredentials(empresa);

        console.log('Iniciando o navegador...');
        browser = await puppeteer.launch({
            headless: true,
            args: [
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--no-proxy-server',
                '--disable-dev-shm-usage',
                '--disable-gpu'
            ]
        });
        page = await browser.newPage();
        const eventosDeRede = instalarDiagnosticosDeRede(page);
        const eventosDeDownload = [];
        const client = await page.target().createCDPSession();
        const browserClient = await browser.target().createCDPSession();
        const registrarDownload = (tipo, evento) => registrarEventoLimitado(eventosDeDownload, {
            tipo, guid: evento.guid, estado: evento.state, nomeSugerido: evento.suggestedFilename,
        });
        client.on('Page.downloadWillBegin', evento => registrarDownload('pageDownloadWillBegin', evento));
        client.on('Page.downloadProgress', evento => registrarDownload('pageDownloadProgress', evento));
        browserClient.on('Browser.downloadWillBegin', evento => registrarDownload('downloadWillBegin', evento));
        browserClient.on('Browser.downloadProgress', evento => registrarDownload('downloadProgress', evento));
        await browserClient.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: workDir, eventsEnabled: true });
        try {
            await client.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: workDir });
        } catch (error) {
            console.warn(`Page.setDownloadBehavior indisponível; Browser.setDownloadBehavior continua ativo: ${error.message}`);
        }

        // --- ETAPA DE LOGIN ---
        console.log(`Navegando para a página de login: ${LOGIN_URL}`);
        await navegarComTentativas(page, LOGIN_URL, 'a página de login', {
            waitUntil: 'domcontentloaded', timeout: 60000,
        }, { seletorEsperado: '#username', timeoutSeletor: LOGIN_FIELD_TIMEOUT_MS, eventosDeRede });

        // A navegação acima já validou o DOM. Se o campo foi preservado por
        // uma tentativa anterior/autofill, não digitamos o usuário outra vez.
        const usuarioAtual = await page.$eval('#username', input => input.value);
        if (usuarioAtual !== usuario_tiny) {
            await page.click('#username', { clickCount: 3 });
            await page.keyboard.press('Backspace');
            await page.type('#username', usuario_tiny);
        }
        await page.waitForSelector('#password', { timeout: LOGIN_FIELD_TIMEOUT_MS });
        const senhaPreenchida = await page.$eval('#password', input => input.value.length > 0);
        if (!senhaPreenchida) await page.type('#password', senha_tiny);
        await concluirLogin(page);
        console.log('Login realizado com sucesso!');
        // --- FIM DO LOGIN ---
        await delay(5000); // Espera para garantir que o navegador esteja totalmente pronto com os cookies de autenticação
        // --- ETAPA DE EXTRAÇÃO (DOWNLOAD) ---
        const downloads = [
            { tipo: 'produtos', nome: 'Produtos', url: PRODUTOS_URL, saida: 'Produtos Geral (Backup).xlsx', indexSheet },
            { tipo: 'kit', nome: 'Composição de Kits', url: COMPOSICAO_URL, saida: 'Composicao Geral (Backup).xlsx' },
            {
                tipo: 'fabricados', nome: 'Fabricados', url: FABRICADOS_URL, saida: 'Fabricados Geral (Backup).xlsx',
                prefixoOriginal: 'composicao_fabricados_kits_', prefixoDestino: 'fabricados_',
            },
        ];
        const filtro = tipoImportacao || (onlyProd ? 'produtos' : 'todos');
        const planilhas = downloads.filter(({ tipo }) => filtro === 'todos' || filtro === tipo);
        for (const planilha of planilhas) {
            const { url, nome, prefixoOriginal, prefixoDestino } = planilha;
            const urlExportacao = new URL(url);
            if (tipoImportacao === 'produtos') {
                urlExportacao.searchParams.set('classeProduto', 'S');
            }
            planilha.download = await baixarArquivosDaPagina(page, urlExportacao.toString(), nome, prefixoOriginal, prefixoDestino, {
                workDir, restaurar, indexSheet: planilha.indexSheet, eventosDeDownload, eventosDeRede,
            });
        }

        console.log("\nTodos os downloads foram comandados. Aguardando 30 segundos para garantir a finalização...");
        await new Promise(resolve => setTimeout(resolve, 30000));

        // --- ETAPA DE TRANSFORMAÇÃO (PROCESSAMENTO) ---
        await converterXlsParaXlsx(workDir);
        for (const { tipo, nome, saida, download } of planilhas) {
            const unidade = tipo === 'produtos' ? 'produtos' : 'registros';
            const total = await unirPlanilhas(workDir, download.prefixo, path.join(workDir, saida), download.quantidadeEsperada, unidade);
            console.log(`${nome} — Total de ${unidade}: ${total.toLocaleString('pt-BR')}`);
        }
        if (importarEm) {
            console.log('Planilhas temporárias prontas para importação.');
            return;
        }

        // --- ETAPA DE CARGA (ORGANIZAÇÃO) ---
        await organizarBackupDoDia({ onlyProd, nomeDoBackup, empresa });
        await organizarBackupsAntigos(); // <-- CHAMADA DA NOVA FUNÇÃO

        console.log('\n✅ Processo de backup e organização concluído com sucesso!');

    } catch (error) {
        console.error('\n❌ Ocorreu um erro crítico durante a execução:', error);
        if (browser) {
            try {
                // A aba criada para o fluxo é a fonte correta; browser.pages()
                // pode listar primeiro uma aba em branco criada pelo Chromium.
                const pages = await browser.pages();
                const pageAtiva = page && !page.isClosed()
                    ? page
                    : pages.find(aba => !aba.isClosed() && aba.url() !== 'about:blank') || pages.find(aba => !aba.isClosed());
                if (pageAtiva) {
                    const contexto = await pageAtiva.evaluate(() => ({
                        url: location.href, titulo: document.title, readyState: document.readyState,
                    })).catch(contextoError => ({ erroAoLerPagina: contextoError.message }));
                    await fs.writeFile(path.join(importarEm || '.', 'erro_contexto.json'), JSON.stringify({
                        erro: error.message, pagina: {
                            ...contexto,
                            url: urlParaLog(contexto.url),
                        },
                    }, null, 2));
                    await pageAtiva.screenshot({ path: path.join(importarEm || '.', 'erro_screenshot.png'), fullPage: true });
                    if (!importarEm) {
                        console.log('Screenshot e contexto seguro do erro salvos em erro_screenshot.png e erro_contexto.json.');
                    }
                }
            } catch (screenshotError) {
                console.warn('Não foi possível salvar o screenshot do erro:', screenshotError.message);
            }
        }
        process.exitCode = 1;
    } finally {
        if (browser) {
            await browser.close();
            console.log('Navegador fechado.');
        }
    }
}

// Para manter o código completo, estou re-adicionando as funções omitidas
async function limparDiretorioDeTrabalho() {
    console.log(`Limpando diretório de trabalho: ${WORK_DIR}`);
    await fs.rm(WORK_DIR, { recursive: true, force: true }).catch(() => { });
    await fs.mkdir(WORK_DIR, { recursive: true });
}
function getCredentials(empresa, env = process.env) {
    if (env === process.env) {
        try {
            process.loadEnvFile(ENV_FILE);
        } catch (error) {
            if (error.code === 'ENOENT') {
                throw new Error('Arquivo ".env" não encontrado. Copie ".env.example" para ".env", preencha a configuração multiempresa e execute novamente.');
            }
            throw error;
        }
    }

    const empresasConfiguradas = (env.EMPRESAS || '')
        .split(',')
        .map(item => item.trim().toUpperCase())
        .filter(Boolean);
    if (!empresasConfiguradas.includes(empresa)) {
        throw new Error(`A empresa "${empresa}" não está configurada em EMPRESAS.`);
    }

    const usuario_tiny = env[`USUARIO_${empresa}`]?.trim();
    const multiempresa = env.MULTIEMPRESA?.trim().toLowerCase();
    if (multiempresa !== 'true' && multiempresa !== 'false') {
        throw new Error('Defina MULTIEMPRESA como true ou false no arquivo ".env".');
    }
    const senha_tiny = multiempresa === 'true'
        ? env.SENHA_MULTIEMPRESA
        : env[`SENHA_${empresa}`];
    if (!usuario_tiny || !senha_tiny) {
        const senhaEsperada = multiempresa === 'true' ? 'SENHA_MULTIEMPRESA' : `SENHA_${empresa}`;
        throw new Error(`Preencha USUARIO_${empresa} e ${senhaEsperada} no arquivo ".env".`);
    }

    return { usuario_tiny, senha_tiny };
}
async function baixarArquivosDaPagina(page, url, tipo, prefixoOriginal = null, prefixoDestino = null, { workDir, restaurar = false, indexSheet = null, eventosDeDownload = [], eventosDeRede = [] }) {
    console.log(`\n--- Iniciando download de: ${tipo} ---`);
    const prefixo = prefixoDestino || prefixoOriginal || (tipo === 'Produtos' ? 'produtos_' : 'composicao_fabricados_kits_');
    const timestampDoLote = criarTimestampDoLote();
    await navegarComTentativas(page, url, `a exportação de ${tipo}`, {
        // A lista é validada logo abaixo; não é necessário esperar requisições
        // secundárias do ERP ficarem ociosas para considerar a navegação concluída.
        waitUntil: 'domcontentloaded',
        timeout: 3 * 1000 * 60,
    });
    console.log(`Página de exportação de ${tipo} carregada. Aguardando a lista de arquivos...`);
    const seletorProdutos = 'a.download-btn[data-nro]';
    const seletorComposicao = 'a[onclick^="baixarArquivo"]';
    const seletorDownload = tipo === 'Produtos' ? seletorProdutos : seletorComposicao;
    await aguardarLinksDeDownload(page, seletorDownload, tipo, url, eventosDeRede);
    console.log(`Links de download de ${tipo} renderizados com sucesso.`);
    const isPaginaProdutos = await page.$(seletorProdutos) !== null;
    let numerosDosArquivos;
    if (isPaginaProdutos) {
        console.log("Detectado formato de download de 'Produtos'.");
        numerosDosArquivos = await page.$$eval(seletorProdutos, buttons => buttons.map(button => button.getAttribute('data-nro')));
    } else {
        console.log("Detectado formato de download de 'Composição'.");
        numerosDosArquivos = await page.$$eval(seletorComposicao, buttons => buttons.map(button => {
            const match = button.getAttribute('onclick').match(/baixarArquivo\((\d+)\)/);
            return match ? match[1] : null;
        }).filter(n => n !== null));
    }
    if (numerosDosArquivos.length === 0) {
        throw new Error(`Nenhum arquivo de ${tipo} encontrado. A consolidação foi cancelada.`);
    }
    console.log(`Encontrados ${numerosDosArquivos.length} arquivos de ${tipo} para baixar.`);
    if (indexSheet !== null && indexSheet > numerosDosArquivos.length) {
        throw new Error(`--index-sheet ${indexSheet} é maior que a quantidade de planilhas de ${tipo} (${numerosDosArquivos.length}).`);
    }

    const arquivosExistentes = restaurar ? await fs.readdir(workDir) : [];
    const paginasExistentes = new Set(arquivosExistentes
        .filter(arquivo => arquivo.startsWith(prefixo))
        .map(arquivo => new RegExp(`^${prefixo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}.*_page_([^.]*)\\.xlsx?$`, 'i').exec(arquivo)?.[1])
        .filter(Boolean));
    const indiceInicial = indexSheet || 1;
    if (restaurar && indiceInicial > 1) {
        const faltantesAntesDoIndice = numerosDosArquivos
            .slice(0, indiceInicial - 1)
            .filter(numero => !paginasExistentes.has(numero));
        if (faltantesAntesDoIndice.length > 0) {
            throw new Error(`Não é possível retomar da planilha ${indiceInicial} de ${tipo}: faltam as páginas anteriores ${faltantesAntesDoIndice.join(', ')} no diretório de trabalho.`);
        }
    }
    const itensParaBaixar = numerosDosArquivos
        .map((numero, indice) => ({ numero, indice: indice + 1 }))
        .filter(({ numero, indice }) => indice >= indiceInicial && !paginasExistentes.has(numero));
    if (itensParaBaixar.length === 0) {
        console.log(`Todas as planilhas selecionadas de ${tipo} já estão no diretório de trabalho.`);
    }

    for (let i = 0; i < itensParaBaixar.length; i++) {
        const { numero, indice } = itensParaBaixar[i];
        console.log(`[${indice}/${numerosDosArquivos.length}] Baixando arquivo de ${tipo} nº ${numero}...`);
        const arquivosAntesDoClique = new Set(await fs.readdir(workDir));
        const indiceInicialDosEventos = eventosDeDownload.length;
        const indiceInicialDosEventosDeRede = eventosDeRede.length;
        const acao = await page.evaluate(num => {
            if (typeof baixarArquivo !== 'function') return { executada: false, motivo: 'baixarArquivo não está disponível no DOM atual' };
            const retorno = baixarArquivo(num);
            return { executada: true, tipoDeRetorno: typeof retorno };
        }, numero);
        if (!acao.executada) throw new Error(`${tipo} nº ${numero}: ${acao.motivo}. Backup cancelado.`);
        console.log(`Ação baixarArquivo(${numero}) executada (retorno: ${acao.tipoDeRetorno}). Aguardando evento CDP e arquivo no disco...`);
        const arquivoBaixado = await aguardarUmDownloadConcluido(
            arquivosAntesDoClique, `${tipo} nº ${numero}`, workDir,
            eventosDeDownload, indiceInicialDosEventos, eventosDeRede, indiceInicialDosEventosDeRede
        );
        // rename no mesmo diretório é atômico: uma página só é visível com o
        // nome final depois que o download estiver concluído e estabilizado.
        const nomeFinal = await renomearPaginaBaixada(
            workDir, arquivoBaixado, prefixo, timestampDoLote, numero
        );
        console.log(`Download confirmado: ${nomeFinal}`);

        if (i < itensParaBaixar.length - 1) {
            console.log(`Aguardando ${DOWNLOAD_INTERVAL_MS / 1000}s antes do próximo download de ${tipo}...`);
            await delay(DOWNLOAD_INTERVAL_MS);
        }
    }

    console.log(`--- Finalizado download de: ${tipo} ---`);
    return { prefixo, quantidadeEsperada: numerosDosArquivos.length };
}
async function converterArquivoXlsParaXlsx(workDir, arquivo) {
    if (!/\.xls$/i.test(arquivo)) {
        throw new Error(`Conversão solicitada para arquivo que não é .xls: ${arquivo}`);
    }
    const caminhoXls = path.join(workDir, arquivo);
    const caminhoXlsx = caminhoXls.replace(/\.xls$/i, '.xlsx');
    const workbook = xlsx.readFile(caminhoXls);
    xlsx.writeFile(workbook, caminhoXlsx);
    await fs.unlink(caminhoXls);
    return path.basename(caminhoXlsx);
}
async function converterXlsParaXlsx(workDir) {
    console.log('\nConvertendo arquivos .xls para .xlsx...');
    const arquivos = await fs.readdir(workDir);
    for (const arquivo of arquivos) {
        if (arquivo.toLowerCase().endsWith('.xls')) {
            console.log(`Convertendo: ${arquivo}`);
            await converterArquivoXlsParaXlsx(workDir, arquivo);
        }
    }
}
async function unirPlanilhas(workDir, prefixo, arquivoSaida, quantidadeEsperada, unidade = 'registros') {
    console.log(`\nUnificando planilhas com prefixo: "${prefixo}"`);
    const arquivos = await listarPlanilhasParaMesclagem(workDir, prefixo, quantidadeEsperada);
    const dadosUnificados = [];
    let total = 0;
    for (const [indice, arquivo] of arquivos.entries()) {
        const caminhoArquivo = path.join(workDir, arquivo);
        const workbook = xlsx.readFile(caminhoArquivo);
        const sheetName = workbook.SheetNames[0];
        const dados = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });
        if (dados.length && !dadosUnificados.length) dadosUnificados.push(dados[0]);
        const linhasDeDados = dados.slice(1).filter(row => row.some(cell => cell !== null && cell !== ''));
        dadosUnificados.push(...linhasDeDados);
        total += linhasDeDados.length;
        console.log(`[${indice + 1}/${arquivos.length}] ${arquivo} — ${unidade} na planilha: ${linhasDeDados.length.toLocaleString('pt-BR')} | Acumulado: ${total.toLocaleString('pt-BR')}`);
    }
    const novoWorkbook = xlsx.utils.book_new();
    const novaSheet = xlsx.utils.aoa_to_sheet(dadosUnificados);
    xlsx.utils.book_append_sheet(novoWorkbook, novaSheet, 'Dados Consolidados');
    await fs.writeFile(arquivoSaida, xlsx.write(novoWorkbook, { type: 'buffer', bookType: 'xlsx' }));
    console.log(`Planilha consolidada salva em: ${arquivoSaida}`);
    return total;
}

module.exports = {
    unirPlanilhas,
    concluirLogin,
    criarTimestampDoLote,
    ehPlanilha,
    nomeDaPagina,
    ordenarPlanilhasPorPagina,
    selecionarPlanilhaNova,
    renomearPaginaBaixada,
    converterArquivoXlsParaXlsx,
    listarPlanilhasParaMesclagem,
    classificarEventosDeDownload,
    podeRepetirDownloadSemDuplicar,
    criarNomeDoPeriodoDoBackup,
    obterEmpresasDeAuditoria,
    gerarAuditoriaDeProdutos,
    lerOpcoesDeExecucao,
    getCredentials,
};

// Executa somente quando este arquivo é chamado pelo PM2/Node, nunca ao rodar
// os testes unitários por require().
if (require.main === module) main();

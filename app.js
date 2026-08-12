// app.js

const puppeteer = require('puppeteer');
const fs = require('fs').promises;
const path = require('path');
const xlsx = require('xlsx');

// --- CONFIGURAÇÕES ---
const CREDS_FILE = 'creds.json';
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
// O ERP recomenda espaçar a geração dos arquivos. A espera começa somente
// depois que a página atual foi gravada e renomeada com sucesso.
const DOWNLOAD_INTERVAL_MS = 20 * 1000;

const delay = ms => new Promise(resolve => setTimeout(resolve, ms));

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
async function aguardarUmDownloadConcluido(arquivosAntes, descricao, workDir = WORK_DIR) {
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
    throw new Error(`${descricao}: download não foi confirmado após ${DOWNLOAD_CONFIRM_TIMEOUT_MS / 1000}s. Página faltante; a consolidação foi cancelada.`);
}

function isTransientNavigationError(error) {
    return [
        'ERR_NETWORK_CHANGED',
        'ERR_CONNECTION_RESET',
        'ERR_CONNECTION_CLOSED',
        'ERR_CONNECTION_TIMED_OUT',
        'ERR_TIMED_OUT',
    ].some(code => error.message?.includes(code));
}

async function navegarComTentativas(page, url, descricao, options) {
    for (let tentativa = 1; tentativa <= NAVIGATION_RETRY_ATTEMPTS; tentativa++) {
        try {
            return await page.goto(url, options);
        } catch (error) {
            const ultimaTentativa = tentativa === NAVIGATION_RETRY_ATTEMPTS;
            if (!isTransientNavigationError(error) || ultimaTentativa) throw error;

            console.warn(
                `Falha temporária de rede ao acessar ${descricao} (${error.message}). ` +
                `Tentando novamente em ${NAVIGATION_RETRY_DELAY_MS / 1000}s ` +
                `(${tentativa}/${NAVIGATION_RETRY_ATTEMPTS})...`
            );
            await delay(NAVIGATION_RETRY_DELAY_MS);
        }
    }
}

async function aguardarLinksDeDownload(page, seletor, tipo) {
    for (let tentativa = 1; tentativa <= DOWNLOAD_LIST_MAX_ATTEMPTS; tentativa++) {
        try {
            await page.waitForSelector(seletor, { timeout: DOWNLOAD_LIST_WAIT_TIMEOUT_MS });
            return true;
        } catch (error) {
            if (error.name !== 'TimeoutError') throw error;

            if (tentativa === DOWNLOAD_LIST_MAX_ATTEMPTS) {
                throw new Error(`Os links de download de ${tipo} não carregaram após ${DOWNLOAD_LIST_MAX_ATTEMPTS} tentativas. A consolidação foi cancelada.`);
            }

            console.log(
                `Os links de download de ${tipo} não carregaram em 1 minuto. ` +
                `Recarregando a página (${tentativa}/${DOWNLOAD_LIST_MAX_ATTEMPTS})...`
            );
            await navegarComTentativas(page, page.url(), `a exportação de ${tipo}`, {
                waitUntil: 'domcontentloaded',
                timeout: 3 * 1000 * 60,
            });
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
async function organizarBackupDoDia() {
    console.log("\nOrganizando backup do dia...");
    const agora = new Date();
    const dataHoje = `${String(agora.getDate()).padStart(2, '0')}.${String(agora.getMonth() + 1).padStart(2, '0')}.${agora.getFullYear()}`;
    const periodo = agora.getHours() < 12 ? "Backup 1 (MANHÃ)" : "Backup 2 (TARDE)";

    const destinoProdutosIndividuais = path.join(BACKUP_DIR, dataHoje, periodo, "Produtos", "Planilhas Individuais");
    const destinoProdutosConsolidada = path.join(BACKUP_DIR, dataHoje, periodo, "Produtos", "Planilha Consolidada");
    const destinoComposicaoIndividuais = path.join(BACKUP_DIR, dataHoje, periodo, "Composição", "Planilhas Individuais");
    const destinoComposicaoConsolidada = path.join(BACKUP_DIR, dataHoje, periodo, "Composição", "Planilha Consolidada");
    const destinoFabricadosIndividuais = path.join(BACKUP_DIR, dataHoje, periodo, "Fabricados", "Planilhas Individuais");
    const destinoFabricadosConsolidada = path.join(BACKUP_DIR, dataHoje, periodo, "Fabricados", "Planilha Consolidada");

    await fs.mkdir(destinoProdutosIndividuais, { recursive: true });
    await fs.mkdir(destinoProdutosConsolidada, { recursive: true });
    await fs.mkdir(destinoComposicaoIndividuais, { recursive: true });
    await fs.mkdir(destinoComposicaoConsolidada, { recursive: true });
    await fs.mkdir(destinoFabricadosIndividuais, { recursive: true });
    await fs.mkdir(destinoFabricadosConsolidada, { recursive: true });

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


/**
 * Função principal que orquestra todo o processo.
 */
async function main() {
    let browser;
    try {
        await limparDiretorioDeTrabalho();
        const { usuario_tiny, senha_tiny } = await getCredentials();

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
        const page = await browser.newPage();

        const client = await page.target().createCDPSession();
        await client.send('Page.setDownloadBehavior', {
            behavior: 'allow',
            downloadPath: WORK_DIR,
        });

        // --- ETAPA DE LOGIN ---
        console.log(`Navegando para a página de login: ${LOGIN_URL}`);
        await navegarComTentativas(page, LOGIN_URL, 'a página de login', {
            waitUntil: 'networkidle2',
            timeout: 60000,
        });
        await page.waitForSelector('#username');
        await page.type('#username', usuario_tiny);
        // await (await page.waitForSelector('::-p-text(Avançar)')).click();
        await page.waitForSelector('#password');
        await page.type('#password', senha_tiny);
        await (await page.waitForSelector('::-p-text(Entrar)')).click();
        await page.waitForNavigation({ waitUntil: 'networkidle2', timeout: 60000 });
        console.log('Login realizado com sucesso!');

        await delay(5000); // Espera para garantir que o login seja totalmente processado
        try {
            const btnForcar = await page.waitForSelector('#bs-modal-ui-popup .btn-primary', { timeout: 5000 });
            await btnForcar.click();
            await page.waitForNavigation({ waitUntil: 'networkidle2' });
            console.log('Sessão anterior derrubada com sucesso.');
        } catch (e) {
            console.log('Nenhuma sessão anterior para derrubar.');
        }
        // --- FIM DO LOGIN ---
        await delay(5000); // Espera para garantir que o navegador esteja totalmente pronto com os cookies de autenticação
        // --- ETAPA DE EXTRAÇÃO (DOWNLOAD) ---
        const produtos = await baixarArquivosDaPagina(page, PRODUTOS_URL, "Produtos");
        const composicao = await baixarArquivosDaPagina(page, COMPOSICAO_URL, "Composição de Kits");
        const fabricados = await baixarArquivosDaPagina(
            page,
            FABRICADOS_URL,
            "Fabricados",
            "composicao_fabricados_kits_",
            "fabricados_"
        );

        console.log("\nTodos os downloads foram comandados. Aguardando 30 segundos para garantir a finalização...");
        await new Promise(resolve => setTimeout(resolve, 30000));

        // --- ETAPA DE TRANSFORMAÇÃO (PROCESSAMENTO) ---
        await converterXlsParaXlsx();
        await unirPlanilhas(produtos.prefixo, path.join(WORK_DIR, 'Produtos Geral (Backup).xlsx'), produtos.quantidadeEsperada);
        await unirPlanilhas(composicao.prefixo, path.join(WORK_DIR, 'Composicao Geral (Backup).xlsx'), composicao.quantidadeEsperada);
        await unirPlanilhas(fabricados.prefixo, path.join(WORK_DIR, 'Fabricados Geral (Backup).xlsx'), fabricados.quantidadeEsperada);

        // --- ETAPA DE CARGA (ORGANIZAÇÃO) ---
        await organizarBackupDoDia();
        await organizarBackupsAntigos(); // <-- CHAMADA DA NOVA FUNÇÃO

        console.log('\n✅ Processo de backup e organização concluído com sucesso!');

    } catch (error) {
        console.error('\n❌ Ocorreu um erro crítico durante a execução:', error);
        if (browser) {
            try {
                const pages = await browser.pages();
                const pageAtiva = pages.find(page => !page.isClosed());
                if (pageAtiva) {
                    await pageAtiva.screenshot({ path: 'erro_screenshot.png', fullPage: true });
                    console.log('Um screenshot do erro foi salvo como "erro_screenshot.png"');
                }
            } catch (screenshotError) {
                console.warn('Não foi possível salvar o screenshot do erro:', screenshotError.message);
            }
        }
        process.exit(1);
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
async function getCredentials() {
    try {
        await fs.access(CREDS_FILE);
        const credsData = await fs.readFile(CREDS_FILE, 'utf-8');
        const creds = JSON.parse(credsData);
        if (!creds.usuario_tiny || creds.usuario_tiny.includes('adicione') || !creds.senha_tiny || creds.senha_tiny.includes('adicione')) {
            throw new Error(`Por favor, preencha suas credenciais no arquivo "${CREDS_FILE}".`);
        }
        return creds;
    } catch (error) {
        if (error.code === 'ENOENT') {
            const template = { usuario_tiny: "adicione_seu_usuario_aqui", senha_tiny: "adicione_a_senha_aqui" };
            await fs.writeFile(CREDS_FILE, JSON.stringify(template, null, 2));
            throw new Error(`Arquivo "${CREDS_FILE}" foi criado. Por favor, adicione suas credenciais e execute novamente.`);
        }
        throw error;
    }
}
async function baixarArquivosDaPagina(page, url, tipo, prefixoOriginal = null, prefixoDestino = null) {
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
    await aguardarLinksDeDownload(page, seletorDownload, tipo);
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
    for (let i = 0; i < numerosDosArquivos.length; i++) {
        const numero = numerosDosArquivos[i];
        console.log(`[${i + 1}/${numerosDosArquivos.length}] Baixando arquivo de ${tipo} nº ${numero}...`);
        const arquivosAntesDoClique = new Set(await fs.readdir(WORK_DIR));
        await page.evaluate(num => baixarArquivo(num), numero);
        const arquivoBaixado = await aguardarUmDownloadConcluido(
            arquivosAntesDoClique,
            `${tipo} nº ${numero}`
        );
        // rename no mesmo diretório é atômico: uma página só é visível com o
        // nome final depois que o download estiver concluído e estabilizado.
        const nomeFinal = await renomearPaginaBaixada(
            WORK_DIR, arquivoBaixado, prefixo, timestampDoLote, numero
        );
        console.log(`Download confirmado: ${nomeFinal}`);

        if (i < numerosDosArquivos.length - 1) {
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
async function converterXlsParaXlsx() {
    console.log('\nConvertendo arquivos .xls para .xlsx...');
    const arquivos = await fs.readdir(WORK_DIR);
    for (const arquivo of arquivos) {
        if (arquivo.toLowerCase().endsWith('.xls')) {
            console.log(`Convertendo: ${arquivo}`);
            await converterArquivoXlsParaXlsx(WORK_DIR, arquivo);
        }
    }
}
async function unirPlanilhas(prefixo, arquivoSaida, quantidadeEsperada) {
    console.log(`\nUnificando planilhas com prefixo: "${prefixo}"`);
    const arquivos = await listarPlanilhasParaMesclagem(WORK_DIR, prefixo, quantidadeEsperada);
    let dadosUnificados = [];
    let cabecalhoAdicionado = false;
    for (const arquivo of arquivos) {
        const caminhoArquivo = path.join(WORK_DIR, arquivo);
        const workbook = xlsx.readFile(caminhoArquivo);
        const sheetName = workbook.SheetNames[0];
        const dados = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });
        if (dados.length > 0) {
            if (!cabecalhoAdicionado) {
                dadosUnificados.push(dados[0]);
                cabecalhoAdicionado = true;
            }
            const linhasDeDados = dados.slice(1).filter(row => row.some(cell => cell !== null && cell !== ''));
            dadosUnificados.push(...linhasDeDados);
        }
    }
    const novoWorkbook = xlsx.utils.book_new();
    const novaSheet = xlsx.utils.aoa_to_sheet(dadosUnificados);
    xlsx.utils.book_append_sheet(novoWorkbook, novaSheet, 'Dados Consolidados');
    await fs.writeFile(arquivoSaida, xlsx.write(novoWorkbook, { type: 'buffer', bookType: 'xlsx' }));
    console.log(`Planilha consolidada salva em: ${arquivoSaida}`);
}

module.exports = {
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
};

// Executa somente quando este arquivo é chamado pelo PM2/Node, nunca ao rodar
// os testes unitários por require().
if (require.main === module) main();

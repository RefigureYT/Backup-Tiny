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

const WORK_DIR = path.resolve(__dirname, 'trabalho');
// Caminho final dos backups, conforme sua alteração
const BACKUP_DIR = path.resolve(__dirname, 'Backup'); // Salva na pasta local do projeto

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

    await fs.mkdir(destinoProdutosIndividuais, { recursive: true });
    await fs.mkdir(destinoProdutosConsolidada, { recursive: true });
    await fs.mkdir(destinoComposicaoIndividuais, { recursive: true });
    await fs.mkdir(destinoComposicaoConsolidada, { recursive: true });

    const arquivos = await fs.readdir(WORK_DIR);
    for (const arquivo of arquivos) {
        const origem = path.join(WORK_DIR, arquivo);
        let destino;

        if (arquivo.startsWith('produtos_')) {
            destino = path.join(destinoProdutosIndividuais, arquivo);
        } else if (arquivo.startsWith('composicao_fabricados_kits_')) {
            destino = path.join(destinoComposicaoIndividuais, arquivo);
        } else if (arquivo === 'Produtos Geral (Backup).xlsx') {
            destino = path.join(destinoProdutosConsolidada, arquivo);
        } else if (arquivo === 'Composicao Geral (Backup).xlsx') {
            destino = path.join(destinoComposicaoConsolidada, arquivo);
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
                '--disable-dev-shm-usage'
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
        await page.goto(LOGIN_URL, { waitUntil: 'networkidle2', timeout: 60000 });
        await page.waitForSelector('#username');
        await page.type('#username', usuario_tiny);
        await (await page.waitForSelector('::-p-text(Avançar)')).click();
        await page.waitForSelector('#password');
        await page.type('#password', senha_tiny);
        await (await page.waitForSelector('::-p-text(Entrar)')).click();
        await page.waitForNavigation({ waitUntil: 'networkidle2', timeout: 60000 });
        console.log('Login realizado com sucesso!');
        try {
            const btnForcar = await page.waitForSelector('#bs-modal-ui-popup .btn-primary', { timeout: 5000 });
            await btnForcar.click();
            await page.waitForNavigation({ waitUntil: 'networkidle2' });
            console.log('Sessão anterior derrubada com sucesso.');
        } catch (e) {
            console.log('Nenhuma sessão anterior para derrubar.');
        }
        // --- FIM DO LOGIN ---

        // --- ETAPA DE EXTRAÇÃO (DOWNLOAD) ---
        await baixarArquivosDaPagina(page, PRODUTOS_URL, "Produtos");
        await baixarArquivosDaPagina(page, COMPOSICAO_URL, "Composição de Kits");

        console.log("\nTodos os downloads foram comandados. Aguardando 30 segundos para garantir a finalização...");
        await new Promise(resolve => setTimeout(resolve, 30000));

        // --- ETAPA DE TRANSFORMAÇÃO (PROCESSAMENTO) ---
        await converterXlsParaXlsx();
        await unirPlanilhas('produtos_', path.join(WORK_DIR, 'Produtos Geral (Backup).xlsx'));
        await unirPlanilhas('composicao_fabricados_kits_', path.join(WORK_DIR, 'Composicao Geral (Backup).xlsx'));

        // --- ETAPA DE CARGA (ORGANIZAÇÃO) ---
        await organizarBackupDoDia();
        await organizarBackupsAntigos(); // <-- CHAMADA DA NOVA FUNÇÃO

        console.log('\n✅ Processo de backup e organização concluído com sucesso!');

    } catch (error) {
        console.error('\n❌ Ocorreu um erro crítico durante a execução:', error);
        if (browser) {
            const pages = await browser.pages();
            if (pages.length > 0) {
                await pages[pages.length - 1].screenshot({ path: 'erro_screenshot.png', fullPage: true });
                console.log('Um screenshot do erro foi salvo como "erro_screenshot.png"');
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
async function baixarArquivosDaPagina(page, url, tipo) {
    console.log(`\n--- Iniciando download de: ${tipo} ---`);
    await page.goto(url, { waitUntil: 'networkidle2', timeout: 60000 });
    console.log(`Página de exportação de ${tipo} carregada. Aguardando a lista de arquivos...`);
    try {
        await page.waitForSelector('table#lista tbody tr', { timeout: 30000 });
        console.log(`Lista de arquivos de ${tipo} renderizada com sucesso.`);
    } catch (error) {
        console.log(`A lista de arquivos de ${tipo} não carregou a tempo. Pulando esta etapa.`);
        return;
    }
    const seletorProdutos = 'a.download-btn[data-nro]';
    const seletorComposicao = 'a[onclick^="baixarArquivo"]';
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
        console.log(`Nenhum arquivo de ${tipo} encontrado para baixar.`);
        return;
    }
    console.log(`Encontrados ${numerosDosArquivos.length} arquivos de ${tipo} para baixar.`);
    for (let i = 0; i < numerosDosArquivos.length; i++) {
        const numero = numerosDosArquivos[i];
        console.log(`[${i + 1}/${numerosDosArquivos.length}] Baixando arquivo de ${tipo} nº ${numero}...`);
        await page.evaluate(num => baixarArquivo(num), numero);
        await new Promise(resolve => setTimeout(resolve, 7000));
    }
    console.log(`--- Finalizado download de: ${tipo} ---`);
}
async function converterXlsParaXlsx() {
    console.log('\nConvertendo arquivos .xls para .xlsx...');
    const arquivos = await fs.readdir(WORK_DIR);
    for (const arquivo of arquivos) {
        if (arquivo.toLowerCase().endsWith('.xls')) {
            const caminhoXls = path.join(WORK_DIR, arquivo);
            const caminhoXlsx = caminhoXls.replace(/\.xls$/i, '.xlsx');
            console.log(`Convertendo: ${arquivo}`);
            const workbook = xlsx.readFile(caminhoXls);
            xlsx.writeFile(workbook, caminhoXlsx);
            await fs.unlink(caminhoXls);
        }
    }
}
async function unirPlanilhas(prefixo, arquivoSaida) {
    console.log(`\nUnificando planilhas com prefixo: "${prefixo}"`);
    const arquivos = (await fs.readdir(WORK_DIR)).filter(f => f.startsWith(prefixo) && f.endsWith('.xlsx'));
    if (arquivos.length === 0) {
        console.log(`Nenhuma planilha encontrada para o prefixo "${prefixo}".`);
        return;
    }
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

// Executa a função principal
main();

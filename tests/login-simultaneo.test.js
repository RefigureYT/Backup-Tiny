const assert = require('node:assert/strict');
const puppeteer = require('puppeteer');
const { concluirLogin } = require('../app');

async function testar() {
    const browser = await puppeteer.launch({ headless: true, args: ['--no-sandbox', '--disable-dev-shm-usage'] });
    try {
        const page = await browser.newPage();
        await page.setRequestInterception(true);
        page.on('request', request => request.respond({ contentType: 'text/html; charset=utf-8', body: html }));
        let html;
        for (const modo of ['antes', 'depois', 'sem aviso', 'outro aviso']) {
            html = `
                <button id="entrar">Entrar</button>
                <div id="bs-modal-ui-popup" hidden><div><div><div class="modal-content">
                    <div class="modal-header"><h3 class="modal-title">Este usuário atingiu o limite de acessos simultâneos</h3></div>
                    <div class="modal-footer">
                        <button type="button" class="btn btn-primary">login</button>
                        <button type="button" class="btn btn-default">cancelar</button>
                    </div>
                </div></div></div></div>
                <script>
                const modo = ${JSON.stringify(modo)};
                const popup = document.querySelector('#bs-modal-ui-popup');
                window.cliques = [];
                popup.onclick = evento => {
                    window.cliques.push(evento.target.textContent);
                    popup.hidden = true;
                };
                document.querySelector('#entrar').onclick = () => {
                    if (modo !== 'antes') return location.assign('/destino');
                    exibirAviso();
                };
                function exibirAviso() {
                    if (modo === 'outro aviso') document.querySelector('.modal-title').textContent = 'Outro aviso';
                    if (modo !== 'sem aviso') setTimeout(() => { popup.hidden = false; }, 50);
                }
                if (location.pathname === '/destino') exibirAviso();
                </script>`;
            await page.goto('https://tiny.test/entrar');
            await concluirLogin(page, 600);
            const esperado = ['antes', 'depois'].includes(modo) ? ['login'] : [];
            assert.deepEqual(await page.evaluate(() => window.cliques), esperado, modo);
        }
    } finally {
        await browser.close();
    }
}

testar().then(() => console.log('login-simultaneo: ok')).catch(erro => {
    console.error(erro);
    process.exitCode = 1;
});

// ──────────────────────────────────────────────
// ESTADO GLOBAL
// ──────────────────────────────────────────────
const estado = {
    planilhaA: { caminho: '', colunas: [], info: null },
    planilhaB: { caminho: '', colunas: [], info: null },
    paginaAtual: 1,
    totalPaginas: 1,
    filtroAtual: 'todos',
    porPagina: 50,
    processando: false,
};

let pollInterval = null;

// ──────────────────────────────────────────────
// ESCALA AUTOMÁTICA (RESPONSIVIDADE)
// ──────────────────────────────────────────────
function ajustarEscala() {
    const layout = document.getElementById('appLayout');
    if (!layout) return;

    const larguraTela = window.innerWidth;
    const alturaTela = window.innerHeight;
    
    let escala = 1.0;

    if (larguraTela >= 2560) { // 2K/4K
        escala = 1.4;
    } else if (larguraTela >= 1920) { // Full HD
        escala = 1.2;
    } else if (larguraTela <= 1100) { // Telas pequenas
        escala = 0.85;
    }

    document.body.style.zoom = escala;
    console.log(`[UI] Escala: ${escala} (Res: ${larguraTela}x${alturaTela})`);
}

window.addEventListener('resize', ajustarEscala);

// ──────────────────────────────────────────────
// TERMINAL RETRÁTIL
// ──────────────────────────────────────────────
function toggleTerminal() {
    const wrapper = document.getElementById('terminalWrapper');
    const btn = document.getElementById('btnTerminalToggle');
    wrapper.classList.toggle('minimizado');
    btn.innerHTML = wrapper.classList.contains('minimizado') ? '&#xE70E;' : '&#xE70D;';
}

function minimizarTerminal() {
    const wrapper = document.getElementById('terminalWrapper');
    if (!wrapper.classList.contains('minimizado')) {
        wrapper.classList.add('minimizado');
        document.getElementById('btnTerminalToggle').innerHTML = '&#xE70E;';
    }
}

function expandirTerminal() {
    const wrapper = document.getElementById('terminalWrapper');
    if (wrapper.classList.contains('minimizado')) {
        wrapper.classList.remove('minimizado');
        document.getElementById('btnTerminalToggle').innerHTML = '&#xE70D;';
    }
}

// ──────────────────────────────────────────────
// INICIALIZAÇÃO
// ──────────────────────────────────────────────
window.addEventListener('pywebviewready', function () {
    console.log('PyWebView carregado.');
    ajustarEscala();
    adicionarLog('info', 'SISTEMA INICIALIZADO - AGUARDANDO COMANDO');
    configurarDragAndDrop();
});

function configurarDragAndDrop() {
    ['A', 'B'].forEach(lado => {
        const dropZone = document.getElementById(`dropZone${lado}`);

        ['dragover', 'dragenter'].forEach(eventName => {
            dropZone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropZone.classList.add('dragover');
            }, false);
        });

        ['dragleave', 'drop'].forEach(eventName => {
            dropZone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropZone.classList.remove('dragover');
            }, false);
        });

        dropZone.addEventListener('drop', (e) => {
            const dt = e.dataTransfer;
            const files = dt.files;
            lidarComSelecaoArquivo(lado, files);
        }, false);
    });
}

// ──────────────────────────────────────────────
// TEMA
// ──────────────────────────────────────────────
function toggleTheme() {
    const body = document.body;
    if (body.classList.contains('theme-dark')) {
        body.classList.replace('theme-dark', 'theme-light');
    } else {
        body.classList.replace('theme-light', 'theme-dark');
    }
}

// ──────────────────────────────────────────────
// SELEÇÃO DE ARQUIVO
// ──────────────────────────────────────────────
async function lidarComSelecaoArquivo(lado, files) {
    if (!files || files.length === 0) return;
    const arquivo = files[0];

    const extensao = arquivo.name.split('.').pop().toLowerCase();
    if (extensao !== 'xlsx' && extensao !== 'csv') {
        adicionarLog('err', `FORMATO INVÁLIDO: .${extensao}`);
        return;
    }

    adicionarLog('info', `ANALISANDO: ${arquivo.name}...`);

    if (arquivo.path) {
        await carregarArquivoPorCaminho(lado, arquivo.path);
    } else {
        const reader = new FileReader();
        reader.onload = async (e) => {
            const bytes = new Uint8Array(e.target.result);
            await carregarArquivoPorBytes(lado, Array.from(bytes), arquivo.name);
        };
        reader.readAsArrayBuffer(arquivo);
    }
}

async function carregarArquivoPorCaminho(lado, caminho) {
    if (!window.pywebview) return;
    const resultado = await pywebview.api.carregar_planilha(lado, caminho);
    processarResultadoCarga(lado, resultado, caminho);
}

async function carregarArquivoPorBytes(lado, bytes, nomeArquivo) {
    if (!window.pywebview) return;
    const resultado = await pywebview.api.carregar_planilha_bytes(lado, bytes, nomeArquivo);
    processarResultadoCarga(lado, resultado, nomeArquivo);
}

function processarResultadoCarga(lado, resultado, identificador) {
    if (!resultado.sucesso) {
        adicionarLog('err', `FALHA NA CARGA: ${resultado.erro}`);
        return;
    }

    const dados = resultado.dados;
    const ref = lado === 'A' ? estado.planilhaA : estado.planilhaB;
    ref.caminho = resultado.caminho_salvo || identificador;
    ref.colunas = dados.colunas;
    ref.info = dados;

    const painel = document.getElementById(`painel${lado}`);
    painel.classList.add('carregado');

    const dropZone = document.getElementById(`dropZone${lado}`);
    dropZone.querySelector('.texto-principal').textContent = "ALTERAR ARQUIVO";

    document.getElementById(`nomeArquivo${lado}`).textContent = dados.arquivo;
    document.getElementById(`meta${lado}`).textContent =
        `${dados.total_linhas.toLocaleString()} LINHAS · ${dados.colunas.length} COLUNAS`;

    document.getElementById(`info${lado}`).classList.add('visivel');
    preencherSelect(`selectCod${lado}`, dados.colunas, '— SELECIONE —');
    preencherSelect(`selectNome${lado}`, dados.colunas, '— OPCIONAL —');
    document.getElementById(`colunas${lado}`).classList.add('visivel');

    adicionarLog('ok', `ARQUIVO ${lado} PRONTO: ${dados.arquivo}`);
}

function preencherSelect(selectId, colunas, placeholder) {
    const select = document.getElementById(selectId);
    select.innerHTML = `<option value="">${placeholder}</option>`;
    colunas.forEach(col => {
        const opt = document.createElement('option');
        opt.value = col;
        opt.textContent = col;
        select.appendChild(opt);
    });
}

// ──────────────────────────────────────────────
// CRUZAMENTO
// ──────────────────────────────────────────────
async function iniciarCruzamento() {
    if (!window.pywebview || estado.processando) return;

    if (!estado.planilhaA.caminho || !estado.planilhaB.caminho) {
        adicionarLog('err', 'SELECIONE AMBAS AS PLANILHAS');
        return;
    }

    const colCodA = document.getElementById('selectCodA').value;
    const colCodB = document.getElementById('selectCodB').value;

    if (!colCodA || !colCodB) {
        adicionarLog('err', 'DEFINA AS COLUNAS DE CÓDIGO');
        return;
    }

    const config = {
        planilha_a: { caminho: estado.planilhaA.caminho, col_codigo: colCodA, col_nome: document.getElementById('selectNomeA').value || '' },
        planilha_b: { caminho: estado.planilhaB.caminho, col_codigo: colCodB, col_nome: document.getElementById('selectNomeB').value || '' },
    };

    expandirTerminal();
    estado.processando = true;
    const btn = document.getElementById('btnCruzar');
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner"></span> PROCESSANDO...';

    document.getElementById('logBox').innerHTML = '';
    document.getElementById('statsContainer').classList.remove('visivel');
    document.getElementById('resultadosContainer').classList.remove('visivel');

    await pywebview.api.iniciar_cruzamento(config);

    if (pollInterval) clearInterval(pollInterval);
    pollInterval = setInterval(pollUpdates, 400);
}

async function pollUpdates() {
    if (!window.pywebview) return;
    try {
        const updates = await pywebview.api.get_updates();
        if (updates.logs) updates.logs.forEach(log => adicionarLog(log.tipo, log.msg));
        if (updates.is_done) {
            clearInterval(pollInterval);
            pollInterval = null;
            cruzamentoConcluido(updates.done_success, updates.done_msg);
        }
    } catch (e) { console.error(e); }
}

async function cruzamentoConcluido(sucesso, mensagem) {
    const btn = document.getElementById('btnCruzar');
    btn.disabled = false;
    btn.innerHTML = 'CRUZAR PLANILHAS';
    estado.processando = false;

    if (sucesso) {
        adicionarLog('ok', `PROCESSO FINALIZADO COM SUCESSO: ${mensagem}`);
        setTimeout(minimizarTerminal, 1500);

        const stats = await pywebview.api.obter_stats();
        if (stats) {
            document.getElementById('statTotalA').textContent = (stats.total_a || 0).toLocaleString();
            document.getElementById('statTotalB').textContent = (stats.total_b || 0).toLocaleString();
            document.getElementById('statMatches').textContent = (stats.matches || 0).toLocaleString();
            document.getElementById('statsContainer').classList.add('visivel');
        }
        
        // Exibe apenas a área de exportação
        document.getElementById('resultadosContainer').style.display = 'flex';
    } else {
        adicionarLog('err', `ERRO NO PROCESSO: ${mensagem}`);
        expandirTerminal();
    }
}

// ──────────────────────────────────────────────
// RESULTADOS E PAGINAÇÃO
// ──────────────────────────────────────────────
async function carregarPagina() {
    if (!window.pywebview) return;
    const res = await pywebview.api.obter_pagina(estado.paginaAtual, estado.porPagina, estado.filtroAtual);
    if (!res || !res.colunas) return;

    estado.totalPaginas = res.total_paginas;
    const thead = document.getElementById('tabelaHead');
    thead.innerHTML = '';
    const hRow = document.createElement('tr');
    const thS = document.createElement('th'); thS.textContent = 'STATUS'; hRow.appendChild(thS);
    res.colunas.forEach(col => { const th = document.createElement('th'); th.textContent = col; hRow.appendChild(th); });
    thead.appendChild(hRow);

    const tbody = document.getElementById('tabelaBody');
    tbody.innerHTML = '';
    if (res.linhas.length === 0) {
        tbody.innerHTML = `<tr><td colspan="${res.colunas.length + 1}" class="tabela-vazia">NENHUM RESULTADO</td></tr>`;
    } else {
        res.linhas.forEach(linha => {
            const tr = document.createElement('tr');
            if (linha._divergente) tr.classList.add('divergente');
            const tdS = document.createElement('td');
            tdS.innerHTML = `<span class="badge-status ${linha._divergente ? 'divergente' : 'match'}">${linha._divergente ? 'DIVERGENTE' : 'MATCH'}</span>`;
            tr.appendChild(tdS);
            res.colunas.forEach(col => { const td = document.createElement('td'); td.textContent = linha[col] || ''; tr.appendChild(td); });
            tbody.appendChild(tr);
        });
    }
    document.getElementById('pagInfo').textContent = `${res.total.toLocaleString()} RESULTADOS`;
    document.getElementById('pagNumero').textContent = `${res.pagina} / ${res.total_paginas}`;
}

function proximaPagina() { if (estado.paginaAtual < estado.totalPaginas) { estado.paginaAtual++; carregarPagina(); } }
function paginaAnterior() { if (estado.paginaAtual > 1) { estado.paginaAtual--; carregarPagina(); } }
function irPagina(d) { if (d === 1) estado.paginaAtual = 1; else if (d === -1) estado.paginaAtual = estado.totalPaginas; carregarPagina(); }
function mudarFiltro(f, btn) { estado.filtroAtual = f; estado.paginaAtual = 1; document.querySelectorAll('.filtro-tab').forEach(t => t.classList.remove('ativo')); btn.classList.add('ativo'); carregarPagina(); }

// ──────────────────────────────────────────────
// EXPORTAÇÃO
// ──────────────────────────────────────────────
function abrirExportacao() { document.getElementById('modalExportar').classList.remove('hidden'); }
function fecharExportacao() { document.getElementById('modalExportar').classList.add('hidden'); }
async function executarExportacao() {
    if (!window.pywebview) return;
    const pasta = await pywebview.api.escolher_pasta_exportacao();
    if (!pasta) return;
    adicionarLog('info', 'GERANDO ARQUIVO DE EXPORTAÇÃO...');
    fecharExportacao();
    const res = await pywebview.api.exportar(pasta, document.getElementById('exportFormato').value, document.getElementById('exportFiltro').value);
    if (res.sucesso) { adicionarLog('ok', `EXPORTADO: ${res.caminho}`); } else { adicionarLog('err', `ERRO EXPORTAR: ${res.erro}`); }
}

// ──────────────────────────────────────────────
// TERMINAL LOGS
// ──────────────────────────────────────────────
function adicionarLog(tipo, mensagem) {
    const logBox = document.getElementById('logBox');
    const agora = new Date();
    const ts = `[${String(agora.getHours()).padStart(2,'0')}:${String(agora.getMinutes()).padStart(2,'0')}:${String(agora.getSeconds()).padStart(2,'0')}]`;
    
    const linha = document.createElement('div');
    linha.className = 'log-linha fade-in';
    
    let prefixo = "> ";
    if (tipo === 'err') prefixo = "[!] ERROR: ";
    if (tipo === 'ok') prefixo = "[+] SUCCESS: ";
    if (tipo === 'info') prefixo = "[i] INFO: ";
    if (tipo === 'warn') prefixo = "[*] WARNING: ";

    linha.innerHTML = `<span class="log-ts">${ts}</span> <span class="log-${tipo}">${prefixo}${mensagem.toUpperCase()}</span>`;
    logBox.appendChild(linha);
    logBox.scrollTop = logBox.scrollHeight;
}

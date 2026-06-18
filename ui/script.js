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
// INICIALIZAÇÃO
// ──────────────────────────────────────────────
window.addEventListener('pywebviewready', function () {
    console.log('PyWebView carregado com sucesso.');
    adicionarLog('info', 'Pronto. Selecione as duas planilhas para começar.');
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

    // Verificar se é xlsx ou csv
    const extensao = arquivo.name.split('.').pop().toLowerCase();
    if (extensao !== 'xlsx' && extensao !== 'csv') {
        adicionarLog('err', `Formato não suportado: .${extensao}. Use .xlsx ou .csv`);
        return;
    }

    adicionarLog('info', `Processando ${arquivo.name}...`);

    // Tentar obter o caminho (algumas engines de webview permitem)
    // Se não tiver, vamos ler os bytes e enviar
    if (arquivo.path) {
        await carregarArquivoPorCaminho(lado, arquivo.path);
    } else {
        // Fallback: ler bytes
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

    adicionarLog('info', `Carregando ${lado === 'A' ? 'Planilha A' : 'Planilha B'}...`);

    const resultado = await pywebview.api.carregar_planilha(lado, caminho);
    processarResultadoCarga(lado, resultado, caminho);
}

async function carregarArquivoPorBytes(lado, bytes, nomeArquivo) {
    if (!window.pywebview) return;

    adicionarLog('info', `Carregando bytes de ${nomeArquivo}...`);
    
    // Precisamos de um método na API que aceite bytes
    const resultado = await pywebview.api.carregar_planilha_bytes(lado, bytes, nomeArquivo);
    processarResultadoCarga(lado, resultado, nomeArquivo);
}

function processarResultadoCarga(lado, resultado, identificador) {
    if (!resultado.sucesso) {
        adicionarLog('err', `Erro ao carregar: ${resultado.erro}`);
        return;
    }

    const dados = resultado.dados;
    const ref = lado === 'A' ? estado.planilhaA : estado.planilhaB;
    ref.caminho = resultado.caminho_salvo || identificador;
    ref.colunas = dados.colunas;
    ref.info = dados;

    // Atualizar UI
    const painel = document.getElementById(`painel${lado}`);
    painel.classList.add('carregado');

    // Mudar texto da drop zone
    const dropZone = document.getElementById(`dropZone${lado}`);
    dropZone.querySelector('.texto-principal').textContent = "Alterar arquivo selecionado";

    // Nome do arquivo
    document.getElementById(`nomeArquivo${lado}`).textContent = dados.arquivo;
    document.getElementById(`meta${lado}`).textContent =
        `${dados.total_linhas.toLocaleString()} linhas · ${dados.colunas.length} colunas`;

    const infoEl = document.getElementById(`info${lado}`);
    infoEl.classList.add('visivel');

    // Preencher selects de colunas
    preencherSelect(`selectCod${lado}`, dados.colunas, '— selecione —');
    preencherSelect(`selectNome${lado}`, dados.colunas, '— opcional —');

    const colunasEl = document.getElementById(`colunas${lado}`);
    colunasEl.classList.add('visivel');

    adicionarLog('ok', `${dados.arquivo} carregado com sucesso.`);
}

async function selecionarArquivo(lado) {
    // Mantido para compatibilidade se algo chamar, mas agora usamos o input oculto ou drop
    document.getElementById(`fileInput${lado}`).click();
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

    // Validações
    if (!estado.planilhaA.caminho || !estado.planilhaB.caminho) {
        adicionarLog('err', 'Selecione ambas as planilhas antes de cruzar.');
        return;
    }

    const colCodA = document.getElementById('selectCodA').value;
    const colCodB = document.getElementById('selectCodB').value;

    if (!colCodA || !colCodB) {
        adicionarLog('err', 'Selecione a coluna de código em ambas as planilhas.');
        return;
    }

    const colNomeA = document.getElementById('selectNomeA').value;
    const colNomeB = document.getElementById('selectNomeB').value;

    const config = {
        planilha_a: {
            caminho: estado.planilhaA.caminho,
            col_codigo: colCodA,
            col_nome: colNomeA || '',
        },
        planilha_b: {
            caminho: estado.planilhaB.caminho,
            col_codigo: colCodB,
            col_nome: colNomeB || '',
        },
    };

    // UI: estado processando
    estado.processando = true;
    const btn = document.getElementById('btnCruzar');
    btn.disabled = true;
    btn.innerHTML = '<span class="spinner"></span> PROCESSANDO...';

    // Limpar logs
    document.getElementById('logBox').innerHTML = '';
    adicionarLog('info', 'Iniciando cruzamento...');

    // Esconder resultados anteriores
    document.getElementById('statsContainer').classList.remove('visivel');
    document.getElementById('resultadosContainer').classList.remove('visivel');

    // Dispara em background
    await pywebview.api.iniciar_cruzamento(config);

    // Inicia polling
    if (pollInterval) clearInterval(pollInterval);
    pollInterval = setInterval(pollUpdates, 400);
}

async function pollUpdates() {
    if (!window.pywebview) return;
    try {
        const updates = await pywebview.api.get_updates();

        if (updates.logs && updates.logs.length > 0) {
            updates.logs.forEach(log => adicionarLog(log.tipo, log.msg));
        }

        if (updates.is_done) {
            clearInterval(pollInterval);
            pollInterval = null;
            cruzamentoConcluido(updates.done_success, updates.done_msg);
        }
    } catch (e) {
        console.error('Erro no polling:', e);
    }
}

async function cruzamentoConcluido(sucesso, mensagem) {
    const btn = document.getElementById('btnCruzar');
    btn.disabled = false;
    btn.innerHTML = 'CRUZAR PLANILHAS';
    estado.processando = false;

    if (sucesso) {
        adicionarLog('ok', `=== ${mensagem} ===`);

        // Carregar stats
        const stats = await pywebview.api.obter_stats();
        if (stats) {
            document.getElementById('statTotalA').textContent = (stats.total_a || 0).toLocaleString();
            document.getElementById('statTotalB').textContent = (stats.total_b || 0).toLocaleString();
            document.getElementById('statMatches').textContent = (stats.matches || 0).toLocaleString();
            document.getElementById('statsContainer').classList.add('visivel');
        }

        // Carregar primeira página de resultados
        estado.paginaAtual = 1;
        estado.filtroAtual = 'todos';
        await carregarPagina();

        document.getElementById('resultadosContainer').classList.add('visivel');
    } else {
        adicionarLog('err', `=== Falha: ${mensagem} ===`);
        alert('Erro: ' + mensagem);
    }
}

// ──────────────────────────────────────────────
// RESULTADOS PAGINADOS
// ──────────────────────────────────────────────
async function carregarPagina() {
    if (!window.pywebview) return;

    const resultado = await pywebview.api.obter_pagina(
        estado.paginaAtual,
        estado.porPagina,
        estado.filtroAtual
    );

    if (!resultado || !resultado.colunas) return;

    estado.totalPaginas = resultado.total_paginas;

    // Construir header da tabela
    const thead = document.getElementById('tabelaHead');
    thead.innerHTML = '';
    const headerRow = document.createElement('tr');

    // Coluna de status
    const thStatus = document.createElement('th');
    thStatus.textContent = 'STATUS';
    headerRow.appendChild(thStatus);

    resultado.colunas.forEach(col => {
        const th = document.createElement('th');
        th.textContent = col;
        th.title = col;
        headerRow.appendChild(th);
    });
    thead.appendChild(headerRow);

    // Construir body
    const tbody = document.getElementById('tabelaBody');
    tbody.innerHTML = '';

    if (resultado.linhas.length === 0) {
        const tr = document.createElement('tr');
        const td = document.createElement('td');
        td.colSpan = resultado.colunas.length + 1;
        td.className = 'tabela-vazia';
        td.textContent = 'Nenhum resultado encontrado para este filtro.';
        tr.appendChild(td);
        tbody.appendChild(tr);
    } else {
        resultado.linhas.forEach(linha => {
            const tr = document.createElement('tr');
            if (linha._divergente) tr.classList.add('divergente');

            // Badge de status
            const tdStatus = document.createElement('td');
            const badge = document.createElement('span');
            badge.className = `badge-status ${linha._divergente ? 'divergente' : 'match'}`;
            badge.textContent = linha._divergente ? 'DIVERGENTE' : 'MATCH';
            tdStatus.appendChild(badge);
            tr.appendChild(tdStatus);

            resultado.colunas.forEach(col => {
                const td = document.createElement('td');
                td.textContent = linha[col] || '';
                td.title = linha[col] || '';
                tr.appendChild(td);
            });

            tbody.appendChild(tr);
        });
    }

    // Atualizar paginação
    document.getElementById('pagInfo').textContent =
        `${resultado.total.toLocaleString()} resultado(s)`;
    document.getElementById('pagNumero').textContent =
        `${resultado.pagina} / ${resultado.total_paginas}`;
}

function proximaPagina() {
    if (estado.paginaAtual < estado.totalPaginas) {
        estado.paginaAtual++;
        carregarPagina();
    }
}

function paginaAnterior() {
    if (estado.paginaAtual > 1) {
        estado.paginaAtual--;
        carregarPagina();
    }
}

function irPagina(destino) {
    if (destino === 1) {
        estado.paginaAtual = 1;
    } else if (destino === -1) {
        estado.paginaAtual = estado.totalPaginas;
    }
    carregarPagina();
}

// ──────────────────────────────────────────────
// FILTROS
// ──────────────────────────────────────────────
function mudarFiltro(filtro, btnElement) {
    estado.filtroAtual = filtro;
    estado.paginaAtual = 1;

    // Atualizar visual dos tabs
    document.querySelectorAll('.filtro-tab').forEach(t => t.classList.remove('ativo'));
    btnElement.classList.add('ativo');

    carregarPagina();
}

// ──────────────────────────────────────────────
// EXPORTAÇÃO
// ──────────────────────────────────────────────
function abrirExportacao() {
    document.getElementById('modalExportar').classList.remove('hidden');
}

function fecharExportacao() {
    document.getElementById('modalExportar').classList.add('hidden');
}

async function executarExportacao() {
    if (!window.pywebview) return;

    const formato = document.getElementById('exportFormato').value;
    const filtro = document.getElementById('exportFiltro').value;

    // Selecionar pasta de destino
    const pasta = await pywebview.api.escolher_pasta_exportacao();
    if (!pasta) return;

    adicionarLog('info', 'Exportando resultados...');
    fecharExportacao();

    const resultado = await pywebview.api.exportar(pasta, formato, filtro);

    if (resultado.sucesso) {
        adicionarLog('ok', `Exportado com sucesso: ${resultado.caminho}`);
        alert('Arquivo exportado:\n' + resultado.caminho);
    } else {
        adicionarLog('err', `Erro ao exportar: ${resultado.erro}`);
        alert('Erro: ' + resultado.erro);
    }
}

// ──────────────────────────────────────────────
// LOGS
// ──────────────────────────────────────────────
function adicionarLog(tipo, mensagem) {
    const logBox = document.getElementById('logBox');

    const agora = new Date();
    const h = String(agora.getHours()).padStart(2, '0');
    const m = String(agora.getMinutes()).padStart(2, '0');
    const s = String(agora.getSeconds()).padStart(2, '0');
    const timestamp = `[${h}:${m}:${s}]`;

    const linha = document.createElement('div');
    linha.className = 'log-linha fade-in';

    const spanTs = document.createElement('span');
    spanTs.className = 'log-ts';
    spanTs.innerText = timestamp;

    const spanMsg = document.createElement('span');
    spanMsg.className = `log-${tipo}`;
    spanMsg.innerText = mensagem;

    linha.appendChild(spanTs);
    linha.appendChild(spanMsg);

    logBox.appendChild(linha);
    logBox.scrollTop = logBox.scrollHeight;
}

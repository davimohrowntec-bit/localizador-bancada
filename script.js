// ============================================================
// Chaves de armazenamento local (localStorage)
// ============================================================
const STORAGE_KEYS = {
    BOM: 'bancada_bom_items_v1',
    STOCK: 'bancada_stock_items_v1',
    SOLDERED: 'bancada_soldered_map_v1',
    META: 'bancada_meta_v1',
    THEME: 'bancada_theme_v1'
};

// Estado em memória da aplicação
let bomItems = [];       // Lista expandida (um item por Designator)
let stockItems = [];     // Todos os itens lidos de todas as abas do estoque
let solderedMap = {};    // { "C1": true, "R10": true }
let metaData = { bomName: '', stockName: '', lastUpdated: null };
let currentFilter = 'all';
let currentSelectedDesignator = null;

// ============================================================
// Inicialização
// ============================================================
window.addEventListener('DOMContentLoaded', () => {
    loadTheme();
    loadFromStorage();
    setupEventListeners();
    renderAll();
    document.getElementById('searchInput').focus();
});

function setupEventListeners() {
    const searchInput = document.getElementById('searchInput');
    searchInput.addEventListener('input', (e) => {
        handleSearch(e.target.value);
    });
    searchInput.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            handleSearch(searchInput.value, true);
        } else if (e.key === 'Escape') {
            clearSearch();
        }
    });
    // Atalho global "/" para focar rapidamente na busca da bancada
    document.addEventListener('keydown', (e) => {
        if (e.key === '/' && document.activeElement !== searchInput && !e.ctrlKey && !e.metaKey && !e.altKey) {
            e.preventDefault();
            searchInput.focus();
            searchInput.select();
        }
    });
}

// ============================================================
// Tema Claro / Escuro
// ============================================================
function loadTheme() {
    const saved = localStorage.getItem(STORAGE_KEYS.THEME);
    if (saved === 'light') {
        document.documentElement.classList.remove('dark');
    } else {
        document.documentElement.classList.add('dark');
    }
}

function toggleTheme() {
    const html = document.documentElement;
    if (html.classList.contains('dark')) {
        html.classList.remove('dark');
        localStorage.setItem(STORAGE_KEYS.THEME, 'light');
    } else {
        html.classList.add('dark');
        localStorage.setItem(STORAGE_KEYS.THEME, 'dark');
    }
}

function toggleUploadPanel() {
    const panel = document.getElementById('uploadPanel');
    panel.classList.toggle('hidden');
}

// ============================================================
// Notificação Toast
// ============================================================
let toastTimer = null;
function showToast(message, type = 'info') {
    const toast = document.getElementById('toast');
    const icon = document.getElementById('toastIcon');
    const msg = document.getElementById('toastMessage');

    icon.textContent = type === 'success' ? '✅' : type === 'error' ? '❌' : type === 'warn' ? '⚠️' : 'ℹ️';
    msg.textContent = message;

    toast.classList.remove('hidden');
    requestAnimationFrame(() => {
        toast.classList.remove('translate-y-4', 'opacity-0');
    });

    if (toastTimer) clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
        toast.classList.add('translate-y-4', 'opacity-0');
        setTimeout(() => toast.classList.add('hidden'), 300);
    }, 3500);
}

// ============================================================
// Persistência (localStorage)
// ============================================================
function loadFromStorage() {
    try {
        bomItems = JSON.parse(localStorage.getItem(STORAGE_KEYS.BOM) || '[]');
        stockItems = JSON.parse(localStorage.getItem(STORAGE_KEYS.STOCK) || '[]');
        solderedMap = JSON.parse(localStorage.getItem(STORAGE_KEYS.SOLDERED) || '{}');
        metaData = JSON.parse(localStorage.getItem(STORAGE_KEYS.META) || '{"bomName":"","stockName":"","lastUpdated":null}');
    } catch (err) {
        console.error('Erro ao ler localStorage:', err);
    }
}

function saveToStorage() {
    try {
        localStorage.setItem(STORAGE_KEYS.BOM, JSON.stringify(bomItems));
        localStorage.setItem(STORAGE_KEYS.STOCK, JSON.stringify(stockItems));
        localStorage.setItem(STORAGE_KEYS.SOLDERED, JSON.stringify(solderedMap));
        metaData.lastUpdated = new Date().toLocaleString('pt-BR');
        localStorage.setItem(STORAGE_KEYS.META, JSON.stringify(metaData));
    } catch (err) {
        showToast('Erro ao salvar no navegador (limite de espaço).', 'error');
    }
}

function clearAllData() {
    bomItems = [];
    stockItems = [];
    solderedMap = {};
    metaData = { bomName: '', stockName: '', lastUpdated: null };
    currentSelectedDesignator = null;
    Object.values(STORAGE_KEYS).forEach(k => {
        if (k !== STORAGE_KEYS.THEME) localStorage.removeItem(k);
    });
    document.getElementById('bomFileInput').value = '';
    document.getElementById('stockFileInput').value = '';
    clearSearch();
    renderAll();
    showToast('Todos os dados locais foram limpos.', 'info');
}

// ============================================================
// Leitura da Planilha BOM (.xlsx)
// ============================================================
function handleBOMUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];
            const rows = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

            const expanded = [];
            rows.forEach(row => {
                // Busca flexível das colunas (case-insensitive)
                const getCol = (names) => {
                    const key = Object.keys(row).find(k => names.includes(k.trim().toLowerCase()));
                    return key ? String(row[key]).trim() : '';
                };

                const comment = getCol(['comment', 'part number', 'partnumber', 'pn', 'valor', 'value']);
                const description = getCol(['description', 'descrição', 'descricao', 'desc']);
                const designatorRaw = getCol(['designator', 'designators', 'ref', 'referência', 'referencia']);
                const footprint = getCol(['footprint', 'package', 'encapsulamento']);
                const quantity = getCol(['quantity', 'qty', 'qtd', 'quantidade']);

                if (!designatorRaw) return;

                // Expande designators separados por vírgula (ex: "C1, C2" -> ["C1", "C2"])
                const list = designatorRaw.split(',').map(d => d.trim()).filter(Boolean);
                list.forEach(des => {
                    expanded.push({
                        designator: des,
                        comment: comment,
                        description: description,
                        footprint: footprint,
                        quantity: quantity
                    });
                });
            });

            if (expanded.length === 0) {
                showToast('Nenhum designator encontrado na planilha BOM.', 'warn');
                return;
            }

            bomItems = expanded;
            metaData.bomName = file.name;
            saveToStorage();
            renderAll();
            showToast(`BOM carregada: ${bomItems.length} designators encontrados!`, 'success');
        } catch (err) {
            console.error(err);
            showToast('Erro ao processar a planilha BOM.', 'error');
        }
    };
    reader.readAsArrayBuffer(file);
}

// ============================================================
// Leitura da Planilha de Estoque (.xlsx - Todas as Abas)
// Ignora cabeçalhos repetidos e suporta coluna C em branco
// ============================================================
function handleStockUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const parsedItems = [];

            workbook.SheetNames.forEach(sheetName => {
                const worksheet = workbook.Sheets[sheetName];
                const matrix = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
                if (!matrix || matrix.length === 0) return;

                // Mapeamento dinâmico das colunas caso a planilha tenha coluna A vazia ou deslocada
                // Padrão esperado: C(2)=Descrição, D(3)=Quant., E(4)=Nomus, F(5)=Fornecedor, G(6)=Link, H(7)=Estoque, I(8)=Obs
                let colDesc = 2, colQty = 3, colNomus = 4, colForn = 5, colLink = 6, colEst = 7, colObs = 8;

                for (let r = 0; r < Math.min(15, matrix.length); r++) {
                    const row = matrix[r];
                    if (!row) continue;
                    const lower = row.map(v => String(v ?? '').trim().toLowerCase());
                    const idxNomus = lower.findIndex(v => v.includes('nomus'));
                    const idxEst = lower.findIndex(v => v.includes('estoque'));
                    if (idxNomus !== -1 && idxEst !== -1) {
                        colNomus = idxNomus;
                        colEst = idxEst;
                        const idxQty = lower.findIndex(v => v.includes('quant'));
                        const idxForn = lower.findIndex(v => v.includes('fornecedor'));
                        const idxLink = lower.findIndex(v => v.includes('link'));
                        const idxObs = lower.findIndex(v => v === 'obs' || v === 'osb' || v.includes('observ'));
                        const idxDesc = lower.findIndex(v => v.includes('descri'));

                        colQty = idxQty !== -1 ? idxQty : colNomus - 1;
                        colDesc = idxDesc !== -1 ? idxDesc : colQty - 1;
                        colForn = idxForn !== -1 ? idxForn : colNomus + 1;
                        colLink = idxLink !== -1 ? idxLink : colForn + 1;
                        colObs = idxObs !== -1 ? idxObs : colEst + 1;
                        break;
                    }
                }

                for (let r = 0; r < matrix.length; r++) {
                    const row = matrix[r];
                    if (!row || row.length < 3) continue;

                    const desc = String(row[colDesc] ?? '').trim();       // Coluna C
                    const qty = String(row[colQty] ?? '').trim();         // Coluna D
                    const codNomus = String(row[colNomus] ?? '').trim();  // Coluna E
                    const fornecedor = String(row[colForn] ?? '').trim(); // Coluna F
                    const link = String(row[colLink] ?? '').trim();       // Coluna G
                    const codEstoque = String(row[colEst] ?? '').trim();  // Coluna H
                    const obs = String(row[colObs] ?? '').trim();         // Coluna I

                    // Ignora linhas completamente vazias
                    if (!desc && !codEstoque && !codNomus) continue;

                    // Ignora cabeçalhos repetidos em qualquer linha (ex: 002_Cap linhas 4, 87, 109)
                    const rowJoined = `${desc} ${qty} ${codNomus} ${fornecedor} ${codEstoque}`.toLowerCase();
                    const isHeaderRow =
                        (rowJoined.includes('nomus') && (rowJoined.includes('estoque') || rowJoined.includes('fornecedor'))) ||
                        (rowJoined.includes('quant') && rowJoined.includes('código')) ||
                        (rowJoined.includes('quant.') && rowJoined.includes('codigo')) ||
                        (desc.toLowerCase() === 'descrição' || desc.toLowerCase() === 'descricao');
                    if (isHeaderRow) continue;

                    parsedItems.push({
                        sheet: sheetName,
                        rowNum: r + 1,
                        description: desc,
                        qty: qty,
                        codNomus: codNomus,
                        fornecedor: fornecedor,
                        link: link,
                        codEstoque: codEstoque,
                        obs: obs
                    });
                }
            });

            if (parsedItems.length === 0) {
                showToast('Nenhum item encontrado na planilha de estoque.', 'warn');
                return;
            }

            stockItems = parsedItems;
            metaData.stockName = file.name;
            saveToStorage();
            renderAll();
            showToast(`Estoque carregado: ${stockItems.length} itens de ${workbook.SheetNames.length} abas!`, 'success');
        } catch (err) {
            console.error(err);
            showToast('Erro ao processar a planilha de estoque.', 'error');
        }
    };
    reader.readAsArrayBuffer(file);
}

// ============================================================
// NOVO MOTOR DE BUSCA ABERTA (3 Níveis + Sinônimos PT/EN)
// ============================================================
const SYNONYM_MAP = {
    red: ['vermelho', 'vm'], vermelho: ['red'],
    green: ['verde', 'vd'], verde: ['green'],
    yellow: ['amarelo', 'am'], amarelo: ['yellow'],
    blue: ['azul', 'az'], azul: ['blue'],
    white: ['branco', 'br'], branco: ['white'],
    cap: ['capacitor', 'eletrolitico', 'ceramico'], capacitor: ['cap'],
    res: ['resistor'], resistor: ['res'],
    ind: ['indutor', 'bobina'], indutor: ['ind']
};

const STOP_WORDS = new Set(['de', 'da', 'do', 'para', 'com', 'sem', 'the', 'and', 'or', 'for', 'smd', 'chip']);

function stripAccents(str) {
    return String(str || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

function normalizeClean(str) {
    return stripAccents(str).replace(/[\s\-_.,/\\:;()\[\]]/g, '');
}

function tokenizeWithSynonyms(text) {
    const rawTokens = stripAccents(text)
        .split(/[^a-z0-9]+/)
        .filter(t => t.length >= 2 && !STOP_WORDS.has(t));
    const expanded = new Set(rawTokens);
    rawTokens.forEach(t => {
        if (SYNONYM_MAP[t]) {
            SYNONYM_MAP[t].forEach(syn => expanded.add(syn));
        }
    });
    return Array.from(expanded);
}

function extractPartNumberTokens(text) {
    return String(text || '')
        .split(/[\s,;()\[\]]+/)
        .map(t => normalizeClean(t))
        .filter(t => t.length >= 5 && /[a-z]/.test(t) && /\d/.test(t));
}

function findStockMatches(bomComment, bomDescription = '') {
    if (stockItems.length === 0) return { best: null, matchType: 'none', score: 0, others: [] };

    const commentClean = normalizeClean(bomComment);
    const pnTokens = extractPartNumberTokens(bomDescription);
    const allTokens = tokenizeWithSynonyms(`${bomComment} ${bomDescription}`);

    const scored = [];

    stockItems.forEach(s => {
        const descAcc = stripAccents(s.description);
        const descClean = normalizeClean(s.description);
        const linkClean = normalizeClean(s.link);
        const nomusClean = normalizeClean(s.codNomus);
        const estClean = normalizeClean(s.codEstoque);

        // Nível 1: Match Exato pelo Comment limpo (na Descrição, Link, Nomus ou Cód Estoque)
        if (commentClean.length >= 3 && (
            descClean.includes(commentClean) ||
            linkClean.includes(commentClean) ||
            (nomusClean && nomusClean === commentClean) ||
            (estClean && estClean === commentClean)
        )) {
            scored.push({ item: s, matchType: 'exact', score: 100 });
            return;
        }

        // Nível 2: Part Number extraído da Descrição da BOM presente no Estoque ou Link
        let pnHit = false;
        for (const pn of pnTokens) {
            if (descClean.includes(pn) || linkClean.includes(pn)) {
                pnHit = true;
                break;
            }
        }
        if (pnHit) {
            scored.push({ item: s, matchType: 'pn', score: 85 });
            return;
        }

        // Nível 3: Busca Aberta / Aproximada por tokens e sinônimos PT/EN
        if (allTokens.length > 0) {
            let hits = 0;
            const stockText = `${descAcc} ${stripAccents(s.obs)} ${stripAccents(s.sheet)}`;
            allTokens.forEach(tok => {
                if (stockText.includes(tok)) hits++;
            });
            if (hits > 0) {
                const pct = Math.min(79, Math.round((hits / Math.max(allTokens.length, 2)) * 100));
                if (pct >= 20 || hits >= 2) {
                    scored.push({ item: s, matchType: 'approx', score: pct });
                }
            }
        }
    });

    scored.sort((a, b) => b.score - a.score);
    const top = scored.slice(0, 6);

    if (top.length === 0) return { best: null, matchType: 'none', score: 0, others: [] };
    return {
        best: top[0].item,
        matchType: top[0].matchType,
        score: top[0].score,
        others: top.slice(1)
    };
}

// Mantém compatibilidade com funções que esperam { item, matchType }
function findStockMatch(comment, description = '') {
    const res = findStockMatches(comment, description);
    return { item: res.best, matchType: res.matchType, score: res.score };
}

// ============================================================
// Busca por Designator ou Part Number
// ============================================================
function handleSearch(query, forceSelectFirst = false) {
    const q = query.trim();
    const clearBtn = document.getElementById('clearSearchBtn');
    const quickMatchesEl = document.getElementById('quickMatches');

    if (q.length > 0) clearBtn.classList.remove('hidden');
    else clearBtn.classList.add('hidden');

    if (!q) {
        quickMatchesEl.innerHTML = '';
        currentSelectedDesignator = null;
        showEmptyCard();
        renderTable();
        return;
    }

    const qLower = q.toLowerCase();
    // Prioriza match exato de designator
    const exact = bomItems.find(b => b.designator.toLowerCase() === qLower);
    const matches = bomItems.filter(b =>
        b.designator.toLowerCase().includes(qLower) ||
        b.comment.toLowerCase().includes(qLower)
    );

    // Exibe botões de sugestão rápida (até 8)
    quickMatchesEl.innerHTML = matches.slice(0, 8).map(m => `
        <button onclick="selectDesignator('${escapeAttr(m.designator)}')"
            class="px-3 py-1 rounded-lg text-xs font-mono font-bold border transition
            ${currentSelectedDesignator === m.designator
                ? 'bg-emerald-500 text-white border-emerald-500'
                : 'bg-white dark:bg-slate-900 border-slate-300 dark:border-slate-700 hover:border-emerald-500'}">
            ${escapeHtml(m.designator)} <span class="font-sans font-normal opacity-75">(${escapeHtml(m.comment || '—')})</span>
        </button>
    `).join('');

    if (exact) {
        currentSelectedDesignator = exact.designator;
        showResultCard(exact);
    } else if (forceSelectFirst && matches.length > 0) {
        currentSelectedDesignator = matches[0].designator;
        showResultCard(matches[0]);
    } else if (matches.length === 1) {
        currentSelectedDesignator = matches[0].designator;
        showResultCard(matches[0]);
    } else {
        renderTable(qLower);
        return;
    }

    renderTable(qLower);
}

function selectDesignator(des) {
    const item = bomItems.find(b => b.designator === des);
    if (!item) return;
    currentSelectedDesignator = des;
    document.getElementById('searchInput').value = des;
    document.getElementById('clearSearchBtn').classList.remove('hidden');
    showResultCard(item);
    renderTable();
    window.scrollTo({ top: 0, behavior: 'smooth' });
}

function clearSearch() {
    const input = document.getElementById('searchInput');
    input.value = '';
    document.getElementById('clearSearchBtn').classList.add('hidden');
    document.getElementById('quickMatches').innerHTML = '';
    currentSelectedDesignator = null;
    showEmptyCard();
    renderTable();
    input.focus();
}

// ============================================================
// Exibição do Card de Resultado
// ============================================================
function showEmptyCard() {
    document.getElementById('emptyStateCard').classList.remove('hidden');
    document.getElementById('activeResultCard').classList.add('hidden');
    const warning = document.getElementById('noDataWarning');
    if (bomItems.length > 0 && stockItems.length > 0) {
        warning.classList.add('hidden');
    } else {
        warning.classList.remove('hidden');
    }
}

function showResultCard(bomItem) {
    document.getElementById('emptyStateCard').classList.add('hidden');
    const card = document.getElementById('activeResultCard');
    card.classList.remove('hidden');

    const matchRes = findStockMatches(bomItem.comment, bomItem.description);
    const stock = matchRes.best;
    const matchType = matchRes.matchType;
    const isSoldered = !!solderedMap[bomItem.designator];

    document.getElementById('resDesignator').textContent = bomItem.designator;
    document.getElementById('resComment').textContent = bomItem.comment || 'Sem Comment';
    document.getElementById('resFootprint').textContent = bomItem.footprint || '--';
    document.getElementById('resBomQty').textContent = bomItem.quantity || '1';
    document.getElementById('resBomDesc').textContent = bomItem.description || 'Sem descrição na BOM';

    const badge = document.getElementById('resMatchBadge');
    const stockCodeEl = document.getElementById('resStockCode');
    const nomusCodeEl = document.getElementById('resNomusCode');
    const obsBox = document.getElementById('resObsBox');
    const otherSec = document.getElementById('otherMatchesSection');
    const otherList = document.getElementById('otherMatchesList');

    if (stock) {
        if (stock.codEstoque) {
            stockCodeEl.textContent = stock.codEstoque;
            stockCodeEl.className = 'font-mono text-6xl sm:text-7xl lg:text-8xl font-extrabold text-emerald-600 dark:text-emerald-400 tracking-wider code-glow leading-none my-2 select-all';
        } else {
            stockCodeEl.textContent = `Sem código (${stock.sheet} • L${stock.rowNum || '?'})`;
            stockCodeEl.className = 'font-mono text-xl sm:text-2xl font-extrabold text-amber-500 my-4';
        }

        nomusCodeEl.textContent = stock.codNomus || 'NÃO CADASTRADO';
        document.getElementById('resStockQty').textContent = stock.qty || '0';
        document.getElementById('resCategory').textContent = stock.sheet ? `${stock.sheet} (L${stock.rowNum || '?'})` : '--';
        document.getElementById('resStockDesc').innerHTML = stock.link
            ? `${escapeHtml(stock.description || '--')} <a href="${escapeAttr(stock.link)}" target="_blank" rel="noopener" class="ml-2 text-xs text-blue-400 underline">Abrir Link</a>`
            : escapeHtml(stock.description || '--');

        if (matchType === 'exact') {
            badge.textContent = 'Match Exato';
            badge.className = 'px-3 py-1 rounded-full text-xs font-bold uppercase tracking-wider bg-emerald-500/15 text-emerald-600 dark:text-emerald-400 border border-emerald-500/30';
            card.className = card.className.replace(/border-\w+-500\/40/, 'border-emerald-500/40');
        } else if (matchType === 'pn') {
            badge.textContent = 'Match por PN/Descrição';
            badge.className = 'px-3 py-1 rounded-full text-xs font-bold uppercase tracking-wider bg-blue-500/15 text-blue-600 dark:text-blue-400 border border-blue-500/30';
            card.className = card.className.replace(/border-\w+-500\/40/, 'border-blue-500/40');
        } else {
            badge.textContent = `Sugestão Aproximada (${matchRes.score}%)`;
            badge.className = 'px-3 py-1 rounded-full text-xs font-bold uppercase tracking-wider bg-amber-500/15 text-amber-600 dark:text-amber-400 border border-amber-500/30';
            card.className = card.className.replace(/border-\w+-500\/40/, 'border-amber-500/40');
        }

        if (stock.obs) {
            obsBox.classList.remove('hidden');
            document.getElementById('resObs').textContent = stock.obs;
        } else {
            obsBox.classList.add('hidden');
        }

        // Outras opções / sugestões parecidas
        if (matchRes.others && matchRes.others.length > 0) {
            otherSec.classList.remove('hidden');
            otherList.innerHTML = matchRes.others.map(o => `
                <div class="p-2.5 rounded-xl bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 text-xs">
                    <div class="flex items-center justify-between gap-2 mb-1">
                        <span class="font-mono font-extrabold text-emerald-500">${escapeHtml(o.item.codEstoque || 'Sem cód.')}</span>
                        <span class="text-[10px] font-mono text-slate-400">${escapeHtml(o.item.sheet)} • ${o.score}%</span>
                    </div>
                    <p class="font-mono text-[11px] text-slate-300 truncate">${escapeHtml(o.item.codNomus || 'Sem Nomus')}</p>
                    <p class="text-[11px] text-slate-500 dark:text-slate-400 truncate mt-0.5">${escapeHtml(o.item.description)}</p>
                </div>
            `).join('');
        } else {
            otherSec.classList.add('hidden');
        }
    } else {
        stockCodeEl.textContent = 'NÃO ENCONTRADO';
        stockCodeEl.className = 'font-mono text-3xl sm:text-4xl font-extrabold text-rose-500 my-4';
        nomusCodeEl.textContent = '—';
        document.getElementById('resStockQty').textContent = '0';
        document.getElementById('resCategory').textContent = '—';
        document.getElementById('resStockDesc').textContent = 'Part Number não encontrado em nenhuma aba da planilha de estoque.';
        badge.textContent = 'Não encontrado no estoque';
        badge.className = 'px-3 py-1 rounded-full text-xs font-bold uppercase tracking-wider bg-rose-500/15 text-rose-600 dark:text-rose-400 border border-rose-500/30';
        card.className = card.className.replace(/border-\w+-500\/40/, 'border-rose-500/40');
        obsBox.classList.add('hidden');
        otherSec.classList.add('hidden');
    }

    updateSolderedButtonUI(isSoldered);
}

function updateSolderedButtonUI(isSoldered) {
    const btn = document.getElementById('toggleSolderedBtn');
    if (isSoldered) {
        btn.innerHTML = '✅ Soldado';
        btn.className = 'px-5 py-2.5 rounded-xl font-bold text-sm sm:text-base transition flex items-center gap-2 shadow-md bg-emerald-600 hover:bg-emerald-500 text-white';
    } else {
        btn.innerHTML = 'Marcar como Soldado';
        btn.className = 'px-5 py-2.5 rounded-xl font-bold text-sm sm:text-base transition flex items-center gap-2 shadow-md bg-slate-200 dark:bg-slate-700 hover:bg-emerald-600 hover:text-white text-slate-800 dark:text-slate-100';
    }
}

function toggleCurrentSoldered() {
    if (!currentSelectedDesignator) return;
    toggleSoldered(currentSelectedDesignator);
    updateSolderedButtonUI(!!solderedMap[currentSelectedDesignator]);
}

function toggleSoldered(designator) {
    if (solderedMap[designator]) {
        delete solderedMap[designator];
    } else {
        solderedMap[designator] = true;
    }
    localStorage.setItem(STORAGE_KEYS.SOLDERED, JSON.stringify(solderedMap));
    renderStats();
    renderTable();
}

// ============================================================
// Tabela e Filtros
// ============================================================
function setFilter(filter) {
    currentFilter = filter;
    document.querySelectorAll('.filter-btn').forEach(btn => {
        if (btn.dataset.filter === filter) {
            btn.className = 'filter-btn px-3 py-1.5 rounded-lg text-xs font-bold transition bg-slate-900 text-white dark:bg-white dark:text-slate-900';
        } else {
            btn.className = 'filter-btn px-3 py-1.5 rounded-lg text-xs font-bold transition bg-slate-100 dark:bg-slate-800 text-slate-600 dark:text-slate-300 hover:bg-slate-200 dark:hover:bg-slate-700';
        }
    });
    renderTable();
}

function renderAll() {
    updateMetaUI();
    renderStats();
    renderTable();
    if (currentSelectedDesignator) {
        const item = bomItems.find(b => b.designator === currentSelectedDesignator);
        if (item) showResultCard(item);
        else showEmptyCard();
    } else {
        showEmptyCard();
    }
}

function updateMetaUI() {
    const headerStatus = document.getElementById('headerStatus');
    const bomStatusText = document.getElementById('bomStatusText');
    const stockStatusText = document.getElementById('stockStatusText');
    const lastBar = document.getElementById('lastUpdatedBar');
    const lastText = document.getElementById('lastUpdatedText');
    const statsText = document.getElementById('statsSummaryText');

    if (bomItems.length > 0 || stockItems.length > 0) {
        headerStatus.textContent = `${bomItems.length} designators • ${stockItems.length} itens no estoque`;
        lastBar.classList.remove('hidden');
        lastText.textContent = `Última atualização: ${metaData.lastUpdated || 'Agora'}`;
        statsText.textContent = `${bomItems.length} BOM | ${stockItems.length} Estoque`;
    } else {
        headerStatus.textContent = 'Nenhum arquivo carregado';
        lastBar.classList.add('hidden');
    }

    bomStatusText.textContent = metaData.bomName
        ? `✅ ${metaData.bomName} (${bomItems.length} itens)`
        : 'Ex: Bill of Materials-50_030_XXXX AMP V3.xlsx';

    stockStatusText.textContent = metaData.stockName
        ? `✅ ${metaData.stockName} (${stockItems.length} itens)`
        : 'Ex: CONTROLE_COMPONENTES_ELETRÔNCA_ESTOQUE_OWNTEC_v13.xlsx';
}

function renderStats() {
    let soldered = 0;
    let missing = 0;
    bomItems.forEach(b => {
        if (solderedMap[b.designator]) soldered++;
        const { item } = findStockMatch(b.comment, b.description);
        if (!item) missing++;
    });
    document.getElementById('countTotal').textContent = bomItems.length;
    document.getElementById('countSoldered').textContent = soldered;
    document.getElementById('countMissing').textContent = missing;

    const pct = bomItems.length > 0 ? Math.round((soldered / bomItems.length) * 100) : 0;
    const fill = document.getElementById('progressBarFill');
    const text = document.getElementById('progressPercentText');
    if (fill) fill.style.width = `${pct}%`;
    if (text) text.textContent = `${pct}% (${soldered}/${bomItems.length})`;
}

function renderTable(searchFilter = null) {
    const tbody = document.getElementById('bomTableBody');
    if (bomItems.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="px-4 py-10 text-center text-slate-400">Nenhum dado carregado ainda. Faça upload das planilhas ou carregue os dados de exemplo.</td></tr>`;
        return;
    }

    const q = (searchFilter !== null ? searchFilter : document.getElementById('searchInput').value).trim().toLowerCase();

    const filtered = bomItems.filter(b => {
        const isSoldered = !!solderedMap[b.designator];
        const { item: stock } = findStockMatch(b.comment, b.description);

        if (currentFilter === 'pending' && isSoldered) return false;
        if (currentFilter === 'soldered' && !isSoldered) return false;
        if (currentFilter === 'missing' && !!stock) return false;

        if (q && currentSelectedDesignator !== q.toUpperCase()) {
            return b.designator.toLowerCase().includes(q) || b.comment.toLowerCase().includes(q) || b.description.toLowerCase().includes(q);
        }
        return true;
    });

    if (filtered.length === 0) {
        tbody.innerHTML = `<tr><td colspan="7" class="px-4 py-8 text-center text-slate-400">Nenhum componente encontrado com o filtro atual.</td></tr>`;
        return;
    }

    tbody.innerHTML = filtered.map(b => {
        const isSoldered = !!solderedMap[b.designator];
        const { item: stock } = findStockMatch(b.comment, b.description);
        const isSelected = currentSelectedDesignator === b.designator;

        return `
            <tr class="hover:bg-slate-50 dark:hover:bg-slate-800/60 transition cursor-pointer ${isSelected ? 'bg-emerald-500/10 dark:bg-emerald-500/10' : ''} ${isSoldered ? 'opacity-65' : ''}"
                onclick="selectDesignator('${escapeAttr(b.designator)}')">
                <td class="px-4 py-3 whitespace-nowrap" onclick="event.stopPropagation(); toggleSoldered('${escapeAttr(b.designator)}')">
                    <button class="w-6 h-6 rounded-md border flex items-center justify-center transition
                        ${isSoldered
                            ? 'bg-emerald-500 border-emerald-500 text-white'
                            : 'border-slate-300 dark:border-slate-600 hover:border-emerald-500'}">
                        ${isSoldered ? '✓' : ''}
                    </button>
                </td>
                <td class="px-4 py-3 font-mono font-extrabold text-blue-600 dark:text-blue-400 whitespace-nowrap">${escapeHtml(b.designator)}</td>
                <td class="px-4 py-3 font-mono text-xs sm:text-sm text-slate-800 dark:text-slate-200">${escapeHtml(b.comment || '—')}</td>
                <td class="px-4 py-3 font-mono font-bold whitespace-nowrap">
                    ${stock && stock.codEstoque
                        ? `<span class="px-2 py-0.5 rounded bg-emerald-500/15 text-emerald-600 dark:text-emerald-400">${escapeHtml(stock.codEstoque)}</span>`
                        : `<span class="text-xs text-rose-500 font-sans font-semibold">Não enc.</span>`}
                </td>
                <td class="px-4 py-3 font-mono text-xs text-slate-600 dark:text-slate-300 whitespace-nowrap">${stock && stock.codNomus ? escapeHtml(stock.codNomus) : '—'}</td>
                <td class="px-4 py-3 font-mono text-right whitespace-nowrap">${stock ? escapeHtml(stock.qty || '0') : '0'}</td>
                <td class="px-4 py-3 text-right whitespace-nowrap">
                    <button class="px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-200 dark:bg-slate-800 hover:bg-emerald-600 hover:text-white transition">
                        Focar
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

// ============================================================
// Dados de Exemplo (AMP V3)
// ============================================================
function loadSampleData() {
    bomItems = [
        { designator: 'C1', comment: 'EEEFK1V221P', description: 'Capacitor Eletrolítico SMD 220uF 35V', footprint: 'CAP_ELEC_8x10', quantity: '1' },
        { designator: 'C1A', comment: 'GCM188R71H104KA57D', description: 'Capacitor Cerâmico SMD 100nF 50V X7R', footprint: '0603', quantity: '1' },
        { designator: 'C3', comment: 'CAP SMD 1206', description: 'Capacitor Cerâmico SMD 1206', footprint: '1206', quantity: '1' },
        { designator: 'C4', comment: 'UMK212B7103KGHT', description: 'Capacitor Cerâmico SMD 10nF 50V X7R', footprint: '0805', quantity: '1' }
    ];

    stockItems = [
        { sheet: '002_Cap', description: 'CAP ELETROLITICO SMD 220uF 35V EEEFK1V221P', qty: '45', codNomus: '54_002_0038', fornecedor: 'Mouser', link: '', codEstoque: '4A09', obs: '' },
        { sheet: '002_Cap', description: 'CAP CER SMD 0603 100nF 50V X7R GCM188R71H104KA57D', qty: '320', codNomus: '54_002_0104', fornecedor: 'DigiKey', link: '', codEstoque: '2B12', obs: '' },
        { sheet: '002_Cap', description: 'CAP CER SMD 0805 10nF 50V X7R UMK212B7103KGHT', qty: '150', codNomus: '54_002_0081', fornecedor: 'LCSC', link: '', codEstoque: '2C04', obs: 'Verificar lote na gaveta' }
    ];

    metaData.bomName = 'EXEMPLO_AMP_V3.xlsx';
    metaData.stockName = 'EXEMPLO_ESTOQUE_v13.xlsx';
    saveToStorage();
    renderAll();
    selectDesignator('C1');
    showToast('Dados de exemplo carregados! Faça upload dos seus .xlsx para ter 100% dos itens.', 'success');
}

// ============================================================
// Utilitários
// ============================================================
function copyText(elementId, label) {
    const text = document.getElementById(elementId).textContent.trim();
    if (!text || text === '—' || text === 'NÃO ENCONTRADO') return;

    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    try {
        document.execCommand('copy');
        showToast(`${label} copiado: ${text}`, 'success');
    } catch (err) {
        showToast('Não foi possível copiar.', 'error');
    }
    document.body.removeChild(textarea);
}

function escapeHtml(str) {
    return String(str || '').replace(/[&<>"']/g, m => ({
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[m]);
}

function escapeAttr(str) {
    return String(str || '').replace(/'/g, "\\'");
}
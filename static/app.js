'use strict';

const $ = (id) => document.getElementById(id);
const $$ = (selector, root = document) => [...root.querySelectorAll(selector)];
const REDUCED_MOTION = matchMedia('(prefers-reduced-motion: reduce)').matches;
const EASE = 'cubic-bezier(0.2, 0.8, 0.2, 1)';
const UNREACHABLE = 'Não foi possível falar com o DocManager. Ele ainda está aberto?';

const panel = $('panel');
const form = $('form');
const input = $('file-input');
const submit = $('submit');
const stage = $('stage');
const cards = $$('.card');

const CATEGORIES = [
    { id: 'organizar', name: 'Organizar' },
    { id: 'para', name: 'Para PDF' },
    { id: 'de', name: 'De PDF' },
    { id: 'otimizar', name: 'Otimizar' },
    { id: 'imagens', name: 'Imagens' },
    { id: 'editar', name: 'Editar' },
    { id: 'seguranca', name: 'Segurança' },
];
// Grupo de cada extensão, que define a cor do selo do arquivo
const GROUPS = {
    pdf: 'pdf', jpg: 'img', jpeg: 'img', png: 'img', webp: 'img', ico: 'img', bmp: 'img', gif: 'img', tif: 'img', tiff: 'img',
    docx: 'doc', doc: 'doc', odt: 'doc', rtf: 'doc', zip: 'doc', pptx: 'ppt', ppt: 'ppt', odp: 'ppt',
    xlsx: 'xls', xls: 'xls', ods: 'xls', csv: 'xls',
};

let tool = null;       // data-* do cartão da ferramenta aberta
let files = [];        // arquivos escolhidos, na ordem em que serão enviados
let result = null;     // arquivo gerado: {blob, name, message, signatureLost}
let view = 'empty';    // etapa do painel: empty, ready, working ou done
let busy = false;
let session = 0;       // muda a cada abertura ou fechamento do painel, para as tarefas antigas se encerrarem
let convertRequest = null;
let pageInfoRequest = 0;
let pageCount = null;
let pages = [];        // Organizar: {pagina, giro, src} na nova ordem
let dragged = null;    // índice do item sendo arrastado (arquivo ou página)
let openedFrom = null; // cartão que abriu o painel

const home = { category: 'all', query: '', files: [], only: false };

// --- Utilidades ---

const icon = (name) => `<svg class="ic" aria-hidden="true"><use href="#i-${name}"/></svg>`;
const escapeHtml = (text) => String(text).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const normalize = (text) => text.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
const panelOpen = () => !panel.hidden;
const fields = () => (tool ? tool.fields.split(' ') : []);
const organizing = () => fields().includes('organizer');
const previewing = () => fields().includes('preview');

function node(tag, className, text) {
    const element = document.createElement(tag);
    if (className) element.className = className;
    if (text !== undefined) element.textContent = text;
    return element;
}

function extensionOf(name) {
    const match = /\.([^.]+)$/.exec(name);
    return match ? match[1].toLowerCase() : '';
}

function extBadge(name) {
    const ext = extensionOf(name);
    const badge = node('span', 'ext hue', ext);
    badge.dataset.g = GROUPS[ext] || '';
    return badge;
}

function formatSize(bytes) {
    if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
    return `${(bytes / 1024 / 1024).toFixed(1).replace('.', ',')} MB`;
}

const totalSize = (list) => list.reduce((sum, file) => sum + file.size, 0);
const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;
const accepts = (card, name) => card.dataset.accept.split(',').some((ext) => name.toLowerCase().endsWith(ext));

function hueOf(category) {
    const tab = $$('.tab').find((t) => t.dataset.category === category) || $$('.tab')[0];
    return getComputedStyle(tab).getPropertyValue('--h').trim() || '280';
}

function setHue(hue) { document.documentElement.style.setProperty('--h', hue); }

function iconButton(name, label, disabled, onClick) {
    const button = node('button', 'mini');
    button.type = 'button';
    button.innerHTML = icon(name);
    button.setAttribute('aria-label', label);
    button.disabled = disabled;
    button.addEventListener('click', onClick);
    return button;
}

// Arrastar para reordenar (arquivos e páginas)
function sortable(element, index, onMove) {
    element.draggable = true;
    element.addEventListener('dragstart', (event) => {
        dragged = index;
        event.dataTransfer.effectAllowed = 'move';
        event.dataTransfer.setData('text/plain', '');  // o Firefox só começa o arraste com algum dado
        element.classList.add('drag');
    });
    element.addEventListener('dragend', () => {
        dragged = null;
        element.classList.remove('drag');
        $$('.over').forEach((other) => other.classList.remove('over'));
    });
    element.addEventListener('dragover', (event) => {
        if (dragged === null) return;
        event.preventDefault();
        element.classList.add('over');
    });
    element.addEventListener('dragleave', () => element.classList.remove('over'));
    element.addEventListener('drop', (event) => {
        if (dragged === null) return;
        event.preventDefault();
        event.stopPropagation();
        const from = dragged;
        dragged = null;
        element.classList.remove('over');
        if (from !== index) onMove(from, index);
    });
}

// --- Tema ---

function setTheme(theme) {
    if (theme) document.documentElement.setAttribute('data-theme', theme);
    else document.documentElement.removeAttribute('data-theme');
    const dark = (theme || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light')) === 'dark';
    $('theme').innerHTML = icon(dark ? 'sun' : 'moon');
    $('theme').dataset.dark = dark ? '1' : '';
}

$('theme').addEventListener('click', () => {
    const next = $('theme').dataset.dark ? 'light' : 'dark';
    try { localStorage.setItem('tema', next); } catch { /* sem localStorage, a escolha vale só até recarregar */ }
    setTheme(next);
});

// --- Página inicial: cartões, busca e abas ---

const tabs = $('tabs');

function buildTabs() {
    const definitions = [{ id: 'all', name: 'Tudo' }, ...CATEGORIES];
    tabs.insertAdjacentHTML('beforeend', definitions.map(({ id, name }) => {
        const count = id === 'all' ? cards.length : cards.filter((card) => card.dataset.cat === id).length;
        return `<button class="tab hue" role="tab" type="button" data-category="${id}" data-cat="${id}" aria-selected="${id === home.category}"><i></i>${name}<small>${count}</small></button>`;
    }).join(''));
}

function placeIndicator(scroll) {
    const selected = $$('.tab', tabs).find((tab) => tab.getAttribute('aria-selected') === 'true');
    if (!selected) return;
    $('ind').style.setProperty('--x', `${selected.offsetLeft}px`);
    $('ind').style.setProperty('--w', `${selected.offsetWidth}px`);
    if (scroll) tabs.scrollTo({ left: selected.offsetLeft - (tabs.clientWidth - selected.offsetWidth) / 2, behavior: REDUCED_MOTION ? 'auto' : 'smooth' });
}

function setCategory(category) {
    if (home.query) { home.query = ''; $('search').value = ''; }
    home.category = category;
    $$('.tab', tabs).forEach((tab) => tab.setAttribute('aria-selected', String(tab.dataset.category === category)));
    placeIndicator(true);
    setHue(hueOf(category));
    applyFilter();
}

const matches = (card) => home.files.length > 0 && home.files.every((file) => accepts(card, file.name));

// Anima a mudança de lugar dos cartões (técnica FLIP: mede antes, muda, anima da posição antiga)
function animateGrid(change) {
    const first = new Map();
    cards.forEach((card) => { if (!card.hidden) first.set(card, card.getBoundingClientRect()); });
    change();
    if (REDUCED_MOTION) return;
    cards.forEach((card, i) => {
        if (card.hidden) return;
        const box = card.getBoundingClientRect();
        const before = first.get(card);
        if (before) {
            const dx = before.left - box.left;
            const dy = before.top - box.top;
            if (dx || dy) card.animate([{ transform: `translate(${dx}px, ${dy}px)` }, { transform: 'none' }], { duration: 520, easing: EASE });
        } else {
            card.animate([{ opacity: 0, transform: 'translateY(14px) scale(0.96)' }, { opacity: 1, transform: 'none' }],
                { duration: 420, delay: Math.min(i, 14) * 16, easing: EASE, fill: 'backwards' });
        }
    });
}

function applyFilter(animate = true) {
    const query = normalize(home.query.trim());
    let shown = 0;
    const change = () => {
        cards.forEach((card, i) => {
            const match = matches(card);
            const inCategory = query || home.category === 'all' || card.dataset.cat === home.category;
            const found = !query || normalize(`${card.dataset.title} ${card.querySelector('.c-desc').textContent} ${card.dataset.kw} ${card.querySelector('.c-cat').textContent}`).includes(query);
            const show = inCategory && found && (!home.only || !home.files.length || match);
            card.hidden = !show;
            card.classList.toggle('match', match);
            card.style.order = (match ? 0 : 1000) + i;  // os que combinam com o arquivo vêm primeiro
            if (show) shown++;
        });
    };
    if (animate) animateGrid(change); else change();
    $('grid').classList.toggle('filtering', home.files.length > 0);
    $('empty').hidden = shown > 0;
    tabs.classList.toggle('q', Boolean(query));
    renderMatchBar();
}

function renderMatchBar() {
    const bar = $('matchbar');
    const count = cards.filter(matches).length;
    bar.hidden = home.files.length === 0;
    if (bar.hidden) return;
    bar.innerHTML = count
        ? `<span>${icon('check')}<span><b>${count}</b> ${count === 1 ? 'ferramenta combina' : 'ferramentas combinam'} com seu arquivo</span></span>`
          + `<button class="mini-sw" type="button" data-act="only" aria-pressed="${home.only}">Mostrar só essas</button>`
        : '<span>Nenhuma ferramenta aceita esse tipo de arquivo.</span>';
}

function renderHomeDrop() {
    const drop = $('home-drop');
    if (!home.files.length) {
        drop.innerHTML = `<div class="dz-pane">
            <div class="dz-ic">${icon('upload')}</div>
            <div><h2>Solte seus arquivos aqui</h2><p>PDF, imagens, Word, Excel e PowerPoint</p></div>
            <button class="btn primary" type="button" data-act="pick">Escolher arquivos</button>
        </div>`;
        return;
    }
    const suggestions = cards.filter(matches).slice(0, 4);
    const types = [...new Set(home.files.map((file) => extensionOf(file.name).toUpperCase()))].join(', ');
    const pane = node('div', 'dz-pane');
    const title = node('div', 'dz-title', `${plural(home.files.length, 'arquivo pronto', 'arquivos prontos')}`);
    title.append(node('small', '', `${types} · ${formatSize(totalSize(home.files))}`));
    const chips = node('div', 'dz-files');
    for (const file of home.files) {
        const chip = node('span', 'fchip');
        const name = node('span', 'n', file.name);
        name.title = file.name;
        chip.append(extBadge(file.name), name, node('small', '', formatSize(file.size)));
        chips.append(chip);
    }
    pane.append(title, chips);
    if (suggestions.length) {
        pane.append(node('span', 'dz-label', 'Comece por uma destas'));
        const list = node('div', 'sugg');
        for (const card of suggestions) {
            const button = node('button', 'sbtn hue');
            button.type = 'button';
            button.dataset.cat = card.dataset.cat;
            button.dataset.open = card.dataset.action;
            button.innerHTML = icon(card.dataset.icon);
            button.append(card.dataset.title);
            list.append(button);
        }
        pane.append(list);
    } else {
        pane.append(node('p', '', 'Nenhuma ferramenta aceita essa combinação de arquivos.'));
    }
    const actions = node('div', 'dz-actions');
    const more = node('button', 'dz-more');
    more.type = 'button';
    more.dataset.act = 'add';
    more.innerHTML = `${icon('plus')}Adicionar mais`;
    const clear = node('button', 'textbtn', 'Limpar e escolher outros');
    clear.type = 'button';
    clear.dataset.act = 'clear';
    actions.append(more, clear);
    pane.append(actions);
    drop.replaceChildren(pane);
}

function setHomeFiles(list) {
    home.files = list;
    renderHomeDrop();
    applyFilter();
    if (!list.length) return;
    setTimeout(() => {  // leva os cartões que combinam para a vista, sem cobrir as abas
        const target = $('home-drop').getBoundingClientRect().bottom + scrollY - 150;
        if (!REDUCED_MOTION && scrollY < target - 40) scrollTo({ top: target, behavior: 'smooth' });
    }, 160);
}

cards.forEach((card, i) => {
    card.style.setProperty('--i', i);
    card.querySelector('.c-cat').textContent = CATEGORIES.find((c) => c.id === card.dataset.cat).name;
    card.addEventListener('click', () => openTool(card, home.files.filter((file) => accepts(card, file.name))));
});

$('grid').addEventListener('pointermove', (event) => {
    const card = event.target.closest('.card');
    if (!card) return;
    const box = card.getBoundingClientRect();
    card.style.setProperty('--mx', `${event.clientX - box.left}px`);
    card.style.setProperty('--my', `${event.clientY - box.top}px`);
});

tabs.addEventListener('click', (event) => {
    const tab = event.target.closest('.tab');
    if (tab) setCategory(tab.dataset.category);
});
tabs.addEventListener('keydown', (event) => {
    if (event.key !== 'ArrowRight' && event.key !== 'ArrowLeft') return;
    const all = $$('.tab', tabs);
    const current = all.findIndex((tab) => tab.getAttribute('aria-selected') === 'true');
    const next = all[(current + (event.key === 'ArrowRight' ? 1 : all.length - 1)) % all.length];
    next.focus();
    setCategory(next.dataset.category);
});

$('search').addEventListener('input', () => { home.query = $('search').value; applyFilter(); });
$('clear-search').addEventListener('click', () => { home.query = ''; $('search').value = ''; applyFilter(); });
$('brand').addEventListener('click', (event) => {
    event.preventDefault();
    if (panelOpen()) closeTool();
    scrollTo({ top: 0, behavior: REDUCED_MOTION ? 'auto' : 'smooth' });
});

$('home-drop').addEventListener('click', (event) => {
    const open = event.target.closest('[data-open]');
    if (open) {
        const card = cards.find((c) => c.dataset.action === open.dataset.open);
        openTool(card, home.files.filter((file) => accepts(card, file.name)));
        return;
    }
    const act = event.target.closest('[data-act]')?.dataset.act;
    if (act === 'pick') chooseHomeFiles(false);
    if (act === 'add') chooseHomeFiles(true);
    if (act === 'clear') setHomeFiles([]);
});
$('matchbar').addEventListener('click', (event) => {
    if (!event.target.closest('[data-act="only"]')) return;
    home.only = !home.only;
    applyFilter();
});

const homeInput = $('home-input');
let addToHome = false;
function chooseHomeFiles(add) {
    addToHome = add;
    homeInput.click();
}
homeInput.addEventListener('change', () => {
    const chosen = [...homeInput.files];
    homeInput.value = '';  // permite escolher o mesmo arquivo de novo
    if (chosen.length) setHomeFiles(addToHome ? [...home.files, ...chosen] : chosen);
});

// --- Painel de uma ferramenta ---

function clipFrom(box) {
    return `inset(${box.top}px ${innerWidth - box.right}px ${innerHeight - box.bottom}px ${box.left}px round 24px)`;
}

function acceptLabel() {
    return [...new Set(tool.accept.split(',').map((ext) => ext.replace('.', '').toUpperCase()))].join(', ');
}

function openTool(card, preset = []) {
    const wasOpen = panelOpen();
    session++;
    convertRequest?.abort();
    stopProgress();
    tool = card.dataset;
    openedFrom = card;
    files = [];
    result = null;
    pageCount = null;
    form.reset();
    syncSegments();  // o reset não dispara o change que atualiza os seletores
    $('background-color').hidden = true;  // nem o que esconde o seletor de cor
    $('dialog-title').textContent = tool.title;
    $('dialog-desc').textContent = card.querySelector('.c-desc').textContent;
    $('p-tile').innerHTML = icon(tool.icon);
    input.accept = tool.accept;
    input.multiple = 'multiple' in tool;
    $('empty-title').textContent = input.multiple ? 'Solte os arquivos aqui' : 'Solte o arquivo aqui';
    $('empty-sub').textContent = acceptLabel();
    $('pick').textContent = input.multiple ? 'Escolher arquivos' : 'Escolher arquivo';
    $('add-more').innerHTML = input.multiple ? `${icon('plus')}Adicionar` : 'Trocar arquivo';
    $('drop-tip').hidden = !input.multiple;

    // Mostra só os campos da ferramenta; campos escondidos ficam desativados e não são enviados
    const wanted = fields();
    let options = 0;
    $$('[data-field]').forEach((field) => {
        field.hidden = !wanted.includes(field.dataset.field);
        field.querySelectorAll('input, select').forEach((el) => { el.disabled = field.hidden; });
        if (!field.hidden && field.dataset.field !== 'estimate') options++;
    });
    $('no-options').hidden = options > 0;
    $('organizer-wrap').hidden = !organizing();
    $('order').disabled = !organizing();
    $('hint').textContent = tool.hint;
    $('hint').hidden = !tool.hint;

    setStatus('');
    setBusy(false);
    resetEditor();
    setHue(hueOf(tool.cat));
    document.documentElement.style.overflow = 'hidden';
    $('home').inert = true;
    panel.hidden = false;
    addFiles(preset, true);
    render();

    if (!wasOpen && !REDUCED_MOTION) {
        const box = card.getBoundingClientRect();
        const visible = box.bottom > 0 && box.top < innerHeight;
        panel.animate(visible
            ? [{ clipPath: clipFrom(box) }, { clipPath: 'inset(0px 0px 0px 0px round 0px)' }]
            : [{ opacity: 0, transform: 'translateY(24px)' }, { opacity: 1, transform: 'none' }], { duration: 620, easing: EASE });
        $$('.p-top > *, .p-body > *', panel).forEach((part, i) => part.animate(
            [{ opacity: 0, transform: 'translateY(14px)' }, { opacity: 1, transform: 'none' }],
            { duration: 480, delay: 180 + i * 60, easing: EASE, fill: 'backwards' }));
    }
    requestAnimationFrame(placeSegments);
    $('close').focus({ preventScroll: true });
}

function closeTool() {
    if (!panelOpen()) return;
    session++;
    convertRequest?.abort();
    stopProgress();
    scheduleEstimate(false);
    const card = openedFrom;
    const finish = () => {
        panel.hidden = true;
        document.documentElement.style.overflow = '';
        $('home').inert = false;
        if (card && !card.hidden) card.focus({ preventScroll: true });
    };
    setHue(hueOf(home.category));
    if (REDUCED_MOTION) { finish(); return; }
    const box = card && !card.hidden ? card.getBoundingClientRect() : null;
    const visible = box && box.bottom > 0 && box.top < innerHeight;
    const animation = panel.animate(visible
        ? [{ clipPath: 'inset(0px 0px 0px 0px round 0px)' }, { clipPath: clipFrom(box) }]
        : [{ opacity: 1 }, { opacity: 0, transform: 'translateY(20px)' }], { duration: 480, easing: EASE });
    animation.onfinish = finish;
}

$('close').addEventListener('click', closeTool);

// Etapas: escolher o arquivo, ajustar e receber o resultado
function setView(name) {
    view = name;
    stage.dataset.view = name;
    for (const id of ['empty', 'ready', 'working', 'done']) $(`view-${id}`).hidden = id !== name;
    const step = { empty: 0, ready: 1, working: 1, done: 2 }[name];
    $('steps').innerHTML = ['Arquivos', 'Ajustes', 'Resultado'].map((label, i) =>
        `${i ? `<li class="sline${i <= step ? ' on' : ''}" aria-hidden="true"></li>` : ''}`
        + `<li class="step${i === step ? ' on' : i < step ? ' done' : ''}"${i === step ? ' aria-current="step"' : ''}><b>${i < step ? '✓' : i + 1}</b>${label}</li>`).join('');
    refreshActions();
}

function refreshActions() {
    const done = view === 'done';
    $('opts').inert = busy || done;
    submit.hidden = done;
    $('download').hidden = !(done && result);
    $('again').hidden = !done;
    submit.disabled = busy || !files.length;
    submit.classList.toggle('busy', busy);
    submit.textContent = busy ? 'Processando…' : edits ? 'Gerar resultado' : (tool?.verb || tool?.title || '');
}

function setBusy(isBusy) {
    busy = isBusy;
    refreshActions();
}

function setStatus(message, kind) {
    const status = $('status');
    status.textContent = message;
    status.className = `status ${kind || ''}`;
    status.hidden = !message;
}

document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && panelOpen() && !$('signature-dialog').open) {
        closeTool();
        return;
    }
    const typing = /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);
    if (((event.key === 'k' || event.key === 'K') && (event.ctrlKey || event.metaKey)) || (event.key === '/' && !typing)) {
        event.preventDefault();
        if (panelOpen()) closeTool();
        $('search').focus();
        $('search').select();
        return;
    }
    if (event.key === 'Escape' && document.activeElement.id === 'search' && home.query) {
        home.query = '';
        $('search').value = '';
        applyFilter();
        return;
    }
    if (event.key === 'Enter' && document.activeElement.id === 'search') {
        const first = cards.filter((card) => !card.hidden).sort((a, b) => Number(a.style.order) - Number(b.style.order))[0];
        if (first) openTool(first, home.files.filter((file) => accepts(first, file.name)));
        return;
    }
    if (edits && panelOpen() && (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'z') {
        event.preventDefault();
        undo();
    }
});

// --- Controles segmentados (os <select> curtos viram botões; o <select> continua valendo no envio) ---

const segments = new Map();  // select -> {seg, note}

function shortLabel(option) {
    return option.dataset.short || option.text.split(':')[0];
}

function buildSegments() {
    for (const select of $$('select[data-seg]')) {
        const seg = node('div', 'seg');
        seg.setAttribute('role', 'group');
        seg.setAttribute('aria-label', select.closest('.field').querySelector('label').textContent);
        seg.append(node('span', 'thumb'));
        for (const option of select.options) {
            const button = node('button', '', shortLabel(option));
            button.type = 'button';
            button.dataset.value = option.value;
            button.addEventListener('click', () => {
                if (select.value === option.value) return;
                select.value = option.value;
                select.dispatchEvent(new Event('change', { bubbles: true }));  // as estimativas e o seletor de cor escutam o change
                syncSegment(select);
            });
            seg.append(button);
        }
        const note = node('p', 'seg-note');
        select.classList.add('seg-source');
        select.tabIndex = -1;
        select.setAttribute('aria-hidden', 'true');
        select.after(seg, note);
        segments.set(select, { seg, note });
        syncSegment(select);
    }
}

function syncSegment(select) {
    const { seg, note } = segments.get(select);
    $$('button', seg).forEach((button) => button.setAttribute('aria-pressed', String(button.dataset.value === select.value)));
    const option = select.selectedOptions[0];
    note.textContent = option && option.text !== shortLabel(option) ? option.text : '';
    note.hidden = !note.textContent;
    placeSegment(seg);
}

function placeSegment(seg) {
    const pressed = seg.querySelector('[aria-pressed="true"]');
    const thumb = seg.querySelector('.thumb');
    if (!pressed || !pressed.offsetWidth) return;  // escondido: é posicionado quando aparecer
    thumb.style.setProperty('--x', `${pressed.offsetLeft}px`);
    thumb.style.setProperty('--w', `${pressed.offsetWidth}px`);
}

const syncSegments = () => segments.forEach((_, select) => syncSegment(select));
const placeSegments = () => segments.forEach(({ seg }) => placeSegment(seg));

// "Outra cor…" mostra o seletor de cor do fundo
$('background').addEventListener('change', () => { $('background-color').hidden = $('background').value !== 'cor'; });
// Mudou alguma opção (e não o arquivo): recalcula a estimativa de tamanho
form.addEventListener('change', (event) => { if (event.target !== input) scheduleEstimate(); });

// --- Escolha de arquivos ---

function addFiles(chosen, silent = false) {
    if (busy || !chosen.length) return;
    const extensions = tool.accept.split(',');
    const accepted = [];
    const rejected = [];
    for (const file of chosen) {
        (extensions.some((ext) => file.name.toLowerCase().endsWith(ext)) ? accepted : rejected).push(file);
    }
    let problem = '';
    if (view === 'done') { result = null; files = []; }  // arquivo novo: o resultado anterior não vale mais
    if (input.multiple) {
        files = files.concat(accepted);
    } else if (accepted.length) {
        files = [accepted[0]];
        if (accepted.length > 1) problem = `Esta ferramenta usa um arquivo por vez. Fiquei com ${accepted[0].name}.`;
    }
    if (rejected.length) problem = `Tipo não aceito nesta ferramenta: ${rejected.map((f) => f.name).join(', ')}`;
    if (!silent) { setStatus(problem, 'error'); render(); }
}

input.addEventListener('change', () => {
    addFiles([...input.files]);
    input.value = '';  // permite escolher o mesmo arquivo de novo
});
$('pick').addEventListener('click', () => input.click());
$('add-more').addEventListener('click', () => input.click());
$('view-empty').addEventListener('click', (event) => { if (!event.target.closest('button')) input.click(); });

// Arquivos soltos em qualquer parte da página: na ferramenta aberta ou na página inicial
let dragDepth = 0;
const hasFiles = (event) => event.dataTransfer && [...event.dataTransfer.types].includes('Files');
window.addEventListener('dragenter', (event) => {
    if (!hasFiles(event)) return;
    dragDepth++;
    document.body.classList.add('dragging');
});
window.addEventListener('dragleave', (event) => {
    if (!hasFiles(event)) return;
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) document.body.classList.remove('dragging');
});
// Arquivo solto fora da área não deve abrir no navegador e tirar o usuário do app
window.addEventListener('dragover', (event) => event.preventDefault());
window.addEventListener('drop', (event) => {
    event.preventDefault();
    dragDepth = 0;
    document.body.classList.remove('dragging');
    if (!hasFiles(event)) return;
    const dropped = [...event.dataTransfer.files];
    if (!dropped.length) return;
    if (panelOpen()) addFiles(dropped); else setHomeFiles(dropped);
});

function render() {
    resetEditor();  // mudaram os arquivos: a prévia antiga não vale mais
    const list = $('file-list');
    list.replaceChildren(...files.map((file, i) => {
        const item = node('li', 'frow');
        if (input.multiple && files.length > 1) {
            sortable(item, i, moveFile);
            const grip = node('span', 'grip');
            grip.innerHTML = icon('grip');
            item.append(grip);
        }
        const info = node('span', 'fn');
        const name = node('b', '', file.name);
        name.title = file.name;
        info.append(name, node('small', '', formatSize(file.size)));
        item.append(extBadge(file.name), info);
        if (input.multiple) {
            item.append(
                iconButton('up', `Mover ${file.name} para cima`, i === 0, () => moveFile(i, i - 1)),
                iconButton('down', `Mover ${file.name} para baixo`, i === files.length - 1, () => moveFile(i, i + 1)),
            );
        }
        item.append(iconButton('x', `Remover ${file.name}`, false, () => { files.splice(i, 1); render(); }));
        return item;
    }));
    $('ready-title').textContent = plural(files.length, 'arquivo', 'arquivos');
    showSignatures(null);  // o resultado era de outro arquivo
    setView(files.length ? 'ready' : 'empty');
    showPageInfo();
    renderSummary();
    scheduleEstimate();
    loadMetadata();
}

function moveFile(from, to) {
    if (to < 0 || to >= files.length) return;
    const [file] = files.splice(from, 1);
    files.splice(to, 0, file);
    render();
}

function renderSummary() {
    $('sum-in').textContent = files.length ? `${plural(files.length, 'arquivo', 'arquivos')} · ${formatSize(totalSize(files))}` : 'Nenhum arquivo';
    $('sum-pages-row').hidden = pageCount === null;
    if (pageCount !== null) $('sum-pages').textContent = String(pageCount);
}

async function showPageInfo() {
    const info = $('page-info');
    const request = ++pageInfoRequest;  // ignora respostas de um arquivo que já foi trocado
    info.hidden = true;
    pageCount = null;
    pages = [];
    renderPages();
    if (files.length !== 1 || !files[0].name.toLowerCase().endsWith('.pdf')) return;
    const data = new FormData();
    data.append('file', files[0]);
    if (organizing()) {
        data.append('miniaturas', '1');
        info.textContent = 'Carregando as páginas…';
        info.hidden = false;
    }
    try {
        const response = await fetch('/pages', { method: 'POST', body: data });
        const body = await response.json();
        if (request !== pageInfoRequest) return;
        info.textContent = response.ok
            ? `Este PDF tem ${plural(body.paginas, 'página', 'páginas')}.`
            : body.erro;
        info.hidden = false;
        if (response.ok) {
            pageCount = body.paginas;
            renderSummary();
        }
        if (response.ok && body.miniaturas) {
            pages = body.miniaturas.map((src, i) => ({ pagina: i + 1, giro: 0, src }));
            renderPages();
        }
    } catch {
        // Sem a contagem de páginas a ferramenta continua funcionando
    }
}

// --- Organizar páginas ---

function renderPages() {
    $('organizer').replaceChildren(...pages.map((page, i) => {
        const card = node('figure', 'pg');
        sortable(card, i, movePage);
        const paper = node('div', 'paper');
        const image = node('img');
        image.src = page.src;
        image.alt = `Página ${page.pagina}`;
        image.style.transform = `rotate(${page.giro}deg)`;
        paper.append(image);
        const actions = node('div', 'acts');
        const name = `a página ${page.pagina}`;
        actions.append(
            iconButton('left', `Mover ${name} para trás`, i === 0, () => movePage(i, i - 1)),
            iconButton('rot-left', `Girar ${name} para a esquerda`, false, () => turnPage(i, -90)),
            iconButton('x', `Excluir ${name}`, false, () => { pages.splice(i, 1); renderPages(); }),
            iconButton('rotate', `Girar ${name} para a direita`, false, () => turnPage(i, 90)),
            iconButton('right', `Mover ${name} para a frente`, i === pages.length - 1, () => movePage(i, i + 1)),
        );
        card.append(paper, node('figcaption', '', `Página ${page.pagina}`), actions);
        return card;
    }));
}

function movePage(from, to) {
    if (to < 0 || to >= pages.length) return;
    const [page] = pages.splice(from, 1);
    pages.splice(to, 0, page);
    renderPages();
}

function turnPage(i, degrees) {
    pages[i].giro = (pages[i].giro + degrees + 360) % 360;
    renderPages();
}

// --- Andamento (o servidor não informa o progresso: a barra avança sozinha até quase o fim) ---

let progressTimer = null;
let progressFloor = 0;

function setProgress(value) {
    $('ring-fg').style.strokeDashoffset = String(100 - value);
    $('ring-pct').textContent = `${Math.round(value)}%`;
}

function startProgress(text) {
    stopProgress();
    progressFloor = 0;
    $('working-text').textContent = text;
    setProgress(0);
    setView('working');
    const started = performance.now();
    progressTimer = setInterval(() => {
        const seconds = (performance.now() - started) / 1000;
        setProgress(Math.max(progressFloor, 92 * (1 - Math.exp(-seconds / 6))));
    }, 120);
}

function stopProgress() {
    clearInterval(progressTimer);
    progressTimer = null;
}

async function finishProgress() {
    stopProgress();
    setProgress(100);
    await sleep(REDUCED_MOTION ? 0 : 350);
}

// Volta para a etapa de ajustes mostrando o que deu errado
function failProgress(message) {
    stopProgress();
    setView('ready');
    setStatus(message, 'error');
}

// --- Envio ---

form.addEventListener('submit', async (event) => {
    event.preventDefault();
    if (!files.length || busy) return;
    if (organizing()) {
        if (!pages.length) {
            setStatus('Espere as páginas carregarem, ou deixe ao menos uma página.', 'error');
            return;
        }
        $('order').value = JSON.stringify(pages.map(({ pagina, giro }) => ({ pagina, giro })));
    }
    if (tool.action === 'verify-signature') {
        await verifySignature();
        return;
    }
    if (previewing() && !edits) {
        await startEditor();
        return;
    }
    const data = formData();
    edits?.forEach((edit) => data.append('mascara', edit.mask, 'mascara.png'));  // na ordem dos arquivos

    const mine = session;
    convertRequest = new AbortController();
    setBusy(true);
    setStatus('');
    startProgress(`${tool.verb || tool.title}…`);
    try {
        const response = await fetch('/convert', { method: 'POST', body: data, signal: convertRequest.signal });
        if (!response.ok) {
            const message = await response.text();
            if (mine === session) failProgress(message);
            return;
        }
        const blob = await response.blob();
        if (mine !== session) return;  // o painel foi fechado ou trocado de ferramenta
        const message = response.headers.get('X-Mensagem');
        result = {
            blob,
            name: fileName(response),
            message: message ? decodeURIComponent(message) : '',
            signatureLost: response.headers.get('X-Assinatura') === 'perdida',
        };
        await finishProgress();
        if (mine === session) showDone();
    } catch (error) {
        if (mine === session && error.name !== 'AbortError') failProgress(UNREACHABLE);
    } finally {
        if (mine === session) setBusy(false);
    }
});

function showDone() {
    $('done-title').textContent = 'Pronto';
    $('done-text').textContent = result.message || 'O arquivo está pronto para baixar.';
    $('done-text').hidden = false;
    const before = totalSize(files);
    const saved = fields().includes('estimate') ? Math.round((1 - result.blob.size / before) * 100) : 0;
    $('done-save').textContent = `${formatSize(before)} → ${formatSize(result.blob.size)} · −${saved}%`;
    $('done-save').hidden = saved <= 0;

    const row = node('div', 'res');
    const info = node('span', 'fn');
    info.append(node('b', '', result.name), node('small', '', formatSize(result.blob.size)));
    const button = iconButton('download', `Baixar ${result.name}`, false, downloadResult);
    row.append(extBadge(result.name), info, button);
    $('results').replaceChildren(row);
    showSignatures(null);
    showNextSteps();
    setView('done');
}

// Continuar com o arquivo gerado em outra ferramenta, sem baixar e escolher de novo
function showNextSteps() {
    const list = $('next-list');
    list.replaceChildren();
    const preferred = ['compress-pdf', 'protect-pdf', 'watermark-pdf', 'number-pages', 'merge-pdf'];
    const options = extensionOf(result.name) === 'pdf'
        ? preferred.map((action) => cards.find((card) => card.dataset.action === action)).filter((card) => card.dataset.action !== tool.action).slice(0, 3)
        : [];
    $('next-steps').hidden = options.length === 0;
    for (const card of options) {
        const button = node('button', 'sbtn hue');
        button.type = 'button';
        button.dataset.cat = card.dataset.cat;
        button.innerHTML = icon(card.dataset.icon);
        button.append(card.dataset.title);
        button.addEventListener('click', () => openTool(card, [new File([result.blob], result.name, { type: result.blob.type })]));
        list.append(button);
    }
}

async function downloadResult() {
    if (!result) return;
    if (result.signatureLost && !(await confirmSignatureLoss())) {
        setStatus('Download cancelado. Nada foi salvo.', '');
        return;
    }
    download(result.blob, result.name);
    setStatus('Pronto! O arquivo foi baixado.', 'ok');
}

$('download').addEventListener('click', downloadResult);
$('again').addEventListener('click', () => {
    files = [];
    result = null;
    setStatus('');
    render();
});

// --- Validar assinatura (não devolve arquivo: mostra o resultado na própria tela) ---

async function verifySignature() {
    const data = new FormData();
    data.append('file', files[0]);
    if (form.elements.revocation.checked) data.append('revocation', '1');
    const mine = session;
    setBusy(true);
    setStatus('');
    showSignatures(null);
    startProgress('Lendo as assinaturas…');
    try {
        const response = await fetch('/signatures', { method: 'POST', body: data });
        if (!response.ok) {
            const message = await response.text();
            if (mine === session) failProgress(message);
            return;
        }
        const { assinaturas } = await response.json();
        await finishProgress();
        if (mine !== session) return;
        result = null;
        $('done-title').textContent = 'Validação concluída';
        $('done-text').textContent = '';
        $('done-text').hidden = true;
        $('done-save').hidden = true;
        $('results').replaceChildren();
        $('next-steps').hidden = true;
        showSignatures(assinaturas);
        setView('done');
    } catch {
        if (mine === session) failProgress(UNREACHABLE);
    } finally {
        if (mine === session) setBusy(false);
    }
}

const MARKS = new Map([[true, ['✓', 'mark-ok']], [false, ['✗', 'mark-problem']], [null, ['!', 'mark-note']]]);

// Só textContent: o nome e o resto saem de um certificado, que é entrada do usuário
function showSignatures(list) {
    const box = $('signatures');
    if (!list) {
        box.replaceChildren();
        return;
    }
    if (!list.length) {
        const none = document.createElement('p');
        none.textContent = 'Este PDF não tem assinatura digital.';
        box.replaceChildren(none);
        return;
    }
    box.replaceChildren(...list.map((signature, i) => {
        const card = document.createElement('section');
        card.className = `signature ${signature.veredito}`;
        const title = document.createElement('h4');
        title.textContent = list.length > 1 ? `Assinatura ${i + 1} de ${list.length}: ${signature.resumo}` : signature.resumo;
        card.append(title);
        if (signature.nome) {
            const signer = document.createElement('p');
            signer.className = 'signer';
            signer.textContent = `${signature.confirmado ? 'Assinado por' : 'Assinante informado (não confirmado):'} `
                + signature.nome + (signature.cpf ? ` · CPF ${signature.cpf}` : '');
            card.append(signer);
        }
        const rows = document.createElement('ul');
        rows.append(...signature.itens.map((item) => {
            const [symbol, kind] = MARKS.get(item.ok);
            const row = document.createElement('li');
            const mark = document.createElement('span');
            mark.className = kind;
            mark.setAttribute('aria-hidden', 'true');
            mark.textContent = symbol;
            const text = document.createElement('span');
            text.textContent = `${item.rotulo}: ${item.texto}`;
            row.append(mark, text);
            return row;
        }));
        card.append(rows);
        return card;
    }));
}

function formData() {
    const data = new FormData(form);
    data.append('action', tool.action);
    files.forEach((file) => data.append('file', file));
    return data;
}

// --- Estimativa de tamanho (ferramentas de compressão) ---

let estimateTimer = null;
let estimateRequest = null;  // AbortController da estimativa em andamento

function scheduleEstimate(active = panelOpen()) {
    clearTimeout(estimateTimer);
    estimateRequest?.abort();
    const box = $('estimate');
    if (!active || !tool || !fields().includes('estimate') || !files.length) {
        box.textContent = '';
        $('estimate-bar').style.width = '100%';
        return;
    }
    box.textContent = 'Calculando o tamanho final…';
    box.classList.add('calculating');
    estimateTimer = setTimeout(requestEstimate, 400);  // espera o usuário terminar de mexer nas opções
}

async function requestEstimate() {
    const box = $('estimate');
    const controller = new AbortController();
    estimateRequest = controller;
    try {
        const response = await fetch('/estimate', { method: 'POST', body: formData(), signal: controller.signal });
        if (!response.ok) {
            box.textContent = await response.text();  // ex.: PDF com senha, arquivo inválido
        } else {
            const { antes, depois } = await response.json();
            const percent = Math.round((1 - depois / antes) * 100);
            const change = percent > 0 ? `${percent}% menor` : `${-percent}% maior`;  // outro formato pode aumentar
            box.textContent = percent === 0
                ? `Tamanho estimado: ~${formatSize(antes)}. Com estas opções, o arquivo praticamente não diminui.`
                : `Tamanho estimado: ~${formatSize(depois)} (hoje ${formatSize(antes)}, ${change})`;
            $('estimate-bar').style.width = `${Math.min(100, Math.max(4, Math.round(depois / antes * 100)))}%`;
        }
        box.classList.remove('calculating');
    } catch (error) {
        if (error.name !== 'AbortError') box.textContent = '';
    }
}

// --- Editar metadados ---

let metadataRequest = 0;

// Mostra os campos do tipo de arquivo (pdf ou imagem); os outros ficam desativados e não são enviados
function showMetadataKind(kind, info = {}) {
    const strip = $('meta-strip').checked;
    document.querySelectorAll('.meta-grid').forEach((grid) => {
        grid.hidden = grid.dataset.kind !== kind;
        grid.querySelectorAll('input').forEach((el) => { el.disabled = grid.hidden || strip; });
    });
    const details = [info.camera && `Câmera: ${info.camera}`, info.localizacao && `Localização: ${info.localizacao}`].filter(Boolean);
    $('meta-info').textContent = details.join(' · ');
    $('meta-info').hidden = !details.length;
    $('meta-gps').hidden = !info.localizacao;
    $('meta-gps').querySelector('input').disabled = !info.localizacao || strip;
}

async function loadMetadata() {
    if (!fields().includes('metadata')) return;
    const request = ++metadataRequest;  // ignora a resposta de um arquivo que já foi trocado
    document.querySelectorAll('.meta-grid input').forEach((el) => { el.value = ''; });
    showMetadataKind(null);
    if (files.length !== 1) return;
    const data = new FormData();
    data.append('file', files[0]);
    try {
        const response = await fetch('/metadata', { method: 'POST', body: data });
        if (request !== metadataRequest) return;
        if (!response.ok) {
            setStatus(await response.text(), 'error');
            return;
        }
        const values = await response.json();
        for (const [name, value] of Object.entries(values)) {
            if (form.elements[name]) form.elements[name].value = value;
        }
        showMetadataKind(values.tipo, values);
    } catch {
        // sem os valores atuais, os campos ficam em branco e ainda dá para preenchê-los
    }
}

// "Remover todos" desativa os campos, que então não são enviados
$('meta-strip').addEventListener('change', () => {
    document.querySelectorAll('.meta-grid:not([hidden]) input, #meta-gps:not([hidden]) input')
        .forEach((el) => { el.disabled = $('meta-strip').checked; });
});

// --- Remover fundo: prévia editável ---

let edits = null;           // depois da prévia: [{file, mask: PNG da máscara, history: [máscaras anteriores]}]
let current = 0;            // imagem aberta no editor
let brushMode = 'restaurar';
let bitmap = null;          // imagem aberta, decodificada
let painting = null;        // último ponto do traço em andamento
const paint = $('paint');
const canvasStage = $('canvas-stage');

function resetEditor() {
    edits = null;
    $('editor').hidden = true;
    form.classList.remove('editing');
    selectMode('restaurar');
    $('view-final').setAttribute('aria-pressed', 'false');
    if (tool) refreshActions();
}

async function startEditor() {
    const mine = session;
    setBusy(true);
    startProgress(files.length > 1 ? `Removendo o fundo… (1 de ${files.length})` : 'Removendo o fundo…');
    try {
        const masks = [];
        for (const [i, file] of files.entries()) {
            if (files.length > 1) $('working-text').textContent = `Removendo o fundo… (${i + 1} de ${files.length})`;
            progressFloor = (i / files.length) * 92;
            const data = new FormData();
            data.append('action', tool.action);
            data.append('file', file);
            const response = await fetch('/background/mask', { method: 'POST', body: data });
            if (!response.ok) throw new Error(await response.text());
            masks.push({ file, mask: await response.blob(), history: [] });
            if (mine !== session) return;
        }
        edits = masks;
        await finishProgress();
        if (mine !== session) return;
        setView('ready');
        await openEditor(0);
    } catch (error) {
        if (mine === session) failProgress(error instanceof TypeError ? UNREACHABLE : error.message);
    } finally {
        if (mine === session) setBusy(false);
    }
}

async function openEditor(index) {
    current = index;
    form.classList.add('editing');
    $('editor').hidden = false;
    $('editor-nav').hidden = edits.length < 2;
    $('editor-count').textContent = `Imagem ${current + 1} de ${edits.length}`;
    $('prev').disabled = current === 0;
    $('next').disabled = current === edits.length - 1;
    $('editor-status').textContent = '';
    bitmap = await createImageBitmap(edits[current].file, { imageOrientation: 'from-image' });
    // Cabe na janela sem ampliar além do original; o canvas acompanha a densidade da tela
    const fit = Math.min(1, $('editor').clientWidth / bitmap.width, Math.max(240, window.innerHeight * 0.55) / bitmap.height);
    const width = Math.round(bitmap.width * fit);
    const height = Math.round(bitmap.height * fit);
    const dpr = window.devicePixelRatio || 1;
    for (const canvas of [$('preview'), paint]) {
        canvas.width = Math.round(width * dpr);
        canvas.height = Math.round(height * dpr);
        canvas.style.width = `${width}px`;
        canvas.style.height = `${height}px`;
    }
    canvasStage.style.width = `${width}px`;
    showBackground();
    await drawPreview();
}

async function drawPreview() {
    const edit = edits[current];
    const canvas = $('preview');
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    const { width, height } = canvas;
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(await createImageBitmap(edit.mask), 0, 0, width, height);
    const mask = ctx.getImageData(0, 0, width, height).data;
    ctx.clearRect(0, 0, width, height);
    ctx.drawImage(bitmap, 0, 0, width, height);
    const pixels = ctx.getImageData(0, 0, width, height);
    const data = pixels.data;
    const final = $('view-final').getAttribute('aria-pressed') === 'true';
    for (let i = 0; i < data.length; i += 4) {
        const removed = 1 - mask[i] / 255;
        if (final) {  // como vai ficar: o que saiu some
            data[i + 3] *= 1 - removed;
            continue;
        }
        // O que saiu continua bem visível (80% opaco), com um véu vermelho que o separa do que fica
        data[i] += (220 - data[i]) * removed * 0.4;
        data[i + 1] += (40 - data[i + 1]) * removed * 0.4;
        data[i + 2] += (40 - data[i + 2]) * removed * 0.4;
        data[i + 3] *= 1 - removed * 0.2;
    }
    ctx.putImageData(pixels, 0, 0);
    $('undo').disabled = !edit.history.length;
}

function showBackground() {
    const color = { branco: '#ffffff', preto: '#000000', cor: $('background-color').value }[$('background').value];
    canvasStage.style.background = color || '';  // sem cor: o xadrez de transparência do CSS
}

function selectMode(mode) {
    brushMode = mode;
    document.querySelectorAll('.segmented .mode').forEach((button) => {
        button.setAttribute('aria-pressed', String(button.dataset.mode === mode));
    });
}

function pointOf(event) {
    const box = paint.getBoundingClientRect();
    return { x: (event.clientX - box.left) * paint.width / box.width, y: (event.clientY - box.top) * paint.height / box.height };
}

function strokeTo(point) {
    const ctx = paint.getContext('2d');
    ctx.strokeStyle = brushMode === 'restaurar' ? '#1ec85a' : '#e63232';
    ctx.lineWidth = $('brush').value * (window.devicePixelRatio || 1);
    ctx.lineCap = ctx.lineJoin = 'round';
    ctx.beginPath();
    ctx.moveTo(painting.x, painting.y);
    ctx.lineTo(point.x, point.y);
    ctx.stroke();
    painting = point;
}

async function finishStroke() {
    if (!painting) return;
    painting = null;
    const edit = edits[current];
    const data = new FormData();
    data.append('action', tool.action);
    data.append('modo', brushMode);
    data.append('inteligente', $('smart').checked ? '1' : '0');
    data.append('file', edit.file);
    data.append('mascara', edit.mask, 'mascara.png');
    data.append('traco', await new Promise((resolve) => paint.toBlob(resolve, 'image/png')), 'traco.png');
    canvasStage.classList.add('working');
    $('editor-status').textContent = !$('smart').checked ? 'Aplicando o pincel…'
        : brushMode === 'restaurar' ? 'Restaurando a área marcada…' : 'Apagando a área marcada…';
    try {
        const response = await fetch('/background/refine', { method: 'POST', body: data });
        if (!response.ok) throw new Error(await response.text());
        edit.history.push(edit.mask);
        edit.mask = await response.blob();
        if (edits?.[current] === edit) await drawPreview();  // o usuário pode ter trocado de imagem
        $('editor-status').textContent = '';
    } catch (error) {
        $('editor-status').textContent = error instanceof TypeError ? 'Não foi possível falar com o DocManager.' : error.message;
    } finally {
        paint.getContext('2d').clearRect(0, 0, paint.width, paint.height);
        canvasStage.classList.remove('working');
    }
}

async function undo() {
    const edit = edits?.[current];
    if (!edit?.history.length || canvasStage.classList.contains('working')) return;
    edit.mask = edit.history.pop();
    await drawPreview();
}

paint.addEventListener('pointerdown', (event) => {
    if (canvasStage.classList.contains('working')) return;
    try { paint.setPointerCapture(event.pointerId); } catch { /* sem captura, o traço só para ao sair do canvas */ }
    painting = pointOf(event);
    strokeTo(painting);  // um clique sem arrastar também marca
});
paint.addEventListener('pointermove', (event) => { if (painting) strokeTo(pointOf(event)); });
paint.addEventListener('pointerup', finishStroke);
paint.addEventListener('pointercancel', () => {
    painting = null;
    paint.getContext('2d').clearRect(0, 0, paint.width, paint.height);
});
document.querySelectorAll('.segmented .mode').forEach((button) => button.addEventListener('click', () => selectMode(button.dataset.mode)));
$('undo').addEventListener('click', undo);
$('view-final').addEventListener('click', () => {
    const button = $('view-final');
    button.setAttribute('aria-pressed', String(button.getAttribute('aria-pressed') !== 'true'));
    drawPreview();
});
$('prev').addEventListener('click', () => openEditor(current - 1));
$('next').addEventListener('click', () => openEditor(current + 1));
$('back').addEventListener('click', () => { resetEditor(); setBusy(false); });
$('background').addEventListener('change', () => { if (edits) showBackground(); });
$('background-color').addEventListener('input', () => { if (edits) showBackground(); });

// --- Download ---

function fileName(response) {
    const header = response.headers.get('Content-Disposition') || '';
    const utf8 = header.match(/filename\*=UTF-8''([^;]+)/i);
    if (utf8) return decodeURIComponent(utf8[1]);
    const plain = header.match(/filename="?([^";]+)"?/i);
    return plain ? plain[1] : 'resultado';
}

function confirmSignatureLoss() {
    const question = $('signature-dialog');
    return new Promise((resolve) => {
        question.returnValue = '';  // o Esc fecha sem valor, e o diálogo guardaria a resposta da vez anterior
        question.addEventListener('close', () => resolve(question.returnValue === 'download'), { once: true });
        question.showModal();
    });
}

function download(blob, name) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 60_000);
}

// --- Início ---

buildTabs();
buildSegments();
setTheme(document.documentElement.getAttribute('data-theme'));
renderHomeDrop();
applyFilter(false);
requestAnimationFrame(() => placeIndicator(false));
addEventListener('resize', () => { placeIndicator(false); placeSegments(); });
if (document.fonts) document.fonts.ready.then(() => { placeIndicator(false); placeSegments(); });

/* Brick Check — controle de peças de conjuntos LEGO via API do Rebrickable.
 * Tudo roda no navegador; os dados ficam no localStorage. */
'use strict';

const API_BASE = 'https://rebrickable.com/api/v3/lego';
const STORE_KEYS = { sets: 'brickcheck.sets.v1', settings: 'brickcheck.settings.v1', builds: 'brickcheck.builds.v1' };
const EXCELJS_URL = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';

/* ============================== Utilidades ============================== */

const $ = (sel, el = document) => el.querySelector(sel);
const esc = (v) => String(v ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const collator = new Intl.Collator('pt-BR', { numeric: true, sensitivity: 'base' });
const norm = (s) => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();

function debounce(fn, ms) {
  let t;
  return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); };
}

function loadJSON(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch { return fallback; }
}

const state = {
  sets: loadJSON(STORE_KEYS.sets, []),
  settings: Object.assign({ apiKey: '' }, loadJSON(STORE_KEYS.settings, {})),
  /** Modelos de montagem por número de conjunto: { '31140-1': [{ id, name, need: { partKey: qtd }, unmatched: [] }] } */
  builds: loadJSON(STORE_KEYS.builds, {}),
  editor: null,
  manualKeys: new Set(), // chaves dos PDFs de manual salvos no IndexedDB
  manualCache: new Map(),
  view: { name: 'collection', uid: null },
  ui: { collFilter: 'all', collQuery: '', setTab: 'pieces', setQuery: '', missQuery: '', swapCross: false },
  inv: null,
  cmPiece: null, // peça anotada sendo editada (conjunto de outra marca)
  modal: null,
};

function save() {
  try {
    localStorage.setItem(STORE_KEYS.sets, JSON.stringify(state.sets));
    localStorage.setItem(STORE_KEYS.settings, JSON.stringify(state.settings));
    localStorage.setItem(STORE_KEYS.builds, JSON.stringify(state.builds));
  } catch {
    toast('Não foi possível salvar — o armazenamento do navegador está cheio?', 'error');
  }
  scheduleAutoBackup();
}

/* ============================== Ícones ============================== */

const ICONS = {
  plus: '<path d="M12 5v14M5 12h14"/>',
  minus: '<path d="M5 12h14"/>',
  check: '<path d="M20 6 9 17l-5-5"/>',
  lock: '<rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>',
  shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="m9 12 2 2 4-4"/>',
  x: '<path d="M18 6 6 18M6 6l12 12"/>',
  search: '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
  gear: '<path d="M12.22 2h-.44a2 2 0 0 0-2 2v.18a2 2 0 0 1-1 1.73l-.43.25a2 2 0 0 1-2 0l-.15-.08a2 2 0 0 0-2.73.73l-.22.38a2 2 0 0 0 .73 2.73l.15.1a2 2 0 0 1 1 1.72v.51a2 2 0 0 1-1 1.74l-.15.09a2 2 0 0 0-.73 2.73l.22.38a2 2 0 0 0 2.73.73l.15-.08a2 2 0 0 1 2 0l.43.25a2 2 0 0 1 1 1.73V20a2 2 0 0 0 2 2h.44a2 2 0 0 0 2-2v-.18a2 2 0 0 1 1-1.73l.43-.25a2 2 0 0 1 2 0l.15.08a2 2 0 0 0 2.73-.73l.22-.39a2 2 0 0 0-.73-2.73l-.15-.08a2 2 0 0 1-1-1.74v-.5a2 2 0 0 1 1-1.74l.15-.09a2 2 0 0 0 .73-2.73l-.22-.38a2 2 0 0 0-2.73-.73l-.15.08a2 2 0 0 1-2 0l-.43-.25a2 2 0 0 1-1-1.73V4a2 2 0 0 0-2-2z"/><circle cx="12" cy="12" r="3"/>',
  alert: '<path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3"/><path d="M12 9v4M12 17h.01"/>',
  blocks: '<rect width="7" height="7" x="14" y="3" rx="1"/><path d="M10 21V8a1 1 0 0 0-1-1H4a1 1 0 0 0-1 1v12a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-5a1 1 0 0 0-1-1H3"/>',
  arrowLeft: '<path d="m12 19-7-7 7-7M19 12H5"/>',
  file: '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4M10 9H8M16 13H8M16 17H8"/>',
  sheet: '<rect width="18" height="18" x="3" y="3" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/>',
  printer: '<path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><path d="M6 9V3a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v6"/><rect x="6" y="14" width="12" height="8" rx="1"/>',
  rotate: '<path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/>',
  listCheck: '<path d="M11 18H3M15 18l2 2 4-4M16 12H3M16 6H3"/>',
  copy: '<rect width="14" height="14" x="8" y="8" rx="2"/><path d="M4 16c-1.1 0-2-.9-2-2V4c0-1.1.9-2 2-2h10c1.1 0 2 .9 2 2"/>',
  trash: '<path d="M3 6h18M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2M10 11v6M14 11v6"/>',
  key: '<circle cx="7.5" cy="15.5" r="5.5"/><path d="m21 2-9.6 9.6M15.5 7.5l3 3L22 7l-3-3"/>',
  download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3"/>',
  upload: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M17 8l-5-5-5 5M12 3v12"/>',
  chevL: '<path d="m15 18-6-6 6-6"/>',
  chevR: '<path d="m9 18 6-6-6-6"/>',
  ext: '<path d="M15 3h6v6M10 14 21 3M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>',
  layers: '<path d="M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83Z"/><path d="m22 17.65-9.17 4.16a2 2 0 0 1-1.66 0L2 17.65M22 12.65l-9.17 4.16a2 2 0 0 1-1.66 0L2 12.65"/>',
  pencil: '<path d="M21.17 6.81a1 1 0 0 0-3.99-3.99L3.84 16.17a2 2 0 0 0-.5.83l-1.32 4.35a.5.5 0 0 0 .62.62l4.35-1.32a2 2 0 0 0 .83-.5zM15 5l4 4"/>',
  book: '<path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H19a1 1 0 0 1 1 1v18a1 1 0 0 1-1 1H6.5a1 1 0 0 1 0-5H20"/>',
  save: '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7M7 3v4a1 1 0 0 0 1 1h7"/>',
  shuffle: '<path d="m18 14 4 4-4 4M18 2l4 4-4 4"/><path d="M2 18h1.973a4 4 0 0 0 3.3-1.7l5.454-8.6a4 4 0 0 1 3.3-1.7H22M2 6h1.972a4 4 0 0 1 3.6 2.2M22 18h-6.041a4 4 0 0 1-3.3-1.8l-.359-.45"/>',
  arrowRight: '<path d="M5 12h14M12 5l7 7-7 7"/>',
  image: '<rect width="18" height="18" x="3" y="3" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21"/>',
  camera: '<path d="M14.5 4h-5L7 7H4a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-3l-2.5-3z"/><circle cx="12" cy="13" r="3"/>',
};
const icon = (name) => `<svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONS[name]}</svg>`;
const imgOrPh = (src, alt = '') => src
  ? `<img src="${esc(src)}" alt="${esc(alt)}" loading="lazy" referrerpolicy="no-referrer">`
  : `<div class="img-ph">${icon('image')}</div>`;

/* ============================== API Rebrickable ============================== */

class ApiError extends Error {
  constructor(msg, code) { super(msg); this.code = code; }
}

async function apiFetch(pathOrUrl, params = {}, keyOverride) {
  const key = keyOverride ?? state.settings.apiKey;
  if (!key) throw new ApiError('Configure sua chave da API do Rebrickable.', 'NO_KEY');
  const url = new URL(pathOrUrl.startsWith('http') ? pathOrUrl : API_BASE + pathOrUrl);
  for (const [k, v] of Object.entries(params)) url.searchParams.set(k, v);

  for (let attempt = 0; attempt < 4; attempt++) {
    let res;
    try {
      res = await fetch(url, { headers: { Authorization: `key ${key}`, Accept: 'application/json' } });
    } catch {
      throw new ApiError('Sem conexão com o Rebrickable. Verifique sua internet.', 'NETWORK');
    }
    if (res.status === 429) { await sleep(1200 * (attempt + 1)); continue; } // limite de requisições
    if (res.status === 401 || res.status === 403) throw new ApiError('Chave da API inválida. Confira nas configurações.', 'AUTH');
    if (res.status === 404) throw new ApiError('Conjunto não encontrado no Rebrickable.', 'NOT_FOUND');
    if (!res.ok) throw new ApiError(`Erro do Rebrickable (${res.status}).`, 'HTTP');
    return res.json();
  }
  throw new ApiError('Muitas requisições ao Rebrickable. Aguarde alguns segundos.', 'RATE');
}

/** Normaliza "76301" → "76301-1". */
function normalizeSetNum(q) {
  const t = q.trim();
  return /^\d+$/.test(t) ? `${t}-1` : t;
}

async function searchSets(q) {
  const query = q.trim();
  const results = [];
  const seen = new Set();
  if (/^\d{3,8}(-\d+)?$/.test(query)) {
    try {
      const exact = await apiFetch(`/sets/${encodeURIComponent(normalizeSetNum(query))}/`);
      results.push(exact); seen.add(exact.set_num);
    } catch (e) { if (e.code !== 'NOT_FOUND') throw e; }
  }
  const data = await apiFetch('/sets/', { search: query, page_size: 24 });
  for (const s of data.results) if (!seen.has(s.set_num)) { results.push(s); seen.add(s.set_num); }
  return results;
}

/** Busca todas as peças do conjunto (inclui peças das minifiguras), agrupando duplicadas. */
async function fetchSetParts(setNum) {
  const map = new Map();
  let url = `${API_BASE}/sets/${encodeURIComponent(setNum)}/parts/?page_size=1000&inc_minifig_parts=1`;
  while (url) {
    const data = await apiFetch(url);
    for (const r of data.results) {
      const key = `${r.part.part_num}|${r.color.id}|${r.is_spare ? 1 : 0}`;
      const prev = map.get(key);
      if (prev) { prev.qty += r.quantity; continue; }
      map.set(key, {
        key,
        partNum: r.part.part_num,
        name: r.part.name,
        img: r.part.part_img_url || '',
        url: r.part.part_url || '',
        colorId: r.color.id,
        colorName: r.color.name,
        rgb: r.color.rgb || 'cccccc',
        isTrans: !!r.color.is_trans,
        elementId: r.element_id || '',
        isSpare: !!r.is_spare,
        qty: r.quantity,
      });
    }
    url = data.next;
  }
  return [...map.values()]
    .map((p) => ({ ...p, have: p.qty }))
    .sort((a, b) => collator.compare(a.name, b.name) || collator.compare(a.colorName, b.colorName));
}

/* ============================== Modelo ============================== */

const findSet = (uid) => state.sets.find((s) => s.uid === uid);
const findPart = (s, key) => s?.parts.find((p) => p.key === key);
/* ----- Pacotes -----
 * Cada cópia física de um conjunto pertence a um "Pacote N" (s.pack). Um pacote reúne uma cópia de vários
 * conjuntos; números menores têm prioridade nas sugestões de troca de peças. */
const packLabel = (s) => (s.pack ? `Pacote ${s.pack}` : 'Sem pacote');
const displayName = (s) => `${s.name}${s.pack ? ` (Pacote ${s.pack})` : ''}${s.nickname ? ` · ${s.nickname}` : ''}`;
const packOrder = (s) => (s.pack ? s.pack : Infinity);

function setsByPack() {
  return [...state.sets].sort((a, b) => packOrder(a) - packOrder(b) || collator.compare(a.name, b.name) || collator.compare(a.setNum, b.setNum));
}

function sortedSets() {
  return [...state.sets].sort((a, b) =>
    collator.compare(a.name, b.name) || collator.compare(a.setNum, b.setNum) || packOrder(a) - packOrder(b) || collator.compare(a.nickname || '', b.nickname || ''));
}

function nextFreePack(setNum, taken = new Set()) {
  const used = new Set([...state.sets.filter((s) => s.setNum === setNum).map((s) => s.pack), ...taken]);
  let i = 1;
  while (used.has(i)) i++;
  return i;
}

/** Converte apelidos antigos "Pacote N" no campo pack e dá um pacote a quem não tem. */
function migratePacks() {
  let changed = false;
  for (const s of [...state.sets].sort((a, b) => (a.addedAt || 0) - (b.addedAt || 0))) {
    if ('pack' in s) continue;
    const m = /^pacote\s*(\d+)$/i.exec((s.nickname || '').trim());
    if (m) { s.pack = Number(m[1]); s.nickname = ''; }
    changed = true;
  }
  for (const s of [...state.sets].sort((a, b) => (a.addedAt || 0) - (b.addedAt || 0))) {
    if (s.pack === undefined) { s.pack = nextFreePack(s.setNum); changed = true; }
  }
  return changed;
}

/* ----- Modelos de montagem (ex.: Creator 3 em 1) -----
 * A caixa tem um inventário físico (p.have / p.qty). Cada modelo diz quantas de cada peça ele usa (need).
 * Sem modelo ativo, o "modelo" é a caixa completa: need = qty. Em um modelo, as peças reserva da mesma
 * peça/cor também contam como disponíveis (modelos alternativos costumam usar as reservas). */

const buildsOf = (setNum) => state.builds[setNum] || [];
const findBuild = (setNum, id) => buildsOf(setNum).find((b) => b.id === id) || null;
const activeBuild = (s) => (s.buildId ? findBuild(s.setNum, s.buildId) : null);
const buildLabel = (b) => (b ? b.name : 'Caixa completa');

function spareTwin(s, p) {
  if (p.isSpare) return null;
  return s.parts.find((x) => x.isSpare && x.partNum === p.partNum && x.colorId === p.colorId) || null;
}

/** Estado de uma linha considerando o modelo: quantas tenho, quantas o modelo precisa e o máximo possível. */
function rowState(s, p, b = activeBuild(s)) {
  if (!b || p.isSpare) return { have: p.have, need: p.qty, max: p.qty, pool: [p] };
  const t = spareTwin(s, p);
  const pool = t ? [p, t] : [p];
  return {
    have: pool.reduce((n, x) => n + x.have, 0),
    need: b.need[p.key] || 0,
    max: pool.reduce((n, x) => n + x.qty, 0),
    pool,
  };
}

function statsFor(s, b) {
  let total = 0, missing = 0, missingRows = 0, used = 0;
  for (const p of s.parts) {
    if (p.isSpare) continue;
    const r = rowState(s, p, b);
    if (!r.need) continue;
    used++;
    total += r.need;
    const m = Math.max(0, r.need - r.have);
    missing += m;
    if (m) missingRows++;
  }
  let pct = total ? Math.round(((total - missing) / total) * 100) : 100;
  if (missing > 0 && pct === 100) pct = 99;
  return { total, missing, pct, missingRows, used };
}

const setStats = (s) => statsFor(s, activeBuild(s));

/** Outros modelos (inclui a caixa completa) que dá pra montar com as peças atuais. */
function buildableAlternatives(s) {
  const current = s.buildId || null;
  const opts = [null, ...buildsOf(s.setNum)];
  return opts.filter((b) => (b ? b.id : null) !== current && statsFor(s, b).missing === 0 && (!b || !b.unmatched?.length));
}

function overallStats() {
  let total = 0, missing = 0, setsWithMissing = 0;
  for (const s of state.sets) {
    const st = setStats(s);
    total += st.total; missing += st.missing;
    if (st.missing) setsWithMissing++;
  }
  const missPct = total ? (missing / total) * 100 : 0;
  return { total, missing, setsWithMissing, missPct, completePct: 100 - missPct };
}

const fmtPct = (n) => n.toLocaleString('pt-BR', { maximumFractionDigits: 1 });

/** Adiciona um conjunto (ou mais cópias). Cada cópia vai para um pacote: o escolhido ou o próximo livre. */
async function addSet(setNum, nickname = '', copies = 1, pack = null) {
  const template = state.sets.find((s) => s.setNum === setNum);
  let info, parts;
  if (template) {
    info = { name: template.name, year: template.year, img: template.img, numParts: template.numParts, themeId: template.themeId };
    parts = template.parts;
    if (template.custom) { // outra marca: cada cópia começa completa, sem peças anotadas
      Object.assign(info, { custom: true, brand: template.brand, ref: template.ref });
      parts = [newOthers(template.numParts)];
    }
  } else {
    const s = await apiFetch(`/sets/${encodeURIComponent(setNum)}/`);
    parts = await fetchSetParts(setNum);
    info = { name: s.name, year: s.year, img: s.set_img_url || '', numParts: s.num_parts, themeId: s.theme_id };
  }

  const taken = new Set();
  const created = [];
  for (let c = 0; c < copies; c++) {
    const pk = c === 0 && pack ? pack : nextFreePack(setNum, taken);
    taken.add(pk);
    const entry = {
      uid: newId(), setNum, ...info, nickname, pack: pk, manualOk: {}, addedAt: Date.now() + c,
      parts: parts.map((p) => ({ ...p, have: p.qty })),
    };
    state.sets.push(entry);
    created.push(entry);
  }
  save();
  return created;
}

function changeCount(uid, key, op, boxMode = false) {
  const s = findSet(uid);
  const p = findPart(s, key);
  if (!p) return;
  const r = rowState(s, p, boxMode ? null : activeBuild(s));
  const inc = () => { const x = r.pool.find((y) => y.have < y.qty); if (x) { x.have++; return true; } return false; };
  if (op === 'inc') inc();
  else if (op === 'dec') { const x = [...r.pool].reverse().find((y) => y.have > 0); if (x) x.have--; }
  else if (op === 'full') { let have = r.have; while (have < r.need && inc()) have++; }
  else if (op === 'none') r.pool.forEach((x) => { x.have = 0; });
  save();
}

/* ============================== Navegação / Layout ============================== */

function renderChrome() {
  const o = overallStats();
  const swapCount = computeSwaps({ crossSet: state.ui.swapCross }).moves.reduce((n, m) => n + m.qty, 0);
  const v = state.view.name;
  $('#nav').innerHTML = `
    <a href="#/" class="${v === 'collection' ? 'active' : ''}">${icon('blocks')}<span>Coleção</span></a>
    <a href="#/missing" class="${v === 'missing' ? 'active' : ''}">${icon('alert')}<span class="lbl-long">Faltando</span>${o.missing ? `<span class="badge">${o.missing}</span>` : ''}</a>
    <a href="#/swaps" class="${v === 'swaps' ? 'active' : ''}">${icon('shuffle')}<span class="lbl-long">Trocas</span>${swapCount ? `<span class="badge dark">${swapCount}</span>` : ''}</a>`;
  $('#topbar-actions').innerHTML = `
    ${backupIndicator()}
    <button class="icon-btn" data-action="open-settings" title="Configurações" aria-label="Configurações">${icon('gear')}</button>
    <button class="btn primary btn-add" data-action="open-add" aria-label="Adicionar conjunto">${icon('plus')}<span class="lbl">Adicionar conjunto</span></button>`;
}

function backupIndicator() {
  if (typeof autoBackup === 'undefined' || !fsSupported) return '';
  const st = autoBackup.status;
  if (st === 'paused') return `<button class="btn backup-chip warn" data-action="backup-resume" title="Clique para o navegador liberar a gravação no arquivo de backup">${icon('alert')}<span class="lbl">Reativar backup</span></button>`;
  const when = autoBackup.lastSaved ? ` às ${new Date(autoBackup.lastSaved).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}` : '';
  const title = { off: 'Backup automático desligado — clique para configurar', ok: `Backup salvo em ${autoBackup.handle?.name || ''}${when}`, error: 'Erro no backup automático — clique para ver' }[st];
  return `<button class="icon-btn backup-ind ${st}" data-action="open-backup" title="${esc(title)}" aria-label="${esc(title)}">${icon('save')}<i class="dot-ind"></i></button>`;
}

function route() {
  const parts = (location.hash.slice(1) || '/').split('/').filter(Boolean);
  if (parts[0] === 'set' && parts[1]) {
    if (state.view.uid !== parts[1]) { state.ui.setTab = 'pieces'; state.ui.setQuery = ''; }
    state.view = { name: 'set', uid: parts[1] };
    renderSet();
  } else if (parts[0] === 'missing') {
    state.view = { name: 'missing', uid: null };
    renderMissing();
  } else if (parts[0] === 'swaps') {
    state.view = { name: 'swaps', uid: null };
    renderSwaps();
  } else {
    state.view = { name: 'collection', uid: null };
    renderCollection();
  }
  renderChrome();
}

/** Atualiza só as partes dinâmicas da tela atual (mantém foco e rolagem). */
function refreshView() {
  const v = state.view.name;
  if (v === 'collection') { if (!$('#coll-grid')) renderCollection(); else { renderCollectionGrid(); renderOverall(); } }
  else if (v === 'set') refreshSet();
  else if (v === 'swaps') refreshSwaps();
  else if (v === 'missing') refreshMissing();
  renderChrome();
}

/* ----- Coleção de exemplo -----
 * Permite conhecer o site sem chave da API. Os conjuntos de exemplo têm uid começando com "exemplo-",
 * então "Limpar exemplo" remove só eles e preserva o que o usuário adicionou. */

const isExample = (s) => s.uid.startsWith('exemplo-');

async function loadExample() {
  // com um backup vinculado, o exemplo seria gravado por cima dos dados reais do usuário
  if (autoBackup.handle) { toast('Há um backup vinculado: restaure sua coleção em vez de abrir o exemplo.', 'error'); return; }
  if (state.sets.length) return;
  try {
    const res = await fetch('exemplo.json');
    if (!res.ok) throw new Error();
    const { sets } = await res.json();
    if (state.sets.length || autoBackup.handle) return;
    state.sets = sets;
    save();
    refreshView();
    toast('Exemplo carregado. Pode mexer à vontade.', 'ok');
  } catch { toast('Não foi possível carregar o exemplo.', 'error'); }
}

function clearExample() {
  state.sets = state.sets.filter((s) => !isExample(s));
  save();
  renderCollection();
  renderChrome();
}

/* ============================== Tela: Coleção ============================== */

function renderCollection() {
  const app = $('#app');
  if (!state.sets.length) {
    const hasKey = !!state.settings.apiKey;
    app.innerHTML = `
      <section class="empty">
        <svg class="brand-logo" viewBox="0 0 32 32" aria-hidden="true" style="color:var(--red)"><rect width="32" height="32" rx="8" fill="currentColor"/><circle cx="10.5" cy="10.5" r="4.5" fill="#fff"/><circle cx="21.5" cy="10.5" r="4.5" fill="#fff"/><circle cx="10.5" cy="21.5" r="4.5" fill="#fff"/><circle cx="21.5" cy="21.5" r="4.5" fill="#fff"/></svg>
        <h1>Sua coleção está vazia</h1>
        <p>Adicione um conjunto LEGO e marque as peças que estão faltando. O Brick Check busca a lista completa de peças no Rebrickable.</p>
        ${hasKey ? '' : `
        <ol>
          <li>Crie uma conta gratuita no <a href="https://rebrickable.com/signup/" target="_blank" rel="noopener">Rebrickable</a>.</li>
          <li>Em <a href="https://rebrickable.com/users/profile/settings/#api" target="_blank" rel="noopener">Settings → API</a>, gere uma chave (API key).</li>
          <li>Cole a chave nas configurações daqui.</li>
        </ol>`}
        <div class="row" style="justify-content:center;flex-wrap:wrap">
          ${hasKey ? '' : `<button class="btn lg" data-action="open-settings">${icon('key')} Configurar chave da API</button>`}
          <button class="btn primary lg" data-action="open-add">${icon('plus')} Adicionar conjunto</button>
          ${hasKey ? '' : `<button class="btn ghost lg" data-action="example-load">${icon('blocks')} Ver exemplo</button>`}
        </div>
      </section>`;
    return;
  }
  const f = state.ui.collFilter;
  app.innerHTML = `
    <section class="page-head">
      <div><h1>Minha coleção</h1><p class="sub" id="coll-sub"></p>
        ${state.sets.some(isExample) ? `<button class="btn" data-action="example-clear" style="margin-top:12px">${icon('x')} Limpar exemplo</button>` : ''}</div>
      <div class="overall card" id="overall"></div>
    </section>
    <div class="toolbar">
      <label class="search">${icon('search')}<input id="coll-q" type="search" placeholder="Buscar por nome, número ou pacote" value="${esc(state.ui.collQuery)}" aria-label="Buscar conjunto"></label>
      <div class="seg" role="tablist" aria-label="Filtro">
        ${[['all', 'Todos'], ['incomplete', 'Incompletos'], ['complete', 'Completos']].map(([k, l]) =>
          `<button role="tab" aria-selected="${f === k}" class="${f === k ? 'active' : ''}" data-action="coll-filter" data-v="${k}">${l}</button>`).join('')}
      </div>
    </div>
    <div class="packs" id="coll-grid"></div>`;
  $('#coll-q').addEventListener('input', (e) => { state.ui.collQuery = e.target.value; renderCollectionGrid(); });
  renderCollectionGrid();
  renderOverall();
}

function renderOverall() {
  const o = overallStats();
  $('#coll-sub').textContent = `${state.sets.length} ${state.sets.length === 1 ? 'conjunto' : 'conjuntos'} · ${o.missing} ${o.missing === 1 ? 'peça faltando' : 'peças faltando'}`;
  $('#overall').innerHTML = `
    <div class="overall-top"><span>Faltando no total</span><strong>${fmtPct(o.missPct)}%</strong></div>
    <div class="bar thin track-gray"><span style="width:${Math.max(o.missPct, o.missing ? 1.5 : 0)}%"></span></div>
    <p>${o.missing} de ${o.total} peças · ${fmtPct(o.completePct)}% completo</p>`;
}

function renderCollectionGrid() {
  const q = norm(state.ui.collQuery);
  const f = state.ui.collFilter;
  const list = sortedSets().filter((s) => {
    const st = setStats(s);
    if (f === 'complete' && st.missing) return false;
    if (f === 'incomplete' && !st.missing) return false;
    return !q || norm(`${s.name} ${s.setNum} ${s.nickname} ${s.year} ${packLabel(s)}`).includes(q);
  });
  if (!list.length) { $('#coll-grid').innerHTML = '<p class="empty-inline">Nenhum conjunto encontrado.</p>'; return; }
  // agrupa por pacote (Pacote 1, 2, …; "Sem pacote" por último)
  const groups = new Map();
  for (const s of list) {
    const k = s.pack || 0;
    if (!groups.has(k)) groups.set(k, []);
    groups.get(k).push(s);
  }
  const keys = [...groups.keys()].sort((a, b) => (a || Infinity) - (b || Infinity));
  $('#coll-grid').innerHTML = keys.map((k) => {
    const sets = groups.get(k);
    const all = state.sets.filter((x) => (x.pack || 0) === k);
    let total = 0, missing = 0;
    for (const x of all) { const st = setStats(x); total += st.total; missing += st.missing; }
    const manuals = all.reduce((n, x) => n + badManuals(x).length, 0);
    const pct = total ? Math.floor(((total - missing) / total) * 100) : 100;
    return `
      <section class="pack">
        <header class="pack-head">
          <h2>${k ? `Pacote ${k}` : 'Sem pacote'}</h2>
          <span class="pack-meta">${all.length} ${all.length === 1 ? 'conjunto' : 'conjuntos'} · ${missing ? `<b class="bad">${missing} ${missing === 1 ? 'peça faltando' : 'peças faltando'}</b>` : '<b class="ok">completo</b>'}${manuals ? ` · ${manuals} ${manuals === 1 ? 'manual' : 'manuais'} p/ imprimir` : ''}</span>
          <div class="bar thin"><span style="width:${missing ? Math.min(pct, 99) : 100}%"></span></div>
        </header>
        <div class="set-grid">${sets.map(setCard).join('')}</div>
      </section>`;
  }).join('');
}

function setCard(s) {
  const st = setStats(s);
  const b = activeBuild(s);
  const alt = st.missing ? buildableAlternatives(s) : [];
  return `
    <a class="set-card" href="#/set/${esc(s.uid)}">
      <div class="set-img">${imgOrPh(s.img, s.name)}</div>
      <div class="set-meta"><h3 title="${esc(displayName(s))}">${esc(s.name)}${s.nickname ? ` · ${esc(s.nickname)}` : ''}</h3><span class="code">${esc(setCode(s))}</span></div>
      ${b ? `<span class="build-chip">${icon('layers')} ${esc(b.name)}</span>` : ''}
      ${s.verified ? `<span class="verified-chip">${icon('shield')} Verificado</span>` : ''}
      <div class="bar"><span style="width:${st.pct}%"></span></div>
      <p class="stat">${st.missing ? `<b class="bad">${st.missing} faltando</b>` : '<b class="ok">Completo</b>'} · ${st.total} peças · ${st.pct}%</p>
      ${alt.length ? `<p class="alt-hint">${icon('check')} Dá pra montar: ${alt.map((x) => esc(buildLabel(x))).join(', ')}</p>` : ''}
      ${badManuals(s).length ? `<p class="manual-hint">${icon('book')} ${badManuals(s).length === physicalManuals(s).length && physicalManuals(s).length === 1 ? 'Manual' : `${badManuals(s).length} ${badManuals(s).length === 1 ? 'manual' : 'manuais'}`} sem confirmação</p>` : ''}
    </a>`;
}

/* ============================== Tela: Conjunto ============================== */

function renderSet() {
  const s = findSet(state.view.uid);
  const app = $('#app');
  if (!s) {
    app.innerHTML = `<section class="empty"><h1>Conjunto não encontrado</h1><p>Ele pode ter sido removido.</p><a class="btn" href="#/">${icon('arrowLeft')} Voltar para a coleção</a></section>`;
    return;
  }
  app.innerHTML = `
    <a class="back" href="#/">${icon('arrowLeft')} Coleção</a>
    <section class="card set-hero">
      <div class="hero-img">${imgOrPh(s.img, s.name)}</div>
      <div class="hero-body">
        <p class="code">${esc(setCode(s))}${s.year ? ` · ${esc(s.year)}` : ''}</p>
        <h1>${esc(s.name)}</h1>
        <div class="hero-fields">
          <label class="pack-field">Pacote <input class="input" id="pack-in" type="number" min="1" max="999" value="${s.pack || ''}" placeholder="—" aria-label="Número do pacote"></label>
          <input class="nick" id="nick" placeholder="Observação (opcional)" value="${esc(s.nickname)}" aria-label="Observação" maxlength="40">
        </div>
        <div class="hero-stats" id="hero-stats"></div>
        <div class="hero-actions">
          <button class="btn" data-action="export-xlsx" data-scope="set">${icon('sheet')} Excel (com imagens)</button>
          <button class="btn" data-action="export-csv" data-scope="set">${icon('file')} CSV</button>
          <button class="btn" data-action="print" data-scope="set">${icon('printer')} Imprimir / PDF</button>
          <button class="btn" data-action="all-found">${icon('rotate')} Tudo encontrado</button>
          <button class="btn" data-action="open-manuals">${icon('book')} Manual (PDF)<span class="mini-badge" id="manual-count"></span></button>
          ${isCustom(s) ? `<button class="btn dark" data-action="cp-new" data-set="${esc(s.uid)}">${icon('plus')} Anotar peça que falta</button>
          <button class="btn" data-action="ce-open" data-set="${esc(s.uid)}">${icon('pencil')} Editar conjunto</button>`
          : `<button class="btn" data-action="start-inventory">${icon('listCheck')} Conferir peças</button>`}
          <button class="btn" data-action="add-copy">${icon('copy')} Adicionar outra cópia</button>
          <button class="btn danger-text" data-action="remove-set">${icon('trash')} Remover</button>
        </div>
      </div>
    </section>
    <section class="card builds" id="builds"></section>
    <section class="card builds" id="manual-cond"></section>
    <div class="toolbar">
      <div class="seg" id="set-tabs" role="tablist"></div>
      <label class="search">${icon('search')}<input id="set-q" type="search" placeholder="Nome, código ou cor" value="${esc(state.ui.setQuery)}" aria-label="Buscar peça"></label>
    </div>
    <p class="hint">${isCustom(s)
      ? 'Anote em <b>Anotar peça que falta</b> cada peça que sumir. Aperte <b>+</b> quando ela aparecer. Em “Outras peças”, o <b>−</b> marca uma peça perdida que você não sabe qual é.'
      : 'Aperte <b>−</b> quando uma peça sumir e <b>+</b> quando ela aparecer. O <b>✓</b> marca a quantidade completa.'}</p>
    <div class="piece-list" id="piece-list"></div>
    <section class="card verify-bar" id="verify-bar"></section>`;

  // campos do topo: com a verificação concluída, pergunta antes de deixar editar
  for (const inp of [$('#nick'), $('#pack-in')]) {
    inp.addEventListener('mousedown', (e) => { if (s.verified) { e.preventDefault(); guardEdit(s).then((ok) => { if (ok) { refreshSet(); inp.focus(); } }); } });
    inp.addEventListener('focus', () => { if (s.verified) { inp.blur(); guardEdit(s).then((ok) => { if (ok) { refreshSet(); inp.focus(); } }); } });
  }
  $('#nick').addEventListener('input', debounce((e) => { s.nickname = e.target.value.trim(); save(); }, 300));
  $('#pack-in').addEventListener('change', (e) => {
    const v = parseInt(e.target.value, 10);
    s.pack = v > 0 ? v : null;
    save();
    const twin = s.pack && state.sets.find((x) => x !== s && x.setNum === s.setNum && x.pack === s.pack);
    toast(twin ? `Atenção: outra cópia de ${s.setNum} também está no Pacote ${s.pack}.` : `Agora em: ${packLabel(s)}`, twin ? 'error' : '');
  });
  $('#set-q').addEventListener('input', (e) => { state.ui.setQuery = e.target.value; refreshSetList(); });
  refreshSet();
}

function refreshSet() {
  if (state.view.name !== 'set') return;
  const s = findSet(state.view.uid);
  if (!s || !$('#piece-list')) return renderSet();
  const st = setStats(s);
  const b = activeBuild(s);
  const spares = s.parts.filter((p) => p.isSpare).length;
  $('#hero-stats').innerHTML = `
    <div class="bar lg"><span style="width:${st.pct}%"></span></div>
    <p>${s.verified ? `<span class="verified-chip">${icon('shield')} Verificado</span> ` : ''}${b ? `Montado como <b>${esc(b.name)}</b> · ` : ''}${st.missing ? `<b class="bad">${st.missing}</b> faltando de ${st.total} peças` : `<b class="ok">Completo</b> · ${st.total} peças`} · ${st.pct}% completo</p>`;
  renderBuilds(s);
  renderManualCond(s);
  renderVerifyBar(s);
  ensureBooklets(s.setNum);
  const mc = manualCount(s.setNum);
  $('#manual-count').textContent = mc ? String(mc) : '';
  let tab = state.ui.setTab;
  const badM = badManuals(s).length;
  const tabs = [['pieces', b ? 'Peças do modelo' : 'Peças'], ['missing', `Faltando (${st.missingRows}${badM ? ` + ${badM} ${badM === 1 ? 'manual' : 'manuais'}` : ''})`]];
  if (b) tabs.push(['unused', `Fora do modelo (${s.parts.filter((p) => !p.isSpare && !b.need[p.key]).length})`]);
  if (!isCustom(s)) tabs.push(['spares', `Reservas (${spares})`]);
  if (!tabs.some(([k]) => k === tab)) tab = state.ui.setTab = 'pieces';
  $('#set-tabs').innerHTML = tabs
    .map(([k, l]) => `<button role="tab" aria-selected="${tab === k}" class="${tab === k ? 'active' : ''}" data-action="set-tab" data-v="${k}">${l}</button>`).join('');
  refreshSetList();
}

/* ----- Verificação concluída: trava contra editar o conjunto errado ----- */

function renderVerifyBar(s) {
  const el = $('#verify-bar');
  if (!el) return;
  el.classList.toggle('on', !!s.verified);
  el.innerHTML = s.verified
    ? `<div class="verify-text">${icon('lock')}<div><b>Verificação concluída</b><small>${esc(displayName(s))} · ${new Date(s.verified).toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' })}. A próxima alteração vai pedir confirmação.</small></div></div>
       <a class="btn" href="#/">${icon('arrowLeft')} Voltar para a coleção</a>`
    : `<div class="verify-text">${icon('shield')}<div><b>Terminou de conferir este conjunto?</b><small>Marque como concluído: se você mexer nele de novo sem querer, o site pergunta antes.</small></div></div>
       <button class="btn dark" data-action="verify-done" data-set="${esc(s.uid)}">${icon('check')} Verificação concluída</button>`;
}

/** Se o conjunto está com a verificação concluída, pergunta se é o conjunto certo. Sim = libera (destrava). */
async function guardEdit(sets) {
  const list = (Array.isArray(sets) ? sets : [sets]).filter((x) => x?.verified);
  if (!list.length) return true;
  const names = list.map((x) => `
    <div class="guard-set">${imgOrPh(x.img, x.name)}<div><b>${esc(x.name)}</b><small>${esc(x.setNum)}${x.nickname ? ` · ${esc(x.nickname)}` : ''}</small></div>
      <span class="guard-pack">${esc(packLabel(x))}</span></div>`).join('');
  const ok = await confirmDialog({
    title: 'Você está alterando a peça do lego certo?',
    text: `${list.length > 1 ? 'Estes conjuntos já estão' : 'Este conjunto já está'} com a <b>verificação concluída</b>:</p>${names}<p class="help">Se sim, a edição fica liberada até você clicar de novo em “Verificação concluída”.`,
    ok: 'Sim, é este',
  });
  if (!ok) return false;
  for (const x of list) x.verified = null;
  save();
  return true;
}

function renderBuilds(s) {
  $('#builds').hidden = isCustom(s); // modelos e MOCs dependem do inventário do Rebrickable
  if (isCustom(s)) return;
  const builds = buildsOf(s.setNum);
  $('#builds').innerHTML = `
    <div class="builds-head">
      <div>
        <h3>${icon('layers')} Modelo de montagem</h3>
        <p class="help">${builds.length
          ? 'Escolha qual modelo esta cópia representa. A contagem considera só as peças usadas nele.'
          : 'Conjuntos como os Creator 3 em 1 podem ser montados de outras formas. Cadastre os outros modelos para ver se dá pra montar algum deles mesmo com peças faltando.'}</p>
      </div>
      <div class="row" style="flex-wrap:wrap;justify-content:flex-end">
        <button class="btn" data-action="rb-export" data-set="${esc(s.uid)}">${icon('search')} Ver MOCs possíveis</button>
        <button class="btn" data-action="build-new">${icon('plus')} Cadastrar modelo</button>
      </div>
    </div>
    <div class="build-opts">${[null, ...builds].map((b) => buildOption(s, b)).join('')}</div>`;
}

function buildOption(s, b) {
  const st = statsFor(s, b);
  const active = (s.buildId || null) === (b ? b.id : null);
  const outside = (b?.unmatched || []).reduce((n, u) => n + u.qty, 0);
  const ok = st.missing === 0 && !outside;
  return `
    <div class="build-opt ${active ? 'active' : ''}">
      <button class="build-pick" data-action="build-select" data-id="${b ? esc(b.id) : ''}" aria-pressed="${active}">
        <span class="radio" aria-hidden="true"></span>
        <span class="b-body">
          <b>${esc(buildLabel(b))}</b>
          <small>${st.total} peças · ${st.used} tipos</small>
          <span class="b-status ${ok ? 'ok' : 'bad'}">${ok ? '✓ Dá pra montar' : st.missing ? `Faltam ${st.missing}` : ''}${outside ? `${st.missing ? ' · ' : ''}${outside} fora da caixa` : ''}</span>
        </span>
      </button>
      ${b ? `<button class="icon-btn" data-action="build-edit" data-id="${esc(b.id)}" title="Editar modelo" aria-label="Editar ${esc(b.name)}">${icon('pencil')}</button>` : ''}
    </div>`;
}

function refreshSetList() {
  const s = findSet(state.view.uid);
  const b = activeBuild(s);
  const tab = state.ui.setTab;
  const q = norm(state.ui.setQuery);
  const rows = s.parts.filter((p) => {
    if (tab === 'spares') { if (!p.isSpare) return false; }
    else if (p.isSpare) return false;
    else {
      const r = rowState(s, p, b);
      if (tab === 'unused') { if (!b || r.need) return false; }
      else if (b && !r.need) return false;
      if (tab === 'missing' && r.have >= r.need) return false;
    }
    return !q || norm(`${p.name} ${p.partNum} ${p.colorName} ${p.elementId}`).includes(q);
  });
  const manualBlock = tab === 'missing' && badManuals(s).length ? manualsToPrintBlock([s]) : '';
  const emptyMsg = { missing: 'Nenhuma peça faltando. 🎉', spares: 'Este conjunto não tem peças reserva.', unused: 'Este modelo usa todas as peças da caixa.' }[tab] || 'Nenhuma peça encontrada.';
  const opts = tab === 'unused' ? { build: null, unused: true } : {};
  $('#piece-list').innerHTML = manualBlock + (rows.length ? rows.map((p) => pieceRow(s, p, opts)).join('') : `<p class="empty-inline">${emptyMsg}</p>`);
}

/* ----- Estado dos manuais impressos (por cópia) -----
 * Cada cópia guarda s.manualOk[id] = true quando o manual impresso está em bom estado. Os manuais físicos
 * são os livretos da LEGO (um 3 em 1 tem 3); sem essa informação, ou com um livreto só, usa o id "main". */

function physicalManuals(s) {
  const booklets = (state.legoBI?.[s.setNum]?.booklets || []).filter((b) => !b.extra);
  if (booklets.length <= 1) {
    const b = booklets[0];
    return [{ id: 'main', label: 'Manual', cover: b?.cover || '', url: b?.url || '', size: b?.size || 0, model: '' }];
  }
  const models = [null, ...buildsOf(s.setNum)];
  return booklets.map((b, i) => ({
    id: b.id, label: bookletLabel(b), cover: b.cover, url: b.url, size: b.size,
    model: is3in1(s) && booklets.length === 3 && models[i] !== undefined ? buildLabel(models[i]).replace('Caixa completa', 'Modelo principal') : '',
  }));
}

const badManuals = (s) => physicalManuals(s).filter((m) => !s.manualOk?.[m.id]);

/** Busca (uma vez por sessão) a lista de livretos da LEGO para saber quantos manuais o conjunto tem. */
function ensureBooklets(setNum) {
  state.biTried ||= new Set();
  if (state.legoBI?.[setNum] || state.biTried.has(setNum)) return;
  state.biTried.add(setNum);
  getLegoBooklets(setNum).then(() => refreshView()).catch(() => {});
}

function renderManualCond(s) {
  const items = physicalManuals(s);
  $('#manual-cond').innerHTML = `
    <div class="builds-head">
      <div>
        <h3>${icon('book')} ${items.length > 1 ? 'Manuais impressos desta cópia' : 'Manual impresso desta cópia'}</h3>
        <p class="help">Marque se o manual impresso do ${esc(packLabel(s).toLowerCase())} está em bom estado. Os que não estiverem aparecem em “Faltando”, com atalho para imprimir.</p>
      </div>
    </div>
    <div class="mc-list">${items.map((m) => {
      const ok = !!s.manualOk?.[m.id];
      return `
        <label class="mc-item ${ok ? 'ok' : ''}">
          <span class="mc-cover">${m.cover ? `<img src="${esc(m.cover)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : icon('book')}</span>
          <span class="b-body"><b>${esc(m.label)}</b>${m.model ? `<small>${esc(m.model)}</small>` : ''}</span>
          <span class="mc-check"><input type="checkbox" data-mc="${esc(m.id)}" data-set="${esc(s.uid)}" ${ok ? 'checked' : ''}> Manual em bom estado?</span>
        </label>`;
    }).join('')}</div>`;
}

/** Bloco "Manuais para imprimir" (aba Faltando do conjunto e página Faltando). */
function manualsToPrintBlock(sets) {
  const rows = [];
  for (const s of sets) for (const m of badManuals(s)) rows.push({ s, m });
  if (!rows.length) return '';
  const showSet = sets.length > 1;
  return `
    <section class="print-block">
      <h3>${icon('printer')} Manuais para imprimir (${rows.length})</h3>
      <div class="print-list">${rows.map(({ s, m }) => `
        <div class="print-row">
          <span class="mc-cover">${m.cover ? `<img src="${esc(m.cover)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : icon('book')}</span>
          <div class="m-info">
            <b>${esc(m.label)}${m.model ? ` · ${esc(m.model)}` : ''}</b>
            ${showSet ? `<a class="set-tag" href="#/set/${esc(s.uid)}">${esc(s.setNum)} ${esc(displayName(s))}</a>` : `<small>${m.size ? fmtSize(m.size) : ''}</small>`}
          </div>
          <div class="m-actions">
            <button class="btn dark" data-action="mc-print" data-set="${esc(s.uid)}" data-id="${esc(m.id)}">${icon('printer')} Imprimir em A4</button>
            ${m.url ? `<a class="btn" href="${esc(m.url)}" target="_blank" rel="noopener">${icon('ext')} PDF</a>` : ''}
            <button class="btn ghost" data-action="mc-ok" data-set="${esc(s.uid)}" data-id="${esc(m.id)}" title="Marcar como em bom estado">${icon('check')} Está bom</button>
          </div>
        </div>`).join('')}
      </div>
    </section>`;
}

/** Pega o PDF do manual (livreto da LEGO ou PDF salvo) e abre a tela de exportar em A4. */
async function printManual(uid, id, btn) {
  const s = findSet(uid);
  const m = physicalManuals(s).find((x) => x.id === id);
  if (!m) return;
  const original = btn.innerHTML;
  btn.disabled = true;
  btn.innerHTML = `${icon('download')} Baixando…`;
  try {
    let blob = null, name = '';
    const saved = await manualDb.get(manualKey(s.setNum, null)).catch(() => null);
    if (id === 'main' && saved) { blob = saved.blob; name = saved.name; }
    else if (m.url) {
      const r = await fetch(m.url);
      if (!r.ok) throw new Error();
      blob = await r.blob();
      name = `LEGO ${s.setNum.replace(/-\d+$/, '')} - ${m.label}.pdf`;
    }
    if (!blob) {
      toast('Este conjunto não tem PDF do manual. Envie um em “Manual (PDF)”.', 'error');
      btn.disabled = false; btn.innerHTML = original;
      return;
    }
    await openA4ForBlob(name, blob, 'close');
  } catch {
    toast('Não foi possível baixar o manual.', 'error');
  }
  if (btn.isConnected) { btn.disabled = false; btn.innerHTML = original; }
}

function pieceRow(s, p, opts = {}) {
  const { showSet = false, unused = false } = opts;
  const b = 'build' in opts ? opts.build : activeBuild(s);
  const r = rowState(s, p, b);
  const miss = r.need - r.have;
  const done = miss <= 0;
  const data = `data-set="${esc(s.uid)}" data-key="${esc(p.key)}"${b ? '' : ' data-box="1"'}`;
  const ab = activeBuild(s);
  return `
    <div class="piece ${miss > 0 && !p.isSpare && !unused ? 'is-missing' : ''} ${p.isSpare ? 'is-spare' : ''} ${unused ? 'is-unused' : ''}">
      <button class="p-img" data-action="zoom" ${data} aria-label="Ampliar imagem">${p.img ? `<img src="${esc(p.img)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ''}</button>
      <div class="p-info">
        <div class="p-name" title="${esc(p.name)}">${esc(p.name)}</div>
        <div class="p-meta">
          <span class="code">${esc(p.partNum)}</span>
          <span class="color"><i class="dot ${p.isTrans ? 'trans' : ''}" style="background:#${esc(p.rgb)}"></i>${esc(p.colorName)}</span>
          ${p.isSpare ? '<span class="spare-tag">reserva</span>' : ''}
          ${b && !p.isSpare && r.max !== r.need ? `<span class="spare-tag" title="Quantidade na caixa">caixa: ${r.max}</span>` : ''}
          ${showSet ? `<a class="set-tag" href="#/set/${esc(s.uid)}" title="${esc(displayName(s))}">${esc(s.setNum)} ${esc(displayName(s))}${ab ? ` · ${esc(ab.name)}` : ''}</a>` : ''}
        </div>
      </div>
      <div class="p-ctrl">
        <button class="round" data-action="dec" ${data} ${r.have <= 0 ? 'disabled' : ''} aria-label="Perdi uma" title="Perdi uma">${icon('minus')}</button>
        <span class="count ${miss > 0 && !unused ? 'bad' : ''}"><b>${r.have}</b>/${r.need}</span>
        <button class="round" data-action="inc" ${data} ${r.have >= r.max ? 'disabled' : ''} aria-label="Encontrei uma" title="Encontrei uma">${icon('plus')}</button>
        <button class="check-btn ${done ? 'done' : ''}" data-action="full" ${data} aria-label="Marcar todas como encontradas" title="Tenho todas">${icon('check')}</button>
        ${p.custom ? `<button class="icon-btn" data-action="cp-edit" ${data} aria-label="Editar peça anotada" title="Editar">${icon('pencil')}</button>` : ''}
      </div>
    </div>`;
}

/* ============================== Tela: Faltando ============================== */

function allMissing() {
  const out = [];
  for (const s of setsByPack()) {
    const b = activeBuild(s);
    for (const p of s.parts) {
      if (p.isSpare) continue;
      const r = rowState(s, p, b);
      if (r.have < r.need) out.push({ s, p, have: r.have, need: r.need });
    }
  }
  return out;
}

function renderMissing() {
  $('#app').innerHTML = `
    <section class="page-head">
      <div><h1>Peças faltando</h1><p class="sub" id="miss-sub"></p></div>
      <div class="actions">
        <button class="btn" data-action="export-xlsx" data-scope="missing">${icon('sheet')} Excel (com imagens)</button>
        <button class="btn" data-action="export-csv" data-scope="missing">${icon('file')} CSV</button>
        <button class="btn" data-action="print" data-scope="missing">${icon('printer')} Imprimir / PDF</button>
      </div>
    </section>
    <div id="swap-cta"></div>
    <div id="miss-manuals"></div>
    <div id="most-needed"></div>
    <div class="toolbar">
      <label class="search">${icon('search')}<input id="miss-q" type="search" placeholder="Buscar conjunto, peça ou cor" value="${esc(state.ui.missQuery)}" aria-label="Buscar"></label>
    </div>
    <div class="piece-list" id="miss-list"></div>`;
  $('#miss-q').addEventListener('input', (e) => { state.ui.missQuery = e.target.value; refreshMissingList(); });
  refreshMissing();
}

function refreshMissing() {
  if (!$('#miss-list')) return renderMissing();
  const rows = allMissing();
  const total = rows.reduce((n, r) => n + (r.need - r.have), 0);
  const setCount = new Set(rows.map((r) => r.s.uid)).size;
  const sets = setsByPack();
  sets.forEach((x) => ensureBooklets(x.setNum));
  const manuals = sets.reduce((n, x) => n + badManuals(x).length, 0);
  $('#miss-sub').textContent = (total
    ? `${total} ${total === 1 ? 'peça' : 'peças'} em ${setCount} ${setCount === 1 ? 'conjunto' : 'conjuntos'}`
    : 'Nenhuma peça faltando.') + (manuals ? ` · ${manuals} ${manuals === 1 ? 'manual' : 'manuais'} para imprimir` : '');
  $('#miss-manuals').innerHTML = manualsToPrintBlock(sets);
  const swapQty = computeSwaps({ crossSet: state.ui.swapCross }).moves.reduce((n, m) => n + m.qty, 0);
  $('#swap-cta').innerHTML = swapQty ? `
    <a class="swap-cta" href="#/swaps">${icon('shuffle')}<span><b>${swapQty} ${swapQty === 1 ? 'peça pode' : 'peças podem'} ser trocadas entre pacotes</b> para completar primeiro os pacotes de número menor.</span><span class="btn dark">Ver trocas</span></a>` : '';

  // Mais necessárias: soma por peça + cor em todos os conjuntos
  const agg = new Map();
  for (const { s, p, have, need } of rows) {
    if (p.bulk) continue; // "outras peças" de conjunto de outra marca: não dá pra somar com nada
    const k = p.custom ? `${s.setNum}|${norm(p.name)}|${p.colorName}` : `${p.partNum}|${p.colorId}`;
    const a = agg.get(k) || { p, n: 0, sets: 0 };
    a.n += need - have; a.sets++;
    agg.set(k, a);
  }
  const top = [...agg.values()].sort((a, b) => b.n - a.n || b.sets - a.sets || collator.compare(a.p.name, b.p.name)).slice(0, 12);
  $('#most-needed').innerHTML = top.length ? `
    <section class="needed">
      <h3>Mais necessárias (todos os conjuntos)</h3>
      <div class="chips">${top.map(({ p, n }) => `
        <span class="chip"><b>${n}×</b> ${esc(p.name)} · ${esc(p.colorName)} <span class="code">${esc(p.partNum)}</span></span>`).join('')}
      </div>
    </section>` : '';
  refreshMissingList();
}

function refreshMissingList() {
  const q = norm(state.ui.missQuery);
  const rows = allMissing().filter(({ s, p }) => !q || norm(`${s.name} ${s.setNum} ${s.nickname} ${packLabel(s)} ${p.name} ${p.partNum} ${p.colorName}`).includes(q));
  $('#miss-list').innerHTML = rows.length
    ? rows.map(({ s, p }) => pieceRow(s, p, { showSet: true })).join('')
    : `<p class="empty-inline">${state.ui.missQuery ? 'Nada encontrado.' : 'Nenhuma peça faltando. 🎉'}</p>`;
}

/* ============================== Trocas entre pacotes ==============================
 * Sugere mover peças de pacotes de número maior para os de número menor, completando primeiro o Pacote 1,
 * depois o 2, e assim por diante. Para cada peça que falta, procura no pacote de MAIOR número (ex.: com 3 pacotes e o 1 completo, o 2 recebe do 3). Reservas não são
 * sugeridas (ficam todas num pote só, já usado antes). Tudo é simulado antes, então as sugestões
 * não disputam a mesma peça. Conjuntos sem pacote ficam de fora. */

function computeSwaps({ crossSet = false } = {}) {
  const packed = state.sets.filter((s) => s.pack && !s.custom); // outras marcas: só as peças anotadas existem
  const sim = new Map(packed.map((s) => [s.uid, new Map(s.parts.map((p) => [p.key, p.have]))]));
  const get = (s, k) => sim.get(s.uid).get(k) || 0;
  const set = (s, k, v) => sim.get(s.uid).set(k, v);
  const moves = [];

  // coloca n peças no recebedor: primeiro na quantidade normal, o que sobrar na reserva (se houver)
  const receive = (r, p, twin, n) => {
    const room = p.qty - get(r, p.key);
    const a = Math.min(room, n);
    set(r, p.key, get(r, p.key) + a);
    if (n - a > 0 && twin) set(r, twin.key, get(r, twin.key) + (n - a));
  };

  const receivers = [...packed].sort((a, b) => a.pack - b.pack || collator.compare(a.name, b.name));
  for (const r of receivers) {
    const b = activeBuild(r);
    for (const p of r.parts) {
      if (p.isSpare) continue;
      const twin = spareTwin(r, p);
      const need = b ? b.need[p.key] || 0 : p.qty;
      let missing = need - get(r, p.key) - (b && twin ? get(r, twin.key) : 0);
      if (missing <= 0) continue;
      const regKey = `${p.partNum}|${p.colorId}|0`;

      // Reservas não entram: as de todos os conjuntos ficam num pote só e são usadas antes de marcar a
      // peça como faltando, então se falta, não tem nem no pote.
      // Outros pacotes de número maior: do maior para o menor; no mesmo pacote, o mesmo conjunto primeiro
      const donors = packed
        .filter((d) => d.pack > r.pack && (crossSet || d.setNum === r.setNum))
        .sort((x, y) => y.pack - x.pack || (x.setNum === r.setNum ? 0 : 1) - (y.setNum === r.setNum ? 0 : 1));
      for (const d of donors) {
        const avail = get(d, regKey);
        if (!avail) continue;
        const n = Math.min(avail, missing);
        set(d, regKey, avail - n);
        receive(r, p, twin, n);
        moves.push({ from: d, to: r, p, fromKey: regKey, qty: n });
        missing -= n;
        if (missing <= 0) break;
      }
    }
  }
  return { moves, sim };
}

/** Peças faltando de um conjunto usando as contagens simuladas (depois das trocas). */
function missingWith(s, sim) {
  const m = sim.get(s.uid);
  const b = activeBuild(s);
  let missing = 0;
  for (const p of s.parts) {
    if (p.isSpare) continue;
    const twin = spareTwin(s, p);
    const need = b ? b.need[p.key] || 0 : p.qty;
    const have = (m?.get(p.key) ?? p.have) + (b && twin ? m?.get(twin.key) ?? twin.have : 0);
    missing += Math.max(0, need - have);
  }
  return missing;
}

/** Executa uma troca de verdade (depois que você moveu as peças fisicamente). */
function applySwap(mv) {
  const from = findSet(mv.from.uid), to = findSet(mv.to.uid);
  const src = findPart(from, mv.fromKey);
  const p = findPart(to, mv.p.key);
  if (!src || !p) return 0;
  const n = Math.min(mv.qty, src.have);
  src.have -= n;
  const twin = spareTwin(to, p);
  const a = Math.min(p.qty - p.have, n);
  p.have += a;
  if (n - a > 0 && twin) twin.have = Math.min(twin.qty, twin.have + (n - a));
  return n;
}

function renderSwaps() {
  $('#app').innerHTML = `
    <section class="page-head">
      <div><h1>Trocas sugeridas</h1><p class="sub">Mova estas peças para completar primeiro os pacotes de número menor.</p></div>
      <label class="checkline swap-opt"><input type="checkbox" id="swap-cross" ${state.ui.swapCross ? 'checked' : ''}> Usar também peças iguais de outros conjuntos</label>
    </section>
    <div id="swap-body"></div>`;
  $('#swap-cross').addEventListener('change', (e) => { state.ui.swapCross = e.target.checked; refreshSwaps(); });
  refreshSwaps();
}

function refreshSwaps() {
  if (!$('#swap-body')) return renderSwaps();
  const { moves, sim } = computeSwaps({ crossSet: state.ui.swapCross });
  state.swaps = moves;
  const packs = [...new Set(state.sets.filter((s) => s.pack).map((s) => s.pack))].sort((a, b) => a - b);
  const summary = packs.map((k) => {
    const sets = state.sets.filter((s) => s.pack === k);
    const before = sets.reduce((n, s) => n + setStats(s).missing, 0);
    const after = sets.reduce((n, s) => n + missingWith(s, sim), 0);
    return `
      <div class="swap-pack ${after ? '' : 'ok'}">
        <b>Pacote ${k}</b>
        <span>${before === after ? (after ? `faltam ${after}` : '✓ completo') : `faltam ${before} → <b>${after ? `faltam ${after}` : '✓ completo'}</b>`}</span>
      </div>`;
  }).join('');

  if (!packs.length) { $('#swap-body').innerHTML = '<p class="empty-inline">Coloque os conjuntos em pacotes para ver sugestões de troca.</p>'; return; }

  // agrupa por (de → para)
  const groups = new Map();
  moves.forEach((mv, i) => {
    const k = `${mv.from.uid}>${mv.to.uid}`;
    if (!groups.has(k)) groups.set(k, { from: mv.from, to: mv.to, items: [] });
    groups.get(k).items.push({ mv, i });
  });

  const body = groups.size ? [...groups.values()].map((g) => {
    const qty = g.items.reduce((n, x) => n + x.mv.qty, 0);
    const idx = g.items.map((x) => x.i).join(',');
    return `
      <section class="swap-group card">
        <header class="swap-head">
          <div>
            <h3>${esc(packLabel(g.from))} ${icon('arrowRight')} ${esc(packLabel(g.to))}</h3>
            <p class="help">Tirar de <a href="#/set/${esc(g.from.uid)}">${esc(g.from.setNum)} ${esc(displayName(g.from))}</a> e colocar em <a href="#/set/${esc(g.to.uid)}">${esc(g.to.setNum)} ${esc(displayName(g.to))}</a></p>
          </div>
          <button class="btn primary" data-action="swap-do" data-i="${idx}">${icon('check')} Fiz todas (${qty})</button>
        </header>
        <div class="swap-rows">${g.items.map(({ mv, i }) => `
          <div class="swap-row">
            <div class="p-img">${mv.p.img ? `<img src="${esc(mv.p.img)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ''}</div>
            <div class="p-info">
              <div class="p-name" title="${esc(mv.p.name)}">${esc(mv.p.name)}</div>
              <div class="p-meta"><span class="code">${esc(mv.p.partNum)}</span><span class="color"><i class="dot ${mv.p.isTrans ? 'trans' : ''}" style="background:#${esc(mv.p.rgb)}"></i>${esc(mv.p.colorName)}</span>${mv.from.setNum !== mv.to.setNum ? `<span class="spare-tag">de ${esc(mv.from.name)}</span>` : ''}</div>
            </div>
            <b class="swap-qty">${mv.qty}×</b>
            <button class="btn" data-action="swap-do" data-i="${i}">${icon('check')} Feito</button>
          </div>`).join('')}
        </div>
      </section>`;
  }).join('') : `<p class="empty-inline">Nenhuma troca possível agora — ${state.ui.swapCross ? 'os pacotes de número maior não têm as peças que faltam.' : 'as outras cópias não têm as peças que faltam. Tente marcar “usar também peças iguais de outros conjuntos”.'}</p>`;

  $('#swap-body').innerHTML = `<div class="swap-summary">${summary}</div>${body}`;
}

/* ============================== Modais ============================== */

function openModal(html, { wide = false, onClose = null, cls = '', replace = false } = {}) {
  const root = $('#modal-root');
  const current = root.querySelector('.modal');
  if (replace && current && state.modal) {
    // atualiza o conteúdo sem fechar/reabrir (evita piscar a animação)
    current.innerHTML = html;
    state.modal.onClose = onClose;
    return current;
  }
  closeModal(true);
  root.innerHTML = `<div class="modal-backdrop" data-backdrop><div class="modal ${wide ? 'wide' : ''} ${cls}" role="dialog" aria-modal="true">${html}</div></div>`;
  state.modal = { onClose, prevFocus: document.activeElement };
  document.body.style.overflow = 'hidden';
  const first = root.querySelector('[autofocus]') || root.querySelector('input, button');
  first?.focus();
  return root.querySelector('.modal');
}

function closeModal(silent = false) {
  const m = state.modal;
  $('#modal-root').innerHTML = '';
  document.body.style.overflow = '';
  state.modal = null;
  if (m && !silent) {
    m.onClose?.();
    m.prevFocus?.focus?.();
  }
}

function modalHead(title) {
  return `<div class="modal-head"><h2>${esc(title)}</h2><button class="icon-btn" data-action="close-modal" aria-label="Fechar">${icon('x')}</button></div>`;
}

function confirmDialog({ title, text, ok = 'Confirmar', danger = false }) {
  return new Promise((resolve) => {
    state.confirmResolve = resolve;
    openModal(`
      ${modalHead(title)}
      <p>${text}</p>
      <div class="modal-actions">
        <button class="btn" data-action="close-modal">Cancelar</button>
        <button class="btn ${danger ? 'primary' : 'dark'}" data-action="confirm-yes" autofocus>${esc(ok)}</button>
      </div>`, { onClose: () => { const r = state.confirmResolve; state.confirmResolve = null; r?.(false); } });
  });
}

/* ----- Adicionar conjunto ----- */

function openAddModal() {
  const hasKey = !!state.settings.apiKey;
  openModal(`
    ${modalHead('Adicionar conjunto')}
    ${hasKey ? '' : `<div class="notice">${icon('key')}<div>Para buscar conjuntos você precisa de uma chave gratuita da API do Rebrickable. <button class="btn" style="margin-top:8px" data-action="open-settings">Configurar chave</button></div></div>`}
    <label class="search lg">${icon('search')}<input id="add-q" type="search" placeholder="Número (ex.: 76301) ou nome do conjunto" autocomplete="off" autofocus ${hasKey ? '' : 'disabled'}></label>
    <div class="add-opts">
      <label class="field" style="margin:0"><span>Pacote</span><input class="input" id="add-pack" type="number" min="1" max="999" placeholder="Automático"></label>
      <label class="field" style="margin:0"><span>Cópias</span><input class="input" id="add-copies" type="number" min="1" max="20" value="1"></label>
      <label class="field add-nick" style="margin:0"><span>Observação (opcional)</span><input class="input" id="add-nick" placeholder="Ex.: caixa azul, emprestado…" maxlength="40"></label>
    </div>
    <div class="add-results" id="add-results">
      <p class="state-msg">Digite o número da caixa (está na frente da embalagem) ou parte do nome.</p>
    </div>
    <div class="custom-cta">${icon('blocks')}<div><b>Não é LEGO?</b><small>Conjuntos da TUDO ou de outra marca: informe o total de peças e anote só as que faltam.</small></div>
      <button class="btn dark" data-action="cm-open">${icon('plus')} Adicionar à mão</button></div>`, { wide: true });

  if (!hasKey) return;
  let seq = 0;
  const run = debounce(async (q) => {
    const box = $('#add-results');
    if (!box) return;
    if (q.trim().length < 2) { box.innerHTML = '<p class="state-msg">Digite pelo menos 2 caracteres.</p>'; return; }
    const my = ++seq;
    box.innerHTML = '<div class="state-msg"><div class="spinner"></div>Buscando no Rebrickable…</div>';
    try {
      const results = await searchSets(q);
      if (my !== seq || !$('#add-results')) return;
      box.innerHTML = results.length ? results.map(resultCard).join('') : '<p class="state-msg">Nenhum conjunto encontrado.</p>';
    } catch (e) {
      if (my !== seq || !$('#add-results')) return;
      box.innerHTML = `<p class="state-msg bad">${esc(e.message)}</p>`;
    }
  }, 450);
  $('#add-q').addEventListener('input', (e) => run(e.target.value));
}

function resultCard(r) {
  const owned = state.sets.filter((s) => s.setNum === r.set_num).length;
  return `
    <button class="result" data-action="add-pick" data-num="${esc(r.set_num)}" title="Adicionar ${esc(r.name)}">
      ${owned ? `<span class="owned">Você tem ${owned}</span>` : ''}
      <div class="r-img">${imgOrPh(r.set_img_url, r.name)}</div>
      <div class="r-name">${esc(r.name)}</div>
      <div class="r-meta"><span class="code">${esc(r.set_num)}</span> · ${esc(r.year)} · ${esc(r.num_parts)} peças</div>
    </button>`;
}

async function pickSet(btn) {
  const setNum = btn.dataset.num;
  const nickname = ($('#add-nick')?.value || '').trim();
  const copies = Math.min(20, Math.max(1, parseInt($('#add-copies')?.value, 10) || 1));
  const pack = parseInt($('#add-pack')?.value, 10) > 0 ? parseInt($('#add-pack').value, 10) : null;
  document.querySelectorAll('.result').forEach((b) => { b.disabled = true; });
  btn.classList.add('loading');
  try {
    const created = await addSet(setNum, nickname, copies, pack);
    autoAttachManuals(setNum); // em segundo plano
    closeModal();
    const total = created[0].parts.filter((p) => !p.isSpare).reduce((n, p) => n + p.qty, 0);
    toast(`${created[0].name} adicionado em ${created.map(packLabel).join(', ')} · ${total} peças`, 'ok');
    location.hash = `#/set/${created[0].uid}`;
    refreshView();
  } catch (e) {
    btn.classList.remove('loading');
    document.querySelectorAll('.result').forEach((b) => { b.disabled = false; });
    toast(e.message, 'error');
  }
}

/* ----- Configurações ----- */

function openSettings() {
  openModal(`
    ${modalHead('Configurações')}
    <label class="field">
      <span>Chave da API do Rebrickable</span>
      <div class="row">
        <input class="input" id="api-key" type="password" autocomplete="off" spellcheck="false" placeholder="Cole sua chave aqui" value="${esc(state.settings.apiKey)}">
        <button class="btn" data-action="toggle-key" type="button" style="height:40px">Mostrar</button>
      </div>
    </label>
    <p class="help">Gere sua chave gratuita em <a href="https://rebrickable.com/users/profile/settings/#api" target="_blank" rel="noopener">rebrickable.com → Settings → API</a>. Ela fica salva só neste navegador.</p>
    <div class="modal-actions" style="margin-top:8px">
      <button class="btn" data-action="test-key">Testar chave</button>
      <button class="btn primary" data-action="save-key">Salvar chave</button>
    </div>
    <hr class="divider">
    <h3 style="font-size:16px;margin-bottom:6px">Backup automático em arquivo</h3>
    <div id="auto-backup">${autoBackupSection()}</div>
    <h3 style="font-size:16px;margin:18px 0 6px">Backup manual</h3>
    <p class="help">Baixa uma cópia (conjuntos, modelos e chave da API) ou restaura de uma cópia. Os PDFs dos manuais não entram — os da LEGO são baixados de novo sozinhos.</p>
    <div class="row" style="flex-wrap:wrap">
      <button class="btn" data-action="backup-export">${icon('download')} Exportar backup</button>
      <button class="btn" data-action="backup-import">${icon('upload')} Importar backup</button>
      <input type="file" id="backup-file" accept="application/json,.json" hidden>
    </div>
    <hr class="divider">
    <h3 style="font-size:16px;margin-bottom:6px">Zona de perigo</h3>
    <button class="btn danger" data-action="wipe">${icon('trash')} Apagar toda a coleção</button>`);
  $('#backup-file').addEventListener('change', importBackup);
}

async function testKey(save_) {
  const key = $('#api-key').value.trim();
  if (!key) { toast('Cole a chave primeiro.', 'error'); return; }
  try {
    await apiFetch('/colors/', { page_size: 1 }, key);
    if (save_) {
      state.settings.apiKey = key; save();
      closeModal();
      toast('Chave salva! Agora é só adicionar conjuntos.', 'ok');
      refreshView();
    } else toast('Chave válida ✓', 'ok');
  } catch (e) { toast(e.message, 'error'); }
}

function backupPayload() {
  return {
    app: 'brick-check', version: 3, exportedAt: new Date().toISOString(),
    sets: state.sets, builds: state.builds, settings: { apiKey: state.settings.apiKey },
  };
}

function parseBackup(text) {
  const data = JSON.parse(text);
  const sets = Array.isArray(data) ? data : data.sets;
  if (!Array.isArray(sets) || !sets.every((s) => s.setNum && Array.isArray(s.parts))) throw new Error('Backup inválido');
  return {
    sets,
    builds: data.builds && typeof data.builds === 'object' ? data.builds : null,
    apiKey: data.settings?.apiKey || '',
    exportedAt: data.exportedAt || '',
  };
}

function restoreBackup(b) {
  state.sets = b.sets.map((s) => ({ ...s, uid: s.uid || newId() }));
  if (b.builds) state.builds = b.builds;
  if (b.apiKey && !state.settings.apiKey) state.settings.apiKey = b.apiKey;
  migratePacks();
  autoBackup.blockEmpty = false;
  save();
  location.hash = '#/';
  refreshView();
  // os manuais oficiais voltam sozinhos (um conjunto por vez, para não sobrecarregar)
  [...new Set(state.sets.map((s) => s.setNum))].forEach((n, i) => setTimeout(() => autoAttachManuals(n), 1500 * i));
}

const fmtWhen = (iso) => { const d = new Date(iso); return isNaN(d) ? '' : d.toLocaleString('pt-BR', { dateStyle: 'short', timeStyle: 'short' }); };

function exportBackup() {
  download(new Blob([JSON.stringify(backupPayload())], { type: 'application/json' }), `brick-check-backup-${new Date().toISOString().slice(0, 10)}.json`);
}

async function importBackup(e) {
  const file = e.target.files?.[0];
  if (!file) return;
  try {
    const b = parseBackup(await file.text());
    const ok = await confirmDialog({ title: 'Importar backup', text: `O backup tem <b>${b.sets.length}</b> conjuntos e vai <b>substituir</b> a coleção atual (${state.sets.length} conjuntos). Continuar?`, ok: 'Substituir', danger: true });
    if (!ok) return;
    closeModal();
    restoreBackup(b);
    toast('Backup importado.', 'ok');
  } catch {
    toast('Arquivo de backup inválido.', 'error');
  }
}

/* ----- Backup automático em arquivo -----
 * Usa a File System Access API (Chrome/Edge): o usuário escolhe um arquivo uma vez e cada alteração é
 * gravada nele. O "handle" do arquivo fica no IndexedDB; ao reabrir o site o navegador pede um clique
 * para liberar a gravação de novo. Nunca grava uma coleção vazia por cima de um backup com dados. */

const fsSupported = typeof window.showSaveFilePicker === 'function';
const autoBackup = { handle: null, status: 'off', lastSaved: 0, blockEmpty: false };
let autoBackupTimer = null;

function setBackupStatus(status) {
  autoBackup.status = status;
  renderChrome();
  const el = $('#auto-backup');
  if (el) el.innerHTML = autoBackupSection();
}

function autoBackupSection() {
  if (!fsSupported) {
    return `<p class="help">Seu navegador não permite gravar em um arquivo automaticamente — isso funciona no <b>Chrome</b> ou no <b>Edge</b>. Aqui, use o backup manual abaixo de vez em quando.</p>`;
  }
  const name = esc(autoBackup.handle?.name || '');
  const when = autoBackup.lastSaved ? new Date(autoBackup.lastSaved).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' }) : '';
  const status = {
    off: '<p class="help">Desligado. Escolha um arquivo (de preferência numa pasta sincronizada, como OneDrive ou Google Drive) e cada mudança na coleção é salva nele automaticamente.</p>',
    ok: `<p class="backup-status ok">${icon('check')} Salvando em <b>${name}</b>${when ? ` · último salvamento às ${when}` : ''}</p>`,
    paused: `<p class="backup-status warn">${icon('alert')} Backup pausado em <b>${name}</b> — o navegador precisa da sua permissão de novo.</p>`,
    error: `<p class="backup-status bad">${icon('alert')} Não foi possível gravar em <b>${name}</b>. O arquivo foi movido ou apagado? Escolha o arquivo de novo.</p>`,
  }[autoBackup.status];
  const buttons = autoBackup.handle
    ? `${autoBackup.status === 'paused' ? `<button class="btn primary" data-action="backup-resume">${icon('rotate')} Reativar backup</button>` : ''}
       <button class="btn" data-action="backup-save-now" ${autoBackup.status !== 'ok' ? 'disabled' : ''}>${icon('save')} Salvar agora</button>
       <button class="btn" data-action="backup-link-new">Trocar arquivo</button>
       <button class="btn danger-text" data-action="backup-unlink">Desligar</button>`
    : `<button class="btn primary" data-action="backup-link-new">${icon('save')} Criar arquivo de backup</button>
       <button class="btn" data-action="backup-link-existing">${icon('upload')} Usar um backup que já tenho</button>`;
  return `${status}<div class="row" style="flex-wrap:wrap">${buttons}</div>`;
}

function scheduleAutoBackup() {
  if (!autoBackup.handle || autoBackup.status !== 'ok') return;
  clearTimeout(autoBackupTimer);
  autoBackupTimer = setTimeout(writeAutoBackup, 1200);
}

async function writeAutoBackup() {
  clearTimeout(autoBackupTimer);
  autoBackupTimer = null;
  const h = autoBackup.handle;
  if (!h) return false;
  if (!state.sets.length && autoBackup.blockEmpty) return false; // protege o backup de ser apagado
  try {
    if ((await h.queryPermission({ mode: 'readwrite' })) !== 'granted') { setBackupStatus('paused'); return false; }
    const w = await h.createWritable();
    await w.write(JSON.stringify(backupPayload()));
    await w.close();
    autoBackup.lastSaved = Date.now();
    setBackupStatus('ok');
    return true;
  } catch {
    setBackupStatus('error');
    return false;
  }
}

async function readBackupFile(h) {
  try {
    const f = await h.getFile();
    return f.size ? parseBackup(await f.text()) : null;
  } catch { return null; }
}

/** Liga um arquivo ao backup automático, resolvendo o caso de ele já ter dados diferentes. */
async function linkBackupHandle(h) {
  const existing = await readBackupFile(h);
  if (existing?.sets.length && JSON.stringify(existing.sets) !== JSON.stringify(state.sets)) {
    const choice = await choiceDialog({
      title: 'Esse arquivo já tem um backup',
      text: `O arquivo tem <b>${existing.sets.length}</b> conjuntos${existing.exportedAt ? ` (salvo em ${fmtWhen(existing.exportedAt)})` : ''}. Aqui no navegador há <b>${state.sets.length}</b>. O que fazer?`,
      options: [
        { v: 'restore', label: 'Restaurar do arquivo', cls: state.sets.length ? '' : 'primary' },
        { v: 'overwrite', label: 'Substituir pelo que está aqui', cls: state.sets.length ? 'primary' : 'danger' },
      ],
    });
    if (!choice) return;
    if (choice === 'restore') restoreBackup(existing);
  }
  autoBackup.handle = h;
  autoBackup.blockEmpty = false;
  await manualDb.kvPut('backupHandle', h).catch(() => {});
  autoBackup.status = 'ok';
  if (await writeAutoBackup()) toast(`Backup automático ligado: ${h.name}`, 'ok');
}

async function chooseNewBackupFile() {
  try {
    const h = await window.showSaveFilePicker({
      suggestedName: 'brick-check-backup.json',
      types: [{ description: 'Backup do Brick Check', accept: { 'application/json': ['.json'] } }],
    });
    await linkBackupHandle(h);
  } catch (e) {
    if (e?.name !== 'AbortError') toast('Não foi possível usar esse arquivo.', 'error');
  }
}

async function chooseExistingBackupFile() {
  try {
    const [h] = await window.showOpenFilePicker({ types: [{ description: 'Backup do Brick Check', accept: { 'application/json': ['.json'] } }] });
    if ((await h.requestPermission({ mode: 'readwrite' })) !== 'granted') { toast('Sem permissão para gravar nesse arquivo.', 'error'); return; }
    if (!(await readBackupFile(h))) { toast('Esse arquivo não é um backup do Brick Check.', 'error'); return; }
    await linkBackupHandle(h);
  } catch (e) {
    if (e?.name !== 'AbortError') toast('Não foi possível usar esse arquivo.', 'error');
  }
}

/** Depois de liberar a permissão: se o navegador estiver vazio e o arquivo tiver dados, oferece restaurar. */
async function checkBackupFile() {
  const existing = await readBackupFile(autoBackup.handle);
  if (existing?.sets.length && !state.sets.length) {
    autoBackup.blockEmpty = true;
    setBackupStatus('ok');
    const ok = await confirmDialog({
      title: 'Restaurar sua coleção?',
      text: `Os dados deste navegador estão vazios, mas o arquivo de backup <b>${esc(autoBackup.handle.name)}</b> tem <b>${existing.sets.length}</b> conjuntos${existing.exportedAt ? ` (salvo em ${fmtWhen(existing.exportedAt)})` : ''}.`,
      ok: 'Restaurar',
    });
    if (ok) { restoreBackup(existing); toast('Coleção restaurada do arquivo.', 'ok'); }
    else setBackupStatus('paused'); // não grava por cima até você decidir
    return;
  }
  setBackupStatus('ok');
}

async function resumeAutoBackup() {
  try {
    if ((await autoBackup.handle.requestPermission({ mode: 'readwrite' })) !== 'granted') { toast('Permissão negada — o backup continua pausado.', 'error'); return; }
    await checkBackupFile();
    if (autoBackup.status === 'ok' && state.sets.length && (await writeAutoBackup())) toast('Backup automático reativado.', 'ok');
  } catch {
    setBackupStatus('error');
  }
}

async function unlinkAutoBackup() {
  clearTimeout(autoBackupTimer);
  autoBackup.handle = null;
  await manualDb.kvDel('backupHandle').catch(() => {});
  setBackupStatus('off');
  toast('Backup automático desligado. O arquivo continua onde estava.');
}

async function initAutoBackup() {
  if (!fsSupported) return;
  const h = await manualDb.kvGet('backupHandle').catch(() => null);
  if (!h) return;
  autoBackup.handle = h;
  const perm = await h.queryPermission({ mode: 'readwrite' }).catch(() => 'denied');
  if (perm === 'granted') await checkBackupFile();
  else {
    setBackupStatus('paused');
    if (!state.sets.length) autoBackup.blockEmpty = true;
  }
}

function choiceDialog({ title, text, options }) {
  return new Promise((resolve) => {
    state.confirmResolve = resolve;
    openModal(`
      ${modalHead(title)}
      <p>${text}</p>
      <div class="modal-actions">
        <button class="btn" data-action="close-modal">Cancelar</button>
        ${options.map((o) => `<button class="btn ${o.cls || ''}" data-action="choice" data-v="${esc(o.v)}">${esc(o.label)}</button>`).join('')}
      </div>`, { onClose: () => { const r = state.confirmResolve; state.confirmResolve = null; r?.(null); } });
  });
}

/* ----- Zoom de peça ----- */

function openZoom(uid, key) {
  const s = findSet(uid);
  const p = findPart(s, key);
  if (!p) return;
  const link = p.url || `https://rebrickable.com/parts/${encodeURIComponent(p.partNum)}/`;
  openModal(`
    ${modalHead(p.name)}
    <div class="lightbox">
      ${p.img ? `<img src="${esc(p.img)}" alt="${esc(p.name)}" referrerpolicy="no-referrer">` : ''}
      <div class="p-meta" style="justify-content:center;margin-bottom:12px">
        <span class="code">${esc(p.partNum)}</span>
        <span class="color"><i class="dot ${p.isTrans ? 'trans' : ''}" style="background:#${esc(p.rgb)}"></i>${esc(p.colorName)}</span>
        ${p.elementId ? `<span class="code">elemento ${esc(p.elementId)}</span>` : ''}
        <span>${p.have}/${p.qty}</span>
      </div>
      ${p.bulk || (p.custom && !p.url) ? '' : `<a href="${esc(link)}" target="_blank" rel="noopener">Ver no Rebrickable ${icon('ext')}</a>`}
    </div>`);
}

/* ============================== Editor de modelos ============================== */

function openBuildEditor(setNum, id) {
  const s = state.sets.find((x) => x.uid === state.view.uid) || state.sets.find((x) => x.setNum === setNum);
  if (!s) return;
  const existing = id ? findBuild(setNum, id) : null;
  const parts = s.parts.filter((p) => !p.isSpare);
  state.editor = {
    uid: s.uid,
    setNum,
    id: existing?.id || null,
    need: existing ? { ...existing.need } : Object.fromEntries(parts.map((p) => [p.key, p.qty])),
    unmatched: existing?.unmatched ? [...existing.unmatched] : [],
    query: '',
    filter: 'all',
  };
  const defaultName = `Modelo ${String.fromCharCode(66 + buildsOf(setNum).length)}`; // Modelo B, C, D…
  openModal(`
    ${modalHead(existing ? 'Editar modelo de montagem' : 'Cadastrar modelo de montagem')}
    <p class="help">Este modelo vale para todas as cópias de <b>${esc(setNum)} ${esc(s.name)}</b>. Use o manual do modelo e diga quantas unidades de cada peça ele usa — peças com 0 ficam de fora da contagem. Dica: “Zerar todas” e depois buscar peça por peça.</p>
    <label class="field"><span>Nome do modelo</span><input class="input" id="be-name" maxlength="40" placeholder="Ex.: Cavalo-marinho" value="${esc(existing?.name || defaultName)}"></label>

    <details class="import-box" ${existing ? '' : 'open'}>
      <summary>${icon('upload')} Importar a lista de peças de um arquivo (opcional)</summary>
      <ol class="help">
        <li>Abra <a href="https://rebrickable.com/sets/${encodeURIComponent(setNum)}/" target="_blank" rel="noopener">${esc(setNum)} no Rebrickable</a> e role até <b>Alternate Builds</b> — os modelos oficiais B/C costumam estar lá.</li>
        <li>No modelo escolhido, vá em <b>Inventory → Export Parts → Rebrickable CSV</b>.</li>
        <li>Escolha o arquivo baixado ou cole o conteúdo abaixo. Formato: <code>Part,Color,Quantity</code> (cor pelo ID ou nome).</li>
      </ol>
      <textarea class="input be-csv" id="be-csv" rows="4" placeholder="Part,Color,Quantity&#10;3001,15,2&#10;3023,1,4"></textarea>
      <div class="row" style="flex-wrap:wrap;margin-top:8px">
        <input type="file" id="be-file" accept=".csv,.txt,text/csv,text/plain" hidden>
        <button class="btn" data-action="be-pick-file">${icon('file')} Escolher arquivo</button>
        <button class="btn dark" data-action="be-import">Importar lista colada</button>
      </div>
    </details>

    <div id="be-unmatched"></div>
    <div class="toolbar be-toolbar">
      <label class="search">${icon('search')}<input id="be-q" type="search" placeholder="Buscar peça, código ou cor" aria-label="Buscar peça"></label>
      <div class="seg" id="be-filter"></div>
      <div class="row">
        <button class="btn" data-action="be-all">Usar todas</button>
        <button class="btn" data-action="be-none">Zerar todas</button>
      </div>
    </div>
    <p class="be-summary" id="be-summary"></p>
    <div class="be-list" id="be-list"></div>
    <div class="modal-actions">
      ${existing ? `<button class="btn danger-text" data-action="be-delete" style="margin-right:auto">${icon('trash')} Excluir modelo</button>` : ''}
      <button class="btn" data-action="close-modal">Cancelar</button>
      <button class="btn primary" data-action="be-save">${icon('check')} Salvar modelo</button>
    </div>`, { wide: true, onClose: () => { state.editor = null; } });

  $('#be-q').addEventListener('input', (e) => { state.editor.query = e.target.value; refreshEditor(); });
  $('#be-file').addEventListener('change', async (e) => {
    const f = e.target.files?.[0];
    if (f) importBuildCsv(await f.text());
    e.target.value = '';
  });
  refreshEditor();
}

function editorParts() {
  const ed = state.editor;
  return findSet(ed.uid).parts.filter((p) => !p.isSpare);
}

function refreshEditor() {
  const ed = state.editor;
  if (!ed || !$('#be-list')) return;
  const s = findSet(ed.uid);
  const parts = editorParts();
  const usedTypes = parts.filter((p) => ed.need[p.key] > 0).length;
  const usedTotal = parts.reduce((n, p) => n + (ed.need[p.key] || 0), 0);
  const boxTotal = parts.reduce((n, p) => n + p.qty, 0);
  $('#be-summary').innerHTML = `Este modelo usa <b>${usedTotal}</b> peças (${usedTypes} de ${parts.length} tipos). A caixa tem ${boxTotal}.`;
  $('#be-filter').innerHTML = [['all', 'Todas'], ['used', 'Usadas'], ['unused', 'Não usadas']]
    .map(([k, l]) => `<button class="${ed.filter === k ? 'active' : ''}" data-action="be-filter" data-v="${k}">${l}</button>`).join('');

  const outside = ed.unmatched.reduce((n, u) => n + u.qty, 0);
  $('#be-unmatched').innerHTML = ed.unmatched.length ? `
    <div class="notice">${icon('alert')}<div>
      <b>${outside} peças da lista importada não existem no inventário desta caixa</b> (peça/cor diferente). Elas não entram na contagem e o modelo mostra “fora da caixa”.
      <div class="help" style="margin-top:4px">${ed.unmatched.slice(0, 12).map((u) => `${u.qty}× ${esc(u.partNum)} cor ${esc(u.color)}`).join(' · ')}${ed.unmatched.length > 12 ? ' …' : ''}</div>
      <button class="btn" style="margin-top:8px" data-action="be-clear-unmatched">Ignorar essas peças</button>
    </div></div>` : '';

  const q = norm(ed.query);
  const rows = parts.filter((p) => {
    const n = ed.need[p.key] || 0;
    if (ed.filter === 'used' && !n) return false;
    if (ed.filter === 'unused' && n) return false;
    return !q || norm(`${p.name} ${p.partNum} ${p.colorName}`).includes(q);
  });
  $('#be-list').innerHTML = rows.length ? rows.map((p) => {
    const n = ed.need[p.key] || 0;
    const t = spareTwin(s, p);
    const box = p.qty + (t ? t.qty : 0);
    return `
      <div class="be-row ${n ? '' : 'off'}">
        <div class="p-img">${p.img ? `<img src="${esc(p.img)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ''}</div>
        <div class="p-info">
          <div class="p-name" title="${esc(p.name)}">${esc(p.name)}</div>
          <div class="p-meta"><span class="code">${esc(p.partNum)}</span><span class="color"><i class="dot ${p.isTrans ? 'trans' : ''}" style="background:#${esc(p.rgb)}"></i>${esc(p.colorName)}</span><span>caixa: ${box}</span></div>
        </div>
        <div class="p-ctrl">
          <button class="round" data-action="be-dec" data-key="${esc(p.key)}" ${n <= 0 ? 'disabled' : ''} aria-label="Usa uma a menos">${icon('minus')}</button>
          <span class="count"><b>${n}</b></span>
          <button class="round" data-action="be-inc" data-key="${esc(p.key)}" aria-label="Usa uma a mais">${icon('plus')}</button>
          <button class="btn be-toggle" data-action="be-toggle" data-key="${esc(p.key)}">${n ? 'Não usa' : 'Usa todas'}</button>
        </div>
      </div>`;
  }).join('') : '<p class="empty-inline">Nenhuma peça neste filtro.</p>';
}

/** Lê CSV do Rebrickable (Part,Color,Quantity[,Is Spare]) ou listas parecidas e monta o "need" do modelo. */
function importBuildCsv(text) {
  const ed = state.editor;
  if (!ed) return;
  const lines = String(text || '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  if (!lines.length) { toast('Cole a lista ou escolha um arquivo.', 'error'); return; }
  const sep = lines[0].includes('\t') ? '\t' : (lines[0].split(';').length > lines[0].split(',').length ? ';' : ',');
  let rows = lines.map((l) => l.split(sep).map((c) => c.trim().replace(/^"|"$/g, '')));

  let iPart = 0, iColor = 1, iQty = 2, iSpare = -1;
  const head = rows[0].map(norm);
  if (head.some((c) => /^(part|part_num|part num|codigo|peca)$/.test(c))) {
    const find = (re) => head.findIndex((c) => re.test(c));
    iPart = find(/^(part|part_num|part num|codigo)$/);
    iColor = find(/^(color|color_id|colour|cor)$/);
    iQty = find(/^(quantity|qty|quantidade|necessario)$/);
    iSpare = find(/spare|reserva/);
    rows = rows.slice(1);
    if (iPart < 0 || iColor < 0 || iQty < 0) { toast('Não encontrei as colunas Part, Color e Quantity.', 'error'); return; }
  }

  const parts = editorParts();
  const need = {};
  const unmatched = [];
  let ok = 0;
  for (const r of rows) {
    const partNum = r[iPart];
    const color = r[iColor] ?? '';
    const qty = parseInt(r[iQty], 10);
    if (!partNum || !(qty > 0)) continue;
    if (iSpare >= 0 && /^(true|1|sim|yes|y)$/i.test(r[iSpare] || '')) continue; // reservas não contam
    const p = parts.find((x) => x.partNum === partNum && (String(x.colorId) === color || norm(x.colorName) === norm(color)));
    if (p) { need[p.key] = (need[p.key] || 0) + qty; ok += qty; }
    else {
      const u = unmatched.find((x) => x.partNum === partNum && x.color === color);
      if (u) u.qty += qty; else unmatched.push({ partNum, color, qty });
    }
  }
  if (!ok && !unmatched.length) { toast('Nenhuma linha válida encontrada.', 'error'); return; }
  ed.need = need;
  ed.unmatched = unmatched;
  ed.filter = 'all';
  refreshEditor();
  const out = unmatched.reduce((n, u) => n + u.qty, 0);
  toast(`${ok} peças importadas${out ? ` · ${out} não estão nesta caixa` : ''}.`, out ? '' : 'ok');
}

function saveBuild() {
  const ed = state.editor;
  const name = $('#be-name').value.trim();
  if (!name) { toast('Dê um nome ao modelo.', 'error'); $('#be-name').focus(); return; }
  const need = Object.fromEntries(Object.entries(ed.need).filter(([, n]) => n > 0));
  if (!Object.keys(need).length) { toast('O modelo precisa usar pelo menos uma peça.', 'error'); return; }
  const list = state.builds[ed.setNum] ||= [];
  const clash = list.find((b) => b.id !== ed.id && norm(b.name) === norm(name));
  if (clash || norm(name) === norm('Caixa completa')) { toast('Já existe um modelo com esse nome.', 'error'); return; }
  const data = { name, need, unmatched: ed.unmatched, updatedAt: Date.now() };
  const existing = ed.id && list.find((b) => b.id === ed.id);
  if (existing) Object.assign(existing, data);
  else {
    const id = newId();
    list.push({ id, ...data });
    autoAttachForNewBuild(ed.setNum, id); // em segundo plano (3 em 1)
  }
  save();
  closeModal();
  toast(existing ? 'Modelo atualizado.' : `Modelo “${name}” cadastrado. Selecione-o para usar nesta cópia.`, 'ok');
  refreshView();
}

async function deleteBuild() {
  const ed = state.editor;
  const b = findBuild(ed.setNum, ed.id);
  if (!b) return;
  const users = state.sets.filter((s) => s.setNum === ed.setNum && s.buildId === b.id);
  const ok = await confirmDialog({
    title: 'Excluir modelo?',
    text: `O modelo <b>${esc(b.name)}</b> será excluído${users.length ? ` e ${users.length} ${users.length === 1 ? 'cópia volta' : 'cópias voltam'} a contar a caixa completa` : ''}.`,
    ok: 'Excluir', danger: true,
  });
  if (!ok) return;
  state.builds[ed.setNum] = buildsOf(ed.setNum).filter((x) => x.id !== b.id);
  if (!state.builds[ed.setNum].length) delete state.builds[ed.setNum];
  users.forEach((s) => { s.buildId = null; });
  const mk = manualKey(ed.setNum, b.id);
  manualDb.del(mk).catch(() => {});
  state.manualKeys.delete(mk);
  save(); refreshView(); toast('Modelo excluído.');
}

/* ============================== Exportar para o Rebrickable ==============================
 * A API do Rebrickable não dá acesso a MOCs (removido em 2020). Então o Brick Check exporta as peças que a
 * cópia TEM agora (normais + reservas, sem as que faltam) no formato "Rebrickable CSV"; importada como Part List
 * no Rebrickable, a página Build mostra quais MOCs dá pra montar e o que falta em cada um. */

function ownedPartsCsv(s) {
  const map = new Map();
  for (const p of s.parts) {
    if (!(p.have > 0)) continue;
    const k = `${p.partNum}|${p.colorId}`;
    map.set(k, { partNum: p.partNum, colorId: p.colorId, qty: (map.get(k)?.qty || 0) + p.have });
  }
  const rows = [...map.values()];
  const lines = ['Part,Color,Quantity', ...rows.map((r) => `${r.partNum},${r.colorId},${r.qty}`)];
  return { csv: lines.join('\r\n'), types: rows.length, total: rows.reduce((n, r) => n + r.qty, 0) };
}

function openRbExport(uid) {
  const s = findSet(uid);
  if (!s) return;
  const { types, total } = ownedPartsCsv(s);
  const st = statsFor(s, null);
  const setUrl = `https://rebrickable.com/sets/${encodeURIComponent(s.setNum)}/`;
  openModal(`
    ${modalHead('Ver MOCs possíveis no Rebrickable')}
    <p class="help">O Rebrickable não libera os MOCs para outros apps, mas a página <b>Build</b> dele faz a conta: você envia as peças que tem e ele mostra quais MOCs dá pra montar e o que falta em cada um.</p>
    <div class="rb-file">
      ${icon('file')}
      <div><b>${esc(s.setNum)} ${esc(displayName(s))}</b><br><span class="help">${total} peças que esta cópia tem agora (${types} tipos, reservas incluídas)${st.missing ? ` · as ${st.missing} que faltam ficam de fora` : ''}</span></div>
      <button class="btn primary" data-action="rb-download" data-set="${esc(s.uid)}">${icon('download')} Baixar arquivo</button>
    </div>
    <ol class="rb-steps">
      <li>Clique em <b>Baixar arquivo</b> acima.</li>
      <li>Entre no <a href="https://rebrickable.com/" target="_blank" rel="noopener">Rebrickable</a> com a sua conta (é grátis).</li>
      <li>Vá em <b>My LEGO → Parts</b> (peças avulsas), clique em <b>Add new Part List</b> e dê um nome, ex.: <i>${esc(`${s.setNum} ${packLabel(s)}`)}</i>.</li>
      <li>Dentro da lista, use <b>Import Parts</b> e escolha o arquivo baixado (formato <b>Rebrickable CSV</b>).</li>
      <li>Abra a página <a href="https://rebrickable.com/build/" target="_blank" rel="noopener"><b>Build</b></a>, escolha <b>MOCs</b> e ordene pela porcentagem. Em cada MOC dá pra ver as peças que faltam.</li>
      <li>Achou um? Na página do MOC, baixe o <b>Rebrickable CSV</b> e importe em <b>Cadastrar modelo</b> aqui no Brick Check.</li>
    </ol>
    <div class="notice">${icon('alert')}<div>O Build considera <b>tudo</b> o que está na sua conta do Rebrickable (conjuntos e listas de peças). Para ver só esta cópia, deixe só esta lista ativa nas configurações do Build. Para outra cópia, exporte de novo e troque a lista.</div></div>
    <p class="help" style="margin:0">Atalho: <a href="${esc(setUrl)}" target="_blank" rel="noopener">${esc(s.setNum)} no Rebrickable</a> (aba Alternate Builds).</p>
    <div class="modal-actions"><button class="btn" data-action="close-modal">Fechar</button></div>`, { wide: true });
}

function downloadRbCsv(uid) {
  const s = findSet(uid);
  if (!s) return;
  const { csv, types } = ownedPartsCsv(s);
  if (!types) { toast('Esta cópia não tem nenhuma peça marcada.', 'error'); return; }
  download(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${slug(`${s.setNum} ${packLabel(s)} pecas rebrickable`)}.csv`);
  toast('Arquivo baixado. Agora importe no Rebrickable.', 'ok');
}

/* ============================== Conjuntos de outras marcas (TUDO etc.) ==============================
 * Sem inventário no Rebrickable: você informa o total de peças e anota só as que faltam. O conjunto tem
 * uma linha "Outras peças" (total − anotadas) e uma linha por peça anotada (qty = quantas foram anotadas,
 * have = quantas já apareceram). Assim a contagem, a aba Faltando, as exportações e a verificação funcionam
 * igual aos conjuntos LEGO. */

const OTHERS_KEY = 'others|0|0';
const isCustom = (s) => !!s?.custom;
const isCustomNum = (n) => state.sets.some((s) => s.setNum === n && s.custom);
const setCode = (s) => (s.custom ? [s.brand, s.ref].filter(Boolean).join(' · ') || 'Outra marca' : s.setNum);
const othersPart = (s) => findPart(s, OTHERS_KEY);
const listedQty = (s) => s.parts.reduce((n, p) => n + (p.key === OTHERS_KEY ? 0 : p.qty), 0);

/* ----- Cores: lista oficial do Rebrickable (nomes em inglês) ----- */

const COLORS_KEY = 'brickcheck.colors.v2'; // v2: inclui os IDs do BrickLink (para as cores sugeridas pela foto)
const UNKNOWN_COLOR = { id: -1, name: 'Unknown / not sure', rgb: 'cccccc', isTrans: false };
/** Usadas enquanto a lista completa não chega (sem chave / sem internet). IDs do Rebrickable. */
const BASE_COLORS = [
  [0, 'Black', '05131D'], [15, 'White', 'FFFFFF'], [71, 'Light Bluish Gray', 'A0A5A9'], [72, 'Dark Bluish Gray', '6C6E68'],
  [4, 'Red', 'C91A09'], [320, 'Dark Red', '720E0F'], [25, 'Orange', 'FE8A18'], [14, 'Yellow', 'F2CD37'],
  [2, 'Green', '237841'], [10, 'Bright Green', '4B9F4A'], [27, 'Lime', 'BBE90B'], [1, 'Blue', '0055BF'],
  [73, 'Medium Blue', '5A93DB'], [272, 'Dark Blue', '0A3463'], [70, 'Reddish Brown', '582A12'], [19, 'Tan', 'E4CD9E'],
  [28, 'Dark Tan', '958A73'], [47, 'Trans-Clear', 'FCFCFC', true],
].map(([id, name, rgb, isTrans]) => ({ id, name, rgb, isTrans: !!isTrans }));
const COMMON_COLOR_IDS = BASE_COLORS.map((c) => c.id);
/** Nomes da versão anterior (em português) → nome no Rebrickable. */
const LEGACY_COLORS = {
  Branco: 'White', Preto: 'Black', 'Cinza claro': 'Light Bluish Gray', 'Cinza escuro': 'Dark Bluish Gray', Vermelho: 'Red',
  'Vermelho escuro': 'Dark Red', Laranja: 'Orange', Amarelo: 'Yellow', Verde: 'Green', 'Verde-limão': 'Lime', 'Verde claro': 'Bright Green',
  Azul: 'Blue', 'Azul claro': 'Medium Blue', 'Azul-marinho': 'Dark Blue', Marrom: 'Reddish Brown', Bege: 'Tan',
  Rosa: 'Bright Pink', Roxo: 'Magenta', 'Lilás': 'Lavender', Dourado: 'Pearl Gold', Prateado: 'Flat Silver',
  Transparente: 'Trans-Clear', 'Transparente colorido': '', 'Outra / não sei': '',
};

let rbColors = (() => {
  const c = loadJSON(COLORS_KEY, null);
  return c?.list?.length ? c.list : BASE_COLORS;
})();
let colorsLoading = null;

const colorById = (id) => (Number(id) === -1 ? UNKNOWN_COLOR : rbColors.find((c) => c.id === Number(id)) || null);

/** Baixa a lista completa de cores do Rebrickable uma vez (guardada por 30 dias). */
function ensureColors() {
  const cached = loadJSON(COLORS_KEY, null);
  if (cached?.list?.length && Date.now() - cached.at < 30 * 864e5) return Promise.resolve(false);
  if (!state.settings.apiKey) return Promise.resolve(false);
  colorsLoading ||= apiFetch('/colors/', { page_size: 1000 }).then((d) => {
    const list = d.results
      .filter((c) => c.id >= 0 && c.id !== 9999 && !c.name.startsWith('['))
      .map((c) => ({ id: c.id, name: c.name, rgb: c.rgb, isTrans: !!c.is_trans, bl: c.external_ids?.BrickLink?.ext_ids || [] }));
    if (!list.length) return false;
    rbColors = list;
    localStorage.setItem(COLORS_KEY, JSON.stringify({ at: Date.now(), list }));
    migrateCustomColors();
    return true;
  }).catch(() => false).finally(() => { colorsLoading = null; });
  return colorsLoading;
}

/** Peças anotadas antes da troca de cores: converte o nome em português e corrige o ID. */
function migrateCustomColors() {
  let changed = false;
  for (const s of state.sets) {
    if (!s.custom) continue;
    for (const p of s.parts) {
      if (!p.custom) continue;
      if (p.colorName in LEGACY_COLORS) {
        const en = LEGACY_COLORS[p.colorName];
        const c = (en && rbColors.find((x) => x.name === en)) || null;
        Object.assign(p, c ? { colorId: c.id, colorName: c.name, rgb: c.rgb, isTrans: c.isTrans }
          : { colorId: -1, colorName: en || UNKNOWN_COLOR.name });
        changed = true;
      } else if (p.colorId === -1 && p.colorName !== UNKNOWN_COLOR.name) {
        const c = rbColors.find((x) => x.name === p.colorName);
        if (c) { Object.assign(p, { colorId: c.id, rgb: c.rgb, isTrans: c.isTrans }); changed = true; }
      }
    }
  }
  if (changed) save();
}
migrateCustomColors();

function colorOptions(selId = -1) {
  const sel = Number(selId);
  const opt = (c) => `<option value="${c.id}" ${c.id === sel ? 'selected' : ''}>${esc(c.name)}</option>`;
  const common = COMMON_COLOR_IDS.map((id) => rbColors.find((c) => c.id === id)).filter(Boolean);
  const rest = rbColors.filter((c) => !COMMON_COLOR_IDS.includes(c.id)).sort((a, b) => collator.compare(a.name, b.name));
  return `${opt(UNKNOWN_COLOR)}
    <optgroup label="Most common">${common.map(opt).join('')}</optgroup>
    ${rest.length ? `<optgroup label="All colors">${rest.map(opt).join('')}</optgroup>` : ''}`;
}

/** Atualiza as listas de cor abertas quando a lista completa chega. */
function refreshColorSelects() {
  document.querySelectorAll('select.cm-color').forEach((sel) => { const v = sel.value; sel.innerHTML = colorOptions(v); });
}

/* ----- Busca da peça pelo código ----- */

const partLookups = new Map();
const colorImgs = new Map();

/** Código → peça do Rebrickable. Aceita número da peça (3001, 3069b) ou número de elemento LEGO (300121), que já traz a cor. */
function lookupPart(code) {
  const c = code.trim();
  if (!c) return Promise.resolve(null);
  if (partLookups.has(c.toLowerCase())) return partLookups.get(c.toLowerCase());
  const pr = (async () => {
    if (/^\d{6,8}$/.test(c)) {
      try {
        const e = await apiFetch(`/elements/${encodeURIComponent(c)}/`);
        const col = e.color ? { id: e.color.id, name: e.color.name, rgb: e.color.rgb, isTrans: !!e.color.is_trans } : null;
        return { partNum: e.part.part_num, name: e.part.name, img: e.element_img_url || e.part_img_url || e.part.part_img_url || '', url: e.part.part_url || '', elementId: c, color: col };
      } catch (err) { if (err.code !== 'NOT_FOUND') throw err; }
    }
    try {
      const p = await apiFetch(`/parts/${encodeURIComponent(c)}/`);
      return { partNum: p.part_num, name: p.name, img: p.part_img_url || '', url: p.part_url || '', elementId: '', color: null };
    } catch (err) { if (err.code !== 'NOT_FOUND') throw err; }
    return null;
  })();
  partLookups.set(c.toLowerCase(), pr);
  pr.catch(() => partLookups.delete(c.toLowerCase()));
  return pr;
}

/** Imagem da peça na cor escolhida (null se ela não existe nessa cor). */
function partColorImg(partNum, colorId) {
  if (!partNum || !(colorId >= 0)) return Promise.resolve(null);
  const k = `${partNum}|${colorId}`;
  if (!colorImgs.has(k)) {
    const pr = apiFetch(`/parts/${encodeURIComponent(partNum)}/colors/${colorId}/`)
      .then((d) => d.part_img_url || null)
      .catch((err) => { if (err.code === 'NOT_FOUND') return null; colorImgs.delete(k); throw err; });
    colorImgs.set(k, pr);
  }
  return colorImgs.get(k);
}

/* ----- Peças anotadas ----- */

function newOthers(qty) {
  return { key: OTHERS_KEY, partNum: '', name: 'Outras peças (não anotadas)', img: '', url: '', colorId: -1, colorName: 'várias cores', rgb: 'dddddd', isTrans: false, elementId: '', isSpare: false, qty, have: qty, bulk: true };
}

function colorFields(colorId) {
  const c = colorById(colorId) || UNKNOWN_COLOR;
  return { colorId: c.id, colorName: c.name, rgb: c.rgb, isTrans: c.isTrans };
}

function newCustomPiece({ name, colorId, code, qty, img = '', url = '', elementId = '' }) {
  return { key: `c-${newId()}|0|0`, partNum: code || '', name, img, url, ...colorFields(colorId), elementId, isSpare: false, qty, have: 0, custom: true };
}

/** Anota uma peça que falta: sai das "outras peças" (que estavam contadas como presentes). */
function addCustomPiece(s, data) {
  const o = othersPart(s);
  const free = o ? o.qty : 0;
  if (data.qty > free) throw new Error(`Só restam ${free} peças não anotadas neste conjunto (total ${s.numParts}).`);
  const p = newCustomPiece(data);
  o.qty -= p.qty;
  o.have = Math.max(0, o.have - p.qty);
  s.parts.push(p);
  return p;
}

/* Formulário de peça: o mesmo bloco serve para as linhas do cadastro e para o "Anotar peça que falta".
 * O que veio do Rebrickable fica em data-* no próprio bloco ([data-piece]). */

function pieceThumb(img, rgb) {
  return img ? `<img src="${esc(img)}" alt="" referrerpolicy="no-referrer">` : `<i class="dot" style="background:#${esc(rgb || 'cccccc')}"></i>`;
}

function pieceFormRow(r = {}) {
  const col = colorById(r.colorId ?? -1) || UNKNOWN_COLOR;
  return `
    <div class="cm-row" data-piece data-pn="${esc(r.partNum || '')}" data-img="${esc(r.img || '')}" data-url="${esc(r.url || '')}" data-el="${esc(r.elementId || '')}" data-code="${esc(r.code || '')}" data-auto="">
      <span class="cm-thumb">${pieceThumb(r.img, col.rgb)}</span>
      <span class="cm-code-wrap"><input class="input cm-code" placeholder="Código" maxlength="20" value="${esc(r.code || '')}" aria-label="Código da peça" autocomplete="off" spellcheck="false"><button class="icon-btn cm-cam" data-action="cm-photo" aria-label="Buscar pela foto" title="Buscar pela foto">${icon('camera')}</button></span>
      <input class="input cm-name" placeholder="Descrição (ex.: braço curvo)" maxlength="80" value="${esc(r.name || '')}" aria-label="Descrição">
      <select class="input cm-color" aria-label="Cor">${colorOptions(col.id)}</select>
      <input class="input cm-qty" type="number" min="1" max="999" value="${r.qty || 1}" aria-label="Quantas faltam">
      <button class="icon-btn" data-action="cm-row-del" aria-label="Tirar esta linha">${icon('x')}</button>
      <small class="cm-info"></small>
      <div class="cm-pick"></div>
    </div>`;
}

function readPiece(el) {
  const typed = el.querySelector('.cm-code').value.trim();
  const found = el.dataset.pn && el.dataset.code === typed;
  return {
    name: el.querySelector('.cm-name').value.trim(),
    colorId: Number(el.querySelector('.cm-color').value),
    code: found ? el.dataset.pn : typed,
    img: found ? el.dataset.img : '',
    url: found ? el.dataset.url : '',
    elementId: found ? el.dataset.el : '',
    qty: Math.max(0, parseInt(el.querySelector('.cm-qty').value, 10) || 0),
  };
}

function readPieceRows() {
  return [...document.querySelectorAll('#cm-rows [data-piece]')].map(readPiece).filter((r) => r.name || r.code);
}

function setPieceInfo(el, html, kind = '') {
  const info = el.querySelector('.cm-info');
  info.className = `cm-info ${kind}`;
  info.innerHTML = html;
}

/** Código digitado → busca no Rebrickable e preenche descrição, imagem (e cor, se for número de elemento). */
async function onPieceCode(el) {
  const input = el.querySelector('.cm-code');
  const code = input.value.trim();
  if (code === (el.dataset.code ?? '')) return;
  el.dataset.code = code;
  Object.assign(el.dataset, { pn: '', img: '', base: '', url: '', el: '' });
  if (!code) { setPieceInfo(el, ''); updatePieceThumb(el); return; }
  if (!state.settings.apiKey) { setPieceInfo(el, 'Configure a chave da API para buscar a peça pelo código.', 'muted'); return; }
  setPieceInfo(el, 'Buscando no Rebrickable…', 'muted');
  let r;
  try { r = await lookupPart(code); } catch (e) { if (el.dataset.code === code) setPieceInfo(el, esc(e.message), 'bad'); return; }
  if (el.dataset.code !== code) return; // o código mudou enquanto buscava
  if (!r) {
    setPieceInfo(el, 'Código não encontrado no Rebrickable. A peça fica anotada com a sua descrição.', 'muted');
    updatePieceThumb(el);
    return;
  }
  applyPart(el, r, `${icon('check')} <b>${esc(r.partNum)}</b> · ${esc(r.name)}${r.elementId && r.color ? ` · ${esc(r.color.name)}` : ''}`);
}

/** Preenche o bloco da peça com o que veio do Rebrickable (pelo código ou pela foto). */
function applyPart(el, r, infoHtml) {
  const nameIn = el.querySelector('.cm-name');
  const codeIn = el.querySelector('.cm-code');
  if (codeIn.value.trim() !== r.partNum) codeIn.value = r.partNum;
  el.dataset.code = r.partNum;
  Object.assign(el.dataset, { pn: r.partNum, img: r.img, base: r.img, url: r.url, el: r.elementId || '' });
  if (!nameIn.value.trim() || nameIn.value.trim() === el.dataset.auto) { nameIn.value = r.name; el.dataset.auto = r.name; }
  if (r.color) setPieceColor(el, r.color);
  setPieceInfo(el, infoHtml, 'ok');
  updatePieceThumb(el, !r.color || !r.elementId);
}

function setPieceColor(el, color) {
  const sel = el.querySelector('.cm-color');
  if (!rbColors.some((c) => c.id === color.id)) rbColors.push(color);
  if (![...sel.options].some((o) => Number(o.value) === color.id)) sel.innerHTML = colorOptions(color.id);
  sel.value = String(color.id);
}

/** Mostra a peça na cor escolhida (ou só a bolinha da cor, sem código). */
async function updatePieceThumb(el, fetchColor = true) {
  const thumb = el.querySelector('.cm-thumb');
  const col = colorById(el.querySelector('.cm-color').value) || UNKNOWN_COLOR;
  const pn = el.dataset.pn;
  if (!pn) { thumb.innerHTML = pieceThumb('', col.rgb); return; }
  thumb.innerHTML = pieceThumb(el.dataset.img, col.rgb);
  if (!fetchColor || col.id < 0 || !state.settings.apiKey) return;
  const want = `${pn}|${col.id}`;
  el.dataset.want = want;
  const img = await partColorImg(pn, col.id).catch(() => null);
  if (el.dataset.want !== want) return;
  el.dataset.img = img || el.dataset.base || el.dataset.img; // não existe nessa cor: volta à imagem genérica
  thumb.innerHTML = pieceThumb(el.dataset.img, col.rgb);
}

document.addEventListener('change', (e) => {
  const el = e.target.closest?.('[data-piece]');
  if (!el) return;
  if (e.target.matches('.cm-code')) onPieceCode(el);
  else if (e.target.matches('.cm-color')) { updatePieceThumb(el); if (el._photo) renderPick(el); }
});
document.addEventListener('input', debounce((e) => {
  const el = e.target.closest?.('[data-piece]');
  if (el && e.target.matches('.cm-code') && document.body.contains(el)) onPieceCode(el);
}, 700));

/* ----- Reconhecer a peça por foto (Brickognize) -----
 * A foto vai para a API pública do Brickognize, que devolve as peças mais parecidas (IDs do BrickLink) e as
 * cores prováveis. Depois o ID é convertido para a peça do Rebrickable. Sem chave do Rebrickable, fica o
 * código e o nome do BrickLink. */

const BRICKOGNIZE_URL = 'https://api.brickognize.com/predict/parts/';
const PHOTO_AUTO_PICK = 0.7; // a partir desta certeza a primeira sugestão já é preenchida

/** Fotos de celular são grandes: reduz para no máximo 1280 px antes de enviar. */
async function shrinkImage(file, max = 1280) {
  try {
    const bmp = await createImageBitmap(file);
    const k = Math.min(1, max / Math.max(bmp.width, bmp.height));
    if (k === 1 && file.size < 1.5e6 && /jpe?g|png|webp/i.test(file.type)) { bmp.close?.(); return file; }
    const c = document.createElement('canvas');
    c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(bmp, 0, 0, c.width, c.height);
    bmp.close?.();
    return (await new Promise((r) => c.toBlob(r, 'image/jpeg', 0.9))) || file;
  } catch { return file; } // formato que o navegador não abre (ex.: HEIC): manda como está
}

async function recognizePhoto(file) {
  const img = await shrinkImage(file);
  const fd = new FormData();
  fd.append('query_image', img, /png/i.test(img.type) ? 'foto.png' : 'foto.jpg');
  const qs = new URLSearchParams({ top_k_items: 6, min_similarity_items: 0.25, predict_color: true, top_k_colors: 3, min_similarity_colors: 0.2 });
  let res;
  try { res = await fetch(`${BRICKOGNIZE_URL}?${qs}`, { method: 'POST', body: fd }); } catch { throw new Error('Sem conexão com o serviço de reconhecimento (Brickognize). Verifique a internet.'); }
  if (res.status === 413) throw new Error('A foto é grande demais. Tente outra.');
  if (res.status === 429) throw new Error('Muitas fotos seguidas. Espere alguns segundos e tente de novo.');
  if (!res.ok) throw new Error(`O reconhecimento falhou (erro ${res.status}). Tente outra foto.`);
  const d = await res.json();
  const items = (d.items || []).map((it) => ({ blId: it.id, name: String(it.name || '').replace(/\s+/g, ' ').trim(), img: it.img_url || '', score: it.score || 0 }));
  return { items, colors: d.colors || [] };
}

/** Cor do BrickLink → cor do Rebrickable (pelo ID; se a lista ainda não tem IDs, pelo nome). */
function colorFromBl(blId, name) {
  const id = Number(blId);
  return rbColors.find((c) => c.bl?.includes(id)) || rbColors.find((c) => norm(c.name) === norm(name)) || null;
}

const blParts = new Map();
/** Peça do BrickLink → peça do Rebrickable. */
function resolveBlPart(it) {
  if (!state.settings.apiKey) return Promise.resolve({ partNum: it.blId, name: it.name, img: it.img, url: '', elementId: '', color: null, bl: true });
  if (!blParts.has(it.blId)) {
    const pr = (async () => {
      const d = await apiFetch('/parts/', { bricklink_id: it.blId, page_size: 5 }).catch((e) => { if (e.code === 'NOT_FOUND') return null; throw e; });
      let p = d?.results?.find((x) => x.part_num === it.blId) || d?.results?.[0];
      if (!p) p = await apiFetch(`/parts/${encodeURIComponent(it.blId)}/`).catch((e) => { if (e.code === 'NOT_FOUND') return null; throw e; });
      return p ? { partNum: p.part_num, name: p.name, img: p.part_img_url || it.img, url: p.part_url || '', elementId: '', color: null }
        : { partNum: it.blId, name: it.name, img: it.img, url: '', elementId: '', color: null, bl: true };
    })();
    blParts.set(it.blId, pr);
    pr.catch(() => blParts.delete(it.blId));
  }
  return blParts.get(it.blId);
}

let photoTarget = null;
function pickPhoto(el) {
  photoTarget = el;
  let inp = $('#photo-in');
  if (!inp) {
    inp = Object.assign(document.createElement('input'), { type: 'file', accept: 'image/*', id: 'photo-in', hidden: true });
    inp.addEventListener('change', () => {
      const f = inp.files?.[0];
      inp.value = '';
      if (f && photoTarget && document.body.contains(photoTarget)) photoSearch(photoTarget, f);
    });
    document.body.append(inp);
  }
  inp.click();
}

const pct = (x) => `${Math.round(x * 100)}%`;

async function photoSearch(el, file) {
  if (!/^image\//.test(file.type) && file.type) { toast('Escolha uma imagem.', 'error'); return; }
  const run = (el._photoRun = (el._photoRun || 0) + 1);
  if (el._shot) URL.revokeObjectURL(el._shot);
  el._shot = URL.createObjectURL(file);
  el._photo = null;
  renderPick(el, { loading: true });
  let r;
  try {
    [r] = await Promise.all([recognizePhoto(file), ensureColors()]);
    r.colors = r.colors.map((c) => ({ ...c, rb: colorFromBl(c.id, c.name) })).filter((c) => c.rb); // lista de cores pode ter chegado agora
  } catch (e) {
    if (run === el._photoRun) renderPick(el, { error: e.message });
    return;
  }
  if (run !== el._photoRun || !document.body.contains(el)) return;
  el._photo = r;
  if (!r.items.length) { renderPick(el, { error: 'Não reconheci nenhuma peça nesta foto. Tente com uma peça só, fundo liso e boa luz.' }); return; }
  renderPick(el);
  if (r.items[0].score >= PHOTO_AUTO_PICK) choosePhotoItem(el, 0, true);
}

async function choosePhotoItem(el, i, auto = false) {
  const it = el._photo?.items[i];
  if (!it) return;
  el._photo.chosen = i;
  renderPick(el);
  setPieceInfo(el, 'Buscando a peça no Rebrickable…', 'muted');
  let r;
  try { r = await resolveBlPart(it); } catch (e) { setPieceInfo(el, esc(e.message), 'bad'); return; }
  if (el._photo?.chosen !== i) return;
  el._photo.open = false;
  // cor: a sugerida pela foto, só se você ainda não escolheu uma
  const sel = el.querySelector('.cm-color');
  const top = el._photo.colors[0];
  const color = Number(sel.value) === -1 && top && top.score >= 0.5 ? top.rb : null; // abaixo de 50% é chute: deixa você escolher
  const note = auto ? 'pela foto' : 'escolhida';
  applyPart(el, { ...r, color }, `${icon('camera')} <b>${esc(r.partNum)}</b> · ${esc(r.name)} <span class="cm-score">${note} · ${pct(it.score)} de certeza</span>${r.bl ? ' <span class="cm-score">(código do BrickLink)</span>' : ''}`);
  renderPick(el);
}

function renderPick(el, { loading = false, error = '' } = {}) {
  const box = el.querySelector('.cm-pick');
  if (!box) return;
  const shot = el._shot ? `<img class="cm-shot" src="${esc(el._shot)}" alt="Sua foto">` : '';
  const close = `<button class="icon-btn" data-action="cm-pick-close" aria-label="Fechar sugestões" title="Fechar">${icon('x')}</button>`;
  if (loading) { box.innerHTML = `<div class="cm-pick-head">${shot}<span><span class="mini-spin"></span> Reconhecendo a peça na foto…</span></div>`; return; }
  if (error) { box.innerHTML = `<div class="cm-pick-head">${shot}<span class="bad">${esc(error)}</span>${close}</div>`; return; }
  const r = el._photo;
  if (!r) { box.innerHTML = ''; return; }
  const sel = Number(el.querySelector('.cm-color').value);
  const low = r.items[0].score < 0.5;
  const open = r.chosen == null || r.open;
  const more = r.items.length > 1 ? `<button class="link-btn" data-action="cm-pick-more">${open ? 'Esconder sugestões' : `Não é essa? Ver outras ${r.items.length - 1} sugestões`}</button>` : '';
  box.innerHTML = `
    <div class="cm-pick-head">${shot}<span>${r.chosen == null ? '<b>Qual destas é a peça?</b> Toque para escolher.' : more}${low ? ' <span class="bad">Pouca certeza: talvez não seja nenhuma destas. Tente outra foto (uma peça só, fundo liso, boa luz).</span>' : ''}</span>${close}</div>
    ${open ? `<div class="cm-cands">${r.items.map((it, i) => `
      <button class="cm-cand ${r.chosen === i ? 'on' : ''}" data-action="cm-pick" data-i="${i}" title="${esc(it.name)}">
        <span class="cm-cand-img">${it.img ? `<img src="${esc(it.img)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ''}</span>
        <b>${esc(it.blId)}</b><span class="cm-cand-name">${esc(it.name)}</span><em>${pct(it.score)}</em>
      </button>`).join('')}</div>` : ''}
    ${r.colors.length ? `<div class="cm-colors"><span>Cor provável:</span>${r.colors.map((c) => `
      <button class="chip-btn ${sel === c.rb.id ? 'on' : ''}" data-action="cm-pick-color" data-id="${c.rb.id}"><i class="dot ${c.rb.isTrans ? 'trans' : ''}" style="background:#${esc(c.rb.rgb)}"></i>${esc(c.rb.name)} <em>${pct(c.score)}</em></button>`).join('')}
      <small>a cor pela foto é só um palpite</small></div>` : ''}`;
}

function closePick(el) {
  el._photoRun = (el._photoRun || 0) + 1;
  el._photo = null;
  if (el._shot) { URL.revokeObjectURL(el._shot); el._shot = null; }
  el.querySelector('.cm-pick').innerHTML = '';
}

/** Colar (Ctrl+V) uma imagem com o formulário aberto: vai para a peça em foco (ou a última linha). */
document.addEventListener('paste', (e) => {
  if (!state.modal) return;
  const file = [...(e.clipboardData?.items || [])].find((x) => x.kind === 'file' && x.type.startsWith('image/'))?.getAsFile();
  if (!file) return;
  const el = document.activeElement?.closest?.('[data-piece]') || $('.cp-form') || [...document.querySelectorAll('#cm-rows [data-piece]')].pop();
  if (!el) return;
  e.preventDefault();
  photoSearch(el, file);
});
/* Arrastar uma imagem para cima da peça. */
document.addEventListener('dragover', (e) => {
  const el = e.target.closest?.('[data-piece]');
  if (el && [...(e.dataTransfer?.items || [])].some((x) => x.kind === 'file')) { e.preventDefault(); el.classList.add('drop'); }
});
document.addEventListener('dragleave', (e) => e.target.closest?.('[data-piece]')?.classList.remove('drop'));
document.addEventListener('drop', (e) => {
  const el = e.target.closest?.('[data-piece]');
  if (!el) return;
  const file = [...(e.dataTransfer?.files || [])].find((f) => f.type.startsWith('image/'));
  el.classList.remove('drop');
  if (!file) return;
  e.preventDefault();
  photoSearch(el, file);
});

function openCustomAdd() {
  openModal(`
    ${modalHead('Adicionar conjunto de outra marca')}
    <p class="help">Para conjuntos que não estão no Rebrickable (TUDO, por exemplo). Informe o total de peças da caixa e anote <b>só as que faltam</b>. As outras contam como presentes.</p>
    <div class="cm-grid">
      <label class="field"><span>Marca</span><input class="input" id="cm-brand" value="TUDO" maxlength="30"></label>
      <label class="field"><span>Nome do conjunto</span><input class="input" id="cm-name" placeholder="Ex.: Dragão em Movimento" maxlength="60" autofocus></label>
      <label class="field"><span>Código (opcional)</span><input class="input" id="cm-ref" placeholder="Ex.: 24NT067" maxlength="20"></label>
      <label class="field"><span>Total de peças</span><input class="input" id="cm-total" type="number" min="1" max="20000" placeholder="Ex.: 585"></label>
      <label class="field"><span>Pacote</span><input class="input" id="cm-pack" type="number" min="1" max="999" placeholder="Automático"></label>
      <label class="field"><span>Observação (opcional)</span><input class="input" id="cm-nick" maxlength="40"></label>
    </div>
    <h3 class="sub-h">Peças que faltam</h3>
    <div class="cm-head"><span></span><span>Código</span><span>Descrição</span><span>Cor</span><span>Faltam</span><span></span></div>
    <div id="cm-rows">${pieceFormRow()}</div>
    <button class="btn" data-action="cm-row-add">${icon('plus')} Mais uma peça</button>
    <p class="help" style="margin-top:8px">Com o código (ex.: 3001, ou o número do elemento LEGO), a descrição e a imagem vêm do Rebrickable. Não sabe o código? Toque na câmera ${icon('camera')} e tire uma foto da peça (ou do desenho no manual), ou cole uma imagem com Ctrl+V. Sem código, escreva só a descrição. Não falta nada? Deixe as linhas em branco. Dá para anotar mais peças depois, na página do conjunto.</p>
    <div class="modal-actions">
      <button class="btn" data-action="close-modal">Cancelar</button>
      <button class="btn primary" data-action="cm-save">${icon('check')} Adicionar conjunto</button>
    </div>`, { wide: true });
  $('#cm-name').focus();
  ensureColors().then((ok) => ok && refreshColorSelects());
}

function saveCustomSet() {
  const brand = $('#cm-brand').value.trim();
  const name = $('#cm-name').value.trim();
  const ref = $('#cm-ref').value.trim();
  const total = parseInt($('#cm-total').value, 10) || 0;
  const pack = parseInt($('#cm-pack').value, 10) > 0 ? parseInt($('#cm-pack').value, 10) : null;
  const nickname = $('#cm-nick').value.trim();
  if (!name) { toast('Dê um nome ao conjunto.', 'error'); $('#cm-name').focus(); return; }
  if (!(total > 0)) { toast('Informe o total de peças da caixa.', 'error'); $('#cm-total').focus(); return; }
  const rows = readPieceRows();
  if (rows.some((r) => !r.name)) { toast('Toda peça anotada precisa de uma descrição.', 'error'); return; }
  if (rows.some((r) => !r.qty)) { toast('Informe quantas faltam de cada peça.', 'error'); return; }
  const sum = rows.reduce((n, r) => n + r.qty, 0);
  if (sum > total) { toast(`As peças anotadas (${sum}) passam do total (${total}).`, 'error'); return; }

  const setNum = ref || `${brand || 'Outra marca'} ${name}`;
  const clash = state.sets.find((x) => x.setNum === setNum && !x.custom);
  if (clash) { toast('Já existe um conjunto LEGO com esse código.', 'error'); return; }
  const s = {
    uid: newId(), setNum, name, year: null, img: '', numParts: total, themeId: null,
    custom: true, brand, ref, nickname, pack: pack || nextFreePack(setNum, new Set()), manualOk: {}, addedAt: Date.now(),
    parts: [newOthers(total)],
  };
  for (const r of rows) addCustomPiece(s, r);
  state.sets.push(s);
  save();
  closeModal();
  toast(`${name} adicionado em ${packLabel(s)} · ${total} peças${sum ? ` · ${sum} faltando` : ''}`, 'ok');
  location.hash = `#/set/${s.uid}`;
  refreshView();
}

/** Anotar mais uma peça que falta (página do conjunto) ou editar uma já anotada. */
function openCustomPiece(uid, key) {
  const s = findSet(uid);
  const p = key ? findPart(s, key) : null;
  state.cmPiece = { uid, key: p?.key || null };
  const looked = !!(p && (p.img || p.url));
  const col = colorById(p?.colorId ?? -1) || UNKNOWN_COLOR;
  openModal(`
    ${modalHead(p ? 'Editar peça anotada' : 'Anotar peça que falta')}
    <p class="help"><b>${esc(displayName(s))}</b> · ${othersPart(s)?.qty ?? 0} peças ainda não anotadas.</p>
    <div class="cp-form" data-piece data-pn="${esc(looked ? p.partNum : '')}" data-img="${esc(p?.img || '')}" data-url="${esc(p?.url || '')}" data-el="${esc(p?.elementId || '')}" data-code="${esc(p?.partNum || '')}" data-auto="">
      <span class="cm-thumb">${pieceThumb(p?.img, col.rgb)}</span>
      <div class="cm-grid">
        <label class="field"><span>Código (opcional)</span><span class="cm-code-wrap"><input class="input cm-code" id="cp-code" maxlength="20" placeholder="Ex.: 3001" value="${esc(p?.partNum || '')}" autocomplete="off" spellcheck="false"><button class="icon-btn cm-cam" data-action="cm-photo" aria-label="Buscar pela foto" title="Buscar pela foto">${icon('camera')}</button></span></label>
        <label class="field"><span>Cor</span><select class="input cm-color" id="cp-color">${colorOptions(col.id)}</select></label>
      </div>
      <small class="cm-info">${looked ? '' : `Digite o número da peça (ou do elemento) ou toque na câmera ${icon('camera')} para buscar pela foto.`}</small>
      <div class="cm-pick"></div>
      <label class="field"><span>Descrição</span><input class="input cm-name" id="cp-name" maxlength="80" placeholder="Ex.: braço curvo" value="${esc(p?.name || '')}"></label>
      <label class="field"><span>${p ? 'Quantidade anotada' : 'Quantas faltam'}</span><input class="input cm-qty" id="cp-qty" type="number" min="1" max="999" value="${p?.qty || 1}"></label>
    </div>
    ${p ? `<p class="help">Já apareceram ${p.have} de ${p.qty}. Use o <b>+</b> na lista quando encontrar.</p>` : ''}
    <div class="modal-actions">
      ${p ? `<button class="btn danger-text" data-action="cp-del" style="margin-right:auto">${icon('trash')} Tirar da lista</button>` : ''}
      <button class="btn" data-action="close-modal">Cancelar</button>
      <button class="btn primary" data-action="cp-save">${icon('check')} ${p ? 'Salvar' : 'Anotar'}</button>
    </div>`);
  $('#cp-code').focus();
  ensureColors().then((ok) => ok && refreshColorSelects());
}

function saveCustomPiece() {
  const { uid, key } = state.cmPiece || {};
  const s = findSet(uid);
  if (!s) return;
  const d = readPiece($('.cp-form'));
  if (!d.name) { toast('Escreva uma descrição para a peça.', 'error'); $('#cp-name').focus(); return; }
  if (!(d.qty > 0)) { toast('A quantidade precisa ser pelo menos 1.', 'error'); return; }
  const o = othersPart(s);
  try {
    if (key) {
      const p = findPart(s, key);
      const delta = d.qty - p.qty;
      if (delta > o.qty) throw new Error(`Só restam ${o.qty} peças não anotadas neste conjunto.`);
      o.qty -= delta;
      o.have = Math.min(o.qty, Math.max(0, o.have - delta));
      Object.assign(p, { name: d.name, partNum: d.code, img: d.img, url: d.url, elementId: d.elementId, ...colorFields(d.colorId), qty: d.qty, have: Math.min(p.have, d.qty) });
    } else addCustomPiece(s, d);
  } catch (e) { toast(e.message, 'error'); return; }
  save(); closeModal(); refreshView();
  toast(key ? 'Peça atualizada.' : `Anotado: faltam ${d.qty}× ${d.name}.`, 'ok');
}

async function deleteCustomPiece() {
  const { uid, key } = state.cmPiece || {};
  const s = findSet(uid);
  const p = findPart(s, key);
  if (!p) return;
  const ok = await confirmDialog({ title: 'Tirar da lista?', text: `<b>${esc(p.name)}</b> sai da lista e as ${p.qty} peças voltam a contar como presentes.`, ok: 'Tirar da lista', danger: true });
  if (!ok) return;
  const o = othersPart(s);
  o.qty += p.qty;
  o.have += p.qty;
  s.parts = s.parts.filter((x) => x !== p);
  save(); refreshView(); toast('Peça tirada da lista.');
}

/** Editar nome, marca, código e total (vale para todas as cópias do mesmo conjunto). */
function openCustomEdit(uid) {
  const s = findSet(uid);
  openModal(`
    ${modalHead('Editar conjunto')}
    <p class="help">Vale para todas as cópias deste conjunto.</p>
    <div class="cm-grid">
      <label class="field"><span>Marca</span><input class="input" id="ce-brand" maxlength="30" value="${esc(s.brand || '')}"></label>
      <label class="field"><span>Nome do conjunto</span><input class="input" id="ce-name" maxlength="60" value="${esc(s.name)}"></label>
      <label class="field"><span>Código (opcional)</span><input class="input" id="ce-ref" maxlength="20" value="${esc(s.ref || '')}"></label>
      <label class="field"><span>Total de peças</span><input class="input" id="ce-total" type="number" min="1" max="20000" value="${s.numParts}"></label>
    </div>
    <div class="modal-actions">
      <button class="btn" data-action="close-modal">Cancelar</button>
      <button class="btn primary" data-action="ce-save" data-set="${esc(s.uid)}">${icon('check')} Salvar</button>
    </div>`);
}

function saveCustomEdit(uid) {
  const s = findSet(uid);
  const name = $('#ce-name').value.trim();
  const total = parseInt($('#ce-total').value, 10) || 0;
  if (!name) { toast('Dê um nome ao conjunto.', 'error'); return; }
  const copies = state.sets.filter((x) => x.setNum === s.setNum && x.custom);
  const maxListed = Math.max(...copies.map(listedQty));
  if (total < maxListed) { toast(`O total não pode ser menor que as peças anotadas (${maxListed}).`, 'error'); return; }
  for (const x of copies) {
    const delta = total - x.numParts;
    const o = othersPart(x);
    o.qty += delta;
    o.have = Math.min(o.qty, Math.max(0, o.have + delta));
    Object.assign(x, { name, brand: $('#ce-brand').value.trim(), ref: $('#ce-ref').value.trim(), numParts: total });
  }
  save(); closeModal(); refreshView(); toast('Conjunto atualizado.', 'ok');
}

/* ============================== Manuais (PDF) ==============================
 * Os PDFs ficam no IndexedDB (o localStorage é pequeno demais), um por modelo:
 * chave "31140-1::main" para o modelo principal e "31140-1::<id do modelo>" para os alternativos. */

const PDFLIB_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js';

const manualDb = (() => {
  let dbp;
  const open = () => (dbp ||= new Promise((resolve, reject) => {
    const req = indexedDB.open('brickcheck', 2);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains('manuals')) db.createObjectStore('manuals');
      if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv'); // configurações que não cabem no localStorage
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => { dbp = null; reject(req.error); };
  }));
  const run = async (mode, fn, store = 'manuals') => {
    const db = await open();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, mode);
      const req = fn(tx.objectStore(store));
      tx.oncomplete = () => resolve(req?.result);
      tx.onerror = tx.onabort = () => reject(tx.error || new Error('Falha no armazenamento'));
    });
  };
  return {
    get: (k) => run('readonly', (st) => st.get(k)),
    put: (k, v) => run('readwrite', (st) => st.put(v, k)),
    del: (k) => run('readwrite', (st) => st.delete(k)),
    keys: () => run('readonly', (st) => st.getAllKeys()),
    clear: () => run('readwrite', (st) => st.clear()),
    kvGet: (k) => run('readonly', (st) => st.get(k), 'kv'),
    kvPut: (k, v) => run('readwrite', (st) => st.put(v, k), 'kv'),
    kvDel: (k) => run('readwrite', (st) => st.delete(k), 'kv'),
  };
})();

const manualKey = (setNum, buildId) => `${setNum}::${buildId || 'main'}`;
const manualCount = (setNum) => [...state.manualKeys].filter((k) => k.startsWith(`${setNum}::`)).length;
const fmtSize = (b) => (b > 1048576 ? `${(b / 1048576).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} MB` : `${Math.max(1, Math.round(b / 1024))} KB`);

function loadScript(url, globalName) {
  if (window[globalName]) return Promise.resolve(window[globalName]);
  loadScript.cache ||= {};
  return (loadScript.cache[url] ||= new Promise((resolve, reject) => {
    const sc = document.createElement('script');
    sc.src = url;
    sc.onload = () => resolve(window[globalName]);
    sc.onerror = () => { delete loadScript.cache[url]; reject(new Error('Não foi possível carregar uma biblioteca (sem internet?).')); };
    document.head.appendChild(sc);
  }));
}

async function openManuals() {
  const s = findSet(state.view.uid);
  const opts = [null, ...buildsOf(s.setNum)];
  state.manualCache = new Map();
  state.legoMap = null;
  try {
    const items = await Promise.all(opts.map((b) => manualDb.get(manualKey(s.setNum, b?.id))));
    opts.forEach((b, i) => state.manualCache.set(manualKey(s.setNum, b?.id), items[i] || null));
  } catch {
    toast('O navegador bloqueou o armazenamento de arquivos (modo anônimo?).', 'error');
  }
  renderManuals();
}

function renderManuals() {
  const s = findSet(state.view.uid);
  const opts = [null, ...buildsOf(s.setNum)];
  openModal(`
    ${modalHead('Manuais de instrução')}
    <p class="help">O PDF do manual de cada modelo de <b>${esc(s.setNum)} ${esc(s.name)}</b>. Os arquivos ficam salvos neste navegador e valem para todas as cópias.</p>
    <div class="manual-list">${opts.map((b) => manualRow(s, b)).join('')}</div>
    ${buildsOf(s.setNum).length || isCustom(s) ? '' : '<p class="help" style="margin-top:12px">Cadastre os modelos alternativos em “Modelo de montagem” para guardar o manual de cada um.</p>'}
    ${isCustom(s) ? '' : '<h3 class="sub-h">Manuais oficiais da LEGO</h3><div id="lego-bi"></div>'}
    <input type="file" id="manual-file" accept="application/pdf,.pdf" hidden>`, { replace: !!$('.manual-list') || !!$('.a4-grid') });
  $('#manual-file').addEventListener('change', uploadManual);
  renderLegoSection();
}

/* ----- Manuais oficiais da LEGO -----
 * A página pública de instruções da LEGO lista os livretos (PDF) de cada conjunto e o CDN deles libera CORS,
 * então dá pra baixar direto do navegador. Cada livreto pode ser atribuído a um modelo; vários livretos
 * no mesmo modelo são juntados em um PDF só. */

const LEGO_BI_KEY = 'brickcheck.legobi.v1';
const CREATOR_3IN1_THEME = 672; // tema "Creator 3-in-1" no Rebrickable
state.legoBI = loadJSON(LEGO_BI_KEY, {});

const is3in1 = (s) => Number(s.themeId) === CREATOR_3IN1_THEME;
const bookletLabel = (b) => (b.extra ? 'Livreto extra' : `Livreto ${b.seq}/${b.total}`);

function parseLegoBooklets(html) {
  const start = html.indexOf('"buildingInstructions":[');
  if (start < 0) return [];
  const chunk = html.slice(start, html.indexOf(']', start)).replace(/\\u002F/gi, '/');
  return chunk.split('"__typename":"BuildingInstruction"').slice(1).map((p, i) => {
    const g = (re) => (p.match(re) || [])[1] || '';
    const url = g(/"pdfUrl":"([^"]+)"/);
    return {
      id: (url.match(/(\d+)\.pdf/) || [])[1] || String(i),
      extra: g(/"isAdditionalInfoBooklet":(true|false)/) === 'true',
      seq: Number(g(/"element":"(\d+)"/)) || i + 1,
      total: Number(g(/"total":"(\d+)"/)) || 0,
      cover: g(/"coverImage":\{[^}]*?"src":"([^"]+)"/),
      url,
      size: Number(g(/"fileSize":"(\d+)"/)) || 0,
    };
  }).filter((b) => /^https:\/\/www\.lego\.com\/cdn\//.test(b.url));
}

async function getLegoBooklets(setNum, force = false) {
  if (isCustomNum(setNum)) return []; // conjunto de outra marca: não existe no site da LEGO
  const cached = state.legoBI[setNum];
  if (cached && !force && Date.now() - cached.at < 30 * 864e5) return cached.booklets;
  const base = setNum.replace(/-\d+$/, '');
  let res;
  try {
    res = await fetch(`https://www.lego.com/en-us/service/building-instructions/${encodeURIComponent(base)}`);
  } catch {
    throw new Error('Não foi possível acessar o site da LEGO.');
  }
  if (!res.ok && res.status !== 404) throw new Error(`O site da LEGO respondeu com erro (${res.status}).`);
  const booklets = res.ok ? parseLegoBooklets(await res.text()) : [];
  state.legoBI[setNum] = { at: Date.now(), booklets };
  try { localStorage.setItem(LEGO_BI_KEY, JSON.stringify(state.legoBI)); } catch { /* só cache */ }
  return booklets;
}

/** Atribuição padrão: 3 em 1 com 3 livretos → um livreto por modelo; senão tudo no modelo principal. */
function defaultLegoMap(s, booklets) {
  const main = booklets.filter((b) => !b.extra);
  const models = [null, ...buildsOf(s.setNum)];
  const map = {};
  booklets.forEach((b) => { map[b.id] = ''; });
  if (is3in1(s) && main.length === 3) main.forEach((b, i) => { map[b.id] = models[i] !== undefined ? manualKey(s.setNum, models[i]?.id) : ''; });
  else main.forEach((b) => { map[b.id] = manualKey(s.setNum, null); });
  return map;
}

async function loadSetManualEntries(setNum) {
  const keys = [manualKey(setNum, null), ...buildsOf(setNum).map((b) => manualKey(setNum, b.id))];
  const items = await Promise.all(keys.map((k) => manualDb.get(k).catch(() => null)));
  return new Map(keys.map((k, i) => [k, items[i] || null]));
}

/** Baixa os livretos e salva um PDF por modelo conforme o mapa { idLivreto: chaveDoManual | '' }. */
async function applyLegoMap(setNum, booklets, map, onProgress = () => {}) {
  const entries = await loadSetManualEntries(setNum);
  const groups = new Map();
  for (const b of booklets) {
    const k = map[b.id];
    if (!k) continue;
    if (!groups.has(k)) groups.set(k, []);
    groups.get(k).push(b);
  }
  // modelos que tinham livretos da LEGO e não têm mais → remove
  for (const [k, e] of entries) {
    if (e?.source === 'lego' && !groups.has(k)) {
      await manualDb.del(k).catch(() => {});
      state.manualKeys.delete(k);
    }
  }
  const total = [...groups.values()].reduce((n, g) => n + g.length, 0);
  let done = 0, saved = 0;
  const base = setNum.replace(/-\d+$/, '');
  for (const [k, list] of groups) {
    const current = entries.get(k);
    const ids = list.map((b) => b.id);
    if (current?.source === 'lego' && current.booklets?.join() === ids.join()) { done += list.length; continue; }
    const parts = [];
    for (const b of list) {
      onProgress(++done, total);
      const r = await fetch(b.url);
      if (!r.ok) throw new Error(`Não foi possível baixar o ${bookletLabel(b).toLowerCase()}.`);
      parts.push(new Uint8Array(await r.arrayBuffer()));
    }
    let blob;
    if (parts.length === 1) blob = new Blob([parts[0]], { type: 'application/pdf' });
    else {
      const { PDFDocument } = await loadScript(PDFLIB_URL, 'PDFLib');
      const out = await PDFDocument.create();
      for (const bytes of parts) {
        const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
        (await out.copyPages(src, src.getPageIndices())).forEach((pg) => out.addPage(pg));
      }
      blob = new Blob([await out.save()], { type: 'application/pdf' });
    }
    const name = `LEGO ${base} - ${list.map((b) => (b.extra ? 'extra' : `livreto ${b.seq}`)).join(' + ')}.pdf`;
    const entry = { name, size: blob.size, blob, source: 'lego', booklets: ids, addedAt: Date.now() };
    await manualDb.put(k, entry);
    state.manualKeys.add(k);
    if (state.manualCache) state.manualCache.set(k, entry);
    saved++;
  }
  return saved;
}

/** Ao adicionar um conjunto: anexa o manual oficial sem perguntar (silencioso se não houver). */
async function autoAttachManuals(setNum) {
  if (manualCount(setNum)) return;
  const s = state.sets.find((x) => x.setNum === setNum);
  if (!s) return;
  try {
    const booklets = await getLegoBooklets(setNum);
    if (!booklets.length) return;
    const n = await applyLegoMap(setNum, booklets, defaultLegoMap(s, booklets));
    if (n) {
      toast(is3in1(s) && booklets.filter((b) => !b.extra).length === 3
        ? 'Manual da LEGO anexado. Os livretos dos outros modelos serão anexados quando você cadastrar os modelos.'
        : 'Manual da LEGO anexado ao conjunto.', 'ok');
      if (state.view.name === 'set') refreshSet();
    }
  } catch { /* sem manual digital ou sem internet: segue sem */ }
}

/** Ao cadastrar um modelo em um 3 em 1: anexa o próximo livreto que ainda não está em nenhum modelo. */
async function autoAttachForNewBuild(setNum, buildId) {
  const s = state.sets.find((x) => x.setNum === setNum);
  const cached = state.legoBI[setNum]?.booklets;
  if (!s || !is3in1(s) || !cached) return;
  const main = cached.filter((b) => !b.extra);
  if (main.length !== 3) return;
  try {
    const entries = await loadSetManualEntries(setNum);
    const used = new Set([...entries.values()].flatMap((e) => (e?.source === 'lego' ? e.booklets || [] : [])));
    const k = manualKey(setNum, buildId);
    if (entries.get(k)) return;
    const idx = buildsOf(setNum).findIndex((b) => b.id === buildId) + 1;
    const b = main[idx] && !used.has(main[idx].id) ? main[idx] : main.find((x) => !used.has(x.id));
    if (!b) return;
    const map = {};
    for (const [key, e] of entries) if (e?.source === 'lego') (e.booklets || []).forEach((id) => { map[id] = key; });
    map[b.id] = k;
    await applyLegoMap(setNum, cached, map);
    toast(`${bookletLabel(b)} da LEGO anexado ao novo modelo. Confira a capa em “Manual (PDF)”.`, 'ok');
    if (state.view.name === 'set') refreshSet();
  } catch { /* ignora */ }
}

async function renderLegoSection(force = false) {
  const el = $('#lego-bi');
  if (!el) return;
  const s = findSet(state.view.uid);
  el.innerHTML = '<div class="state-msg"><div class="spinner"></div>Procurando manuais no site da LEGO…</div>';
  let booklets;
  try {
    booklets = await getLegoBooklets(s.setNum, force);
  } catch (e) {
    if (!$('#lego-bi')) return;
    el.innerHTML = `<p class="help bad">${esc(e.message)}</p><button class="btn" data-action="lego-retry">${icon('rotate')} Tentar de novo</button>`;
    return;
  }
  if (!$('#lego-bi')) return;
  if (!booklets.length) {
    el.innerHTML = `<p class="help">A LEGO não tem manual digital para ${esc(s.setNum)}. Você pode enviar um PDF pelo botão acima.</p>`;
    return;
  }
  if (!state.legoMap) {
    const map = {};
    booklets.forEach((b) => { map[b.id] = ''; });
    let any = false;
    for (const [k, e] of state.manualCache) if (e?.source === 'lego') (e.booklets || []).forEach((id) => { map[id] = k; any = true; });
    state.legoMap = any ? map : defaultLegoMap(s, booklets);
  }
  const models = [null, ...buildsOf(s.setNum)];
  el.innerHTML = `
    <p class="help">${is3in1(s) ? 'Conjunto 3 em 1: normalmente cada livreto é um modelo. Confira pela capa e escolha onde salvar.' : 'Livretos com o mesmo destino são juntados em um único PDF, na ordem.'}</p>
    <div class="bi-list">${booklets.map((b) => `
      <div class="bi-row">
        <a class="bi-cover" href="${esc(b.url)}" target="_blank" rel="noopener" title="Abrir no site da LEGO">${b.cover ? `<img src="${esc(b.cover)}" alt="Capa do ${esc(bookletLabel(b))}" loading="lazy" referrerpolicy="no-referrer">` : icon('book')}</a>
        <div class="m-info"><b>${esc(bookletLabel(b))}</b><small>${b.size ? fmtSize(b.size) : ''}</small></div>
        <label class="bi-assign"><span>Salvar em</span>
          <select class="input" data-bi="${esc(b.id)}">
            ${models.map((m) => { const k = manualKey(s.setNum, m?.id); return `<option value="${esc(k)}" ${state.legoMap[b.id] === k ? 'selected' : ''}>${esc(m ? m.name : 'Modelo principal')}</option>`; }).join('')}
            <option value="" ${!state.legoMap[b.id] ? 'selected' : ''}>Não salvar</option>
          </select>
        </label>
      </div>`).join('')}
    </div>
    <div class="modal-actions" style="margin-top:12px">
      <button class="btn primary" data-action="lego-apply">${icon('download')} Baixar e salvar nos modelos</button>
    </div>`;
  el.querySelectorAll('select[data-bi]').forEach((sel) => sel.addEventListener('change', (e) => { state.legoMap[e.target.dataset.bi] = e.target.value; }));
}

async function applyLegoFromModal(btn) {
  const s = findSet(state.view.uid);
  const booklets = state.legoBI[s.setNum]?.booklets || [];
  const original = btn.innerHTML;
  btn.disabled = true;
  try {
    const n = await applyLegoMap(s.setNum, booklets, state.legoMap, (i, t) => { btn.innerHTML = `${icon('download')} Baixando ${i}/${t}…`; });
    toast(n ? 'Manuais salvos.' : 'Nada mudou — os manuais já estavam salvos assim.', 'ok');
    refreshSet();
    await openManuals();
  } catch (e) {
    toast(e.message || 'Falha ao baixar os manuais.', 'error');
    btn.disabled = false;
    btn.innerHTML = original;
  }
}

function manualRow(s, b) {
  const k = manualKey(s.setNum, b?.id);
  const m = state.manualCache.get(k);
  const data = `data-k="${esc(k)}"`;
  return `
    <div class="manual-row">
      <div class="m-icon ${m ? 'has' : ''}">${icon('book')}</div>
      <div class="m-info">
        <b>${b ? esc(b.name) : 'Modelo principal'}</b>
        <small>${m ? `${esc(m.name)} · ${fmtSize(m.size)}` : 'Nenhum PDF salvo'}</small>
      </div>
      <div class="m-actions">
        ${m ? `
          <button class="btn" data-action="manual-open" ${data}>${icon('ext')} Abrir</button>
          <button class="btn dark" data-action="manual-a4" ${data}>${icon('printer')} Exportar em A4</button>
          <button class="icon-btn" data-action="manual-upload" ${data} title="Trocar arquivo" aria-label="Trocar arquivo">${icon('upload')}</button>
          <button class="icon-btn" data-action="manual-remove" ${data} title="Remover PDF" aria-label="Remover PDF">${icon('trash')}</button>`
        : `<button class="btn primary" data-action="manual-upload" ${data}>${icon('upload')} Enviar PDF</button>`}
      </div>
    </div>`;
}

async function uploadManual(e) {
  const file = e.target.files?.[0];
  e.target.value = '';
  if (!file) return;
  const head = new Uint8Array(await file.slice(0, 5).arrayBuffer());
  if (String.fromCharCode(...head) !== '%PDF-') { toast('Esse arquivo não é um PDF.', 'error'); return; }
  const k = state.manualTarget;
  const entry = { name: file.name, size: file.size, blob: file, addedAt: Date.now() };
  try {
    await manualDb.put(k, entry);
  } catch {
    toast('Não foi possível salvar o PDF (espaço do navegador cheio?).', 'error');
    return;
  }
  state.manualCache.set(k, entry);
  state.manualKeys.add(k);
  renderManuals();
  refreshSet();
  toast('Manual salvo.', 'ok');
}

function openManualFile(k) {
  const m = state.manualCache.get(k);
  if (!m) return;
  const url = URL.createObjectURL(new Blob([m.blob], { type: 'application/pdf' }));
  const w = window.open(url, '_blank');
  if (!w) download(m.blob, m.name);
  setTimeout(() => URL.revokeObjectURL(url), 10 * 60 * 1000);
}

async function removeManual(k) {
  const m = state.manualCache.get(k);
  const ok = await confirmDialog({ title: 'Remover manual?', text: `O arquivo <b>${esc(m?.name)}</b> será apagado deste navegador.`, ok: 'Remover', danger: true });
  if (ok) {
    await manualDb.del(k).catch(() => {});
    state.manualCache.set(k, null);
    state.manualKeys.delete(k);
    refreshSet();
  }
  renderManuals();
}

/* ----- Exportar em A4 (imposição "corta e empilha") -----
 * Duas páginas do manual por lado da folha A4. Impressão frente e verso → cortar a pilha ao meio →
 * colocar a pilha da metade 1 (esquerda/de cima) sobre a da metade 2 → grampear. As páginas ficam em ordem.
 * Folha i (de S folhas): frente = [pág 2i+1 | pág 2S+2i+1], verso = [pág 2i+2 | pág 2S+2i+2].
 * Na impressora "virar na borda curta" o verso fica espelhado, então as metades do verso trocam de lugar. */

async function openA4Dialog(k, btn) {
  const m = state.manualCache.get(k);
  if (!m) return;
  const original = btn?.innerHTML;
  if (btn) { btn.disabled = true; btn.innerHTML = `${icon('printer')} Abrindo…`; }
  try {
    await openA4ForBlob(m.name, m.blob, 'manuals');
  } catch (e) {
    toast(e.message?.includes('biblioteca') ? e.message : 'Não foi possível ler este PDF.', 'error');
    if (btn) { btn.disabled = false; btn.innerHTML = original; }
  }
}

/** Abre a tela "Exportar em A4" para um PDF. back: 'manuals' volta para a janela de manuais; 'close' só fecha. */
async function openA4ForBlob(name, blob, back) {
  const PDFLib = await loadScript(PDFLIB_URL, 'PDFLib');
  const bytes = await blob.arrayBuffer();
  const src = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: true });
  const count = src.getPageCount();
  const { width, height } = src.getPage(0).getSize();
  const rot = (src.getPage(0).getRotation().angle || 0) % 180 !== 0;
  const landscape = rot ? height > width : width > height;
  state.a4 = { name, bytes, count, landscape, back, from: 1, to: count, layout: 'auto', size: 'real', marks: true };
  renderA4Dialog();
}

function a4Layout(a) {
  if (a.layout !== 'auto') return a.layout;
  return a.landscape ? 'stack' : 'side';
}

function renderA4Dialog() {
  const a = state.a4;
  const pages = Math.max(0, a.to - a.from + 1);
  const sheets = Math.ceil(pages / 4);
  const blanks = sheets * 4 - pages;
  const layout = a4Layout(a);
  const side = layout === 'side';
  openModal(`
    ${modalHead('Exportar manual em A4')}
    <p class="help"><b>${esc(a.name)}</b> · ${a.count} páginas. Gera um PDF com 2 páginas do manual em cada lado da folha, já na ordem certa para imprimir frente e verso, cortar ao meio e grampear.</p>

    <div class="a4-grid">
      <div>
        <div class="field"><span>Páginas do manual</span>
          <div class="row">
            <input class="input" type="number" id="a4-from" min="1" max="${a.count}" value="${a.from}" aria-label="Da página"> <span class="muted">até</span>
            <input class="input" type="number" id="a4-to" min="1" max="${a.count}" value="${a.to}" aria-label="Até a página">
          </div>
        </div>
        <div class="field"><span>Disposição na folha</span>
          <div class="seg a4-seg">
            ${[['auto', 'Automática'], ['side', 'Lado a lado'], ['stack', 'Uma sobre a outra']].map(([v, l]) =>
              `<button class="${a.layout === v ? 'active' : ''}" data-action="a4-set" data-f="layout" data-v="${v}">${l}</button>`).join('')}
          </div>
          <small class="help">${side ? 'Páginas lado a lado, giradas na folha (melhor para manuais em pé).' : 'A4 em pé, páginas uma sobre a outra (melhor para manuais deitados).'}</small>
        </div>
        <div class="field"><span>Tamanho das páginas</span>
          <div class="seg a4-seg">
            ${[['real', 'Tamanho original'], ['fit', 'Ampliar']].map(([v, l]) =>
              `<button class="${a.size === v ? 'active' : ''}" data-action="a4-set" data-f="size" data-v="${v}">${l}</button>`).join('')}
          </div>
          <small class="help">${a.size === 'real' ? 'Mesmo tamanho do manual impresso da LEGO (só reduz se não couber na meia folha).' : 'Aumenta as páginas até ocupar a meia folha.'}</small>
        </div>
        <div class="field"><span>Verso</span>
          <label class="checkline"><input type="checkbox" id="a4-rot" ${state.settings.a4BackRot ? 'checked' : ''}> Girar o verso 180°</label>
          <small class="help">Marque se o verso sair de cabeça para baixo na folha de teste. Fica salvo para as próximas vezes.</small>
        </div>
        <label class="checkline"><input type="checkbox" id="a4-marks" ${a.marks ? 'checked' : ''}> Marcas de corte no meio da folha</label>
      </div>
      <div class="a4-preview" aria-hidden="true">${a4PreviewSvg(side)}</div>
    </div>

    <div class="a4-steps">
      <b>${sheets} ${sheets === 1 ? 'folha' : 'folhas'} A4</b>${blanks ? ` · ${blanks} ${blanks === 1 ? 'página em branco' : 'páginas em branco'} no final` : ''}
      <ol>
        <li>Imprima <b>frente e verso</b>, virando na <b>borda longa</b>, em <b>tamanho real (100%)</b> — não use “ajustar à página” nem “livreto”.</li>
        <li>Desvire a pilha para que a <b>página 1</b> fique por cima, sem mudar a ordem das folhas.</li>
        <li>Corte a pilha inteira ao meio, nas marcas do meio da folha${a.marks && a.size === 'real' ? ' (e, se quiser, apare nas marcas dos cantos para ficar do tamanho original)' : ''}.</li>
        <li>Coloque a pilha da metade que tem a <b>página 1</b> por cima da outra metade.</li>
        <li>Grampeie na lateral esquerda. Pronto: as páginas ficam em ordem.</li>
      </ol>
      <p class="help" style="margin:0">Primeira vez nesta impressora? Imprima a <b>folha de teste</b> (1 folha, frente e verso): atrás do “1” deve estar o “2”, os dois em pé. Se o verso vier de cabeça para baixo, marque “Girar o verso 180°”.</p>
    </div>
    <div class="modal-actions">
      <button class="btn" data-action="a4-back">${a.back === 'manuals' ? `${icon('chevL')} Voltar` : 'Fechar'}</button>
      <button class="btn" data-action="a4-test">${icon('printer')} Folha de teste</button>
      <button class="btn primary" data-action="a4-generate" ${pages < 1 ? 'disabled' : ''}>${icon('download')} Gerar PDF A4</button>
    </div>`, { wide: true, replace: true });

  const clamp = (v) => Math.min(a.count, Math.max(1, parseInt(v, 10) || 1));
  $('#a4-from').addEventListener('change', (e) => { a.from = clamp(e.target.value); if (a.to < a.from) a.to = a.from; renderA4Dialog(); });
  $('#a4-to').addEventListener('change', (e) => { a.to = clamp(e.target.value); if (a.from > a.to) a.from = a.to; renderA4Dialog(); });
  $('#a4-rot').addEventListener('change', (e) => { state.settings.a4BackRot = e.target.checked; save(); });
  $('#a4-marks').addEventListener('change', (e) => { a.marks = e.target.checked; });
}

function a4PreviewSvg(side) {
  // folha 1 de um manual de 8 páginas (2 folhas): frente 1|5, verso 2|6
  const sheet = (x, label, a, b) => side
    ? `<g transform="translate(${x},10)"><rect width="120" height="85" rx="3" class="pv-sheet"/><line x1="60" y1="0" x2="60" y2="85" class="pv-cut"/>
        <text x="30" y="50" class="pv-num">${a}</text><text x="90" y="50" class="pv-num">${b}</text><text x="60" y="108" class="pv-lbl">${label}</text></g>`
    : `<g transform="translate(${x + 17},0)"><rect width="85" height="120" rx="3" class="pv-sheet"/><line x1="0" y1="60" x2="85" y2="60" class="pv-cut"/>
        <text x="42" y="36" class="pv-num">${a}</text><text x="42" y="96" class="pv-num">${b}</text><text x="42" y="136" class="pv-lbl">${label}</text></g>`;
  return `<svg viewBox="0 0 270 ${side ? 120 : 145}" role="img">
    ${sheet(0, 'Folha 1 · frente', 1, 5)}${sheet(140, 'Folha 1 · verso', 2, 6)}
  </svg><p class="help" style="text-align:center;margin:6px 0 0">Exemplo com 8 páginas: após cortar, 1‑2‑3‑4 ficam sobre 5‑6‑7‑8.</p>`;
}

/**
 * Monta o PDF A4 "corta e empilha". Todas as folhas saem EM PÉ (retrato): no modo lado a lado o conteúdo é
 * desenhado numa folha deitada e girado 90° via /Rotate, assim o driver da impressora não gira nada sozinho e
 * "borda longa" vira a folha sempre do mesmo jeito. Com a4BackRot o verso recebe +180°.
 */
async function buildA4(a, fillPage) {
  const { PDFDocument, rgb, degrees } = await loadScript(PDFLIB_URL, 'PDFLib');
  const out = await PDFDocument.create();
  const side = a4Layout(a) === 'side';
  const A4W = 595.28, A4H = 841.89, MM = 72 / 25.4;
  const W = side ? A4H : A4W, H = side ? A4W : A4H;
  const halves = side
    ? [{ x: 0, y: 0, w: W / 2, h: H }, { x: W / 2, y: 0, w: W / 2, h: H }]
    : [{ x: 0, y: H / 2, w: W, h: H / 2 }, { x: 0, y: 0, w: W, h: H / 2 }];
  const margin = 5 * MM;
  // Lado a lado: a folha (em pé) vira na borda longa, mas o manual "lê" na outra direção — então o verso vai
  // girado 180° e com as metades trocadas, para o 2 ficar atrás do 1 e em pé.
  const baseRot = side ? 90 : 0;
  const backRot = ((side ? 270 : 0) + (state.settings.a4BackRot ? 180 : 0)) % 360;
  const backHalves = side ? [halves[1], halves[0]] : halves; // backHalves[k] = o que fica atrás de halves[k]
  const grey = rgb(0.6, 0.6, 0.6);
  const line = (pg, x1, y1, x2, y2) => pg.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: 0.5, color: grey });
  const marks = (pg) => {
    const len = 16;
    if (side) { line(pg, W / 2, 0, W / 2, len); line(pg, W / 2, H - len, W / 2, H); }
    else { line(pg, 0, H / 2, len, H / 2); line(pg, W - len, H / 2, W, H / 2); }
  };
  // marcas de canto em volta da página (para aparar no tamanho original)
  const corners = (pg, r) => {
    const g = 2, l = 8;
    for (const [cx, cy, dx, dy] of [[r.x, r.y, -1, -1], [r.x + r.w, r.y, 1, -1], [r.x, r.y + r.h, -1, 1], [r.x + r.w, r.y + r.h, 1, 1]]) {
      line(pg, cx + dx * g, cy, cx + dx * (g + l), cy);
      line(pg, cx, cy + dy * g, cx, cy + dy * (g + l));
    }
  };
  const ctx = { out, rgb, W, H, side, halves, backHalves, margin, corners, a };
  const S = await fillPage(ctx, (pg, isBack) => {
    if (a.marks) marks(pg);
    pg.setRotation(degrees(isBack ? backRot : baseRot));
  });
  return { out, S };
}

async function generateA4(btn) {
  const a = state.a4;
  const original = btn.innerHTML;
  btn.disabled = true;
  btn.innerHTML = `${icon('download')} Gerando…`;
  try {
    const { PDFDocument } = await loadScript(PDFLIB_URL, 'PDFLib');
    const src = await PDFDocument.load(a.bytes, { ignoreEncryption: true });
    const indices = Array.from({ length: a.to - a.from + 1 }, (_, i) => a.from - 1 + i);
    const { out, S } = await buildA4(a, async (c, finish) => {
      const embedded = await c.out.embedPdf(src, indices);
      const S = Math.ceil(embedded.length / 4);
      const place = (pg, n, box) => {
        const emb = embedded[n];
        if (!emb) return; // página em branco de preenchimento
        const fit = Math.min((box.w - 2 * c.margin) / emb.width, (box.h - 2 * c.margin) / emb.height);
        const scale = c.a.size === 'real' ? Math.min(1, fit) : fit;
        const w = emb.width * scale, h = emb.height * scale;
        const r = { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
        pg.drawPage(emb, { x: r.x, y: r.y, width: w, height: h });
        if (c.a.marks && c.a.size === 'real') c.corners(pg, r);
      };
      for (let i = 0; i < S; i++) {
        const front = c.out.addPage([c.W, c.H]);
        place(front, 2 * i, c.halves[0]);
        place(front, 2 * S + 2 * i, c.halves[1]);
        finish(front, false);
        const back = c.out.addPage([c.W, c.H]);
        place(back, 2 * i + 1, c.backHalves[0]);
        place(back, 2 * S + 2 * i + 1, c.backHalves[1]);
        finish(back, true);
      }
      return S;
    });
    out.setTitle(`${a.name} (A4)`);
    const bytes = await out.save();
    const base = a.name.replace(/\.pdf$/i, '');
    download(new Blob([bytes], { type: 'application/pdf' }), `${slug(base)}-A4.pdf`);
    toast(`PDF A4 gerado: ${S} ${S === 1 ? 'folha' : 'folhas'}.`, 'ok');
  } catch (e) {
    console.error(e);
    toast('Não foi possível reorganizar este PDF (ele pode estar protegido).', 'error');
  } finally {
    btn.disabled = false;
    btn.innerHTML = original;
  }
}

/** Folha de teste: 1 folha frente e verso com "1"/"2" e setas, para descobrir se o verso precisa girar. */
async function generateA4Test(btn) {
  const a = state.a4;
  btn.disabled = true;
  try {
    const { StandardFonts } = await loadScript(PDFLIB_URL, 'PDFLib');
    const { out } = await buildA4(a, async (c, finish) => {
      const font = await c.out.embedFont(StandardFonts.HelveticaBold);
      const ink = c.rgb(0.1, 0.1, 0.1), red = c.rgb(0.89, 0.07, 0.04);
      const card = (pg, box, num, label) => {
        const cx = box.x + box.w / 2, cy = box.y + box.h / 2;
        const big = 120, tw = font.widthOfTextAtSize(num, big);
        pg.drawText(num, { x: cx - tw / 2, y: cy - 30, size: big, font, color: ink });
        // seta para cima
        pg.drawLine({ start: { x: cx, y: cy + 110 }, end: { x: cx, y: cy + 160 }, thickness: 6, color: red });
        pg.drawLine({ start: { x: cx - 22, y: cy + 138 }, end: { x: cx, y: cy + 162 }, thickness: 6, color: red });
        pg.drawLine({ start: { x: cx + 22, y: cy + 138 }, end: { x: cx, y: cy + 162 }, thickness: 6, color: red });
        const lw = font.widthOfTextAtSize(label, 14);
        pg.drawText(label, { x: cx - lw / 2, y: cy - 70, size: 14, font, color: ink });
      };
      const front = c.out.addPage([c.W, c.H]);
      card(front, c.halves[0], '1', 'FRENTE');
      card(front, c.halves[1], '3', 'FRENTE');
      finish(front, false);
      const back = c.out.addPage([c.W, c.H]);
      card(back, c.backHalves[0], '2', 'VERSO (atras do 1)');
      card(back, c.backHalves[1], '4', 'VERSO (atras do 3)');
      finish(back, true);
      return 1;
    });
    out.setTitle('Folha de teste A4');
    download(new Blob([await out.save()], { type: 'application/pdf' }), `folha-de-teste-A4-${a4Layout(a) === 'side' ? 'lado-a-lado' : 'uma-sobre-a-outra'}.pdf`);
    toast('Folha de teste gerada. Imprima frente e verso (borda longa, 100%).', 'ok');
  } catch (e) {
    console.error(e);
    toast('Não foi possível gerar a folha de teste.', 'error');
  } finally {
    btn.disabled = false;
  }
}

/* ============================== Conferência guiada ============================== */

function openInventoryStart() {
  const s = findSet(state.view.uid);
  if (!s) return;
  const b = activeBuild(s);
  const count = s.parts.filter((p) => !p.isSpare && rowState(s, p, b).need > 0).length;
  openModal(`
    ${modalHead('Conferir peças')}
    <p>Vamos passar pelos <b>${count}</b> tipos de peça de <b>${esc(displayName(s))}</b>${b ? ` (modelo <b>${esc(b.name)}</b>)` : ''}, um por vez, com a imagem grande para facilitar a separação.</p>
    <label class="checkline"><input type="checkbox" id="inv-reset"> Começar do zero (marcar todas como faltando e ir contando)</label>
    <label class="checkline"><input type="checkbox" id="inv-only-missing"> Mostrar só as peças que estão faltando</label>
    <p class="help">Atalhos: <kbd>←</kbd> <kbd>→</kbd> navegar · <kbd>+</kbd> <kbd>−</kbd> ajustar · <kbd>Enter</kbd> tenho todas e avança · <kbd>0</kbd> nenhuma</p>
    <div class="modal-actions">
      <button class="btn" data-action="close-modal">Cancelar</button>
      <button class="btn primary" data-action="inv-begin">Começar</button>
    </div>`);
}

function beginInventory() {
  const s = findSet(state.view.uid);
  const reset = $('#inv-reset').checked;
  const onlyMissing = $('#inv-only-missing').checked;
  const b = activeBuild(s);
  const used = s.parts.filter((p) => !p.isSpare && rowState(s, p, b).need > 0);
  if (reset) for (const p of used) changeCount(s.uid, p.key, 'none');
  const keys = used.filter((p) => { const r = rowState(s, p, b); return !onlyMissing || reset || r.have < r.need; }).map((p) => p.key);
  if (!keys.length) { closeModal(); toast('Nenhuma peça faltando para conferir.', 'ok'); return; }
  state.inv = { uid: s.uid, keys, idx: 0 };
  renderInventory();
}

function renderInventory() {
  const inv = state.inv;
  const s = findSet(inv.uid);
  const onClose = () => { state.inv = null; refreshView(); };
  if (inv.idx >= inv.keys.length) {
    const st = setStats(s);
    openModal(`
      <div class="inv inv-done">
        <div class="big">${st.missing ? '🧩' : '🎉'}</div>
        <h2>Conferência concluída</h2>
        <p class="muted" style="margin-top:8px">${st.missing ? `Faltam <b class="bad">${st.missing}</b> peças de ${st.total} (${st.pct}% completo).` : `Todas as ${st.total} peças estão aqui!`}</p>
        <div class="modal-actions" style="justify-content:center">
          <button class="btn" data-action="inv-prev">${icon('chevL')} Voltar</button>
          ${st.missing ? '<button class="btn" data-action="inv-show-missing">Ver faltantes</button>' : ''}
          <button class="btn primary" data-action="close-modal">Fechar</button>
        </div>
      </div>`, { onClose, replace: true });
    return;
  }
  const p = findPart(s, inv.keys[inv.idx]);
  const r = rowState(s, p);
  const miss = r.need - r.have;
  const pct = Math.round((inv.idx / inv.keys.length) * 100);
  openModal(`
    <div class="inv">
      <div class="inv-top">
        <span class="step">Peça ${inv.idx + 1} de ${inv.keys.length}</span>
        <div class="bar track-gray"><span style="width:${pct}%"></span></div>
        <button class="icon-btn" data-action="close-modal" aria-label="Fechar">${icon('x')}</button>
      </div>
      <div class="inv-img">${p.img ? `<img src="${esc(p.img)}" alt="" referrerpolicy="no-referrer">` : `<div class="img-ph">${icon('image')}</div>`}</div>
      <h2>${esc(p.name)}</h2>
      <div class="p-meta">
        <span class="code">${esc(p.partNum)}</span>
        <span class="color"><i class="dot ${p.isTrans ? 'trans' : ''}" style="background:#${esc(p.rgb)}"></i>${esc(p.colorName)}</span>
      </div>
      <div class="inv-count">
        <button class="round" data-action="inv-dec" ${r.have <= 0 ? 'disabled' : ''} aria-label="Menos uma">${icon('minus')}</button>
        <div class="num ${miss > 0 ? 'bad' : ''}">${r.have}<small> / ${r.need}</small></div>
        <button class="round" data-action="inv-inc" ${r.have >= r.max ? 'disabled' : ''} aria-label="Mais uma">${icon('plus')}</button>
      </div>
      <div class="inv-quick">
        <button class="btn" data-action="inv-none">Não tenho nenhuma</button>
        <button class="btn primary lg" data-action="inv-all">${icon('check')} Tenho todas e próxima</button>
      </div>
      <div class="inv-nav">
        <button class="btn ghost" data-action="inv-prev" ${inv.idx === 0 ? 'disabled' : ''}>${icon('chevL')} Anterior</button>
        <button class="btn ghost" data-action="inv-next">Próxima ${icon('chevR')}</button>
      </div>
      <p class="kbd-hint"><kbd>←</kbd> <kbd>→</kbd> navegar · <kbd>+</kbd> <kbd>−</kbd> ajustar · <kbd>Enter</kbd> tenho todas · <kbd>0</kbd> nenhuma · <kbd>Esc</kbd> sair</p>
    </div>`, { onClose, replace: true });
}

function invAction(op) {
  const inv = state.inv;
  if (!inv) return;
  const key = inv.keys[inv.idx];
  if (op === 'next') inv.idx = Math.min(inv.keys.length, inv.idx + 1);
  else if (op === 'prev') inv.idx = Math.max(0, inv.idx - 1);
  else if (key) {
    if (op === 'all') { changeCount(inv.uid, key, 'full'); inv.idx++; }
    else changeCount(inv.uid, key, op);
  }
  renderInventory();
}

/* ============================== Exportação ============================== */

function exportRows(scope) {
  if (scope === 'set') {
    const s = findSet(state.view.uid);
    const b = activeBuild(s);
    const rows = s.parts
      .map((p) => { const r = rowState(s, p, b); return { s, p, have: r.have, need: r.need }; })
      .filter((r) => !b || (!r.p.isSpare && r.need > 0));
    return { title: `${s.setNum} ${displayName(s)}${b ? ` — modelo ${b.name}` : ''}`, file: `${s.setNum}${s.pack ? '-pacote-' + s.pack : ''}${b ? '-' + b.name : ''}`, rows };
  }
  return { title: 'Peças faltando', file: 'pecas-faltando', rows: allMissing() };
}

const slug = (t) => norm(t).replace(/[^a-z0-9-]+/g, '-').replace(/-+/g, '-').replace(/^-|-$/g, '') || 'brick-check';

function download(blob, filename) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

function exportCSV(scope) {
  const { file, rows } = exportRows(scope);
  const header = ['Conjunto', 'Nome do conjunto', 'Pacote', 'Observação', 'Modelo', 'Peça', 'Código', 'Elemento', 'Cor', 'Necessário', 'Tenho', 'Faltando', 'Reserva', 'Imagem'];
  const cell = (v) => { const t = String(v ?? ''); return /[";\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t; };
  const lines = [header, ...rows.map(({ s, p, have, need }) => [s.setNum, s.name, s.pack || '', s.nickname, buildLabel(activeBuild(s)), p.name, p.partNum, p.elementId, p.colorName, need, have, Math.max(0, need - have), p.isSpare ? 'sim' : '', p.img])]
    .map((r) => r.map(cell).join(';'));
  // BOM + ";" para abrir certinho no Excel em português
  download(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }), `${slug(file)}.csv`);
}

let excelJsPromise;
function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  excelJsPromise ||= new Promise((resolve, reject) => {
    const sc = document.createElement('script');
    sc.src = EXCELJS_URL;
    sc.onload = () => resolve(window.ExcelJS);
    sc.onerror = () => { excelJsPromise = null; reject(new Error('Não foi possível carregar o gerador de Excel.')); };
    document.head.appendChild(sc);
  });
  return excelJsPromise;
}

/** O CDN do Rebrickable não libera CORS, então as miniaturas passam por um proxy de redimensionamento. */
async function imageAsBase64(url) {
  if (!url) return null;
  const proxied = `https://images.weserv.nl/?url=${encodeURIComponent(url.replace(/^https?:\/\//, ''))}&w=96&h=96&fit=contain&bg=white&output=png`;
  try {
    const res = await fetch(proxied);
    if (!res.ok) return null;
    const buf = new Uint8Array(await res.arrayBuffer());
    let bin = '';
    for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    return btoa(bin);
  } catch { return null; }
}

async function exportXLSX(scope, btn) {
  const { title, file, rows } = exportRows(scope);
  if (!rows.length) { toast('Nada para exportar.', 'error'); return; }
  const original = btn.innerHTML;
  btn.disabled = true;
  try {
    btn.innerHTML = `${icon('sheet')} Preparando…`;
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Brick Check';
    const ws = wb.addWorksheet('Peças', { views: [{ state: 'frozen', ySplit: 2 }] });
    ws.columns = [
      { key: 'img', width: 11 }, { key: 'name', width: 46 }, { key: 'code', width: 16 }, { key: 'color', width: 22 },
      { key: 'set', width: 40 }, { key: 'qty', width: 12 }, { key: 'have', width: 10 }, { key: 'miss', width: 11 },
    ];
    ws.mergeCells('A1:H1');
    ws.getCell('A1').value = `Brick Check — ${title}`;
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getRow(1).height = 24;
    const head = ws.getRow(2);
    head.values = ['Imagem', 'Peça', 'Código', 'Cor', 'Conjunto', 'Necessário', 'Tenho', 'Faltando'];
    head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    head.eachCell((c) => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE3120B' } }; c.alignment = { vertical: 'middle' }; });
    head.height = 20;

    // baixa as imagens com concorrência limitada
    const uniq = [...new Set(rows.map((r) => r.p.img).filter(Boolean))];
    const images = new Map();
    let done = 0, next = 0;
    const worker = async () => {
      while (next < uniq.length) {
        const u = uniq[next++];
        images.set(u, await imageAsBase64(u));
        btn.innerHTML = `${icon('sheet')} Imagens ${++done}/${uniq.length}`;
      }
    };
    await Promise.all(Array.from({ length: 6 }, worker));

    const imgIds = new Map();
    rows.forEach(({ s, p, have, need }, i) => {
      const r = ws.getRow(i + 3);
      const miss = Math.max(0, need - have);
      const ab = activeBuild(s);
      r.values = ['', p.name + (p.isSpare ? ' (reserva)' : ''), p.partNum, p.colorName, `${s.setNum} ${displayName(s)}${ab ? ` · ${ab.name}` : ''}`, need, have, miss];
      r.height = 48;
      r.alignment = { vertical: 'middle', wrapText: true };
      if (miss > 0 && !p.isSpare) {
        r.eachCell((c) => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFDF1EF' } }; });
        r.getCell(8).font = { bold: true, color: { argb: 'FFE3120B' } };
      }
      const b64 = images.get(p.img);
      if (b64) {
        if (!imgIds.has(p.img)) imgIds.set(p.img, wb.addImage({ base64: b64, extension: 'png' }));
        ws.addImage(imgIds.get(p.img), { tl: { col: 0.1, row: i + 2 + 0.05 }, ext: { width: 60, height: 60 }, editAs: 'oneCell' });
      }
    });
    const last = rows.length + 3;
    ws.getCell(`E${last}`).value = 'Total';
    ws.getCell(`E${last}`).font = { bold: true };
    ['F', 'G', 'H'].forEach((col) => { ws.getCell(`${col}${last}`).value = { formula: `SUM(${col}3:${col}${last - 1})` }; ws.getCell(`${col}${last}`).font = { bold: true }; });
    ws.autoFilter = { from: 'A2', to: `H${last - 1}` };

    const buf = await wb.xlsx.writeBuffer();
    download(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${slug(file)}.xlsx`);
    const missingImgs = uniq.length - [...images.values()].filter(Boolean).length;
    toast(missingImgs ? `Excel gerado (${missingImgs} imagens não carregaram).` : 'Excel gerado.', 'ok');
  } catch (e) {
    toast(e.message || 'Falha ao gerar o Excel.', 'error');
  } finally {
    btn.disabled = false;
    btn.innerHTML = original;
  }
}

function printList(scope) {
  const { title, rows } = exportRows(scope);
  if (!rows.length) { toast('Nada para imprimir.', 'error'); return; }
  const w = window.open('', '_blank');
  if (!w) { toast('O navegador bloqueou a janela de impressão.', 'error'); return; }
  const showSet = scope === 'missing';
  const body = rows.map(({ s, p, have, need }) => {
    const miss = Math.max(0, need - have);
    return `<tr class="${miss > 0 && !p.isSpare ? 'miss' : ''}">
      <td class="img">${p.img ? `<img src="${esc(p.img)}" referrerpolicy="no-referrer">` : ''}</td>
      <td><b>${esc(p.name)}</b>${p.isSpare ? ' <i>(reserva)</i>' : ''}<br><span class="code">${esc(p.partNum)}</span></td>
      <td><span class="dot" style="background:#${esc(p.rgb)}"></span>${esc(p.colorName)}</td>
      ${showSet ? `<td>${esc(s.setNum)}<br>${esc(displayName(s))}${activeBuild(s) ? `<br><i>${esc(activeBuild(s).name)}</i>` : ''}</td>` : ''}
      <td class="n">${have}/${need}</td><td class="n m">${miss > 0 ? miss : '✓'}</td><td class="box"></td>
    </tr>`;
  }).join('');
  w.document.write(`<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><title>${esc(title)}</title>
    <style>
      body{font-family:system-ui,"Segoe UI",sans-serif;margin:24px;color:#1c1917;font-size:12px}
      h1{font-size:20px;margin:0 0 4px} p{margin:0 0 16px;color:#78716c}
      table{width:100%;border-collapse:collapse} th{text-align:left;border-bottom:2px solid #1c1917;padding:6px}
      td{border-bottom:1px solid #e7e2da;padding:4px 6px;vertical-align:middle} tr{break-inside:avoid}
      tr.miss td{background:#fdf1ef} .img{width:56px} .img img{max-width:48px;max-height:48px}
      .code{font-family:ui-monospace,monospace;color:#78716c;font-size:11px}
      .dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:5px;border:1px solid #0003;vertical-align:-1px}
      .n{text-align:center;white-space:nowrap} .m{color:#e3120b;font-weight:700} .box{width:22px}
      .box::after{content:"";display:inline-block;width:14px;height:14px;border:1.5px solid #1c1917;border-radius:3px}
      @page{margin:12mm}
    </style></head><body>
    <h1>${esc(title)}</h1><p>Brick Check · ${new Date().toLocaleDateString('pt-BR')} · ${rows.length} itens</p>
    <table><thead><tr><th></th><th>Peça</th><th>Cor</th>${showSet ? '<th>Conjunto</th>' : ''}<th>Tenho</th><th>Falta</th><th></th></tr></thead><tbody>${body}</tbody></table>
    <script>window.onload=()=>setTimeout(()=>window.print(),300)<\/script></body></html>`);
  w.document.close();
}

/* ============================== Toast ============================== */

function toast(msg, type = '') {
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.textContent = msg;
  $('#toasts').appendChild(el);
  setTimeout(() => { el.style.transition = 'opacity .3s'; el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, 3200);
}

/* ============================== Eventos ============================== */

const actions = {
  'open-add': () => openAddModal(),
  'example-load': () => loadExample(),
  'example-clear': () => clearExample(),
  'open-settings': () => openSettings(),
  'close-modal': () => closeModal(),
  'confirm-yes': () => { const r = state.confirmResolve; state.confirmResolve = null; closeModal(); r?.(true); },
  'coll-filter': (d) => { state.ui.collFilter = d.v; renderCollection(); },
  'set-tab': (d) => { state.ui.setTab = d.v; refreshSet(); },
  inc: async (d) => { if (!(await guardEdit(findSet(d.set)))) return; changeCount(d.set, d.key, 'inc', !!d.box); refreshView(); },
  dec: async (d) => { if (!(await guardEdit(findSet(d.set)))) return; changeCount(d.set, d.key, 'dec', !!d.box); refreshView(); },
  full: async (d) => { if (!(await guardEdit(findSet(d.set)))) return; changeCount(d.set, d.key, 'full', !!d.box); refreshView(); },
  'verify-done': (d) => {
    const s = findSet(d.set);
    s.verified = Date.now();
    save(); refreshView();
    toast(`${displayName(s)}: verificação concluída.`, 'ok');
  },
  zoom: (d) => openZoom(d.set, d.key),
  'add-pick': (d, el) => pickSet(el),
  'toggle-key': (d, el) => { const i = $('#api-key'); const show = i.type === 'password'; i.type = show ? 'text' : 'password'; el.textContent = show ? 'Ocultar' : 'Mostrar'; },
  'test-key': () => testKey(false),
  'save-key': () => testKey(true),
  'backup-export': () => exportBackup(),
  'backup-import': () => $('#backup-file').click(),
  wipe: async () => {
    if (!(await confirmDialog({ title: 'Apagar tudo?', text: `Isso remove os <b>${state.sets.length}</b> conjuntos e não pode ser desfeito. Considere exportar um backup antes.`, ok: 'Apagar tudo', danger: true }))) return;
    autoBackup.blockEmpty = false; // apagar foi escolha sua: o arquivo de backup também fica vazio
    state.sets = []; save(); manualDb.clear().catch(() => {}); state.manualKeys.clear();
    location.hash = '#/'; refreshView(); toast('Coleção apagada.');
  },
  'all-found': async () => {
    const s = findSet(state.view.uid);
    if (!(await guardEdit(s))) return;
    const st = setStats(s);
    if (st.missing && !(await confirmDialog({ title: 'Marcar tudo como encontrado?', text: `As <b>${st.missing}</b> peças faltando de <b>${esc(displayName(s))}</b> serão marcadas como encontradas.`, ok: 'Marcar tudo' }))) return;
    for (const p of s.parts) p.have = p.qty;
    save(); refreshView(); toast('Todas as peças marcadas como encontradas.', 'ok');
  },
  'remove-set': async () => {
    const s = findSet(state.view.uid);
    if (!(await confirmDialog({ title: 'Remover conjunto?', text: `<b>${esc(displayName(s))}</b> e a contagem das peças serão removidos da coleção.`, ok: 'Remover', danger: true }))) return;
    state.sets = state.sets.filter((x) => x.uid !== s.uid);
    save(); location.hash = '#/'; toast('Conjunto removido.');
  },
  'add-copy': async (d, el) => {
    const s = findSet(state.view.uid);
    el.disabled = true;
    try {
      const [c] = await addSet(s.setNum, '', 1);
      toast(`Cópia adicionada: ${displayName(c)}`, 'ok');
      location.hash = `#/set/${c.uid}`;
    } catch (e) { toast(e.message, 'error'); el.disabled = false; }
  },
  'start-inventory': async () => { if (await guardEdit(findSet(state.view.uid))) { refreshView(); openInventoryStart(); } },
  'inv-begin': () => beginInventory(),
  'inv-inc': () => invAction('inc'),
  'inv-dec': () => invAction('dec'),
  'inv-none': () => invAction('none'),
  'inv-all': () => invAction('all'),
  'inv-next': () => invAction('next'),
  'inv-prev': () => invAction('prev'),
  'inv-show-missing': () => { closeModal(); state.ui.setTab = 'missing'; refreshSet(); },
  'build-select': async (d) => {
    const s = findSet(state.view.uid);
    if (!(await guardEdit(s))) return;
    s.buildId = d.id || null;
    save(); refreshView();
    toast(`Contando como: ${buildLabel(activeBuild(s))}`);
  },
  'build-new': () => { const s = findSet(state.view.uid); openBuildEditor(s.setNum, null); },
  'build-edit': (d) => { const s = findSet(state.view.uid); openBuildEditor(s.setNum, d.id); },
  'rb-export': (d) => openRbExport(d.set),
  'cm-open': () => openCustomAdd(),
  'cm-photo': (d, el) => pickPhoto(el.closest('[data-piece]')),
  'cm-pick': (d, el) => choosePhotoItem(el.closest('[data-piece]'), Number(d.i)),
  'cm-pick-more': (d, el) => { const p = el.closest('[data-piece]'); if (p._photo) { p._photo.open = !p._photo.open; renderPick(p); } },
  'cm-pick-close': (d, el) => closePick(el.closest('[data-piece]')),
  'cm-pick-color': (d, el) => { const p = el.closest('[data-piece]'); const c = colorById(d.id); if (!c) return; setPieceColor(p, c); updatePieceThumb(p); renderPick(p); },
  'cm-row-add': () => { $('#cm-rows').insertAdjacentHTML('beforeend', pieceFormRow()); $('#cm-rows .cm-row:last-child .cm-code').focus(); },
  'cm-row-del': (d, el) => { const rows = document.querySelectorAll('.cm-row'); if (rows.length > 1) el.closest('.cm-row').remove(); else el.closest('.cm-row').outerHTML = pieceFormRow(); },
  'cm-save': () => saveCustomSet(),
  'cp-new': async (d) => { const s = findSet(d.set); if (await guardEdit(s)) { refreshView(); openCustomPiece(d.set, null); } },
  'cp-edit': async (d) => { const s = findSet(d.set); if (await guardEdit(s)) { refreshView(); openCustomPiece(d.set, d.key); } },
  'cp-save': () => saveCustomPiece(),
  'cp-del': () => deleteCustomPiece(),
  'ce-open': async (d) => { const s = findSet(d.set); if (await guardEdit(s)) { refreshView(); openCustomEdit(d.set); } },
  'ce-save': (d) => saveCustomEdit(d.set),
  'rb-download': (d) => downloadRbCsv(d.set),
  'be-filter': (d) => { state.editor.filter = d.v; refreshEditor(); },
  'be-inc': (d) => { const ed = state.editor; ed.need[d.key] = Math.min(999, (ed.need[d.key] || 0) + 1); refreshEditor(); },
  'be-dec': (d) => { const ed = state.editor; ed.need[d.key] = Math.max(0, (ed.need[d.key] || 0) - 1); refreshEditor(); },
  'be-toggle': (d) => {
    const ed = state.editor;
    const p = editorParts().find((x) => x.key === d.key);
    ed.need[d.key] = ed.need[d.key] ? 0 : p.qty;
    refreshEditor();
  },
  'be-all': () => { const ed = state.editor; for (const p of editorParts()) ed.need[p.key] = p.qty; refreshEditor(); },
  'be-none': () => { state.editor.need = {}; refreshEditor(); },
  'be-pick-file': () => $('#be-file').click(),
  'be-import': () => importBuildCsv($('#be-csv').value),
  'be-clear-unmatched': () => { state.editor.unmatched = []; refreshEditor(); },
  'be-save': () => saveBuild(),
  'be-delete': () => deleteBuild(),
  'open-manuals': () => openManuals(),
  'manual-upload': (d) => { state.manualTarget = d.k; $('#manual-file').click(); },
  'manual-open': (d) => openManualFile(d.k),
  'manual-remove': (d) => removeManual(d.k),
  'manual-a4': (d, el) => openA4Dialog(d.k, el),
  'a4-set': (d) => { state.a4[d.f] = d.v; renderA4Dialog(); },
  'a4-back': () => (state.a4?.back === 'manuals' ? renderManuals() : closeModal()),
  'mc-print': (d, el) => printManual(d.set, d.id, el),
  'swap-do': async (d) => {
    const idx = d.i.split(',').map(Number);
    const involved = [...new Set(idx.flatMap((i) => { const m = state.swaps?.[i]; return m ? [m.from, m.to] : []; }))]
      .map((x) => findSet(x.uid)).filter(Boolean);
    if (!(await guardEdit(involved))) return;
    let n = 0;
    for (const i of idx) if (state.swaps?.[i]) n += applySwap(state.swaps[i]);
    save(); refreshView();
    toast(n ? `${n} ${n === 1 ? 'peça movida' : 'peças movidas'}.` : 'As contagens mudaram — atualizei as sugestões.', n ? 'ok' : '');
  },
  'mc-ok': async (d) => { const s = findSet(d.set); if (!(await guardEdit(s))) return; (s.manualOk ||= {})[d.id] = true; save(); refreshView(); toast('Manual marcado como em bom estado.', 'ok'); },
  'lego-retry': () => renderLegoSection(true),
  'lego-apply': (d, el) => applyLegoFromModal(el),
  'a4-generate': (d, el) => generateA4(el),
  'a4-test': (d, el) => generateA4Test(el),
  'open-backup': () => { openSettings(); $('#auto-backup')?.scrollIntoView({ block: 'center' }); },
  'backup-link-new': () => chooseNewBackupFile(),
  'backup-link-existing': () => chooseExistingBackupFile(),
  'backup-resume': () => resumeAutoBackup(),
  'backup-unlink': () => unlinkAutoBackup(),
  'backup-save-now': async () => { if (await writeAutoBackup()) toast('Backup salvo.', 'ok'); },
  choice: (d) => { const r = state.confirmResolve; state.confirmResolve = null; closeModal(); r?.(d.v); },
  'export-csv': (d) => exportCSV(d.scope),
  'export-xlsx': (d, el) => exportXLSX(d.scope, el),
  print: (d) => printList(d.scope),
};

document.addEventListener('click', (e) => {
  if (e.target.matches('[data-backdrop]')) { closeModal(); return; }
  const el = e.target.closest('[data-action]');
  if (!el || el.disabled) return;
  const fn = actions[el.dataset.action];
  if (fn) { e.preventDefault(); fn(el.dataset, el, e); }
});

document.addEventListener('change', (e) => {
  const cb = e.target.closest?.('[data-mc]');
  if (!cb) return;
  const s = findSet(cb.dataset.set);
  if (!s) return;
  if (s.verified) {
    const want = cb.checked;
    cb.checked = !want;
    guardEdit(s).then((ok) => { if (ok) { (s.manualOk ||= {})[cb.dataset.mc] = want; save(); } refreshView(); });
    return;
  }
  (s.manualOk ||= {})[cb.dataset.mc] = cb.checked;
  save();
  refreshView();
});

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && state.modal) { closeModal(); return; }
  if (state.inv && state.modal && !e.ctrlKey && !e.metaKey && !e.altKey) {
    const map = { ArrowRight: 'next', ArrowLeft: 'prev', '+': 'inc', '=': 'inc', '-': 'dec', '0': 'none', Enter: 'all' };
    const op = map[e.key];
    if (op) { e.preventDefault(); invAction(op); }
    return;
  }
  // "/" foca a busca da tela atual
  if (e.key === '/' && !state.modal && !/^(INPUT|TEXTAREA)$/.test(document.activeElement?.tagName)) {
    const s = $('#coll-q, #set-q, #miss-q');
    if (s) { e.preventDefault(); s.focus(); }
  }
});

// imagens quebradas não deixam o "x" do navegador aparecendo
document.addEventListener('error', (e) => { if (e.target.tagName === 'IMG') e.target.classList.add('broken'); }, true);

// sincroniza entre abas
window.addEventListener('storage', (e) => {
  if (e.key === STORE_KEYS.sets || e.key === STORE_KEYS.builds) {
    state.sets = loadJSON(STORE_KEYS.sets, []);
    state.builds = loadJSON(STORE_KEYS.builds, {});
    if (!state.modal) refreshView();
  }
});

window.addEventListener('hashchange', () => { closeModal(true); state.inv = null; route(); window.scrollTo(0, 0); });

if (migratePacks()) localStorage.setItem(STORE_KEYS.sets, JSON.stringify(state.sets));
route();
manualDb.keys().then((keys) => { state.manualKeys = new Set(keys); if (state.view.name === 'set') refreshSet(); }).catch(() => {});
initAutoBackup();
// grava o que estiver pendente antes de fechar/trocar de aba
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden' && autoBackupTimer) writeAutoBackup(); });

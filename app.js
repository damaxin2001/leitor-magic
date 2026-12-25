'use strict';
/* Leitor de Cartas — lê o número e o ID da coleção pela câmara, guarda a lista
   neste dispositivo (IndexedDB), vai buscar preços ao Scryfall e exporta para Excel. */

const CDN = 'https://cdn.jsdelivr.net/npm/';
const LIB_OCR = CDN + 'tesseract.js@7.0.0/dist/tesseract.min.js';
const LIB_XLSX = CDN + 'exceljs@4.4.0/dist/exceljs.min.js';
const API = 'https://api.scryfall.com';
const DIA = 864e5;
const VERSAO = 2;

const $ = id => document.getElementById(id);
const espera = ms => new Promise(r => setTimeout(r, ms));
const euro = v => v == null ? '—' : v.toLocaleString('pt-PT', { style: 'currency', currency: 'EUR' });

function el(tag, props = {}, ...filhos) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === 'class') e.className = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else if (k in e) e[k] = v;
    else e.setAttribute(k, v);
  }
  e.append(...filhos.filter(f => f != null));
  return e;
}

const libs = {};
function carregaLib(url) {
  return libs[url] ??= new Promise((ok, falha) => {
    const s = el('script', { src: url, onload: ok, onerror: () => { delete libs[url]; s.remove(); falha(new Error('Sem ligação para carregar ' + url.split('/')[4])); } });
    document.head.append(s);
  });
}

const prefs = {
  get(k, d) { try { return JSON.parse(localStorage.getItem('leitor.' + k)) ?? d; } catch { return d; } },
  set(k, v) { try { localStorage.setItem('leitor.' + k, JSON.stringify(v)); } catch { /* sem espaço: segue sem guardar */ } },
};

/* ───────────── Base de dados local ───────────── */
/* As cartas ficam na base 'leitor-cartas', tal como na versão 1: os registos antigos não são
   convertidos nem mexidos. Os nomes das listas ficam à parte, em 'leitor-listas'.
   Não mudar estes nomes nem as chaves: é isso que faz as atualizações manterem os dados. */
const bd = {
  db: null, dbl: null,
  _abre: (nome, loja, chave) => new Promise((ok, falha) => {
    const p = indexedDB.open(nome, 1);
    p.onupgradeneeded = () => p.result.createObjectStore(loja, { keyPath: chave });
    p.onsuccess = () => ok(p.result);
    p.onerror = () => falha(p.error);
  }),
  async abrir() {
    bd.db = await bd._abre('leitor-cartas', 'cartas', 'chave');
    bd.dbl = await bd._abre('leitor-listas', 'listas', 'id');
  },
  op(modo, fn, loja = 'cartas') {
    const db = loja === 'cartas' ? bd.db : bd.dbl;
    if (!db) return Promise.resolve();
    return new Promise((ok, falha) => {
      const t = db.transaction(loja, modo);
      const r = fn(t.objectStore(loja));
      t.oncomplete = () => ok(r?.result);
      t.onerror = t.onabort = () => falha(t.error);
    });
  },
  todas: () => bd.op('readonly', s => s.getAll()),
  listas: () => bd.op('readonly', s => s.getAll(), 'listas'),
  guardar: (...cs) => bd.op('readwrite', s => { cs.forEach(c => s.put(c)); }).catch(semEspaco),
  apagar: chave => bd.op('readwrite', s => { s.delete(chave); }).catch(semEspaco),
  /** Apaga e grava na mesma transação: ou fica tudo feito, ou não muda nada. */
  troca: (fora, dentro) => bd.op('readwrite', s => { fora.forEach(k => s.delete(k)); dentro.forEach(c => s.put(c)); }),
  guardarLista: l => bd.op('readwrite', s => { s.put(l); }, 'listas').catch(semEspaco),
  apagarLista: id => bd.op('readwrite', s => { s.delete(id); }, 'listas').catch(semEspaco),
};
function semEspaco(e) { estado('Não consegui guardar neste iPad: ' + (e?.message || e) + '. Exporta já para Excel.'); }

/* chave → { chave,set,num,lang,foil,qtd,nome,setNome,raridade,img,imgG,precos,precoEm,criada,mexida,sid,cm,sf,pendente } */
const cartas = new Map();
/* A lista principal usa a chave da versão 1; as outras têm o id da lista à frente. */
const PRINCIPAL = 'principal';
const chaveDe = (set, num, foil, lang, lista = atual) =>
  (lista === PRINCIPAL ? '' : lista + '::') + [set, num, foil ? 'f' : 'n', lang].join('|').toLowerCase();

const listas = new Map([[PRINCIPAL, { id: PRINCIPAL, nome: 'Coleção', criada: 0 }]]);
let atual = PRINCIPAL;
const listaDe = c => c.lista || PRINCIPAL;
const cartasDe = (id = atual) => [...cartas.values()].filter(c => listaDe(c) === id);
const nomeLista = (id = atual) => listas.get(id)?.nome || '';
const conta = l => l.reduce((n, c) => n + c.qtd, 0);
/** Nome válido também como nome de folha do Excel. */
const limpaNome = t => String(t).replace(/[[\]:*?/\\]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^'+|'+$/g, '').slice(0, 31).trim();
const porNome = n => [...listas.values()].find(l => l.nome.toLowerCase() === n.toLowerCase());
async function criaLista(nome) {
  const l = { id: 'l' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), nome, criada: Date.now() };
  listas.set(l.id, l); await bd.guardarLista(l);
  return l.id;
}
function abreLista(id) {
  atual = listas.has(id) ? id : PRINCIPAL; prefs.set('lista', atual);
  limite = 150; escolhidas.clear(); $('rolar').scrollTop = 0; mostraLeitura(''); desenha();
}
const precoDe = c => {
  const p = c.precos || {}, v = c.foil ? p.eur_foil : p.eur;
  return v == null ? null : Number(v);
};

/* ───────────── Scryfall ───────────── */
let fila = Promise.resolve();
/** Pedidos em série, com a pausa mínima que o Scryfall exige. */
function pedido(caminho, { corpo, pausa = 110 } = {}) {
  const corre = async () => {
    for (let t = 0; ; t++) {
      const ctl = new AbortController(), fim = setTimeout(() => ctl.abort(), 7000);
      let r;
      try {
        r = await fetch(API + caminho, {
          method: corpo ? 'POST' : 'GET', signal: ctl.signal,
          headers: { Accept: 'application/json', ...(corpo && { 'Content-Type': 'application/json' }) },
          body: corpo && JSON.stringify(corpo),
        });
      } finally { clearTimeout(fim); }
      if (r.status === 404) return null;
      if (r.status === 429 && t < 2) { await espera(1000 * (Number(r.headers.get('Retry-After')) || 30)); continue; }
      if (!r.ok) throw new Error('Scryfall respondeu ' + r.status);
      return r.json();
    }
  };
  const p = fila.then(corre);
  fila = p.catch(() => {}).then(() => espera(pausa));
  return p;
}

let colecoes = new Map(prefs.get('sets', { l: [] }).l);
async function carregaColecoes() {
  const g = prefs.get('sets', null);
  if (g && Date.now() - g.em < DIA && colecoes.size) return;
  const r = await pedido('/sets');
  if (!r) return;
  const l = r.data.filter(s => !s.digital).map(s => [s.code.toUpperCase(), s.name]);
  colecoes = new Map(l);
  prefs.set('sets', { em: Date.now(), l });
}

const memoria = new Map();
/** Procura uma carta pelo ID da coleção e número. null = não existe. */
function procura(set, num) {
  const k = (set + '|' + num).toLowerCase();
  if (!memoria.has(k)) {
    const p = pedido(`/cards/${encodeURIComponent(set.toLowerCase())}/${encodeURIComponent(num)}`);
    memoria.set(k, p);
    p.catch(() => memoria.delete(k));
  }
  return memoria.get(k);
}

function dadosDe(s) {
  const im = s.image_uris || s.card_faces?.[0]?.image_uris || {};
  return {
    set: s.set.toUpperCase(), num: s.collector_number, nome: s.name, setNome: s.set_name,
    raridade: s.rarity, img: im.small || '', imgG: im.normal || '',
    precos: { eur: s.prices?.eur ?? null, eur_foil: s.prices?.eur_foil ?? null }, precoEm: Date.now(),
    acab: s.finishes || [], tipo: s.type_line ?? s.card_faces?.[0]?.type_line ?? '', custo: s.mana_cost || s.card_faces?.[0]?.mana_cost || '',
    vm: s.cmc ?? s.card_faces?.[0]?.cmc ?? 0, cores: (s.color_identity || []).join(''), sid: s.id, cm: s.purchase_uris?.cardmarket || '', sf: s.scryfall_uri || '', pendente: false,
  };
}
const acertaFoil = (dados, foil) => {
  const a = dados.acab || [];
  if (!a.length) return foil;
  return foil ? a.some(x => x !== 'nonfoil') : !a.includes('nonfoil');
};

/* ───────────── Lista ───────────── */
/** Só o que descreve a carta, sem quantidade, lista ou datas. */
function soDados(c) {
  const { chave: _c, qtd: _q, foil: _f, lang: _l, criada: _d, mexida: _m, lista: _i, ...so } = c;
  return so;
}
function junta(dados, { foil = false, lang = 'EN', qtd = 1, lista = atual } = {}) {
  foil = acertaFoil(dados, foil);
  const chave = chaveDe(dados.set, dados.num, foil, lang, lista), agora = Date.now();
  const c = cartas.get(chave) || { chave, foil, lang, lista, qtd: 0, criada: agora };
  Object.assign(c, soDados(dados), { qtd: c.qtd + qtd, mexida: agora });
  cartas.set(chave, c);
  bd.guardar(c);
  desenha(chave);
  return c;
}
function mudaQtd(chave, d) {
  const c = cartas.get(chave);
  if (!c) return;
  c.qtd += d;
  if (c.qtd <= 0) { cartas.delete(chave); bd.apagar(chave); } else bd.guardar(c);
  desenha();
}

let limite = 150, soRep = false, escolher = false;
const escolhidas = new Set();
function visiveis() {
  const f = $('filtro').value.trim().toLowerCase();
  const l = cartasDe().filter(c => (!soRep || c.qtd > 1) &&
    (!f || `${c.nome} ${c.set} ${c.num} ${c.setNome} ${c.foil ? 'foil' : ''}`.toLowerCase().includes(f)));
  const por = {
    recente: (a, b) => b.mexida - a.mexida,
    nome: (a, b) => a.nome.localeCompare(b.nome),
    colecao: (a, b) => a.set.localeCompare(b.set) || a.num.localeCompare(b.num, 'pt', { numeric: true }),
    preco: (a, b) => (precoDe(b) ?? -1) - (precoDe(a) ?? -1),
    qtd: (a, b) => b.qtd - a.qtd || a.nome.localeCompare(b.nome),
  };
  return l.sort(por[$('ordem').value]);
}
function desenha(nova) {
  let n = 0, rep = 0, valor = 0, sem = 0;
  for (const k of escolhidas) if (!cartas.has(k)) escolhidas.delete(k);
  const minhas = cartasDe(), outras = noutras();
  for (const c of minhas) {
    const p = precoDe(c);
    n += c.qtd; rep += c.qtd - 1;
    if (p == null) sem++; else valor += p * c.qtd;
  }
  $('tCartas').textContent = n; $('tDif').textContent = minhas.length; $('tRep').textContent = rep;
  $('tValor').textContent = euro(valor);
  $('tNota').textContent = sem ? `valor total, ${sem} sem preço` : 'valor total';
  const l = visiveis();
  $('linhas').replaceChildren(...(l.length ? l.slice(0, limite).map(c => linha(c, c.chave === nova, outras)) : [
    el('p', { class: 'vazio' }, minhas.length ? 'Nenhuma carta corresponde a esta procura.' : atual === PRINCIPAL ? 'Ainda não há cartas. Liga a câmara e passa a primeira, ou importa em Mais a lista que já tens em Excel ou CSV.'
      : `A lista ${nomeLista()} está vazia. Liga a câmara e passa as cartas, ou abre outra lista, toca em Escolher e copia ou move para aqui as que já tens.`)]));
  $('mais').hidden = l.length <= limite;
  $('separadores').replaceChildren(...[...listas.values()].map(x => el('button', { class: 'sep', 'aria-pressed': String(x.id === atual), onclick: () => abreLista(x.id) },
    x.nome, el('span', {}, String(conta(cartasDe(x.id)))))), el('button', { class: 'sep nova', id: 'bNovaLista', onclick: novaLista }, '+ Nova lista'));
  $('barraEsc').hidden = !escolher;
  if (escolher) {
    $('eTxt').textContent = escolhidas.size === 1 ? '1 escolhida' : `${escolhidas.size} escolhidas`;
    $('eCopiar').disabled = $('eMover').disabled = !escolhidas.size;
  }
  $('bEscolher').setAttribute('aria-pressed', String(escolher)); $('bEscolher').classList.toggle('cheio', escolher);
}
/** nome da carta → { id da lista: quantidade } */
function noutras() {
  const m = new Map();
  for (const c of cartas.values()) {
    if (c.pendente) continue;
    const o = m.get(c.nome) || {}; o[listaDe(c)] = (o[listaDe(c)] || 0) + c.qtd; m.set(c.nome, o);
  }
  return m;
}
const textoOutras = (c, m) => c.pendente ? '' : Object.entries(m.get(c.nome) || {}).filter(([id]) => id !== listaDe(c)).map(([id, n]) => `${nomeLista(id)}: ${n}`).join(', ');
const imagem = (src, alt = '') => src ? el('img', { src, alt, loading: 'lazy' }) : el('span', { class: 'semimg' });
function linha(c, nova, outras) {
  const p = precoDe(c), tambem = textoOutras(c, outras), sel = escolhidas.has(c.chave);
  return el('div', { class: 'carta' + (nova ? ' nova' : '') + (escolher && sel ? ' sel' : '') },
    el('button', { class: 'quem', ...(escolher && { 'aria-pressed': String(sel) }), onclick: () => {
      if (!escolher) return abreFicha(c.chave);
      if (!escolhidas.delete(c.chave)) escolhidas.add(c.chave);
      desenha();
    } }, escolher ? el('span', { class: 'visto', 'aria-hidden': 'true' }, sel ? '✓' : '') : null, imagem(c.img),
      el('span', {}, el('span', { class: 'nome' }, c.nome),
        el('span', { class: 'id' }, `${c.set} ${c.num} · ${c.lang}`,
          c.foil ? el('span', { class: 'tag' }, 'Foil') : null,
          c.qtd > 1 ? el('span', { class: 'tag rep' }, c.qtd === 2 ? '1 repetida' : `${c.qtd - 1} repetidas`) : null),
        tambem ? el('span', { class: 'outras' }, 'Também em ' + tambem) : null)),
    el('div', { class: 'qtd' },
      el('button', { ariaLabel: 'Tirar uma ' + c.nome, onclick: () => c.qtd > 1 ? mudaQtd(c.chave, -1) : confirmaApagar(c) }, '−'),
      el('output', {}, String(c.qtd)),
      el('button', { ariaLabel: 'Juntar uma ' + c.nome, onclick: () => mudaQtd(c.chave, 1) }, '+')),
    el('div', { class: 'preco' }, euro(p == null ? null : p * c.qtd),
      el('small', {}, c.pendente ? 'por identificar' : p == null ? 'sem preço' : c.qtd > 1 ? euro(p) + ' cada' : '')));
}
function estado(t, some) {
  $('estado').textContent = t || ''; $('estado').hidden = !t;
  clearTimeout(estado.t);
  if (some) estado.t = setTimeout(() => estado(''), some);
}

/* ───────────── Diálogos ───────────── */
function pergunta(tit, txt, ops) {
  $('gTit').textContent = tit; $('gTxt').textContent = txt;
  return new Promise(ok => {
    const d = $('dGeral');
    let r = null;
    $('gPe').replaceChildren(...ops.map(([t, v, cls]) => el('button', { class: 'btn ' + (cls || ''), onclick: () => { r = v; d.close(); } }, t)));
    d.onclose = () => ok(r);
    d.showModal();
  });
}
async function confirmaApagar(c) {
  if (await pergunta('Apagar da lista?', `${c.nome} (${c.set} ${c.num}), ${c.qtd} ${c.qtd === 1 ? 'cópia' : 'cópias'}.`, [['Cancelar', false], ['Apagar', true, 'cheio']])) {
    cartas.delete(c.chave); await bd.apagar(c.chave); desenha(); return true;
  }
  return false;
}
const LINGUAS = ['EN', 'PT', 'ES', 'FR', 'DE', 'IT', 'JA', 'KO', 'RU', 'ZHS', 'ZHT'];
let aberta = null;
function abreFicha(chave) {
  const c = aberta = cartas.get(chave);
  if (!c) return;
  $('fNome').textContent = c.nome;
  const iguais = [...cartas.values()].filter(o => o !== c && !o.pendente && o.nome === c.nome);
  const info = (t, v) => [el('dt', {}, t), el('dd', {}, v)];
  const campo = (id, t, no) => { no.id = id; return el('label', {}, t, no); };
  const lig = (u, t) => /^https:\/\//.test(u || '') ? el('a', { href: u, target: '_blank', rel: 'noopener' }, t) : null;
  const linguas = LINGUAS.includes(c.lang) ? LINGUAS : [c.lang, ...LINGUAS];
  $('fichaCorpo').replaceChildren(imagem(c.imgG || c.img, c.nome), el('div', {},
    el('dl', {}, ...info('Coleção', c.setNome || c.set),
      ...info('Preço normal', euro(c.precos?.eur == null ? null : Number(c.precos.eur))),
      ...info('Preço foil', euro(c.precos?.eur_foil == null ? null : Number(c.precos.eur_foil))),
      ...info('Atualizado', c.precoEm ? new Date(c.precoEm).toLocaleString('pt-PT', { dateStyle: 'short', timeStyle: 'short' }) : 'nunca'),
      ...(iguais.length ? info('Outras versões', iguais.map(o => `${o.qtd}× ${o.set} ${o.num}${o.foil ? ' foil' : ''} ${o.lang}${listas.size > 1 ? ` (${nomeLista(listaDe(o))})` : ''}`).join(', ')) : [])),
    el('p', { style: 'margin-bottom:14px;display:flex;gap:4px 20px;flex-wrap:wrap' }, lig(c.cm, 'Ver no Cardmarket'), lig(c.sf, 'Ver no Scryfall')),
    el('div', { class: 'campos' },
      campo('fSet', 'ID da coleção', el('input', { value: c.set, autocapitalize: 'characters' })),
      campo('fNum', 'Número', el('input', { value: c.num })),
      campo('fQtd', 'Quantidade', el('input', { type: 'number', min: 1, value: c.qtd, inputMode: 'numeric' })),
      campo('fLang', 'Idioma', el('select', {}, ...linguas.map(l => el('option', { value: l, selected: l === c.lang }, l)))),
      campo('fFoil', 'Acabamento', el('select', {}, el('option', { value: '' }, 'Normal'), el('option', { value: '1', selected: c.foil }, 'Foil')))),
    el('p', { id: 'fErro', role: 'status', style: 'margin-top:10px;color:var(--acao)' })));
  $('dFicha').showModal();
}
$('fFechar').onclick = () => $('dFicha').close();
$('fApagar').onclick = async () => { const c = aberta; $('dFicha').close(); await confirmaApagar(c); };
$('fGuardar').onclick = async () => {
  const c = aberta, set = $('fSet').value.trim().toUpperCase(), num = $('fNum').value.trim();
  const qtd = Math.max(1, parseInt($('fQtd').value, 10) || 1), lang = $('fLang').value, foil = !!$('fFoil').value;
  let dados = c;
  if (set !== c.set || num !== c.num || c.pendente) {
    try { const s = await procura(set, num); dados = s && dadosDe(s); }
    catch { $('fErro').textContent = 'Sem ligação ao Scryfall. Tenta outra vez.'; return; }
    if (!dados) { $('fErro').textContent = `Não existe a carta ${set} ${num}.`; return; }
  }
  const so = soDados(dados);
  const foilOk = acertaFoil(so, foil);
  cartas.delete(c.chave); await bd.apagar(c.chave);
  const nova = junta(so, { foil: foilOk, lang, qtd, lista: listaDe(c) });
  nova.criada = Math.min(nova.criada, c.criada); bd.guardar(nova);
  $('dFicha').close();
  if (foilOk !== foil) estado(foil ? 'Esta carta não existe em foil, ficou como normal.' : 'Esta carta só existe em foil, ficou como foil.', 6000);
};
document.querySelectorAll('[data-fecha]').forEach(b => b.onclick = () => b.closest('dialog').close());

$('bManual').onclick = () => { $('achados').replaceChildren(); $('mEstado').textContent = ''; $('dManual').showModal(); $('mTxt').select(); };
$('mForm').onsubmit = async ev => {
  ev.preventDefault();
  const t = $('mTxt').value.trim();
  if (!t) return;
  $('mEstado').textContent = 'A procurar…'; $('achados').replaceChildren();
  try {
    let l = [];
    const m = t.match(/^([a-z0-9]{3,6})[\s#-]+(\d{1,4}[a-z★]?)$/i);
    if (m) { const s = await procura(m[1], m[2].replace(/^0+(?=\d)/, '')); if (s) l = [s]; }
    if (!l.length) {
      const q = encodeURIComponent(t.replace(/["\\]/g, '') + ' game:paper');
      l = (await pedido(`/cards/search?q=${q}&unique=prints&order=released`, { pausa: 520 }))?.data || [];
    }
    $('mEstado').textContent = l.length ? `Toca na versão que tens${foilLigado() ? ' (vai entrar como foil)' : ''}.` : 'Não encontrei nenhuma carta com esse nome.';
    $('achados').replaceChildren(...l.slice(0, 80).map(s => {
      const d = dadosDe(s);
      return el('button', { onclick: () => { const c = junta(d, { foil: foilLigado() }); $('mEstado').textContent = `${c.nome} (${c.set} ${c.num}) em ${nomeLista()}: ${c.qtd}.`; } },
        imagem(d.img, d.nome), el('b', {}, `${d.set} ${d.num}`), d.nome, el('br'), euro(d.precos.eur == null ? null : Number(d.precos.eur)));
    }));
  } catch { $('mEstado').textContent = 'Sem ligação ao Scryfall. Tenta outra vez.'; }
};

/* ───────────── Preços ───────────── */
let aAtualizar = false;
async function atualizaPrecos(avisar) {
  if (aAtualizar) return;
  const velhas = [...cartas.values()].filter(c => c.pendente || c.tipo === undefined || Date.now() - (c.precoEm || 0) > DIA);
  if (!velhas.length) { if (avisar) estado('Os preços já são de hoje. O Scryfall só os muda uma vez por dia.', 6000); return; }
  aAtualizar = true;
  let feitas = 0, falhou = 0;
  try {
    for (let i = 0; i < velhas.length; i += 75) {
      const lote = velhas.slice(i, i + 75);
      estado(`A atualizar preços: ${i} de ${velhas.length}`);
      const r = await pedido('/cards/collection', { pausa: 550, corpo: { identifiers: lote.map(c => c.sid ? { id: c.sid } : { set: c.set.toLowerCase(), collector_number: c.num }) } });
      const por = new Map();
      for (const s of r?.data || []) { por.set(s.id, s); por.set(`${s.set}|${s.collector_number}`.toLowerCase(), s); }
      for (const { chave } of lote) {
        const c = cartas.get(chave);  // pode ter mudado entretanto
        if (!c) continue;
        const s = por.get(c.sid) || por.get(`${c.set}|${c.num}`.toLowerCase());
        if (!s) { falhou++; continue; }
        const d = dadosDe(s);
        if (c.pendente && acertaFoil(d, c.foil) !== c.foil) {  // só agora se sabe que acabamentos existem
          cartas.delete(c.chave); await bd.apagar(c.chave); junta(d, { foil: c.foil, lang: c.lang, qtd: c.qtd, lista: listaDe(c) });
        } else { Object.assign(c, d); await bd.guardar(c); }
        feitas++;
      }
    }
    estado(`Preços atualizados: ${feitas}.` + (falhou ? ` ${falhou === 1 ? '1 não existe' : falhou + ' não existem'} no Scryfall com esse ID e número.` : ''), falhou ? 0 : 5000);
  } catch { estado('Não consegui falar com o Scryfall. Os preços ficam os que já tinhas.', 8000); }
  aAtualizar = false;
  desenha();
}
$('bPrecos').onclick = () => { $('dMais').close(); atualizaPrecos(true); };

/* ───────────── Excel ───────────── */
const RAR = { common: 'Comum', uncommon: 'Incomum', rare: 'Rara', mythic: 'Mítica', special: 'Especial', bonus: 'Bónus' };
const CORES = { W: 'Branco', U: 'Azul', B: 'Preto', R: 'Vermelho', G: 'Verde' };
/** Uma folha por lista. As colunas A a O são as da versão 1. */
function folha(wb, titulo, tabela, l, outras) {
  const ws = wb.addWorksheet(titulo, { views: [{ state: 'frozen', ySplit: 1 }] });
  const cols = [['ID da coleção', 14], ['Número', 10], ['Nome', 36], ['Coleção', 30], ['Raridade', 12], ['Idioma', 9], ['Foil', 8],
    ['Quantidade', 13], ['Repetidas', 12], ['Preço (€)', 12], ['Total (€)', 12], ['Preço de', 12], ['Adicionada', 12], ['Cardmarket', 14], ['Scryfall ID', 38],
    ['Tipo', 34], ['Custo de mana', 16], ['Valor de mana', 15], ['Cores', 18], ['Noutras listas', 26]];
  l.sort((a, b) => a.set.localeCompare(b.set) || a.num.localeCompare(b.num, 'pt', { numeric: true }));
  const dia = t => { if (!t) return null; const d = new Date(t); return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); };
  const rows = l.map((c, i) => {
    const n = i + 2, p = precoDe(c);
    return [c.set, /^\d+$/.test(c.num) ? Number(c.num) : c.num, c.nome, c.setNome || '', RAR[c.raridade] || c.raridade || '', c.lang, c.foil ? 'Sim' : 'Não', c.qtd,
      { formula: `H${n}-1`, result: c.qtd - 1 }, p, p == null ? null : { formula: `H${n}*J${n}`, result: Math.round(p * c.qtd * 100) / 100 },
      dia(c.precoEm), dia(c.criada), /^https:\/\//.test(c.cm || '') ? { text: 'Abrir', hyperlink: c.cm } : null, c.sid || '',
      c.tipo || '', c.custo || '', c.vm ?? null, [...(c.cores || '')].map(x => CORES[x]).join(', '), textoOutras(c, outras)];
  });
  const total = f => l.reduce((s, c) => s + f(c), 0);
  const soma = { 'Quantidade': conta(l), 'Repetidas': total(c => c.qtd - 1), 'Total (€)': Math.round(total(c => (precoDe(c) ?? 0) * c.qtd) * 100) / 100 };
  ws.addTable({
    name: tabela, ref: 'A1', headerRow: true, totalsRow: true, style: { theme: 'TableStyleMedium4', showRowStripes: true },
    columns: cols.map(([name], i) => ({ name, filterButton: true, ...(i === 0 && { totalsRowLabel: 'Total' }), ...(name in soma && { totalsRowFunction: 'sum', totalsRowResult: soma[name] }) })), rows,
  });
  cols.forEach(([, w], i) => { ws.getColumn(i + 1).width = w; });
  ['J', 'K'].forEach(c => { ws.getColumn(c).numFmt = '#,##0.00 "€"'; });
  ['L', 'M'].forEach(c => { ws.getColumn(c).numFmt = 'dd/mm/yyyy'; });
}
async function fazExcel() {
  await carregaLib(LIB_XLSX);
  const wb = new ExcelJS.Workbook(), outras = noutras();
  wb.calcProperties.fullCalcOnLoad = true;
  [...listas.values()].map(x => [x, cartasDe(x.id)]).filter(([, l]) => l.length).forEach(([x, l], i) => folha(wb, x.nome, i ? 'Lista' + (i + 1) : 'Colecao', l, outras));
  const buf = await wb.xlsx.writeBuffer();
  const d = new Date(), z = n => String(n).padStart(2, '0');
  return new File([buf], `Cartas Magic ${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}.xlsx`, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
$('bExcel').onclick = async () => {
  if (!cartas.size) return estado('Ainda não há cartas para exportar.', 4000);
  estado('A preparar o Excel…');
  let f;
  try { f = await fazExcel(); } catch (e) { return estado('Não consegui criar o Excel: ' + e.message, 8000); }
  estado('');
  // A partilha tem de sair de um toque, por isso há um segundo botão
  const url = URL.createObjectURL(f), pode = navigator.canShare?.({ files: [f] });
  $('gTit').textContent = 'Excel pronto'; $('gTxt').textContent = `${f.name}, com ${conta([...cartas.values()])} cartas em ${listas.size === 1 ? '1 lista' : listas.size + ' listas, uma folha para cada'}. Serve também de cópia de segurança: Mais › Importar repõe tudo.`;
  const d = $('dGeral');
  $('gPe').replaceChildren(el('button', { class: 'btn', onclick: () => d.close() }, 'Fechar'),
    el('a', { class: 'btn', id: 'xDesc', onclick: () => prefs.set('copia', Date.now()), href: url, download: f.name, style: 'display:inline-flex;align-items:center;text-decoration:none' }, 'Descarregar'),
    ...(pode ? [el('button', { class: 'btn cheio', onclick: () => navigator.share({ files: [f] }).then(() => { prefs.set('copia', Date.now()); d.close(); }, () => {}) }, 'Guardar ou abrir no Excel')] : []));
  d.onclose = () => setTimeout(() => URL.revokeObjectURL(url), 30000);
  d.showModal();
};

/* Importar .xlsx ou .csv */
const simples = s => String(s ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
const CAB = {
  set: ['iddacolecao', 'set', 'setcode', 'edicao', 'editioncode', 'codigo', 'codigocolecao', 'idcolecao', 'colecao', 'setid'],
  num: ['numero', 'collectornumber', 'cardnumber', 'numerodacarta', 'numerocarta', 'number', 'num', 'cn', 'no', 'n'],
  qtd: ['quantidade', 'quantity', 'qty', 'qtd', 'count', 'copias'], foil: ['foil', 'acabamento', 'finish', 'printing'],
  lang: ['idioma', 'lingua', 'language', 'lang'], nome: ['nome', 'name', 'carta', 'cardname'],
};
function leCSV(t) {
  t = t.replace(/^\ufeff/, '');
  const prim = t.split(/\r?\n/, 1)[0], sep = [';', '\t', ','].sort((a, b) => prim.split(b).length - prim.split(a).length)[0];
  const ls = [[]]; let v = '', asp = false;
  const fecha = () => { ls.at(-1).push(v); v = ''; };
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (asp) { if (ch === '"') { if (t[i + 1] === '"') { v += '"'; i++; } else asp = false; } else v += ch; }
    else if (ch === '"') asp = true; else if (ch === sep) fecha();
    else if (ch === '\n') { fecha(); ls.push([]); } else if (ch !== '\r') v += ch;
  }
  fecha();
  return ls;
}
const CODLING = { english: 'EN', ingles: 'EN', portuguese: 'PT', portugues: 'PT', spanish: 'ES', espanhol: 'ES', french: 'FR', frances: 'FR', german: 'DE', alemao: 'DE', italian: 'IT', italiano: 'IT', japanese: 'JA', japones: 'JA' };
$('bImportar').onclick = () => { $('ficheiro').click(); $('dMais').close(); };
/** Linhas de uma folha → cartas, ou null se não tiver as colunas do ID e do número. */
function leFolha(ls) {
  let hi = -1, ix;
  for (let i = 0; i < Math.min(ls.length, 15) && hi < 0; i++) {
    const h = ls[i].map(simples), acha = k => { for (const n of CAB[k]) { const j = h.indexOf(n); if (j >= 0) return j; } return -1; };
    const t = Object.fromEntries(Object.keys(CAB).map(k => [k, acha(k)]));
    if (t.set >= 0 && t.num >= 0) { hi = i; ix = t; }
  }
  if (hi < 0) return null;
  return ls.slice(hi + 1).map(r => {
    const v = k => ix[k] < 0 ? '' : String(r[ix[k]] ?? '').trim();
    const lg = v('lang');
    return { set: v('set').toUpperCase(), num: v('num').replace(/^#/, '').replace(/\.0$/, '').replace(/^0+(?=\d)/, ''), qtd: v('qtd') === '' ? 1 : parseInt(v('qtd'), 10) || 0,
      foil: /^(sim|s|yes|y|true|verdadeiro|1|foil|etched)$/i.test(v('foil')), lang: CODLING[simples(lg)] || (/^[a-z]{2,3}$/i.test(lg) ? lg.toUpperCase() : 'EN'), nome: v('nome') };
  }).filter(x => /^[A-Z0-9]{2,6}$/.test(x.set) && x.num && x.qtd > 0);
}
/** Põe cartas importadas numa lista. Com trocar, o que lá estava sai. */
async function poeNaLista(novas, lista, trocar) {
  const agora = Date.now(), antigas = new Map(cartasDe(lista).map(c => [c.chave, c])), dentro = new Map();
  for (const x of novas) {
    const chave = chaveDe(x.set, x.num, x.foil, x.lang, lista), velha = antigas.get(chave);
    const c = dentro.get(chave) || (velha ? { ...velha, qtd: trocar ? 0 : velha.qtd } :
      { chave, lista, set: x.set, num: x.num, foil: x.foil, lang: x.lang, qtd: 0, nome: x.nome || `${x.set} ${x.num}`, setNome: colecoes.get(x.set) || '', criada: agora, mexida: agora, pendente: true });
    c.qtd += x.qtd; dentro.set(chave, c);
  }
  const fora = trocar ? [...antigas.keys()].filter(k => !dentro.has(k)) : [];
  await bd.troca(fora, [...dentro.values()]);
  fora.forEach(k => cartas.delete(k)); dentro.forEach((c, k) => cartas.set(k, c));
}
$('ficheiro').onchange = async ev => {
  const f = ev.target.files[0]; ev.target.value = '';
  if (!f) return;
  try {
    let folhas;
    if (/\.csv$/i.test(f.name)) folhas = [[limpaNome(f.name.replace(/\.csv$/i, '')), leCSV(await f.text())]];
    else {
      await carregaLib(LIB_XLSX);
      const wb = new ExcelJS.Workbook(); await wb.xlsx.load(await f.arrayBuffer());
      folhas = wb.worksheets.map(ws => {
        const ls = [];
        ws.eachRow(r => { const v = []; for (let i = 1; i <= r.cellCount; i++) { const c = r.getCell(i).value; v.push(c && typeof c === 'object' && !(c instanceof Date) ? c.result ?? c.text ?? c.richText?.map(x => x.text).join('') ?? '' : c ?? ''); } ls.push(v); });
        return [ws.name, ls];
      });
    }
    folhas = folhas.map(([nome, ls]) => [nome, leFolha(ls)]).filter(([, l]) => l);
    if (!folhas.length) return estado('Este ficheiro não tem uma coluna com o ID da coleção e outra com o número da carta.', 9000);
    folhas = folhas.filter(([, l]) => l.length);
    if (!folhas.length) return estado('Não encontrei cartas neste ficheiro.', 6000);
    if (folhas.length > 1) {
      const texto = folhas.map(([n, l]) => `${n} (${conta(l)})`).join(', ');
      if (!await pergunta(`Repor ${folhas.length} listas?`, `O ficheiro tem: ${texto}. As listas com o mesmo nome ficam iguais às do ficheiro. As outras não mudam.`, [['Cancelar', false], ['Repor', true, 'cheio']])) return;
      if (!folhas.some(([n]) => porNome(n)?.id === PRINCIPAL) && !cartasDe(PRINCIPAL).length) await mudaNome(PRINCIPAL, folhas[0][0]);
      for (const [n, l] of folhas) await poeNaLista(l, porNome(n)?.id || await criaLista(n), true);
    } else {
      const [nome, l] = folhas[0];
      let modo = 'juntar';
      if (cartasDe().length) modo = await pergunta(`Importar ${conta(l)} cartas`, `Onde queres pôr estas cartas? A lista aberta é ${nomeLista()}.`, [['Cancelar', null], ['Trocar a lista toda', 'trocar'], ['Somar à lista', 'juntar'], ['Criar lista nova', 'nova', 'cheio']]);
      if (!modo) return;
      if (modo === 'nova') {
        const n = await pedeNome('Nome da lista nova', porNome(nome) ? '' : limpaNome(nome));
        if (!n) return;
        const id = await criaLista(n); await poeNaLista(l, id, true); abreLista(id);
      } else await poeNaLista(l, atual, modo === 'trocar');
    }
    desenha();
    atualizaPrecos();
  } catch (e) { desenha(); estado('Não consegui importar o ficheiro: ' + e.message, 9000); }
};

/* ───────────── Listas ───────────── */
/** Pede um nome de lista que ainda não exista. null = cancelado. */
function pedeNome(tit, valor = '', id = null) {
  const d = $('dNome');
  $('nTit').textContent = tit; $('nTxt').value = valor; $('nErro').textContent = '';
  return new Promise(ok => {
    let r = null;
    $('nForm').onsubmit = ev => {
      ev.preventDefault();
      const n = limpaNome($('nTxt').value), ja = porNome(n);
      if (!n) { $('nErro').textContent = 'Escreve um nome.'; return; }
      if (/^history$/i.test(n)) { $('nErro').textContent = 'O Excel não aceita este nome. Escolhe outro.'; return; }
      if (ja && ja.id !== id) { $('nErro').textContent = 'Já tens uma lista com esse nome.'; return; }
      r = n; d.close();
    };
    d.onclose = () => ok(r);
    d.showModal(); $('nTxt').select();
  });
}
async function mudaNome(id, nome) { const l = listas.get(id); l.nome = nome; await bd.guardarLista(l); }
async function novaLista() {
  const n = await pedeNome('Nova lista', `Deck ${listas.size}`);
  if (n) abreLista(await criaLista(n));
}
$('bNome').onclick = async () => {
  $('dMais').close();
  const n = await pedeNome('Mudar o nome da lista', nomeLista(), atual);
  if (n) { await mudaNome(atual, n); mostraLeitura(''); desenha(); }
};
$('bApagarLista').onclick = async () => {
  $('dMais').close();
  const id = atual, l = cartasDe(id), n = conta(l), pr = nomeLista(PRINCIPAL);
  const ops = [['Cancelar', null], ['Apagar com as cartas', 'apagar', 'perigo'], ...(n ? [[`Passar as cartas para ${pr}`, 'passar', 'cheio']] : [])];
  const que = await pergunta(`Apagar a lista ${nomeLista(id)}?`, n ? `Tem ${n} ${n === 1 ? 'carta' : 'cartas'}. Se as apagares, só voltam a partir de um Excel que tenhas guardado.` : 'Está vazia.', n ? ops : [ops[0], ['Apagar', 'apagar', 'cheio']]);
  if (!que) return;
  try {
    if (que === 'passar') await transfere(l, PRINCIPAL, true, true);
    else { await bd.troca(l.map(c => c.chave), []); l.forEach(c => cartas.delete(c.chave)); }
  } catch (e) { return semEspaco(e); }
  listas.delete(id); await bd.apagarLista(id);
  abreLista(PRINCIPAL);
};
/** Copia ou move cartas para outra lista: uma cópia de cada, ou todas. */
async function transfere(l, dest, mover, todas) {
  const agora = Date.now(), fora = [], dentro = new Map();
  for (const c of l) {
    const n = todas ? c.qtd : 1, chave = chaveDe(c.set, c.num, c.foil, c.lang, dest);
    const d = dentro.get(chave) || { ...(cartas.get(chave) || { ...c, chave, lista: dest, qtd: 0, criada: agora }) };
    d.qtd += n; d.mexida = agora; dentro.set(chave, d);
    if (mover) { if (c.qtd > n) dentro.set(c.chave, { ...c, qtd: c.qtd - n }); else fora.push(c.chave); }
  }
  await bd.troca(fora, [...dentro.values()]);
  fora.forEach(k => cartas.delete(k)); dentro.forEach((c, k) => cartas.set(k, c));
}
async function mandaEscolhidas(mover) {
  const l = [...escolhidas].map(k => cartas.get(k)).filter(Boolean), v = mover ? 'Mover' : 'Copiar';
  if (!l.length) return;
  let dest = await pergunta(`${v} para que lista?`, mover ? 'As cartas saem desta lista e passam para a outra.' : 'As cartas ficam nas duas listas.',
    [['Cancelar', null], ...[...listas.values()].filter(x => x.id !== atual).map(x => [x.nome, x.id]), ['Nova lista', '+', 'cheio']]);
  if (!dest) return;
  let todas = true;
  if (l.some(c => c.qtd > 1)) {
    const r = await pergunta('Quantas cópias?', 'Escolheste cartas de que tens mais do que uma.', [['Cancelar', null], ['Uma de cada', 'uma', 'cheio'], ['Todas as cópias', 'todas']]);
    if (!r) return;
    todas = r === 'todas';
  }
  if (dest === '+') { const n = await pedeNome('Nova lista', `Deck ${listas.size}`); if (!n) return; dest = await criaLista(n); }
  try { await transfere(l, dest, mover, todas); } catch (e) { return semEspaco(e); }
  const n = todas ? conta(l) : l.length;
  escolher = false; escolhidas.clear(); desenha();
  estado(`${n} ${n === 1 ? 'carta' : 'cartas'} ${mover ? (n === 1 ? 'movida' : 'movidas') : (n === 1 ? 'copiada' : 'copiadas')} para ${nomeLista(dest)}.`, 6000);
}
$('bEscolher').onclick = () => { escolher = !escolher; escolhidas.clear(); desenha(); };
$('eTudo').onclick = () => { const l = visiveis(), todas = l.every(c => escolhidas.has(c.chave)); l.forEach(c => todas ? escolhidas.delete(c.chave) : escolhidas.add(c.chave)); desenha(); };
$('eCopiar').onclick = () => mandaEscolhidas(false);
$('eMover').onclick = () => mandaEscolhidas(true);
$('bMais').onclick = () => {
  const t = prefs.get('copia', null);
  $('mLista').textContent = nomeLista(); $('bApagarLista').hidden = atual === PRINCIPAL;
  $('mInfo').textContent = `As listas ficam gravadas neste iPad, dentro desta app. ${t ? 'Última cópia em Excel: ' + new Date(t).toLocaleDateString('pt-PT') + '.' : 'Ainda não fizeste uma cópia em Excel nesta versão.'} Versão ${VERSAO}.`;
  $('dMais').showModal();
};

/* ───────────── Análise da lista ───────────── */
const TIPOS = [['Land', 'Terrenos'], ['Creature', 'Criaturas'], ['Planeswalker', 'Planeswalkers'], ['Battle', 'Batalhas'], ['Instant', 'Mágicas instantâneas'], ['Sorcery', 'Feitiços'], ['Artifact', 'Artefactos'], ['Enchantment', 'Encantamentos']];
function analisa(l) {
  const r = { total: 0, fichas: 0, semTipo: 0, valor: 0, somaVm: 0, naoTerr: 0, curva: Array(8).fill(0), tipos: {}, cores: {} };
  for (const c of l) {
    r.valor += (precoDe(c) ?? 0) * c.qtd;
    const t = (c.tipo || '').split(' // ')[0];
    if (/\bToken\b/.test(t)) { r.fichas += c.qtd; continue; }
    r.total += c.qtd;
    if (!t) { r.semTipo += c.qtd; continue; }
    const nome = TIPOS.find(([k]) => new RegExp(`\\b${k}\\b`).test(t))?.[1] || 'Outras';
    r.tipos[nome] = (r.tipos[nome] || 0) + c.qtd;
    if (nome === 'Terrenos') continue;
    r.naoTerr += c.qtd; r.somaVm += (c.vm || 0) * c.qtd;
    r.curva[Math.min(7, Math.floor(c.vm || 0))] += c.qtd;
    for (const k of c.cores ? [...c.cores] : ['-']) r.cores[k] = (r.cores[k] || 0) + c.qtd;
  }
  return r;
}
$('bAnalise').onclick = () => {
  const l = cartasDe(), r = analisa(l), num = (v, t) => el('div', {}, el('b', {}, v), el('span', {}, t));
  $('aTit').textContent = nomeLista();
  const barras = o => { const m = Math.max(1, ...o.map(x => x[1])); return el('div', { class: 'barras' }, ...o.flatMap(([t, n]) => [el('span', {}, t), el('i', { style: `width:${n / m * 100}%` }), el('b', {}, String(n))])); };
  const mc = Math.max(1, ...r.curva), avisos = [];
  if (r.fichas) avisos.push(`${r.fichas === 1 ? '1 ficha (token)' : r.fichas + ' fichas (tokens)'} à parte, sem contar para o total.`);
  if (r.semTipo) avisos.push(`Faltam os dados de ${r.semTipo} ${r.semTipo === 1 ? 'carta' : 'cartas'}. Abre a app com internet para os ir buscar.`);
  $('aCorpo').replaceChildren(...(l.length ? [
    el('div', { class: 'numeros' }, num(String(r.total), 'cartas'), num(String(r.tipos.Terrenos || 0), 'terrenos'),
      num(r.naoTerr ? (r.somaVm / r.naoTerr).toLocaleString('pt-PT', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '—', 'valor de mana médio, sem terrenos'), num(euro(r.valor), 'valor')),
    el('h3', {}, 'Cartas por valor de mana, sem terrenos'),
    el('div', { class: 'curva' }, ...r.curva.map((n, i) => el('div', {}, el('b', {}, String(n)), el('i', { style: `height:${n / mc * 96}px` }), el('span', {}, i === 7 ? '7+' : String(i))))),
    el('div', { class: 'duas' },
      el('section', {}, el('h3', {}, 'Tipos'), barras([...TIPOS.map(t => t[1]), 'Outras'].filter(t => r.tipos[t]).map(t => [t, r.tipos[t]]))),
      el('section', {}, el('h3', {}, 'Cores, sem terrenos'), barras([...'WUBRG-'].filter(k => r.cores[k]).map(k => [CORES[k] || 'Incolor', r.cores[k]])))),
    ...avisos.map(t => el('p', { class: 'nota' }, t)),
  ] : [el('p', {}, 'Esta lista ainda não tem cartas.')]));
  $('dAnalise').showModal();
};

/* ───────────── Interpretar o texto lido ───────────── */
const LING = { EN: 'EN', SP: 'ES', ES: 'ES', FR: 'FR', DE: 'DE', IT: 'IT', PT: 'PT', JP: 'JA', JA: 'JA', KR: 'KO', KO: 'KO', RU: 'RU', CS: 'ZHS', CT: 'ZHT' };
const RARID = { C: 'common', U: 'uncommon', R: 'rare', M: 'mythic', L: 'common' };
const base = s => s.toUpperCase().replace(/[OQD]/g, '0').replace(/[IL|]/g, '1').replace(/S/g, '5').replace(/B/g, '8').replace(/Z/g, '2').replace(/G/g, '6');
/** Acerta o ID lido com a lista de coleções, tolerando trocas como O/0 e S/5. */
function acertaSet(t) {
  t = t.toUpperCase();
  if (!colecoes.size) return /^[A-Z0-9]{3,4}$/.test(t) ? t : null;
  if (colecoes.has(t)) return t;
  const b = base(t), c = [...colecoes.keys()].filter(k => k.length === t.length && base(k) === b);
  return c.length === 1 ? c[0] : null;
}
const algarismos = s => s.toUpperCase().replace(/[OQD]/g, '0').replace(/[IL|]/g, '1').replace(/S/g, '5').replace(/B/g, '8').replace(/Z/g, '2').replace(/G/g, '6');
/** Texto do canto inferior esquerdo → { set, num, lang, rar } ou null. */
function interpreta(texto) {
  const ls = texto.split('\n').map(l => l.trim()).filter(Boolean);
  const reSet = /(?:^|[^A-Za-z0-9])([A-Z0-9]{3,5})(?: ?[^A-Za-z0-9\s]{0,3} ?| [^\s]{1,3} ?)(EN|SP|ES|FR|DE|IT|PT|JP|JA|KR|KO|RU|CS|CT)(?![A-Za-z0-9])/g;
  for (let i = 0; i < ls.length; i++) {
    for (const m of ls[i].matchAll(reSet)) {
      const set = acertaSet(m[1]);
      if (!set) continue;
      // O número está na linha acima; às vezes o leitor junta tudo na mesma linha
      for (const l of [ls[i - 1], ls[i].slice(0, m.index), ls[i - 2]]) {
        const n = l && leNumero(l);
        if (n) return { set, lang: LING[m[2]], bruto: [m[1], m[2]], ...n };
      }
    }
  }
  return null;
}
function leNumero(l) {
  const D = '[0-9OQDILSBZG|]';
  let m = l.match(new RegExp(`(?:^|[^A-Za-z0-9])(${D}{1,4}) ?/ ?(${D}{2,4})(?: +([CURMLTSP]))?(?![A-Za-z0-9])`));
  let n, rar;
  if (m) { n = m[1]; rar = m[3]; }
  else if ((m = l.match(new RegExp(`(?:^|[^A-Za-z0-9])([CURMLTSPB]) ?(${D}{4})(?![A-Za-z0-9])`)))) { rar = m[1]; n = m[2]; }
  else if ((m = l.match(new RegExp(`(?:^|[^A-Za-z0-9])(${D}{3,4})(?: +([CURMLTSP]))?(?![A-Za-z0-9])`)))) { n = m[1]; rar = m[2]; }
  if (!n || !/\d/.test(n)) return null;
  n = algarismos(n).replace(/^0+/, '');
  return n ? { num: n, rar } : null;
}
/** Entre o ID e o idioma, as cartas normais têm um ponto (•) e as foil uma estrela (★).
    Mede a altura desse sinal: true = estrela, false = ponto, null = não deu para ver. */
function temEstrela(blocos, [set, lang], tela) {
  for (const b of blocos || []) for (const p of b.paragraphs) for (const ln of p.lines) {
    const sm = ln.words.flatMap(w => w.symbols), t = sm.map(x => x.text[0] || ' ').join('');
    const i = t.indexOf(set), j = i < 0 ? -1 : t.indexOf(lang, i + set.length);
    if (j < 0) continue;
    const letras = sm.slice(i, i + set.length).map(x => x.bbox);
    const y0 = Math.min(...letras.map(q => q.y0)), y1 = Math.max(...letras.map(q => q.y1)), alt = y1 - y0;
    const x0 = letras.at(-1).x1 + 2, w = sm[j].bbox.x0 - 2 - x0;
    if (alt < 6 || w < alt * .25 || w > alt * 4) return null;
    const d = tela.getContext('2d').getImageData(x0, y0, w, alt).data;
    let cima = -1, baixo = -1;
    for (let y = 0; y < alt; y++) {
      let n = 0;
      for (let x = 0; x < w; x++) if (d[(y * w + x) * 4] < 110) n++;
      if (n >= 2) { if (cima < 0) cima = y; baixo = y; }
    }
    return cima < 0 ? null : (baixo - cima + 1) / alt > .6;
  }
  return null;
}
/** As fichas (T) vivem numa coleção própria no Scryfall: TEOE, TMH3… */
async function identifica(l) {
  if (l.rar === 'T') { const t = await procura('T' + l.set, l.num); if (t) return t; }
  return procura(l.set, l.num);
}

/* ───────────── Câmara ───────────── */
const video = $('video');
let fluxo = null, ligada = false, frente = false, zoom = 1, ocr = null, wakelock = null, audio = null;
let modoFoil = 'auto';  // auto | sim | não
const foilLigado = () => modoFoil === 'sim';

async function preparaLeitor() {
  if (ocr) return;
  $('leitura').textContent = 'A preparar o leitor. Na primeira vez demora um pouco.';
  await carregaLib(LIB_OCR);
  const w = await Tesseract.createWorker('eng', 1);
  await w.setParameters({ tessedit_pageseg_mode: '6', tessedit_do_invert: '0', load_system_dawg: '0', load_freq_dawg: '0' });
  ocr = w;
}
async function ligaCamara() {
  desligaCamara();
  if (!navigator.mediaDevices?.getUserMedia) throw new Error(isSecureContext ? 'Este browser não dá acesso à câmara.' : 'A câmara só funciona com a página aberta por https.');
  fluxo = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: frente ? 'user' : 'environment' }, width: { ideal: 3840 }, height: { ideal: 2160 } } });
  video.srcObject = fluxo;
  await video.play();
  const tr = fluxo.getVideoTracks()[0], cap = tr.getCapabilities?.() || {};
  tr.onended = () => { if (ligada) pausa('A câmara desligou-se. Toca para voltar a ligar.'); };
  if (cap.focusMode?.includes?.('continuous')) tr.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => {});
  $('bZoom').hidden = !(cap.zoom && cap.zoom.max >= 1.5); zoom = 1; $('bZoom').textContent = 'Zoom 1×';
  $('bLuz').hidden = !cap.torch; $('bLuz').setAttribute('aria-pressed', 'false');
}
function desligaCamara() { fluxo?.getTracks().forEach(t => { t.onended = null; t.stop(); }); fluxo = null; video.srcObject = null; }

let volta = 0;
async function inicia() {
  $('bIniciar').disabled = true; $('erro').hidden = true;
  try {
    audio ??= new (window.AudioContext || window.webkitAudioContext)(); audio.resume?.();
  } catch { /* sem som */ }
  try {
    await ligaCamara();
    $('inicio').hidden = true;
    carregaColecoes().catch(() => {});
    await preparaLeitor();
    ligada = true; mostraLeitura('');
    try { wakelock = await navigator.wakeLock?.request('screen'); } catch { /* opcional */ }
    navigator.storage?.persist?.().catch(() => {});
    ciclo(++volta);
  } catch (e) {
    desligaCamara();
    pausa(e.name === 'NotAllowedError' ? 'O acesso à câmara foi recusado. Autoriza em Definições › Apps › Safari › Câmara e tenta outra vez.' :
      e.name === 'NotFoundError' ? 'Não encontrei nenhuma câmara.' : e.message || String(e));
  }
  $('bIniciar').disabled = false;
}
function pausa(msg) {
  ligada = false; volta++; desligaCamara(); wakelock?.release?.(); wakelock = null;
  $('inicio').hidden = false; $('erro').textContent = msg || ''; $('erro').hidden = !msg; $('leitura').textContent = '';
}
$('bIniciar').onclick = inicia;
$('bPausa').onclick = () => pausa();
$('bTroca').onclick = async () => { frente = !frente; try { await ligaCamara(); } catch (e) { pausa(e.message); } };
$('bFoil').onclick = () => {
  modoFoil = { auto: 'sim', sim: 'não', 'não': 'auto' }[modoFoil];
  $('bFoil').textContent = 'Foil: ' + modoFoil; $('bFoil').setAttribute('aria-pressed', String(modoFoil !== 'auto'));
};
$('bSom').onclick = e => e.currentTarget.setAttribute('aria-pressed', String(e.currentTarget.getAttribute('aria-pressed') !== 'true'));
$('bZoom').onclick = () => {
  const t = fluxo?.getVideoTracks()[0]; if (!t) return;
  const max = t.getCapabilities().zoom.max;
  zoom = zoom === 1 ? 1.5 : zoom === 1.5 && max >= 2 ? 2 : 1;
  t.applyConstraints({ advanced: [{ zoom }] }).catch(() => {}); $('bZoom').textContent = `Zoom ${String(zoom).replace('.', ',')}×`;
};
$('bLuz').onclick = e => {
  const b = e.currentTarget, on = b.getAttribute('aria-pressed') !== 'true';
  fluxo?.getVideoTracks()[0]?.applyConstraints({ advanced: [{ torch: on }] }).then(() => b.setAttribute('aria-pressed', String(on)), () => {});
};
document.addEventListener('visibilitychange', () => { if (document.hidden && ligada) { pausa(); } });

function apito() {
  if (!audio || $('bSom').getAttribute('aria-pressed') !== 'true') return;
  const t = audio.currentTime, o = audio.createOscillator(), g = audio.createGain();
  o.frequency.setValueAtTime(880, t); o.frequency.setValueAtTime(1320, t + .07);
  g.gain.setValueAtTime(.18, t); g.gain.exponentialRampToValueAtTime(.001, t + .2);
  o.connect(g).connect(audio.destination); o.start(t); o.stop(t + .2);
}

/** Zona da moldura, convertida do ecrã para pixels do vídeo (object-fit: cover). */
function zona() {
  const v = video.getBoundingClientRect(), m = $('moldura').getBoundingClientRect();
  const W = video.videoWidth, H = video.videoHeight, e = Math.max(v.width / W, v.height / H);
  const ox = (v.width - W * e) / 2, oy = (v.height - H * e) / 2;
  return { x: Math.max(0, (m.left - v.left - ox) / e), y: Math.max(0, (m.top - v.top - oy) / e), w: Math.min(W, m.width / e), h: Math.min(H, m.height / e) };
}
const novoCanvas = () => { const c = document.createElement('canvas'); return { c, x: c.getContext('2d', { willReadFrequently: true }) }; };
let telaA = novoCanvas(), telaB = novoCanvas();
const mini = novoCanvas(), saida = novoCanvas();
mini.c.width = 48; mini.c.height = 16;

function captura(t) {
  const z = zona(), W = Math.round(Math.min(1500, Math.max(1100, z.w))), H = Math.round(W * z.h / z.w);
  if (t.c.width !== W || t.c.height !== H) { t.c.width = W; t.c.height = H; }
  t.x.drawImage(video, z.x, z.y, z.w, z.h, 0, 0, W, H);
  const d = t.x.getImageData(0, 0, W, H).data, g = new Uint8Array(W * H);
  for (let i = 0, j = 0; j < g.length; i += 4, j++) g[j] = (d[i] * 77 + d[i + 1] * 150 + d[i + 2] * 29) >> 8;
  let s = 0, n = 0;  // nitidez: energia das diferenças, numa grelha
  for (let y = 2; y < H - 2; y += 4) for (let x = 2; x < W - 2; x += 3) { const p = y * W + x, k = 4 * g[p] - g[p - 2] - g[p + 2] - g[p - 2 * W] - g[p + 2 * W]; s += k * k; n++; }
  return { g, W, H, nit: s / n };
}
/** Contraste local: texto claro sobre escuro passa a preto sobre branco (ou o contrário). */
function prepara({ g, W, H }, claro) {
  const S = new Uint32Array((W + 1) * (H + 1));
  for (let y = 0; y < H; y++) { let l = 0; for (let x = 0; x < W; x++) { l += g[y * W + x]; S[(y + 1) * (W + 1) + x + 1] = S[y * (W + 1) + x + 1] + l; } }
  const r = Math.round(W / 45), im = saida.x.createImageData(W, H), o = im.data;
  for (let y = 0; y < H; y++) {
    const y0 = Math.max(0, y - r), y1 = Math.min(H, y + r + 1);
    for (let x = 0; x < W; x++) {
      const x0 = Math.max(0, x - r), x1 = Math.min(W, x + r + 1);
      const m = (S[y1 * (W + 1) + x1] - S[y0 * (W + 1) + x1] - S[y1 * (W + 1) + x0] + S[y0 * (W + 1) + x0]) / ((y1 - y0) * (x1 - x0));
      const dif = claro ? g[y * W + x] - m : m - g[y * W + x];
      const v = 255 - Math.max(0, Math.min(255, (dif - 8) * 3.2)), i = (y * W + x) * 4;
      o[i] = o[i + 1] = o[i + 2] = v; o[i + 3] = 255;
    }
  }
  if (saida.c.width !== W || saida.c.height !== H) { saida.c.width = W; saida.c.height = H; }
  saida.x.putImageData(im, 0, 0);
  return saida.c;
}
function miniatura(t) {
  mini.x.drawImage(t.c, 0, 0, 48, 16);
  const d = mini.x.getImageData(0, 0, 48, 16).data, r = new Uint8Array(768);
  for (let i = 0; i < 768; i++) r[i] = d[i * 4 + 1];
  return r;
}
const diferenca = (a, b) => { let s = 0; for (let i = 0; i < a.length; i++) s += Math.abs(a[i] - b[i]); return s / a.length; };

/* A carta fica "presa" depois de entrar: só volta a contar quando sair da moldura e passar outra vez. */
let presa = null, votos = [], falhas = 0, claro = true;

async function ciclo(v) {
  while (ligada && v === volta) {
    if (!video.videoWidth || document.querySelector('dialog[open]')) { await espera(250); continue; }
    // Escolhe a imagem mais nítida de um conjunto curto, para apanhar a carta em movimento
    let melhor = null;
    for (let i = 0; i < 4; i++) {
      if (v !== volta || !video.videoWidth) break;
      const q = captura(telaB);
      if (!melhor || q.nit > melhor.nit) { melhor = q; [telaA, telaB] = [telaB, telaA]; }
      await espera(35);
    }
    if (v !== volta) return;
    if (!melhor) continue;
    const mi = miniatura(telaA);
    let l = null;
    if (melhor.nit > 12) {
      try {
        const tela = prepara(melhor, claro), { data } = await ocr.recognize(tela, {}, { text: true, blocks: true });
        l = interpreta(data.text);
        if (l) l.estrela = temEstrela(data.blocks, l.bruto, tela);
        else claro = !claro;  // na próxima tenta ao contrário: texto escuro em fundo claro
      }
      catch (e) { console.error(e); await espera(400); }
    } else await espera(80);
    if (v !== volta) return;
    await trata(l, mi);
  }
}

async function trata(l, mi) {
  if (!l) {
    falhas++;
    votos.push(null); votos = votos.slice(-5);
    if (presa && diferenca(mi, presa.mi) > 12 && ++presa.fora >= 2 && Date.now() - presa.vista > 700) presa = null;
    if (falhas > 3 && !presa) mostraLeitura('');
    return;
  }
  falhas = 0;
  const k = l.set + '|' + l.num;
  if (presa?.k === k) { presa.fora = 0; presa.vista = Date.now(); presa.mi = mi; return; }
  votos.push({ k, e: l.estrela }); votos = votos.slice(-5);
  const iguais = votos.filter(x => x?.k === k), n = iguais.length;
  const foil = modoFoil === 'auto' ? iguais.filter(x => x.e).length > iguais.filter(x => x.e === false).length : foilLigado();
  mostraLeitura(`${l.set} ${l.num}`);
  if (n < 2) { identifica(l).catch(() => {}); return; }  // adianta o pedido
  let s;
  try { s = await identifica(l); }
  catch {
    // Sem rede: guarda o ID e o número e completa depois
    if (!colecoes.has(l.set) || n < 3) return;
    const chave = chaveDe(l.set, l.num, foil, l.lang), ja = cartas.get(chave);
    const c = junta(ja || { set: l.set, num: l.num, nome: `${l.set} ${l.num}`, setNome: colecoes.get(l.set), precos: {}, pendente: true }, { foil, lang: l.lang });
    return aceita(k, mi, c);
  }
  if (!s) { mostraLeitura(`${l.set} ${l.num} não existe, a ler outra vez`); votos = []; return; }
  // A letra da raridade serve de confirmação: se não bater certo, exige mais leituras iguais
  if (RARID[l.rar] && s.rarity !== RARID[l.rar] && n < 4) return;
  aceita(k, mi, junta(dadosDe(s), { foil, lang: l.lang }));
}
function mostraLeitura(t) { $('leitura').textContent = t || (ligada && listas.size > 1 ? 'A juntar a ' + nomeLista() : ''); }
let ultima = null;
function aceita(k, mi, c) {
  presa = { k, mi, fora: 0, vista: Date.now() }; votos = [];
  ultima = { chave: c.chave, n: 1 };
  apito(); mostraAviso(c);
  $('moldura').classList.add('lida'); setTimeout(() => $('moldura').classList.remove('lida'), 450);
}
function mostraAviso(c) {
  $('avImg').src = c.img || 'data:,'; $('avNome').textContent = c.nome;
  const p = precoDe(c);
  $('avTxt').textContent = `${c.set} ${c.num}${c.foil ? ' foil' : ''}, ${p == null ? 'sem preço' : euro(p)}. ` + (c.qtd > 1 ? `Já tens ${c.qtd}` : 'Primeira cópia') + (listas.size > 1 ? ` em ${nomeLista(listaDe(c))}.` : '.');
  $('aviso').hidden = false;
  clearTimeout(mostraAviso.t); mostraAviso.t = setTimeout(() => { $('aviso').hidden = true; }, 9000);
}
$('avMais').onclick = () => { const c = cartas.get(ultima?.chave); if (!c) return; mudaQtd(c.chave, 1); ultima.n++; mostraAviso(c); };
$('avAnular').onclick = () => { if (ultima) { mudaQtd(ultima.chave, -1); if (--ultima.n > 0) { mostraAviso(cartas.get(ultima.chave)); return; } } ultima = null; $('aviso').hidden = true; };

/* ───────────── Arranque ───────────── */
let tFiltro;
$('filtro').oninput = () => { clearTimeout(tFiltro); tFiltro = setTimeout(() => { limite = 150; desenha(); }, 120); };
$('ordem').value = prefs.get('ordem', 'recente');
$('ordem').onchange = () => { prefs.set('ordem', $('ordem').value); limite = 150; desenha(); };
$('bRep').onclick = e => { soRep = !soRep; e.currentTarget.setAttribute('aria-pressed', soRep); e.currentTarget.classList.toggle('cheio', soRep); limite = 150; desenha(); };
$('mais').onclick = () => { limite += 150; desenha(); };

(async () => {
  try {
    await bd.abrir();
    for (const l of (await bd.listas()).sort((a, b) => a.criada - b.criada)) listas.set(l.id, l);
    for (const c of await bd.todas()) {
      cartas.set(c.chave, c);
      if (!listas.has(listaDe(c))) listas.set(c.lista, { id: c.lista, nome: `Lista recuperada ${listas.size}`, criada: Date.now() });
    }
    navigator.storage?.persist?.().catch(() => {});
  } catch { estado('Não consegui abrir as listas gravadas. Fecha a app e volta a abri-la antes de juntares cartas.'); }
  if (listas.has(prefs.get('lista'))) atual = prefs.get('lista');
  desenha();
  if (cartas.size) atualizaPrecos();
})();

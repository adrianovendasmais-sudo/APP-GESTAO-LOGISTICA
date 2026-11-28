/**
 * Agenda e Alertas — Google Apps Script (backend)
 * Abas: Bloco de Notas e Alertas (WhatsApp / e-mail).
 * Dados na aba oculta "Storage" (chave / valor JSON). Interface: arquivo "index".
 * Inclui: login com senha (hash + sessão) e backup diário.
 */
const APP_NOME = 'Agenda e Alertas'; // nome exibido, nos e-mails e nas pastas do Drive
const STORAGE_SHEET_NAME = 'Storage';

/* ===== API para o PWA (GitHub Pages): recebe {fn, args} por POST e responde JSON ===== */
const API_FUNCOES_ = {
  authCheck: authCheck,
  login: login,
  usuariosListar: usuariosListar,
  usuarioSalvar: usuarioSalvar,
  usuarioAcesso: usuarioAcesso,
  usuarioRemover: usuarioRemover,
  fotosListar: fotosListar,
  fotoSalvar: fotoSalvar,
  senhaAlterar: senhaAlterar,
  auditoriaListar: auditoriaListar,
  storageGet: storageGet,
  storageSet: storageSet,
  storageDelete: storageDelete,
  storageVer: storageVer,
  agendaEnviarAgora: agendaEnviarAgora,
  agendaAtivarGatilho: agendaAtivarGatilho,
  agendaTeste: agendaTeste,
  agendaGatilhoStatus: agendaGatilhoStatus,
  quadroSalvar: quadroSalvar,
  quadroMembros: quadroMembros,
  anexoEnviar: anexoEnviar,
  anexoBaixar: anexoBaixar,
  anexoExcluir: anexoExcluir,
  arquivoSalvar: arquivoSalvar,
  arquivoBaixar: arquivoBaixar,
  arquivoExcluir: arquivoExcluir,
  pedidosEnviarWa: pedidosEnviarWa,
  filaAtivarGatilho: filaAtivarGatilho,
  backupAgora: backupAgora,
  dadosSaude: dadosSaude
};
function doPost(e) {
  let saida;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!Object.prototype.hasOwnProperty.call(API_FUNCOES_, req.fn)) throw new Error('Função não permitida');
    const r = API_FUNCOES_[req.fn].apply(null, Array.isArray(req.args) ? req.args : []);
    saida = { ok: true, result: r === undefined ? null : r };
  } catch (err) {
    saida = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'ping')
    return ContentService.createTextOutput(JSON.stringify({ ok: true, app: APP_NOME })).setMimeType(ContentService.MimeType.JSON);
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_NOME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getStorageSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(STORAGE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STORAGE_SHEET_NAME);
    sheet.appendRow(['chave', 'valor_json', 'atualizado_em']);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 600);
    sheet.setColumnWidth(3, 160);
    try { sheet.hideSheet(); } catch (e) {}
  }
  return sheet;
}

function findKeyRow_(sheet, key) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const keys = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) return i + 2;
  return -1;
}

/* Cada célula aceita no máximo 50.000 caracteres: valores maiores são divididos em partes. */
const CHUNK_SIZE = 40000, CHUNK_MARK = '@@CHUNKS:';

function rawGet_(sheet, key) {
  const row = findKeyRow_(sheet, key);
  if (row === -1) return null;
  const v = sheet.getRange(row, 2).getValue();
  if (v === '' || v == null) return null;
  const s = String(v);
  if (s.indexOf(CHUNK_MARK) === 0) {
    const n = parseInt(s.slice(CHUNK_MARK.length), 10) || 0;
    let out = '';
    for (let i = 0; i < n; i++) {
      const r = findKeyRow_(sheet, key + '#' + i);
      out += r === -1 ? '' : String(sheet.getRange(r, 2).getValue());
    }
    return out;
  }
  return s;
}
function rawPut_(sheet, key, text) {
  const now = new Date();
  const put = (k, v) => {
    const r = findKeyRow_(sheet, k);
    if (r === -1) sheet.appendRow([k, v, now]); else sheet.getRange(r, 2, 1, 2).setValues([[v, now]]);
  };
  rawDropChunks_(sheet, key);
  text = String(text);
  if (text.length <= CHUNK_SIZE) { put(key, text); return; }
  const n = Math.ceil(text.length / CHUNK_SIZE);
  for (let i = 0; i < n; i++) put(key + '#' + i, text.substr(i * CHUNK_SIZE, CHUNK_SIZE));
  put(key, CHUNK_MARK + n);
}
function rawDropChunks_(sheet, key) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const keys = sheet.getRange(2, 1, last - 1, 1).getValues(), pre = key + '#';
  for (let i = keys.length - 1; i >= 0; i--) if (String(keys[i][0]).indexOf(pre) === 0) sheet.deleteRow(i + 2);
}

/* ===================== LOGIN, USUÁRIOS E PERMISSÕES ===================== */
const SESSAO_SEG = 21600; // 6 h
const ABAS_ = ['dash','emp','frota','consumo','inv','cd','rec','freq','ped','sep','conf','arq','notas','agenda','projpv'];
// Quais chaves de dados cada aba pode ler/gravar (o "dash" só lê).
const TABKEYS_ = {
  dash: ['employees','frequencia','frota_equipe','frota_custos','consumo_custos','inventario_itens','veiculos_frota','carregamentos_frota','pessoal_notas','pessoal_historico','fila_pedidos','fila_config','producao_funcionarios','producao_metas','agendamento_recebimento','agendamento_dias','frota_categorias','consumo_categorias','inventario_categorias'],
  emp: ['employees','frota_equipe','pessoal_notas','pessoal_historico'],
  frota: ['frota_equipe','frota_custos','frota_categorias','veiculos_frota','carregamentos_frota','pessoal_notas','pessoal_historico'],
  consumo: ['consumo_custos','consumo_categorias'],
  inv: ['inventario_itens','inventario_categorias'],
  cd: ['projeto_cd','projeto_cd_categorias'],
  rec: ['agendamento_recebimento','agendamento_dias'],
  freq: ['frequencia'],
  ped: ['fila_pedidos','fila_config'],
  sep: ['producao_funcionarios','producao_metas'],
  conf: ['producao_funcionarios','producao_metas'],
  arq: ['arquivos_meta','arquivos_categorias'],
  notas: ['notas_bloco'],
  agenda: ['agenda_whatsapp','wa_config','email_config'],
  projpv: ['projetos_restrito'] // quadro restrito: só quem foi autorizado no cadastro de usuários
};
function hash_(salt, pass) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass));
}
// ---- Senhas: PBKDF2-HMAC-SHA256 em JS puro (Utilities.computeDigest por volta seria lento demais) ----
const K256_ = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
function sha256_(m) {
  let h0=0x6a09e667,h1=0xbb67ae85,h2=0x3c6ef372,h3=0xa54ff53a,h4=0x510e527f,h5=0x9b05688c,h6=0x1f83d9ab,h7=0x5be0cd19;
  const p = m.slice(); p.push(0x80); while (p.length % 64 !== 56) p.push(0);
  const bits = m.length * 8, hi = Math.floor(bits / 4294967296), lo = bits >>> 0;
  p.push((hi>>>24)&255,(hi>>>16)&255,(hi>>>8)&255,hi&255,(lo>>>24)&255,(lo>>>16)&255,(lo>>>8)&255,lo&255);
  const w = new Array(64);
  for (let i = 0; i < p.length; i += 64) {
    for (let k = 0; k < 16; k++) w[k] = (p[i+4*k]<<24)|(p[i+4*k+1]<<16)|(p[i+4*k+2]<<8)|p[i+4*k+3];
    for (let k = 16; k < 64; k++) {
      const a = w[k-15], b = w[k-2];
      w[k] = (w[k-16] + (((a>>>7)|(a<<25))^((a>>>18)|(a<<14))^(a>>>3)) + w[k-7] + (((b>>>17)|(b<<15))^((b>>>19)|(b<<13))^(b>>>10))) | 0;
    }
    let a=h0,b=h1,c=h2,d=h3,e=h4,f=h5,g=h6,h=h7;
    for (let k = 0; k < 64; k++) {
      const t1 = (h + (((e>>>6)|(e<<26))^((e>>>11)|(e<<21))^((e>>>25)|(e<<7))) + ((e&f)^(~e&g)) + K256_[k] + w[k]) | 0;
      const t2 = ((((a>>>2)|(a<<30))^((a>>>13)|(a<<19))^((a>>>22)|(a<<10))) + ((a&b)^(a&c)^(b&c))) | 0;
      h=g; g=f; f=e; e=(d+t1)|0; d=c; c=b; b=a; a=(t1+t2)|0;
    }
    h0=(h0+a)|0; h1=(h1+b)|0; h2=(h2+c)|0; h3=(h3+d)|0; h4=(h4+e)|0; h5=(h5+f)|0; h6=(h6+g)|0; h7=(h7+h)|0;
  }
  const o = []; [h0,h1,h2,h3,h4,h5,h6,h7].forEach(x => o.push((x>>>24)&255,(x>>>16)&255,(x>>>8)&255,x&255));
  return o;
}
function utf8_(s) {
  const o = [];
  for (let i = 0; i < s.length; i++) {
    let c = s.charCodeAt(i);
    if (c >= 0xd800 && c < 0xdc00 && i + 1 < s.length) { c = 0x10000 + ((c - 0xd800) << 10) + (s.charCodeAt(++i) - 0xdc00); }
    if (c < 0x80) o.push(c);
    else if (c < 0x800) o.push(0xc0 | (c >> 6), 0x80 | (c & 63));
    else if (c < 0x10000) o.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
    else o.push(0xf0 | (c >> 18), 0x80 | ((c >> 12) & 63), 0x80 | ((c >> 6) & 63), 0x80 | (c & 63));
  }
  return o;
}
function pbkdf2_(pass, salt, iter) {
  let k = utf8_(pass); if (k.length > 64) k = sha256_(k); while (k.length < 64) k.push(0);
  const ip = k.map(b => b ^ 0x36), op = k.map(b => b ^ 0x5c), hm = m => sha256_(op.concat(sha256_(ip.concat(m))));
  let u = hm(utf8_(salt).concat([0, 0, 0, 1])); const t = u.slice();
  for (let i = 1; i < iter; i++) { u = hm(u); for (let j = 0; j < 32; j++) t[j] ^= u[j]; }
  return t.map(b => (b < 16 ? '0' : '') + b.toString(16)).join('');
}
function hash2_(salt, pass) { return 'p1$' + pbkdf2_(String(pass), String(salt), 10000); }
// Aceita o formato antigo (SHA-256 simples) e o novo (p1$...). O antigo é convertido no próximo login.
function senhaOk_(x, p) {
  p = String(p || '');
  if (!x || !x.hash) return false;
  return String(x.hash).indexOf('p1$') === 0 ? x.hash === hash2_(x.salt, p) : x.hash === hash_(x.salt, p);
}
function migrarHash_(login, senha) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const todos = readKey_('usuarios') || [], x = todos.find(z => z.login === login);
    if (x && String(x.hash).indexOf('p1$') !== 0 && x.hash === hash_(x.salt, senha)) { x.hash = hash2_(x.salt, senha); writeKey_('usuarios', todos); }
  } finally { lock.releaseLock(); }
}
function bloqueado_(key) { if (/^(usuarios|backup|auditoria)/.test(String(key))) throw new Error('Chave protegida'); }
// Sessão = {login, perfil, abas, i}. Mudança de acesso/senha/remoção encerra as sessões antigas (rev_).
function sessao_(t) {
  const c = CacheService.getScriptCache(), raw = t ? c.get('tk_' + t) : null;
  if (!raw) throw new Error('SESSAO_EXPIRADA');
  let s; try { s = JSON.parse(raw); } catch (e) { throw new Error('SESSAO_EXPIRADA'); }
  if ((+c.get('rev_' + s.login) || 0) > s.i) throw new Error('SESSAO_EXPIRADA');
  return s;
}
function auth_(t) { return sessao_(t).login; }
function admin_(t) {
  const s = sessao_(t);
  if (s.perfil !== 'admin') throw new Error('Acesso restrito a administradores');
  return s.login;
}
function exige_(t, aba) {
  const s = sessao_(t);
  if (s.perfil !== 'admin' && (s.abas || []).indexOf(aba) < 0) throw new Error('Sem permissão para esta área');
  return s;
}
// Como exige_, mas também recusa quem tem a aba em modo somente leitura (ro) — para ações que alteram algo.
function exigeEsc_(t, aba) {
  const s = exige_(t, aba);
  if (s.perfil !== 'admin' && (s.ro || []).indexOf(aba) > -1) throw new Error('Sem permissão para alterar esta área (somente leitura)');
  return s;
}
// "projetos_equipe_ab12" / "projetos_restrito_ab12" (quadros extras) seguem as regras do quadro principal da aba.
function qBase_(k) { return String(k).replace(/^(projetos_equipe|projetos_restrito)_[a-z0-9]{4,24}$/, '$1').replace(/^frequencia_\d{4}$/, 'frequencia'); }
function permitido_(s, key, escrita) {
  key = qBase_(key);
  if (s.perfil === 'admin') return true;
  if (key === 'seed_version') return !escrita;
  if (key === 'projetos_equipe') return true; // quadro da equipe: todo usuário logado vê e edita a mesma tela
  const abas = (s.abas || []).filter(t => !escrita || (t !== 'dash' && (s.ro || []).indexOf(t) < 0));
  return abas.some(t => (TABKEYS_[t] || []).indexOf(key) > -1);
}
// Bloco de Notas, Alertas, WhatsApp/e-mail e o quadro "Projetos" são INDIVIDUAIS (só o quadro da Equipe é compartilhado):
// cada usuário lê/grava só a própria chave (ex.: agenda_whatsapp@login).
const NOTAS_KEY_ = 'notas_bloco';
const PRIV_KEYS_ = ['notas_bloco', 'agenda_whatsapp', 'wa_config', 'email_config', 'projetos_restrito'];
function chave_(s, key) { return (PRIV_KEYS_.indexOf(key) > -1 || /^projetos_restrito_[a-z0-9]{4,24}$/.test(String(key))) ? key + '@' + s.login : key; }
// O primeiro administrador da lista herda os dados antigos (que eram compartilhados) até gravar os próprios.
function primeiroAdmin_(users) {
  const l = users || readKey_('usuarios') || [], a = l.find(u => (u.perfil || 'admin') === 'admin');
  return a ? a.login : null;
}
// Usuário "dono" da execução atual (preenchido antes de enviar WhatsApp/e-mail).
let CTX_LOGIN_ = null, CTX_PRIM_ = null;
function cfg_(key) {
  const v = CTX_LOGIN_ ? readKey_(key + '@' + CTX_LOGIN_) : null;
  if (v != null) return v;
  return (CTX_LOGIN_ && CTX_LOGIN_ === CTX_PRIM_) ? readKey_(key) : null;
}
// ---- Restrição por setor (aba Pessoal) ----
// Usuário comum com a aba "emp" e setores marcados só enxerga/altera colaboradores desses setores.
// "FROTA" representa a Equipe da Frota. Lista vazia = todos os setores.
const SETOR_KEYS_ = {
  employees: d => String(d.setor || '').trim().toUpperCase(),
  frota_equipe: d => 'FROTA',
  pessoal_notas: d => String(d.setor || '').trim().toUpperCase(),
  pessoal_historico: d => String(d.setor || '').trim().toUpperCase(),
  frequencia: d => String(d.st || '').trim().toUpperCase()
};
function setorFn_(k) { return SETOR_KEYS_[qBase_(k)]; }
function setoresDe_(s) {
  if (s.perfil === 'admin' || (s.abas || []).indexOf('emp') < 0) return null;
  const l = (s.setores || []).map(x => String(x).trim().toUpperCase()).filter(Boolean);
  return l.length ? l : null;
}
function setoresOk_(arr) { return (arr || []).map(x => String(x).trim().toUpperCase()).filter(Boolean).filter((x, i, a) => a.indexOf(x) === i); }
function filtrarSetor_(s, key, texto) {
  const lim = setoresDe_(s), f = setorFn_(key);
  if (!lim || !f || texto === null) return texto;
  let arr; try { arr = JSON.parse(texto); } catch (e) { return texto; }
  if (!Array.isArray(arr)) return texto;
  return JSON.stringify(arr.filter(d => lim.indexOf(f(d)) > -1));
}
// Grava mantendo intactos os registros dos setores que o usuário não enxerga.
function mesclarSetor_(s, sheet, key, valueJson) {
  const lim = setoresDe_(s), f = setorFn_(key);
  if (!lim || !f) return valueJson;
  let inc; try { inc = JSON.parse(valueJson); } catch (e) { throw new Error('Dados inválidos'); }
  if (!Array.isArray(inc)) throw new Error('Dados inválidos');
  if (inc.some(d => lim.indexOf(f(d)) < 0)) throw new Error('Você só pode lançar nos setores: ' + lim.join(', '));
  let full = []; try { full = JSON.parse(rawGet_(sheet, key) || '[]'); } catch (e) {}
  const kept = full.filter(d => lim.indexOf(f(d)) < 0), ids = {};
  kept.forEach(d => { ids[d.id] = 1; });
  if (inc.some(d => ids[d.id])) throw new Error('Conflito de identificação. Recarregue a página e tente de novo.');
  return JSON.stringify(kept.concat(inc));
}
function revogar_(login) { CacheService.getScriptCache().put('rev_' + login, String(Date.now()), SESSAO_SEG); }
function authCheck(t) {
  const s = sessao_(t), x = (readKey_('usuarios') || []).find(z => z.login === s.login);
  return { login: s.login, perfil: s.perfil, abas: s.abas || [], setores: s.setores || [], ro: s.ro || [], trocar: !!(x && x.trocar) };
}

function auditar_(user, key) { // usar dentro de um lock já obtido
  try {
    const L = readKey_('auditoria') || [], u = L[L.length - 1], agora = Date.now();
    if (u && u.u === user && u.k === key && agora - u.t < 300000) return;
    L.push({ u: user, k: key, t: agora });
    while (L.length > 500) L.shift();
    writeKey_('auditoria', L);
  } catch (e) {}
}
function login(u, p) {
  u = String(u || '').trim().toLowerCase();
  const c = CacheService.getScriptCache(), kf = 'fail_' + u, f = +c.get(kf) || 0;
  if (f >= 5) throw new Error('Muitas tentativas. Aguarde 10 minutos.');
  const x = (readKey_('usuarios') || []).find(z => z.login === u);
  if (!senhaOk_(x, p)) {
    c.put(kf, String(f + 1), 600);
    throw new Error('Usuário ou senha inválidos');
  }
  c.remove(kf);
  if (String(x.hash).indexOf('p1$') !== 0) { try { migrarHash_(u, String(p || '')); } catch (e) {} }
  const perfil = x.perfil || 'admin', abas = perfil === 'admin' ? [] : (x.abas || []), setores = perfil === 'admin' ? [] : (x.setores || []), ro = perfil === 'admin' ? [] : (x.ro || []);
  const t = Utilities.getUuid() + Utilities.getUuid();
  c.put('tk_' + t, JSON.stringify({ login: u, perfil: perfil, abas: abas, setores: setores, ro: ro, i: Date.now() }), SESSAO_SEG);
  if (perfil !== 'admin') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { auditar_(u, '#login'); } finally { lock.releaseLock(); }
  }
  return { token: t, login: u, perfil: perfil, abas: abas, setores: setores, ro: ro, trocar: !!x.trocar };
}
function abasOk_(abas) {
  abas = (abas || []).filter(a => ABAS_.indexOf(a) > -1);
  if (!abas.length) throw new Error('Marque pelo menos uma aba para este usuário');
  return abas;
}
// perfil: 'admin' | 'user' | vazio (mantém o atual; novo vira 'user'). abas: lista (ou vazio = mantém).
function criarUsuario(login, senha, perfil, abas, setores, ro, trocar) {
  login = String(login || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(login)) throw new Error('Login: 3 a 30 caracteres (letras, números, ponto, hífen ou _)');
  if (String(senha || '').length < 6) throw new Error('A senha precisa ter pelo menos 6 caracteres');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const todos = readKey_('usuarios') || [], atual = todos.find(u => u.login === login), salt = Utilities.getUuid();
    const pf = perfil === 'admin' || perfil === 'user' ? perfil : (atual ? (atual.perfil || 'admin') : 'user');
    const ab = pf === 'admin' ? [] : abasOk_(Array.isArray(abas) && abas.length ? abas : (atual && atual.abas) || []);
    const l = todos.filter(u => u.login !== login);
    const st = pf === 'admin' || ab.indexOf('emp') < 0 ? [] : (Array.isArray(setores) ? setoresOk_(setores) : setoresOk_(atual && atual.setores));
    const rd = pf === 'admin' ? [] : (Array.isArray(ro) ? ro.filter(a => ab.indexOf(a) > -1) : ((atual && atual.ro) || []).filter(a => ab.indexOf(a) > -1));
    l.push({ login: login, salt: salt, hash: hash2_(salt, senha), perfil: pf, abas: ab, setores: st, ro: rd, trocar: !!trocar });
    writeKey_('usuarios', l);
    revogar_(login);
  } finally { lock.releaseLock(); }
}
// Uso pelo editor (só para criar o primeiro administrador). Depois use a tela "Usuários".
function novoUsuario() { criarUsuario('admin', 'TROQUE-ESTA-SENHA', 'admin'); }

function usuariosListar(token) {
  admin_(token);
  return (readKey_('usuarios') || []).map(u => ({ login: u.login, perfil: u.perfil || 'admin', abas: u.abas || [], setores: u.setores || [], ro: u.ro || [], trocar: !!u.trocar }))
    .sort((a, b) => a.login.localeCompare(b.login));
}
function usuarioSalvar(login, senha, perfil, abas, setores, ro, token) {
  admin_(token);
  login = String(login || '').trim().toLowerCase();
  const todos = readKey_('usuarios') || [], atual = todos.find(u => u.login === login);
  const admins = todos.filter(u => (u.perfil || 'admin') === 'admin').length;
  if (perfil === 'user' && atual && (atual.perfil || 'admin') === 'admin' && admins <= 1)
    throw new Error('Mantenha pelo menos um administrador');
  criarUsuario(login, senha, perfil, abas, setores, ro, true); // senha definida pelo administrador = provisória
  return atual ? 'Usuário atualizado' : 'Usuário criado';
}
function usuarioAcesso(login, perfil, abas, setores, ro, token) {
  const eu = admin_(token);
  login = String(login || '').trim().toLowerCase();
  if (login === eu) throw new Error('Você não pode alterar o próprio acesso');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const todos = readKey_('usuarios') || [], alvo = todos.find(u => u.login === login);
    if (!alvo) throw new Error('Usuário não encontrado');
    const admins = todos.filter(u => (u.perfil || 'admin') === 'admin').length;
    if (perfil === 'user' && (alvo.perfil || 'admin') === 'admin' && admins <= 1) throw new Error('Mantenha pelo menos um administrador');
    alvo.perfil = perfil === 'admin' ? 'admin' : 'user';
    alvo.abas = alvo.perfil === 'admin' ? [] : abasOk_(abas);
    alvo.setores = alvo.perfil === 'admin' || alvo.abas.indexOf('emp') < 0 ? [] : setoresOk_(setores);
    alvo.ro = alvo.perfil === 'admin' ? [] : (Array.isArray(ro) ? ro.filter(a => alvo.abas.indexOf(a) > -1) : []);
    writeKey_('usuarios', todos);
    revogar_(login);
    return true;
  } finally { lock.releaseLock(); }
}
function usuarioRemover(login, token) {
  const eu = admin_(token);
  login = String(login || '').trim().toLowerCase();
  if (login === eu) throw new Error('Você não pode remover o próprio usuário');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const todos = readKey_('usuarios') || [], alvo = todos.find(u => u.login === login);
    if (!alvo) throw new Error('Usuário não encontrado');
    const admins = todos.filter(u => (u.perfil || 'admin') === 'admin').length;
    if ((alvo.perfil || 'admin') === 'admin' && admins <= 1) throw new Error('Mantenha pelo menos um administrador');
    writeKey_('usuarios', todos.filter(u => u.login !== login));
    const fo = readKey_('fotos'); if (fo && fo[login]) { delete fo[login]; writeKey_('fotos', fo); }
    revogar_(login);
    return true;
  } finally { lock.releaseLock(); }
}

// ===== Foto do usuário (miniatura JPEG pequena, guardada em 'fotos') =====
function fotosListar(token) {
  auth_(token);
  return readKey_('fotos') || {};
}
function fotoSalvar(dataUri, token) {
  const eu = auth_(token);
  dataUri = String(dataUri || '');
  if (dataUri && (!/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(dataUri) || dataUri.length > 30000)) throw new Error('Imagem inválida ou grande demais');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const f = readKey_('fotos') || {};
    if (dataUri) f[eu] = dataUri; else delete f[eu];
    writeKey_('fotos', f);
    return true;
  } finally { lock.releaseLock(); }
}
// Cada pessoa troca a própria senha.
function senhaAlterar(atual, nova, token) {
  const u = auth_(token);
  if (String(nova || '').length < 6) throw new Error('A nova senha precisa ter pelo menos 6 caracteres');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const todos = readKey_('usuarios') || [], x = todos.find(z => z.login === u);
    if (!senhaOk_(x, atual)) throw new Error('Senha atual incorreta');
    x.salt = Utilities.getUuid(); x.hash = hash2_(x.salt, String(nova)); x.trocar = false;
    writeKey_('usuarios', todos);
    return true;
  } finally { lock.releaseLock(); }
}
// Atividade dos usuários (só administrador).
function auditoriaListar(token) {
  admin_(token);
  const tz = Session.getScriptTimeZone();
  return (readKey_('auditoria') || []).slice(-200).reverse()
    .map(e => ({ u: e.u, k: e.k, t: Utilities.formatDate(new Date(e.t), tz, 'dd/MM/yyyy HH:mm') }));
}

/* ===================== ARMAZENAMENTO (exige login e permissão) ===================== */
function storageGet(key, token) {
  const s = sessao_(token); bloqueado_(key);
  if (!permitido_(s, key, false)) throw new Error('Sem permissão para esta área');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getStorageSheet_(), k = chave_(s, key);
    let v = rawGet_(sh, k);
    // Dados antigos (eram compartilhados): notas -> qualquer admin herda; alertas/config -> só o 1º admin (evita envio em duplicidade).
    if (v === null && k !== key && s.perfil === 'admin' && (key === NOTAS_KEY_ || s.login === primeiroAdmin_())) v = rawGet_(sh, key);
    return filtrarSetor_(s, key, v);
  } finally { lock.releaseLock(); }
}
function storageSet(key, valueJson, token) {
  const s = sessao_(token); bloqueado_(key);
  if (!permitido_(s, key, true)) throw new Error('Sem permissão para alterar esta área');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getStorageSheet_();
    rawPut_(sh, chave_(s, key), mesclarSetor_(s, sh, key, valueJson));
    if (s.perfil !== 'admin') auditar_(s.login, key);
    return true;
  } finally { lock.releaseLock(); }
}
// Versões (data da última gravação) das chaves: o app usa para saber se outro aparelho salvou algo novo, sem baixar tudo.
function storageVer(keys, token) {
  const s = sessao_(token), sh = getStorageSheet_(), lr = sh.getLastRow(), out = {};
  if (lr < 2) return out;
  const idx = {}; sh.getRange(2, 1, lr - 1, 3).getValues().forEach(r => { idx[r[0]] = r[2]; });
  (Array.isArray(keys) ? keys : []).slice(0, 80).forEach(key => {
    key = String(key);
    if (/^(usuarios|backup|auditoria)/.test(key) || !permitido_(s, key, false)) return;
    let v = idx[chave_(s, key)];
    if (v == null) return;
    out[key] = v instanceof Date ? v.getTime() : (Date.parse(v) || 0);
  });
  return out;
}
function storageDelete(key, token) {
  const s = sessao_(token); bloqueado_(key);
  if (!permitido_(s, key, true)) throw new Error('Sem permissão para alterar esta área');
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (setoresDe_(s) && setorFn_(key)) throw new Error('Sem permissão para alterar esta área');
    const sheet = getStorageSheet_(), k = chave_(s, key);
    rawDropChunks_(sheet, k);
    const row = findKeyRow_(sheet, k);
    if (row !== -1) sheet.deleteRow(row);
    return true;
  } finally { lock.releaseLock(); }
}

/* ===================== ALERTAS · WHATSAPP (CallMeBot) e E-MAIL ===================== */
// Leitura/gravação sem lock próprio (use dentro de um lock já obtido).
function readKey_(k) {
  const v = rawGet_(getStorageSheet_(), k);
  return v ? JSON.parse(v) : null;
}
function writeKey_(k, obj) {
  rawPut_(getStorageSheet_(), k, JSON.stringify(obj));
}
function waEnviar_(texto) {
  const c = cfg_('wa_config');
  if (!c || !c.phone || !c.apikey) throw new Error('Configure o WhatsApp (número e API key)');
  const url = 'https://api.callmebot.com/whatsapp.php?phone=%2B' + encodeURIComponent(c.phone) +
    '&text=' + encodeURIComponent(texto) + '&apikey=' + encodeURIComponent(c.apikey);
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const body = r.getContentText();
  if (r.getResponseCode() !== 200 || /error/i.test(body)) {
    const clean = body.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim(), i = clean.search(/APIKey/i);
    throw new Error(i > -1 ? clean.slice(i, i + 150) : (clean.slice(-150) || ('HTTP ' + r.getResponseCode())));
  }
}
const REC_OK_ = ['diaria', 'diasuteis', 'segqua', 'terqui', 'semanal', 'mensal'];
const DIAS_ = { diasuteis: [1, 2, 3, 4, 5], segqua: [1, 3, 5], terqui: [2, 4] }; // 0=dom ... 6=sáb
// Próxima data/hora futura de um alerta recorrente (diaria | diasuteis | segqua | terqui | semanal | mensal).
function proximoEnvio_(datahora, rec, tz, diaBase) {
  const fmt = "yyyy-MM-dd'T'HH:mm", agora = Utilities.formatDate(new Date(), tz, fmt);
  const m = String(datahora).match(/(\d+)-(\d+)-(\d+)T(\d+):(\d+)/);
  if (!m) return datahora;
  const ano = +m[1], mes = +m[2] - 1, dia0 = +diaBase || +m[3], hh = +m[4], mi = +m[5];
  let d = new Date(ano, mes, dia0, hh, mi), s = datahora, n = 0, k = 0;
  while (s <= agora && n++ < 2000) {
    if (rec === 'mensal') { // mesmo dia do mês (se não existir, usa o último dia)
      k++;
      const alvo = new Date(ano, mes + k, 1, hh, mi), ult = new Date(alvo.getFullYear(), alvo.getMonth() + 1, 0).getDate();
      d = new Date(alvo.getFullYear(), alvo.getMonth(), Math.min(dia0, ult), hh, mi);
    } else if (DIAS_[rec]) { // próximo dia da semana permitido (dias úteis, seg/qua/sex, ter/qui)
      do { d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1, hh, mi); } while (DIAS_[rec].indexOf(d.getDay()) < 0);
    } else {
      d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + (rec === 'semanal' ? 7 : 1), hh, mi);
    }
    s = Utilities.formatDate(d, tz, fmt);
  }
  return s;
}
function emailEnviar_(a) {
  const c = cfg_('email_config');
  if (!c || !c.to) throw new Error('E-mail não configurado (destinatários)');
  MailApp.sendEmail({
    to: c.to,
    subject: a.titulo || ('Alerta · ' + APP_NOME),
    body: a.mensagem + '\n\n— ' + APP_NOME,
    name: APP_NOME
  });
}
// Envia pelos canais escolhidos no alerta (ambos | whatsapp | email).
function enviarAlerta_(a) {
  const canal = a.canal || 'ambos';
  const wa = cfg_('wa_config'), em = cfg_('email_config');
  const waOk = !!(wa && wa.phone && wa.apikey), emOk = !!(em && em.to);
  const usaWa = canal === 'ambos' || canal === 'whatsapp';
  const usaEm = canal === 'ambos' || canal === 'email';
  let enviados = 0; const erros = [];
  if (usaWa) {
    if (waOk) { try { waEnviar_((a.titulo ? a.titulo + '\n' : '') + a.mensagem); enviados++; } catch (e) { erros.push('WhatsApp: ' + (e.message || e)); } }
    else if (canal === 'whatsapp') erros.push('WhatsApp não configurado');
  }
  if (usaEm) {
    if (emOk) { try { emailEnviar_(a); enviados++; } catch (e) { erros.push('E-mail: ' + (e.message || e)); } }
    else if (canal === 'email') erros.push('E-mail não configurado');
  }
  if (!enviados) throw new Error(erros.join(' | ') || 'Nenhum canal configurado (WhatsApp ou e-mail)');
  return erros.join(' | ');
}
// Guarda os últimos 10 envios (ok/erro) de cada alerta.
function histAdd_(a, ok, msg, tz, origem) {
  a.hist = (a.hist || []).concat([{ t: Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm'), ok: !!ok, m: ((origem ? origem + ' · ' : '') + String(msg || '')).slice(0, 120) }]).slice(-10);
}
// Lembrete antecipado ("avisar X min antes"): um por ocorrência, sem mudar status nem data do alerta.
function lembrarItem_(a, tz) {
  a.avisadoPara = a.datahora;
  const m = String(a.datahora).match(/(\d+)-(\d+)-(\d+)T(\d+):(\d+)/);
  if (!m) return;
  const min = Math.max(1, Math.round((new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]).getTime() - Date.now()) / 60000));
  const quando = min >= 1440 ? Math.round(min / 1440) + ' dia(s)' : min >= 60 ? Math.round(min / 60) + ' h' : min + ' min';
  const l = { titulo: '⏰ Em ' + quando + ': ' + (a.titulo || ''), mensagem: String(a.mensagem || '') + '\n(Horário: ' + m[3] + '/' + m[2] + ' às ' + m[4] + ':' + m[5] + ')', canal: a.canal };
  try { enviarAlerta_(l); histAdd_(a, true, '', tz, 'lembrete'); }
  catch (e) { histAdd_(a, false, String(e.message || e), tz, 'lembrete'); }
}
// Avança um alerta recorrente; se passar da data "repetir até", ele termina (status enviado).
function avancar_(a, rec, tz) {
  if (rec === 'mensal' && !a.dia0) a.dia0 = +String(a.datahora).slice(8, 10);
  a.datahora = proximoEnvio_(a.datahora, rec, tz, a.dia0);
  if (a.ate && String(a.datahora).slice(0, 10) > String(a.ate).slice(0, 10)) a.status = 'enviado';
}
function enviarItem_(a, tz) {
  const rec = REC_OK_.indexOf(a.recorrencia) > -1 ? a.recorrencia : '';
  try {
    a.erro = enviarAlerta_(a).slice(0, 120);
    a.enviadoEm = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm');
    histAdd_(a, true, a.erro, tz, 'automático');
    if (rec) avancar_(a, rec, tz); else a.status = 'enviado';
  } catch (e) {
    a.erro = String(e.message || e).slice(0, 120);
    histAdd_(a, false, a.erro, tz, 'automático');
    // Recorrente: registra o erro mas segue para a próxima ocorrência (não para de vez).
    if (rec) avancar_(a, rec, tz); else a.status = 'erro';
  }
}
// Resumo diário: manda a agenda completa de hoje (compromissos + tarefas), uma vez por dia (hora escolhida em Configurar WhatsApp).
function resumoDiario_(tz, ag) {
  const wa = cfg_('wa_config'), h = parseInt(wa && wa.resumo, 10);
  if (!h) return;
  const agora = new Date(), hoje = Utilities.formatDate(agora, tz, 'yyyy-MM-dd'), hr = parseInt(Utilities.formatDate(agora, tz, 'H'), 10);
  if (hr < h || hr > h + 2) return;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('agenda_resumo_dia@' + CTX_LOGIN_) === hoje) return;
  props.setProperty('agenda_resumo_dia@' + CTX_LOGIN_, hoje); // uma tentativa por dia
  const L = ag.filter(a => ocorre_(a, hoje) && (a.feitos || []).indexOf(hoje) < 0);
  const pz = prazosCartoes_(hoje, CTX_LOGIN_);
  if (!L.length && !pz.length) return;
  const dt = a => a.diatodo === '1' || a.diatodo === true;
  const horas = L.filter(a => !dt(a)).sort((x, y) => String(x.datahora).slice(11, 16).localeCompare(String(y.datahora).slice(11, 16)));
  const linhas = horas.map(a => String(a.datahora).slice(11, 16) + ' · ' + (a.titulo || '')).concat(L.filter(dt).map(a => '• ' + (a.titulo || '')));
  if (pz.length) {
    linhas.push('— Prazos nos quadros —');
    pz.forEach(p => linhas.push('• [' + p.q + '] ' + p.t + (p.due < hoje ? ' (venceu ' + p.due.slice(8, 10) + '/' + p.due.slice(5, 7) + ')' : '')));
  }
  try { enviarAlerta_({ titulo: '📅 Agenda de hoje (' + (L.length + pz.length) + ')', mensagem: linhas.join('\n'), canal: 'ambos' }); } catch (e) {}
}
// O alerta/compromisso "a" cai no dia ds (yyyy-MM-dd)? Considera repetições e "repetir até".
function ocorre_(a, ds) {
  const b = String(a.datahora || '').slice(0, 10); if (!b) return false;
  const r = a.recorrencia || 'nenhuma';
  if (r === 'nenhuma') return b === ds;
  if (ds < b || (a.ate && ds > String(a.ate).slice(0, 10))) return false;
  const p = s => { const q = s.split('-').map(Number); return new Date(q[0], q[1] - 1, q[2]); }, d = p(ds), w = d.getDay();
  if (r === 'diaria') return true;
  if (DIAS_[r]) return DIAS_[r].indexOf(w) > -1;
  if (r === 'semanal') return p(b).getDay() === w;
  if (r === 'mensal') { const ult = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate(); return d.getDate() === Math.min(+(a.dia0 || b.slice(8, 10)), ult); }
  return false;
}
// Chamada pelo gatilho de tempo (a cada 5 min): envia o que estiver vencido.
// Roda a cada 5 min: processa a agenda de CADA usuário, com o WhatsApp/e-mail de cada um.
function agendaProcessar() {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const tz = Session.getScriptTimeZone();
    const agora = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm");
    try { PropertiesService.getScriptProperties().setProperty('agenda_ult', String(Date.now())); } catch (e) {}
    const us = readKey_('usuarios') || [], prim = primeiroAdmin_(us);
    us.forEach(u => {
      try { CTX_LOGIN_ = u.login; CTX_PRIM_ = prim; agendaProcessarUsuario_(u.login, prim, tz, agora); } catch (e) {}
    });
    CTX_LOGIN_ = null; CTX_PRIM_ = null;
  } finally { lock.releaseLock(); }
}
// Agenda do usuário (o 1º administrador herda a antiga, compartilhada, até gravar a dele).
function agendaDe_(login, prim) {
  const v = readKey_('agenda_whatsapp@' + login);
  if (v != null) return v;
  return login === prim ? (readKey_('agenda_whatsapp') || []) : [];
}
function agendaProcessarUsuario_(login, prim, tz, agora) {
  const ag = agendaDe_(login, prim); let ch = false;
  const limite = min => Utilities.formatDate(new Date(Date.now() + min * 60000), tz, "yyyy-MM-dd'T'HH:mm");
  ag.forEach(a => {
    if (a.status !== 'pendente' || !a.datahora || a.canal === 'nenhum' || a.diatodo === '1' || a.diatodo === true) return;
    if (a.datahora <= agora) { enviarItem_(a, tz); ch = true; return; }
    const antes = parseInt(a.antes, 10) || 0;
    if (antes > 0 && a.avisadoPara !== a.datahora && a.datahora <= limite(antes)) { lembrarItem_(a, tz); ch = true; }
  });
  if (ch) writeKey_('agenda_whatsapp@' + login, ag);
  try { resumoDiario_(tz, ag); } catch (e) {}
  try { avisosPrazo_(tz, login); } catch (e) {}
}
// Botão "📲" da interface.
function agendaEnviarAgora(id, token) {
  const s = exigeEsc_(token, 'agenda');
  CTX_LOGIN_ = s.login; CTX_PRIM_ = primeiroAdmin_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ag = agendaDe_(s.login, CTX_PRIM_), a = ag.find(x => x.id == id);
    if (!a) throw new Error('Agendamento não encontrado');
    a.erro = enviarAlerta_(a).slice(0, 120);
    a.enviadoEm = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
    histAdd_(a, true, a.erro, Session.getScriptTimeZone(), 'manual');
    if (REC_OK_.indexOf(a.recorrencia) < 0) a.status = 'enviado';
    writeKey_('agenda_whatsapp@' + s.login, ag);
    return a.erro ? 'Enviado, mas com aviso: ' + a.erro : 'Alerta enviado';
  } finally { lock.releaseLock(); }
}
function agendaAtivarGatilho(token) {
  exigeEsc_(token, 'agenda');
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'agendaProcessar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('agendaProcessar').timeBased().everyMinutes(5).create();
  return 'Envio automático ativado (verifica a cada 5 minutos)';
}

// Botão "Enviar mensagem de teste" das configurações (usa o que já está salvo).
function agendaTeste(canal, token) {
  const s = exigeEsc_(token, 'agenda');
  CTX_LOGIN_ = s.login; CTX_PRIM_ = primeiroAdmin_();
  const a = { titulo: 'Teste · ' + APP_NOME, mensagem: 'Mensagem de teste enviada em ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') + '. Se você recebeu isto, o envio está funcionando.' };
  if (canal === 'email') { emailEnviar_(a); return 'E-mail de teste enviado'; }
  waEnviar_(a.titulo + '\n' + a.mensagem);
  return 'WhatsApp de teste enviado';
}
// ===================== QUADROS (estilo Trello) =====================
// projetos_equipe  -> todos os usuários logados (mesma tela para todos)
// projetos_restrito -> só admin e quem tem a aba "projpv" no cadastro de usuários
const QUADROS_ = ['projetos_equipe', 'projetos_restrito'];
// Grava o quadro só se ninguém alterou desde que você carregou (controle de versão "rev").
// Se houve alteração no meio, devolve {conflito:true} e o app refaz a operação sobre a versão nova.
function quadroSalvar(key, valueJson, baseRev, token) {
  const s = sessao_(token);
  if (!/^projetos_(equipe|restrito)(_[a-z0-9]{4,24})?$/.test(String(key))) throw new Error('Quadro inválido');
  if (!permitido_(s, key, true)) throw new Error('Sem permissão para alterar este quadro');
  if (String(valueJson).length > 900000) throw new Error('Quadro muito grande: arquive ou exclua cartões antigos');
  let avisos = [], res = null;
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = getStorageSheet_(), k = chave_(s, key);
    let cur = rawGet_(sh, k);
    if (cur === null && k !== key && s.perfil === 'admin' && s.login === primeiroAdmin_()) cur = rawGet_(sh, key); // herdou o quadro antigo
    let rev = 0; if (cur) { try { rev = +JSON.parse(cur).rev || 0; } catch (e) {} }
    if (rev !== (+baseRev || 0)) return { conflito: true, rev: rev };
    const o = JSON.parse(valueJson); o.rev = rev + 1;
    rawPut_(sh, k, JSON.stringify(o));
    if (s.perfil !== 'admin') auditar_(s.login, key);
    if (/^projetos_equipe(_|$)/.test(key)) { let ant = null; try { ant = cur ? JSON.parse(cur) : null; } catch (e) {} avisos = quadroAvisos_(ant, o, s.login); }
    res = { ok: true, rev: o.rev };
  } finally { lock.releaseLock(); }
  if (avisos.length) quadroAvisar_(avisos); // fora do lock: não trava quem está salvando
  return res;
}
// ---- Anexos dos cartões (ficam no Drive do dono do script, em pasta privada; ninguém recebe link público) ----
const ANEXO_PASTA_ = 'PBPLAST Projetos - Anexos', ANEXO_MAX_ = 10 * 1024 * 1024; // 10 MB por arquivo
function anexoChave_(kind) {
  if (kind === 'projeq') return 'projetos_equipe';
  if (kind === 'projpv') return 'projetos_restrito';
  throw new Error('Quadro inválido');
}
function anexoBase_(kind) { // raiz > Equipe | Restrito
  const r = DriveApp.getFoldersByName(ANEXO_PASTA_), raiz = r.hasNext() ? r.next() : DriveApp.createFolder(ANEXO_PASTA_);
  const nome = kind === 'projpv' ? 'Restrito' : 'Equipe', s = raiz.getFoldersByName(nome);
  return s.hasNext() ? s.next() : raiz.createFolder(nome);
}
// Equipe: uma pasta para todos. Projetos (individual): uma subpasta por usuário.
function anexoPasta_(kind, login) {
  const b = anexoBase_(kind);
  if (kind !== 'projpv') return b;
  const u = b.getFoldersByName(login);
  return u.hasNext() ? u.next() : b.createFolder(login);
}
// Só devolve o arquivo se ele estiver na pasta do quadro/usuário certo (evita ler arquivos quaisquer ou de outro usuário).
function anexoDoQuadro_(kind, id, s) {
  if (!/^[A-Za-z0-9_-]{10,}$/.test(String(id || ''))) throw new Error('Arquivo inválido');
  const f = DriveApp.getFileById(id), alvo = anexoPasta_(kind, s.login).getId(), ps = f.getParents();
  // anexos enviados quando o quadro ainda era compartilhado ficam com o 1º administrador
  const legado = (kind === 'projpv' && s.perfil === 'admin' && s.login === primeiroAdmin_()) ? anexoBase_(kind).getId() : null;
  while (ps.hasNext()) { const p = ps.next().getId(); if (p === alvo || (legado && p === legado)) return f; }
  throw new Error('Arquivo não pertence a este quadro');
}
function anexoEnviar(kind, nome, mime, b64, token) {
  const s = sessao_(token);
  if (!permitido_(s, anexoChave_(kind), true)) throw new Error('Sem permissão para anexar neste quadro');
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) throw new Error('Arquivo vazio');
  if (bytes.length > ANEXO_MAX_) throw new Error('Arquivo maior que 10 MB');
  nome = String(nome || 'arquivo').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 120) || 'arquivo';
  const f = anexoPasta_(kind, s.login).createFile(Utilities.newBlob(bytes, String(mime || 'application/octet-stream'), nome));
  return { id: f.getId(), nome: f.getName(), tam: bytes.length };
}
function anexoBaixar(kind, id, token) {
  const s = sessao_(token);
  if (!permitido_(s, anexoChave_(kind), false)) throw new Error('Sem permissão para este quadro');
  const f = anexoDoQuadro_(kind, id, s);
  if (f.getSize() > ANEXO_MAX_) throw new Error('Arquivo grande demais para baixar pelo app');
  const b = f.getBlob();
  return { nome: f.getName(), mime: b.getContentType(), b64: Utilities.base64Encode(b.getBytes()) };
}
function anexoExcluir(kind, id, token) {
  const s = sessao_(token);
  if (!permitido_(s, anexoChave_(kind), true)) throw new Error('Sem permissão para alterar este quadro');
  anexoDoQuadro_(kind, id, s).setTrashed(true);
  return true;
}

// Quem mudou o quê no quadro da Equipe: devolve os avisos (responsável marcado / comentário novo).
function quadroAvisos_(antigo, novo, autor) {
  const vel = {};
  ((antigo && antigo.cols) || []).forEach(col => (col.cards || []).forEach(c => { vel[c.id] = c; }));
  const av = [];
  (novo.cols || []).forEach(col => (col.cards || []).forEach(c => {
    const o = vel[c.id] || {}, memAnt = o.mem || [], cmAnt = (o.cm || []).map(x => x.id);
    (c.mem || []).forEach(u => { if (u !== autor && memAnt.indexOf(u) < 0) av.push({ para: u, txt: '📌 ' + autor + ' marcou você no cartão "' + c.t + '" (Equipe' + (novo.nome ? ' · ' + novo.nome : '') + ')' }); });
    (c.cm || []).forEach(m => {
      if (cmAnt.indexOf(m.id) > -1) return;
      const mn = (m.mn || []).filter(u => u !== m.u), tx = String(m.t).slice(0, 120);
      // @menção: avisa quem foi citado (mesmo sem ser responsável do cartão)
      mn.forEach(u => av.push({ para: u, txt: '🔔 ' + m.u + ' mencionou você em "' + c.t + '": ' + tx }));
      // demais responsáveis recebem o aviso comum de comentário (sem duplicar para quem foi citado)
      (c.mem || []).forEach(u => { if (u !== m.u && mn.indexOf(u) < 0) av.push({ para: u, txt: '💬 ' + m.u + ' comentou em "' + c.t + '": ' + tx }); });
    });
  }));
  return av.slice(0, 6);
}
// Envia só para quem ligou "avisar sobre a Equipe" em Configurar WhatsApp (cada um com o próprio número).
function quadroAvisar_(avisos) {
  const us = readKey_('usuarios') || [], prim = primeiroAdmin_(us);
  avisos.forEach(a => {
    try {
      if (!us.some(u => u.login === a.para)) return;
      CTX_LOGIN_ = a.para; CTX_PRIM_ = prim;
      const c = cfg_('wa_config');
      if (!c || c.avisaEquipe !== '1') return;
      waEnviar_(a.txt);
    } catch (e) {}
  });
  CTX_LOGIN_ = null; CTX_PRIM_ = null;
}
// Quadros de uma aba para um usuário: o principal + os extras listados em "qs" dentro do principal.
function quadrosDe_(tipo, login) {
  const base = 'projetos_' + tipo, suf = tipo === 'restrito' ? '@' + login : '';
  let p = readKey_(base + suf);
  if (p == null && tipo === 'restrito' && login === CTX_PRIM_) p = readKey_(base); // quadro antigo (era compartilhado)
  const out = [];
  if (p && Array.isArray(p.cols)) out.push({ nome: p.nome || 'Principal', b: p });
  ((p && p.qs) || []).forEach(q => {
    if (!/^[a-z0-9]{4,24}$/.test(String(q.id))) return;
    const b = readKey_(base + '_' + q.id + suf);
    if (b && Array.isArray(b.cols)) out.push({ nome: q.nome || b.nome || q.id, b: b });
  });
  return out;
}
// Cartões com prazo vencido ou para hoje (Equipe: só os seus; Projetos: os dos seus quadros individuais).
function prazosCartoes_(hoje, login) {
  const out = [];
  [['Equipe', 'equipe', true], ['Projetos', 'restrito', false]].forEach(q => {
    quadrosDe_(q[1], login).forEach(x => (x.b.cols || []).forEach(col => (col.cards || []).forEach(c => {
      if (c.done || c.arq || !c.due || c.due > hoje) return;
      if (q[2] && (c.mem || []).indexOf(login) < 0) return;
      out.push({ q: q[0] + (x.nome !== 'Principal' ? ' · ' + x.nome : ''), t: c.t, due: c.due });
    })));
  });
  return out.sort((x, y) => String(x.due).localeCompare(String(y.due))).slice(0, 15);
}
// Aviso de prazo: cartões com "avisar N dias antes". Uma mensagem por dia, no horário do resumo (padrão 8h).
function avisosPrazo_(tz, login) {
  const wa = cfg_('wa_config'); if (!wa || !wa.phone) return;
  const h = parseInt(wa.resumo, 10) || 8, agora = new Date(), hoje = Utilities.formatDate(agora, tz, 'yyyy-MM-dd'), hr = parseInt(Utilities.formatDate(agora, tz, 'H'), 10);
  if (hr < h || hr > h + 2) return;
  const props = PropertiesService.getScriptProperties(), pk = 'avprazo@' + login;
  let st = {}; try { st = JSON.parse(props.getProperty(pk) || '{}'); } catch (e) {}
  if (st.d === hoje) return; // uma vez por dia
  props.setProperty(pk, JSON.stringify({ d: hoje }));
  const mais = n => Utilities.formatDate(new Date(+hoje.slice(0, 4), +hoje.slice(5, 7) - 1, +hoje.slice(8, 10) + n), tz, 'yyyy-MM-dd');
  const linhas = [];
  [['Equipe', 'equipe', true], ['Projetos', 'restrito', false]].forEach(q => {
    quadrosDe_(q[1], login).forEach(x => (x.b.cols || []).forEach(col => (col.cards || []).forEach(c => {
      const n = parseInt(c.av, 10) || 0;
      if (!n || c.done || c.arq || !c.due || c.due !== mais(n)) return;
      if (q[2] && (c.mem || []).indexOf(login) < 0) return;
      linhas.push('• em ' + n + ' dia(s) [' + q[0] + (x.nome !== 'Principal' ? ' · ' + x.nome : '') + '] ' + c.t);
    })));
  });
  if (!linhas.length) return;
  waEnviar_('⏰ Prazos chegando:\n' + linhas.slice(0, 15).join('\n'));
}
// Pessoas que podem ser marcadas como responsáveis nos cartões de cada quadro.
function quadroMembros(kind, token) {
  const s = sessao_(token);
  if (kind === 'projpv' && s.perfil !== 'admin' && (s.abas || []).indexOf('projpv') < 0) throw new Error('Sem permissão para esta área');
  if (kind === 'projpv') return [s.login]; // quadro individual: só você
  return (readKey_('usuarios') || [])
    .filter(u => kind !== 'projpv' || (u.perfil || 'admin') === 'admin' || (u.abas || []).indexOf('projpv') > -1)
    .map(u => u.login).sort();
}

// Endereço publicado do app (o front usa para recarregar a página sem ficar em branco dentro do Apps Script).
function appUrl() { return ScriptApp.getService().getUrl(); }
// Informa se o envio automático está ligado e quando foi a última verificação.
function agendaGatilhoStatus(token) {
  exige_(token, 'agenda');
  let ativo = null;
  try { ativo = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'agendaProcessar'); } catch (e) {}
  const ultima = +PropertiesService.getScriptProperties().getProperty('agenda_ult') || 0;
  return { ativo: ativo, ultima: ultima };
}

/* ===================== SAÚDE DOS DADOS (administrador) ===================== */
function dadosSaude(token) {
  admin_(token);
  const sh = getStorageSheet_(), n = sh.getLastRow(), out = [];
  let total = 0;
  if (n >= 2) {
    const v = sh.getRange(2, 1, n - 1, 2).getValues(), tam = {};
    v.forEach(r => {
      const k = String(r[0]), base = k.split('#')[0];
      if (/^(usuarios|backup|auditoria)/.test(base)) return;
      const t = String(r[1] || '').length; tam[base] = (tam[base] || 0) + (k.indexOf('#') > -1 ? t : (String(r[1]).indexOf(CHUNK_MARK) === 0 ? 0 : t));
    });
    Object.keys(tam).forEach(k => { total += tam[k]; out.push({ chave: k, kb: Math.round(tam[k] / 102.4) / 10 }); });
  }
  out.sort((a, b) => b.kb - a.kb);
  return { itens: out.slice(0, 15), totalKb: Math.round(total / 102.4) / 10, linhas: n, limiteLinhas: 10000000 };
}
function backupAgora(token) { admin_(token); backupDiario(); return 'Backup salvo na pasta "' + BKP_PASTA + '" do Drive'; }

// Rode UMA vez no editor para autorizar o envio de e-mails.
function emailAutorizar() {
  MailApp.sendEmail(Session.getActiveUser().getEmail(), APP_NOME + ' · teste de e-mail', 'Autorização concedida. Os alertas já podem ser enviados por e-mail.');
}

/* ===================== BACKUP DIÁRIO (Drive) ===================== */
const BKP_PASTA = APP_NOME + ' Backups', BKP_DIAS = 30;
function backupDiario() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rows = getStorageSheet_().getDataRange().getValues().slice(1)
      .filter(r => String(r[0]) !== 'usuarios')
      .map(r => [r[0], r[1]]);
    const it = DriveApp.getFoldersByName(BKP_PASTA), pasta = it.hasNext() ? it.next() : DriveApp.createFolder(BKP_PASTA);
    const nome = 'backup-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + '.json';
    const igual = pasta.getFilesByName(nome); while (igual.hasNext()) igual.next().setTrashed(true);
    pasta.createFile(nome, JSON.stringify(rows), 'application/json');
    const corte = Date.now() - BKP_DIAS * 864e5, fs = pasta.getFiles();
    while (fs.hasNext()) { const f = fs.next(); if (f.getDateCreated().getTime() < corte) f.setTrashed(true); }
  } finally { lock.releaseLock(); }
}
// Execute UMA vez (também autoriza o Drive): ativa o backup diário às 3h.
function backupAtivar() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'backupDiario') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupDiario').timeBased().everyDays(1).atHour(3).create();
  backupDiario();
}
// Para restaurar: cole o ID do arquivo .json do Drive e execute esta função.
function backupRestaurar() {
  const ID = 'COLE-O-ID-DO-ARQUIVO';
  const rows = JSON.parse(DriveApp.getFileById(ID).getBlob().getDataAsString());
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = getStorageSheet_(), last = sh.getLastRow();
    for (let i = last; i >= 2; i--) if (String(sh.getRange(i, 1).getValue()) !== 'usuarios') sh.deleteRow(i);
    rows.forEach(r => sh.appendRow([r[0], r[1], new Date()]));
  } finally { lock.releaseLock(); }
}


/* ===================== LOGÍSTICA: ARQUIVOS (Drive) E FILA DE PEDIDOS ===================== */
const ARQ_PASTA_ = 'PBPLAST Logística - Arquivos', ARQ_MAX_ = 15 * 1024 * 1024;
function arqPasta_() {
  const r = DriveApp.getFoldersByName(ARQ_PASTA_);
  return r.hasNext() ? r.next() : DriveApp.createFolder(ARQ_PASTA_);
}
function arqDoDrive_(id) {
  if (!/^[A-Za-z0-9_-]{10,}$/.test(String(id || ''))) throw new Error('Arquivo inválido');
  const f = DriveApp.getFileById(id), alvo = arqPasta_().getId(), ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === alvo) return f;
  throw new Error('Arquivo não pertence à pasta de Arquivos');
}
function arquivoSalvar(nome, mime, b64, token) {
  exigeEsc_(token, 'arq');
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (!bytes.length) throw new Error('Arquivo vazio');
  if (bytes.length > ARQ_MAX_) throw new Error('Arquivo maior que 15 MB');
  nome = String(nome || 'arquivo').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 120) || 'arquivo';
  const f = arqPasta_().createFile(Utilities.newBlob(bytes, String(mime || 'application/octet-stream'), nome));
  return { id: f.getId(), nome: f.getName(), tam: bytes.length };
}
function arquivoBaixar(id, token) {
  exige_(token, 'arq');
  const f = arqDoDrive_(id);
  if (f.getSize() > ARQ_MAX_) throw new Error('Arquivo grande demais para baixar pelo app');
  return Utilities.base64Encode(f.getBlob().getBytes());
}
function arquivoExcluir(id, token) {
  exigeEsc_(token, 'arq');
  arqDoDrive_(id).setTrashed(true);
  return true;
}

// Envia a posição da fila pelo WhatsApp configurado pelo usuário (aba Alertas).
function pedidosEnviarWa(texto, token) {
  const s = exigeEsc_(token, 'ped');
  CTX_LOGIN_ = s.login; CTX_PRIM_ = primeiroAdmin_();
  try { waEnviar_(String(texto || '').slice(0, 1500)); } finally { CTX_LOGIN_ = null; CTX_PRIM_ = null; }
  return 'Enviado no WhatsApp';
}
function filaAtivarGatilho(token) {
  exigeEsc_(token, 'ped');
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'filaProcessar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('filaProcessar').timeBased().everyMinutes(30).create();
  return 'Verificação da fila ativada (a cada 30 minutos)';
}
function filaSoma_(s, p) { return s && s.linhas ? (s.linhas[p] || []).reduce((a, b) => a + (+b || 0), 0) : 0; }
function filaProcessar() {
  const c = readKey_('fila_config') || {};
  if (!c.ativo) return;
  const L = readKey_('fila_pedidos') || [], tz = Session.getScriptTimeZone(), agora = new Date();
  const hora = +Utilities.formatDate(agora, tz, 'H');
  const est = readKey_('fila_estado') || {}, msgs = [];
  ['João Pessoa', 'Viagem'].forEach(reg => {
    const u = L.filter(x => x.regiao === reg && x.datahora).sort((a, b) => String(a.datahora).localeCompare(String(b.datahora))).pop();
    if (!u) return;
    [['Urgente', +c.limPri, 'prioridade'], ['Fora', +c.limFora, 'fora da janela']].forEach(([p, lim, nome]) => {
      const v = filaSoma_(u, p), k = reg + '|' + p;
      if (lim > 0 && v >= lim) { if (!est[k] || v >= est[k] * 1.25) { est[k] = v; msgs.push('⚠ ' + reg + ': ' + v + ' pedidos ' + nome + ' na fila'); } }
      else if (v < lim) delete est[k];
    });
    if (+c.horas > 0 && hora >= 6 && hora < 22) {
      const t = new Date(String(u.datahora).replace(' ', 'T')).getTime(), h = (agora.getTime() - t) / 3600000, k = reg + '|h';
      if (h >= c.horas) { if (!est[k]) { est[k] = 1; msgs.push('⏱ ' + reg + ': posição da fila sem atualizar há ' + Math.floor(h) + ' h'); } }
      else delete est[k];
    }
  });
  if (!msgs.length) return;
  writeKey_('fila_estado', est);
  const prim = primeiroAdmin_(); CTX_LOGIN_ = prim; CTX_PRIM_ = prim;
  const a = { titulo: 'Fila de pedidos', mensagem: msgs.join('\n') }, canal = c.canal || 'ambos';
  try { if (canal !== 'email') waEnviar_(a.titulo + '\n' + a.mensagem); } catch (e) {}
  try { if (canal !== 'whatsapp') emailEnviar_(a); } catch (e) {}
  CTX_LOGIN_ = null; CTX_PRIM_ = null;
}

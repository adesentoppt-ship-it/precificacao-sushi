/**
 * PRECIFICAÇÃO SUSHI – servidor (Google Apps Script)
 * API JSON (doPost) para o app em GitHub Pages.
 * Utilizadores e PINs iniciais: ficheiro Utilizadores.gs (só aqui no Apps Script, nunca no GitHub).
 * Os dados ficam numa folha de cálculo criada sozinha na primeira utilização.
 */
const PEDACO = 40000; // caracteres por célula (a folha aceita até 50 000)

function doGet() {
  return ContentService.createTextOutput('API ativa');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const u = utilizador_(req.pin);
    const d = req.dados || {};
    switch (req.acao) {
      case 'login': out = { nome: nomeDe_(u), ...ler_() }; break;
      case 'ler': out = ler_(); break;
      case 'guardar': out = guardar_(d); break;
      case 'mudarpin': out = mudarPin_(u, d); break;
      case 'mudarnome': out = mudarNome_(u, d); break;
      default: throw new Error('Ação desconhecida');
    }
    out = { ok: true, r: out };
  } catch (err) {
    out = { ok: false, erro: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- utilizadores ---------- */
function lista_() { return typeof UTILIZADORES !== 'undefined' ? UTILIZADORES : []; }
function props_() { return PropertiesService.getScriptProperties(); }
function pinDe_(x) { return props_().getProperty('PIN_' + x.id) || String(x.pin); }
function nomeDe_(x) { return props_().getProperty('NOME_' + x.id) || x.nome; }

function utilizador_(pin) {
  const p = String(pin || '');
  const u = p ? lista_().find(x => pinDe_(x) === p) : null;
  if (!u) throw new Error('PIN incorreto');
  return u;
}
function mudarPin_(u, d) {
  const novo = String(d.novo || '').trim();
  if (!/^\d{4,8}$/.test(novo)) throw new Error('O PIN novo tem de ter 4 a 8 números');
  if (lista_().some(x => x.id !== u.id && pinDe_(x) === novo)) throw new Error('Esse PIN não pode ser usado, escolha outro');
  props_().setProperty('PIN_' + u.id, novo);
  return { ok: 1 };
}
function mudarNome_(u, d) {
  const nome = String(d.nome || '').trim().slice(0, 30);
  if (!nome) throw new Error('Digite o nome');
  props_().setProperty('NOME_' + u.id, nome);
  return { nome: nome };
}

/* ---------- dados (um JSON guardado em pedaços na folha "Dados") ---------- */
function planilha_() {
  const p = props_();
  let id = p.getProperty('PLANILHA');
  if (id) return SpreadsheetApp.openById(id);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    id = p.getProperty('PLANILHA');
    if (id) return SpreadsheetApp.openById(id);
    const ss = SpreadsheetApp.create('Precificação Sushi – Dados');
    p.setProperty('PLANILHA', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}
function folha_() {
  const ss = planilha_();
  let sh = ss.getSheetByName('Dados');
  if (!sh) {
    sh = ss.insertSheet('Dados');
    sh.getRange('A1:B1').setValues([['versao', 'dados (JSON em pedaços, de A2 para baixo)']]);
    const def = ss.getSheets().find(s => s.getName() !== 'Dados');
    if (def) ss.deleteSheet(def);
  }
  return sh;
}
function ler_() {
  const sh = folha_();
  const v = String(sh.getRange('C1').getValue() || '');
  const n = sh.getLastRow() - 1;
  const txt = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0] || '')).join('') : '';
  let dados = null;
  try { dados = txt ? JSON.parse(txt) : null; } catch (e) { dados = null; }
  return { versao: v, dados: dados };
}
function guardar_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = folha_();
    const atual = String(sh.getRange('C1').getValue() || '');
    if (atual && String(d.versao || '') !== atual) return Object.assign({ conflito: true }, ler_());
    const txt = JSON.stringify(d.dados || {});
    if (txt.length > PEDACO * 200) throw new Error('Dados demasiado grandes');
    const partes = [];
    for (let i = 0; i < txt.length; i += PEDACO) partes.push([txt.slice(i, i + PEDACO)]);
    const n = sh.getLastRow() - 1;
    if (n > 0) sh.getRange(2, 1, n, 1).clearContent();
    if (partes.length) sh.getRange(2, 1, partes.length, 1).setNumberFormat('@').setValues(partes);
    const versao = String(Date.now());
    sh.getRange('C1').setNumberFormat('@').setValue(versao);
    return { versao: versao };
  } finally { lock.releaseLock(); }
}

/** Corre uma vez no editor para autorizar e criar a folha de cálculo. */
function configurar() {
  folha_();
  Logger.log(planilha_().getUrl());
}

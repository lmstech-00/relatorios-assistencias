/**
 * Relatório de reuniões — banco de dados na planilha
 * Cole este código em: Planilha → Extensões → Apps Script (apague o que estiver lá).
 * 1. Troque o PIN abaixo por um código só seu (o mesmo que você vai digitar no site).
 * 2. Implantar → Nova implantação → Tipo: App da Web
 *    Executar como: Eu  ·  Quem pode acessar: Qualquer pessoa
 * 3. Copie a URL do App da Web e cole no site, junto com o PIN.
 */
const PIN = 'TROQUE-ESTE-PIN';

const ABA_REU = 'Reuniões';
const ABA_REL = 'Relatório';
const CAB_REU = ['Data', 'Tipo', 'Presencial', 'Zoom', 'Total', 'id', 'tipo', 'comentario'];
const CAB_REL = ['Mês', 'Meio de Semana', 'Assistência Total', 'Média Semanal', 'Final de Semana', 'Assistência Total', 'Média Semanal'];
const NOMES = { meio: 'Meio de semana', fim: 'Fim de semana', especial: 'Especial' };

function doGet() {
  return json_({ ok: true, info: 'Relatório de reuniões: script ativo.' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, erro: 'pedido_invalido' }); }
  if (!req || String(req.pin) !== String(PIN) || PIN === 'TROQUE-ESTE-PIN') return json_({ ok: false, erro: 'pin' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, erro: 'ocupado' });
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let lista = lerReunioes_(ss);
    const ops = Array.isArray(req.ops) ? req.ops.slice(0, 500) : [];
    let mudou = false;
    ops.forEach(function (op) {
      if (op && op.op === 'set') {
        const r = limpa_(op.r);
        if (!r) return;
        lista = lista.filter(function (x) { return x.id !== r.id && x.id !== op.antigo; });
        lista.push(r); mudou = true;
      } else if (op && op.op === 'del' && typeof op.id === 'string') {
        const n = lista.length;
        lista = lista.filter(function (x) { return x.id !== op.id; });
        if (lista.length !== n) mudou = true;
      }
    });
    if (mudou || req.reescrever) { gravaReunioes_(ss, lista); gravaRelatorio_(ss, lista); }
    return json_({ ok: true, reunioes: lista, aplicadas: ops.length, planilha: ss.getUrl() });
  } catch (err) {
    return json_({ ok: false, erro: 'falha', detalhe: String(err && err.message || err).slice(0, 200) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function texto_(s) {
  return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, 60);
}

function seguro_(s) { // impede que um texto vire fórmula na planilha
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function limpa_(r) {
  if (!r || !/^\d{4}-\d{2}-\d{2}$/.test(r.data) || !NOMES[r.tipo]) return null;
  const n = function (v) { v = parseInt(v, 10); return v >= 0 && v < 100000 ? v : 0; };
  const o = { id: r.tipo + '_' + r.data, tipo: r.tipo, data: r.data, presencial: n(r.presencial), zoom: n(r.zoom), coment: '' };
  if (r.tipo === 'especial') o.coment = texto_(r.coment);
  return o;
}

function aba_(ss, nome, cab) {
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
  }
  return sh;
}

function iso_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v)) ? String(v) : '';
}

function lerReunioes_(ss) {
  const sh = aba_(ss, ABA_REU, CAB_REU);
  const tz = ss.getSpreadsheetTimeZone();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const linhas = sh.getRange(2, 1, n, 8).getValues();
  const vistos = {};
  const lista = [];
  linhas.forEach(function (l) {
    const data = iso_(l[0], tz);
    if (!data) return;
    let tipo = String(l[6] || '');
    let coment = String(l[7] || '');
    if (!NOMES[tipo]) { // linhas antigas sem as colunas de controle
      const t = String(l[1] || '').toLowerCase();
      tipo = t.indexOf('meio') === 0 ? 'meio' : t.indexOf('fim') === 0 || t.indexOf('final') === 0 ? 'fim' : t.indexOf('especial') === 0 ? 'especial' : '';
      const m = String(l[1] || '').match(/\((.*)\)/);
      if (m) coment = m[1];
    }
    if (!tipo) return;
    const r = limpa_({ tipo: tipo, data: data, presencial: l[2], zoom: l[3], coment: coment });
    if (r && !vistos[r.id]) { vistos[r.id] = 1; lista.push(r); }
  });
  return lista;
}

function nomeDe_(x) {
  return x.tipo === 'especial' ? 'Especial' + (x.coment ? ' (' + x.coment + ')' : '') : NOMES[x.tipo];
}

function dataDe_(iso) {
  const p = iso.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

function gravaReunioes_(ss, lista) {
  const sh = aba_(ss, ABA_REU, CAB_REU);
  lista.sort(function (a, b) { return a.data < b.data ? -1 : a.data > b.data ? 1 : a.tipo < b.tipo ? -1 : 1; });
  const linhas = [CAB_REU].concat(lista.map(function (x) {
    return [dataDe_(x.data), seguro_(nomeDe_(x)), x.presencial, x.zoom, x.presencial + x.zoom, x.id, x.tipo, seguro_(x.coment)];
  }));
  const antes = sh.getLastRow();
  if (antes > linhas.length) sh.getRange(linhas.length + 1, 1, antes - linhas.length, 8).clearContent();
  sh.getRange(1, 1, linhas.length, 8).setValues(linhas);
  sh.getRange(1, 1, 1, 8).setFontWeight('bold').setHorizontalAlignment('center');
  if (linhas.length > 1) sh.getRange(2, 1, linhas.length - 1, 1).setNumberFormat('dd/mm/yyyy');
  sh.hideColumns(6, 3);
}

function gravaRelatorio_(ss, lista) {
  const sh = aba_(ss, ABA_REL, CAB_REL);
  const meses = {};
  lista.forEach(function (x) {
    if (x.tipo === 'especial') return;
    const ym = x.data.slice(0, 7);
    const m = meses[ym] || (meses[ym] = { mn: 0, mt: 0, fn: 0, ft: 0 });
    const t = x.presencial + x.zoom;
    if (x.tipo === 'meio') { m.mn++; m.mt += t; } else { m.fn++; m.ft += t; }
  });
  const chaves = Object.keys(meses).sort();
  const linhas = [CAB_REL].concat(chaves.map(function (ym) {
    const m = meses[ym];
    return [dataDe_(ym + '-01'), m.mn, m.mt, m.mn ? Math.round(m.mt / m.mn) : 0, m.fn, m.ft, m.fn ? Math.round(m.ft / m.fn) : 0];
  }));
  const antes = sh.getLastRow();
  if (antes > linhas.length) sh.getRange(linhas.length + 1, 1, antes - linhas.length, 7).clearContent();
  sh.getRange(1, 1, linhas.length, 7).setValues(linhas);
  sh.getRange(1, 1, 1, 7).setFontWeight('bold').setHorizontalAlignment('center');
  if (linhas.length > 1) sh.getRange(2, 1, linhas.length - 1, 1).setNumberFormat('dd/mm/yyyy');
}

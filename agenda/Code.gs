/**
 * Agenda da Barbearia Bob do Corte
 * Cole este código em: Planilha Google > Extensões > Apps Script.
 * Depois rode a função "instalar" uma vez e publique como App da Web.
 * O passo a passo completo está em COMO-CONFIGURAR.md.
 */

// ===== 1. PREENCHA AQUI =====
const CONFIG = {
  EMAIL_BARBEARIA: 'email-da-barbearia@gmail.com',
  BARBEIROS: {
    'Bob': 'email-do-bob@gmail.com',
    'Ewerton': 'email-do-ewerton@gmail.com',
    'Joab': 'email-do-joab@gmail.com'
  },
  WHATSAPP: '(84) 98865-4992',
  FUSO: 'America/Fortaleza',   // horário de Natal
  ANTECEDENCIA_MIN: 30,        // minutos mínimos entre agora e o horário marcado
  DIAS_A_FRENTE: 30            // até quantos dias à frente aceita agendamento
};

// ===== 2. HORÁRIOS (minutos desde 00:00). 0 = domingo ... 6 = sábado =====
const HORARIOS = {
  2: [[9 * 60, 12 * 60], [14 * 60, 20 * 60]],
  3: [[9 * 60, 13 * 60], [14 * 60, 20 * 60]],
  4: [[9 * 60, 13 * 60], [14 * 60, 20 * 60]],
  5: [[9 * 60, 13 * 60], [14 * 60, 20 * 60]],
  6: [[8 * 60, 13 * 60], [14 * 60, 19 * 60]]
};

// ===== 3. SERVIÇOS: nome: [preço, minutos]. Mantenha igual ao site. =====
const SERVICOS = {
  'Corte degradê': [27, 45], 'Corte degradê navalhado': [27, 45], 'Corte social': [22, 45],
  'Corte todo na tesoura': [27, 45], 'Pezinho': [10, 10],
  'Barba': [22, 45], 'Barba + pezinho': [25, 45], 'Barba + sobrancelha': [25, 45], 'Sobrancelha': [10, 10],
  'Corte, barba e sobrancelha': [47, 80], 'Corte degradê + barba': [47, 90], 'Corte na tesoura + barba': [47, 90],
  'Corte social + barba': [42, 60], 'Corte degradê + sobrancelha': [30, 45], 'Corte na tesoura + sobrancelha': [30, 45],
  'Corte social + sobrancelha': [25, 45],
  'Pigmentação': [40, 45], 'Pigmentação + corte': [65, 60], 'Luzes': [50, 90], 'Luzes + corte': [75, 90],
  'Platinado': [75, 120], 'Platinado + corte': [100, 120]
};

// ===== daqui para baixo não precisa mexer =====
const ABA = 'Agendamentos';
const CAB = ['Criado em', 'Data', 'Hora', 'Serviço', 'Valor (R$)', 'Duração (min)', 'Barbeiro', 'Cliente', 'WhatsApp', 'Observação', 'Status', 'Código'];
const C = { criado: 0, data: 1, hora: 2, servico: 3, valor: 4, dur: 5, barbeiro: 6, cliente: 7, tel: 8, obs: 9, status: 10, id: 11 };

/** Rode uma vez: cria a aba e o resumo diário às 7h. */
function instalar() {
  aba();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'resumoDoDia').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('resumoDoDia').timeBased().everyDays(1).atHour(7).inTimezone(CONFIG.FUSO).create();
}

function aba() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(ABA);
  if (!sh) {
    sh = ss.insertSheet(ABA);
    sh.appendRow(CAB);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, CAB.length).setFontWeight('bold').setBackground('#0a1a3a').setFontColor('#ffffff');
    sh.getRange('B:C').setNumberFormat('@');
    sh.getRange('I:I').setNumberFormat('@');
    sh.getRange('K2:K').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Confirmado', 'Concluído', 'Cancelado', 'Faltou']).build());
  }
  return sh;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

const pad = n => String(n).padStart(2, '0');
const hm = m => pad(Math.floor(m / 60)) + ':' + pad(m % 60);
function txtData(v) { return v instanceof Date ? Utilities.formatDate(v, CONFIG.FUSO, 'yyyy-MM-dd') : String(v).trim(); }
function txtHora(v) { return v instanceof Date ? Utilities.formatDate(v, CONFIG.FUSO, 'HH:mm') : String(v).trim(); }
function minutos(h) { const p = String(h).split(':'); return Number(p[0]) * 60 + Number(p[1] || 0); }
function diaSemana(data) { const p = data.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]).getDay(); }
function hoje() { return Utilities.formatDate(new Date(), CONFIG.FUSO, 'yyyy-MM-dd'); }
function agoraMin() { return minutos(Utilities.formatDate(new Date(), CONFIG.FUSO, 'HH:mm')); }
function dataBR(data) { const p = data.split('-'); return p[2] + '/' + p[1]; }
const NOMES_DIA = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];

/** Lê o texto que aparece na célula, para evitar o erro de fuso do Google em horas e datas. */
function normData(s) {
  s = String(s).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3] + '-' + pad(m[2]) + '-' + pad(m[1]) : s;
}
function linhas(data) {
  const sh = aba();
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, CAB.length).getDisplayValues()
    .filter(r => normData(r[C.data]) === data && r[C.status] !== 'Cancelado');
}

/** Horários ocupados de um dia: só barbeiro, início e fim. Nenhum dado de cliente sai daqui. */
function ocupados(data) {
  return linhas(data).map(r => {
    const i = minutos(txtHora(r[C.hora]));
    return { b: String(r[C.barbeiro]), i: i, f: i + Number(r[C.dur] || 30) };
  });
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.acao === 'ocupados' && /^\d{4}-\d{2}-\d{2}$/.test(p.data || '')) {
    return json({ ok: true, ocupados: ocupados(p.data) });
  }
  return json({ ok: true, msg: 'Agenda Bob do Corte no ar' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const svc = SERVICOS[d.servico];
    if (!svc) return json({ ok: false, erro: 'servico' });
    const preco = svc[0], dur = svc[1];
    const data = String(d.data || '');
    const ini = Number(d.inicio);
    const nome = String(d.nome || '').trim().slice(0, 80);
    const tel = String(d.telefone || '').replace(/\D/g, '').slice(0, 13);
    const obs = String(d.obs || '').trim().slice(0, 200);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(data) || !Number.isInteger(ini) || ini % 30) return json({ ok: false, erro: 'horario' });
    if (nome.length < 2 || tel.length < 10) return json({ ok: false, erro: 'dados' });

    const faixas = HORARIOS[diaSemana(data)] || [];
    if (!faixas.some(f => ini >= f[0] && ini + dur <= f[1])) return json({ ok: false, erro: 'horario' });
    const hj = hoje();
    if (data < hj || (data === hj && ini < agoraMin() + CONFIG.ANTECEDENCIA_MIN)) return json({ ok: false, erro: 'horario' });
    const limite = Utilities.formatDate(new Date(Date.now() + CONFIG.DIAS_A_FRENTE * 864e5), CONFIG.FUSO, 'yyyy-MM-dd');
    if (data > limite) return json({ ok: false, erro: 'horario' });

    const occ = ocupados(data);
    const livre = b => !occ.some(o => o.b === b && ini < o.f && o.i < ini + dur);
    const nomes = Object.keys(CONFIG.BARBEIROS);
    let barb = String(d.barbeiro || '');
    if (barb === 'Qualquer um') barb = nomes.find(livre) || '';
    else if (nomes.indexOf(barb) < 0 || !livre(barb)) barb = '';
    if (!barb) return json({ ok: false, erro: 'ocupado' });

    const id = Utilities.getUuid().slice(0, 6).toUpperCase();
    const criado = Utilities.formatDate(new Date(), CONFIG.FUSO, 'dd/MM/yyyy HH:mm');
    aba().appendRow(["'" + criado, "'" + data, "'" + hm(ini), d.servico, preco, dur, barb, nome, "'" + tel, obs, 'Confirmado', id]);
    SpreadsheetApp.flush();
    avisar({ data, ini, dur, servico: d.servico, preco, barb, nome, tel, obs, id });
    return json({ ok: true, id: id, barbeiro: barb, hora: hm(ini) });
  } catch (err) {
    return json({ ok: false, erro: 'falha' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function emailValido(s) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(s || '') && !/^email-d/.test(s); }

function avisar(a) {
  const quando = NOMES_DIA[diaSemana(a.data)] + ', ' + dataBR(a.data) + ' às ' + hm(a.ini);
  const assunto = 'Novo agendamento: ' + dataBR(a.data) + ' ' + hm(a.ini) + ' - ' + a.servico + ' com ' + a.barb;
  const corpo = [
    'Novo agendamento pelo site da Bob do Corte',
    '',
    'Quando: ' + quando + ' (até ' + hm(a.ini + a.dur) + ')',
    'Serviço: ' + a.servico + ' - R$ ' + a.preco,
    'Barbeiro: ' + a.barb,
    'Cliente: ' + a.nome,
    'WhatsApp: https://wa.me/55' + a.tel.replace(/^55/, ''),
    a.obs ? 'Observação: ' + a.obs : '',
    'Código: ' + a.id,
    '',
    'Para cancelar, mude o Status para "Cancelado" na planilha. O horário volta a ficar livre no site.',
    SpreadsheetApp.getActive().getUrl()
  ].filter(x => x !== '').join('\n');
  const para = CONFIG.BARBEIROS[a.barb];
  const loja = CONFIG.EMAIL_BARBEARIA;
  try {
    if (emailValido(para)) MailApp.sendEmail({ to: para, cc: emailValido(loja) ? loja : '', subject: assunto, body: corpo, name: 'Agenda Bob do Corte' });
    else if (emailValido(loja)) MailApp.sendEmail({ to: loja, subject: assunto, body: corpo, name: 'Agenda Bob do Corte' });
  } catch (x) {}
}

/** Todo dia às 7h: cada barbeiro recebe a lista dele, e a barbearia recebe a lista completa. */
function resumoDoDia() {
  const data = hoje();
  const dia = linhas(data).map(r => ({ h: txtHora(r[C.hora]), b: String(r[C.barbeiro]), s: r[C.servico], c: r[C.cliente], t: String(r[C.tel]) }))
    .sort((x, y) => x.h.localeCompare(y.h));
  const titulo = 'Agenda de ' + NOMES_DIA[diaSemana(data)] + ', ' + dataBR(data);
  const lista = l => l.length ? l.map(x => x.h + '  ' + x.s + '  -  ' + x.c + '  (' + x.t + ')').join('\n') : 'Nenhum horário marcado pelo site.';
  Object.keys(CONFIG.BARBEIROS).forEach(b => {
    const em = CONFIG.BARBEIROS[b];
    const meus = dia.filter(x => x.b === b);
    if (emailValido(em) && meus.length) MailApp.sendEmail({ to: em, subject: titulo + ' (' + meus.length + ')', body: lista(meus), name: 'Agenda Bob do Corte' });
  });
  if (emailValido(CONFIG.EMAIL_BARBEARIA)) {
    const corpo = Object.keys(CONFIG.BARBEIROS).map(b => b + ':\n' + lista(dia.filter(x => x.b === b))).join('\n\n');
    MailApp.sendEmail({ to: CONFIG.EMAIL_BARBEARIA, subject: titulo + ' (' + dia.length + ' no total)', body: corpo, name: 'Agenda Bob do Corte' });
  }
}

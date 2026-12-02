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

/* ---------- E-mails bonitos (HTML com fotos) ---------- */
const SITE = 'https://feshionable.github.io/bob-do-corte/';
const IMAGENS = {
  topo: SITE + 'agenda/email-topo.jpg',
  Bob: SITE + 'agenda/email-bob.jpg',
  Ewerton: SITE + 'agenda/email-ewerton.jpg',
  Joab: SITE + 'agenda/email-joab.jpg'
};

/** Baixa a foto (guarda 6h no cache) e devolve o anexo, ou null se não conseguir. */
function imagem(k) {
  const url = IMAGENS[k]; if (!url) return null;
  const cache = CacheService.getScriptCache(), chave = 'img_' + k;
  try {
    let b64 = cache.get(chave);
    if (!b64) {
      const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (r.getResponseCode() !== 200) return null;
      b64 = Utilities.base64Encode(r.getContent());
      if (b64.length < 99000) cache.put(chave, b64, 21600);
    }
    return Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', k.toLowerCase() + '.jpg');
  } catch (x) { return null; }
}
function imagens(ks) { const o = {}; ks.forEach(k => { const b = imagem(k); if (b) o[k.toLowerCase()] = b; }); return o; }

function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }
function soNum(t) { return String(t).replace(/\D/g, '').replace(/^55(?=\d{10,11}$)/, ''); }
function telBR(t) { t = soNum(t); return t.length === 11 ? '(' + t.slice(0, 2) + ') ' + t.slice(2, 7) + '-' + t.slice(7) : t.length === 10 ? '(' + t.slice(0, 2) + ') ' + t.slice(2, 6) + '-' + t.slice(6) : t; }
function waLink(t, msg) { return 'https://wa.me/55' + soNum(t) + (msg ? '?text=' + encodeURIComponent(msg) : ''); }
function maiuscula(s) { return s.charAt(0).toUpperCase() + s.slice(1); }

function avatar(b, img, px) {
  const k = String(b).toLowerCase();
  if (img[k]) return '<img src="cid:' + k + '" width="' + px + '" height="' + px + '" alt="' + esc(b) + '" style="display:block;width:' + px + 'px;height:' + px + 'px;border-radius:50%;border:3px solid #1565d8">';
  return '<div style="width:' + px + 'px;height:' + px + 'px;line-height:' + px + 'px;border-radius:50%;background:#1565d8;color:#ffffff;text-align:center;font:700 ' + Math.round(px / 2.2) + 'px Georgia,serif">' + esc(String(b).charAt(0)) + '</div>';
}
function botao(href, texto, cor) {
  return '<a href="' + esc(href) + '" style="display:inline-block;background:' + cor + ';color:#ffffff;text-decoration:none;font:700 14px Arial,sans-serif;padding:13px 20px;border-radius:8px;margin:4px 8px 4px 0">' + texto + '</a>';
}
/** Moldura do e-mail: cabeçalho azul-marinho com o "B", foto do salão, conteúdo e rodapé. */
function moldura(img, etiqueta, titulo, sub, miolo) {
  return '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>' +
    '<body style="margin:0;padding:0;background:#e9edf4">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#e9edf4"><tr><td align="center" style="padding:24px 10px">' +
    '<table role="presentation" width="560" cellpadding="0" cellspacing="0" style="width:100%;max-width:560px;background:#ffffff;border-radius:14px;overflow:hidden;font-family:Arial,Helvetica,sans-serif;color:#0a1a3a">' +
    '<tr><td style="background:#0a1a3a;padding:16px 22px"><table role="presentation" cellpadding="0" cellspacing="0"><tr>' +
    '<td width="42" height="42" style="width:42px;height:42px;border-radius:50%;background:#ffffff;color:#0a1a3a;text-align:center;font:700 26px/42px Georgia,serif">B</td>' +
    '<td style="padding-left:12px;color:#ffffff;font:700 18px Georgia,serif">Bob do Corte<br><span style="font:400 10px Arial,sans-serif;color:#8fb4ff;letter-spacing:2px">BARBEARIA · QUINTAS, NATAL</span></td>' +
    '</tr></table></td></tr>' +
    (img.topo ? '<tr><td style="padding:0;line-height:0"><img src="cid:topo" width="560" alt="Barbearia Bob do Corte" style="display:block;width:100%;max-width:560px;height:auto;border:0"></td></tr>' : '') +
    '<tr><td style="padding:24px 22px 4px"><div style="font:700 11px Arial,sans-serif;letter-spacing:2px;color:#1565d8">' + etiqueta + '</div>' +
    '<div style="font:700 26px Georgia,serif;color:#0a1a3a;margin-top:6px">' + titulo + '</div>' +
    (sub ? '<div style="font:15px Arial,sans-serif;color:#51607a;margin-top:4px">' + sub + '</div>' : '') + '</td></tr>' +
    '<tr><td style="padding:14px 22px 24px">' + miolo + '</td></tr>' +
    '<tr><td style="background:#0a1a3a;padding:18px 22px;font:12px/1.7 Arial,sans-serif;color:#9fb0cc">Rua dos Pegas, 1767 A · Quintas · Natal/RN<br>WhatsApp (84) 98865-4992 · <a href="' + SITE + '" style="color:#8fb4ff">site da barbearia</a><br><span style="color:#6c7d99">Aviso automático da agenda do site.</span></td></tr>' +
    '</table></td></tr></table></body></html>';
}
function enviar(para, cc, assunto, texto, html, img) {
  const o = { to: para, subject: assunto, body: texto, htmlBody: html, inlineImages: img, name: 'Agenda Bob do Corte' };
  if (cc) o.cc = cc;
  MailApp.sendEmail(o);
}

function avisar(a, soBarbearia) {
  const quando = NOMES_DIA[diaSemana(a.data)] + ', ' + dataBR(a.data) + ' às ' + hm(a.ini);
  const assunto = '✂ Novo agendamento: ' + dataBR(a.data) + ' ' + hm(a.ini) + ' · ' + a.servico + ' com ' + a.barb;
  const primeiro = String(a.nome).trim().split(/\s+/)[0];
  const msgCliente = 'Olá, ' + primeiro + '! Aqui é da Barbearia Bob do Corte. Confirmando seu horário: ' + a.servico + ', ' + quando + ', com ' + a.barb + '. Até lá!';
  const img = imagens(['topo', a.barb]);
  const linha = (k, v) => '<tr><td style="padding:11px 0;border-bottom:1px solid #e6eaf2;font:13px Arial,sans-serif;color:#6c7d99;width:105px;vertical-align:top">' + k + '</td>' +
    '<td style="padding:11px 0;border-bottom:1px solid #e6eaf2;font:600 15px Arial,sans-serif;color:#0a1a3a">' + v + '</td></tr>';
  const miolo =
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f2f5fb;border-radius:12px"><tr>' +
    '<td width="78" style="padding:14px 0 14px 14px;width:78px">' + avatar(a.barb, img, 70) + '</td>' +
    '<td style="padding:14px 10px"><div style="font:12px Arial,sans-serif;color:#6c7d99">Barbeiro</div><div style="font:700 21px Georgia,serif;color:#0a1a3a">' + esc(a.barb) + '</div></td>' +
    '<td align="right" style="padding:14px 16px 14px 0"><div style="font:700 32px Georgia,serif;color:#1565d8;line-height:1">' + hm(a.ini) + '</div><div style="font:12px Arial,sans-serif;color:#6c7d99;margin-top:5px">até ' + hm(a.ini + a.dur) + '</div></td>' +
    '</tr></table>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-top:10px">' +
    linha('Dia', maiuscula(NOMES_DIA[diaSemana(a.data)]) + ', ' + dataBR(a.data)) +
    linha('Serviço', esc(a.servico)) +
    linha('Valor', 'R$ ' + esc(a.preco)) +
    linha('Cliente', esc(a.nome)) +
    linha('WhatsApp', '<a href="' + waLink(a.tel) + '" style="color:#1565d8;text-decoration:none">' + telBR(a.tel) + '</a>') +
    (a.obs ? linha('Observação', esc(a.obs)) : '') +
    linha('Código', '<span style="font-family:Consolas,monospace;letter-spacing:1px">' + esc(a.id) + '</span>') +
    '</table>' +
    '<div style="margin-top:20px">' + botao(waLink(a.tel, msgCliente), 'Confirmar com o cliente no WhatsApp', '#1ea952') + botao(SpreadsheetApp.getActive().getUrl(), 'Abrir a planilha', '#0a1a3a') + '</div>' +
    '<p style="font:13px/1.5 Arial,sans-serif;color:#6c7d99;margin:16px 0 0">Para cancelar, mude o Status para <b>Cancelado</b> na planilha. O horário volta a ficar livre no site.</p>';
  const html = moldura(img, 'NOVO AGENDAMENTO PELO SITE', esc(primeiro) + ' marcou um horário', esc(a.servico) + ' · ' + quando, miolo);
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
  const para = soBarbearia ? '' : CONFIG.BARBEIROS[a.barb];
  const loja = CONFIG.EMAIL_BARBEARIA;
  try {
    if (emailValido(para)) enviar(para, emailValido(loja) ? loja : '', assunto, corpo, html, img);
    else if (emailValido(loja)) enviar(loja, '', assunto, corpo, html, img);
  } catch (x) {
    // se o HTML falhar por algum motivo, manda pelo menos o texto simples
    try { MailApp.sendEmail({ to: emailValido(para) ? para : loja, subject: assunto, body: corpo, name: 'Agenda Bob do Corte' }); } catch (y) {}
  }
}

/** Todo dia às 7h: cada barbeiro recebe a lista dele, e a barbearia recebe a lista completa. */
function resumoDoDia() {
  const data = hoje();
  const dia = linhas(data).map(r => ({ h: txtHora(r[C.hora]), b: String(r[C.barbeiro]), s: String(r[C.servico]), c: String(r[C.cliente]), t: String(r[C.tel]) }))
    .sort((x, y) => x.h.localeCompare(y.h));
  const quando = NOMES_DIA[diaSemana(data)] + ', ' + dataBR(data);
  const titulo = 'Agenda de ' + quando;
  const nomes = Object.keys(CONFIG.BARBEIROS);
  const todas = imagens(['topo'].concat(nomes));
  const so = ks => { const o = {}; ks.forEach(k => { k = k.toLowerCase(); if (todas[k]) o[k] = todas[k]; }); return o; };
  const qtd = n => n + (n === 1 ? ' horário' : ' horários');
  const texto = l => l.length ? l.map(x => x.h + '  ' + x.s + '  -  ' + x.c + '  (' + telBR(x.t) + ')').join('\n') : 'Nenhum horário marcado pelo site.';
  const tabela = l => l.length
    ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + l.map(x =>
        '<tr><td width="70" style="padding:12px 0;border-bottom:1px solid #e6eaf2;font:700 18px Georgia,serif;color:#1565d8;vertical-align:top;width:70px">' + esc(x.h) + '</td>' +
        '<td style="padding:12px 0;border-bottom:1px solid #e6eaf2"><div style="font:600 15px Arial,sans-serif;color:#0a1a3a">' + esc(x.s) + '</div>' +
        '<div style="font:13px Arial,sans-serif;color:#51607a;margin-top:3px">' + esc(x.c) + ' · <a href="' + waLink(x.t) + '" style="color:#1ea952;text-decoration:none;white-space:nowrap">WhatsApp ' + telBR(x.t) + '</a></div></td></tr>'
      ).join('') + '</table>'
    : '<p style="font:14px Arial,sans-serif;color:#6c7d99;margin:8px 0 0">Nenhum horário marcado pelo site.</p>';
  const cabecaBarbeiro = (b, n, img) =>
    '<table role="presentation" cellpadding="0" cellspacing="0" style="margin-top:6px"><tr><td width="52" style="width:52px">' + avatar(b, img, 46) + '</td>' +
    '<td style="padding-left:12px"><div style="font:700 19px Georgia,serif;color:#0a1a3a">' + esc(b) + '</div><div style="font:13px Arial,sans-serif;color:#6c7d99">' + qtd(n) + '</div></td></tr></table>';
  const planilha = '<div style="margin-top:22px">' + botao(SpreadsheetApp.getActive().getUrl(), 'Abrir a planilha', '#0a1a3a') + '</div>';

  nomes.forEach(b => {
    const em = CONFIG.BARBEIROS[b];
    const meus = dia.filter(x => x.b === b);
    if (!emailValido(em) || !meus.length) return;
    const img = so(['topo', b]);
    const html = moldura(img, 'SUA AGENDA DE HOJE', 'Bom dia, ' + esc(b) + '!', maiuscula(quando) + ' · ' + qtd(meus.length), tabela(meus) + planilha);
    try { enviar(em, '', titulo + ' (' + meus.length + ')', texto(meus), html, img); } catch (x) {}
  });

  if (emailValido(CONFIG.EMAIL_BARBEARIA)) {
    const html = moldura(todas, 'RESUMO DO DIA', maiuscula(quando), qtd(dia.length) + ' marcados pelo site',
      nomes.map(b => { const l = dia.filter(x => x.b === b); return '<div style="margin-bottom:20px">' + cabecaBarbeiro(b, l.length, todas) + tabela(l) + '</div>'; }).join('') + planilha);
    const corpo = nomes.map(b => b + ':\n' + texto(dia.filter(x => x.b === b))).join('\n\n');
    try { enviar(CONFIG.EMAIL_BARBEARIA, '', titulo + ' (' + dia.length + ' no total)', corpo, html, todas); } catch (x) {}
  }
}

/** Rode esta função uma vez pelo editor para receber no e-mail da barbearia um exemplo do aviso novo. */
function testarEmail() {
  const d = hoje();
  avisar({ data: d, ini: 14 * 60, dur: 45, servico: 'Corte degradê', preco: 27, barb: 'Bob', nome: 'Cliente Exemplo', tel: '84999990000', obs: 'Só um teste do e-mail novo', id: 'TESTE1' }, true);
}

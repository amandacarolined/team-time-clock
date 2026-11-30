const TZ = 'America/Sao_Paulo';
const MAX_ERROS = 5;      // tentativas de PIN
const BLOQUEIO = 15 * 60; // segundos

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ponto da Equipe')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Ponto')
    .addItem('Atualizar resumo', 'atualizarResumo').addToUi();
}

function onEdit(e) {
  if (e && e.range.getSheet().getName() === 'Registros') atualizarResumo();
}

/** Execute UMA vez para criar as abas. Não apaga dados existentes. */
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  let eq = ss.getSheetByName('Equipe');
  if (!eq) {
    eq = ss.insertSheet('Equipe');
    eq.getRange(1, 1, 5, 2).setNumberFormat('@').setValues([['Nome', 'PIN'], ['Pessoa 1', ''], ['Pessoa 2', ''], ['Pessoa 3', ''], ['Pessoa 4', '']]);
    eq.setFrozenRows(1);
  }
  let reg = ss.getSheetByName('Registros');
  if (!reg) {
    reg = ss.insertSheet('Registros');
    reg.getRange(1, 1, 1, 4).setValues([['Data e hora', 'Nome', 'Tipo', 'Observação']]);
    reg.getRange('A2:A').setNumberFormat('dd/mm/yyyy hh:mm');
    reg.setColumnWidth(1, 150);
    reg.setFrozenRows(1);
  }
  atualizarResumo();
}

function nomes() {
  return equipe_().map(p => p.nome);
}

function consultar(nome, pin) {
  validar_(nome, pin);
  return situacao_(nome);
}

function registrar(nome, pin, tipoEsperado) {
  validar_(nome, pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = situacao_(nome);
    // evita registro duplicado por toque duplo ou tela desatualizada
    if (s.proximo !== tipoEsperado) return s;
    aba_('Registros').appendRow([new Date(), nome, tipoEsperado, '']);
    SpreadsheetApp.flush();
    atualizarResumo();
    return situacao_(nome);
  } finally {
    lock.releaseLock();
  }
}

function registrarManual(nome, pin, dia, hora, tipo) {
  validar_(nome, pin);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(dia) || !/^\d{2}:\d{2}$/.test(hora) || ['Entrada', 'Saída'].indexOf(tipo) < 0) {
    throw new Error('Preencha dia, horário e tipo.');
  }
  const quando = new Date(dia + 'T' + hora + ':00-03:00');
  if (isNaN(quando.getTime())) throw new Error('Data inválida.');
  if (quando.getTime() > Date.now() + 60000) throw new Error('Esse horário está no futuro.');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (registros_().some(r => r.nome === nome && r.quando.getTime() === quando.getTime())) {
      throw new Error('Já existe um registro nesse horário.');
    }
    aba_('Registros').appendRow([quando, nome, tipo, 'Manual']);
    SpreadsheetApp.flush();
    atualizarResumo();
    return situacao_(nome);
  } finally {
    lock.releaseLock();
  }
}

/** Altera horário/tipo de um registro e guarda o valor anterior em Observação. */
function editar(nome, pin, original, tipoOriginal, hora, tipo) {
  validar_(nome, pin);
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(hora) || ['Entrada', 'Saída'].indexOf(tipo) < 0) {
    throw new Error('Preencha horário e tipo.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = aba_('Registros');
    const linhas = aba.getDataRange().getValues();
    const mesmo = (l, t) => l[0] instanceof Date && String(l[1]).trim() === nome && l[0].getTime() === t;
    const i = linhas.findIndex((l, n) => n > 0 && mesmo(l, original) && String(l[2]).trim() === tipoOriginal);
    if (i < 0) throw new Error('Registro não encontrado. Saia e entre de novo.');
    const antes = linhas[i][0];
    const horaAntes = Utilities.formatDate(antes, TZ, 'HH:mm');
    if (hora === horaAntes && tipo === tipoOriginal) return situacao_(nome);
    const quando = hora === horaAntes ? antes
      : new Date(Utilities.formatDate(antes, TZ, 'yyyy-MM-dd') + 'T' + hora + ':00-03:00');
    if (quando.getTime() > Date.now() + 60000) throw new Error('Esse horário está no futuro.');
    if (linhas.some((l, n) => n > 0 && n !== i && mesmo(l, quando.getTime()))) {
      throw new Error('Já existe um registro nesse horário.');
    }
    const nota = 'Editado em ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm') +
      ' (antes: ' + tipoOriginal + ' ' + horaAntes + ')';
    const obs = String(linhas[i][3] || '').trim();
    aba.getRange(i + 1, 1, 1, 4).setValues([[quando, nome, tipo, obs ? obs + '; ' + nota : nota]]);
    SpreadsheetApp.flush();
    atualizarResumo();
    return situacao_(nome);
  } finally {
    lock.releaseLock();
  }
}

/** Exclui um registro, guardando uma cópia na aba Excluídos. */
function excluir(nome, pin, original, tipo) {
  validar_(nome, pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const aba = aba_('Registros');
    const linhas = aba.getDataRange().getValues();
    const i = linhas.findIndex((l, n) => n > 0 && l[0] instanceof Date && l[0].getTime() === original &&
      String(l[1]).trim() === nome && String(l[2]).trim() === tipo);
    if (i < 0) throw new Error('Registro não encontrado. Saia e entre de novo.');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let lixo = ss.getSheetByName('Excluídos');
    if (!lixo) {
      lixo = ss.insertSheet('Excluídos');
      lixo.appendRow(['Excluído em', 'Data e hora', 'Nome', 'Tipo', 'Observação']);
      lixo.getRange('A:B').setNumberFormat('dd/mm/yyyy hh:mm');
    }
    lixo.appendRow([new Date(), linhas[i][0], nome, tipo, linhas[i][3] || '']);
    aba.deleteRow(i + 1);
    SpreadsheetApp.flush();
    atualizarResumo();
    return situacao_(nome);
  } finally {
    lock.releaseLock();
  }
}

function atualizarResumo() {
  const grupos = {};
  registros_().forEach(r => {
    const dia = Utilities.formatDate(r.quando, TZ, 'yyyy-MM-dd');
    const chave = dia + '|' + r.nome;
    (grupos[chave] = grupos[chave] || { dia: dia, nome: r.nome, marcas: [] }).marcas.push(r);
  });
  const hoje = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const diario = [], mensal = {};
  Object.keys(grupos).sort().reverse().forEach(k => {
    const d = grupos[k];
    const c = calcular_(d.marcas);
    const status = c.erro || (c.aberto && d.dia !== hoje) ? 'Conferir' : c.aberto ? 'Em aberto' : 'OK';
    const horas = c.total / 86400000; // fração de dia, formato de duração
    const mes = d.dia.slice(5, 7) + '/' + d.dia.slice(0, 4);
    const texto = d.marcas.map(m => m.tipo + ' ' + Utilities.formatDate(m.quando, TZ, 'HH:mm')).join(' | ');
    diario.push([d.dia.split('-').reverse().join('/'), d.nome, texto, horas, status]);
    const cm = d.dia.slice(0, 7) + '|' + d.nome;
    mensal[cm] = mensal[cm] || [mes, d.nome, 0, 0];
    mensal[cm][2] += horas;
    if (status === 'Conferir') mensal[cm][3]++;
  });
  escrever_('Resumo diário', ['Dia', 'Nome', 'Marcações', 'Horas', 'Status'], diario, 4);
  escrever_('Resumo mensal', ['Mês', 'Nome', 'Horas', 'Dias a conferir'],
    Object.keys(mensal).sort().reverse().map(k => mensal[k]), 3);
}

/* Funções internas (o "_" impede que sejam chamadas pela página) */
function aba_(nome) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nome);
  if (!s) throw new Error('Execute a função "configurar" primeiro.');
  return s;
}

function equipe_() {
  return aba_('Equipe').getDataRange().getDisplayValues().slice(1)
    .map(l => ({ nome: l[0].trim(), pin: String(l[1] || '').trim() }))
    .filter(p => p.nome && p.pin);
}

function calcular_(marcas) {
  let inicio = null, total = 0, erro = false;
  marcas.forEach(m => {
    if (m.tipo === 'Entrada') {
      if (inicio !== null) erro = true;
      inicio = m.quando.getTime();
    } else if (inicio === null) {
      erro = true;
    } else {
      total += m.quando.getTime() - inicio;
      inicio = null;
    }
  });
  return { total: total, erro: erro, aberto: inicio !== null };
}

function validar_(nome, pin) {
  const cache = CacheService.getScriptCache();
  const chave = 'erros_' + nome;
  const erros = Number(cache.get(chave) || 0);
  if (erros >= MAX_ERROS) throw new Error('Muitas tentativas. Aguarde 15 minutos.');
  if (!equipe_().some(p => p.nome === nome && p.pin === String(pin))) {
    cache.put(chave, String(erros + 1), BLOQUEIO);
    throw new Error('Nome ou PIN incorreto.');
  }
  cache.remove(chave);
}

function registros_() {
  return aba_('Registros').getDataRange().getValues().slice(1)
    .map(l => ({ quando: l[0], nome: String(l[1]).trim(), tipo: String(l[2]).trim(), obs: String(l[3] || '').trim() }))
    .filter(r => r.quando instanceof Date && r.nome && (r.tipo === 'Entrada' || r.tipo === 'Saída'))
    .sort((a, b) => a.quando - b.quando);
}

function situacao_(nome) {
  const hoje = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const dias = {};
  registros_().filter(r => r.nome === nome).forEach(r => {
    const d = Utilities.formatDate(r.quando, TZ, 'yyyy-MM-dd');
    (dias[d] = dias[d] || []).push({
      t: r.quando.getTime(), tipo: r.tipo,
      hora: Utilities.formatDate(r.quando, TZ, 'HH:mm') + (/Manual|Editado/.test(r.obs) ? '*' : '')
    });
  });
  const doDia = dias[hoje] || [];
  const ultimo = doDia[doDia.length - 1];
  return {
    proximo: ultimo && ultimo.tipo === 'Entrada' ? 'Saída' : 'Entrada',
    hoje: hoje, agora: Date.now(), dias: dias
  };
}

function escrever_(nome, titulo, linhas, colunaHoras) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName(nome) || ss.insertSheet(nome);
  s.clearContents();
  const dados = [titulo].concat(linhas);
  s.getRange(1, 1, dados.length, 2).setNumberFormat('@');
  s.getRange(1, 1, dados.length, titulo.length).setValues(dados);
  if (linhas.length) s.getRange(2, colunaHoras, linhas.length, 1).setNumberFormat('[h]:mm');
  s.setFrozenRows(1);
}

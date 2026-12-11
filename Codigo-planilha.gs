/**
 * Central de Obras ERP — conexão do site com esta planilha.
 * Cole este código inteiro em Extensões > Apps Script e implante como "App da Web".
 * As abas RDO, Abastecimento e Config são criadas sozinhas no primeiro uso.
 */
const TZ = 'America/Sao_Paulo';
const TABELAS = {
  rdo: { aba: 'RDO', colunas: ['id', 'data', 'equipe_id', 'equipe', 'obra', 'tipo_id', 'tipo_rede', 'rocha', 'metros', 'descricao', 'lancado_em'] },
  abast: { aba: 'Abastecimento', colunas: ['id', 'data', 'obra_id', 'obra', 'equipe_id', 'equipe', 'veiculo', 'combustivel', 'litros', 'valor', 'km_horimetro', 'posto', 'observacao', 'lancado_em'] }
};

function aba_(nome, colunas) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(nome);
  if (!s) {
    s = ss.insertSheet(nome);
    if (colunas) {
      s.appendRow(colunas);
      s.setFrozenRows(1);
      s.getRange(1, 1, 1, colunas.length).setFontWeight('bold').setBackground('#ff4b00').setFontColor('#ffffff');
      s.getRange('B:B').setNumberFormat('@');
    }
  }
  return s;
}

function linhas_(t) {
  const cfg = TABELAS[t];
  const s = aba_(cfg.aba, cfg.colunas);
  const v = s.getDataRange().getValues();
  const cab = v.shift() || [];
  return v.filter(r => r[0] !== '').map(r => {
    const o = {};
    cab.forEach((k, i) => {
      let x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, TZ, k === 'lancado_em' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
      o[k] = x;
    });
    return o;
  });
}

function lerConfig_() {
  const s = aba_('Config');
  const v = s.getRange('A1').getValue();
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

function adicionar_(t, row) {
  const cfg = TABELAS[t];
  const s = aba_(cfg.aba, cfg.colunas);
  const ids = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : [];
  if (ids.indexOf(String(row.id)) >= 0) return;
  row.lancado_em = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  s.appendRow(cfg.colunas.map(k => (row[k] === undefined || row[k] === null) ? '' : row[k]));
}

function excluir_(t, id) {
  const cfg = TABELAS[t];
  const s = aba_(cfg.aba, cfg.colunas);
  if (s.getLastRow() < 2) return;
  const ids = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) s.deleteRow(i + 2);
  }
}

function resposta_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return resposta_({ ok: true, config: lerConfig_(), rdo: linhas_('rdo'), abast: linhas_('abast') });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'add') adicionar_(b.table, b.row);
    else if (b.action === 'del') excluir_(b.table, b.id);
    else if (b.action === 'config') aba_('Config').getRange('A1').setValue(JSON.stringify(b.config));
    else if (b.action === 'bulk') {
      if (b.config) aba_('Config').getRange('A1').setValue(JSON.stringify(b.config));
      (b.rdo || []).forEach(r => adicionar_('rdo', r));
      (b.abast || []).forEach(r => adicionar_('abast', r));
    } else return resposta_({ ok: false, erro: 'ação desconhecida' });
    SpreadsheetApp.flush();
    return resposta_({ ok: true });
  } catch (err) {
    return resposta_({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

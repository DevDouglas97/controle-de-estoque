// Exemplo opcional de backend com Google Apps Script para uma planilha.
// Não é usado pela demo offline. Crie uma aba chamada "Movimentacoes".
// Publicação: Implantar > Nova implantação > App da Web.

const ABA = 'Movimentacoes';

function doGet(e) {
  return responder(e);
}

function doPost(e) {
  return responder(e);
}

function responder(e) {
  const p = (e && e.parameter) || {};
  const acao = p.acao || 'listar';

  try {
    if (acao === 'listar') {
      return json({ ok: true, movimentacoes: listar() });
    }

    if (acao === 'adicionar') {
      const produto = String(p.produto || '').trim();
      const tipo = String(p.tipo || '');
      const quantidade = Number(p.quantidade);

      if (!produto || (tipo !== 'entrada' && tipo !== 'saida') || !Number.isInteger(quantidade) || quantidade <= 0) {
        return json({ ok: false, erro: 'Dados inválidos.' });
      }

      adicionar(produto, tipo, quantidade);
      return json({ ok: true });
    }

    return json({ ok: false, erro: 'Ação desconhecida.' });
  } catch (erro) {
    return json({ ok: false, erro: String(erro) });
  }
}

function planilha() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA);
  if (!aba) {
    throw new Error('A aba "' + ABA + '" não existe.');
  }
  return aba;
}

function garantirCabecalho(aba) {
  if (aba.getLastRow() === 0) {
    aba.appendRow(['Data', 'Produto', 'Tipo', 'Quantidade']);
  }
}

function listar() {
  const aba = planilha();
  if (aba.getLastRow() < 2) return [];

  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, 4).getValues();
  const lista = [];

  for (let i = 0; i < dados.length; i++) {
    const linha = dados[i];
    if (!linha[1]) continue;

    lista.push({
      data: linha[0] instanceof Date ? linha[0].toISOString() : String(linha[0]),
      produto: String(linha[1]),
      tipo: String(linha[2]),
      quantidade: Number(linha[3])
    });
  }

  return lista;
}

function adicionar(produto, tipo, quantidade) {
  const trava = LockService.getScriptLock();
  trava.waitLock(5000);

  try {
    const aba = planilha();
    garantirCabecalho(aba);
    aba.appendRow([new Date(), produto, tipo, quantidade]);
  } finally {
    trava.releaseLock();
  }
}

function json(objeto) {
  return ContentService
    .createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

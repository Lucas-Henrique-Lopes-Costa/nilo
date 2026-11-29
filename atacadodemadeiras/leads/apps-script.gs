/** @OnlyCurrentDoc */
/**
 * Rio Nilo Madeiras: registro de leads da LP de atacado em Planilha Google.
 *
 * Como instalar (uma vez):
 * 1. Crie uma Planilha Google e abra Extensões > Apps Script.
 * 2. Apague o conteúdo e cole este arquivo inteiro. Salve.
 * 3. Implantar > Nova implantação > Tipo "App da Web".
 *    - Executar como: Eu
 *    - Quem pode acessar: Qualquer pessoa
 * 4. Autorize, copie a URL do app da Web (termina em /exec) e coloque em
 *    LEADS_ENDPOINT no atacadodemadeiras/index.html.
 *
 * As abas "Leads" (formulário) e "Cliques WhatsApp" são criadas sozinhas.
 */
const ABAS = {
  lead: {
    nome: 'Leads',
    colunas: ['Data/hora', 'Empresa', 'CNPJ', 'Comprador', 'WhatsApp', 'E-mail', 'Cidade/CEP', 'Prazo', 'Materiais',
              'utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content', 'gclid', 'Página', 'Status']
  },
  clique: {
    nome: 'Cliques WhatsApp',
    colunas: ['Data/hora', 'Botão', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content', 'gclid', 'Página']
  }
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const aba = ABAS[d.tipo];
    if (!aba) return resposta({ ok: false, erro: 'tipo inválido' });
    const sh = obterAba(aba);
    const u = d.utm || {};
    const utms = ['utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content', 'gclid'].map(k => limpar(u[k]));
    const agora = new Date();
    const linha = d.tipo === 'lead'
      ? [agora, d.empresa, d.cnpj, d.nome, d.whatsapp, d.email, d.cidade, d.prazo, d.materiais].map(limpar).concat(utms, [limpar(d.pagina), 'Novo'])
      : [agora, limpar(d.botao)].concat(utms, [limpar(d.pagina)]);
    linha[0] = agora;
    sh.appendRow(linha);
    return resposta({ ok: true });
  } catch (err) {
    return resposta({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function obterAba(aba) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(aba.nome);
  if (!sh) {
    sh = ss.insertSheet(aba.nome);
    sh.appendRow(aba.colunas);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, aba.colunas.length).setFontWeight('bold');
  }
  return sh;
}

// Evita que um texto começando com = + - @ vire fórmula na planilha.
function limpar(v) {
  const s = v == null ? '' : String(v).slice(0, 5000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Central da Marca · Rafaela Rodrigues (Backend Google Apps Script · v2 com Calendário Editorial)
 * Planilha vinculada: Painel de Vendas e Prospecção · Rafaela Rodrigues
 *
 * Como atualizar (1 minuto):
 * 1. Abra a planilha "Painel de Vendas e Prospecção · Rafaela Rodrigues" -> Extensões > Apps Script.
 * 2. Substitua o conteúdo de Código.gs por este arquivo.
 * 3. Substitua o conteúdo de Index.html pelo novo arquivo HTML da Central da Marca.
 * 4. Salve (Ctrl+S) -> Implantar > Gerenciar implantações > clique no lápis (Editar) > Versão: Nova versão > Implantar.
 *    (Usando "Gerenciar implantações" a URL do atalho no seu celular continua exatamente a mesma!)
 */

const ABA_PROSPECCAO = "Prospecção e Clientes";
const ABA_VENDAS = "Vendas e Fechamentos";
const ABA_EDITORIAL = "Calendário Editorial";
const LINHA_INICIO_DADOS = 12;

function doGet(e) {
  let html;
  try {
    html = HtmlService.createHtmlOutputFromFile("Index");
  } catch (err) {
    html = HtmlService.createHtmlOutputFromFile("index");
  }
  return html
    .setTitle("Central da Marca · Rafaela Rodrigues")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Lê leads de "Prospecção e Clientes", resumo de "Vendas e Fechamentos"
 * e todos os posts da aba "Calendário Editorial".
 */
function carregarDadosPainel() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaProsp = ss.getSheetByName(ABA_PROSPECCAO);
  const abaVendas = ss.getSheetByName(ABA_VENDAS);
  const abaEd = ss.getSheetByName(ABA_EDITORIAL);

  const leads = [];
  if (abaProsp) {
    const ultimaLinha = abaProsp.getLastRow();
    if (ultimaLinha >= LINHA_INICIO_DADOS) {
      const valores = abaProsp.getRange(LINHA_INICIO_DADOS, 2, ultimaLinha - LINHA_INICIO_DADOS + 1, 12).getDisplayValues();
      for (let i = 0; i < valores.length; i++) {
        const row = valores[i];
        const nome = String(row[1] || "").trim();
        const negocio = String(row[2] || "").trim();
        if (!nome && !negocio) continue;
        leads.push({
          id: "row_" + (LINHA_INICIO_DADOS + i),
          rowIndex: LINHA_INICIO_DADOS + i,
          data: row[0] || "",
          name: negocio ? (nome + " · " + negocio) : nome,
          instagram: row[3] || "",
          contato: row[4] || "",
          frente: row[5] || "Processos, Dados e IA",
          produto: row[6] || "",
          hook: row[7] || "",
          msg: row[8] || "",
          stage: row[9] || "Aguardando OK",
          nextStep: row[10] || "",
          lastContact: row[11] || ""
        });
      }
    }
  }

  const posts = [];
  if (abaEd) {
    const ultimaEd = abaEd.getLastRow();
    if (ultimaEd >= LINHA_INICIO_DADOS) {
      // Colunas B (2) até H (8) = 7 colunas: Data, Dia, Canal, Título / Tema, Formato, Status, Observação
      const valoresEd = abaEd.getRange(LINHA_INICIO_DADOS, 2, ultimaEd - LINHA_INICIO_DADOS + 1, 7).getDisplayValues();
      for (let i = 0; i < valoresEd.length; i++) {
        const r = valoresEd[i];
        const titulo = String(r[3] || "").trim();
        if (!titulo) continue;
        posts.push({
          id: "ed_" + (LINHA_INICIO_DADOS + i),
          rowIndex: LINHA_INICIO_DADOS + i,
          date: r[0] || "",
          day: r[1] || "Segunda",
          channel: r[2] || "Instagram",
          title: titulo,
          format: r[4] || "",
          status: r[5] || "Ideia",
          notes: r[6] || ""
        });
      }
    }
  }

  let vendas = { fechados: 0, faturamento: "R$ 0,00", recebido: "R$ 0,00", aReceber: "R$ 0,00" };
  if (abaVendas) {
    try {
      vendas = {
        fechados: Number(abaVendas.getRange("B7").getValue()) || 0,
        faturamento: abaVendas.getRange("D7").getDisplayValue() || "R$ 0,00",
        recebido: abaVendas.getRange("F7").getDisplayValue() || "R$ 0,00",
        aReceber: abaVendas.getRange("H7").getDisplayValue() || "R$ 0,00"
      };
    } catch (e) {}
  }

  return {
    ok: true,
    atualizadoEm: Utilities.formatDate(new Date(), "America/Bahia", "dd/MM HH:mm"),
    leads: leads,
    posts: posts,
    vendas: vendas
  };
}

/**
 * Atualiza a Etapa (col K), Próximo passo (col L) e Último contato (col M) de um lead na planilha.
 */
function atualizarEtapaLead(rowIndex, novaEtapa, novoProximoPasso) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(ABA_PROSPECCAO);
    if (!aba) throw new Error("Aba '" + ABA_PROSPECCAO + "' não encontrada.");
    const linha = Number(rowIndex);
    if (!linha || linha < LINHA_INICIO_DADOS) throw new Error("Linha inválida.");

    const hoje = Utilities.formatDate(new Date(), "America/Bahia", "dd/MM/yyyy");
    aba.getRange(linha, 11).setValue(novaEtapa);
    if (novoProximoPasso) {
      aba.getRange(linha, 12).setValue(novoProximoPasso);
    }
    aba.getRange(linha, 13).setValue(hoje);

    return { ok: true, data: hoje };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Adiciona um novo lead diretamente do mini app na próxima linha livre da aba "Prospecção e Clientes".
 */
function adicionarLeadPainel(leadObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(ABA_PROSPECCAO);
    if (!aba) throw new Error("Aba '" + ABA_PROSPECCAO + "' não encontrada.");

    const hoje = Utilities.formatDate(new Date(), "America/Bahia", "dd/MM/yyyy");
    const ultimaLinha = Math.max(aba.getLastRow(), LINHA_INICIO_DADOS - 1);
    const novaLinhaIdx = ultimaLinha + 1;

    const valoresLinha = [[
      hoje,
      String(leadObj.name || "Novo lead").trim(),
      String(leadObj.negocio || "").trim(),
      String(leadObj.instagram || "").trim(),
      String(leadObj.contato || "").trim(),
      String(leadObj.frente || "Processos, Dados e IA").trim(),
      String(leadObj.produto || "").trim(),
      String(leadObj.hook || "").trim(),
      String(leadObj.msg || "").trim(),
      String(leadObj.stage || "Aguardando OK").trim(),
      String(leadObj.nextStep || "Aprovar para iniciar aquecimento").trim(),
      hoje
    ]];

    aba.getRange(novaLinhaIdx, 2, 1, 12).setValues(valoresLinha);
    return { ok: true, rowIndex: novaLinhaIdx, data: hoje };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Atualiza o Status (coluna G) de um post na aba "Calendário Editorial".
 */
function atualizarStatusPost(rowIndex, novoStatus) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(ABA_EDITORIAL);
    if (!aba) throw new Error("Aba '" + ABA_EDITORIAL + "' não encontrada.");
    const linha = Number(rowIndex);
    if (!linha || linha < LINHA_INICIO_DADOS) throw new Error("Linha inválida.");

    aba.getRange(linha, 7).setValue(String(novoStatus || "Ideia").trim()); // Coluna G = Status
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Adiciona um novo post na próxima linha livre da aba "Calendário Editorial".
 */
function adicionarPostEditorial(postObj) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aba = ss.getSheetByName(ABA_EDITORIAL);
    if (!aba) throw new Error("Aba '" + ABA_EDITORIAL + "' não encontrada.");

    const hoje = Utilities.formatDate(new Date(), "America/Bahia", "dd/MM/yyyy");
    const ultimaLinha = Math.max(aba.getLastRow(), LINHA_INICIO_DADOS - 1);
    const novaLinhaIdx = ultimaLinha + 1;

    const linha = [[
      String(postObj.date || hoje).trim(),
      String(postObj.day || "Segunda").trim(),
      String(postObj.channel || "Instagram").trim(),
      String(postObj.title || "").trim(),
      String(postObj.format || "").trim(),
      String(postObj.status || "Ideia").trim(),
      String(postObj.notes || "").trim()
    ]];

    aba.getRange(novaLinhaIdx, 2, 1, 7).setValues(linha);
    return { ok: true, rowIndex: novaLinhaIdx };
  } finally {
    lock.releaseLock();
  }
}

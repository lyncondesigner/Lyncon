/**
 * Google Apps Script — Banco de Dados de Leads (Google Sheets)
 * Projeto: Portfólio Ronald Lyncon (@lyncondesigner) | VideoMaker & Graphic Designer
 *
 * Como implantar:
 * 1. Crie uma nova planilha no Google Sheets.
 * 2. Acesse Extensões > Apps Script e cole este código no arquivo Código.gs.
 * 3. Execute a função "setupPlanilha" uma vez para criar os cabeçalhos automaticamente.
 * 4. Clique em Implantar > Nova implantação > Tipo: App da Web.
 *    - Executar como: Eu (sua conta)
 *    - Quem pode acessar: Qualquer pessoa
 * 5. Copie a URL gerada e cole na constante GOOGLE_SHEETS_WEBAPP_URL do index.html.
 */

const SHEET_NAME = "Leads_Lyncon";
const HEADERS = [
  "Data/Hora",
  "Nome",
  "Projeto/Empresa",
  "Telefone/WhatsApp",
  "Serviço",
  "Detalhes",
  "Status"
];

/**
 * Obtém ou cria a aba de leads com cabeçalhos configurados.
 */
function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
      .setFontWeight("bold")
      .setBackground("#0f172a")
      .setFontColor("#ffffff");
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, HEADERS.length, 180);
  }

  return sheet;
}

/**
 * Função opcional para inicializar manualmente a planilha pelo editor do Apps Script.
 */
function setupPlanilha() {
  getOrCreateSheet_();
}

/**
 * Recebe novos leads enviados pelo formulário do site (POST).
 */
function doPost(e) {
  try {
    const sheet = getOrCreateSheet_();
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const data = JSON.parse(raw);

    const row = [
      data.dataFormatada || new Date().toLocaleString("pt-BR"),
      data.nome || "",
      data.nicho || "",
      data.telefone || "",
      data.servico || "",
      data.detalhes || "-",
      "Novo"
    ];

    sheet.appendRow(row);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success", message: "Lead registrado com sucesso." }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Retorna os leads salvos em JSON para o painel Monitoramento do Lyncon (GET).
 */
function doGet() {
  try {
    const sheet = getOrCreateSheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const leads = values
      .map(row => ({
        dataFormatada: row[0] ? String(row[0]) : "",
        nome: row[1] ? String(row[1]) : "",
        nicho: row[2] ? String(row[2]) : "",
        telefone: row[3] ? String(row[3]) : "",
        servico: row[4] ? String(row[4]) : "",
        detalhes: row[5] ? String(row[5]) : "-",
        status: row[6] ? String(row[6]) : "Novo"
      }))
      .reverse(); // Mais recentes primeiro

    return ContentService
      .createTextOutput(JSON.stringify(leads))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

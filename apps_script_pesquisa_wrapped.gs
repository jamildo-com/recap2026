/**
 * apps_script_pesquisa_wrapped.gs
 * Recebe as respostas anonimas da pesquisa da Retrospectiva 2026 do jamildo.com
 * e grava cada envio em uma nova linha da planilha Google Sheets ativa.
 *
 * Como publicar em 1 minuto:
 * 1. Crie uma Planilha Google nova (ex: "Pesquisa Leitores Wrapped 2026 - Jamildo.com").
 * 2. Va em Extensoes > Apps Script e cole este codigo inteiro.
 * 3. Clique em Implantar > Nova implantacao > Tipo: App da Web.
 *    - Executar como: Eu (seu e-mail)
 *    - Quem pode acessar: Qualquer pessoa
 * 4. Clique em Implantar, autorize e copie a URL do App da Web (termina em /exec).
 * 5. Cole essa URL na constante SURVEY_ENDPOINT_URL no topo do <script> de index.html.
 */

const NOME_ABA = "Respostas_2026";

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NOME_ABA);
  if (!sheet) {
    sheet = ss.insertSheet(NOME_ABA);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Data/Hora (Recife)",
      "Frequência no site",
      "Como chega às matérias",
      "Redes sociais que usa",
      "Formatos preferidos",
      "O que quer mais em 2027",
      "Nota 1 a 5",
      "Sugestão de pauta / recado",
      "Perfil gerado",
      "Selo de fidelidade"
    ]);
    sheet.getRange(1, 1, 1, 10).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const data = JSON.parse(raw);

    const sheet = getOrCreateSheet_();
    const agora = Utilities.formatDate(new Date(), "America/Recife", "dd/MM/yyyy HH:mm:ss");

    const asList = function (v) {
      return Array.isArray(v) ? v.join(" | ") : String(v || "");
    };

    sheet.appendRow([
      agora,
      String(data.frequencia || ""),
      asList(data.como_chega),
      asList(data.redes_que_usa),
      asList(data.formatos),
      asList(data.desejo_2027),
      data.nota ? Number(data.nota) : "",
      String(data.sugestao || "").slice(0, 400),
      String(data.perfil || ""),
      String(data.selo_fidelidade || "")
    ]);

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(
      ContentService.MimeType.JSON
    );
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: err.message })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService.createTextOutput(
    JSON.stringify({ status: "online", projeto: "Wrapped Jamildo.com 2026" })
  ).setMimeType(ContentService.MimeType.JSON);
}

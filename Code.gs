/**
 * Backend Google Apps Script para Gestão de Ocorrências Eletromidia
 * Integração: Google Sheets, Google Drive, Slack e Google Chat
 */

const CONFIG = {
  SHEET_NAME: "Ocorrencias",
  DRIVE_FOLDER_ID: "SEU_ID_DE_PASTA_NO_DRIVE",
  SLACK_WEBHOOK_URL: "",
  GOOGLE_CHAT_WEBHOOK_URL: "https://chat.googleapis.com/v1/spaces/AAQApitvSo8/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=f6oEJBvsl2kUcFiBMIFOeF9JGuRDMFv4z1dBxTRFMbw"
};

// GET: Retorna a lista de chamados para o painel dos técnicos
function doGet(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Aba 'Ocorrencias' não encontrada" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const data = sheet.getDataRange().getValues();
    const rows = data.slice(1); // Ignora cabeçalho

    const ocorrencias = rows.map(r => ({
      id: r[0],
      dataCriacao: r[1],
      usuario: r[2],
      tipoAtivo: r[3],
      problema: r[4],
      endereco: r[5],
      latitude: r[6],
      longitude: r[7],
      fotoProblemaUrl: r[8],
      status: r[9],
      tecnicoResponsavel: r[10],
      fotoResolucaoUrl: r[11],
      dataConclusao: r[12],
      observacoesTecnicas: r[13]
    }));

    return ContentService.createTextOutput(JSON.stringify({ status: "success", data: ocorrencias }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// POST: Criação e atualização de ocorrências
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const acao = payload.action; // 'CRIAR' ou 'ATUALIZAR_STATUS'

    if (acao === "CRIAR") {
      return criarNovaOcorrencia(payload);
    } else if (acao === "ATUALIZAR_STATUS") {
      return atualizarOcorrencia(payload);
    }

    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Ação desconhecida" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function salvarImagemNoDrive(base64Data, prefixo, idOcorrencia) {
  if (!base64Data || CONFIG.DRIVE_FOLDER_ID === "SEU_ID_DE_PASTA_NO_DRIVE") return base64Data || "";
  try {
    const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    const cleanBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;
    const decoded = Utilities.base64Decode(cleanBase64);
    const fileName = `${prefixo}_${idOcorrencia}_${new Date().getTime()}.jpg`;
    const file = folder.createFile(Utilities.newBlob(decoded, "image/jpeg", fileName));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch(e) {
    return base64Data;
  }
}

function criarNovaOcorrencia(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const idOcorrencia = "OC-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000);
  const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

  const fotoUrl = salvarImagemNoDrive(data.fotoBase64, "PROBLEMA", idOcorrencia);

  // Grava no Sheets
  sheet.appendRow([
    idOcorrencia,
    dataCriacao,
    data.usuario,
    data.tipoAtivo,
    data.problema,
    data.endereco || "Endereço não disponível",
    data.latitude,
    data.longitude,
    fotoUrl,
    "Aberto",
    "", // Técnico
    "", // Foto Resolução
    "", // Data Conclusão
    data.observacao || ""
  ]);

  // Dispara notificações nos grupos
  dispararNotificacoes(idOcorrencia, data, fotoUrl, "ABERTURA");

  return ContentService.createTextOutput(JSON.stringify({
    status: "success",
    id: idOcorrencia,
    fotoUrl: fotoUrl
  })).setMimeType(ContentService.MimeType.JSON);
}

function atualizarOcorrencia(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) {
      rowIndex = i + 1; // Base 1 no Sheets
      break;
    }
  }

  if (rowIndex === -1) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "ID não encontrado" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Atualiza colunas: J (Status), K (Técnico), L (Foto Resolução), M (Data Conclusão), N (Obs Técnicas)
  if (data.status === "Em Atendimento") {
    sheet.getRange(rowIndex, 10).setValue("Em Atendimento");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
  } else if (data.status === "Resolvido") {
    const fotoResUrl = salvarImagemNoDrive(data.fotoResolucaoBase64, "RESOLVIDO", data.id);
    const dataConclusao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

    sheet.getRange(rowIndex, 10).setValue("Resolvido");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
    sheet.getRange(rowIndex, 12).setValue(fotoResUrl);
    sheet.getRange(rowIndex, 13).setValue(dataConclusao);
    sheet.getRange(rowIndex, 14).setValue(data.observacoesTecnicas || "Atendimento finalizado");

    dispararNotificacoes(data.id, data, fotoResUrl, "RESOLUCAO");
  }

  return ContentService.createTextOutput(JSON.stringify({ status: "success" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispararNotificacoes(id, data, fotoUrl, tipoEvento) {
  const mapsUrl = `https://www.google.com/maps?q=${data.latitude},${data.longitude}`;

  if (tipoEvento === "ABERTURA") {
    // 1. Google Chat Webhook (Novo Chamado)
    if (CONFIG.GOOGLE_CHAT_WEBHOOK_URL && CONFIG.GOOGLE_CHAT_WEBHOOK_URL.startsWith("http")) {
      try {
        const gChatPayload = {
          cardsV2: [{
            cardId: id,
            card: {
              header: {
                title: `🚨 [${id}] Nova Ocorrência: ${data.tipoAtivo}`,
                subtitle: `Reportado por: ${data.usuario}`
              },
              sections: [{
                widgets: [
                  { decoratedText: { topLabel: "Problema Identificado", text: `<b>${data.problema}</b>` } },
                  { decoratedText: { topLabel: "Localização", text: data.endereco || "Ver coordenadas" } },
                  {
                    buttonList: {
                      buttons: [
                        { text: "📍 Abrir no GPS", onClick: { openLink: { url: mapsUrl } } }
                      ]
                    }
                  }
                ]
              }]
            }
          }]
        };
        UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(gChatPayload)
        });
      } catch(e) {}
    }

    // 2. Slack Webhook (Novo Chamado)
    if (CONFIG.SLACK_WEBHOOK_URL && CONFIG.SLACK_WEBHOOK_URL.startsWith("http")) {
      try {
        const slackPayload = {
          text: `🚨 *Ocorrência Aberta [${id}]*: ${data.tipoAtivo} - ${data.problema}`,
          attachments: [{
            color: "#E53E3E",
            fields: [
              { title: "Ativo", value: data.tipoAtivo, short: true },
              { title: "Problema", value: data.problema, short: true },
              { title: "Local", value: `<${mapsUrl}|${data.endereco || "Abrir no Mapa"}>`, short: false }
            ]
          }]
        };
        UrlFetchApp.fetch(CONFIG.SLACK_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(slackPayload)
        });
      } catch(e) {}
    }
  } else if (tipoEvento === "RESOLUCAO") {
    // Notificação de chamado resolvido (Card Verde)
    if (CONFIG.GOOGLE_CHAT_WEBHOOK_URL && CONFIG.GOOGLE_CHAT_WEBHOOK_URL.startsWith("http")) {
      try {
        const gChatResolved = {
          cardsV2: [{
            cardId: id + "_resolved",
            card: {
              header: {
                title: `✅ [${id}] Ocorrência Resolvida!`,
                subtitle: `Técnico: ${data.tecnico}`
              },
              sections: [{
                widgets: [
                  { decoratedText: { topLabel: "Ação Realizada", text: data.observacoesTecnicas || "Manutenção concluída" } }
                ]
              }]
            }
          }]
        };
        UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(gChatResolved)
        });
      } catch(e) {}
    }

    if (CONFIG.SLACK_WEBHOOK_URL && CONFIG.SLACK_WEBHOOK_URL.startsWith("http")) {
      try {
        const slackResolved = {
          text: `✅ *Ocorrência Resolvida [${id}]* pelo técnico *${data.tecnico}*`,
          attachments: [{
            color: "#38A169",
            fields: [
              { title: "Nota Técnica", value: data.observacoesTecnicas || "Normalizado", short: false }
            ]
          }]
        };
        UrlFetchApp.fetch(CONFIG.SLACK_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json",
          payload: JSON.stringify(slackResolved)
        });
      } catch(e) {}
    }
  }
}

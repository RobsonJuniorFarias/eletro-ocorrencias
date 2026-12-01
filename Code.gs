/**
 * Backend Google Apps Script para Gestão de Ocorrências Eletromidia
 * Arquitetura no estilo Google Forms: Salva a foto no Google Drive, gera a URL própria do arquivo,
 * registra na planilha Google Sheets e notifica o Google Chat com a imagem inline.
 */

const CONFIG = {
  SHEET_NAME: "Ocorrencias",
  DRIVE_FOLDER_ID: "1hbhx8Xq_HnZ3CVPf873qR6eqIhN84Ztf", // Pasta 'eletro-ocorrencia'
  GOOGLE_CHAT_WEBHOOK_URL: "https://chat.googleapis.com/v1/spaces/AAQApitvSo8/messages?key=AIzaSyDdI0hCZtE6vySjMm-WEfRq3CPzqKqqsHI&token=f6oEJBvsl2kUcFiBMIFOeF9JGuRDMFv4z1dBxTRFMbw"
};

// Obtém a aba da planilha de forma segura sem crash
function getTargetSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getSheets()[0];
  } catch(e) {}
  return null;
}

// GET: Retorna a lista de chamados
function doGet(e) {
  try {
    const sheet = getTargetSheet();
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Planilha não encontrada" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const data = sheet.getDataRange().getValues();
    const rows = data.slice(1);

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

// POST: Criação, atualização e exclusão de ocorrências
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Dados vazios" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const payload = JSON.parse(e.postData.contents);
    const acao = payload.action || "CRIAR";

    if (acao === "CRIAR") {
      return criarNovaOcorrencia(payload);
    } else if (acao === "ATUALIZAR_STATUS") {
      return atualizarOcorrencia(payload);
    } else if (acao === "EXCLUIR") {
      return excluirOcorrencia(payload);
    }

    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Ação desconhecida" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// SALVA A FOTO NO GOOGLE DRIVE (IGUAL GOOGLE FORMS) E OBTÉM AS URLS (VIEW + INLINE)
function salvarImagemNoDriveECDN(base64Data, prefixo, idOcorrencia) {
  let fileUrl = "";
  let directImgUrl = "";

  if (!base64Data) return { fileUrl: "", directImgUrl: "" };
  if (base64Data.startsWith("http://") || base64Data.startsWith("https://")) {
    return { fileUrl: base64Data, directImgUrl: base64Data };
  }

  // 1. Salva a foto na pasta 'eletro-ocorrencia' do Google Drive e obtém a URL oficial do arquivo
  try {
    let folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    const cleanBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;
    const decoded = Utilities.base64Decode(cleanBase64);
    const fileName = `${prefixo}_${idOcorrencia}_${new Date().getTime()}.jpg`;
    const file = folder.createFile(Utilities.newBlob(decoded, "image/jpeg", fileName));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    fileUrl = `https://drive.google.com/file/d/${file.getId()}/view`;
    directImgUrl = `https://lh3.googleusercontent.com/d/${file.getId()}`;
  } catch(e) {}

  // 2. Faz upload redundante para CDN público (ImgBB) garantindo renderização inline no Google Chat
  try {
    const cleanBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;
    const options = {
      method: "post",
      payload: {
        key: "d3248ff2f7166dd6622839b83b38c227",
        image: cleanBase64
      },
      muteHttpExceptions: true
    };
    const resp = UrlFetchApp.fetch("https://api.imgbb.com/1/upload", options);
    const json = JSON.parse(resp.getContentText());
    if (json && json.data && (json.data.display_url || json.data.url)) {
      directImgUrl = json.data.display_url || json.data.url;
    }
  } catch(e) {}

  if (!directImgUrl) directImgUrl = fileUrl;

  return { fileUrl: fileUrl, directImgUrl: directImgUrl };
}

function criarNovaOcorrencia(data) {
  const sheet = getTargetSheet();
  const idOcorrencia = data.id || ("OC-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000));
  const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

  const rawPhoto = (data.fotos && data.fotos.length > 0) ? data.fotos[0] : (data.fotoBase64 || "");
  const photoResult = salvarImagemNoDriveECDN(rawPhoto, "PROBLEMA", idOcorrencia);
  const fotoUrl = photoResult.fileUrl || rawPhoto;

  if (sheet) {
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
      "", // Data Conclusao
      data.observacao || ""
    ]);
  }

  dispararNotificacoes(idOcorrencia, data, photoResult, "ABERTURA");

  return ContentService.createTextOutput(JSON.stringify({
    status: "success",
    id: idOcorrencia,
    fotoUrl: fotoUrl,
    directImgUrl: photoResult.directImgUrl
  })).setMimeType(ContentService.MimeType.JSON);
}

function atualizarOcorrencia(data) {
  const sheet = getTargetSheet();
  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Planilha não encontrada" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) {
      rowIndex = i + 1;
      break;
    }
  }

  if (rowIndex === -1) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "ID não encontrado" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (data.status === "Em Atendimento") {
    sheet.getRange(rowIndex, 10).setValue("Em Atendimento");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
  } else if (data.status === "Resolvido") {
    const photoResult = salvarImagemNoDriveECDN(data.fotoResolucaoBase64, "RESOLVIDO", data.id);
    const fotoResUrl = photoResult.fileUrl;
    const dataConclusao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

    sheet.getRange(rowIndex, 10).setValue("Resolvido");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
    sheet.getRange(rowIndex, 12).setValue(fotoResUrl);
    sheet.getRange(rowIndex, 13).setValue(dataConclusao);
    sheet.getRange(rowIndex, 14).setValue(data.observacoesTecnicas || "Atendimento finalizado");

    dispararNotificacoes(data.id, data, photoResult, "RESOLUCAO");
  }

  return ContentService.createTextOutput(JSON.stringify({ status: "success" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function excluirOcorrencia(data) {
  const sheet = getTargetSheet();
  if (!sheet) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "Planilha não encontrada" }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const values = sheet.getDataRange().getValues();

  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) {
      sheet.deleteRow(i + 1);
      return ContentService.createTextOutput(JSON.stringify({ status: "success", message: "Removido com sucesso" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ status: "error", message: "ID não encontrado" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispararNotificacoes(id, data, photoResult, tipoEvento) {
  const mapsUrl = `https://www.google.com/maps?q=${data.latitude},${data.longitude}`;
  const driveFolderUrl = "https://drive.google.com/drive/folders/1hbhx8Xq_HnZ3CVPf873qR6eqIhN84Ztf";

  const fileUrl = typeof photoResult === "object" ? photoResult.fileUrl : photoResult;
  const directImgUrl = typeof photoResult === "object" ? (photoResult.directImgUrl || photoResult.fileUrl) : photoResult;

  if (tipoEvento === "ABERTURA") {
    if (CONFIG.GOOGLE_CHAT_WEBHOOK_URL && CONFIG.GOOGLE_CHAT_WEBHOOK_URL.startsWith("http")) {
      try {
        const widgets = [
          { decoratedText: { topLabel: "Ativo / Defeito", text: `<b>${data.tipoAtivo}</b> — ${data.problema}` } },
          { decoratedText: { topLabel: "Endereço / Local", text: data.endereco || "Ver coordenadas" } },
          { decoratedText: { topLabel: "Solicitante", text: data.usuario } }
        ];

        // RENDERIZA A FOTO DIRETA INLINE DENTRO DO CARD DO GOOGLE CHAT
        if (directImgUrl && directImgUrl.startsWith("http")) {
          widgets.push({
            image: {
              imageUrl: directImgUrl,
              altText: "Evidência da Ocorrência"
            }
          });
        }

        const buttons = [
          { text: "📍 Abrir no Google Maps", onClick: { openLink: { url: mapsUrl } } }
        ];

        if (fileUrl && fileUrl.startsWith("http")) {
          buttons.push({ text: "📷 Ver Foto no Google Drive", onClick: { openLink: { url: fileUrl } } });
        } else {
          buttons.push({ text: "📁 Pasta Google Drive", onClick: { openLink: { url: driveFolderUrl } } });
        }

        widgets.push({ buttonList: { buttons: buttons } });

        const gChatPayload = {
          cardsV2: [{
            cardId: id,
            card: {
              header: {
                title: `🚨 ELETROMIDIA OCORRÊNCIAS [${id}]`,
                subtitle: `${data.tipoAtivo} • ${data.usuario}`,
                imageUrl: "https://www.eletromidia.com.br/icons/favicon.png",
                imageType: "CIRCLE"
              },
              sections: [{ widgets: widgets }]
            }
          }]
        };

        UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json; charset=UTF-8",
          payload: JSON.stringify(gChatPayload)
        });
      } catch(e) {}
    }
  } else if (tipoEvento === "RESOLUCAO") {
    if (CONFIG.GOOGLE_CHAT_WEBHOOK_URL && CONFIG.GOOGLE_CHAT_WEBHOOK_URL.startsWith("http")) {
      try {
        const widgets = [
          { decoratedText: { topLabel: "Técnico Responsável", text: `<b>${data.tecnico}</b>` } },
          { decoratedText: { topLabel: "Observação Técnica", text: data.observacoesTecnicas || "Finalizado com sucesso" } }
        ];

        if (directImgUrl && directImgUrl.startsWith("http")) {
          widgets.push({
            image: {
              imageUrl: directImgUrl,
              altText: "Foto da Solução"
            }
          });
        }

        const buttons = [];
        if (fileUrl && fileUrl.startsWith("http")) {
          buttons.push({ text: "📷 Ver Foto da Solução no Drive", onClick: { openLink: { url: fileUrl } } });
        } else {
          buttons.push({ text: "📁 Pasta Google Drive", onClick: { openLink: { url: driveFolderUrl } } });
        }

        widgets.push({ buttonList: { buttons: buttons } });

        const gChatResolved = {
          cardsV2: [{
            cardId: id + "_resolved",
            card: {
              header: {
                title: `✅ ELETROMIDIA [${id}] RESOLVIDO`,
                subtitle: `Técnico: ${data.tecnico}`,
                imageUrl: "https://www.eletromidia.com.br/icons/favicon.png",
                imageType: "CIRCLE"
              },
              sections: [{ widgets: widgets }]
            }
          }]
        };

        UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
          method: "post",
          contentType: "application/json; charset=UTF-8",
          payload: JSON.stringify(gChatResolved)
        });
      } catch(e) {}
    }
  }
}

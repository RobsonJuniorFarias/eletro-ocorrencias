/**
 * Backend Google Apps Script para Gestão de Ocorrências Eletromidia
 * Arquitetura Google Forms + Google Chat: Salva a foto no Google Drive com URL própria,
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
  } catch(e) {
    Logger.log("Erro ao obter planilha: " + e);
  }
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
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch(err) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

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

  // 1. Salva a foto na pasta do Google Drive
  try {
    let folder;
    try {
      folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
    } catch(errDrive) {
      folder = DriveApp.getRootFolder();
    }

    const cleanBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;
    const decoded = Utilities.base64Decode(cleanBase64);
    const fileName = `${prefixo}_${idOcorrencia}_${new Date().getTime()}.jpg`;
    const file = folder.createFile(Utilities.newBlob(decoded, "image/jpeg", fileName));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    fileUrl = `https://drive.google.com/file/d/${file.getId()}/view`;
    directImgUrl = `https://drive.google.com/thumbnail?sz=w1000&id=${file.getId()}`;
  } catch(e) {
    Logger.log("Erro ao salvar foto no Google Drive: " + e);
  }

  // 2. Tenta upload para ImgBB para URL direta de imagem (i.ibb.co)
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
    if (resp.getResponseCode() === 200) {
      const json = JSON.parse(resp.getContentText());
      if (json && json.data && json.data.url) {
        directImgUrl = json.data.url;
      }
    }
  } catch(e) {
    Logger.log("ImgBB fallback ignorado: " + e);
  }

  // Garantir que nunca retorne base64 bruto
  if (fileUrl.startsWith("data:")) fileUrl = "";
  if (directImgUrl.startsWith("data:")) directImgUrl = "";

  if (!directImgUrl) directImgUrl = fileUrl;

  return { fileUrl: fileUrl, directImgUrl: directImgUrl };
}

function criarNovaOcorrencia(data) {
  const sheet = getTargetSheet();
  const idOcorrencia = data.id || ("OC-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000));
  const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

  const rawPhoto = (data.fotos && data.fotos.length > 0) ? data.fotos[0] : (data.fotoBase64 || "");
  const photoResult = salvarImagemNoDriveECDN(rawPhoto, "PROBLEMA", idOcorrencia);
  const fotoUrl = photoResult.fileUrl || "";

  if (sheet) {
    try {
      sheet.appendRow([
        idOcorrencia,
        dataCriacao,
        data.usuario || "",
        data.tipoAtivo || "",
        data.problema || "",
        data.endereco || "Endereço não disponível",
        data.latitude || 0,
        data.longitude || 0,
        fotoUrl,
        "Aberto",
        "", // Técnico
        "", // Foto Resolução
        "", // Data Conclusao
        data.observacao || ""
      ]);
    } catch(eSheet) {
      Logger.log("Erro ao inserir linha na planilha: " + eSheet);
    }
  }

  // Notificar Google Chat em background sem travar o retorno
  try {
    dispararNotificacoes(idOcorrencia, data, photoResult, "ABERTURA");
  } catch(eNotify) {
    Logger.log("Erro ao disparar notificação Google Chat: " + eNotify);
  }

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

  let photoResult = { fileUrl: "", directImgUrl: "" };

  if (data.status === "Em Atendimento") {
    sheet.getRange(rowIndex, 10).setValue("Em Atendimento");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
  } else if (data.status === "Resolvido") {
    photoResult = salvarImagemNoDriveECDN(data.fotoResolucaoBase64, "RESOLVIDO", data.id);
    const fotoResUrl = photoResult.fileUrl;
    const dataConclusao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

    sheet.getRange(rowIndex, 10).setValue("Resolvido");
    sheet.getRange(rowIndex, 11).setValue(data.tecnico);
    sheet.getRange(rowIndex, 12).setValue(fotoResUrl);
    sheet.getRange(rowIndex, 13).setValue(dataConclusao);
    sheet.getRange(rowIndex, 14).setValue(data.observacoesTecnicas || "Atendimento finalizado");

    try {
      dispararNotificacoes(data.id, data, photoResult, "RESOLUCAO");
    } catch(eNotify) {
      Logger.log("Erro ao notificar resolução: " + eNotify);
    }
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
  if (!CONFIG.GOOGLE_CHAT_WEBHOOK_URL || !CONFIG.GOOGLE_CHAT_WEBHOOK_URL.startsWith("http")) return;

  const mapsUrl = `https://www.google.com/maps?q=${data.latitude},${data.longitude}`;
  const driveFolderUrl = `https://drive.google.com/drive/folders/${CONFIG.DRIVE_FOLDER_ID}`;

  const fileUrl = typeof photoResult === "object" ? photoResult.fileUrl : photoResult;
  const directImgUrl = typeof photoResult === "object" ? (photoResult.directImgUrl || photoResult.fileUrl) : photoResult;

  if (tipoEvento === "ABERTURA") {
    try {
      const widgets = [
        { decoratedText: { topLabel: "Ativo / Defeito", text: `<b>${data.tipoAtivo || 'N/A'}</b> — ${data.problema || 'N/A'}` } },
        { decoratedText: { topLabel: "Endereço / Local", text: data.endereco || "Ver localização no mapa" } },
        { decoratedText: { topLabel: "Solicitante", text: data.usuario || "Colaborador" } }
      ];

      if (data.observacao) {
        widgets.push({ decoratedText: { topLabel: "Observações", text: data.observacao } });
      }

      // RENDERIZA A FOTO DIRETA INLINE DENTRO DO CARD DO GOOGLE CHAT
      if (directImgUrl && directImgUrl.startsWith("http") && !directImgUrl.startsWith("data:")) {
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

      if (fileUrl && fileUrl.startsWith("http") && !fileUrl.startsWith("data:")) {
        buttons.push({ text: "📷 Ver Foto no Drive", onClick: { openLink: { url: fileUrl } } });
      } else {
        buttons.push({ text: "📁 Pasta Google Drive", onClick: { openLink: { url: driveFolderUrl } } });
      }

      widgets.push({ buttonList: { buttons: buttons } });

      const gChatPayload = {
        text: `🚨 *Ocorrência Registrada [${id}]*\n🏢 *Ativo:* ${data.tipoAtivo}\n📋 *Problema:* ${data.problema}\n👤 *Solicitante:* ${data.usuario}\n📍 *Local:* ${data.endereco || 'Ver no mapa'}\n📍 *Google Maps:* ${mapsUrl}\n📁 *Pasta Drive:* ${driveFolderUrl}` + (fileUrl ? `\n📷 *Foto:* ${fileUrl}` : ''),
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
        contentType: "application/json; charset=utf-8",
        payload: JSON.stringify(gChatPayload),
        muteHttpExceptions: true
      });
    } catch (err) {
      Logger.log("Erro ao enviar webhook abertura no Google Chat: " + err);
    }
  } else if (tipoEvento === "RESOLUCAO") {
    try {
      const widgets = [
        { decoratedText: { topLabel: "Técnico Responsável", text: `<b>${data.tecnico}</b>` } },
        { decoratedText: { topLabel: "Observações da Manutenção", text: data.observacoesTecnicas || "Atendimento finalizado com sucesso." } }
      ];

      if (directImgUrl && directImgUrl.startsWith("http") && !directImgUrl.startsWith("data:")) {
        widgets.push({
          image: {
            imageUrl: directImgUrl,
            altText: "Foto da Solução"
          }
        });
      }

      const buttons = [];
      if (fileUrl && fileUrl.startsWith("http") && !fileUrl.startsWith("data:")) {
        buttons.push({ text: "📷 Ver Foto da Solução", onClick: { openLink: { url: fileUrl } } });
      }
      buttons.push({ text: "📁 Pasta Google Drive", onClick: { openLink: { url: driveFolderUrl } } });

      widgets.push({ buttonList: { buttons: buttons } });

      const gChatResolved = {
        text: `✅ *Ocorrência Concluída [${id}]*\n👔 *Técnico:* ${data.tecnico}\n📋 *Notas:* ${data.observacoesTecnicas || "Finalizado"}` + (fileUrl ? `\n📷 *Foto Solução:* ${fileUrl}` : ''),
        cardsV2: [{
          cardId: id + "_resolved",
          card: {
            header: {
              title: `✅ OCORRÊNCIA CONCLUÍDA [${id}]`,
              subtitle: `Resolvido por ${data.tecnico}`,
              imageUrl: "https://www.eletromidia.com.br/icons/favicon.png",
              imageType: "CIRCLE"
            },
            sections: [{ widgets: widgets }]
          }
        }]
      };

      UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
        method: "post",
        contentType: "application/json; charset=utf-8",
        payload: JSON.stringify(gChatResolved),
        muteHttpExceptions: true
      });
    } catch (err) {
      Logger.log("Erro ao enviar webhook resolução no Google Chat: " + err);
    }
  }
}

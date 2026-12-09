/**
 * Backend Google Apps Script para Gestão de Ocorrências Eletromidia
 *
 * Fluxo (estilo Google Forms):
 *   1. O site envia a ocorrência com as fotos em base64.
 *   2. Cada foto é salva na pasta do Drive e compartilhada como "qualquer pessoa com o link pode ver".
 *   3. A linha é gravada na planilha com o link da foto.
 *   4. O PRÓPRIO BACKEND envia o card ao Google Chat, com a foto em pré-visualização
 *      e um botão que abre a foto direto no Drive.
 *
 * O webhook do Google Chat NÃO fica mais no código nem no site.
 * Configure em: Apps Script > Configurações do projeto > Propriedades do script
 *   GOOGLE_CHAT_WEBHOOK_URL = https://chat.googleapis.com/v1/spaces/.../messages?key=...&token=...
 */

const CONFIG = {
  SHEET_NAME: "Ocorrencias",
  DRIVE_FOLDER_ID: "1hbhx8Xq_HnZ3CVPf873qR6eqIhN84Ztf" // Pasta 'eletro-ocorrencia'
};

function getChatWebhookUrl() {
  return PropertiesService.getScriptProperties().getProperty("GOOGLE_CHAT_WEBHOOK_URL") || "";
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Obtém a aba da planilha de forma segura sem crash
function getTargetSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getSheets()[0];
  } catch (e) {}
  return null;
}

// GET: Retorna a lista de chamados
function doGet(e) {
  try {
    const sheet = getTargetSheet();
    if (!sheet) return jsonOut({ status: "error", message: "Planilha não encontrada" });

    // Com ?email=..., devolve só as ocorrências dessa pessoa (histórico em qualquer aparelho).
    const email = String((e && e.parameter && e.parameter.email) || "").trim().toLowerCase();
    let rows = sheet.getDataRange().getValues().slice(1);
    if (email) rows = rows.filter(r => String(r[2]).toLowerCase().indexOf(email) !== -1);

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
      fotos: String(r[8] || "").split(/\s+/).filter(u => /^https?:/.test(u)),
      status: r[9],
      tecnicoResponsavel: r[10],
      fotoResolucaoUrl: r[11],
      dataConclusao: r[12],
      observacoesTecnicas: r[13]
    }));

    return jsonOut({ status: "success", data: ocorrencias });
  } catch (error) {
    return jsonOut({ status: "error", message: error.toString() });
  }
}

// POST: Criação, atualização e exclusão de ocorrências
function doPost(e) {
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      try {
        payload = JSON.parse(e.postData.contents);
      } catch (err) {
        payload = e.parameter || {};
      }
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    const acao = payload.action || "CRIAR";
    if (acao === "CRIAR") return criarNovaOcorrencia(payload);
    if (acao === "ATUALIZAR_STATUS") return atualizarOcorrencia(payload);
    if (acao === "EXCLUIR") return excluirOcorrencia(payload);

    return jsonOut({ status: "error", message: "Ação desconhecida" });
  } catch (error) {
    return jsonOut({ status: "error", message: error.toString() });
  }
}

/* =========================================================================
 * FOTOS NO DRIVE
 * ========================================================================= */

/**
 * Salva uma foto base64 no Drive e devolve:
 *   viewUrl    -> abre a foto no Drive (link do botão)
 *   previewUrl -> imagem direta, usada na pré-visualização do card do Chat
 */
function salvarFotoNoDrive(base64Data, prefixo, idOcorrencia, indice) {
  if (!base64Data) return null;
  if (/^https?:\/\//.test(base64Data)) return { fileId: "", viewUrl: base64Data, previewUrl: base64Data };

  const match = base64Data.match(/^data:(image\/[\w.+-]+);base64,/);
  const mimeType = match ? match[1] : "image/jpeg";
  const ext = mimeType.split("/")[1].replace("jpeg", "jpg");
  const cleanBase64 = base64Data.includes(",") ? base64Data.split(",")[1] : base64Data;

  const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
  const fileName = `${prefixo}_${idOcorrencia}_${indice + 1}_${new Date().getTime()}.${ext}`;
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(cleanBase64), mimeType, fileName));

  // Link público: necessário para o Chat baixar a imagem e mostrar a pré-visualização no card.
  // Se o Workspace bloquear, cai para "qualquer pessoa da organização com o link".
  let publico = false;
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    publico = true;
  } catch (e) {
    try {
      file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e2) {
      console.warn("Não foi possível compartilhar a foto (vale o compartilhamento da pasta): " + e2);
    }
  }

  const id = file.getId();
  return {
    fileId: id,
    publico: publico,
    viewUrl: `https://drive.google.com/file/d/${id}/view`,
    previewUrl: `https://lh3.googleusercontent.com/d/${id}=w1000`
  };
}

function salvarFotosNoDrive(lista, prefixo, idOcorrencia) {
  const resultado = [];
  (lista || []).forEach((foto, i) => {
    try {
      const r = salvarFotoNoDrive(foto, prefixo, idOcorrencia, i);
      if (r) resultado.push(r);
    } catch (e) {
      console.error(`Erro ao salvar foto ${i + 1} da ${idOcorrencia}: ${e}`);
    }
  });
  return resultado;
}

/* =========================================================================
 * GOOGLE CHAT
 * ========================================================================= */

function escapeHtml(s) {
  return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function enviarCardChat(tipo, oc, fotos) {
  const webhook = getChatWebhookUrl();
  if (!webhook) {
    console.warn("GOOGLE_CHAT_WEBHOOK_URL não configurado nas Propriedades do script.");
    return;
  }

  const mapsUrl = (oc.latitude && oc.longitude) ? `https://www.google.com/maps?q=${oc.latitude},${oc.longitude}` : "";

  let titulo, widgets;

  if (tipo === "NOVA") {
    titulo = `🚨 Ocorrência Registrada [${oc.id}]`;
    widgets = [
      { decoratedText: { topLabel: "Ativo", text: `<b>${escapeHtml(oc.tipoAtivo)}</b>` } },
      { decoratedText: { topLabel: "Problema", text: escapeHtml(oc.problema), wrapText: true } },
      { decoratedText: { topLabel: "Solicitante", text: escapeHtml(oc.usuario), wrapText: true } },
      { decoratedText: { topLabel: "Local", text: escapeHtml(oc.endereco), wrapText: true } }
    ];
    if (oc.observacao) {
      widgets.push({ decoratedText: { topLabel: "Observação", text: escapeHtml(oc.observacao), wrapText: true } });
    }
  } else if (tipo === "ASSUMIDA") {
    titulo = `⚡ Ocorrência Assumida [${oc.id}]`;
    widgets = [
      { decoratedText: { topLabel: "Técnico", text: `<b>${escapeHtml(oc.tecnico)}</b>`, wrapText: true } }
    ];
  } else {
    titulo = `✅ Ocorrência Resolvida [${oc.id}]`;
    widgets = [
      { decoratedText: { topLabel: "Técnico", text: `<b>${escapeHtml(oc.tecnico)}</b>`, wrapText: true } },
      { decoratedText: { topLabel: "Observação técnica", text: escapeHtml(oc.observacoesTecnicas || "Atendimento finalizado"), wrapText: true } }
    ];
  }

  // Pré-visualização das fotos: clicar na imagem abre a foto no Drive
  const botoes = [];
  (fotos || []).forEach((f, i) => {
    botoes.push({ text: fotos.length > 1 ? `🖼️ Foto ${i + 1}` : "🖼️ Abrir foto", onClick: { openLink: { url: f.viewUrl } } });
  });
  if (mapsUrl) botoes.push({ text: "📍 Google Maps", onClick: { openLink: { url: mapsUrl } } });
  widgets.push({ buttonList: { buttons: botoes } });

  const payload = {
    // O link de cada foto no texto faz o Chat gerar a pré-visualização do arquivo do Drive
    // (respeita o compartilhamento do Drive: só aparece para quem tem acesso à foto).
    text: `*${titulo}*` + (fotos || []).map((f, i) => `\n🖼️ Foto${fotos.length > 1 ? " " + (i + 1) : ""}: ${f.viewUrl}`).join(""),
    cardsV2: [{
      cardId: `${oc.id}_${tipo}`,
      card: {
        // Sem cabeçalho: o título já vai no texto da mensagem, logo acima da foto.
        sections: [{ widgets: widgets }]
      }
    }]
  };

  const resp = UrlFetchApp.fetch(webhook, {
    method: "post",
    contentType: "application/json; charset=UTF-8",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  if (resp.getResponseCode() >= 300) {
    console.error(`Google Chat respondeu ${resp.getResponseCode()}: ${resp.getContentText()}`);
    // Se o card com imagem for rejeitado, manda pelo menos o texto com o link da foto.
    UrlFetchApp.fetch(webhook, {
      method: "post",
      contentType: "application/json; charset=UTF-8",
      payload: JSON.stringify({ text: payload.text }),
      muteHttpExceptions: true
    });
  }
}

/* =========================================================================
 * AÇÕES
 * ========================================================================= */

function criarNovaOcorrencia(data) {
  const sheet = getTargetSheet();
  const idOcorrencia = data.id || ("OC-" + new Date().getFullYear() + "-" + Utilities.getUuid().slice(0, 8).toUpperCase());
  const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

  const listaFotos = (data.fotos && data.fotos.length) ? data.fotos : (data.fotoBase64 ? [data.fotoBase64] : []);
  const fotos = salvarFotosNoDrive(listaFotos, "PROBLEMA", idOcorrencia);
  const fotoUrls = fotos.map(f => f.viewUrl).join("\n");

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
      fotoUrls,
      "Aberto",
      "", // Técnico
      "", // Foto Resolução
      "", // Data Conclusao
      data.observacao || ""
    ]);
  }

  try {
    enviarCardChat("NOVA", Object.assign({}, data, { id: idOcorrencia }), fotos);
  } catch (e) {
    console.error("Falha ao notificar o Google Chat: " + e);
  }

  return jsonOut({ status: "success", id: idOcorrencia, fotoUrl: fotos.length ? fotos[0].viewUrl : "" });
}

function atualizarOcorrencia(data) {
  const sheet = getTargetSheet();
  if (!sheet) return jsonOut({ status: "error", message: "Planilha não encontrada" });

  const values = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) { rowIndex = i + 1; break; }
  }
  if (rowIndex === -1) return jsonOut({ status: "error", message: "ID não encontrado" });

  if (data.status === "Em Atendimento") {
    sheet.getRange(rowIndex, 10, 1, 2).setValues([["Em Atendimento", data.tecnico]]);
    try { enviarCardChat("ASSUMIDA", data, []); } catch (e) { console.error(e); }
  } else if (data.status === "Resolvido") {
    const fotos = salvarFotosNoDrive([data.fotoResolucaoBase64], "RESOLVIDO", data.id);
    const dataConclusao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

    sheet.getRange(rowIndex, 10, 1, 5).setValues([[
      "Resolvido",
      data.tecnico,
      fotos.length ? fotos[0].viewUrl : "",
      dataConclusao,
      data.observacoesTecnicas || "Atendimento finalizado"
    ]]);
    try { enviarCardChat("RESOLVIDA", data, fotos); } catch (e) { console.error(e); }
  }

  return jsonOut({ status: "success" });
}

function excluirOcorrencia(data) {
  const sheet = getTargetSheet();
  if (!sheet) return jsonOut({ status: "error", message: "Planilha não encontrada" });

  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (values[i][0] === data.id) {
      sheet.deleteRow(i + 1);
      return jsonOut({ status: "success", message: "Removido com sucesso" });
    }
  }
  return jsonOut({ status: "error", message: "ID não encontrado" });
}

/* =========================================================================
 * TESTE MANUAL: selecione esta função no editor do Apps Script e clique em "Executar".
 * Envia uma ocorrência de teste com uma imagem pequena para o Chat.
 * ========================================================================= */
function testarEnvioChat() {
  // PNG 1x1 laranja
  const png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/5+hHgAHggJ/PchI7wAAAABJRU5ErkJggg==";
  const out = criarNovaOcorrencia({
    id: "OC-TESTE-" + new Date().getTime(),
    usuario: "Teste Automático",
    tipoAtivo: "MUB Digital",
    problema: "Teste de envio de foto",
    endereco: "Av. Paulista, 1000 - São Paulo",
    latitude: -23.561414,
    longitude: -46.655881,
    fotos: [png],
    observacao: "Pode apagar esta linha."
  });
  console.log(out.getContent());
}

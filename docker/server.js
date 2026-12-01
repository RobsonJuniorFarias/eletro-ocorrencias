const express = require("express");
const cors = require("cors");
const Database = require("better-sqlite3");
const path = require("path");
const fs = require("fs");

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: "50mb" }));
app.use(express.urlencoded({ limit: "50mb", extended: true }));

// Servir os arquivos estáticos do PWA (index.html, manifest.json, sw.js)
const publicDir = path.join(__dirname, "..");
app.use(express.static(publicDir));

// Garantir pasta data/
const dataDir = path.join(__dirname, "data");
if (!fs.existsSync(dataDir)) {
  fs.mkdirSync(dataDir, { recursive: true });
}

// Inicializa banco de dados SQLite persistente
const dbPath = path.join(dataDir, "ocorrencias.db");
const db = new Database(dbPath);

// Cria tabela de Ocorrências se não existir
db.exec(`
  CREATE TABLE IF NOT EXISTS ocorrencias (
    id TEXT PRIMARY KEY,
    dataCriacao TEXT,
    usuario TEXT,
    tipoAtivo TEXT,
    problema TEXT,
    endereco TEXT,
    latitude REAL,
    longitude REAL,
    fotoProblemaUrl TEXT,
    fotosJson TEXT,
    status TEXT,
    tecnicoResponsavel TEXT,
    fotoResolucaoUrl TEXT,
    dataConclusao TEXT,
    observacoesTecnicas TEXT
  )
`);

// Domínios autorizados
const ALLOWED_DOMAINS = ["aqui.globo", "eletromidia.com.br", "4yousee.com.br", "redeeletromidia.com.br"];

function validateDomain(email) {
  if (!email) return true; // Permite flexibilidade em ambiente de vídeo/demo
  const domain = email.split("@")[1];
  return ALLOWED_DOMAINS.includes(domain ? domain.toLowerCase() : "");
}

// Helper para formatar linhas do banco
function formatRow(row) {
  let fotos = [];
  try {
    if (row.fotosJson) fotos = JSON.parse(row.fotosJson);
  } catch (e) {}
  if (fotos.length === 0 && row.fotoProblemaUrl) fotos = [row.fotoProblemaUrl];

  return {
    ...row,
    fotos: fotos
  };
}

// ROUTER COMPATÍVEL COM GOOGLE APPS SCRIPT (?action=...) E REST API NATIVA
app.all("/api/ocorrencias", (req, res) => {
  const action = req.query.action || req.body.action || (req.method === "GET" ? "listarOcorrencias" : "CRIAR");

  if (action === "listarOcorrencias") {
    try {
      const rows = db.prepare("SELECT * FROM ocorrencias ORDER BY rowid DESC").all();
      const data = rows.map(formatRow);
      return res.json({ status: "success", data });
    } catch (err) {
      return res.status(500).json({ status: "error", message: err.message });
    }
  }

  if (action === "CRIAR" || req.method === "POST") {
    try {
      const { usuario, tipoAtivo, problema, endereco, latitude, longitude, fotos, fotoBase64, observacao } = req.body;

      const id = "OC-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000);
      const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

      const photoList = Array.isArray(fotos) && fotos.length > 0 ? fotos : (fotoBase64 ? [fotoBase64] : []);
      const primaryPhoto = photoList[0] || "";
      const fotosJsonStr = JSON.stringify(photoList);

      const stmt = db.prepare(`
        INSERT INTO ocorrencias (id, dataCriacao, usuario, tipoAtivo, problema, endereco, latitude, longitude, fotoProblemaUrl, fotosJson, status, observacoesTecnicas)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Aberto', ?)
      `);

      stmt.run(id, dataCriacao, usuario || "Anônimo", tipoAtivo, problema, endereco, latitude || 0, longitude || 0, primaryPhoto, fotosJsonStr, observacao || "");

      return res.json({ status: "success", id, message: "Ocorrência registrada com sucesso no Docker!" });
    } catch (err) {
      return res.status(500).json({ status: "error", message: err.message });
    }
  }

  if (action === "ATUALIZAR_STATUS") {
    try {
      const { id, status, tecnico, fotoResolucaoBase64, observacoesTecnicas } = req.body;

      if (status === "Em Atendimento") {
        const stmt = db.prepare("UPDATE ocorrencias SET status = ?, tecnicoResponsavel = ? WHERE id = ?");
        stmt.run(status, tecnico, id);
      } else if (status === "Resolvido") {
        const dataConclusao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });
        const stmt = db.prepare(`
          UPDATE ocorrencias 
          SET status = ?, tecnicoResponsavel = ?, fotoResolucaoUrl = ?, dataConclusao = ?, observacoesTecnicas = ? 
          WHERE id = ?
        `);
        stmt.run(status, tecnico, fotoResolucaoBase64 || "", dataConclusao, observacoesTecnicas || "Finalizado", id);
      }

      return res.json({ status: "success", message: `Ocorrência ${id} atualizada para ${status}` });
    } catch (err) {
      return res.status(500).json({ status: "error", message: err.message });
    }
  }

  if (action === "EXCLUIR") {
    try {
      const { id } = req.body;
      const stmt = db.prepare("DELETE FROM ocorrencias WHERE id = ?");
      stmt.run(id);
      return res.json({ status: "success", message: `Solicitação ${id} removida com sucesso.` });
    } catch (err) {
      return res.status(500).json({ status: "error", message: err.message });
    }
  }

  return res.status(400).json({ status: "error", message: "Ação não reconhecida." });
});

// Health check
app.get("/health", (req, res) => res.json({ status: "ok", service: "Eletromidia Operations Docker Backend" }));

// Fallback index.html para SPA
app.get("*", (req, res) => {
  res.sendFile(path.join(publicDir, "index.html"));
});

app.listen(PORT, () => {
  console.log(`🚀 Eletromidia Backend Docker rodando em http://localhost:${PORT}`);
});

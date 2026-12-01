const express = require("express");
const cors = require("cors");
const Database = require("better-sqlite3");
const path = require("path");

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: "50mb" }));

// Inicializa banco de dados SQLite persistente no container
const dbPath = path.join(__dirname, "data", "ocorrencias.db");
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
    status TEXT,
    tecnicoResponsavel TEXT,
    fotoResolucaoUrl TEXT,
    dataConclusao TEXT,
    observacoesTecnicas TEXT
  )
`);

// Domínios autorizados
const ALLOWED_DOMAINS = ["aqui.globo", "eletromidia.com.br", "4yousse.com.br", "redeeletromidia.com.br"];

// Middleware de Validação de E-mail
function validateDomain(email) {
  if (!email) return false;
  const domain = email.split("@")[1];
  return ALLOWED_DOMAINS.includes(domain ? domain.toLowerCase() : "");
}

// GET: Listar ocorrências
app.get("/api/ocorrencias", (req, res) => {
  try {
    const rows = db.prepare("SELECT * FROM ocorrencias ORDER BY rowid DESC").all();
    res.json({ status: "success", data: rows });
  } catch (err) {
    res.status(500).json({ status: "error", message: err.message });
  }
});

// POST: Criar nova ocorrência
app.post("/api/ocorrencias", (req, res) => {
  try {
    const { usuario, tipoAtivo, problema, endereco, latitude, longitude, fotoBase64, observacao } = req.body;

    const emailMatch = usuario ? usuario.match(/\(([^)]+)\)/) : null;
    const email = emailMatch ? emailMatch[1] : usuario;

    if (!validateDomain(email)) {
      return res.status(403).json({ status: "error", message: "E-mail não pertence a um domínio corporativo autorizado." });
    }

    const id = "OC-" + new Date().getFullYear() + "-" + Math.floor(1000 + Math.random() * 9000);
    const dataCriacao = new Date().toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo" });

    const stmt = db.prepare(`
      INSERT INTO ocorrencias (id, dataCriacao, usuario, tipoAtivo, problema, endereco, latitude, longitude, fotoProblemaUrl, status, observacoesTecnicas)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Aberto', ?)
    `);

    stmt.run(id, dataCriacao, usuario, tipoAtivo, problema, endereco, latitude, longitude, fotoBase64 || "", observacao || "");

    res.json({ status: "success", id, message: "Ocorrência registrada com sucesso!" });
  } catch (err) {
    res.status(500).json({ status: "error", message: err.message });
  }
});

// PATCH / POST: Atualizar status (Assumir ou Resolver)
app.post("/api/ocorrencias/atualizar", (req, res) => {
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

    res.json({ status: "success", message: `Ocorrência ${id} atualizada para ${status}` });
  } catch (err) {
    res.status(500).json({ status: "error", message: err.message });
  }
});

// Health check
app.get("/health", (req, res) => res.json({ status: "ok", service: "Eletromidia Operations Docker Backend" }));

app.listen(PORT, () => {
  console.log(`🚀 Eletromidia Backend Docker rodando na porta ${PORT}`);
});

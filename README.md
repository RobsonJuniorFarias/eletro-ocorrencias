# Sistema de Ocorrências Eletromidia (PWA & Web App Operacional)

Aplicação Web Operacional Mobile-First (PWA) desenvolvida para a operação de campo da **Eletromidia**. Possui dois perfis integrados: **Modo Reportador (Abertura Ágil)** e **Modo Técnico de Campo (Fila & Atendimento)**.

---

## 🛠️ Tecnologias Utilizadas
- **Frontend**: HTML5, Tailwind CSS (CDN), Lucide Icons, JavaScript Moderno ES6+.
- **PWA**: Web App Manifest (`manifest.json`) e Service Worker (`sw.js`).
- **APIs Nativas & Públicas**:
  - `navigator.geolocation` (GPS de alta precisão).
  - OpenStreetMap Nominatim API (Geocodificação Reversa de Endereço).
  - Camera Input HTML5 (`<input type="file" capture="environment">`) com compressão automática em Canvas JS.
- **Backend Serverless**: Google Apps Script (`Code.gs`) integrado ao Google Sheets, Google Drive, Slack Webhooks e Google Chat Cards.

---

## 📁 Estrutura do Projeto (`eletro-ocorrencias`)

```
eletro-ocorrencias/
├── index.html        # Aplicação Web PWA completa (Reportador + Técnico)
├── manifest.json     # PWA Manifest para instalação no celular
├── sw.js             # Service Worker para cache e uso offline
├── Code.gs           # Backend Google Apps Script
└── README.md         # Guia de implantação e uso
```

---

## 🚀 Passo a Passo de Implantação

### 1. Criar Repositório Privado no GitHub e Subir o Código

No terminal da pasta `eletro-ocorrencias`:

```bash
cd c:\Users\robson.junior\Documents\twtodos\eletro-ocorrencias

# Inicializar o repositório Git
git init
git add .
git commit -m "feat: versão inicial do Sistema de Ocorrências Eletromidia PWA"

# Renomear branch principal para main
git branch -M main

# Criar um repositório PRIVADO no GitHub com o nome "eletro-ocorrencias"
# Adicionar o remoto e fazer push:
git remote add origin https://github.com/SEU_USUARIO/eletro-ocorrencias.git
git push -u origin main
```

---

### 2. Publicar Gratuitamente no Cloudflare Pages

1. Acesse o painel do [Cloudflare Dashboard](https://dash.cloudflare.com/) e vá em **Workers & Pages**.
2. Clique em **Create Application** > **Pages** > **Connect to Git**.
3. Selecione a sua conta do GitHub e escolha o repositório privado **`eletro-ocorrencias`**.
4. Defina as configurações de build:
   - **Framework preset**: `None` / `Static HTML`
   - **Build command**: *(deixar em branco)*
   - **Build output directory**: `/` *(raiz do projeto)*
5. Clique em **Save and Deploy**.
6. Pronto! Em segundos você receberá uma URL pública HTTPS segura (ex: `https://eletro-ocorrencias.pages.dev`).

---

### 3. Configurar a Planilha Google e o Google Apps Script Backend

1. Crie uma nova **Planilha Google** no seu Google Drive corporativo.
2. Renomeie a primeira aba para `Ocorrencias`.
3. Adicione os seguintes cabeçalhos na **Linha 1**:
   - `A`: `ID_Ocorrencia`
   - `B`: `Data_Hora_Criacao`
   - `C`: `Reportado_Por`
   - `D`: `Tipo_Ativo`
   - `E`: `Problema`
   - `F`: `Endereco`
   - `G`: `Latitude`
   - `H`: `Longitude`
   - `I`: `Foto_Problema_URL`
   - `J`: `Status`
   - `K`: `Tecnico_Responsavel`
   - `L`: `Foto_Resolucao_URL`
   - `M`: `Data_Hora_Conclusao`
   - `N`: `Observacoes_Tecnicas`

4. Vá em **Extensões** > **Apps Script**.
5. Substitua todo o conteúdo pelo código do arquivo **`Code.gs`**.
6. Edite a constante `CONFIG` no início do `Code.gs` adicionando o ID da pasta do Drive para fotos e os Webhooks do Slack/Google Chat (se houver).
7. Clique em **Implantar** > **Nova Implantação**:
   - **Tipo**: *App da Web*
   - **Executar como**: *Eu*
   - **Quem tem acesso**: *Qualquer pessoa* (Qualquer pessoa, até mesmo anônima).
8. Copie a **URL do App da Web** gerada (ex: `https://script.google.com/macros/s/.../exec`).
9. No arquivo `index.html`, substitua a linha:
   ```javascript
   const BACKEND_API_URL = "SUA_URL_GOOGLE_APPS_SCRIPT";
   ```
   pela URL copiada.
10. Faça um `git commit` e `git push`. O Cloudflare Pages atualizará seu app automaticamente!

---

## 📱 Como Utilizar no Celular (Modo PWA)

1. Abra a URL do Cloudflare Pages no Chrome (Android) ou Safari (iOS).
2. Toque em **Compartilhar** / **Menu do Navegador** e selecione **"Adicionar à Tela Inicial"**.
3. O ícone do **EletroOps** aparecerá como um aplicativo nativo na tela do dispositivo.

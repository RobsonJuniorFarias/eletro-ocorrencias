FROM node:18-alpine

# Instalar dependências de build para better-sqlite3
RUN apk add --no-cache python3 make g++

WORKDIR /app

# Copiar arquivos do projeto
COPY . .

WORKDIR /app/docker
RUN npm install --production

# Garantir pasta de banco de dados SQLite persistente
RUN mkdir -p data

EXPOSE 3000

CMD ["node", "server.js"]

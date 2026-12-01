FROM node:18-alpine

# Instalar dependências para build do better-sqlite3
RUN apk add --no-allowed-untrusted --no-cache python3 make g++

WORKDIR /app

COPY package.json ./
RUN npm install --production

COPY . .

RUN mkdir -p data

EXPOSE 3000

CMD ["node", "server.js"]

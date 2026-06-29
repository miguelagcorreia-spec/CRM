# Dockerfile para rodar Node.js com Python (Openpyxl)
FROM node:20-slim

# Instalar Python 3 e dependências do sistema
RUN apt-get update && apt-get install -y python3 python3-pip python3-venv && \
    apt-get clean && rm -rf /var/lib/apt/lists/*

# Definir diretório de trabalho
WORKDIR /app

# Copiar arquivos de dependências do Node.js
COPY package*.json ./
RUN npm install --production

# Copiar o restante da aplicação
COPY . .

# Criar ambiente virtual Python e instalar dependências do Python
RUN python3 -m venv /opt/venv
ENV PATH="/opt/venv/bin:$PATH"

RUN pip3 install --no-cache-dir openpyxl

# Expor a porta que a aplicação vai rodar
EXPOSE 3000

# Rodar o servidor Node.js
CMD ["node", "server.js"]

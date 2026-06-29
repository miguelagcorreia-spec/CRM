# Dockerfile para rodar o CRM com acesso às pastas irmãs de planilhas
FROM node:20-slim

# Instalar Python 3 e dependências do sistema
RUN apt-get update && apt-get install -y python3 python3-pip python3-venv && \
    apt-get clean && rm -rf /var/lib/apt/lists/*

# Definir diretório de trabalho
WORKDIR /app

# Copiar arquivos de dependências do Node.js a partir da pasta CRM
COPY CRM/package*.json ./CRM/
RUN cd CRM && npm install --production

# Copiar todo o projeto (incluindo as planilhas Advocacia, Psicologas, etc e a pasta CRM)
COPY . .

# Criar ambiente virtual Python e instalar dependências do Python
RUN python3 -m venv /opt/venv
ENV PATH="/opt/venv/bin:$PATH"

RUN pip3 install --no-cache-dir openpyxl

# Expor a porta que a aplicação vai rodar
EXPOSE 3000

# Mudar o diretório padrão para rodar o Node.js dentro da pasta CRM
WORKDIR /app/CRM
CMD ["node", "server.js"]

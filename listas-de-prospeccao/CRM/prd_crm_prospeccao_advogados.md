# Documento de Requisitos do Produto (PRD) — CRM Prospecção Advogados

Este documento descreve os objetivos, requisitos, arquitetura técnica e as funcionalidades do **CRM Prospecção Advogados**, uma ferramenta interativa desenvolvida para gerenciar, prospectar e acompanhar leads de escritórios de advocacia diretamente integrados com uma planilha Excel de controle.

---

## 1. Visão Geral do Produto
O objetivo principal do **CRM Prospecção Advogados** é substituir o controle puramente manual de planilhas Excel por uma interface de CRM moderna, rápida e visualmente atraente. 

O CRM permite que múltiplos membros de uma equipe prospectem advogados de várias cidades de forma coordenada, atualizando observações, objeções e status de contato em tempo real, mantendo os dados sincronizados automaticamente com o arquivo Excel de origem.

---

## 2. Tecnologias Utilizadas (Tech Stack)
* **Frontend**: HTML5 Semântico, Javascript Puro (Vanilla JS), CSS3 com variáveis de tema moderno (estética premium escura, efeito glassmorphism nos cards e transições fluidas), biblioteca de ícones **Lucide Icons**.
* **Backend**: **Node.js** com **Express** atuando como servidor de arquivos estáticos e API intermediária.
* **Mecanismo de Persistência & Sincronização**: Script em **Python** (`openpyxl`) que lê/escreve de forma bidirecional no arquivo Excel de origem (`planilha-50-escritorios.xlsx`).
* **Compartilhamento**: Configurado para escuta em rede local, permitindo acesso de outros dispositivos pelo IP do host (ex: `http://192.168.15.6:3000`).

---

## 3. Arquitetura e Fluxo de Dados

```mermaid
graph TD
    A[Navegador/Usuário] -->|Requisições API GET/POST| B(Servidor Node.js - server.js)
    B -->|Executa Script| C(Processo Python - sync_excel.py)
    C -->|Lê/Grava Linhas| D[Planilha Excel - planilha-50-escritorios.xlsx]
    D -->|Retorna Dados Atualizados| C
    C -->|Retorna JSON| B
    B -->|Resposta JSON| A
```

1. **Leitura**: Ao abrir a página, o frontend consome a rota `/api/prospects`, que dispara o script Python para extrair os registros do Excel e enviá-los de volta em formato JSON.
2. **Atualização**: Ao modificar o status ou observações de um lead, os dados são enviados de volta para a rota `/api/prospects` via requisição HTTP `POST`, que aciona o Python com o argumento `save`, escrevendo as alterações nas colunas correspondentes no Excel instantaneamente.

---

## 4. Funcionalidades Detalhadas

### 4.1. Painel de Estatísticas (Dashboard)
Painel superior dinâmico que exibe os principais indicadores chave de performance (KPIs) da prospecção:
* **Total de Leads**: Total de registros na planilha.
* **Prospectados**: Leads cujo status de prospecção foi marcado como feito.
* **Pendentes**: Leads que ainda não foram abordados.
* **Prioridade Alta**: Quantidade de leads marcados com prioridade máxima.
* **F-ups Pendentes**: Quantidade de leads com data de follow-up menor ou igual à data atual (hoje ou em atraso) e que ainda não foram marcados como prospectados. Este card pulsa em tom amarelo alerta quando há ações a serem tomadas.

### 4.2. Tabela de Leads e Colunas
Visualização em tabela moderna e responsiva contendo:
* **Status (Checkbox)**: Botão de alternância rápida para marcar/desmarcar lead como prospectado diretamente na tabela (salvamento automático).
* **Empresa / Escritório**: Nome do escritório acompanhado de um indicador visual de presença digital:
  * **Ícone de Globo Verde**: Indica que possui website próprio. O nome do escritório se torna um link direto para o site.
  * **Ícone de Globo Vermelho**: Sinaliza que o escritório não tem site.
* **Contato**: 
  * Link direto do WhatsApp (formata o número automaticamente para gerar a URL `wa.me` com o DDI `55`).
  * Botão de cópia rápida do telefone com 1 clique.
  * Link do Instagram corporativo do escritório (se disponível).
  * **Badge de Follow-up**: Exibição da data agendada para o próximo contato, com código de cores dinâmico (vermelho para atrasado, amarelo piscante para hoje e azul para datas futuras).
* **Cidade**: Exibição da cidade de atuação de forma clara (permitindo gerenciar e prospectar profissionais de outras regiões além de Criciúma).
* **Avaliação do Google (Google Maps)**: Nota média de estrelas e quantidade de avaliações.
* **Prioridade de Contato**: Classificação visual de prioridade (🔴 Alta, 🟡 Média, 🟢 Baixa).
* **Ações**: Botão de atalho para abrir o modal completo do CRM.

### 4.3. Filtros e Pesquisa em Tempo Real
* **Barra de Busca**: Pesquisa instantânea por nome, cidade, site ou especialidade jurídica/tipo de negócio.
* **Filtros por Seleção**:
  * Filtro por Status (Pendentes ou Prospectados).
  * Filtro por Nível de Prioridade.
  * Filtro de Presença Digital (Apenas com site próprio ou apenas sem site).

### 4.4. Modal de Edição Detalhada (Card do Lead)
Ao clicar em "CRM" no final da linha, abre-se um painel central sob efeito blur contendo:
* **Informações Gerais**: Detalhes estáticos de endereço completo, segmento de atuação, reputação no Google e presença digital.
* **Controle de Abordagem**: 
  * Caixa de seleção para marcar como finalizado.
  * Seletor de data para **Agendamento de Follow-up** (próximo contato).
  * Campo de texto livre para **Observações** (dia, hora, quem atendeu, etc.).
  * Campo de texto livre para mapear **Objeções Identificadas**.
* **Sugestão de Script/Mensagem**: Exibe um gancho de abordagem comercial personalizado (obtido da planilha). Possui um botão integrado para copiar o texto com um clique e iniciar a abordagem no WhatsApp.

### 4.5. Importação de Novas Listas (CSV / XLSX)
O CRM oferece um recurso para que outros usuários façam upload de novas listas de prospecção diretamente pela interface:
* **Botão "Importar Lista"**: Permite selecionar um arquivo `.csv` ou `.xlsx` no computador/dispositivo.
* **Processamento e Mesclagem (Merge)**: O arquivo é enviado em lote para o backend. O sistema lê os registros e os mescla de forma inteligente com a planilha principal (`planilha-50-escritorios.xlsx`):
  * **Detecção de Duplicados**: Para evitar redundâncias, registros novos que já possuam o mesmo `"Nome da Empresa"` cadastrado na planilha principal são pulados automaticamente.
  * **Mapeamento de Sinônimos Inteligente**: O importador aceita cabeçalhos flexíveis comparando de forma case-insensitive e sem acentos, buscando por termos equivalentes como:
    * *Nome da Empresa*: "nome", "empresa", "escritório", "razão social", "title", "name", etc.
    * *Contato*: "telefone", "whatsapp", "celular", "whats", "phone", "contato", etc.
    * *Cidade*: "cidade", "city", "município", etc.
    * *Site*: "site", "website", "url", "pagina", etc.
  * **Valores Padrão**: Caso campos obrigatórios da planilha de destino (como `"Cidade"`) estejam ausentes no arquivo importado, eles são preenchidos com valores padrão (ex: `"Criciúma"`).

---

## 5. Estrutura do Arquivo de Dados (Excel)
Para o correto funcionamento do sistema, a planilha `planilha-50-escritorios.xlsx` deve conter as seguintes colunas essenciais:

1. `Nome da Empresa` (Chave única de busca)
2. `Endereço`
3. `Bairro`
4. `Cidade`
5. `Nota Google`
6. `Nº Avaliações`
7. `Telefone/WhatsApp`
8. `Instagram`
9. `Site`
10. `Tipo de Negócio`
11. `Presença Digital`
12. `Qualidade do Site`
13. `Prioridade de Contato`
14. `Sugestão de Mensagem`
15. `Prospectado` (Criada e atualizada pelo sistema)
16. `Observações` (Criada e atualizada pelo sistema)
17. `Objeções` (Criada e atualizada pelo sistema)
18. `Data de Follow-up` (Criada e atualizada pelo sistema)

---

## 6. Instruções de Instalação e Execução

### Pré-requisitos
* Node.js instalado (v16+).
* Python 3 instalado com a biblioteca `openpyxl` instalada (`pip install openpyxl`).

### Como Iniciar
1. Instale as dependências de Node.js:
   ```bash
   npm install
   ```
2. Execute o servidor:
   ```bash
   node server.js
   ```
3. O servidor estará escutando na porta 3000 do host e exposto na rede local. Os endereços recomendados de uso são:
   * **Local**: `http://localhost:3000`
   * **Compartilhado na Rede**: `http://192.168.15.6:3000`

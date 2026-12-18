# Painel BI — Balanço de Produção ASCOM 2026

Sistema institucional de Business Intelligence (BI) para acompanhamento, análise e apresentação do **Balanço de Produção da Assessoria de Comunicação (ASCOM)**, cobrindo o período de **Janeiro a Agosto de 2026** e preparado para atualizações futuras contínuas.

---

## 1. Identidade Visual Institucional

O sistema aplica rigorosamente o manual de identidade visual e a paleta de cores oficial:

- **Principais:**
  - Vermelho (`#CC2229`): Acentos de destaque, alertas e indicadores estratégicos.
  - Verde (`#9FC54D`): Crescimento, itens de audiovisual e status positivos.
  - Grafite (`#58595B`): Textos estruturais, eixos de gráficos e bordas neutras.
- **Secundárias:**
  - Rosa claro (`#FDE7DC`): Fundo suave de cards e tags de alerta.
  - Verde muito claro (`#F1F7E8`): Fundo de métricas de sucesso e estados ativos.
  - Cinza claro (`#E6E7E9`): Linhas de grid, divisores e alternância de tabelas.
- **Destaques:**
  - Azul (`#1D3557`): **Acessos ao site** (métrica de audiência mantida 100% isolada da produção) e títulos executivos.
  - Verde institucional (`#148441`): Matérias publicadas e totais validados.
- **Detalhes:**
  - Terracota (`#E07A5F`): Métrica de newsletter e subcategorias específicas.
  - Amarelo (`#FFBD2A`): Stories e destaques dinâmicos.
- **Apoio:**
  - Branco (`#FBFBFB`): Cartões de conteúdo (cards) com cantos arredondados.
  - Grafite escuro / Preto (`#2F3031`): Cabeçalhos, pílulas de navegação e tipografia primária.

---

## 2. Regras Essenciais de Organização dos Dados

1. **Separação Rigorosa de Produção vs. Acessos:**
   - **Produção:** Matérias, cards, carrosséis, vídeos, roteiros, etc. (Total acumulado: **2.302 peças**).
   - **Acessos:** Visualizações de páginas no site (**27.786 acessos**).
   - O sistema **nunca** soma acessos com peças produzidas. O card de acessos possui destaque visual exclusivo em Azul (`#1D3557`) com tag explicativa *"Métrica de Audiência"*.
2. **Newsletter:**
   - **Edições disparadas** (52) e **Notas produzidas** (691) são apresentadas como indicadores autônomos e complementares, nunca mescladas em uma única soma distorcida.

---

## 3. Estrutura de Telas e Painéis

- **1. Visão Geral (Painel Principal):**
  - Título: `BALANÇO ASCOM — 2026`.
  - Grade executiva 4x2 com os 8 cards de indicadores (4 cards na primeira linha: Total Produzido, Texto, Design, Audiovisual; 4 cards na segunda linha: Instagram, Matérias Site, Newsletter, Acessos ao Site).
  - 4 Gráficos executivos com botão de expansão individual: Evolução por grande área, Distribuição percentual da produção (donut), Ritmo de produção mensal e Correlação de Matérias vs. Acessos.
- **2. Produção ASCOM:**
  - Visão detalhada por núcleos:
    - **Texto:** Matérias (222), Notas (691), Edições (52), Legendas (243), Roteiros (264).
    - **Audiovisual:** Reels (66), Stories (31), Boletins FARCOM (16), Vídeos Institucionais (1).
    - **Design:** Cards (40), Carrosséis (110), Cartilhas (7), Crachás (73), Assinaturas (85), Digitais (184), Físicos (97), Impressos (95), Alterações (25).
  - Gráficos por núcleo com recurso de tela cheia/expansão.
- **3. Instagram:**
  - Acompanhamento de 247 postagens no período.
  - Comparativo mês a mês entre formatos: Carrosséis (110), Reels (66), Cards (40) e Stories (31).
  - Gráficos de evolução e proporção de formatos com botão de ampliação.
  - Tabela compacta mensal com todos os totais.
- **4. Site & Newsletter:**
  - **Portal/Site:** Gráfico da curva de acessos (destaque para o pico de 5.184 visitas em Março) e gráfico de matérias publicadas.
  - **Newsletter & FARCOM:** Gráfico de notas vs. edições disparadas e histórico de boletins.
- **5. Dados Detalhados:**
  - Tabela completa de conferência com mais de 560 demandas registradas.
  - Busca textual em tempo real, paginação, filtros e botão para **Exportar para CSV**.
- **6. Metodologia:**
  - Seção documental completa explicando: origem dos dados (planilhas e abas reais), organização das informações, leitura e processamento de XLSX, critérios de cálculo de cada indicador, funcionamento de gráficos e filtros, e fluxo de atualização/publicação.

---

## 4. Recursos Adicionados nas Atualizações

1. **Reorganização dos Cards Principais (Grade 4x2):**
   - Na página inicial, os 8 indicadores são dispostos em duas linhas equilibradas de 4 cards cada em telas de desktop, adaptando-se para 2x4 em tablets e 1x8 em telas mobile.
2. **Expansão Individual de Gráficos:**
   - Cada um dos 12 gráficos conta com um botão discreto de expansão no cabeçalho do card. Ao clicar, o gráfico é exibido em um modal amplo de alta resolução, ideal para apresentações e leitura de detalhes, sem alterar filtros ou valores. O modal pode ser fechado pelo botão "X", clicando fora ou teclando `Esc`.
3. **Nova Aba de Metodologia:**
   - Aba dedicada que documenta com precisão os critérios técnicos e operacionais do projeto.
4. **Avaliação de Acesso Restrito (Autenticação):**
   - Estudo técnico de compatibilidade com publicação na Vercel para proteção do painel via usuário e senha institucional (ver Seção 6 deste documento).

---

## 5. Como Usar e Abrir o Painel

### Para Abrir o Painel:
1. Dê um duplo clique no arquivo:
   ```
   iniciar_painel.bat
   ```
   *(ou simplesmente dê um duplo clique no arquivo `index.html`)*.
2. O painel abrirá automaticamente no seu navegador padrão (Google Chrome, Microsoft Edge, Mozilla Firefox, etc.).
3. O sistema é **100% offline**: não depende de conexão com a internet nem de licenças pagas de softwares externos.

---

## 6. Como Atualizar os Dados com Novos Arquivos XLSX

Existem duas formas simples de atualizar as informações:

### Método A — Diretamente na Tela (Mais Rápido):
1. No cabeçalho do painel, clique no botão vermelho **"Carregar Novo XLSX"** (ou simplesmente arraste o arquivo `.xlsx` para qualquer parte da janela).
2. Selecione a nova planilha. O sistema processa os dados instantaneamente em memória e atualiza todos os gráficos e indicadores na hora!

### Método B — Via Script Automatizado:
1. Coloque a nova planilha `.xlsx` na pasta `dados_para_painel`.
2. Dê um duplo clique no arquivo:
   ```
   atualizar_dados.bat
   ```
3. O script lerá a nova planilha e atualizará a base de dados do painel automaticamente.

---

## 7. Avaliação de Acesso Restrito por Usuário e Senha (Vercel)

Para publicação em nuvem via link web com restrição de acesso exclusivo à equipe da ASCOM, foi realizada uma avaliação técnica de segurança e viabilidade:

### 7.1. O Desafio de Segurança em Aplicações Estáticas
- Uma tela de login meramente visual feita em JavaScript no frontend **não oferece segurança real**, pois os arquivos HTML, CSS e os dados em `dados_painel.js` continuam públicos e podem ser lidos diretamente por qualquer visitante que inspecione o código (F12) ou digite a URL dos scripts.
- Para uma proteção efetiva, o bloqueio deve ocorrer **no nível do servidor/Edge da CDN**, antes que qualquer arquivo ou dado seja transmitido ao navegador.

### 7.2. Solução Recomendada: Vercel Edge Middleware com Basic Auth
- **Como funciona:** Configura-se uma função leve de borda (`middleware.js` ou `api/auth.js`) na Vercel. Qualquer requisição ao link do painel exige previamente cabeçalhos de autenticação HTTP.
- **Credenciais Seguras:** O usuário e a senha (ex: usuário `ascom` e uma senha forte institucional) são gravados exclusivamente nas **Variáveis de Ambiente (Environment Variables)** da Vercel (`DASHBOARD_USER` e `DASHBOARD_PASSWORD`), nunca no código-fonte público ou no repositório do GitHub.
- **Vantagens:**
  - Compatível com o plano gratuito (Hobby) da Vercel.
  - Não requer banco de dados nem serviços adicionais pagos.
  - Bloqueia 100% dos arquivos: ninguém sem as credenciais consegue baixar nem o HTML nem o dataset da planilha.
  - Fácil administração: caso a equipe precise alterar a senha, basta mudar o valor no painel web da Vercel e disparar um novo deploy com um clique.
- **Alternativa Corporativa:** Caso a instituição já utilize **Cloudflare** ou **Google Workspace**, é possível ativar o *Cloudflare Zero Trust Access* (gratuito para até 50 usuários), que permite login direto com o e-mail institucional corporativo da Defensoria/ASCOM, dispensando o compartilhamento de senhas genéricas.

# 🏆 Painel Esportivo Inteligente - Copa do Mundo FIFA 2026

Este repositório contém o código completo e as instruções de instalação para criar um **Dashboard Premium no Google Sheets** para acompanhar a Copa do Mundo 2026 com atualização automática via API, layout responsivo e relatórios de classificação integrados.

---

## 🚀 Funcionalidades
1. **PAINEL (Dashboard)**: Visual moderno estilo painel esportivo contendo Próximos Jogos, Status de Jogos Ao Vivo, Classificação Resumida e Destaque da Fase Final (Semifinais, Final e Campeão).
2. **JOGOS**: Tabela completa com data, hora, fase, grupo, estádio, cidade e placares atualizados em tempo real.
3. **CLASSIFICAÇÃO**: Cálculo automatizado dos 12 grupos da Copa de 2026 (Pontos, Vitórias, Empates, Derrotas, Gols Pró, Gols Contra, Saldo de Gols). Destaque visual automático para classificados e eliminados.
4. **MATA-MATA**: Organização completa das fases de eliminação (Round of 32, Oitavas, Quartas, Semi, Disputa de 3º e Final).
5. **CONFIG**: Central de controle para gerenciar chaves de API, data da última atualização e status dos gatilhos.

---

## 🛠️ Instruções de Instalação e Configuração

Siga os passos abaixo para instalar e deixar a sua planilha funcionando perfeitamente em poucos minutos:

### 1. Criar uma nova Planilha no Google Sheets
* Acesse [Google Sheets](https://sheets.google.com) e crie uma planilha em branco.

### 2. Inserir o Script de Automação
1. No menu superior da planilha, clique em **Extensões** > **Apps Script**.
2. Apague todo o código existente no arquivo `Código.gs`.
3. Abra o arquivo [Code.gs](file:///c:/Users/TiagoDomingosTurcato/Downloads/Sistemas-Turcato/COPA_DO_MUNDO/Code.gs) criado neste diretório, copie todo o seu conteúdo e cole no editor do Apps Script.
4. Clique no ícone de **Salvar** (disquete) no topo do editor do Apps Script.

### 3. Configurar a Estrutura da Planilha
1. Retorne para a aba da planilha no seu navegador.
2. Atualize a página da planilha. Você verá que um novo menu chamado **🏆 Copa 2026** aparecerá no menu superior.
3. Clique em **🏆 Copa 2026** > **⚙️ Configurar / Restaurar Planilha**.
4. O Google pedirá autorização para executar o script. Siga os passos de segurança (clique em **Continuar** > selecione sua conta > **Avançado** > **Ir para Projeto sem Nome (não seguro)** > **Permitir**).
5. Execute novamente o botão **⚙️ Configurar / Restaurar Planilha** após conceder as permissões. A planilha irá criar e formatar automaticamente todas as abas (`PAINEL`, `JOGOS`, `CLASSIFICAÇÃO`, `MATA-MATA`, `CONFIG`) com um design premium e responsivo.

---

## 🔑 Configuração da Chave da API

Para ter dados de placares atualizados automaticamente em tempo real de graça:

1. Acesse o site do provedor de dados [API-Football (API Sports)](https://api-sports.io/) ou crie uma conta gratuita.
2. Vá na seção de credenciais e copie a sua **API Key**.
3. Na sua planilha, acesse a aba **CONFIG**.
4. Cole a sua chave da API na célula **B5** (ao lado de *Chave da API (API Key)*).
5. No menu **🏆 Copa 2026**, clique em **🔄 Atualizar Agora** para realizar a primeira sincronização.

---

## ⏱️ Como Ativar a Atualização Automática (Gatilho)

Para que a planilha se atualize sozinha a cada 1 hora sem você precisar abrir o arquivo:

1. Acesse novamente o editor do **Apps Script** (em *Extensões* > *Apps Script*).
2. No menu lateral esquerdo, clique no ícone de relógio (**Gatilhos**).
3. Clique no botão **+ Adicionar Gatilho** no canto inferior direito.
4. Configure as seguintes opções:
   * **Escolha a função a ser executada**: `atualizarAgora`
   * **Escolha qual implantação deve ser executada**: `Head`
   * **Selecione a fonte do evento**: `Baseado no tempo`
   * **Selecione o tipo de gatilho baseado no tempo**: `Temporizador de horas`
   * **Selecione o intervalo de horas**: `A cada hora`
5. Clique em **Salvar**.

Pronto! Agora a sua planilha da Copa do Mundo 2026 está totalmente configurada, estilizada como um painel esportivo premium e automatizada para buscar dados em tempo real de hora em hora.

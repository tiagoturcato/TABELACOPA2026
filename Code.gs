/**
 * Sistema de Acompanhamento da Copa do Mundo 2026
 * Desenvolvido por Antigravity
 * 
 * Este script automatiza a criação do layout, cálculo da classificação,
 * integração com API de futebol e atualização do painel.
 */

// Configurações de cores (Paleta Esportiva Moderna e Premium)
const CORES = {
  headerBg: "#0F172A",       // Slate escuro para cabeçalhos primários
  headerText: "#FFFFFF",     // Texto branco para cabeçalhos
  accent: "#F59E0B",         // Dourado para destaques/bordas de campeão
  accentLight: "#FEF3C7",    // Dourado claro
  bgZebra: "#F8FAFC",        // Cinza bem claro para linhas alternadas
  bgCard: "#F1F5F9",         // Cinza médio para fundos de cards
  successBg: "#D1FAE5",      // Verde claro para vitórias/classificados
  successText: "#065F46",
  dangerBg: "#FEE2E2",       // Vermelho claro para derrotas/eliminados
  dangerText: "#991B1B",
  liveBg: "#FEE2E2",         // Destaque para jogo ao vivo (vermelho pulsante)
  liveText: "#990000",
  border: "#E2E8F0",         // Borda padrão suave
  textDark: "#1E293B"        // Texto principal escuro
};

/**
 * Cria o menu personalizado quando a planilha é aberta.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("🏆 Copa 2026")
    .addItem("🔄 Atualizar Agora", "atualizarAgora")
    .addItem("📊 Recalcular Classificação", "recalcularClassificacao")
    .addItem("📱 Atualizar Painel", "atualizarPainel")
    .addSeparator()
    .addItem("⚙️ Configurar / Restaurar Planilha", "setupPlanilha")
    .addItem("🧹 Limpar Dados", "limparDados")
    .addToUi();
}

/**
 * Função principal para configurar a estrutura, abas, fórmulas e design visual.
 */
function setupPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abasNecessarias = ["PAINEL", "JOGOS", "CLASSIFICAÇÃO", "MATA-MATA", "CONFIG"];
  
  // 1. Garantir que todas as abas existam
  abasNecessarias.forEach(nomeAba => {
    let sheet = ss.getSheetByName(nomeAba);
    if (!sheet) {
      sheet = ss.insertSheet(nomeAba);
    }
  });

  // Ordenar abas
  abasNecessarias.forEach((nomeAba, index) => {
    const sheet = ss.getSheetByName(nomeAba);
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(index + 1);
  });

  // 2. Configurar Aba: CONFIG
  configurarAbaConfig(ss.getSheetByName("CONFIG"));

  // 3. Configurar Aba: JOGOS
  configurarAbaJogos(ss.getSheetByName("JOGOS"));

  // 4. Configurar Aba: CLASSIFICAÇÃO
  configurarAbaClassificacao(ss.getSheetByName("CLASSIFICAÇÃO"));

  // 5. Configurar Aba: MATA-MATA
  configurarAbaMataMata(ss.getSheetByName("MATA-MATA"));

  // 6. Configurar Aba: PAINEL (Dashboard)
  configurarAbaPainel(ss.getSheetByName("PAINEL"));

  // Voltar para o Painel
  ss.setActiveSheet(ss.getSheetByName("PAINEL"));
  
  SpreadsheetApp.getUi().alert("🏆 Planilha da Copa do Mundo 2026 configurada com sucesso com design premium!");
}

/**
 * Configura a aba de Configuração (CONFIG)
 */
function configurarAbaConfig(sheet) {
  sheet.clear();
  sheet.showSheet();
  sheet.setHiddenGridlines(false);
  
  // Título
  sheet.getRange("A1:B1").merge().setValue("CONFIGURAÇÕES DA AUTOMAÇÃO").setFontWeight("bold").setFontSize(12)
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setHorizontalAlignment("center");
  
  const configData = [
    ["Nome da Competição", "Copa do Mundo FIFA 2026"],
    ["Ano", 2026],
    ["API Utilizada", "API Aberta (worldcup26.ir)"],
    ["Chave da API (API Key)", "Não necessária (API Pública)"],
    ["Última Atualização", ""],
    ["Status da Automação", "Ativo"]
  ];
  
  sheet.getRange(2, 1, configData.length, 2).setValues(configData);
  
  // Estilo
  sheet.getRange("A2:A7").setFontWeight("bold").setBackground(CORES.bgZebra);
  sheet.getRange("A1:B7").setBorder(true, true, true, true, true, true, CORES.border, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 300);
}

/**
 * Configura a aba de Jogos (JOGOS)
 */
function configurarAbaJogos(sheet) {
  sheet.clear();
  sheet.showSheet();
  sheet.setHiddenGridlines(false);
  
  const cabecalhos = ["Data", "Hora", "Fase", "Grupo", "Seleção 1", "Placar 1", "Placar 2", "Seleção 2", "Status", "Estádio", "Cidade"];
  sheet.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos])
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setFontWeight("bold").setHorizontalAlignment("center");
  
  // Congelar primeira linha
  sheet.setFrozenRows(1);
  
  // Adicionar alguns jogos fictícios/iniciais para a Copa 2026
  const jogosIniciais = [
    ["11/06/2026", "17:00", "Fase de Grupos", "Grupo A", "México", "", "", "Canadá", "Agendado", "Estádio Azteca", "Cidade do México"],
    ["12/06/2026", "16:00", "Fase de Grupos", "Grupo B", "Estados Unidos", "", "", "País de Gales", "Agendado", "SoFi Stadium", "Los Angeles"],
    ["12/06/2026", "19:00", "Fase de Grupos", "Grupo C", "Brasil", "", "", "Camarões", "Agendado", "MetLife Stadium", "Nova York"],
    ["13/06/2026", "15:00", "Fase de Grupos", "Grupo D", "Argentina", "", "", "Arábia Saudita", "Agendado", "Hard Rock Stadium", "Miami"],
    ["13/06/2026", "18:00", "Fase de Grupos", "Grupo E", "França", "", "", "Japão", "Agendado", "AT&T Stadium", "Dallas"]
  ];
  
  sheet.getRange(2, 1, jogosIniciais.length, cabecalhos.length).setValues(jogosIniciais);
  
  // Alinhamentos e Larguras
  sheet.getRange("A2:B200").setNumberFormat("@"); // Impedir data/hora de virarem 1899
  sheet.getRange("A2:A100").setHorizontalAlignment("center");
  sheet.getRange("B2:B100").setHorizontalAlignment("center");
  sheet.getRange("C2:D100").setHorizontalAlignment("center");
  sheet.getRange("E2:E100").setHorizontalAlignment("right").setFontWeight("bold");
  sheet.getRange("F2:G100").setHorizontalAlignment("center").setFontWeight("bold");
  sheet.getRange("H2:H100").setHorizontalAlignment("left").setFontWeight("bold");
  sheet.getRange("I2:I100").setHorizontalAlignment("center");
  
  const colWidths = [100, 80, 120, 100, 140, 70, 70, 140, 100, 180, 140];
  colWidths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  
  // Aplicar filtros
  const range = sheet.getRange(1, 1, sheet.getLastRow(), cabecalhos.length);
  if (sheet.getFilter()) sheet.getFilter().remove();
  range.createFilter();
}

/**
 * Configura a aba de Classificação (CLASSIFICAÇÃO)
 */
function configurarAbaClassificacao(sheet) {
  sheet.clear();
  sheet.showSheet();
  sheet.setHiddenGridlines(false);
  
  const cabecalhos = ["Grupo", "Pos", "Seleção", "J", "V", "E", "D", "GP", "GC", "SG", "PTS"];
  sheet.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos])
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setFontWeight("bold").setHorizontalAlignment("center");
  
  sheet.setFrozenRows(1);
  
  // Larguras de colunas
  const colWidths = [100, 50, 150, 50, 50, 50, 50, 50, 50, 50, 60];
  colWidths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  
  // Alinhamentos
  sheet.getRange("A2:A100").setHorizontalAlignment("center");
  sheet.getRange("B2:B100").setHorizontalAlignment("center");
  sheet.getRange("C2:C100").setHorizontalAlignment("left").setFontWeight("bold");
  sheet.getRange("D2:K100").setHorizontalAlignment("center");
  sheet.getRange("K2:K100").setFontWeight("bold");
}

/**
 * Configura a aba de Mata-Mata (MATA-MATA)
 */
function configurarAbaMataMata(sheet) {
  sheet.clear();
  sheet.showSheet();
  sheet.setHiddenGridlines(false);
  
  const cabecalhos = ["Fase", "Jogo", "Seleção 1", "Placar 1", "Placar 2", "Seleção 2", "Vencedor", "Próxima Fase"];
  sheet.getRange(1, 1, 1, cabecalhos.length).setValues([cabecalhos])
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setFontWeight("bold").setHorizontalAlignment("center");
  
  sheet.setFrozenRows(1);
  
  const mataMataFicticio = [
    ["Trinta-e-dois-avos", "Jogo 1", "A determinar", "", "", "A determinar", "", "Oitavas de Final"],
    ["Trinta-e-dois-avos", "Jogo 2", "A determinar", "", "", "A determinar", "", "Oitavas de Final"],
    ["Oitavas de Final", "Oitavas 1", "A determinar", "", "", "A determinar", "", "Quartas de Final"],
    ["Quartas de Final", "Quartas 1", "A determinar", "", "", "A determinar", "", "Semifinal"],
    ["Semifinal", "Semi 1", "A determinar", "", "", "A determinar", "", "Final"],
    ["Disputa 3º Lugar", "Disputa 3º", "A determinar", "", "", "A determinar", "", "-"],
    ["Final", "Grande Final", "A determinar", "", "", "A determinar", "", "Campeão"]
  ];
  
  sheet.getRange(2, 1, mataMataFicticio.length, cabecalhos.length).setValues(mataMataFicticio);
  
  // Larguras e alinhamentos
  const colWidths = [140, 100, 150, 70, 70, 150, 150, 130];
  colWidths.forEach((width, index) => sheet.setColumnWidth(index + 1, width));
  
  sheet.getRange("A2:B100").setHorizontalAlignment("center");
  sheet.getRange("C2:C100").setHorizontalAlignment("right").setFontWeight("bold");
  sheet.getRange("D2:E100").setHorizontalAlignment("center").setFontWeight("bold");
  sheet.getRange("F2:H100").setHorizontalAlignment("left").setFontWeight("bold");
  sheet.getRange("G2:G100").setFontColor(CORES.successText);
}

/**
 * Configura a aba do Painel / Dashboard (PAINEL)
 */
function configurarAbaPainel(sheet) {
  sheet.clear();
  sheet.showSheet();
  sheet.setHiddenGridlines(true); // Aparência limpa de painel/dashboard
  
  // Banner de Título
  sheet.getRange("B2:L3").merge().setValue("COPA DO MUNDO DA FIFA 2026 🏆")
       .setBackground(CORES.headerBg).setFontColor(CORES.accent).setFontSize(18).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");
       
  // Subtítulo / Última atualização
  sheet.getRange("B4:L4").merge().setValue("Painel Informativo Esportivo Oficial - Atualizado via API")
       .setBackground("#1E293B").setFontColor("#94A3B8").setFontSize(10).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");

  // Cartão de Resumo de Status e Botão
  sheet.getRange("B6:D6").merge().setValue("⚙️ CONTROLE E ATUALIZAÇÃO").setFontWeight("bold").setBackground(CORES.headerBg).setFontColor("#FFFFFF");
  sheet.getRange("B7").setValue("Status API:");
  sheet.getRange("C7:D7").merge().setValue("Pronto para Atualizar").setFontWeight("bold");
  sheet.getRange("B8").setValue("Última Att:");
  sheet.getRange("C8:D8").merge().setValue("Aguardando primeira execução...").setFontStyle("italic");
  
  // Instrução do botão
  sheet.getRange("B9:D9").merge().setValue("Clique no menu '🏆 Copa 2026' para atualizar os dados.")
       .setFontSize(8).setFontColor("#64748B").setHorizontalAlignment("center");

  // Grid de Destaque da Fase Final (Semifinais e Final)
  sheet.getRange("F6:L6").merge().setValue("🏁 FASE FINAL & CAMPEÃO").setFontWeight("bold").setBackground(CORES.headerBg).setFontColor("#FFFFFF").setHorizontalAlignment("center");
  sheet.getRange("F7").setValue("Semifinal 1:").setFontWeight("bold");
  sheet.getRange("G7:I7").merge().setValue("A definir");
  sheet.getRange("J7").setValue("Semifinal 2:").setFontWeight("bold");
  sheet.getRange("K7:L7").merge().setValue("A definir");
  
  sheet.getRange("F8").setValue("Final:").setFontWeight("bold");
  sheet.getRange("G8:I8").merge().setValue("A definir").setFontWeight("bold");
  sheet.getRange("J8").setValue("Campeão:").setFontWeight("bold").setFontColor(CORES.accent);
  sheet.getRange("K8:L8").merge().setValue("🏆 AGUARDANDO").setFontWeight("bold").setFontColor(CORES.accent).setBackground(CORES.accentLight);

  // Seção: Jogos de Hoje / Próximos Jogos
  sheet.getRange("B11:L11").merge().setValue("⚽ PRÓXIMOS JOGOS / JOGOS DE HOJE").setFontWeight("bold").setFontSize(12)
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setHorizontalAlignment("center");
       
  const cabecalhosJogos = ["Data", "Hora", "Fase", "Seleção 1", "Placar", "Seleção 2", "Status", "Estádio"];
  sheet.getRange("B12:I12").setValues([cabecalhosJogos]).setFontWeight("bold").setBackground(CORES.bgCard).setHorizontalAlignment("center");
  
  // Deixar espaço para os jogos dinâmicos
  for (let i = 13; i <= 17; i++) {
    sheet.getRange(`B${i}:I${i}`).setBorder(null, null, true, null, null, null, CORES.border, SpreadsheetApp.BorderStyle.SOLID);
  }

  // Seção: Classificação Resumida por Grupos
  sheet.getRange("B19:L19").merge().setValue("📊 CLASSIFICAÇÃO RESUMIDA DOS GRUPOS").setFontWeight("bold").setFontSize(12)
       .setBackground(CORES.headerBg).setFontColor(CORES.headerText).setHorizontalAlignment("center");

  // Layout dos cards de grupos (de A a L, 2 por linha)
  const gruposLetras = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"];
  const cabecalhoGrupo = ["Pos", "Seleção", "SG", "PTS"];

  gruposLetras.forEach((letra, index) => {
    const isColEsquerda = (index % 2 === 0);
    const colStart = isColEsquerda ? 2 : 7; // Coluna B (2) ou Coluna G (7)
    const rowStart = 20 + Math.floor(index / 2) * 7;

    // Header do Grupo
    sheet.getRange(rowStart, colStart, 1, 4).merge()
         .setValue(`GRUPO ${letra}`).setFontWeight("bold")
         .setBackground(CORES.bgCard).setHorizontalAlignment("center");

    // Cabeçalho da tabela do Grupo
    sheet.getRange(rowStart + 1, colStart, 1, 4)
         .setValues([cabecalhoGrupo]).setFontWeight("bold").setHorizontalAlignment("center");

    // Preencher slots vazios nos grupos
    for (let r = 0; r < 4; r++) {
      const rowNum = rowStart + 2 + r;
      sheet.getRange(rowNum, colStart).setValue(r + 1); // Pos 1 a 4
      sheet.getRange(rowNum, colStart, 1, 4).setHorizontalAlignment("center");
    }
  });

  // Ajustes finais de visual do Painel
  sheet.getRange("B13:C17").setNumberFormat("@"); // Impedir data/hora de virarem 1899 no Painel
  sheet.getRange("B6:L60").setBorder(true, true, true, true, true, true, CORES.border, SpreadsheetApp.BorderStyle.SOLID);
  
  // Set widths
  sheet.setColumnWidth(1, 20); // Margem esquerda
  sheet.setColumnWidth(2, 110);
  sheet.setColumnWidth(3, 100);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 40); // Espaçador
  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 100);
  sheet.setColumnWidth(9, 100);
  sheet.setColumnWidth(10, 120);
  sheet.setColumnWidth(11, 100);
  sheet.setColumnWidth(12, 20); // Margem direita
}

/**
 * Função executada ao clicar em "Atualizar Agora".
 * Busca dados da API se houver chave configurada, senão simula atualização e avisa.
 */
function atualizarAgora() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName("CONFIG");
  const apiKey = configSheet.getRange("B5").getValue().toString().trim();
  
  // Executa a busca na API aberta (não necessita de chave)
  fetchDadosAPI(apiKey);
  
  recalcularClassificacao();
  atualizarPainel();
  
  // Registrar data e hora de atualização
  const agora = Utilities.formatDate(new Date(), "GMT-3", "dd/MM/yyyy HH:mm:ss");
  configSheet.getRange("B6").setValue(agora);
  
  // Atualizar painel com a última data
  const painelSheet = ss.getSheetByName("PAINEL");
  painelSheet.getRange("C8:D8").setValue(agora).setFontStyle("normal").setFontWeight("bold");
}

/**
 * Faz a chamada HTTP para obter os dados de jogos da Copa 2026.
 */
function fetchDadosAPI(apiKey) {
  try {
    const url = "https://worldcup26.ir/get/games";
    const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const result = JSON.parse(response.getContentText());
    
    const games = result.games;
    if (!games || games.length === 0) {
      Logger.log("Nenhum jogo encontrado na API.");
      return;
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const jogosSheet = ss.getSheetByName("JOGOS");
    const mataMataSheet = ss.getSheetByName("MATA-MATA");
    const configSheet = ss.getSheetByName("CONFIG");
    
    const jogosRows = [];
    const mataMataRows = [];
    
    // Mapeamento de Estádios da Copa 2026
    const estadios = {
      "1": { nome: "Estádio Azteca", cidade: "Cidade do México" },
      "2": { nome: "Estádio BBVA", cidade: "Monterrey" },
      "3": { nome: "Estádio Akron", cidade: "Guadalajara" },
      "4": { nome: "BC Place", cidade: "Vancouver" },
      "5": { nome: "BMO Field", cidade: "Toronto" },
      "6": { nome: "Lumen Field", cidade: "Seattle" },
      "7": { nome: "Levi's Stadium", cidade: "São Francisco" },
      "8": { nome: "SoFi Stadium", cidade: "Los Angeles" },
      "9": { nome: "Gillette Stadium", cidade: "Boston" },
      "10": { nome: "NRG Stadium", cidade: "Houston" },
      "11": { nome: "AT&T Stadium", cidade: "Dallas" },
      "12": { nome: "Arrowhead Stadium", cidade: "Kansas City" },
      "13": { nome: "Mercedes-Benz Stadium", cidade: "Atlanta" },
      "14": { nome: "Lincoln Financial Field", cidade: "Filadélfia" },
      "15": { nome: "Hard Rock Stadium", cidade: "Miami" },
      "16": { nome: "MetLife Stadium", cidade: "Nova York/Nova Jersey" }
    };
    
    games.forEach(g => {
      // Tratar data e hora
      let dataStr = "";
      let horaStr = "";
      if (g.local_date) {
        const partes = g.local_date.split(" ");
        const dataPartes = partes[0].split("/");
        if (dataPartes.length === 3) {
          // A API envia no padrão americano (MM/DD/YYYY), convertemos para brasileiro (DD/MM/YYYY)
          dataStr = `${dataPartes[1]}/${dataPartes[0]}/${dataPartes[2]}`;
        } else {
          dataStr = partes[0];
        }
        horaStr = partes[1] || "";
      }
      
      const fase = traduzirTipoFase(g.type);
      const grupo = g.type === "group" ? `Grupo ${g.group}` : "-";
      
      const time1 = g.home_team_name_en || g.home_team_label || "A definir";
      const placar1 = (g.time_elapsed !== "notstarted" && g.home_score !== "null") ? g.home_score : "";
      const placar2 = (g.time_elapsed !== "notstarted" && g.away_score !== "null") ? g.away_score : "";
      const time2 = g.away_team_name_en || g.away_team_label || "A definir";
      
      const status = traduzirStatusJogo(g.time_elapsed, g.finished);
      
      const infoEstadio = estadios[g.stadium_id] || { nome: "A definir", cidade: "A definir" };
      
      const row = [dataStr, horaStr, fase, grupo, time1, placar1, placar2, time2, status, infoEstadio.nome, infoEstadio.cidade];
      
      if (g.type === "group") {
        jogosRows.push(row);
      } else {
        // Tratar mata-mata
        const vencedor = (g.finished === "TRUE" || g.finished === true) ? (parseInt(g.home_score) > parseInt(g.away_score) ? time1 : time2) : "";
        const proxFase = obterProximaFase(fase);
        mataMataRows.push([fase, `Jogo ${g.id}`, time1, placar1, placar2, time2, vencedor, proxFase]);
      }
    });
    
    // Atualizar aba JOGOS
    if (jogosRows.length > 0) {
      jogosSheet.getRange(2, 1, jogosSheet.getLastRow(), 11).clearContent();
      jogosSheet.getRange(2, 1, jogosRows.length, 11).setValues(jogosRows);
    }
    
    // Atualizar aba MATA-MATA
    if (mataMataRows.length > 0) {
      mataMataSheet.getRange(2, 1, mataMataSheet.getLastRow(), 8).clearContent();
      mataMataSheet.getRange(2, 1, mataMataRows.length, 8).setValues(mataMataRows);
    }
    
    // Restaurar texto de ano de 2026 caso tenha mudado
    configSheet.getRange("B3").setValue("2026");
    
    SpreadsheetApp.getActiveSpreadsheet().toast(
      "Dados da Copa 2026 atualizados via API aberta com sucesso!",
      "Atualização Concluída 🏆",
      5
    );
    
  } catch (e) {
    Logger.log("Erro ao buscar dados da API: " + e.message);
    SpreadsheetApp.getUi().alert("Erro ao buscar dados da API aberta: " + e.message);
  }
}

/**
 * Traduz o tipo de fase da nova API.
 */
function traduzirTipoFase(type) {
  switch (type) {
    case "group": return "Fase de Grupos";
    case "r32": return "Trinta-e-dois-avos";
    case "r16": return "Oitavas de Final";
    case "qf": return "Quartas de Final";
    case "sf": return "Semifinal";
    case "third": return "Disputa 3º Lugar";
    case "final": return "Final";
    default: return type;
  }
}

/**
 * Traduz o status da nova API.
 */
function traduzirStatusJogo(timeElapsed, finished) {
  if (finished === "TRUE" || finished === true || timeElapsed === "finished") {
    return "Finalizado";
  }
  if (timeElapsed === "notstarted") {
    return "Agendado";
  }
  return "Ao Vivo";
}

/**
 * Traduz a nomenclatura das rodadas da API para o Português.
 */
function traduzirFase(apiRound) {
  if (apiRound.includes("Group Stage")) return "Fase de Grupos";
  if (apiRound.includes("Round of 32")) return "Trinta-e-dois-avos";
  if (apiRound.includes("Round of 16")) return "Oitavas de Final";
  if (apiRound.includes("Quarter-finals")) return "Quartas de Final";
  if (apiRound.includes("Semi-finals")) return "Semifinal";
  if (apiRound.includes("Third place")) return "Disputa 3º Lugar";
  if (apiRound.includes("Final")) return "Final";
  return apiRound;
}

/**
 * Traduz o status da partida.
 */
function traduzirStatus(shortStatus) {
  const statusMap = {
    "TBD": "Agendado",
    "NS": "Agendado",
    "1H": "Ao Vivo",
    "HT": "Intervalo",
    "2H": "Ao Vivo",
    "ET": "Prorrogação",
    "BT": "Prorrogação",
    "P": "Pênaltis",
    "FT": "Finalizado",
    "AET": "Finalizado (Prorrog.)",
    "PEN": "Finalizado (Pên.)",
    "PST": "Adiado",
    "CANC": "Cancelado",
    "ABD": "Abandonado"
  };
  return statusMap[shortStatus] || "Agendado";
}

/**
 * Define a próxima fase baseando-se na fase atual.
 */
function obterProximaFase(fase) {
  switch (fase) {
    case "Trinta-e-dois-avos": return "Oitavas de Final";
    case "Oitavas de Final": return "Quartas de Final";
    case "Quartas de Final": return "Semifinal";
    case "Semifinal": return "Final";
    case "Final": return "Campeão";
    default: return "-";
  }
}

/**
 * Recalcula a tabela de classificação com base nos jogos da aba JOGOS.
 */
function recalcularClassificacao() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const jogosSheet = ss.getSheetByName("JOGOS");
  const classSheet = ss.getSheetByName("CLASSIFICAÇÃO");
  
  const numRows = jogosSheet.getLastRow();
  if (numRows < 2) return;
  
  const dadosJogos = jogosSheet.getRange(2, 1, numRows - 1, 9).getValues();
  const selecoes = {}; // Armazena estatísticas das seleções por grupo

  dadosJogos.forEach(jogo => {
    const grupo = jogo[3];
    const time1 = jogo[4];
    const placar1Raw = jogo[5];
    const placar2Raw = jogo[6];
    const time2 = jogo[7];
    const status = jogo[8];
    
    // Validar se o jogo ocorreu e tem placar válido
    if (grupo && grupo.startsWith("Grupo ") && time1 && time2) {
      // Inicializar seleções se necessário
      [time1, time2].forEach(time => {
        if (!selecoes[time]) {
          selecoes[time] = {
            grupo: grupo,
            nome: time,
            jogos: 0,
            vitorias: 0,
            empates: 0,
            derrotas: 0,
            golsPro: 0,
            golsContra: 0,
            saldoGols: 0,
            pontos: 0
          };
        }
      });

      // Se o jogo estiver Finalizado ou Ao Vivo, contabilizar o placar
      if (placar1Raw !== "" && placar2Raw !== "") {
        const p1 = parseInt(placar1Raw);
        const p2 = parseInt(placar2Raw);
        
        selecoes[time1].jogos += 1;
        selecoes[time2].jogos += 1;
        
        selecoes[time1].golsPro += p1;
        selecoes[time1].golsContra += p2;
        
        selecoes[time2].golsPro += p2;
        selecoes[time2].golsContra += p1;
        
        if (p1 > p2) {
          selecoes[time1].vitorias += 1;
          selecoes[time1].pontos += 3;
          selecoes[time2].derrotas += 1;
        } else if (p1 < p2) {
          selecoes[time2].vitorias += 1;
          selecoes[time2].pontos += 3;
          selecoes[time1].derrotas += 1;
        } else {
          selecoes[time1].empates += 1;
          selecoes[time1].pontos += 1;
          selecoes[time2].empates += 1;
          selecoes[time2].pontos += 1;
        }
      }
    }
  });

  // Calcular saldos de gols
  Object.keys(selecoes).forEach(time => {
    selecoes[time].saldoGols = selecoes[time].golsPro - selecoes[time].golsContra;
  });

  // Agrupar seleções por grupo para ordenação
  const grupos = {};
  Object.values(selecoes).forEach(sel => {
    if (!grupos[sel.grupo]) grupos[sel.grupo] = [];
    grupos[sel.grupo].push(sel);
  });

  // Ordenar cada grupo pelas regras: Pontos -> Saldo -> Gols Pró -> Nome
  const classRows = [];
  Object.keys(grupos).sort().forEach(grupoNome => {
    const grupoTimes = grupos[grupoNome];
    grupoTimes.sort((a, b) => {
      if (b.pontos !== a.pontos) return b.pontos - a.pontos;
      if (b.saldoGols !== a.saldoGols) return b.saldoGols - a.saldoGols;
      if (b.golsPro !== a.golsPro) return b.golsPro - a.golsPro;
      return a.nome.localeCompare(b.nome);
    });

    grupoTimes.forEach((sel, idx) => {
      classRows.push([
        sel.grupo,
        idx + 1, // Posição
        sel.nome,
        sel.jogos,
        sel.vitorias,
        sel.empates,
        sel.derrotas,
        sel.golsPro,
        sel.golsContra,
        sel.saldoGols,
        sel.pontos
      ]);
    });
  });

  // Escrever classificação na aba
  classSheet.getRange(2, 1, classSheet.getLastRow(), 11).clearContent();
  if (classRows.length > 0) {
    classSheet.getRange(2, 1, classRows.length, 11).setValues(classRows);
    
    // Colorir de verde os dois primeiros classificados de cada grupo
    // Copa 2026 passam os 2 primeiros + os 8 melhores terceiros (total 32 times de 48)
    for (let i = 2; i <= classRows.length + 1; i++) {
      const pos = classSheet.getRange(i, 2).getValue();
      const rangeLinha = classSheet.getRange(i, 1, 1, 11);
      if (pos === 1 || pos === 2) {
        rangeLinha.setBackground(CORES.successBg);
      } else if (pos === 4) {
        rangeLinha.setBackground(CORES.dangerBg);
      } else {
        rangeLinha.setBackground("#FFFFFF");
      }
    }
  }
}

/**
 * Atualiza o Painel (Dashboard) com os dados mais recentes.
 */
function atualizarPainel() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const painelSheet = ss.getSheetByName("PAINEL");
  const jogosSheet = ss.getSheetByName("JOGOS");
  const classSheet = ss.getSheetByName("CLASSIFICAÇÃO");
  const mataMataSheet = ss.getSheetByName("MATA-MATA");
  
  // 1. Atualizar Próximos Jogos no Painel
  const numJogos = jogosSheet.getLastRow();
  if (numJogos > 1) {
    const jogos = jogosSheet.getRange(2, 1, numJogos - 1, 11).getValues();
    
    // Filtrar jogos agendados ou ao vivo e pegar os primeiros 5
    const prox5 = jogos.filter(j => j[8] === "Agendado" || j[8] === "Ao Vivo").slice(0, 5);
    
    const prox5Rows = prox5.map(j => {
      const placar = j[8] === "Ao Vivo" || j[8] === "Finalizado" ? `${j[5]} x ${j[6]}` : "vs";
      return [j[0], j[1], j[2], j[4], placar, j[7], j[8], j[9]];
    });
    
    // Limpar os slots antigos
    painelSheet.getRange("B13:I17").clearContent();
    
    if (prox5Rows.length > 0) {
      painelSheet.getRange(13, 2, prox5Rows.length, 8).setValues(prox5Rows);
      
      // Aplicar formatação condicional/estilos de status
      for (let i = 0; i < prox5Rows.length; i++) {
        const rowNum = 13 + i;
        const status = prox5Rows[i][6];
        const celulaStatus = painelSheet.getRange(rowNum, 8);
        if (status === "Ao Vivo") {
          celulaStatus.setBackground(CORES.liveBg).setFontColor(CORES.liveText).setFontWeight("bold");
        } else {
          celulaStatus.setBackground("#FFFFFF").setFontColor(CORES.textDark).setFontWeight("normal");
        }
      }
    }
  }

  // 2. Atualizar todos os grupos (A a L) resumidos
  const numClass = classSheet.getLastRow();
  if (numClass > 1) {
    const classificacao = classSheet.getRange(2, 1, numClass - 1, 11).getValues();
    const gruposLetras = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"];
    const formatarResumo = (sel) => [sel[1], sel[2], sel[9], sel[10]]; // Pos, Seleção, SG, PTS
    
    gruposLetras.forEach((letra, index) => {
      const isColEsquerda = (index % 2 === 0);
      const colStart = isColEsquerda ? 2 : 7;
      const rowStart = 20 + Math.floor(index / 2) * 7;
      
      const grupoDados = classificacao.filter(c => c[0] === `Grupo ${letra}`).slice(0, 4);
      if (grupoDados.length > 0) {
        const rowsToSet = grupoDados.map(formatarResumo);
        painelSheet.getRange(rowStart + 2, colStart, rowsToSet.length, 4).setValues(rowsToSet);
      }
    });
  }

  // 3. Atualizar Finais no Painel
  const numMataMata = mataMataSheet.getLastRow();
  if (numMataMata > 1) {
    const mataMata = mataMataSheet.getRange(2, 1, numMataMata - 1, 8).getValues();
    
    // Semifinais
    const semis = mataMata.filter(m => m[0] === "Semifinal");
    if (semis.length >= 2) {
      painelSheet.getRange("G7:I7").setValue(`${semis[0][2]} (${semis[0][3]}) x (${semis[0][4]}) ${semis[0][5]}`);
      painelSheet.getRange("K7:L7").setValue(`${semis[1][2]} (${semis[1][3]}) x (${semis[1][4]}) ${semis[1][5]}`);
    }
    
    // Final e Campeão
    const finalJogo = mataMata.find(m => m[0] === "Final");
    if (finalJogo) {
      painelSheet.getRange("G8:I8").setValue(`${finalJogo[2]} (${finalJogo[3]}) x (${finalJogo[4]}) ${finalJogo[5]}`);
      if (finalJogo[6]) {
        painelSheet.getRange("K8:L8").setValue(`🏆 ${finalJogo[6]}`).setBackground(CORES.accentLight).setFontColor(CORES.successText);
      }
    }
  }
}

/**
 * Limpa todos os dados de jogos, classificações e mata-mata para recomeçar.
 */
function limparDados() {
  const ui = SpreadsheetApp.getUi();
  const resposta = ui.alert(
    "🧹 Limpar Dados?",
    "Você tem certeza que deseja apagar todos os jogos, classificações e resultados?",
    ui.ButtonSet.YES_NO
  );
  
  if (resposta === ui.Button.YES) {
    setupPlanilha();
    SpreadsheetApp.getUi().alert("Dados limpos e planilha reconfigurada!");
  }
}

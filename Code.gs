/**
 * @OnlyCurrentDoc
 */

// --------------- CONSTANTES DE CONFIGURAÇÃO ---------------
// Define a aba padrão para novos registros em [year]
const DEFAULT_SHEET_FOR_REGISTRATION = "2026"; 

// --------------- FUNÇÕES DE INTERFACE DO UTILIZADOR ---------------
function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('Controle de Atendimento')
      .addItem('Novo Atendimento', 'showSidebar')
      .addSeparator()
      .addItem('Análise de Conversão', 'showAnalysisSidebar')
      .addItem('Análise de Status', 'showStatusAnalysisSidebar')
      .addToUi();
}

/**
 * Exibe a barra lateral de Cadastro.
 */
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
      .setTitle('Novo Atendimento')
      .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Exibe a barra lateral de Análise de Conversão.
 */
function showAnalysisSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('AnalysisSidebar')
      .setTitle('Análise de Conversão')
      .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Exibe a barra lateral de Análise de Status.
 */
function showStatusAnalysisSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('StatusAnalysisSidebar')
      .setTitle('Análise de Status')
      .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

// --------------- FUNÇÕES DE ANÁLISE (SUPORTE MULTI-ANO) ---------------

/**
 * Calcula a contagem de cada status por mês e ano selecionados.
 */
function calculateStatusCount(selectedMonth, selectedYear) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dataSheet = ss.getSheetByName(selectedYear);
    if (!dataSheet) throw new Error(`A aba "${selectedYear}" não foi encontrada.`);

    const data = dataSheet.getDataRange().getValues();
    const statusCounts = { 'Em negociação': 0, 'Matriculou': 0, 'Não matriculou': 0 };
    let totalAtendimentosMes = 0;

    const COL_MES = 1;
    const COL_STATUS = 2;

    for (let i = 1; i < data.length; i++) {
      if (data[i][COL_MES] === selectedMonth) {
        totalAtendimentosMes++;
        const status = data[i][COL_STATUS];
        if (status in statusCounts) statusCounts[status]++;
      }
    }

    if (totalAtendimentosMes === 0) return `Nenhum atendimento em ${selectedMonth} de ${selectedYear}.`;
    
    const resultData = [
      ['Status', 'Quantidade'],
      ['Em negociação', statusCounts['Em negociação']],
      ['Matriculou', statusCounts['Matriculou']],
      ['Não matriculou', statusCounts['Não matriculou']],
      ['', ''],
      ['Total no Mês (' + selectedYear + ')', totalAtendimentosMes]
    ];

    const resultSheetName = `Status - ${selectedMonth} ${selectedYear}`;
    let resultSheet = ss.getSheetByName(resultSheetName) || ss.insertSheet(resultSheetName);
    resultSheet.clear();
    resultSheet.getRange(1, 1, resultData.length, 2).setValues(resultData);
    resultSheet.getRange("A1:B1").setFontWeight("bold");
    resultSheet.getRange(resultData.length, 1, 1, 2).setFontWeight("bold");
    resultSheet.autoResizeColumns(1, 2);
    ss.setActiveSheet(resultSheet);

    return `Análise concluída com sucesso!`;
  } catch (e) { throw new Error(e.message); }
}

/**
 * Calcula a taxa de conversão por tipo de atendimento por mês e ano.
 */
function calculateConversionRate(selectedMonth, selectedYear) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dataSheet = ss.getSheetByName(selectedYear);
    if (!dataSheet) throw new Error(`A aba "${selectedYear}" não foi encontrada.`);

    const data = dataSheet.getDataRange().getValues();
    const stats = {};
    const COL_MES = 1;
    const COL_STATUS = 2;
    const COL_TIPO = 10;

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[COL_MES] === selectedMonth && row[COL_TIPO]) {
        const tipo = row[COL_TIPO];
        if (!stats[tipo]) stats[tipo] = { total: 0, matriculados: 0 };
        stats[tipo].total++;
        if (row[COL_STATUS] === 'Matriculou') stats[tipo].matriculados++;
      }
    }

    const resultData = [['Tipo de Atendimento', 'Total', 'Matrículas', 'Conversão (%)']];
    for (const tipo in stats) {
      const { total, matriculados } = stats[tipo];
      resultData.push([tipo, total, matriculados, total > 0 ? matriculados / total : 0]);
    }

    if (resultData.length === 1) return `Sem dados de conversão para ${selectedMonth} de ${selectedYear}.`;

    const resultSheetName = `Conversão - ${selectedMonth} ${selectedYear}`;
    let resultSheet = ss.getSheetByName(resultSheetName) || ss.insertSheet(resultSheetName);
    resultSheet.clear();
    resultSheet.getRange(1, 1, resultData.length, 4).setValues(resultData);
    resultSheet.getRange(2, 4, resultData.length - 1, 1).setNumberFormat('0.00%');
    resultSheet.getRange("A1:D1").setFontWeight("bold");
    resultSheet.autoResizeColumns(1, 4);
    ss.setActiveSheet(resultSheet);

    return `Relatório gerado com sucesso!`;
  } catch (e) { throw new Error(e.message); }
}

// --------------- LÓGICA DE CADASTRO ---------------

function processFormData(formData) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DEFAULT_SHEET_FOR_REGISTRATION);
    if (!sheet) throw new Error(`A aba "${DEFAULT_SHEET_FOR_REGISTRATION}" não existe.`);
    
    sheet.insertRowBefore(2);
    const dataObj = formData.data ? new Date(formData.data + "T00:00:00") : new Date();
    const nomeMes = dataObj.toLocaleString('pt-BR', { month: 'long' });
    const nomeMesCapitalizado = nomeMes.charAt(0).toUpperCase() + nomeMes.slice(1);
    const previsaoNivelTexto = calcularPrevisao(formData.idade, formData.anoEscolar);
    
    const rowData = [
      dataObj, 
      nomeMesCapitalizado, 
      formData.status || 'Em negociação',
      formData.nomeCompleto, 
      formData.telefone, 
      formData.idade || '',
      formData.anoEscolar || '', 
      previsaoNivelTexto, 
      formData.consultor || '',
      formData.atendente || '', 
      formData.tipoAtendimento || '',
      formData.voucher || '', 
      'Escolher', 
      '', 
      formData.observacao || ''
    ];
    sheet.getRange(2, 1, 1, rowData.length).setValues([rowData]);
    sheet.getRange(2, 1).setNumberFormat("dd/MM/yyyy");
    
    return `Cadastro realizado na aba ${DEFAULT_SHEET_FOR_REGISTRATION}!`;
  } catch (e) { throw new Error(e.message); }
}

// --------------- GATILHOS E AUXILIARES ---------------

function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  
  if (!sheetName.match(/^\d{4}$/)) return;

  const editedRow = range.getRow();
  const editedCol = range.getColumn();
  if (editedRow > 1 && (editedCol === 6 || editedCol === 7)) { // Coluna F ou G
    const idade = sheet.getRange(editedRow, 6).getValue();
    const anoEscolar = sheet.getRange(editedRow, 7).getValue();
    const previsaoNivelTexto = calcularPrevisao(idade, anoEscolar);
    sheet.getRange(editedRow, 8).setValue(previsaoNivelTexto);
  }
}

function getNivelPorIdade(idade) {
  if (idade === null || idade === undefined || idade === '') return "Idade não informada";
  const n = Number(idade);
  if (isNaN(n)) return "Idade inválida";
  if (n < 3) return "Sem Nível";
  if (n <= 4) return "Yard";
  if (n <= 6) return "Preschool";
  if (n <= 8) return "Young Kids";
  if (n <= 10) return "KIDS";
  if (n === 11) return "Teens";
  if (n === 12) return "Consultar Coordenação";
  return "A1 Fly";
}

function getNivelPorAnoEscolar(anoEscolar) {
  if (!anoEscolar) return "Ano escolar não informado";
  const niveis = {
    "Educação Infantil": "Preschool 1 ou 2",
    "1º Fundamental": "Preschool 3",
    "2º Fundamental": "Young Kids 1 ou 2",
    "3º Fundamental": "Young Kids 3",
    "4º Fundamental": "KIDS",
    "5º Fundamental": "KIDS",
    "6º Fundamental": "Teens",
    "7º Fundamental": "Teens",
    "8º Fundamental ou superior": "A1 Fly"
  };
  return niveis[anoEscolar] || "Não classificado";
}

function calcularPrevisao(idade, anoEscolar) {
  const nIdade = getNivelPorIdade(idade);
  const nAno = getNivelPorAnoEscolar(anoEscolar);
  if (nIdade === nAno && !nIdade.includes("não informado")) return nIdade;
  const partes = [];
  if (idade || idade === 0) partes.push(`Por idade: ${nIdade}`);
  if (anoEscolar) partes.push(`Por Ano escolar: ${nAno}`);
  return partes.join(', ') || "Informações insuficientes";
}
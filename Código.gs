function doGet() {
  var userEmail = Session.getActiveUser().getEmail();
  var template = HtmlService.createTemplateFromFile('Index');
  template.userEmail = userEmail; // Passa o e-mail para o HTML
  
  return template.evaluate()
    .setTitle('Multiclinic - Gestão')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function salvarDados(obj) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Respostas ao formulário 1");
  
  if (!sheet) {
    sheet = ss.insertSheet("Respostas ao formulário 1");
    sheet.appendRow(["Timestamp", "E-mail Usuário", "Data/Hora Consulta", "Paciente", "Profissional", "Convênio", "Valor Pago", "Serviços", "Nº Procedimento", "Nº Solicitação"]);
  }

  var emailLogado = Session.getActiveUser().getEmail();
  var valorNumerico = parseFloat(obj.valor) || 0;

// Carimbo de data/hora	Endereço de e-mail	Data da consulta	Serviços	Qual profissional?	Convenio	Nome paciente	Número procedimento	Valor pago	Número Solicitação
  sheet.appendRow([
    new Date(),           
    emailLogado,         
    obj.dataHora.replace("T", " "), 
    obj.servicos,         
    obj.profissional, 
    obj.convenio,         
    obj.paciente,             
    obj.numProc,          
    valorNumerico,        
    obj.numSol            
  ]);
  
  return "Sucesso";
}

function obterResumo() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Respostas ao formulário 1");
  if (!sheet) return { dia: "R$ 0,00", mes: "R$ 0,00", qtd: 0 };

  var rows = sheet.getDataRange().getValues();
  var hoje = new Date();
  var totalDia = 0;
  var totalMes = 0;
  var atendimentosDia = 0;

  for (var i = 1; i < rows.length; i++) {
    var dataRegistro = new Date(rows[i][2]); 
    var valor = parseFloat(rows[i][8]) || 0; 

    if (dataRegistro.getMonth() === hoje.getMonth() && dataRegistro.getFullYear() === hoje.getFullYear()) {
      totalMes += valor;
      if (dataRegistro.getDate() === hoje.getDate()) {
        totalDia += valor;
        atendimentosDia++;
      }
    }
  }

  return {
    dia: totalDia.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    mes: totalMes.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    qtd: atendimentosDia
  };
}
function doGet(e) {
  var userEmail = Session.getActiveUser().getEmail();
  var page = (e && e.parameter && e.parameter.page) || 'index';
  var template = HtmlService.createTemplateFromFile(page === 'month' ? 'Month' : 'Index');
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

  // Ordem do cabeçalho da planilha:
  // 1. Carimbo de data/hora
  // 2. Endereço de e-mail
  // 3. Data da consulta
  // 4. Serviços
  // 5. Qual profissional?
  // 6. Convenio
  // 7. Nome paciente
  // 8. Número procedimento
  // 9. Valor pago
  // 10. Número Solicitação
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
  if (!sheet) return { dia: "R$ 0,00", qtd: 0, horas: Array(24).fill(0) };

  var rows = sheet.getDataRange().getValues();
  var hoje = new Date();
  var totalDia = 0;
  var atendimentosDia = 0;
  var horas = Array(24).fill(0);

  for (var i = 1; i < rows.length; i++) {
    var dataRegistro = new Date(rows[i][2]);
    if (isNaN(dataRegistro.getTime())) continue;

    if (dataRegistro.getFullYear() === hoje.getFullYear() && dataRegistro.getMonth() === hoje.getMonth() && dataRegistro.getDate() === hoje.getDate()) {
      var valor = parseFloat(rows[i][8]) || 0;
      totalDia += valor;
      atendimentosDia++;
      horas[dataRegistro.getHours()] = (horas[dataRegistro.getHours()] || 0) + 1;
    }
  }

  return {
    dia: totalDia.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    qtd: atendimentosDia,
    horas: horas
  };
}

function obterResumoDia(dataISO) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Respostas ao formulário 1");
  if (!sheet) return { dia: "R$ 0,00", qtd: 0, horas: Array(24).fill(0) };

  var rows = sheet.getDataRange().getValues();
  var target = null;
  if (!dataISO) {
    var hoje = new Date();
    target = { year: hoje.getFullYear(), month: hoje.getMonth(), day: hoje.getDate() };
  } else {
    var parts = dataISO.split('-');
    var ano = parseInt(parts[0], 10);
    var mes = parseInt(parts[1], 10) - 1;
    var dia = parseInt(parts[2], 10);
    if (isNaN(ano) || isNaN(mes) || isNaN(dia)) {
      var hoje2 = new Date();
      target = { year: hoje2.getFullYear(), month: hoje2.getMonth(), day: hoje2.getDate() };
    } else {
      target = { year: ano, month: mes, day: dia };
    }
  }

  var totalDia = 0;
  var qtd = 0;
  var horas = Array(24).fill(0);

  for (var i = 1; i < rows.length; i++) {
    var dataRegistro = new Date(rows[i][2]);
    if (isNaN(dataRegistro.getTime())) continue;
    if (dataRegistro.getFullYear() === target.year && dataRegistro.getMonth() === target.month && dataRegistro.getDate() === target.day) {
      var valor = parseFloat(rows[i][8]) || 0;
      totalDia += valor;
      qtd++;
      horas[dataRegistro.getHours()] = (horas[dataRegistro.getHours()] || 0) + 1;
    }
  }

  return {
    dia: totalDia.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    qtd: qtd,
    horas: horas
  };
}

function obterResumoMes(mesAno) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Respostas ao formulário 1");
  var hoje = new Date();
  var defaultMesAno = hoje.getFullYear() + '-' + String(hoje.getMonth() + 1).padStart(2, '0');
  var selecionado = mesAno || defaultMesAno;
  var partes = selecionado.split('-');
  var ano = parseInt(partes[0], 10);
  var mes = parseInt(partes[1], 10) - 1;
  if (isNaN(ano) || isNaN(mes)) {
    ano = hoje.getFullYear();
    mes = hoje.getMonth();
  }

  var totalMes = 0;
  var qtdMes = 0;
  var dias = {};

  if (sheet) {
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var dataRegistro = new Date(rows[i][2]);
      if (isNaN(dataRegistro.getTime())) continue;
      if (dataRegistro.getFullYear() === ano && dataRegistro.getMonth() === mes) {
        var valor = parseFloat(rows[i][8]) || 0;
        totalMes += valor;
        qtdMes++;
        var diaNumero = dataRegistro.getDate();
        if (!dias[diaNumero]) {
          dias[diaNumero] = { qtd: 0, valor: 0 };
        }
        dias[diaNumero].qtd += 1;
        dias[diaNumero].valor += valor;
      }
    }
  }

  var ultimoDia = new Date(ano, mes + 1, 0).getDate();
  var detalhes = [];
  for (var d = 1; d <= ultimoDia; d++) {
    var diaData = new Date(ano, mes, d);
    var diaFormatado = Utilities.formatDate(diaData, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    var registro = dias[d] || { qtd: 0, valor: 0 };
    detalhes.push({
      dia: diaFormatado,
      qtd: registro.qtd,
      valor: registro.valor.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' })
    });
  }

  var mesesPt = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
  return {
    mes: mesesPt[mes] + ' de ' + ano,
    totalMes: totalMes.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' }),
    qtdMes: qtdMes,
    detalhes: detalhes
  };
}
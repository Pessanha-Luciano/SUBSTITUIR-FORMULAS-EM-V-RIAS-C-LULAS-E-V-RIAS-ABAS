function definirFormulaEmPlanilhas() {
  var pastaID = '1-v6fJjiyn-hj73y1MCIObtlYxfzSfGiJ'; // Substitua pelo ID da pasta que deseja pesquisar
  var pasta = DriveApp.getFolderById(pastaID);
  var planilhas = pasta.getFilesByType(MimeType.GOOGLE_SHEETS);
  
  while (planilhas.hasNext()) {
    var planilha = SpreadsheetApp.open(planilhas.next());
    var abasParaDefinirFormula = ['DIARIO_2_BI', 'DIARIO_3_BI', 'DIARIO_4_BI', 'DIARIO_REPOSIÇÃO'];
    
    abasParaDefinirFormula.forEach(function(aba) {
      var planilhaAba = planilha.getSheetByName(aba);
      if (planilhaAba) {
        planilhaAba.getRange('D19').clearContent();
        planilhaAba.getRange('D20').setFormula('={DIARIO_1_BI!D20:G69}');
      }
    });

    var planilhaAbaVistos = planilha.getSheetByName('VISTOS');
    if (planilhaAbaVistos) {
      planilhaAbaVistos.getRange('D10').clearContent();
      planilhaAbaVistos.getRange('D11').setFormula('={DIARIO_1_BI!D20:G69}');
    }
    
    var planilhaAbaInconsistencias = planilha.getSheetByName('INCONSISTÊNCIAS');
    if (planilhaAbaInconsistencias) {
      planilhaAbaInconsistencias.getRange('E9').clearContent();
      planilhaAbaInconsistencias.getRange('E10').setFormula('={DIARIO_1_BI!D20:G69}');
    }
    
    var planilhaAbaDiario4BI = planilha.getSheetByName('DIARIO_4_BI');
    if (planilhaAbaDiario4BI) {
      planilhaAbaDiario4BI.getRange('DG19').clearContent();
      planilhaAbaDiario4BI.getRange('DG20').setFormula('={DIARIO_1_BI!D20:G69}');
    }
  }
}

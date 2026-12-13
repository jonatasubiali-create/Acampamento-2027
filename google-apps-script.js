// ============================================================================
// Google Apps Script - Integração Formulário -> Google Planilhas
// Cole este código em: Planilha Google > Extensões > Apps Script
// Depois clique em: Implantar > Nova implantação > App da Web
// Acesso: "Qualquer pessoa" -> Copie a URL gerada e cole em GOOGLE_SCRIPT_URL no index.html
// ============================================================================

function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Inscricoes') || ss.insertSheet('Inscricoes');

    // Cria o cabeçalho automaticamente se a planilha estiver vazia
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Data/Hora',
        'Nome Completo',
        'Idade',
        'WhatsApp',
        'Igreja / Distrito',
        'Restrições Alimentares',
        'Qtd Adulto',
        'Qtd Criança',
        'Qtd Day Use',
        'Total (R$)',
        'Forma de Pagamento',
        'Equipe',
        'Código Comprovante',
        'Status Pagamento'
      ]);
      sheet.getRange(1, 1, 1, 14).setFontWeight('bold');
    }

    const data = JSON.parse(e.postData.contents);
    const lista = Array.isArray(data.participantes) && data.participantes.length > 0
      ? data.participantes
      : [{
          nome: data.nome || '',
          idade: data.idade || '',
          whatsapp: data.whatsapp || '',
          igreja: data.igreja || '',
          restricoes: data.restricoes || 'Nenhuma',
          tipo: 'Principal'
        }];

    lista.forEach((p, index) => {
      sheet.appendRow([
        new Date(),
        p.nome || '',
        p.idade || '',
        p.whatsapp || '',
        p.igreja || '',
        p.restricoes || 'Nenhuma',
        index === 0 ? (data.qtdAdulto || 0) : 0,
        index === 0 ? (data.qtdCrianca || 0) : 0,
        index === 0 ? (data.qtdDayUse || 0) : 0,
        index === 0 ? (data.total || 0) : 0,
        index === 0 ? (data.pagamento || '') : `Acompanhante (${data.codigo || ''})`,
        data.equipe || '',
        data.codigo || '',
        'Pendente'
      ]);
    });

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', message: 'Inscrição salva com sucesso!' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

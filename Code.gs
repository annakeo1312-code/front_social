const SHEET_NAME = 'Ответы';

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);

    const headers = [
      'Дата отправки',
      'Удобство (1–5)',
      'Понятность интерфейса',
      'Технические ошибки',
      'Общая оценка (1–5)',
      'Недостающие функции',
      'Что стоит улучшить',
      'Помощь при приготовлении',
      'Изменения в рецептах',
      'Дополнительные комментарии'
    ];

    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length)
        .setFontWeight('bold')
        .setBackground('#eaf1e6');
    }

    sh.appendRow([
      d.submitted_at ? new Date(d.submitted_at) : new Date(),
      d.convenience || '',
      d.interface || '',
      d.technical_errors || '',
      d.overall_rating || '',
      d.missing_features || '',
      d.improve_features || '',
      d.cooking_aids || '',
      d.recipe_changes || '',
      d.extra_comments || ''
    ]);

    return ContentService.createTextOutput('OK');
  } catch (err) {
    return ContentService.createTextOutput('ERROR: ' + err);
  }
}

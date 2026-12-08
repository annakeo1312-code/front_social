const SHEET_NAME = 'Ответы';
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    const headers = ['Дата и время','Удобство','Понятность интерфейса','Технические ошибки','Общая оценка','Используемые функции','Недостающие функции','Идеи по функциям','Ненужные функции','Понятность рецептов','Информация об ингредиентах','Помощь при приготовлении','Изменения рецептов','Навигация','Читаемость','Отзыв о дизайне','Сложные разделы','Были ли ошибки','Описание ошибок','Медленные элементы','Желаемая функция','Что исправить первым','Идеальное приложение','Дополнительные комментарии','Имя','Устройство','Частота использования'];
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers); sh.setFrozenRows(1);
      sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#eaf1e6');
    }
    sh.appendRow([new Date(),d.convenience||'',d.interface||'',d.technical_errors||'',d.overall_rating||'',d.used_features||'',d.missing_features||'',d.feature_ideas||'',d.unnecessary_features||'',d.recipe_clarity||'',d.ingredients_info||'',d.cooking_aids||'',d.recipe_changes||'',d.navigation||'',d.readability||'',d.design_feedback||'',d.difficult_sections||'',d.found_bugs||'',d.bug_details||'',d.slow_elements||'',d.most_wanted||'',d.fix_first||'',d.ideal_app||'',d.extra_comments||'',d.tester_name||'',d.device||'',d.usage_frequency||'']);
    return ContentService.createTextOutput('OK');
  } catch(err) { return ContentService.createTextOutput('ERROR: '+err); }
}
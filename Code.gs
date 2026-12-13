function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('選手コンディション管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include_(fileName) {
  return HtmlService.createHtmlOutputFromFile(fileName).getContent();
}

function isBootstrapSetupAvailable_() {
  const properties = PropertiesService.getScriptProperties();
  const spreadsheetId = properties.getProperty(DATABASE_PROPERTY_KEY_);
  if (!spreadsheetId ||
      !properties.getProperty(AUTH_BOOTSTRAP_PROPERTY_)) {
    return false;
  }
  const usersSheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName('Users');
  if (!usersSheet) {
    throw new Error('Usersシートがありません。initializeDatabase_ を実行してください。');
  }
  return usersSheet.getLastRow() <= 1;
}

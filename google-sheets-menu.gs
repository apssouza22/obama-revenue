function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('My Tools')
    .addItem('Run My Function', 'myFunction')
    .addSeparator()
    .addItem('Another Action', 'anotherFunction')
    .addToUi();
}

function myFunction() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  sheet.getRange('A1').setValue('Hello from Apps Script!');
  SpreadsheetApp.getUi().alert('Done!');
}

function anotherFunction() {
  SpreadsheetApp.getUi().alert('Another action executed!');
}

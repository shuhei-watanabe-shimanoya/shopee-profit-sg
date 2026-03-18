function onOpen(e) {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('メニュー')
    .addItem('データ入力', 'sg_2024')
    .addItem('コスト算出用集計', 'setFormulasAndFormat')
    .addItem('myincome送料更新', 'updateSLS_andHighlight_keepGray')
    .addToUi();
}

function sg_2024() {
  shopee.sg_2024();
}

function setFormulasAndFormat() {
  shopee.setFormulasAndFormat(); 
}

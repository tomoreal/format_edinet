function formationEdinetData(){
  var spreadsheet = SpreadsheetApp;
  var sheet = SpreadsheetApp.getActiveSheet();

  //△を-に置換（「△は」の△以外）
  var textFinder = sheet.createTextFinder("△(?!は)").useRegularExpression(true);
  var result = textFinder.replaceAllWith('-');

  //※印からnonbreak spaceまでを削除
  var textFinder = sheet.createTextFinder("[※*＊][０-９0-9,、，※]*" + '\xa0').useRegularExpression(true);
  var result = textFinder.replaceAllWith('');

  //※印に続く数字を削除
  var textFinder = sheet.createTextFinder("[※*＊][０-９0-9,、，※]*").useRegularExpression(true);
  var result = textFinder.replaceAllWith('');

  //「－」だけのセルを空白にする
  var textFinder = sheet.createTextFinder("[-－―]").useRegularExpression(true).matchEntireCell(true);
  var result = textFinder.replaceAllWith('');

  //全体を選択し、フォントサイズを10pointにする。
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).activate();
  spreadsheet.getActiveRangeList().setFontSize(10);
}

//ファイルを開いた際に、メニューを追加する
function onOpen() {
  var arr = [
    {name: "有報データ整形", functionName: "formationEdinetData"},
  ];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.addMenu("マイメニュー", arr);
}

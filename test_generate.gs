function rangeSelection() {
  var ope_sheet =  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("操作部");
  var manage_sheet =  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("管理用");
  var rd_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("乱数");
  var lastrow = manage_sheet.getLastRow();
  rd_sheet.clear()//乱数シートの初期化
  var words = [];
  var count = 0;
  var levels = [];
  //チェックされたレベルの確認
  for(let l = 0;l<6;l++){
    if(ope_sheet.getRange(2+l,2).getValue()){
      levels[count] = l+1;
      count += 1;
    }
  }
  //該当するワードの抽出して、乱数シートに記載
  count = 0;
  for(let i = 1;i<lastrow-1;i++){
    if(levels.includes((manage_sheet.getRange(i+2,4).getValue()))){
      words[count] = manage_sheet.getRange(i+2,1,1,3).getValues().flat();
      words[count][1] = "'"+words[count][1]
      count += 1;
    }
  }
  console.log(words.length);
  rd_sheet.getRange(1,1,words.length,words[0].length).setValues(words);
}

function select_words(select) {
  var rd_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("乱数");
  var words = rd_sheet.getDataRange().getValues();
  var total = words.reduce((sum,item) => sum + item[2],0);
  var rd;
  var cweight;
  var selected_words = []
  for(let s = 0;s<select;s++){
    total = words.reduce((sum,item) => sum + item[2],0);
    rd = Math.random() * total;
    cweight = 0;
    for(let i = 0;i<words.length;i++){
      cweight += words[i][2];
      if(rd < cweight){
        selected_words[s] = words[i].splice(0,2);
        words.splice(i,1);
        break;
      }
    }
  }
  return selected_words
}

function test_answer(){
  var test_sheet =  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("テスト");
  var answer_sheet =  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("解答");
  var renew_weight_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("記入");
  var words = select_words(30);
  var words_count = 30
  var indexes = Array.from({ length: 30 }, (_, i) => ["'("+(i+1)+")"])
  test_sheet.getRange(2,1,words_count,2).setValues(words)
  test_sheet.getRange(2,1,words_count,1).setValues(indexes)
  answer_sheet.getRange(2,1,words_count,2).setValues(words)
  answer_sheet.getRange(2,1,words_count,1).setValues(indexes)
  renew_weight_sheet.getRange(2,1,words_count,2).setValues(words)  
  renew_weight_sheet.getRange(2,1,words_count,1).setValues(indexes)
  renew_weight_sheet.getRange(2,3,30,1).uncheck()
  japanese_meanings = meanings(words)
  japanese_meanings = japanese_meanings.map(entry =>
    [entry.map(([pos, words]) => `${pos}：${words.join("・")}`).join("\n")]
  );
  answer_sheet.getRange(2,3,30,1).setValues(japanese_meanings)


}
function transformStructure(data) {
    return data.map(group => {
        const grouped = {};

        group.forEach(([pos, word]) => {
            if (!grouped[pos]) {
                grouped[pos] = [];
            }
            grouped[pos].push(word);
        });

        return Object.entries(grouped).map(([pos, words]) => [pos, words]);
    });
}
function meanings(words){
  var words_database_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("単語DB");
  var database = words_database_sheet.getDataRange().getValues();
  database.shift()
  var indexes = database.map(row => row[0])
  japanese_meanings = []
  //console.log(database)
  for(let i = 0;i<30;i++){
    word = words[i][1]
    number = words[i][0]
    word_index = []
    japanese_meaning = []
    indexes.forEach((value,index) => {
      if(value == number) word_index.push(index)
    })
    for(let j = 0;j<word_index.length;j++){
      japanese_meaning.push(database[word_index[j]].slice(2,4))
    }
    japanese_meanings.push(japanese_meaning)
  }
  japanese_meanings = transformStructure(japanese_meanings)
  return japanese_meanings
    
}

function renew_weight(){
  var renew_weight_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("記入");
  var manage_sheet =  SpreadsheetApp.getActiveSpreadsheet().getSheetByName("管理用");
  var manage_database = manage_sheet.getDataRange().getValues()
  var words = renew_weight_sheet.getRange(2,2,30,1).getValues().flat()
  const wordsMap = new Map(manage_database.map(row => [row[1], row[0]]));
  const indices = words.map(word => [wordsMap.get(word) ?? -1]);
  for(let i = 0;i<30;i++){
    weight = manage_sheet.getRange(indices[i][0]+1,3).getValue()
    if(renew_weight_sheet.getRange(2+i,3).getValue()){
      weight = weight - 0.2
    }else{
      weight++
    }
    if(weight < 0){
      weight = 0
    }
    manage_sheet.getRange(indices[i][0]+1,3).setValue(weight)
  }

  
}

function exportSelectedSheetsAsPDF() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var spreadsheetId = spreadsheet.getId();
  var sheetName = spreadsheet.getName(); // スプレッドシート名

  // **ここで出力したいシートを指定**
  var selectedSheetNames = ["テスト", "解答"]; // 例としてSheet1とSheet3を指定
  
  var sheets = spreadsheet.getSheets();
  
  // 指定したシートのIDを取得
  var selectedGids = sheets
    .filter(sheet => selectedSheetNames.includes(sheet.getName()))
    .map(sheet => "&gid=" + sheet.getSheetId())
    .join(""); // シートIDを結合

  if (selectedGids.length === 0) {
    Logger.log("指定したシートが見つかりません。");
    return;
  }

  // PDFのエクスポートURL（指定シートのみ）
  var url = "https://docs.google.com/spreadsheets/d/" + spreadsheetId +
            "/export?format=pdf" + // PDF形式
            selectedGids + // 指定したシートIDを追加
            "&portrait=true" + // 縦向き
            "&fitw=true" + // ページ幅にフィット
            "&gridlines=true" + // グリッド線を表示
            "&printtitle=false" + // シート名を非表示
            "&title=" + encodeURIComponent(sheetName); // スプレッドシート名をタイトルとして設定

  var token = ScriptApp.getOAuthToken();
  var options = {
    headers: {
      'Authorization': 'Bearer ' + token
    }
  };

  // PDFを取得
  var response = UrlFetchApp.fetch(url, options);
  var pdfBlob = response.getBlob().setName(sheetName + "_selected.pdf");

  // PDFをGoogleドライブに保存
  var folder = DriveApp.getRootFolder(); // ルートフォルダ
  var file = folder.createFile(pdfBlob);

  Logger.log("PDF作成完了: " + file.getUrl());
}

function onEdit(e){
  var ope_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("操作部");
  var renew_weight_sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("記入");
  if(ope_sheet.getRange(9,2).getValue()){
    rangeSelection()
    test_answer()
    //exportSelectedSheetsAsPDF()
    ope_sheet.getRange(9,2).uncheck();
  }
  if(renew_weight_sheet.getRange(3,4).getValue()){
    renew_weight()
    renew_weight_sheet.getRange(3,4).uncheck()
  }
}
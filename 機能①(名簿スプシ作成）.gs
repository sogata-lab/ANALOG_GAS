/**
 * 本日の日付から三日後の研修をマスタから探し、名簿作成シートに転記し、
 * テンプレのコピーを作成し、研修名をタイトルにするGAS
 */


function createRostersFromMaster() {
  // ==========================================
  // 1. 設定情報（各種IDの定義）
  // ==========================================
  const SPREADSHEET_ID = '1kyjwa7piUhw_pVCpdgIDGGMVag3ocQevWHX2uSwcR8A';
  const TEMPLATE_FILE_ID = '1OY87GKbtTVIcDhryn8aUeNRrSyM4UCIcEn93WyojnxQ';
  const FOLDER_ID = '19KxszK-5Hh5_e0RKnPeopquEFvsbkTEI';//テスト用
  
  // ==========================================
  // 2. スプレッドシート・シートの取得と初期化
  // ==========================================
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sourceSheet = ss.getSheetByName('マスタ');
  const targetSheet = ss.getSheetByName('名簿作成');
  
  if (!sourceSheet || !targetSheet) {
    throw new Error('シートが見つかりません。「マスタ」または「名簿作成」のシート名を確認してください。');
  }

  // 「名簿作成」シートの2行目以降にある古いデータをクリア
  const targetLastRow = targetSheet.getLastRow();
  if (targetLastRow > 1) {
    targetSheet.getRange(2, 1, targetLastRow - 1, sourceSheet.getLastColumn()).clearContent();
  }
  
  // ==========================================
  // 3. 機能①：今日から3日後の行を抽出して貼り付け
  // ==========================================
  
  // 基準日（今日から3日前）の計算
  // ※ もし「今日から3日後（開催3日前）」を処理したい場合は、以下の「- 3」を「+ 3」に変更してください。
  const today = new Date();
  const targetDate = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 3);
  
  // マスタの全データを取得
  const sourceData = sourceSheet.getDataRange().getValues();
  const matchingRows = [];
  
  // 2行目（インデックス1）から順にループ処理
  for (let i = 1; i < sourceData.length; i++) {
    const row = sourceData[i];
    let dateVal = row[7]; // H列（日程）はインデックス7
    
    // セルが日付オブジェクトではなく文字列で入っていた場合の対策
    if (dateVal && !(dateVal instanceof Date)) {
      dateVal = new Date(dateVal);
    }
    
    // 年・月・日が完全に一致するかを判定
    if (dateVal instanceof Date && !isNaN(dateVal.getTime())) {
      if (dateVal.getFullYear() === targetDate.getFullYear() &&
          dateVal.getMonth() === targetDate.getMonth() &&
          dateVal.getDate() === targetDate.getDate()) {
        matchingRows.push(row);
      }
    }
  }
  
  // 該当する行がない場合はここで処理を終了
  if (matchingRows.length === 0) {
    const formattedDate = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy/MM/dd');
    Logger.log('対象日（' + formattedDate + '）に一致するデータは「マスタ」にありませんでした。');
    return;
  }
  
  // 「名簿作成」シートの2行目以降に該当データを貼り付け
  targetSheet.getRange(2, 1, matchingRows.length, matchingRows[0].length).setValues(matchingRows);
  Logger.log(matchingRows.length + '件のデータを「名簿作成」シートに貼り付けました。');

  // ==========================================
  // 4. 機能②：名簿作成シートのB列を基にテンプレをコピー
  // ==========================================
  const templateFile = DriveApp.getFileById(TEMPLATE_FILE_ID);
  const destinationFolder = DriveApp.getFolderById(FOLDER_ID);
  
  // 貼り付けた「名簿作成」シートのB列（2行目〜）から募集名を取得
  const copiedData = targetSheet.getRange(2, 2, matchingRows.length, 1).getValues();
  
  for (let j = 0; j < copiedData.length; j++) {
    const title = copiedData[j][0];
    
    if (title) {
      // テンプレを指定フォルダに、募集名をタイトルにしてコピー作成
      const copiedFile = templateFile.makeCopy(title, destinationFolder);
      
      // I列(9列目)に作成したファイルのIDを入力
      targetSheet.getRange(j + 2, 9).setValue(copiedFile.getId());
      
      Logger.log('コピーを作成しました: ' + title);
    }
  }
  
  Logger.log('すべての処理が正常に完了しました。');
}
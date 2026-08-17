
/**
 * 概要: キューシートから処理対象の行番号を取得し、
 *       研修キャンセル回答シートの対象行のステータス（J列）を「未処理」、
 *       処理日時（K列）を「実行日時」に更新後、処理した行番号をキューから消去するGAS。
 */

function processCancellationFalse() {
  // --- 設定値 ---
  // 研修キャンセル（回答）データ側のスプレッドシートIDとシート名
  const dataSpreadsheetId = '174BY3phMVY0lOCjx6xHl7h81YMGhxMtdVikMjvxXXyw';
  const dataSheetName = 'フォームの回答 1';
  
  // 処理対象行番号が記載されているスプレッドシートID（GAS実行ファイル側）
  const queueSpreadsheetId = '1SPrLcHvKKznmfHKYt-gCVALN8U5vowSrg0iKvWZITds';
  // -------------

  // 1. 行番号管理ファイルを開く
  const queueSs = SpreadsheetApp.openById(queueSpreadsheetId);
  // シート名指定がないため、最初のシートを対象とする
  const queueSheet = queueSs.getSheets()[0]; 
  
  // B列2行目以降のデータを取得
  const queueValues = queueSheet.getRange("B2:B").getValues();
  
  let targetRowNumber = null;
  let queueRowIndex = -1;

  // B列の中から一番上の「数字」を探す
  for (let i = 0; i < queueValues.length; i++) {
    const cellValue = queueValues[i][0];
    // 空白ではなく、数値として扱える場合
    if (cellValue !== "" && !isNaN(cellValue)) {
      targetRowNumber = Number(cellValue);
      // B2セルからの取得のため、スプレッドシート上の行番号は i + 2
      queueRowIndex = i + 2; 
      break; 
    }
  }

  // 処理すべき行番号がない場合は終了
  if (targetRowNumber === null) {
    Logger.log("処理対象の行番号がB列に見つかりませんでした。");
    return;
  }

  // 2. データ側のファイルを開く
  const dataSs = SpreadsheetApp.openById(dataSpreadsheetId);
  const dataSheet = dataSs.getSheetByName(dataSheetName);
  
  if (!dataSheet) {
    Logger.log("エラー: シート「" + dataSheetName + "」が見つかりません。");
    return;
  }

  // 現在の日時を取得
  const now = new Date();
  
  // 対象行番号のJ列(10列目)に「処理済み」、K列(11列目)に「日時」を書き込む
  // 1行にまとめるため、1行2列の範囲に対して一括でsetValue(s)することも可能ですが、
  // シンプルさと可読性を重視し個別に設定しています。
  dataSheet.getRange(targetRowNumber, 10).setValue("処理失敗");
  dataSheet.getRange(targetRowNumber, 11).setValue(now);

  // 3. 処理が終わったら、読み取った管理シートの行番号を削除（値を消去）する
  // ※行そのものを削除すると他の列のデータがズレる可能性があるため、対象セルのクリアのみ行います。
  queueSheet.getRange(queueRowIndex, 2).clearContent();
  
  Logger.log(targetRowNumber + "行目の処理が完了し、キューから削除しました。");
}
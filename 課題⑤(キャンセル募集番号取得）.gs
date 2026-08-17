/**
 * 研修キャンセルデータとANALOGマスタを突合し、
 * 条件に合致する募集番号をログに出力する処理
 * 毎日0:00に自動実行トリガーを人財大学の共有アカウントで設定する（タスク）
 */
function searchAndLogMasterNumber() {
  // === 設定値 ===
  const CANCEL_SS_ID = '174BY3phMVY0lOCjx6xHl7h81YMGhxMtdVikMjvxXXyw'; // 研修キャンセルシートID
  const MASTER_SS_ID = '1kyjwa7piUhw_pVCpdgIDGGMVag3ocQevWHX2uSwcR8A'; // ANALOGマスタシートID
  const LOG_SS_ID = '1SPrLcHvKKznmfHKYt-gCVALN8U5vowSrg0iKvWZITds'; // 【追加】行番号ログ出力先シートID
  
  Logger.log('===== 処理を開始します =====');
  
  try {
    // ----------------------------------------------------
    // 1. 研修キャンセルシートから前日のデータを取得
    // ----------------------------------------------------
    Logger.log('【1】研修キャンセルシートから前日のデータを検索します。');
    const cancelSs = SpreadsheetApp.openById(CANCEL_SS_ID);
    const cancelSheet = cancelSs.getSheetByName('フォームの回答 1');
    
    if (!cancelSheet) {
      Logger.log('エラー: 研修キャンセルシート「フォームの回答 1」が見つかりませんでした。処理を終了します。');
      return;
    }
    
    // データの一括取得
    const cancelData = cancelSheet.getDataRange().getValues(); // 日付判定用
    const cancelDisplayData = cancelSheet.getDataRange().getDisplayValues(); // 文字列取得用
    
    // 前日の日付情報を取得
    const yesterday = new Date();
    yesterday.setDate(yesterday.getDate() - 1);
    const yesterdayYear = yesterday.getFullYear();
    const yesterdayMonth = yesterday.getMonth();
    const yesterdayDate = yesterday.getDate();
    
    const targetRows = []; // 前日のデータがある行インデックスを格納
    
    // 1行目は見出し想定、2行目(インデックス1)から判定
    for (let i = 1; i < cancelData.length; i++) {
      const timestamp = cancelData[i][0]; // A列：タイムスタンプ
      
      // タイムスタンプがDateオブジェクトとして認識されている場合
      if (timestamp && timestamp instanceof Date) {
        if (timestamp.getFullYear() === yesterdayYear &&
            timestamp.getMonth() === yesterdayMonth &&
            timestamp.getDate() === yesterdayDate) {
          targetRows.push(i);
        }
      } 
      // 文字列として認識されている場合のフォールバック処理
      else if (timestamp && typeof timestamp === 'string') {
        const yesterdayStrSlash = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'yyyy/MM/dd');
        const yesterdayStrHyphen = Utilities.formatDate(yesterday, Session.getScriptTimeZone(), 'yyyy-MM-dd');
        if (timestamp.includes(yesterdayStrSlash) || timestamp.includes(yesterdayStrHyphen)) {
          targetRows.push(i);
        }
      }
    }
    
    if (targetRows.length === 0) {
      Logger.log('前日のキャンセルデータは見つかりませんでした。処理を終了します。');
      return;
    }
    
    Logger.log(` -> 前日のキャンセルデータを ${targetRows.length} 件検出しました。`);
    
    // ----------------------------------------------------
    // 2. ANALOGマスタシートおよびログ出力用シートからデータを取得
    // ----------------------------------------------------
    Logger.log('【2】ANALOGマスタシートと行番号ログシートのデータを取得します。');
    const masterSs = SpreadsheetApp.openById(MASTER_SS_ID);
    const masterSheet = masterSs.getSheetByName('マスタ');
    const targetSheet = masterSs.getSheetByName('キャンセル処理');
    
    // 【追加】行番号ログ出力用スプレッドシートを取得
    const logSs = SpreadsheetApp.openById(LOG_SS_ID);
    const logSheet = logSs.getSheets()[0]; // シート名指定がないため、1つ目のシートを利用する
    
    if (!masterSheet) {
      Logger.log('エラー: ANALOGマスタの「マスタ」が見つかりませんでした。処理を終了します。');
      return;
    }
    
    // データの一括取得（API呼び出し回数を減らし、高速化するため二次元配列で取得）
    const masterData = masterSheet.getDataRange().getDisplayValues();
    Logger.log(` -> マスタデータの総行数: ${masterData.length}行（見出し行含む）`);
    
    // ----------------------------------------------------
    // 3. マスタデータとの突き合わせ・書き込み処理
    // ----------------------------------------------------
    Logger.log('【3】マスタデータとの突合処理を開始します。');

    Logger.log(' -> 「キャンセル処理」シートの既存データをクリアします。');
    targetSheet.clearContents(); // セルの値（数式含む）のみをクリア、書式は残す
    
    let writeRow = 1; // キャンセル処理シートへの書き込み開始行
    
    // 【追加】ログ出力用シートのB列最終行を取得し、追記開始行（最小2行目）を決定
    const bColValues = logSheet.getRange("B:B").getValues();
    let logWriteRow = 2; // B列2行目から追記する
    for (let i = bColValues.length - 1; i >= 0; i--) {
      if (bColValues[i][0] !== "") {
        logWriteRow = Math.max(2, i + 2); // データが存在する場合はその次の行から追記
        break;
      }
    }
    Logger.log(` -> 行番号ログシートは B${logWriteRow} セルから追記します。`);
    
    // 抽出した前日のデータごとに処理を行う
    for (const cancelIndex of targetRows) {
      const cancelRowNumber = cancelIndex + 1; // 実際の行番号
      Logger.log(`\n--- キャンセルシート ${cancelRowNumber}行目の処理 ---`);
      
      const cancelName = cancelDisplayData[cancelIndex][3]; // D列(研修名)
      const cancelDate = cancelDisplayData[cancelIndex][4]; // E列(参加日程)
      const cancelPersonName = cancelDisplayData[cancelIndex][5]; // F列(氏名)
      const cancelEmpNumber = cancelDisplayData[cancelIndex][7]; // H列(原籍会社社員番号)
      
      Logger.log(` -> 取得した研修名: ${cancelName}`);
      Logger.log(` -> 取得した参加日程: ${cancelDate}`);
      Logger.log(` -> 取得した氏名: ${cancelPersonName}`);
      Logger.log(` -> 取得した原籍会社社員番号: ${cancelEmpNumber}`);
      
      if (!cancelName || !cancelDate) {
        Logger.log(`警告: ${cancelRowNumber}行目の「研修名」または「参加日程」が空欄のためスキップします。`);
        continue; // 次のデータの処理へ
      }
      
      const prefixString = cancelName.substring(0, 6);
      Logger.log(` -> 研修名の先頭6文字: ${prefixString}`);

      // 先頭6文字が「人づくり講座」と一致する場合、ステータスと実行時間を更新して処理を中止
      if (prefixString === "人づくり講座") {
          Logger.log(`  => 【中止】研修名の先頭6文字が「人づくり講座」と一致したため、処理を中止し「未処理」ステータスを書き込みます。`);
          cancelSheet.getRange(cancelRowNumber, 10).setValue("未処理");   // J列(10列目)に「未処理」
          cancelSheet.getRange(cancelRowNumber, 11).setValue(new Date()); // K列(11列目)に実行時間
          continue; // 次のキャンセルデータの処理へ
      }
      
      let isDateMatched = false;
      let isConditionMatched = false; // 条件に合致したかどうかのフラグ
      
      // 1行目は見出しを想定しているため、インデックス1(2行目)からループを開始
      for (let i = 1; i < masterData.length; i++) {
        const row = masterData[i];
        const masterNumber = row[0]; // A列：募集番号
        const masterName = row[1];   // B列：募集名
        const masterDate = row[7];   // H列：日程
        
        // 日程が一致するか確認
        if (masterDate === cancelDate) {
          isDateMatched = true; // 日程が一致したフラグを立てる
          Logger.log(` -> 【日程一致】マスタ ${i + 1}行目で日程が一致しました。（募集名: ${masterName}）`);
          
          // 募集名に、研修名の先頭6文字が含まれているか判定
          if (masterName.includes(prefixString)) {
            Logger.log(`   => 【★★条件合致★★】募集名に「${prefixString}」が含まれています。募集番号: ${masterNumber}`);
            
            if (targetSheet) {
              // 複数件対応のため、A1, A2... と下へ追記していく
              targetSheet.getRange(`A${writeRow}`).setValue(masterNumber);
              targetSheet.getRange(`B${writeRow}`).setValue(cancelEmpNumber);
              targetSheet.getRange(`C${writeRow}`).setValue(cancelPersonName);
              Logger.log(`   => 【書込完了】「キャンセル処理」シートのA${writeRow}セルに ${masterNumber}、B${writeRow}セルに ${cancelEmpNumber}、C${writeRow}セルに ${cancelPersonName} を書き込みました。`);
              writeRow++; // 次の書き込み行へ
              
              // 【追加】合致した行番号を別スプレッドシートのB列に追記
              logSheet.getRange(`B${logWriteRow}`).setValue(cancelRowNumber);
              Logger.log(`   => 【書込完了】行番号ログシートのB${logWriteRow}セルに 行番号 ${cancelRowNumber} を追記しました。`);
              logWriteRow++; // 次の追記行へ
              
              isConditionMatched = true; // 条件合致フラグを立てる
              break; // 条件が1つ合致したので、内側のマスタループを抜ける
            } else {
              Logger.log(`   => 【エラー】「キャンセル処理」シートが見つからないため、書き込みをスキップしました。`);
            }
            
          } else {
            Logger.log(`   => 【スキップ】募集名に「${prefixString}」は含まれていませんでした。`);
          }
        }
      }
      
      // 条件に合致するものが1つもなかった場合（日程一致の有無に関わらず）、未処理と実行時間を記録
      if (!isConditionMatched) {
          Logger.log(`   => 【終了】ANALOGマスタ内に条件に合致するデータが存在しなかったため、「未処理」ステータスを書き込みます。`);
          cancelSheet.getRange(cancelRowNumber, 10).setValue("未処理");   // J列(10列目)に「未処理」
          cancelSheet.getRange(cancelRowNumber, 11).setValue(new Date()); // K列(11列目)に実行時間
      }
    }

  } catch (error) {
    // 予期せぬエラーが発生した場合のハンドリング
    Logger.log(`エラーが発生しました: ${error.message}`);
  }

  Logger.log('===== 処理を完了しました =====');
}
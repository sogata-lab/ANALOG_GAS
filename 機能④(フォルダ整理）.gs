/**
 * 名簿フォルダのファイル管理（移動および古いファイルの削除）
 */
function manageMeiboFiles() {
  // 1. フォルダIDの設定（定数）
  const DEST_FOLDER_ID = '1Aj7rSS_kUzwdLicEXLu5r_zqBUCXJvSk'; // 名簿フォルダID
  const SRC_FOLDER_ID = '19KxszK-5Hh5_e0RKnPeopquEFvsbkTEI';  // 移行前のフォルダID
  
  try {
    // フォルダオブジェクトの取得
    const destFolder = DriveApp.getFolderById(DEST_FOLDER_ID);
    const srcFolder = DriveApp.getFolderById(SRC_FOLDER_ID);
    
    // -------------------------------------------------------------
    // 機能1: 移行前のフォルダからスプレッドシートを名簿フォルダに移動
    // -------------------------------------------------------------
    const srcFiles = srcFolder.getFiles();
    while (srcFiles.hasNext()) {
      const file = srcFiles.next();
      
      // ファイルのMIMEタイプがGoogleスプレッドシートの場合のみ移動
      if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
        file.moveTo(destFolder);
        Logger.log(`【移動】スプレッドシート「${file.getName()}」を名簿フォルダに移動しました。`);
      }
    }
    
    // -------------------------------------------------------------
    // 機能2: 名簿フォルダ内の10日以上前に作成されたファイルを削除（ゴミ箱へ）
    // -------------------------------------------------------------
    const destFiles = destFolder.getFiles();
    const now = new Date();
    // 現在時刻から10日前（ミリ秒換算：10日 * 24時間 * 60分 * 60秒 * 1000ミリ秒）を計算
    const tenDaysAgo = new Date(now.getTime() - (10 * 24 * 60 * 60 * 1000));
    
    while (destFiles.hasNext()) {
      const file = destFiles.next();
      const createdDate = file.getDateCreated();
      
      // 作成日時が10日前よりも古い場合
      if (createdDate < tenDaysAgo) {
        // 安全のため、完全削除ではなく「ゴミ箱への移動」にしています
        file.setTrashed(true);
        
        // ログ出力用に日付を整形
        const formattedDate = Utilities.formatDate(createdDate, Session.getScriptTimeZone(), "yyyy/MM/dd HH:mm");
        Logger.log(`【削除】10日以上前のファイル「${file.getName()}」（作成日: ${formattedDate}）をゴミ箱に移動しました。`);
      }
    }
    
    Logger.log('すべての処理が正常に終了しました。');
    
  } catch (error) {
    Logger.log(`エラーが発生しました: ${error.toString()}`);
  }
}
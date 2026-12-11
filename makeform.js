// --- 設定エリア ---
const CLOSING_DAY = 10; 
const SHIFT_OPTIONS = ['出勤可能'];
const MEMBER_SHEET_NAME = 'メンバー名簿';

/**
 * スプレッドシートの「メンバー名簿」シートからメンバー一覧を取得する
 * A列: 氏名, B列: 電話番号, C列: メールアドレス
 */
function getMemberList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(MEMBER_SHEET_NAME);
  if (!sheet) {
    throw new Error(`「${MEMBER_SHEET_NAME}」シートが見つかりません。スプレッドシート内にシートを作成し、A列の2行目からメンバー名を記入してください。`);
  }
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return []; // データ（ヘッダー以外）がない場合
  }
  
  // A列の2行目（A2）から最終行までの値を取得
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  // 空白を除外して文字列のフラットな配列にする
  return values.map(row => row[0].toString().trim()).filter(name => name !== '');
}

/**
 * メンバー名簿（A列: 氏名, B列: 電話番号, C列: メールアドレス）を名簿の並び順のまま返す
 */
function getMemberRecords() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(MEMBER_SHEET_NAME);
  if (!sheet) {
    throw new Error(`「${MEMBER_SHEET_NAME}」シートが見つかりません。`);
  }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
  const records = [];
  values.forEach(row => {
    const name = row[0] ? row[0].toString().trim() : '';
    const phone = row[1] ? row[1].toString().trim() : '';
    const email = row[2] ? row[2].toString().trim() : '';
    if (name) {
      records.push({ name, phone, email });
    }
  });
  return records;
}

/**
 * メンバー名簿のC列（メールアドレス）→ A列（氏名）のマッピングを返す
 */
function getMemberEmailToNameMap() {
  const emailToName = {};
  getMemberRecords().forEach(r => {
    if (r.email) {
      emailToName[r.email.toLowerCase()] = r.name;
    }
  });
  return emailToName;
}

/**
 * メンバー名簿のA列（氏名）→ C列（メールアドレス）のマッピングを返す
 */
function getMemberNameToEmailMap() {
  const nameToEmail = {};
  getMemberRecords().forEach(r => {
    if (r.email) {
      nameToEmail[r.name] = r.email;
    }
  });
  return nameToEmail;
}

/**
 * 翌月（締め日に合わせた期間）のフォームを新規作成し、
 * 受付を開始する関数
 */
function createNewMonthForm() {
  const now = new Date();
  
  // 開始日（今月の締め日 + 1日）と 終了日（来月の締め日）を計算
  const startDate = new Date(now.getFullYear(), now.getMonth(), CLOSING_DAY + 1);
  const endDate = new Date(now.getFullYear(), now.getMonth() + 1, CLOSING_DAY);

  const title = `${startDate.getMonth() + 1}/${startDate.getDate()}〜${endDate.getMonth() + 1}/${endDate.getDate()} シフト希望`;
  
  // スプレッドシートを自動取得
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const spreadsheetId = ss.getId();
  
  const form = FormApp.create(title);
  
  // メールアドレスの収集と、送信後の回答編集を許可
  form.setCollectEmail(true);
  form.setEmailCollectionType(FormApp.EmailCollectionType.VERIFIED);
  form.setAllowResponseEdits(true);
  form.setLimitOneResponsePerUser(true);
  
  // 学校ドメインのアカウントでのログインを必須にする（メールアドレスの自動収集のため）
  try {
    form.setRequireLogin(true);
  } catch (e) {
    console.log('ログイン必須設定に失敗しました: ' + e.message);
  }
  
  // スプレッドシート紐付け
  form.setDestination(FormApp.DestinationType.SPREADSHEET, spreadsheetId);
  
  // フォームの内容構築
  form.setDescription(`${title}の提出をお願いします。`);
  
  // 氏名選択項目は廃止: フォームログインのメアドからメンバーを特定するため不要

  const rows = [];
  const daysOfWeek = ['日', '月', '火', '水', '木', '金', '土'];
  let tempDate = new Date(startDate);
  while (tempDate <= endDate) {
    rows.push(`${tempDate.getMonth() + 1}/${tempDate.getDate()} (${daysOfWeek[tempDate.getDay()]})`);
    tempDate.setDate(tempDate.getDate() + 1);
  }

  const gridItem = form.addGridItem();
  gridItem.setTitle('出勤の可否を選択して下さい。').setRows(rows).setColumns(SHIFT_OPTIONS);

  // 【重要】作成したフォームのIDを保存（締め切り関数で使うため）
  PropertiesService.getScriptProperties().setProperty('LATEST_FORM_ID', form.getId());

  console.log('フォーム作成完了。URL: ' + form.getPublishedUrl());

  // --- 新規作成フォームのメール通知処理 ---
  const emailRecipient = PropertiesService.getScriptProperties().getProperty('NOTIFICATION_EMAIL');
  if (emailRecipient) {
    try {
      const subject = `【シフト希望】${title}を作成しました`;
      const body = `新しいシフト希望フォームが作成されました。
      
■ フォームタイトル: ${title}
■ フォームID: ${form.getId()}
■ 回答用URL: ${form.getPublishedUrl()}
■ 編集用URL: ${form.getEditUrl()}

メンバーへの共有や設定の確認をお願いします。`;

      GmailApp.sendEmail(emailRecipient, subject, body);
      console.log('フォーム作成の通知メールを送信しました。');
    } catch (e) {
      console.log('通知メールの送信中にエラーが発生しました: ' + e.message);
    }
  }
}

/**
 * スプレッドシートの「メンバー名簿」シートからメンバーの名前と電話番号のマッピングを取得する
 * A列: 氏名, B列: 電話番号, C列: メールアドレス
 */
function getMemberPhoneMap() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(MEMBER_SHEET_NAME);
  if (!sheet) {
    return {};
  }
  
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return {};
  }
  
  // A列(氏名)とB列(電話番号)の値を取得（C列はメールアドレスで getMemberEmailToNameMap で使用）
  const values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const phoneMap = {};
  
  values.forEach(row => {
    const name = row[0].toString().trim();
    const phone = row[1] ? row[1].toString().trim() : '';
    if (name) {
      phoneMap[name] = phone;
    }
  });
  
  return phoneMap;
}

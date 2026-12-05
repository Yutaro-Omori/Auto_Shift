/**
 * スプレッドシート読み込み時にカスタムメニューを追加する
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('シフト管理')
    .addItem('1. 新規フォームを作成', 'createNewMonthForm')
    .addItem('2. フォームを締め切ってシフトを作成', 'closeCurrentForm')
    .addSeparator()
    .addItem('3. 最新のフォームからシフトを再作成（締切後）', 'generateShiftFromLatestForm')
    .addItem('4. 特定のフォームからシフトを作成（ID指定）', 'generateShiftFromSpecificForm')
    .addSeparator()
    .addItem('5. 通知用メールアドレスを設定', 'setNotificationEmail')
    .addItem('6. 現在の設定を確認', 'showCurrentSettings')
    .addToUi();
}

/**
 * 現在のフォームを締め切り、シフトを作成する
 */
function closeCurrentForm() {
  const prop = PropertiesService.getScriptProperties();
  const formId = prop.getProperty('LATEST_FORM_ID');
  
  if (!formId) {
    console.log('IDが見つかりません。先に「新規フォームを作成」を実行してください。');
    try {
      SpreadsheetApp.getUi().alert('IDが見つかりません。先に「新規フォームを作成」を実行してください。');
    } catch (uiError) {
      // トリガー実行時はUIがないため無視
    }
    return;
  }

  try {
    const form = FormApp.openById(formId);

    if (form.isAcceptingResponses()) {
      try {
        form.setCustomClosedFormMessage('今回のシフト希望の受付は終了しました。');
      } catch (msgError) {
        console.log('メッセージ設定でエラー（無視して続行）: ' + msgError.message);
      }
      
      // 1. まず受付を停止する
      form.setAcceptingResponses(false);
      
      // 少しだけ待機（反映を待つ）
      Utilities.sleep(1000); 
      console.log('フォームを正常に締め切りました。シフト集計と表作成を開始します...');
    } else {
      console.log('フォームはすでに締め切られています。シフト集計と表作成を開始します...');
    }

    // 2. シフト集計およびシフト表生成処理を実行 (shift.gs 内で定義)
    generateShiftTable(formId);
    console.log('すべての処理が正常に完了しました。');

  } catch (e) {
    console.log('エラーの詳細: ' + e.message);
    try {
      SpreadsheetApp.getUi().alert('エラーが発生しました: ' + e.message);
    } catch (uiError) {
      // トリガー実行時はUIがないため無視
    }
  }
}

/**
 * 締め切り処理を伴わずに、最新のフォームからシフト表のみを再作成する
 */
function generateShiftFromLatestForm() {
  const prop = PropertiesService.getScriptProperties();
  const formId = prop.getProperty('LATEST_FORM_ID');
  
  if (!formId) {
    SpreadsheetApp.getUi().alert('最後に作成したフォームのIDが見つかりません。');
    return;
  }

  try {
    console.log('最新のフォームID (' + formId + ') からシフト集計と表作成を再実行します...');
    generateShiftTable(formId);
    SpreadsheetApp.getUi().alert('最新のフォームからシフトを再作成しました。');
  } catch (e) {
    console.log('エラーの詳細: ' + e.message);
    SpreadsheetApp.getUi().alert('エラーが発生しました: ' + e.message);
  }
}

/**
 * ダイアログで指定された任意のフォームIDからシフト表を作成する
 */
function generateShiftFromSpecificForm() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'フォームIDの入力',
    'シフトを作成したいGoogleフォームのIDを入力してください：',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() === ui.Button.OK) {
    const formId = response.getResponseText().trim();
    if (!formId) {
      ui.alert('フォームIDが入力されていません。');
      return;
    }
    
    try {
      console.log('指定されたフォームID (' + formId + ') からシフト集計と表作成を開始します...');
      generateShiftTable(formId);
      ui.alert('指定されたフォームからシフトを作成しました。');
    } catch (e) {
      console.log('エラーの詳細: ' + e.message);
      ui.alert('エラーが発生しました: ' + e.message);
    }
  }
}

/**
 * フォーム送信時に自動実行されるトリガー関数
 * (スプレッドシートの「フォーム送信時」トリガーにこの関数を設定してください)
 */
function onFormSubmitTrigger(e) {
  if (!e) {
    console.log('実行時引数 (e) がありません。手動で実行することはできません。');
    return;
  }

  const prop = PropertiesService.getScriptProperties();
  const notificationEmail = prop.getProperty('NOTIFICATION_EMAIL');
  const timestamp = e.values[0];
  const respondentName = e.values[1];
  
  // 1. メール通知の送信
  try {
    if (notificationEmail) {
      const subject = `【シフト希望提出】${respondentName} さんが回答しました`;
      const body = `シフト希望フォームに新しい回答が送信されました。
      
■ 提出日時: ${timestamp}
■ 回答者名: ${respondentName}

スプレッドシートを開いて、回答およびシフト表を確認してください。`;

      GmailApp.sendEmail(notificationEmail, subject, body);
      console.log(`${respondentName} さんの回答通知メールを送信しました。`);
    } else {
      console.log('警告: 通知先メールアドレスが設定されていないため、提出通知をスキップしました。');
    }
  } catch (err) {
    console.log('通知メールの送信中にエラーが発生しました: ' + err.message);
  }

  // 2. 全員提出チェック & 締め切り処理
  try {
    const sheet = e.range.getSheet();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const nameColIndex = headers.indexOf('氏名を選択して下さい') + 1; // 1-based

    if (nameColIndex === 0) {
      console.log('エラー: 「氏名を選択して下さい」の列が見つかりません。自動締め切り処理を中断します。');
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    // 提出済みの氏名一覧を取得
    const submittedNames = sheet.getRange(2, nameColIndex, lastRow - 1, 1).getValues()
                                .map(row => row[0].toString().trim())
                                .filter(name => name !== '');

    // ユニークな提出者
    const submittedSet = new Set(submittedNames);

    // メンバー名簿から全体のメンバー一覧を取得
    const memberList = getMemberList();

    if (memberList.length === 0) {
      console.log('メンバー名簿が空、または取得できませんでした。');
      return;
    }

    // 全員が提出済みSetに含まれているかチェック
    const allSubmitted = memberList.every(member => submittedSet.has(member));

    if (allSubmitted) {
      console.log('全員の提出が完了しました。自動で締め切り処理およびシフト表の生成を実行します。');
      closeCurrentForm();
      
      // 管理者へ締め切り完了の通知メールを送る
      if (notificationEmail) {
        GmailApp.sendEmail(
          notificationEmail,
          '【シフト希望】全員提出完了・自動締め切りを行いました',
          'メンバー全員の提出が確認されたため、自動的にフォームを締め切り、シフト表を作成しました。'
        );
      }
    } else {
      console.log(`現在の提出状況: ${submittedSet.size} / ${memberList.length} (未完了)`);
    }
  } catch (err) {
    console.log('全員提出チェック処理中にエラーが発生しました: ' + err.message);
  }
}

/**
 * 定期チェック用関数（時間主導型トリガーで実行）
 * 提出状況を確認し、未提出がいれば管理者に通知する（締め切り処理は行わない）
 */
function checkDeadlineOnScheduledDate() {
  const prop = PropertiesService.getScriptProperties();
  const formId = prop.getProperty('LATEST_FORM_ID');
  
  if (!formId) {
    console.log('対象フォームのIDが見つかりません。チェックをスキップします。');
    return;
  }

  try {
    const form = FormApp.openById(formId);
    
    // すでに締め切られている場合は何もしない
    if (!form.isAcceptingResponses()) {
      console.log('フォームはすでに締め切られています。処理をスキップします。');
      return;
    }

    // 1. 全体メンバーリスト取得
    const memberList = getMemberList();
    if (memberList.length === 0) {
      console.log('メンバー名簿が空、または取得できませんでした。');
      return;
    }

    // 2. 提出済みメンバーリスト取得
    const responses = form.getResponses();
    const submittedSet = new Set();
    
    responses.forEach(response => {
      response.getItemResponses().forEach(ir => {
        if (ir.getItem().getTitle() === '氏名を選択して下さい') {
          const name = ir.getResponse().toString().trim();
          if (name) submittedSet.add(name);
        }
      });
    });

    // 3. 未提出者を特定
    const unsubmitted = memberList.filter(member => !submittedSet.has(member));

    if (unsubmitted.length > 0) {
      // 未提出者がいる場合、管理者にメール通知
      console.log('未提出者がいます: ' + unsubmitted.join(', '));
      
      const notificationEmail = prop.getProperty('NOTIFICATION_EMAIL');
      if (notificationEmail) {
        const subject = '【シフト希望】未提出者がいます（期限チェック）';
        const body = `シフト提出期限になりましたが、以下のメンバーが未提出です。
        
■ 未提出者 (${unsubmitted.length}名):
${unsubmitted.map(name => `・ ${name}`).join('\n')}

※全員の提出が完了するまで、フォームは締め切られず開いたままになります。`;
        
        GmailApp.sendEmail(notificationEmail, subject, body);
        console.log('未提出者通知メールを管理者に送信しました。');
      }
    } else {
      console.log('全員提出済みです。提出時の自動処理ですでに締め切られているはずですが、念のため確認しました。');
    }

  } catch (e) {
    console.log('チェック中にエラーが発生しました: ' + e.message);
  }
}

/**
 * 通知用メールアドレスを設定する
 */
function setNotificationEmail() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    '通知用メールアドレスの設定',
    'フォーム作成時や提出状況の通知を受け取るメールアドレスを入力してください：',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() === ui.Button.OK) {
    const email = response.getResponseText().trim();
    if (email) {
      PropertiesService.getScriptProperties().setProperty('NOTIFICATION_EMAIL', email);
      ui.alert('通知用メールアドレスを保存しました。\\n' + email);
    } else {
      ui.alert('メールアドレスが入力されていません。');
    }
  }
}

/**
 * 現在の通知用メールアドレスを確認する
 */
function showCurrentSettings() {
  const ui = SpreadsheetApp.getUi();
  const email = PropertiesService.getScriptProperties().getProperty('NOTIFICATION_EMAIL');
  
  if (email) {
    ui.alert('現在の通知用メールアドレス:\\n' + email);
  } else {
    ui.alert('通知用メールアドレスは設定されていません。');
  }
}

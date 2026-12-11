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
    .addItem('4. 特定のフォームからシフトを作成（ID・編集URL指定）', 'generateShiftFromSpecificForm')
    .addItem('5. 回答シートから直接シフトを作成（フォームID不要）', 'generateShiftFromResponseSheetMenu')
    .addSeparator()
    .addItem('6. シフト予定(.ics)をメール送信（デフォルト対象）', 'sendShiftCalendarIcsFromMenu')
    .addItem('7. シフト予定(.ics)をメンバー指定で送信', 'sendShiftCalendarIcsWithPrompt')
    .addSeparator()
    .addItem('8. 通知用メールアドレスを設定', 'setNotificationEmail')
    .addItem('9. 現在の設定・フォーム連携を確認', 'showCurrentSettings')
    .addToUi();
}

/**
 * 現在のフォームを締め切り、シフトを作成する
 */
function closeCurrentForm() {
  const prop = PropertiesService.getScriptProperties();
  const rawFormId = prop.getProperty('LATEST_FORM_ID');

  if (!rawFormId) {
    console.log('IDが見つかりません。先に「新規フォームを作成」を実行してください。');
    try {
      SpreadsheetApp.getUi().alert('IDが見つかりません。先に「新規フォームを作成」を実行してください。');
    } catch (uiError) {
      // トリガー実行時はUIがないため無視
    }
    return;
  }

  try {
    const formId = extractFormIdFromInput(rawFormId);
    const form = openFormByIdOrUrl(formId);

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
      SpreadsheetApp.getUi().alert('エラーが発生しました:\n' + e.message);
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
    SpreadsheetApp.getUi().alert('エラーが発生しました:\n' + e.message);
  }
}

/**
 * ダイアログで指定された任意のフォームID（または編集用URL）からシフト表を作成する
 */
function generateShiftFromSpecificForm() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'フォームID・URLの入力',
    'シフトを作成したいGoogleフォームの「編集用URL」または「フォームID」を入力してください：\n（例: https://docs.google.com/forms/d/〇〇〇/edit の〇〇〇部分）',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() === ui.Button.OK) {
    const input = response.getResponseText().trim();
    if (!input) {
      ui.alert('フォームIDが入力されていません。');
      return;
    }

    try {
      console.log('指定されたフォーム (' + input + ') からシフト集計と表作成を開始します...');
      generateShiftTable(input);
      ui.alert('指定されたフォームからシフトを作成しました。');
    } catch (e) {
      console.log('エラーの詳細: ' + e.message);
      ui.alert('エラーが発生しました:\n' + e.message);
    }
  }
}

/**
 * スプレッドシートの「フォームの回答」シートから直接シフト表を作成する（メニュー用）
 */
function generateShiftFromResponseSheetMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const usedSheetName = generateShiftTableFromResponseSheet();
    ui.alert(`回答シート「${usedSheetName}」のデータからシフトを作成しました。`);
  } catch (e) {
    console.log('エラーの詳細: ' + e.message);
    ui.alert('エラーが発生しました:\n' + e.message);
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
  const rawFormId = prop.getProperty('LATEST_FORM_ID');
  const timestamp = e.values[0];

  // 1. 回答内容とメールアドレス列の特定（列の挿入に強い動的取得）
  const sheet = e.range.getSheet();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const emailColIndex = headers.findIndex(h => {
    const lower = h.toString().toLowerCase();
    return lower.includes('メールアドレス') || lower.includes('email');
  }) + 1; // 1-based

  let respondentEmail = '';
  if (e.namedValues) {
    const emailKey = Object.keys(e.namedValues).find(key => {
      const lower = key.toLowerCase();
      return lower.includes('メールアドレス') || lower.includes('email');
    });
    if (emailKey) {
      respondentEmail = e.namedValues[emailKey][0].toString().trim();
    }
  }
  if (!respondentEmail && emailColIndex > 0) {
    respondentEmail = e.values[emailColIndex - 1].toString().trim();
  }

  // メンバー名簿のC列メールアドレスから氏名を解決
  const emailToName = getMemberEmailToNameMap();
  const respondentName = respondentEmail ? (emailToName[respondentEmail.toLowerCase()] || respondentEmail) : '(不明)';

  // 2. 管理者へのメール通知の送信
  try {
    if (notificationEmail) {
      const subject = `【シフト希望提出】${respondentName} さんが回答しました`;
      const body = `シフト希望フォームに新しい回答が送信されました。

■ 提出日時: ${timestamp}
■ 回答者名: ${respondentName}
${respondentEmail ? `■ メールアドレス: ${respondentEmail}\n` : ''}
スプレッドシートを開いて、回答およびシフト表を確認してください。`;

      GmailApp.sendEmail(notificationEmail, subject, body);
      console.log(`${respondentName} さんの回答通知メールを送信しました。`);
    } else {
      console.log('警告: 通知先メールアドレスが設定されていないため、提出通知をスキップしました。');
    }
  } catch (err) {
    console.log('管理者通知メールの送信中にエラーが発生しました: ' + err.message);
  }

  // 3. 回答者への確認メールの自動返送 & 編集用URLの取得
  if (respondentEmail && rawFormId) {
    try {
      const form = openFormByIdOrUrl(rawFormId);
      const responses = form.getResponses();
      let editUrl = '';
      let responseDetails = '';

      if (responses.length > 0) {
        // 同時送信対策として、直近の回答からメールアドレスでマッチするものを特定
        let matchResponse = responses[responses.length - 1];
        const targetEmailLower = respondentEmail.toLowerCase();
        for (let i = responses.length - 1; i >= Math.max(0, responses.length - 5); i--) {
          const resp = responses[i];
          const respEmail = resp.getRespondentEmail() ? resp.getRespondentEmail().toString().trim().toLowerCase() : '';
          if (respEmail && respEmail === targetEmailLower) {
            matchResponse = resp;
            break;
          }
        }

        editUrl = matchResponse.getEditResponseUrl();

        // 回答詳細のテキスト整形
        const itemResponses = matchResponse.getItemResponses();
        responseDetails = itemResponses.map(ir => {
          const title = ir.getItem().getTitle();
          const response = ir.getResponse();

          if (ir.getItem().getType() === FormApp.ItemType.GRID) {
            const rows = ir.getItem().asGridItem().getRows();
            return `■ ${title}:\n` + rows.map((rowName, idx) => `  ・ ${rowName}: ${response[idx] || '未回答'}`).join('\n');
          }
          return `■ ${title}: ${response}`;
        }).join('\n\n');
      }

      const subject = `【シフト希望提出完了】回答を受け付けました`;
      const body = `${respondentName} 様

シフト希望フォームへの回答を受け付けました。

■ 提出日時: ${timestamp}
■ 回答者名: ${respondentName}
--------------------------------------------------
【回答内容】
${responseDetails}
--------------------------------------------------

※ 提出した回答を修正したい場合は、以下のURLから期限内であればいつでも編集が可能です。

■ 回答の編集用URL:
${editUrl}

よろしくお願いいたします。`;

      GmailApp.sendEmail(respondentEmail, subject, body);
      console.log(`${respondentName} さん宛てに確認メールを返送しました（宛先: ${respondentEmail}）。`);
    } catch (err) {
      console.log(`${respondentName} さんへの確認メール返送中にエラーが発生しました: ` + err.message);
    }
  } else {
    console.log('警告: メールアドレスの取得またはフォームIDの取得ができなかったため、回答者への確認メール返送をスキップしました。');
  }

  // 4. 全員提出チェック & 締め切り処理
  try {
    if (emailColIndex === 0) {
      console.log('エラー: メールアドレス列が見つかりません。自動締め切り処理を中断します。');
      return;
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    // 提出済みのメールアドレス一覧から氏名を特定
    const submittedEmails = sheet.getRange(2, emailColIndex, lastRow - 1, 1).getValues()
                                 .map(row => row[0].toString().trim().toLowerCase())
                                 .filter(email => email !== '');

    const submittedSet = new Set(submittedEmails.map(email => emailToName[email]).filter(Boolean));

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
  const rawFormId = prop.getProperty('LATEST_FORM_ID');

  if (!rawFormId) {
    console.log('対象フォームのIDが見つかりません。チェックをスキップします。');
    return;
  }

  try {
    const form = openFormByIdOrUrl(rawFormId);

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

    // 2. 提出済みメンバーリスト取得（メールアドレスから氏名を特定）
    const responses = form.getResponses();
    const emailToName = getMemberEmailToNameMap();
    const submittedSet = new Set();

    responses.forEach(response => {
      const email = response.getRespondentEmail() ? response.getRespondentEmail().toString().trim().toLowerCase() : '';
      const name = email ? (emailToName[email] || '') : '';
      if (name) submittedSet.add(name);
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
      ui.alert('通知用メールアドレスを保存しました。\n' + email);
    } else {
      ui.alert('メールアドレスが入力されていません。');
    }
  }
}

/**
 * 現在の設定とフォーム連携状態を確認・診断する
 */
function showCurrentSettings() {
  const ui = SpreadsheetApp.getUi();
  const prop = PropertiesService.getScriptProperties();
  const email = prop.getProperty('NOTIFICATION_EMAIL');
  const latestFormId = prop.getProperty('LATEST_FORM_ID');

  let userEmail = '(取得不可)';
  try {
    userEmail = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '(不明)';
  } catch (_) {}

  let formStatus = '未設定';
  if (latestFormId) {
    try {
      const f = openFormByIdOrUrl(latestFormId);
      formStatus = `アクセス可能（タイトル: ${f.getTitle()}）`;
    } catch (e) {
      formStatus = `アクセス不可（${e.message.split('\n')[0]}）`;
    }
  }

  // スプレッドシート内の回答シートに紐づくフォーム一覧
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const linkedLines = [];
  ss.getSheets().forEach(s => {
    if (!isFormResponseSheet(s)) return;
    let linkedId = '(紐付けフォームなし/取得不可)';
    try {
      const url = s.getFormUrl();
      if (url) {
        try {
          linkedId = extractFormIdFromInput(url) || url;
        } catch (_) {
          linkedId = url;
        }
      }
    } catch (_) {}
    linkedLines.push(`・ ${s.getName()} → ID: ${linkedId}`);
  });

  const message = [
    `■ 実行アカウント: ${userEmail}`,
    `■ 通知用メールアドレス: ${email || '未設定'}`,
    `■ LATEST_FORM_ID: ${latestFormId || '未設定'}`,
    `■ LATEST_FORM_ID 状態: ${formStatus}`,
    '',
    '■ スプレッドシート内の回答シート:',
    linkedLines.length > 0 ? linkedLines.join('\n') : '・ (回答シートが見つかりません)'
  ].join('\n');

  ui.alert(message);
}

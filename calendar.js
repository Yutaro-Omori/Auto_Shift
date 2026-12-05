// コミットテスト

// ============================================================
//  カレンダー予定 (.ics) メール送信設定
// ============================================================

/**
 * デフォルトの送信対象メンバー設定
 * - null または [] : メンバー名簿の一番上の人だけに送信（デフォルト）
 * - ['田中', '佐藤'] : 指定したメンバーだけに送信
 * - 'ALL' : メンバー名簿の全員に送信
 */
const DEFAULT_CALENDAR_TARGET_MEMBERS = null;

/**
 * Googleカレンダーに登録される予定のタイトル
 */
const ICS_EVENT_TITLE = 'バイト出勤';

// ============================================================
//  メイン関数: 最新シフト表から出勤日を抽出し .ics をメール送信
// ============================================================

/**
 * 現在作成されている最も新しいシフト表から指定メンバーの出勤日を取得し、
 * Googleカレンダー予定登録用の .ics ファイルをメールで送信する。
 *
 * @param {string|string[]=} targetMembers
 *   送信対象のメンバー名（単一文字列 / 配列 / カンマ区切り文字列 / 'ALL'）。
 *   省略時は DEFAULT_CALENDAR_TARGET_MEMBERS を参照し、
 *   それも未設定の場合はメンバー名簿の一番上の人だけに送信する。
 * @return {{sheetName: string, targets: string[], sent: string[], skipped: string[], errors: string[]}}
 */
function sendShiftCalendarIcsEmails(targetMembers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = ss.getSpreadsheetTimeZone();
  const now = new Date();

  // 1. メンバー名簿を取得（A列: 氏名, B列: 電話番号, C列: メールアドレス）
  const memberRecords = getMemberRecords();
  if (memberRecords.length === 0) {
    throw new Error(`「${MEMBER_SHEET_NAME}」シートにメンバーが登録されていません。`);
  }

  // 2. 送信対象メンバーを決定（デフォルトは名簿の一番上の人だけ）
  const targetNames = resolveTargetMembers(targetMembers, memberRecords);
  if (targetNames.length === 0) {
    throw new Error('送信対象のメンバーが特定できませんでした。');
  }

  // 3. 現在作成されている最も新しいシフト表を取得
  const latestShift = findLatestShiftSheet(ss, timeZone, now);
  if (!latestShift) {
    throw new Error('対象となるシフト表シート（「○月_シフト表」）が見つかりません。');
  }

  const { sheet, sheetName, dateRows } = latestShift;
  console.log(`対象シフト表: ${sheetName} / 送信対象: ${targetNames.join(', ')}`);

  // 4. シフト表のヘッダー（2行目）とデータ全体を一括取得
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 3 || lastCol < 3) {
    throw new Error(`シフト表「${sheetName}」に有効なシフトデータがありません。`);
  }

  const headerRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0]
    .map(v => (v ? v.toString().trim() : ''));
  const allData = sheet.getRange(1, 1, lastRow, lastCol).getValues();

  // メンバー名 → 名簿レコードの高速マップ
  const recordByName = {};
  memberRecords.forEach(r => {
    recordByName[r.name] = r;
  });

  const result = {
    sheetName: sheetName,
    targets: targetNames,
    sent: [],
    skipped: [],
    errors: []
  };

  // 5. 対象メンバーごとに .ics を生成してメール送信
  targetNames.forEach(memberName => {
    const record = recordByName[memberName];
    if (!record) {
      const msg = `${memberName}: メンバー名簿に見つかりませんでした`;
      console.log('警告: ' + msg);
      result.errors.push(msg);
      return;
    }

    if (!record.email) {
      const msg = `${memberName}: メンバー名簿の3列目（メールアドレス）が未入力です`;
      console.log('警告: ' + msg);
      result.errors.push(msg);
      return;
    }

    const colIdx = headerRow.indexOf(memberName);
    if (colIdx < 2) {
      const msg = `${memberName}: シフト表「${sheetName}」に対象メンバーの列がありません`;
      console.log('警告: ' + msg);
      result.errors.push(msg);
      return;
    }

    // 出勤日（'○'）を抽出
    const workDays = [];
    dateRows.forEach(dr => {
      const cellVal = allData[dr.rowIndex - 1][colIdx];
      if (cellVal && cellVal.toString().trim() === '○') {
        workDays.push(dr);
      }
    });

    if (workDays.length === 0) {
      const msg = `${memberName}: 出勤日がないためスキップしました`;
      console.log(msg);
      result.skipped.push(msg);
      return;
    }

    try {
      const icsContent = buildShiftIcsContent(memberName, workDays, sheetName);
      // ファイル名は非ASCIIによるメーラー側の添付不具合を防ぐため英数字にする
      const monthNum = sheetName.replace(/[^0-9]/g, '');
      const fileName = monthNum ? `shift_${monthNum}.ics` : 'shift_calendar.ics';
      // MIMEタイプに charset パラメータや text/calendar を使うと Gmail がインライン解釈して
      // 添付ファイル一覧から消えることがあるため、確実にファイル添付される application/ics を使用する
      const icsBlob = Utilities.newBlob(icsContent, 'application/ics', fileName);

      const subject = `【シフト確定】${sheetName.replace('_', ' ')} の出勤予定（カレンダー登録用）`;
      const workDaysText = workDays
        .map(d => `・ ${d.month}/${d.day} (${d.weekday})`)
        .join('\n');

      const body = `${memberName} さん

「${sheetName.replace('_', ' ')}」のシフトが確定しました。
あなたの出勤予定日（全 ${workDays.length} 日）をお知らせします。

■ 出勤予定日:
${workDaysText}

■ Googleカレンダーへの登録方法:
・PCの場合: 添付の「${fileName}」をダウンロードし、Googleカレンダーの
  右上歯車アイコン「設定」＞「インポートとエクスポート」から読み込むと、
  全出勤日をまとめて登録できます。
・スマホの場合: 添付ファイル「${fileName}」を開いてカレンダーに追加してください。

よろしくお願いいたします。`;

      GmailApp.sendEmail(record.email, subject, body, {
        attachments: [icsBlob]
      });

      console.log(`${memberName} (${record.email}) に ${workDays.length} 日分の .ics を送信しました。`);
      result.sent.push(`${memberName} (${record.email}, ${workDays.length}日)`);
    } catch (err) {
      const msg = `${memberName} (${record.email}): メール送信エラー (${err.message})`;
      console.log('エラー: ' + msg);
      result.errors.push(msg);
    }
  });

  return result;
}

// ============================================================
//  スプレッドシートメニュー用ラッパー関数
// ============================================================

/**
 * メニューからデフォルト設定（名簿の一番上の人など）で .ics メールを送信する
 */
function sendShiftCalendarIcsFromMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    const res = sendShiftCalendarIcsEmails();
    ui.alert(formatCalendarSendSummary(res));
  } catch (e) {
    ui.alert('エラーが発生しました: ' + e.message);
  }
}

/**
 * メニューから送信対象メンバーを指定して .ics メールを送信する
 */
function sendShiftCalendarIcsWithPrompt() {
  const ui = SpreadsheetApp.getUi();
  const promptRes = ui.prompt(
    'シフト予定(.ics)の送信対象指定',
    '送信したいメンバー名を入力してください（複数人はカンマ区切り、全員は ALL、空欄なら名簿の一番上の人のみ）:',
    ui.ButtonSet.OK_CANCEL
  );

  if (promptRes.getSelectedButton() !== ui.Button.OK) return;

  const input = promptRes.getResponseText().trim();
  try {
    const res = sendShiftCalendarIcsEmails(input === '' ? null : input);
    ui.alert(formatCalendarSendSummary(res));
  } catch (e) {
    ui.alert('エラーが発生しました: ' + e.message);
  }
}

/**
 * 送信結果のサマリーメッセージを作成する
 */
function formatCalendarSendSummary(res) {
  const lines = [`対象シフト表: ${res.sheetName}`];
  if (res.sent.length > 0) {
    lines.push(`\n■ 送信完了 (${res.sent.length}件):\n` + res.sent.map(s => `・ ${s}`).join('\n'));
  }
  if (res.skipped.length > 0) {
    lines.push(`\n■ スキップ (${res.skipped.length}件):\n` + res.skipped.map(s => `・ ${s}`).join('\n'));
  }
  if (res.errors.length > 0) {
    lines.push(`\n■ エラー (${res.errors.length}件):\n` + res.errors.map(s => `・ ${s}`).join('\n'));
  }
  return lines.join('\n');
}

// ============================================================
//  ヘルパー: 送信対象解決・最新シフト表検出・ICS生成
// ============================================================

/**
 * 送信対象メンバー名の配列を解決する
 * 未指定時は DEFAULT_CALENDAR_TARGET_MEMBERS を参照し、空なら名簿先頭1名のみ返す
 */
function resolveTargetMembers(targetMembers, memberRecords) {
  let effective = targetMembers;
  if (effective === undefined || effective === null ||
      (typeof effective === 'string' && effective.trim() === '') ||
      (Array.isArray(effective) && effective.length === 0)) {
    effective = DEFAULT_CALENDAR_TARGET_MEMBERS;
  }

  // デフォルト設定も未指定なら、メンバー名簿の一番上の人だけに送る
  if (effective === undefined || effective === null ||
      (typeof effective === 'string' && effective.trim() === '') ||
      (Array.isArray(effective) && effective.length === 0)) {
    return memberRecords.length > 0 ? [memberRecords[0].name] : [];
  }

  if (typeof effective === 'string') {
    const trimmed = effective.trim();
    if (trimmed.toUpperCase() === 'ALL') {
      return memberRecords.map(r => r.name);
    }
    return trimmed.split(/[,、]/).map(s => s.trim()).filter(Boolean);
  }

  if (Array.isArray(effective)) {
    const list = effective.map(s => (s ? s.toString().trim() : '')).filter(Boolean);
    if (list.length === 1 && list[0].toUpperCase() === 'ALL') {
      return memberRecords.map(r => r.name);
    }
    return Array.from(new Set(list));
  }

  return [];
}

/**
 * スプレッドシート内の「○月_シフト表」から最も新しいシフト表を特定する
 */
function findLatestShiftSheet(ss, timeZone, now) {
  const sheets = ss.getSheets();
  let latestCandidate = null;

  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    if (!/^\d{1,2}月_シフト表$/.test(sheetName)) return;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 3 || lastCol < 2) return;

    // 2行目が ['日付', '曜日', ...] の構造か確認
    const headerAB = sheet.getRange(2, 1, 1, 2).getDisplayValues()[0];
    if (headerAB[0].trim() !== '日付' || headerAB[1].trim() !== '曜日') return;

    const numRows = lastRow - 2;
    const abValues = sheet.getRange(3, 1, numRows, 2).getValues();
    const abDisplays = sheet.getRange(3, 1, numRows, 2).getDisplayValues();

    const rawEntries = [];
    for (let i = 0; i < numRows; i++) {
      const dispA = abDisplays[i][0] ? abDisplays[i][0].toString().trim() : '';
      if (dispA === '出勤日数' || dispA === '電話番号' || dispA === '') break;

      const md = extractMonthDayFromCell(abValues[i][0], dispA, timeZone);
      if (!md) break;

      rawEntries.push({
        rowIndex: i + 3,
        month: md.month,
        day: md.day,
        weekday: abDisplays[i][1] ? abDisplays[i][1].toString().trim() : ''
      });
    }

    if (rawEntries.length === 0) return;

    // 期間内の終了日から年を推定し、年またぎ（12月→1月）も正確に日付化する
    const dateRows = assignYearsToShiftEntries(rawEntries, now);
    const lastEntry = dateRows[dateRows.length - 1];
    const endDateMs = new Date(lastEntry.year, lastEntry.month - 1, lastEntry.day).getTime();

    if (!latestCandidate || endDateMs >= latestCandidate.endDateMs) {
      latestCandidate = {
        sheet: sheet,
        sheetName: sheetName,
        dateRows: dateRows,
        endDateMs: endDateMs
      };
    }
  });

  return latestCandidate;
}

/**
 * セルの値/表示文字列から { month, day } を抽出する
 */
function extractMonthDayFromCell(rawVal, displayVal, timeZone) {
  if (rawVal instanceof Date && !isNaN(rawVal.getTime())) {
    const formatted = Utilities.formatDate(rawVal, timeZone, 'M/d');
    const parts = formatted.split('/');
    return { month: parseInt(parts[0], 10), day: parseInt(parts[1], 10) };
  }

  const text = (displayVal || (rawVal ? rawVal.toString() : '')).trim();
  const ymdMatch = text.match(/^\d{4}[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (ymdMatch) {
    return { month: parseInt(ymdMatch[1], 10), day: parseInt(ymdMatch[2], 10) };
  }

  const mdMatch = text.match(/^(\d{1,2})[\/\-](\d{1,2})/);
  if (mdMatch) {
    return { month: parseInt(mdMatch[1], 10), day: parseInt(mdMatch[2], 10) };
  }

  return null;
}

/**
 * シフト期間の終了月と現在日から各行の年を推定して付与する
 */
function assignYearsToShiftEntries(rawEntries, now) {
  const endMonth = rawEntries[rawEntries.length - 1].month;
  const nowMonth = now.getMonth() + 1;

  let endYear = now.getFullYear();
  const diff = endMonth - nowMonth;
  if (diff < -6) {
    endYear += 1;
  } else if (diff > 6) {
    endYear -= 1;
  }

  return rawEntries.map(entry => ({
    rowIndex: entry.rowIndex,
    year: entry.month > endMonth ? endYear - 1 : endYear,
    month: entry.month,
    day: entry.day,
    weekday: entry.weekday
  }));
}

/**
 * 出勤日一覧から RFC 5545 準拠の .ics ファイル文字列を生成する
 */
function buildShiftIcsContent(memberName, workDays, sheetName) {
  const dtstamp = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  const memberHash = computeShortMd5Hex(memberName);
  const lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//ShiftGenerator//ShiftCalendar//JA',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    'X-WR-CALNAME:シフト出勤予定'
  ];

  workDays.forEach(wd => {
    const startStr = formatYyyyMmDd(wd.year, wd.month, wd.day);
    // RFC 5545 の終日予定 (VALUE=DATE) では DTEND は終了日の翌日を指定する
    const nextDate = new Date(wd.year, wd.month - 1, wd.day + 1);
    const endStr = formatYyyyMmDd(
      nextDate.getFullYear(),
      nextDate.getMonth() + 1,
      nextDate.getDate()
    );

    const uid = `shift-${startStr}-${memberHash}@shift-generator`;
    const description = `${sheetName.replace('_', ' ')} 出勤予定（${wd.month}/${wd.day} ${wd.weekday}）`;

    lines.push('BEGIN:VEVENT');
    lines.push(`UID:${uid}`);
    lines.push(`DTSTAMP:${dtstamp}`);
    lines.push(`DTSTART;VALUE=DATE:${startStr}`);
    lines.push(`DTEND;VALUE=DATE:${endStr}`);
    lines.push(`SUMMARY:${escapeIcsText(ICS_EVENT_TITLE)}`);
    lines.push(`DESCRIPTION:${escapeIcsText(description)}`);
    lines.push('END:VEVENT');
  });

  lines.push('END:VCALENDAR');

  return lines.map(foldIcsLine).join('\r\n') + '\r\n';
}

/**
 * YYYYMMDD 形式へフォーマットする
 */
function formatYyyyMmDd(year, month, day) {
  const mm = ('0' + month).slice(-2);
  const dd = ('0' + day).slice(-2);
  return `${year}${mm}${dd}`;
}

/**
 * メンバー名から安定した短い16進ハッシュを生成する（UID用）
 */
function computeShortMd5Hex(text) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8);
  return digest.slice(0, 6).map(byte => {
    const val = byte < 0 ? byte + 256 : byte;
    return ('0' + val.toString(16)).slice(-2);
  }).join('');
}

/**
 * RFC 5545 のテキストエスケープ処理
 */
function escapeIcsText(text) {
  return String(text)
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\r?\n/g, '\\n');
}

/**
 * UTF-8 1文字分のバイト長を返す
 */
function getUtf8CharByteLength(charStr) {
  const cp = charStr.codePointAt(0);
  if (cp <= 0x7F) return 1;
  if (cp <= 0x7FF) return 2;
  if (cp <= 0xFFFF) return 3;
  return 4;
}

/**
 * RFC 5545 の 75 オクテット行折り返し（UTF-8文字境界を壊さない）
 */
function foldIcsLine(line) {
  const maxBytes = 75;
  const chunks = [];
  let current = '';
  let currentBytes = 0;

  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    const code = ch.charCodeAt(0);
    // サロゲートペア対応
    let charStr = ch;
    if (code >= 0xD800 && code <= 0xDBFF && i + 1 < line.length) {
      charStr += line[++i];
    }
    const charBytes = getUtf8CharByteLength(charStr);
    const limit = chunks.length === 0 ? maxBytes : maxBytes - 1; // 継続行は先頭に半角スペース1byte分

    if (currentBytes + charBytes > limit && current.length > 0) {
      chunks.push(current);
      current = ' ' + charStr;
      currentBytes = 1 + charBytes;
    } else {
      current += charStr;
      currentBytes += charBytes;
    }
  }
  if (current.length > 0) {
    chunks.push(current);
  }
  return chunks.join('\r\n');
}

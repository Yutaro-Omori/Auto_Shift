// ============================================================
//  定数
// ============================================================
const M_VALUES = [0, 1, 2, 3, 4];  // 均等化の許容偏差 (出勤回数 ± m)
const N_VALUES = [2, 3, 4];         // n連勤禁止 (2=1日おき, 3=2連勤まで可, 4=3連勤まで可)
const SOLVER_TIMEOUT_MS = 330000;   // 5分30秒でタイムアウト → フォールバックへ

// ============================================================
//  フォームID/URL 抽出・安全なフォームオープン
// ============================================================

/**
 * 入力文字列（フォームID単体、編集用URL、または回答用URL）からフォームIDを抽出・検証する
 */
function extractFormIdFromInput(rawInput) {
  if (!rawInput) return '';
  const trimmed = rawInput.toString().trim();
  if (!trimmed) return '';

  // 回答用（公開）URL (/d/e/1FAIpQL...) または公開ID (1FAIpQL...) の誤入力を検出
  if (/\/forms\/d\/e\//.test(trimmed) || /^1FAIpQL[a-zA-Z0-9_-]+$/.test(trimmed)) {
    throw new Error(
      '入力されたのは「回答用（公開）URL/ID（1FAIpQL...）」です。\n' +
      'Googleフォーム編集画面のURL（https://docs.google.com/forms/d/【ここのID】/edit）のID、または編集用URL全体を指定してください。\n' +
      '※フォームにアクセスできない場合は、メニューの「回答シートから直接シフトを作成」をご利用ください。'
    );
  }

  // URL形式 (https://docs.google.com/forms/d/<ID>/edit 等) からID部分を抽出
  const urlMatch = trimmed.match(/\/forms\/d\/([a-zA-Z0-9_-]+)/);
  if (urlMatch) {
    return urlMatch[1];
  }

  return trimmed;
}

/**
 * フォームIDまたは編集URLから安全にフォームを開く（失敗時は原因診断付きエラーを投げる）
 */
function openFormByIdOrUrl(rawInput) {
  const formId = extractFormIdFromInput(rawInput);
  if (!formId) throw new Error('フォームIDが指定されていません。');

  try {
    return FormApp.openById(formId);
  } catch (e) {
    let currentUser = '';
    try {
      currentUser = Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '';
    } catch (_) {}

    const accountHint = currentUser
      ? `\n現在の実行アカウント: ${currentUser}`
      : '';

    throw new Error(
      `フォームを開けませんでした（ID: ${formId}）。\n` +
      `元エラー: ${e.message}${accountHint}\n\n` +
      `【主な原因と対処法】\n` +
      `1. テストフォームをゴミ箱に移動・削除した\n` +
      `2. 編集用URL（/d/〇〇/edit）以外のIDが設定されている\n` +
      `3. 複数Googleアカウントに同時ログインしており、フォーム作成アカウントと権限が一致しない\n\n` +
      `※フォーム本体を開けない場合でも、スプレッドシートに回答データがあればメニューの「回答シートから直接シフトを作成」からシフト表を作成できます。`
    );
  }
}

// ============================================================
//  メイン関数: フォームデータ取得 → 最適化 → スプレッドシート出力
// ============================================================
function generateShiftTable(formId) {
  if (!formId) throw new Error('フォームIDが指定されていません。');

  const normalizedId = extractFormIdFromInput(formId);

  // 1. フォームの取得とメタデータの動的解析
  let form;
  try {
    form = openFormByIdOrUrl(normalizedId);
  } catch (openErr) {
    // フォールバック: スプレッドシート上に同じフォームIDに紐づく回答シートがあれば自動救済
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const linkedSheet = findResponseSheetByFormId(ss, normalizedId);
    if (linkedSheet) {
      console.log(`フォーム本体を開けなかったため、紐づく回答シート「${linkedSheet.getName()}」からシフトを作成します。`);
      generateShiftTableFromResponseSheet(linkedSheet);
      return;
    }
    throw openErr;
  }

  const items = form.getItems();
  const formTitle = form.getTitle();

  // メンバーリストはメンバー名簿シートから取得（フォームの氏名選択項目は廃止）
  const memberChoices = getMemberList();
  let originalDateRows = [];

  items.forEach(item => {
    const title = item.getTitle();
    if (title === '出勤の可否を選択して下さい。') {
      originalDateRows = item.asGridItem().getRows();
    }
  });

  if (memberChoices.length === 0) throw new Error('メンバー名簿にメンバーが登録されていません。');
  if (originalDateRows.length === 0) throw new Error('日付リストを取得できませんでした。');

  // メールアドレス → 氏名 のマッピング（メンバー名簿C列）
  const emailToName = getMemberEmailToNameMap();

  // 2. 各回答者の出勤可能日マップを構築
  const attendanceMap = {};
  memberChoices.forEach(member => {
    attendanceMap[member] = {};
    originalDateRows.forEach(date => { attendanceMap[member][date] = false; });
  });

  form.getResponses().forEach(response => {
    // 回答者のメールアドレスから氏名を特定
    const email = response.getRespondentEmail() ? response.getRespondentEmail().toString().trim().toLowerCase() : '';
    const respondentName = email ? (emailToName[email] || '') : '';

    let gridAnswers = [];
    response.getItemResponses().forEach(ir => {
      const t = ir.getItem().getTitle();
      if (t === '出勤の可否を選択して下さい。') gridAnswers = ir.getResponse();
    });
    if (respondentName && gridAnswers && attendanceMap[respondentName]) {
      originalDateRows.forEach(date => { attendanceMap[respondentName][date] = false; });
      gridAnswers.forEach((answer, index) => {
        if (answer === '出勤可能' && originalDateRows[index]) {
          attendanceMap[respondentName][originalDateRows[index]] = true;
        }
      });
    }
  });

  buildAndOutputShiftTable(memberChoices, originalDateRows, attendanceMap, formTitle);
}

/**
 * スプレッドシート上の「フォームの回答」シートから直接シフト表を作成する
 * （フォームIDエラーやフォーム削除・権限不一致時のフォールバック／直接実行用）
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet=} targetSheet 省略時はアクティブシートまたは最新の回答シート
 * @return {string} 使用した回答シート名
 */
function generateShiftTableFromResponseSheet(targetSheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = targetSheet || resolveDefaultResponseSheet(ss);
  if (!sheet) {
    throw new Error('有効な「フォームの回答」シートが見つかりません。');
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 2) {
    throw new Error(`シート「${sheet.getName()}」にデータがありません。`);
  }

  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => h.trim());
  const parsedCols = parseResponseSheetColumns(headers);

  if (parsedCols.dateCols.length === 0) {
    throw new Error(`シート「${sheet.getName()}」から出勤可否の日付列（「出勤の可否を選択して下さい。 [M/D (曜)]」）が見つかりませんでした。`);
  }

  const memberChoices = getMemberList();
  if (memberChoices.length === 0) {
    throw new Error('メンバー名簿にメンバーが登録されていません。');
  }

  const emailToName = getMemberEmailToNameMap();
  const originalDateRows = parsedCols.dateCols.map(c => c.dateLabel);

  const attendanceMap = {};
  memberChoices.forEach(member => {
    attendanceMap[member] = {};
    originalDateRows.forEach(date => { attendanceMap[member][date] = false; });
  });

  if (lastRow >= 2) {
    const rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues();
    rows.forEach(row => {
      let respondentName = '';
      if (parsedCols.emailColIdx >= 0) {
        const email = (row[parsedCols.emailColIdx] || '').trim().toLowerCase();
        if (email && emailToName[email]) {
          respondentName = emailToName[email];
        }
      }
      // 旧形式フォールバック: 氏名列がある場合
      if (!respondentName && parsedCols.nameColIdx >= 0) {
        respondentName = (row[parsedCols.nameColIdx] || '').trim();
      }

      if (!respondentName || !attendanceMap[respondentName]) return;

      // 同一人物の複数行がある場合は後ろ（最新）の行で上書き
      originalDateRows.forEach(date => { attendanceMap[respondentName][date] = false; });
      parsedCols.dateCols.forEach(colInfo => {
        const val = (row[colInfo.colIdx] || '').trim();
        if (val === '出勤可能' || val === '○') {
          attendanceMap[respondentName][colInfo.dateLabel] = true;
        }
      });
    });
  }

  // フォームタイトルをリンク先または日付範囲から推定
  let formTitle = '';
  try {
    const linkedUrl = sheet.getFormUrl();
    if (linkedUrl) {
      const linkedId = extractFormIdFromInput(linkedUrl);
      if (linkedId) {
        formTitle = FormApp.openById(linkedId).getTitle();
      }
    }
  } catch (_) {
    // フォームが開けない場合は日付範囲からタイトルを組み立てる
  }

  if (!formTitle) {
    const firstMd = originalDateRows[0].split(' ')[0];
    const lastMd = originalDateRows[originalDateRows.length - 1].split(' ')[0];
    formTitle = `${firstMd}〜${lastMd} シフト希望`;
  }

  buildAndOutputShiftTable(memberChoices, originalDateRows, attendanceMap, formTitle);
  return sheet.getName();
}

/**
 * 回答シートのヘッダーからメールアドレス列・氏名列・日付列を解析する
 */
function parseResponseSheetColumns(headers) {
  let emailColIdx = -1;
  let nameColIdx = -1;
  const dateCols = [];

  headers.forEach((h, idx) => {
    const lower = h.toLowerCase();
    if (emailColIdx === -1 && (lower.includes('メールアドレス') || lower.includes('email'))) {
      emailColIdx = idx;
      return;
    }
    if (nameColIdx === -1 && h === '氏名を選択して下さい') {
      nameColIdx = idx;
      return;
    }
    const bracketMatch = h.match(/\[(\d{1,2}\/\d{1,2}\s*\([^)]+\))\]/);
    if (bracketMatch) {
      dateCols.push({ colIdx: idx, dateLabel: bracketMatch[1].trim() });
    }
  });

  return { emailColIdx, nameColIdx, dateCols };
}

/**
 * シートがフォーム回答シートかどうか判定する
 */
function isFormResponseSheet(sheet) {
  if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 2) return false;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(h => h.trim());
  const parsed = parseResponseSheetColumns(headers);
  return parsed.dateCols.length > 0;
}

/**
 * 指定フォームIDにリンクされている回答シートを探す
 */
function findResponseSheetByFormId(ss, formId) {
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    if (!isFormResponseSheet(s)) continue;
    try {
      const url = s.getFormUrl();
      if (url && url.indexOf(formId) !== -1) {
        return s;
      }
    } catch (_) {}
  }
  return null;
}

/**
 * アクティブシートまたは最新の回答シートを取得する
 */
function resolveDefaultResponseSheet(ss) {
  const active = ss.getActiveSheet();
  if (isFormResponseSheet(active)) {
    return active;
  }

  const candidates = ss.getSheets().filter(isFormResponseSheet);
  if (candidates.length === 0) return null;

  // シート名の末尾番号や最終タイムスタンプで最新のシートを選択
  let best = candidates[0];
  let bestTime = -1;
  candidates.forEach(s => {
    const lastRow = s.getLastRow();
    let ts = 0;
    if (lastRow >= 2) {
      const val = s.getRange(lastRow, 1).getValue();
      if (val instanceof Date && !isNaN(val.getTime())) {
        ts = val.getTime();
      }
    }
    if (ts >= bestTime) {
      bestTime = ts;
      best = s;
    }
  });
  return best;
}

/**
 * 共通処理: 集計済みマップから最適化ソルバーを実行してシフト表シートに出力する
 */
function buildAndOutputShiftTable(memberChoices, originalDateRows, attendanceMap, formTitle) {
  // 3. 日付ごとの候補者リスト構築 & 誰も出勤不可の日を除外
  const candidatesMap = {};
  originalDateRows.forEach(date => {
    candidatesMap[date] = memberChoices.filter(m => attendanceMap[m][date]);
  });
  const filteredDateRows = originalDateRows.filter(d => candidatesMap[d].length > 0);

  // 4. 最適化ソルバー実行
  const solveResult = solveShift(filteredDateRows, candidatesMap, memberChoices, formTitle);
  const assignedMap = solveResult.assignment;

  // 5. スプレッドシートへの出力処理
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let targetMonth = '';
  try {
    const period = formTitle.split(' ')[0];     // "6/11〜7/10"
    const endStr = period.split('〜')[1];        // "7/10"
    targetMonth = endStr.split('/')[0];          // "7"
  } catch (e) {
    targetMonth = String((new Date().getMonth() + 2) % 12 || 12);
  }
  const sheetName = `${targetMonth}月_シフト表`;

  let sheet = ss.getSheetByName(sheetName);
  if (sheet) ss.deleteSheet(sheet);
  sheet = ss.insertSheet(sheetName);

  if (originalDateRows.length === 0) {
    sheet.getRange(1, 1).setValue('出勤希望日（日付リスト）が設定されていません。').setFontWeight('bold');
    return;
  }

  const lastCol = memberChoices.length + 2; // A:日付, B:曜日, C~:メンバー
  const lastRow = originalDateRows.length + 4; // 1:タイトル, 2:ヘッダー, 3~:日付データ, 出勤日数, 電話番号

  const outputData = [];

  // 1行目: タイトル
  const titleRow = Array(lastCol).fill('');
  if (!solveResult.success) {
    titleRow[0] = `${targetMonth}月 シフト表  ※制約内での最適解が見つからなかったため近似解を使用しています`;
  } else {
    titleRow[0] = `${targetMonth}月 シフト表`;
  }
  outputData.push(titleRow);

  // 2行目: ヘッダー
  const header = ['日付', '曜日'];
  memberChoices.forEach(m => header.push(m));
  outputData.push(header);

  // 3行目以降: 日付データ
  originalDateRows.forEach(dateStr => {
    const dMatch = dateStr.split(' ')[0]; // '7/1'
    const wMatch = dateStr.match(/\((.+?)\)/);
    const week = wMatch ? wMatch[1] : '';
    
    const row = [dMatch, week];
    memberChoices.forEach(member => {
      row.push(assignedMap[dateStr] === member ? '○' : '');
    });
    outputData.push(row);
  });

  // 出勤日数行: 出勤回数 (メンバー別)
  const totalRow = ['出勤日数', ''];
  memberChoices.forEach(() => totalRow.push(''));
  outputData.push(totalRow);

  // 電話番号行: メンバー別電話番号
  const phoneMap = getMemberPhoneMap();
  const phoneRow = ['電話番号', ''];
  memberChoices.forEach(member => {
    phoneRow.push(phoneMap[member] || '');
  });
  outputData.push(phoneRow);

  sheet.getRange(1, 1, lastRow, lastCol).setValues(outputData);

  // 数式の設定 (各メンバーごとの合計出勤日数)
  const lastDateRow = lastRow - 2;
  const totalRowIdx = lastRow - 1;
  for (let c = 3; c <= lastCol; c++) {
    const colLetter = getColumnLetter(c);
    sheet.getRange(totalRowIdx, c).setFormula(`=COUNTIF(${colLetter}3:${colLetter}${lastDateRow},"○")`);
  }

  applyDesignStyles(sheet, lastRow, lastCol, originalDateRows, solveResult.success);
  console.log('シフト表の生成が完了しました。');
}

// ============================================================
//  ソルバー: (m, n) の二重ループでバックトラッキングを呼び出す
// ============================================================
function solveShift(filteredDateRows, candidatesMap, memberChoices, formTitle) {
  const startTime = new Date().getTime();
  const D = filteredDateRows.length;
  const K = memberChoices.length;

  // カレンダー連続日チェック用に日付オブジェクトをパース
  const calDates = filteredDateRows.map(d => parseFormDateStr(d, formTitle));

  // 隣接する日付ペアが連続カレンダー日かどうかを事前計算 (isConsecPair[i] = i番目とi+1番目が連続かどうか)
  const isConsecPair = [];
  for (let i = 0; i < D - 1; i++) {
    isConsecPair.push(isConsecutiveCalDay(calDates[i], calDates[i + 1]));
  }

  // 候補者の可否を2次元配列で高速ルックアップ用に事前計算
  // canWork[dayIdx][memberIdx] = true/false
  const canWork = filteredDateRows.map(date =>
    memberChoices.map(member => candidatesMap[date].includes(member))
  );

  for (let mi = 0; mi < M_VALUES.length; mi++) {
    const m = M_VALUES[mi];
    for (let ni = 0; ni < N_VALUES.length; ni++) {
      const n = N_VALUES[ni];

      if (new Date().getTime() - startTime > SOLVER_TIMEOUT_MS) {
        console.log(`タイムアウト (m=${m}, n=${n}) → グリーディフォールバックへ移行`);
        return { assignment: greedyFallback(filteredDateRows, candidatesMap, memberChoices), success: false };
      }

      const minShifts = Math.max(0, Math.floor(D / K) - m);
      const maxShifts = Math.ceil(D / K) + m;

      console.log(`探索中: m=${m}, n=${n} (出勤回数 ${minShifts}〜${maxShifts}日, ${n - 1}連勤以内)`);

      // バックトラッキング用の状態を初期化
      const workCounts = {};
      // consecCounts[member]: そのメンバーの「直前に割り当てられた連続出勤数」
      const consecCounts = {};
      // lastAssignedIdx[member]: そのメンバーが最後に割り当てられた filteredDateRows のインデックス (-1 = 未割り当て)
      const lastAssignedIdx = {};
      memberChoices.forEach(mem => {
        workCounts[mem] = 0;
        consecCounts[mem] = 0;
        lastAssignedIdx[mem] = -1;
      });

      const result = backtrack(
        0, {}, workCounts, consecCounts, lastAssignedIdx,
        isConsecPair, canWork, filteredDateRows, candidatesMap, memberChoices,
        minShifts, maxShifts, n, startTime, D, K
      );

      if (result !== null) {
        console.log(`解発見: m=${m}, n=${n}`);
        return { assignment: result, success: true, m, n };
      }
    }
  }

  // 全組み合わせ試行失敗
  console.log('すべての (m, n) 組み合わせで解が見つかりませんでした。グリーディフォールバックへ移行します。');
  return { assignment: greedyFallback(filteredDateRows, candidatesMap, memberChoices), success: false };
}

// ============================================================
//  バックトラッキング（再帰）
// ============================================================
function backtrack(dayIdx, assignment, workCounts, consecCounts, lastAssignedIdx,
                   isConsecPair, canWork, filteredDateRows, candidatesMap, memberChoices,
                   minShifts, maxShifts, n, startTime, D, K) {

  // タイムアウトチェック（10ステップごと）
  if (dayIdx % 10 === 0 && new Date().getTime() - startTime > SOLVER_TIMEOUT_MS) return null;

  // ベースケース: 全日程を割り当て完了
  if (dayIdx === D) {
    for (let ki = 0; ki < K; ki++) {
      if (workCounts[memberChoices[ki]] < minShifts) return null;
    }
    return Object.assign({}, assignment);
  }

  // 枝刈り: 残り日数で全員の最低出勤回数を達成できるかチェック
  for (let ki = 0; ki < K; ki++) {
    const mem = memberChoices[ki];
    const needed = minShifts - workCounts[mem];
    if (needed <= 0) continue;
    let possible = 0;
    for (let di = dayIdx; di < D; di++) {
      if (canWork[di][ki]) possible++;
    }
    if (possible < needed) return null;
  }

  const date = filteredDateRows[dayIdx];

  // 候補者を「現時点での出勤数が少ない順」にソートして均等化を促進
  const candidates = candidatesMap[date].slice().sort((a, b) => workCounts[a] - workCounts[b]);

  for (const candidate of candidates) {
    // 上限チェック
    if (workCounts[candidate] >= maxShifts) continue;

    // 連勤チェック:
    // 「このメンバーが直前（dayIdx-1）に割り当てられており、かつその日とカレンダー上で連続している」場合のみ連勤が継続する
    let newConsec = 1;
    if (lastAssignedIdx[candidate] === dayIdx - 1 && dayIdx > 0 && isConsecPair[dayIdx - 1]) {
      newConsec = consecCounts[candidate] + 1;
    }
    if (newConsec >= n) continue; // n連勤禁止

    // 割り当て
    assignment[date] = candidate;
    workCounts[candidate]++;
    const oldConsec = consecCounts[candidate];
    const oldLastIdx = lastAssignedIdx[candidate];
    consecCounts[candidate] = newConsec;
    lastAssignedIdx[candidate] = dayIdx;

    // 再帰
    const result = backtrack(
      dayIdx + 1, assignment, workCounts, consecCounts, lastAssignedIdx,
      isConsecPair, canWork, filteredDateRows, candidatesMap, memberChoices,
      minShifts, maxShifts, n, startTime, D, K
    );

    if (result !== null) return result;

    // 巻き戻し（バックトラック）
    delete assignment[date];
    workCounts[candidate]--;
    consecCounts[candidate] = oldConsec;
    lastAssignedIdx[candidate] = oldLastIdx;
  }

  return null; // この分岐は解なし
}

// ============================================================
//  グリーディフォールバック（解が見つからない場合の近似解）
// ============================================================
function greedyFallback(filteredDateRows, candidatesMap, memberChoices) {
  const workCounts = {};
  memberChoices.forEach(m => { workCounts[m] = 0; });
  const assignedMap = {};
  let remaining = [];

  // 候補者が1名の日を先に確定
  filteredDateRows.forEach(date => {
    const cands = candidatesMap[date];
    if (cands.length === 1) {
      assignedMap[date] = cands[0];
      workCounts[cands[0]]++;
    } else {
      remaining.push(date);
    }
  });

  // 残りの日を、候補者が少ない順・出勤数が少ないメンバー優先で割り当て
  remaining.sort((a, b) => candidatesMap[a].length - candidatesMap[b].length);
  remaining.forEach(date => {
    const cands = candidatesMap[date];
    let minCount = Infinity, selected = null;
    cands.forEach(mem => {
      if (workCounts[mem] < minCount) {
        minCount = workCounts[mem];
        selected = mem;
      }
    });
    if (selected) {
      assignedMap[date] = selected;
      workCounts[selected]++;
    }
  });

  return assignedMap;
}

// ============================================================
//  日付パーサー: "6/11 (木)" → Date オブジェクト
// ============================================================
function parseFormDateStr(dateStr, formTitle) {
  const match = dateStr.match(/^(\d+)\/(\d+)/);
  if (!match) return null;
  const month = parseInt(match[1]);
  const day = parseInt(match[2]);

  // フォームタイトル "6/11〜7/10 シフト希望" から開始月を取得して年を推定
  let year = new Date().getFullYear();
  try {
    const startMonthStr = formTitle.split('/')[0];
    const startMonth = parseInt(startMonthStr);
    // 対象月が現在月より過去に見える場合は翌年（年末またぎ対応）
    if (month < startMonth - 1) year++;
  } catch (e) { /* 無視 */ }

  return new Date(year, month - 1, day);
}

// ============================================================
//  カレンダー上で連続する日かどうか判定
// ============================================================
function isConsecutiveCalDay(date1, date2) {
  if (!date1 || !date2) return false;
  const next = new Date(date1.getTime());
  next.setDate(next.getDate() + 1);
  return next.getTime() === date2.getTime();
}

// ============================================================
//  列番号 → アルファベット変換ヘルパー
// ============================================================
function getColumnLetter(colNum) {
  let temp, letter = '';
  while (colNum > 0) {
    temp = (colNum - 1) % 26;
    letter = String.fromCharCode(65 + temp) + letter;
    colNum = (colNum - temp - 1) / 26;
  }
  return letter;
}

// ============================================================
//  スプレッドシートのデザイン適用
// ============================================================
function applyDesignStyles(sheet, lastRow, lastCol, dateRows, optimizationSuccess) {
  const fullRange = sheet.getRange(1, 1, lastRow, lastCol);
  fullRange.setFontFamily('Roboto')
           .setFontSize(10)
           .setHorizontalAlignment('center')
           .setVerticalAlignment('middle');
  fullRange.setBorder(true, true, true, true, true, true, '#D0D3D4', SpreadsheetApp.BorderStyle.SOLID);

  // 1. タイトル行（最適化失敗時はオレンジ系で警告色）
  const titleRange = sheet.getRange(1, 1, 1, lastCol);
  titleRange.merge()
            .setFontSize(11)
            .setFontWeight('bold')
            .setBackground(optimizationSuccess ? '#1B3A4B' : '#BF360C')
            .setFontColor('#FFFFFF')
            .setFontFamily('Noto Sans JP');
  sheet.setRowHeight(1, 44);

  // 2. ヘッダー行
  sheet.getRange(2, 1, 1, lastCol)
       .setBackground('#2F3E46')
       .setFontColor('#FFFFFF')
       .setFontWeight('bold');
  sheet.setRowHeight(2, 28);

  // 3. 日付・曜日列
  const dateColRange = sheet.getRange(3, 1, lastRow - 4, 2);
  if (lastRow > 4) {
    dateColRange.setBackground('#F4F6F7').setFontWeight('bold');
  }
  sheet.setColumnWidth(1, 60);
  sheet.setColumnWidth(2, 45);

  // メンバー列の幅
  for (let c = 3; c <= lastCol; c++) {
    sheet.setColumnWidth(c, 80);
  }

  // 4. 集計行・電話番号行 (最下部)
  const summaryRange = sheet.getRange(lastRow - 1, 1, 2, lastCol);
  summaryRange.setBackground('#E5E8E8')
              .setFontWeight('bold');
  sheet.setRowHeight(lastRow - 1, 28);
  sheet.setRowHeight(lastRow, 28);
  sheet.getRange(lastRow - 1, 1, 1, 2).merge().setHorizontalAlignment('center');
  sheet.getRange(lastRow, 1, 1, 2).merge().setHorizontalAlignment('center');

  // 5. 土日行の装飾
  dateRows.forEach((dateStr, index) => {
    const rowIndex = index + 3;
    const wMatch = dateStr.match(/\((.+?)\)/);
    const weekPart = wMatch ? wMatch[1] : '';
    
    if (weekPart === '土') {
      sheet.getRange(rowIndex, 1, 1, lastCol).setBackground('#E8F0FE');
      sheet.getRange(rowIndex, 1, 1, 2).setFontColor('#1A73E8');
    } else if (weekPart === '日') {
      sheet.getRange(rowIndex, 1, 1, lastCol).setBackground('#FCE8E6');
      sheet.getRange(rowIndex, 1, 1, 2).setFontColor('#D93025');
    }
  });

  // 6. 出勤人数が0人の日の動的黄色ハイライト (条件付き書式)
  if (lastRow > 4) {
    const lastDateRow = lastRow - 2;
    const lastColLetter = getColumnLetter(lastCol);
    const conditionalRange = sheet.getRange(3, 1, lastDateRow - 2, lastCol);
    
    // C列(メンバーの最初の列)から最終列までの間に "○" が一つもない行をハイライト
    const rule = SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied(`=COUNTIF($C3:$${lastColLetter}3,"○")=0`)
        .setBackground('#FEF7E0')
        .setFontColor('#B06000')
        .setRanges([conditionalRange])
        .build();
    
    const rules = sheet.getConditionalFormatRules();
    rules.push(rule);
    sheet.setConditionalFormatRules(rules);
  }
}

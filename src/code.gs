const TZ = 'Asia/Tokyo';
const MAX_RECIPIENTS = 5;
const MAX_LOG_ROWS = 1000;
const JUDGE_TRIGGER_HOUR = 5;

const SHEETS = {
  LOG_WEATHER: '天気記録',
  PAST: '過去同日データ',
  CONFIG: '設定',
  EXEC_LOG: '実行ログ',
};

const WEATHER_LABELS = ['晴れ', '曇り', '雨', '雪'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('天気ツール')
    .addItem('サイドバーを開く', 'openSidebar')
    .addSeparator()
    .addItem('前日の正誤判定を実行', 'runJudgeYesterday')
    .addItem('予報メールを今すぐテスト実行', 'runDailyWeatherMail')
    .addSeparator()
    .addItem('自動実行トリガーをセットアップ', 'setupTriggers')
    .addToUi();
}

function openSidebar() {
  initSheets();
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('天気予想・過去ログ');
  SpreadsheetApp.getUi().showSidebar(html);
}

// 必要なシートが無ければ作る（既存シートは触らない）
function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const created = [];

  if (ensureSheet_(ss, SHEETS.LOG_WEATHER, [
    '日付', '予想_天気', '予想_最高気温', '予想登録日時',
    '実績_天気', '実績_最高気温', '実績_最低気温', '実績_湿度',
    '判定_天気', '判定_気温', '気温誤差', 'ステータス', 'メモ'
  ])) created.push(SHEETS.LOG_WEATHER);

  if (ensureSheet_(ss, SHEETS.PAST, [
    '取得日時', '対象日', '天気', '最高気温', '最低気温', '平均湿度', 'メモ'
  ])) created.push(SHEETS.PAST);

  if (ensureSheet_(ss, SHEETS.EXEC_LOG, [
    '日時', '関数', '対象', '結果', '詳細'
  ])) created.push(SHEETS.EXEC_LOG);

  if (!ss.getSheetByName(SHEETS.CONFIG)) {
    const cfgSheet = ss.insertSheet(SHEETS.CONFIG);
    const defaults = [
      ['キー', '値', '説明'],
      ['DRY_RUN', true, 'TRUEの間は上書き更新やメール送信を行わずログ出力のみ'],
      ['地点名', '東京', '表示用の地域名'],
      ['緯度', 35.6812, '対象地域の緯度'],
      ['経度', 139.7671, '対象地域の経度'],
      ['気温許容誤差', 2, 'この値(℃)以内なら気温予想を正解とする'],
      ['メール配信_有効', false, 'TRUEで毎日メール配信'],
      ['メール配信_時刻', 7, '配信する時間帯（0〜23の整数。変更すると自動トリガーも追従）'],
      ['テスト用メール', 'your-test-address@example.com', 'テスト時に使う固定アドレス'],
      ['本番用メール', '', '本番の宛先（カンマ区切り・最大5件）'],
      ['配信_天気と気温', true, '予報メールに含める'],
      ['配信_洗濯指数', true, '予報メールに含める'],
      ['配信_傘指数', true, '予報メールに含める'],
      ['配信_服装目安', true, '予報メールに含める'],
      ['配信_昨日の予想結果', true, '予報メールに含める'],
      ['配信_昨年の同日天気', true, '予報メールに含める'],
    ];
    cfgSheet.getRange(1, 1, defaults.length, 3).setValues(defaults);
    cfgSheet.setFrozenRows(1);
    cfgSheet.autoResizeColumns(1, 3);
    created.push(SHEETS.CONFIG);
  }

  return created;
}

function ensureSheet_(ss, name, headers) {
  if (ss.getSheetByName(name)) return false;
  const sheet = ss.insertSheet(name);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  return true;
}

// ===== サイドバーから呼ばれる関数 =====

function getInitialSidebarData() {
  const created = initSheets();
  const cfg = loadConfig_();
  const today = new Date();
  const tomorrow = addDays_(today, 1);
  const mailHour = parseFiniteNumber_(cfg['メール配信_時刻']);

  return {
    locationName: cfg['地点名'] || '東京',
    dryRun: toBool_(cfg['DRY_RUN']),
    mailHour: mailHour !== null ? mailHour : 7,
    todayStr: formatDate_(today),
    tomorrowStr: formatDate_(tomorrow),
    currentYear: today.getFullYear(),
    createdSheets: created,
  };
}

function saveForecast(input) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    throw new Error('他の処理が実行中です。少し待ってからやり直してください。');
  }

  try {
    initSheets();
    const dateStr = String(input.date || '').trim();
    const weather = String(input.weather || '').trim();
    const temp = parseFiniteNumber_(input.temp);
    const memo = String(input.memo || '').trim();

    if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) {
      throw new Error('日付の形式が正しくありません。');
    }
    if (!WEATHER_LABELS.includes(weather)) {
      throw new Error('天気は「晴れ・曇り・雨・雪」から選んでください。');
    }
    if (temp === null || temp < -50 || temp > 60) {
      throw new Error('予想最高気温は -50〜60 の数値で入力してください。');
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.LOG_WEATHER);
    const nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    let existingRow = null;

    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (normalizeDateValue_(rows[i][0]) === dateStr) {
          targetRow = i + 2;
          existingRow = rows[i];
          break;
        }
      }
    }

    if (targetRow === -1) {
      sheet.appendRow([
        dateStr, weather, temp, nowStr,
        '', '', '', '',
        '', '', '', '未判定', memo
      ]);
      writeLog_('saveForecast', dateStr, 'OK', `新規登録: ${weather} / ${temp}℃`);
      return { message: `${dateStr} の予想を登録しました。` };
    }

    if (String(existingRow[11] || '').trim() === '判定済') {
      throw new Error(`${dateStr} はすでに判定済みのため、予想を変更できません。`);
    }

    const cfg = loadConfig_();
    if (toBool_(cfg['DRY_RUN'])) {
      writeLog_('saveForecast', dateStr, 'DRY_RUN', `既存行(${targetRow}行目)の更新予定: ${weather} / ${temp}℃`);
      return { message: `[DRY_RUN] ${dateStr} は既存行があるため更新をスキップしました（ログ出力済）。` };
    }

    existingRow[0] = dateStr;
    existingRow[1] = weather;
    existingRow[2] = temp;
    existingRow[3] = nowStr;
    if (memo !== '') existingRow[12] = memo;
    sheet.getRange(targetRow, 1, 1, 13).setValues([existingRow]);

    writeLog_('saveForecast', dateStr, 'OK', `既存行更新: ${weather} / ${temp}℃`);
    return { message: `${dateStr} の予想を更新しました。` };
  } finally {
    lock.releaseLock();
  }
}

function fetchPastDayWeather(baseDateStr, year) {
  initSheets();
  const cfg = loadConfig_();
  return fetchPastDayWeatherCore_(baseDateStr, year, cfg);
}

function fetchPastDayWeatherCore_(baseDateStr, year, cfg) {
  const y = parseFiniteNumber_(year);
  const currentYear = new Date().getFullYear();
  if (y === null || !Number.isInteger(y) || y < 1940 || y > currentYear) {
    throw new Error(`取得できる年は 1940〜${currentYear} までです。`);
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(baseDateStr || '').trim())) {
    throw new Error('基準日の形式が不正です。');
  }

  const mmdd = String(baseDateStr).trim().slice(5);
  let targetDate = `${y}-${mmdd}`;
  if (mmdd === '02-29' && !isLeapYear_(y)) {
    targetDate = `${y}-02-28`;
  }

  const data = fetchWeatherForDate_(targetDate, cfg);
  return {
    date: targetDate,
    weather: data.weather,
    tempMax: data.tempMax,
    tempMin: data.tempMin,
    humidity: data.humidity,
  };
}

function savePastDayWeather(record) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('処理が混み合っています。');

  try {
    initSheets();
    if (!record || !/^\d{4}-\d{2}-\d{2}$/.test(String(record.date || ''))) {
      throw new Error('保存対象のデータが不正です。もう一度取得してください。');
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.PAST);
    const nowStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([
      nowStr,
      String(record.date),
      String(record.weather || ''),
      record.tempMax ?? '',
      record.tempMin ?? '',
      record.humidity ?? '',
      String(record.memo || '').trim(),
    ]);
    writeLog_('savePastDayWeather', record.date, 'OK', '過去データ追記');
    return { message: `${record.date} のデータをシートに記録しました。` };
  } finally {
    lock.releaseLock();
  }
}

function setupTriggersFromSidebar() {
  const mailHour = setupTriggersCore_();
  return {
    message: `トリガーを反映しました（正誤判定: ${JUDGE_TRIGGER_HOUR}時台 / メール: ${mailHour}時台 / 設定変更の自動追従ON）`,
    mailHour: mailHour,
  };
}

// ===== 正誤判定（毎朝トリガー or 手動実行） =====

function runJudgeYesterday() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;

  try {
    initSheets();
    const cfg = loadConfig_();
    const dryRun = toBool_(cfg['DRY_RUN']);
    const rawTol = parseFiniteNumber_(cfg['気温許容誤差']);
    const tolerance = (rawTol !== null && rawTol >= 0) ? rawTol : 2;
    const yesterdayStr = formatDate_(addDays_(new Date(), -1));

    const actual = fetchWeatherForDate_(yesterdayStr, cfg);
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.LOG_WEATHER);
    const lastRow = sheet.getLastRow();

    let targetRow = -1;
    let existing = null;

    if (lastRow >= 2) {
      const rows = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (normalizeDateValue_(rows[i][0]) === yesterdayStr) {
          targetRow = i + 2;
          existing = rows[i];
          break;
        }
      }
    }

    let weatherJudge = '未予想';
    let tempJudge = '未予想';
    let tempDiff = '';

    if (existing && String(existing[1] || '').trim() !== '') {
      weatherJudge = (String(existing[1]).trim() === actual.weather) ? '○' : '×';
    }
    const predictedTemp = existing ? parseFiniteNumber_(existing[2]) : null;
    if (predictedTemp !== null) {
      const diff = round1_(actual.tempMax - predictedTemp);
      tempDiff = diff;
      tempJudge = Math.abs(diff) <= tolerance ? '○' : '×';
    }

    const resultCols = [
      actual.weather, actual.tempMax, actual.tempMin, actual.humidity,
      weatherJudge, tempJudge, tempDiff, '判定済'
    ];

    if (dryRun) {
      writeLog_('runJudgeYesterday', yesterdayStr, 'DRY_RUN', `実績:${actual.weather}/${actual.tempMax}℃ 判定:${weatherJudge}/${tempJudge}`);
      return;
    }

    if (targetRow === -1) {
      sheet.appendRow([yesterdayStr, '', '', '', ...resultCols, '']);
    } else {
      sheet.getRange(targetRow, 5, 1, 8).setValues([resultCols]);
    }

    writeLog_('runJudgeYesterday', yesterdayStr, 'OK', `実績:${actual.weather}/${actual.tempMax}℃ 判定:${weatherJudge}/${tempJudge}`);
  } catch (err) {
    writeLog_('runJudgeYesterday', '-', 'ERROR', err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// ===== 天気予報メール配信（2ルート入口） =====

// ルート1：設定シートの時刻に連動する自動トリガー / メニュー実行用
function runDailyWeatherMail() {
  executeDailyWeatherMail_('auto_or_menu');
}

// ルート2：GASのトリガー画面から手動で時間設定したい場合の入口
function runDailyWeatherMailManualTrigger() {
  executeDailyWeatherMail_('manual_trigger');
}

function executeDailyWeatherMail_(routeLabel) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    writeLog_('executeDailyWeatherMail', routeLabel, 'SKIP', '他ルートの実行と重複したためスキップ');
    return;
  }

  try {
    initSheets();
    const cfg = loadConfig_();
    const dryRun = toBool_(cfg['DRY_RUN']);
    const todayStr = formatDate_(new Date());

    if (!dryRun && !toBool_(cfg['メール配信_有効'])) {
      writeLog_('executeDailyWeatherMail', `${todayStr} (${routeLabel})`, 'SKIP', 'メール配信_有効がFALSE');
      return;
    }

    const props = PropertiesService.getScriptProperties();
    if (!dryRun && props.getProperty('LAST_MAIL_SENT_DATE') === todayStr) {
      writeLog_('executeDailyWeatherMail', `${todayStr} (${routeLabel})`, 'SKIP', '本日分は送信済み');
      return;
    }

    const recipients = resolveRecipients_(cfg, dryRun);
    if (recipients.length === 0) {
      writeLog_('executeDailyWeatherMail', `${todayStr} (${routeLabel})`, 'ERROR', '有効な送信先アドレスがありません');
      return;
    }

    const forecast = fetchForecastToday_(cfg);
    const subject = `【天気予報】${todayStr} ${cfg['地点名'] || '東京'}：${forecast.weather}（最高${forecast.tempMax}℃）`;
    const body = buildMailBody_(todayStr, cfg, forecast);

    if (dryRun) {
      const masked = recipients.map(maskEmail_).join(', ');
      writeLog_('executeDailyWeatherMail', `${todayStr} (${routeLabel})`, 'DRY_RUN', `宛先:[${masked}] 件名:${subject}\n${body.slice(0, 200)}...`);
      return;
    }

    const remaining = MailApp.getRemainingDailyQuota();
    if (remaining < recipients.length) {
      throw new Error(`メール送信上限が不足しています（残り ${remaining} 通 / 必要 ${recipients.length} 通）。`);
    }

    MailApp.sendEmail({
      to: recipients[0],
      bcc: recipients.slice(1).join(','),
      subject: subject,
      body: body,
    });

    props.setProperty('LAST_MAIL_SENT_DATE', todayStr);
    writeLog_('executeDailyWeatherMail', `${todayStr} (${routeLabel})`, 'OK', `送信完了(${recipients.length}件): ${recipients.map(maskEmail_).join(', ')}`);
  } catch (err) {
    writeLog_('executeDailyWeatherMail', routeLabel, 'ERROR', err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function buildMailBody_(todayStr, cfg, f) {
  const lines = [];
  lines.push(`${todayStr}（${cfg['地点名'] || '東京'}）の天気予報です。`);
  lines.push('');

  if (toBool_(cfg['配信_天気と気温'])) {
    lines.push('■ 今日の天気・気温');
    lines.push(`天気：${f.weather}`);
    lines.push(`気温：最高 ${f.tempMax}℃ / 最低 ${f.tempMin}℃`);
    lines.push(`湿度：平均 ${f.humidity}% / 降水確率 ${f.pop}%`);
    lines.push('');
  }

  if (toBool_(cfg['配信_洗濯指数'])) {
    const laundry = calcLaundryIndex_(f);
    lines.push(`■ 洗濯物指数：${laundry.score} / 5（${laundry.label}）`);
    lines.push(laundry.comment);
    lines.push('');
  }

  if (toBool_(cfg['配信_傘指数'])) {
    lines.push(`■ 傘の目安：${calcUmbrellaAdvice_(f)}`);
    lines.push('');
  }

  if (toBool_(cfg['配信_服装目安'])) {
    lines.push(`■ 服装の目安：${calcClothingAdvice_(f)}`);
    lines.push('');
  }

  if (toBool_(cfg['配信_昨日の予想結果'])) {
    const yest = getYesterdayJudgeSummary_();
    if (yest) {
      lines.push('■ 昨日の予想結果');
      lines.push(yest);
      lines.push('');
    }
  }

  if (toBool_(cfg['配信_昨年の同日天気'])) {
    try {
      const lastYear = new Date().getFullYear() - 1;
      const past = fetchPastDayWeatherCore_(todayStr, lastYear, cfg);
      const humText = past.humidity !== '' ? `${past.humidity}%` : '-';
      lines.push(`■ 昨年の今日（${past.date}）`);
      lines.push(`${past.weather} / 最高 ${past.tempMax}℃ / 最低 ${past.tempMin}℃ / 湿度 ${humText}`);
      lines.push('');
    } catch (e) {
      // 過去取得だけ失敗してもメール自体は止めない
    }
  }

  return lines.join('\n');
}

// ===== 生活指数の算出 =====

function calcLaundryIndex_(f) {
  if (f.weather === '雨' || f.weather === '雪' || f.pop >= 60) {
    return { score: 1, label: '部屋干し推奨', comment: '雨や雪の恐れが高いため外干しは厳しそうです。' };
  }
  let score = 3;
  if (f.weather === '晴れ') score += 1;
  if (f.humidity <= 55) score += 1;
  if (f.humidity >= 80 || f.pop >= 40) score -= 1;
  if (f.windMax >= 3 && f.humidity < 70) score += 0.5;

  const finalScore = Math.max(1, Math.min(5, Math.round(score)));
  const map = {
    5: ['よく乾く', '厚手の洗濯物も気持ちよく乾きそうです。'],
    4: ['乾きやすい', '外干し日和です。'],
    3: ['まずまず', '日中は外干しできそうですが、念のため空模様に注意。'],
    2: ['乾きにくい', '湿度が高めか日差しが弱めです。'],
    1: ['部屋干し推奨', '外干しは避けたほうが無難です。'],
  };
  return { score: finalScore, label: map[finalScore][0], comment: map[finalScore][1] };
}

function calcUmbrellaAdvice_(f) {
  if (f.weather === '雨' || f.weather === '雪' || f.pop >= 60) return '傘が必須です。';
  if (f.pop >= 30) return '折りたたみ傘があると安心です。';
  return '傘は不要そうです。';
}

function calcClothingAdvice_(f) {
  const max = f.tempMax;
  const diff = round1_(f.tempMax - f.tempMin);
  let base = '';
  if (max >= 28) base = '半袖で過ごせる暑さです。';
  else if (max >= 23) base = '日中は半袖や薄手のシャツが快適です。';
  else if (max >= 18) base = '長袖シャツや薄手の羽織ものがあるとちょうど良いです。';
  else if (max >= 13) base = 'カーディガンやライトアウターが活躍します。';
  else if (max >= 8) base = 'コートや厚手の上着が必要です。';
  else base = 'ダウンやマフラーなどしっかり防寒してください。';

  if (diff >= 10) base += `（朝晩の寒暖差が ${diff}℃ と大きめです）`;
  return base;
}

// ===== トリガー管理（設定シート連動） =====

function setupTriggers() {
  const mailHour = setupTriggersCore_();
  SpreadsheetApp.getUi().alert(
    `トリガーをセットアップしました。\n`
    + `・正誤判定：毎朝 ${JUDGE_TRIGGER_HOUR}時台\n`
    + `・予報メール：毎日 ${mailHour}時台\n`
    + `・設定シート連動：ON（時刻を変えると自動で追従します）`
  );
}

function setupTriggersCore_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('トリガー更新が混み合っています。少し待ってから再実行してください。');
  }

  try {
    initSheets();
    const cfg = loadConfig_();
    const mailHour = validateMailHour_(cfg['メール配信_時刻']);

    // 自動管理している3つだけを入れ替える（手動設定の runDailyWeatherMailManualTrigger は触らない）
    const managed = ['runJudgeYesterday', 'runDailyWeatherMail', 'onConfigEdited'];
    ScriptApp.getProjectTriggers().forEach(t => {
      if (managed.includes(t.getHandlerFunction())) {
        ScriptApp.deleteTrigger(t);
      }
    });

    ScriptApp.newTrigger('runJudgeYesterday')
      .timeBased()
      .everyDays(1)
      .atHour(JUDGE_TRIGGER_HOUR)
      .inTimezone(TZ)
      .create();

    ScriptApp.newTrigger('runDailyWeatherMail')
      .timeBased()
      .everyDays(1)
      .atHour(mailHour)
      .inTimezone(TZ)
      .create();

    ScriptApp.newTrigger('onConfigEdited')
      .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
      .onEdit()
      .create();

    writeLog_('setupTriggers', '-', 'OK', `判定:${JUDGE_TRIGGER_HOUR}時台 / メール:${mailHour}時台 / 設定連動ON`);
    return mailHour;
  } finally {
    lock.releaseLock();
  }
}

// インストール可能な編集時トリガー：設定シートの「メール配信_時刻」変更に自動追従
function onConfigEdited(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEETS.CONFIG) return;

  const startCol = e.range.getColumn();
  const endCol = startCol + e.range.getNumColumns() - 1;
  if (startCol > 2 || endCol < 2) return;

  const startRow = e.range.getRow();
  const numRows = e.range.getNumRows();
  const keys = sheet.getRange(startRow, 1, numRows, 1).getDisplayValues().map(r => r[0].trim());
  if (!keys.includes('メール配信_時刻')) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const cfg = loadConfig_();
    const mailHour = validateMailHour_(cfg['メール配信_時刻']);

    ScriptApp.getProjectTriggers().forEach(t => {
      if (t.getHandlerFunction() === 'runDailyWeatherMail') {
        ScriptApp.deleteTrigger(t);
      }
    });

    ScriptApp.newTrigger('runDailyWeatherMail')
      .timeBased()
      .everyDays(1)
      .atHour(mailHour)
      .inTimezone(TZ)
      .create();

    writeLog_('onConfigEdited', 'メール配信_時刻', 'OK', `自動トリガーを ${mailHour}時台 に更新`);
    safeToast_(`メール配信トリガーを ${mailHour}時台 に更新しました`);
  } catch (err) {
    writeLog_('onConfigEdited', 'メール配信_時刻', 'ERROR', err.message);
    safeToast_(`トリガー更新エラー: ${err.message}`);
  } finally {
    lock.releaseLock();
  }
}

function validateMailHour_(val) {
  const h = parseFiniteNumber_(val);
  if (h === null || !Number.isInteger(h) || h < 0 || h > 23) {
    throw new Error('設定シートの「メール配信_時刻」は 0〜23 の整数にしてください。');
  }
  return h;
}

// ===== 外部API（Open-Meteo） =====

function fetchForecastToday_(cfg) {
  const { lat, lon } = validateCoords_(cfg);
  const url = `https://api.open-meteo.com/v1/forecast`
    + `?latitude=${lat}&longitude=${lon}`
    + `&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,relative_humidity_2m_mean,wind_speed_10m_max`
    + `&forecast_days=2&timezone=Asia%2FTokyo`;

  const json = fetchJson_(url);
  const d = json.daily;
  if (!d || !d.time || d.time.length === 0) {
    throw new Error('予報データが取得できませんでした。');
  }
  if (d.weather_code[0] == null || d.temperature_2m_max[0] == null || d.temperature_2m_min[0] == null) {
    throw new Error('予報データに欠測が含まれています。');
  }

  return {
    date: d.time[0],
    weather: wmoToLabel_(d.weather_code[0]),
    tempMax: round1_(d.temperature_2m_max[0]),
    tempMin: round1_(d.temperature_2m_min[0]),
    pop: d.precipitation_probability_max && d.precipitation_probability_max[0] != null
      ? Math.round(d.precipitation_probability_max[0])
      : 0,
    humidity: d.relative_humidity_2m_mean && d.relative_humidity_2m_mean[0] != null
      ? Math.round(d.relative_humidity_2m_mean[0])
      : 0,
    windMax: d.wind_speed_10m_max && d.wind_speed_10m_max[0] != null
      ? round1_(d.wind_speed_10m_max[0])
      : 0,
  };
}

function fetchWeatherForDate_(dateStr, cfg) {
  const { lat, lon } = validateCoords_(cfg);

  // JST 0時基準で日数差を計算し、直近14日以内はArchive遅延を避けてForecast側を使う
  const todayStr = formatDate_(new Date());
  const todayMs = new Date(`${todayStr}T00:00:00+09:00`).getTime();
  const targetMs = new Date(`${dateStr}T00:00:00+09:00`).getTime();
  const diffDays = Math.round((todayMs - targetMs) / (1000 * 60 * 60 * 24));

  if (diffDays < 0) {
    throw new Error(`未来の日付（${dateStr}）の実績データは取得できません。`);
  }

  let url;
  if (diffDays <= 14) {
    url = `https://api.open-meteo.com/v1/forecast`
      + `?latitude=${lat}&longitude=${lon}`
      + `&daily=weather_code,temperature_2m_max,temperature_2m_min,relative_humidity_2m_mean`
      + `&past_days=15&forecast_days=1&timezone=Asia%2FTokyo`;
  } else {
    url = `https://archive-api.open-meteo.com/v1/archive`
      + `?latitude=${lat}&longitude=${lon}`
      + `&start_date=${dateStr}&end_date=${dateStr}`
      + `&daily=weather_code,temperature_2m_max,temperature_2m_min,relative_humidity_2m_mean`
      + `&timezone=Asia%2FTokyo`;
  }

  const json = fetchJson_(url);
  const d = json.daily;
  const idx = d && d.time ? d.time.indexOf(dateStr) : -1;
  if (idx === -1) {
    throw new Error(`${dateStr} の気象データが見つかりませんでした。`);
  }
  if (d.weather_code[idx] == null || d.temperature_2m_max[idx] == null || d.temperature_2m_min[idx] == null) {
    throw new Error(`${dateStr} の気象データは欠測のため取得できませんでした。`);
  }

  return {
    weather: wmoToLabel_(d.weather_code[idx]),
    tempMax: round1_(d.temperature_2m_max[idx]),
    tempMin: round1_(d.temperature_2m_min[idx]),
    humidity: d.relative_humidity_2m_mean && d.relative_humidity_2m_mean[idx] != null
      ? Math.round(d.relative_humidity_2m_mean[idx])
      : '',
  };
}

function validateCoords_(cfg) {
  const lat = parseFiniteNumber_(cfg['緯度']);
  const lon = parseFiniteNumber_(cfg['経度']);
  if (lat === null || lat < -90 || lat > 90 || lon === null || lon < -180 || lon > 180) {
    throw new Error('設定シートの緯度・経度が不正です（緯度:-90〜90 / 経度:-180〜180）。');
  }
  return { lat, lon };
}

function fetchJson_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code < 200 || code >= 300) {
    throw new Error(`気象APIエラー (HTTP ${code}): ${text.slice(0, 150)}`);
  }
  return JSON.parse(text);
}

function wmoToLabel_(code) {
  const c = parseFiniteNumber_(code);
  if (c === null) return '不明';
  if (c === 0 || c === 1) return '晴れ';
  if (c === 2 || c === 3 || c === 45 || c === 48) return '曇り';
  if ((c >= 71 && c <= 77) || c === 85 || c === 86) return '雪';
  if ((c >= 51 && c <= 67) || (c >= 80 && c <= 82) || (c >= 95 && c <= 99)) return '雨';
  return '不明';
}

// ===== ユーティリティ =====

function loadConfig_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CONFIG);
  if (!sheet) throw new Error('設定シートがありません。サイドバーを開いて初期化してください。');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const rows = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const cfg = {};
  rows.forEach(([k, v]) => {
    if (k !== '' && k !== null) cfg[String(k).trim()] = v;
  });
  return cfg;
}

function getYesterdayJudgeSummary_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.LOG_WEATHER);
  if (!sheet || sheet.getLastRow() < 2) return '';
  const yesterdayStr = formatDate_(addDays_(new Date(), -1));
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 12).getValues();

  for (let i = 0; i < rows.length; i++) {
    if (normalizeDateValue_(rows[i][0]) === yesterdayStr) {
      const r = rows[i];
      if (String(r[11] || '').trim() !== '判定済') return '';
      if (String(r[1] || '').trim() === '' && parseFiniteNumber_(r[2]) === null) return '';
      return `予想: ${r[1]} / ${r[2]}℃ → 実績: ${r[4]} / ${r[5]}℃（天気:${r[8]} / 気温:${r[9]}）`;
    }
  }
  return '';
}

function resolveRecipients_(cfg, dryRun) {
  const raw = dryRun ? String(cfg['テスト用メール'] || '') : String(cfg['本番用メール'] || '');
  const list = raw.split(',')
    .map(s => s.trim())
    .filter(s => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s));

  if (list.length > MAX_RECIPIENTS) {
    throw new Error(`送信先は最大 ${MAX_RECIPIENTS} 件までです。`);
  }
  return list;
}

function writeLog_(fn, target, result, detail) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.EXEC_LOG);
    if (!sheet) return;
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    sheet.appendRow([now, fn, target, result, String(detail || '').slice(0, 500)]);

    const excess = sheet.getLastRow() - (MAX_LOG_ROWS + 1);
    if (excess > 0) {
      sheet.deleteRows(2, excess);
    }
  } catch (e) {
    console.error('ログ書き込み失敗:', e);
  }
}

function safeToast_(msg) {
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(msg, '天気ツール', 5);
  } catch (e) {
    // UIが無い実行コンテキストでは何もしない
  }
}

function maskEmail_(email) {
  const parts = email.split('@');
  if (parts.length !== 2) return '***';
  const head = parts[0].slice(0, 2);
  return `${head}***@${parts[1]}`;
}

function normalizeDateValue_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return formatDate_(val);
  }
  const s = String(val || '').trim();
  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (!m) return s;
  return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
}

function parseFiniteNumber_(val) {
  if (val === null || val === undefined || typeof val === 'boolean') return null;
  if (typeof val === 'string' && val.trim() === '') return null;
  const n = Number(val);
  return Number.isFinite(n) ? n : null;
}

function formatDate_(date) {
  return Utilities.formatDate(date, TZ, 'yyyy-MM-dd');
}

function addDays_(date, days) {
  const d = new Date(date.getTime());
  d.setDate(d.getDate() + days);
  return d;
}

function isLeapYear_(y) {
  return (y % 4 === 0 && y % 100 !== 0) || (y % 400 === 0);
}

function toBool_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

function round1_(n) {
  return Math.round(Number(n) * 10) / 10;
}

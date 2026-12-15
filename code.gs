function doGet() {
  return HtmlService.createHtmlOutputFromFile("index");
}

const SYNC_TAG = "[Garoon]";

/**
 * HTML数値文字参照（&#nnnnn;）を通常の文字にデコードする関数
 */
function decodeHtmlEntities(text) {
  if (!text) return "";
  return text.replace(/&#(\d+);/g, function(match, dec) {
    return String.fromCharCode(dec);
  });
}

function compareTitle(t1,t2) {
  return (t1 == t2) ||
         (t1+":" == t2) ||
         (t1 == t2+":");
}

function existsDuplicate(calendar, ev) {
  const startMillis = ev.start.getTime();
  const endMillis = ev.end.getTime();
  const searchStart = new Date(startMillis - 60 * 1000);
  const searchEnd = new Date(endMillis + 60 * 1000);
  const events = calendar.getEvents(searchStart, searchEnd);

  return events.some(existingEvent => {
    const sameTitle = compareTitle(existingEvent.getTitle(), ev.summary);
    const hasTag = (existingEvent.getDescription() || "").includes(SYNC_TAG);
    if (!sameTitle || !hasTag) return false;
    if (ev.type !== "allday") {
      // 一方の終了がもう一方の開始と一致する連続予定は、別の予定として扱う。
      return existingEvent.getEndTime().getTime() !== startMillis &&
        existingEvent.getStartTime().getTime() !== endMillis;
    }

    // 終日予定の終了日は、予定の最終日の翌日として比較する。
    return existingEvent.isAllDayEvent() &&
      existingEvent.getAllDayStartDate().toDateString() === ev.start.toDateString() &&
      existingEvent.getAllDayEndDate().toDateString() === ev.end.toDateString();
  });
}

/**
 * イベントの日時を表示用文字列に整形する補助関数
 */
function formatEventDate(ev) {
  const pad = n => String(n).padStart(2, '0');
  const y = ev.start.getFullYear();
  const m = pad(ev.start.getMonth() + 1);
  const d = pad(ev.start.getDate());

  if (ev.type === "allday") {
    return `${y}/${m}/${d} [終日]`;
  } else {
    const sh = pad(ev.start.getHours());
    const sm = pad(ev.start.getMinutes());
    const eh = pad(ev.end.getHours());
    const em = pad(ev.end.getMinutes());
    return `${y}/${m}/${d} ${sh}:${sm}～${eh}:${em}`;
  }
}

/**
 * メイン関数：形式を自動判別して同期（一覧返却対応）
 */
function syncSchedule(org_text, year) {
  let events = [];
  const text = decodeHtmlEntities(org_text);
  
  if (text.trim().startsWith("開始日付") || text.includes('"開始日付"')) {
    events = parseCsvSchedule(text);
  } else {
    events = parseSchedule(text, year);
  }

  const calendar = CalendarApp.getDefaultCalendar();
  let added = 0;
  let skipped = 0;
  const addedEvents = []; // 追加されたイベントの情報を保持

  const now = new Date();
  events.forEach(ev => {
    if (existsDuplicate(calendar, ev)) {
      skipped++;
      return;
    }
    const description = `${SYNC_TAG} Garoonから同期 ${now}\n${ev.description || ""}`;

    if (ev.type === "allday") {
      calendar.createAllDayEvent(ev.summary, ev.start, ev.end, { description });
    } else {
      calendar.createEvent(ev.summary, ev.start, ev.end, { description });
    }
    added++;

    // 追加されたイベントの情報をリストに保存
    addedEvents.push({
      dateStr: formatEventDate(ev),
      summary: ev.summary
    });
  });

  // オブジェクトとして件数と追加イベント一覧を返す
  return {
    addedCount: added,
    skippedCount: skipped,
    addedEvents: addedEvents
  };
}

/**
 * ある日yが別の日xの翌日かどうかを判定する
 */
function isNextDay(x, y) {
  // xのコピーを作成し、日付を1日進める（月末や年末も自動調整される）
  const nextDayOfX = new Date(x.getFullYear(), x.getMonth(), x.getDate() + 1);

  return (
    nextDayOfX.getFullYear() === y.getFullYear() &&
    nextDayOfX.getMonth() === y.getMonth() &&
    nextDayOfX.getDate() === y.getDate()
  );
}


/**
 * CSV形式をパース（空時刻を終日予定として扱う修正版）
 * 項目順: 開始日付, 開始時刻, 終了日付, 終了時刻, 予定, 予定詳細, メモ...
 */
function parseCsvSchedule(csvText) {
  const data = Utilities.parseCsv(csvText.trim());
  const events = [];

  // 1行目はヘッダーなので i=1 から開始
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row.length < 6) continue; // 予定詳細まで届かない行はスキップ

    const startDateStr = row[0]; // 年/月/日
    const startTimeStr = row[1]; // 時:分:秒 または 空文字
    const endDateStr   = row[2];
    const endTimeStr   = row[3]; // 時:分:秒 または 空文字
    const category     = row[4]; // 「予定」
    let   summary      = row[5]; // 「予定詳細」
    const memo         = row[6]; // 「メモ」

    let start, end, type;

    // 時刻が空文字列、または 00:00〜00:00(24:00) の場合は終日予定とする
    const isStartTimeEmpty = (!startTimeStr || startTimeStr.trim() === "");
    const isEndTimeEmpty = (!endTimeStr || endTimeStr.trim() === "");
    const isFullDayTime = (startTimeStr === "00:00:00" && (endTimeStr === "00:00:00" || endTimeStr === "24:00:00"));

    if (isStartTimeEmpty || isEndTimeEmpty || isFullDayTime) {
      type = "allday";
      // 終日予定の場合、Dateオブジェクトは時刻なし(00:00:00)で作成
      start = new Date(startDateStr);
      end = new Date(endDateStr);
      // Googleカレンダーの終日予定は「終了日の翌日」を終了値とする必要がある
      // 例：1月1日の1日のみの予定なら、start=1/1, end=1/2 と設定する

      // 前日 00:00:00 から翌日 00:00:00 のイベントはそのまま
      if (endTimeStr == "00:00:00") {
          // do nothing
      } else {
        end.setDate(end.getDate() + 1);
      }
    } else {
      type = "normal";
      // 通常の予定（時刻あり）
      start = new Date(`${startDateStr} ${startTimeStr}`);
      end = new Date(`${endDateStr} ${endTimeStr}`);
    }

    // 無効な日付のチェック
    if (isNaN(start.getTime())) continue;

    if (category) {
      if (!summary.startsWith(category+":") && !summary.startsWith(category+"："))
        summary = `${category}：${summary}`;
    }
    events.push({
      type: type,
      start: start,
      end: end,
      summary: summary || "(無題)",
      description: memo
    });
  }
  return events;
}

// --- 従来のテキストパース用補助関数 ---
function zeropad(x,n) {
  return x.toString().padStart(n, "0");
}

function dateStr(year,month,day,time) {
  return `${year}-${zeropad(month,2)}-${zeropad(day,2)}T${zeropad(time,5)}:00`;
}


function parseSchedule(text,year) {
  const lines = text.trim().split(/\r?\n/);
  const events = [];
  let currentDate = null;
  const datePattern = /(\d+)\s*月\s*(\d+)\s*日/;
  const eventPattern = /(\d{1,2}:\d{2})-(\d{1,2}:\d{2})\s+(.*)/;

  for (const lineRaw of lines) {
    const line = lineRaw.trim();
    if (line.startsWith("-----")) break;
    const dateMatch = line.match(datePattern);
    if (dateMatch) {
      currentDate = { month: dateMatch[1], day: dateMatch[2] };
      continue;
    }
    const eventMatch = line.match(eventPattern);
    if (eventMatch && currentDate) {
      const [, startTime, endTime, summary] = eventMatch;
      if (startTime === "0:00" && endTime === "24:00") {
        const start = new Date(year, currentDate.month - 1, currentDate.day);
        const end = new Date(start);
        end.setDate(end.getDate() + 1);
        events.push({ type: "allday", start, end, summary });
      } else {
        const start = new Date(dateStr(year,currentDate.month,currentDate.day,startTime));
        const end = new Date(dateStr(year,currentDate.month,currentDate.day,endTime));
        events.push({ type: "normal", start, end, summary });
      }
    }
  }
  return events;
}

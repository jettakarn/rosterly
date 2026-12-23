/**
 * LINE webhook for ambify-bot.
 * Paste this file and roster.js into one Apps Script project.
 *
 * Script properties:
 *   LINE_CHANNEL_ACCESS_TOKEN
 *   LINE_CHANNEL_SECRET
 *   GEMINI_API_KEY
 *   GEMINI_MODEL         (optional, default gemini-helium)
 *   ADMIN_LINE_USER_ID   (only this LINE user can upload a roster PDF)
 *   ROSTER_FOLDER_ID     (Drive folder for roster JSON and upload PDFs)
 */

var NOT_UPDATED = "班表尚未更新。";
var ASK_ID = "請輸入員工編號來查詢班表。";
var NEED_BIND = "請先輸入你的員工編號。";
var MAX_MEDIA_BYTES = 15 * 1024 * 1024;
// Tried in order. The next model is used when one is unavailable or out of quota.
var GEMINI_FALLBACKS = ["gemini-helium", "gemini-4-hydrogen", "gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.6-flash"];
var GEMINI_QUOTA_ERROR = "Gemini 免費額度用完了，明天再試。";
// A script property value holds at most 9 KB; Chinese text is 3 bytes a character.
var JOB_DAYS_CHUNK = 2000;
var ROSTER_JOB_TRIES = 3;
// Start a new page only within this time, so one Gemini call still fits in the 6-minute run.
var ROSTER_JOB_BUDGET_MS = 2.5 * 60 * 1000;
// Thinking tokens count toward this limit; 65536 is the most one request may ask for.
var GEMINI_MAX_OUTPUT_TOKENS = 65536;

function doGet() {
  return ContentService.createTextOutput("ambify-bot line bot");
}

function doPost(e) {
  const body = (e && e.postData && e.postData.contents) || "";
  const signature = header_(e, "x-line-signature");
  if (signature && !verifyLineSignature_(body, signature)) {
    console.error("LINE signature mismatch; handling the event anyway.");
  }

  let payload;
  try {
    payload = JSON.parse(body || "{}");
  } catch (error) {
    console.error(error);
    return json_({ ok: true });
  }

  const events = payload.events || [];
  for (let i = 0; i < events.length; i += 1) {
    try {
      handleEvent_(events[i]);
    } catch (error) {
      console.error(error);
      sendText_(events[i], `處理失敗：${shortError_(error)}`);
    }
  }
  return json_({ ok: true });
}

/** Run once in the editor and approve the permission prompt. */
function authorize() {
  const config = config_();
  const missing = ["LINE_CHANNEL_ACCESS_TOKEN", "LINE_CHANNEL_SECRET", "GEMINI_API_KEY", "ROSTER_FOLDER_ID"].filter(
    (name) => !PropertiesService.getScriptProperties().getProperty(name),
  );
  if (missing.length) throw new Error(`缺少腳本屬性：${missing.join(", ")}`);
  UrlFetchApp.fetch("https://www.google.com", { muteHttpExceptions: true });
  const file = rosterFolder_().createFile("ambify-bot-auth-check.txt", "ok", MimeType.PLAIN_TEXT);
  file.setTrashed(true);
  ScriptApp.newTrigger("processRosterQueue").timeBased().after(60000).create();
  ensureRosterQueueTrigger_();
  ensureWarmCacheTrigger_();
  console.log(`ok model=${config.model}`);
}

function handleEvent_(event) {
  if (!event) return;
  if (seenEvent_(event.webhookEventId)) return;
  const userId = event.source && event.source.userId;

  if (!config_().adminId) {
    if (event.type === "message" || event.type === "follow" || event.type === "postback") {
      sendText_(event, adminSetupText_(userId));
    }
    return;
  }
  if (event.type === "follow") {
    sendText_(event, rosterStatusText_());
    return;
  }
  if (event.type === "postback") {
    handlePostback_(event, userId);
    return;
  }
  if (event.type !== "message") return;

  const message = event.message || {};
  if (message.type === "text") {
    const trimmed = String(message.text || "").trim();
    const menu = menuAction_(trimmed);
    if (menu) {
      handleMenu_(event, userId, menu);
      return;
    }
    sendText_(event, handleText_(userId, trimmed));
    return;
  }
  if (!isAdmin_(userId)) {
    if (message.type === "image" || message.type === "file") sendText_(event, ASK_ID);
    return;
  }
  if (message.type === "image") {
    sendText_(event, "請傳班表 PDF。");
    return;
  }
  if (message.type !== "file") return;
  queueRoster_(event, userId, message);
}

function handleText_(userId, text) {
  const trimmed = String(text || "").trim();
  const roster = loadLookupRoster_();
  const now = queryNow_();
  if (!roster) return NOT_UPDATED;
  if (trimmed === "班表") {
    return formatRosterSummary(roster.days, now);
  }

  const today = taipeiToday_();

  if (looksLikeEmployeeId(trimmed)) {
    const selected = collectSchedule(roster.days, trimmed, now);
    const upcoming = scheduleFromToday(selected, today);
    const reply = formatReply({
      nickname: selected.nickname,
      employeeId: selected.employeeId,
      days: upcoming.days,
      matched: selected.matched,
      hadShifts: selected.days.length > 0,
      nextWeekNote: selected.matched && !nextWeekPublished(roster.days, today, now),
      today,
      rosterDays: roster.days,
      now,
    });
    if (selected.matched) {
      userProps_(userId).setProperty("employeeId", selected.employeeId);
    }
    return reply;
  }

  const matchedPeople = findEmployeesByNickname(roster.days, trimmed);
  if (matchedPeople.length === 1) {
    const person = matchedPeople[0];
    const selected = collectSchedule(roster.days, person.employeeId, now);
    const upcoming = scheduleFromToday(selected, today);
    return formatReply({
      nickname: selected.nickname,
      employeeId: selected.employeeId,
      days: upcoming.days,
      matched: selected.matched,
      hadShifts: selected.days.length > 0,
      nextWeekNote: selected.matched && !nextWeekPublished(roster.days, today, now),
      today,
      rosterDays: roster.days,
      now,
    });
  }
  if (matchedPeople.length > 1) {
    return formatMultipleEmployees(matchedPeople);
  }

  return formatRosterSummary(roster.days, now);
}

function menuAction_(text) {
  if (text === "排行") return "hours";
  if (text === "丟班") return "drop";
  if (text === "今天") return "today";
  if (text === "明天") return "tomorrow";
  return "";
}

function handlePostback_(event, userId) {
  handleMenu_(event, userId, String((event.postback && event.postback.data) || ""));
}

function handleMenu_(event, userId, data) {
  const roster = loadLookupRoster_();
  if (!roster) {
    sendText_(event, NOT_UPDATED);
    return;
  }
  const now = queryNow_();
  const today = taipeiToday_();
  if (data === "today") {
    sendDayBoard_(event, roster.days, today, now, today);
    return;
  }
  if (data === "tomorrow") {
    const tomorrow = addIsoDays(today, 1);
    sendDayBoard_(event, roster.days, tomorrow, now, today);
    return;
  }
  const employeeId = userProps_(userId).getProperty("employeeId");
  if (!employeeId) {
    sendText_(event, NEED_BIND);
    return;
  }

  if (data === "hours" || data.indexOf("hours|") === 0) {
    const monthRoster = loadMergedRoster_();
    if (!monthRoster) {
      sendText_(event, NOT_UPDATED);
      return;
    }
    const requested = data === "hours" ? 1 : Number(data.slice("hours|".length));
    sendLeaderboard_(event, monthRoster.days, employeeId, today, now, requested);
    return;
  }
  if (data === "drop") {
    sendDropChoices_(event, roster, employeeId, today, now);
    return;
  }
  if (data.indexOf("drop|") === 0) {
    const parts = data.split("|");
    const drop = {
      date: parts[1],
      startTime: parts[2],
      endTime: parts[3],
      crossDay: parts[4] === "1",
    };
    const people = dropCandidates(roster.days, employeeId, drop, weekRange(drop.date), now);
    sendText_(event, formatDropCandidates(people, drop));
    return;
  }
  sendText_(event, "請再點一次底部選單。");
}

function sendDayBoard_(event, days, targetIso, now, todayIso) {
  const text = formatDayBoard(days, targetIso, now, { todayIso });
  const items = [];
  if (targetIso === todayIso) {
    items.push(dayBoardAction_("tomorrow", "明天"));
  } else {
    items.push(dayBoardAction_("today", "今天"));
  }
  sendMessage_(event, text, items);
}

function dayBoardAction_(data, label) {
  return {
    type: "action",
    action: {
      type: "postback",
      label,
      data,
      displayText: label,
    },
  };
}

function sendLeaderboard_(event, days, employeeId, today, now, page) {
  const board = formatLeaderboard(days, employeeId, today, now, page);
  const items = [];
  if (board.pages > board.page) items.push(leaderboardPage_(board.page + 1, "下一頁"));
  sendMessage_(event, board.text, items);
}

function leaderboardPage_(page, label) {
  return {
    type: "action",
    action: {
      type: "postback",
      label,
      data: `hours|${page}`,
      displayText: label,
    },
  };
}

function sendDropChoices_(event, roster, employeeId, today, now) {
  const shifts = shiftsAfter(roster.days, employeeId, today, now);
  if (!shifts.length) {
    sendText_(event, "今天之後沒有可丟的班。");
    return;
  }
  if (shifts.length === 1) {
    const people = dropCandidates(roster.days, employeeId, shifts[0], weekRange(shifts[0].date), now);
    sendText_(event, formatDropCandidates(people, shifts[0]));
    return;
  }
  const items = shifts.slice(0, 13).map((shift) => {
    const label = `${shortDate(shift.date)} ${shift.startTime}–${shift.endTime}`;
    return {
      type: "action",
      action: {
        type: "postback",
        label: label.slice(0, 20),
        data: `drop|${shiftKey(shift)}`,
        displayText: label,
      },
    };
  });
  sendMessage_(event, "要丟哪一班？", items);
}

function rosterStatusText_() {
  const roster = loadLookupRoster_();
  if (!roster) return NOT_UPDATED;
  return formatRosterSummary(roster.days, queryNow_());
}

function isAdmin_(userId) {
  return userId === config_().adminId;
}

function adminSetupText_(userId) {
  return `你的 LINE userId 是 ${userId || "未知"}，請把它填進指令碼屬性 ADMIN_LINE_USER_ID。`;
}

function queueRoster_(event, userId, message) {
  const config = config_();
  if (!config.geminiKey || !config.lineToken) {
    sendText_(event, "機器人還沒設定 Gemini 或 LINE token。");
    return;
  }

  const media = downloadLineContent_(config.lineToken, message);
  if (media.error) {
    sendText_(event, media.error);
    return;
  }

  const hash = sha256Hex_(media.bytes);
  const existing = loadRosterByHash_(hash);
  if (existing) {
    setCurrentRosterHash_(hash);
    rememberRosterHash_(hash);
    sendText_(event, formatRosterSummary(existing.days, queryNow_()));
    return;
  }

  const upload = rosterFolder_().createFile(
    Utilities.newBlob(media.bytes, "application/pdf", `ambify-bot-upload-${userId}.pdf`),
  );
  enqueueRosterJob_(userId, upload.getId());
  replyOrPush_(event, "收到班表。約一分鐘後開始讀，整個過程至少要 3 到 5 分鐘，讀完會再傳名單。");
}

function enqueueRosterJob_(userId, pdfFileId) {
  const jobId = Utilities.getUuid();
  const props = PropertiesService.getScriptProperties();
  props.setProperty(`job:${jobId}`, JSON.stringify({
    userId,
    pdfFileId,
    created: Date.now(),
  }));
  const queue = JSON.parse(props.getProperty("jobQueue") || "[]");
  queue.push(jobId);
  props.setProperty("jobQueue", JSON.stringify(queue));
  ensureRosterQueueTrigger_();
}

function ensureRosterQueueTrigger_() {
  deleteMatchingTriggers_("processRosterQueue");
  ScriptApp.newTrigger("processRosterQueue").timeBased().everyMinutes(1).create();
}

function ensureWarmCacheTrigger_() {
  deleteMatchingTriggers_("warmRosterCache");
  // Cache entries live 6 hours; refresh well before that.
  ScriptApp.newTrigger("warmRosterCache").timeBased().everyHours(3).create();
}

/**
 * Time-driven trigger entry, every 3 hours. Trashes rosters that end before the
 * current month, then reloads the rest into the cache so lookups never wait on Drive.
 */
function warmRosterCache() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    pruneOldRosters_();
    rosterHistory_().forEach((hash) => {
      const cached = readRosterCache_(hash);
      if (cached) writeRosterCache_(hash, JSON.stringify(cached));
      else loadRosterByHash_(hash);
    });
  } catch (error) {
    console.error(error);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Moves rosters whose last day is before the first of the current Taipei month to
 * the Drive trash (recoverable for 30 days) and forgets them. The roster with the
 * latest last day is always kept, so lookups still have something to show.
 */
function pruneOldRosters_() {
  const history = rosterHistory_();
  const ranges = rosterRangesFor_(history);
  const monthStart = monthStartIso_(taipeiToday_());
  let newest = "";
  history.forEach((hash) => {
    if (ranges[hash] && ranges[hash][1] > newest) newest = ranges[hash][1];
  });
  const props = PropertiesService.getScriptProperties();
  const removed = {};
  history.forEach((hash) => {
    const range = ranges[hash];
    if (!range || range[1] >= monthStart || range[1] === newest) return;
    const file = findRosterFile_(hash);
    if (file) file.setTrashed(true);
    clearRosterCache_(hash);
    props.deleteProperty(rosterIndexKey_(hash));
    delete ranges[hash];
    removed[hash] = true;
    console.log(`trashed roster ${hash} (ends ${range[1]})`);
  });
  if (!Object.keys(removed).length) return;
  props.setProperty("rosterRanges", JSON.stringify(ranges));
  props.setProperty("rosterHistory", JSON.stringify(history.filter((hash) => !removed[hash])));
  if (removed[props.getProperty("currentRosterHash")]) props.deleteProperty("currentRosterHash");
}

/** Time-driven trigger entry. Do not rename. */
function processRosterQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const queue = JSON.parse(props.getProperty("jobQueue") || "[]");
    if (!queue.length) return;
    props.setProperty("jobQueue", "[]");
    for (let i = 0; i < queue.length; i += 1) {
      processRosterJob_(queue[i]);
    }
  } finally {
    lock.releaseLock();
  }
}

function processRosterJob_(jobId) {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(`job:${jobId}`);
  if (!raw) return;

  const job = JSON.parse(raw);
  // Count the attempt before any work. A run that Apps Script stops at its time limit
  // never reaches catch, so counting afterwards would retry the same page forever.
  job.tries = (job.tries || 0) + 1;
  let file = null;
  try {
    file = DriveApp.getFileById(job.pdfFileId);
    if (job.tries > ROSTER_JOB_TRIES) {
      dropRosterJob_(jobId);
      pushText_(job.userId, `第 ${(job.page || 0) + 1} 頁試了 ${ROSTER_JOB_TRIES} 次都沒讀完。請再傳一次。`);
      file.setTrashed(true);
      return;
    }
    keepRosterJob_(jobId, job);
    const bytes = file.getBlob().getBytes();
    const pages = pdfPages_(bytes);
    const now = queryNow_();
    let index = job.page || 0;
    let days = readJobDays_(jobId, job);
    const started = Date.now();
    while (index < pages.length && Date.now() - started < ROSTER_JOB_BUDGET_MS) {
      pushText_(job.userId, `正在讀第 ${index + 1}/${pages.length} 頁。`);
      const extracted = askGemini_(config_(), pages[index]);
      if (extracted.error) {
        if (geminiRetryable_(extracted.error) && job.tries < ROSTER_JOB_TRIES) {
          pushText_(job.userId, "這一頁暫時讀不到，約一分鐘後再試。");
          return;
        }
        dropRosterJob_(jobId);
        pushText_(job.userId, extracted.error);
        file.setTrashed(true);
        return;
      }
      days = mergeExtractedDays_(days, extracted.days || [], now);
      index += 1;
      saveJobProgress_(jobId, job, index, days);
    }
    if (index < pages.length) return;
    pushText_(job.userId, "正在整理班表。");
    const hash = sha256Hex_(bytes);
    const document = { days: days, sourceHash: hash };
    if (!rosterHasRows_(document)) {
      dropRosterJob_(jobId);
      pushText_(job.userId, "沒讀到班表。請再傳一次。");
      file.setTrashed(true);
      return;
    }
    saveRosterByHash_(hash, document);
    setCurrentRosterHash_(hash);
    rememberRosterHash_(hash);
    dropRosterJob_(jobId);
    pushText_(job.userId, formatRosterSummary(document.days, now));
    file.setTrashed(true);
  } catch (error) {
    console.error(error);
    if (job.tries < ROSTER_JOB_TRIES) {
      keepRosterJob_(jobId, job);
      pushText_(job.userId, "讀到一半中斷了，約一分鐘後從這一頁繼續。");
      return;
    }
    dropRosterJob_(jobId);
    pushText_(job.userId, `處理失敗：${shortError_(error)}`);
    if (file) file.setTrashed(true);
  }
}

function pdfPages_(bytes) {
  const images = extractJpegPages_(bytes);
  if (images.length) return images.map((page) => ({ bytes: page, mime: "image/jpeg" }));
  return [{ bytes: bytes, mime: "application/pdf" }];
}

function geminiRetryable_(error) {
  return /high demand|逾時|沒寫完|timeout|unavailable|try again/i.test(String(error || ""));
}

function keepRosterJob_(jobId, job) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(`job:${jobId}`, JSON.stringify(job));
  const queue = JSON.parse(props.getProperty("jobQueue") || "[]");
  if (queue.indexOf(jobId) === -1) queue.push(jobId);
  props.setProperty("jobQueue", JSON.stringify(queue));
}

function jobDaysKey_(jobId, page, part) {
  return `job:${jobId}:p${page}:${part}`;
}

// Days read so far live in their own chunked properties, one set per finished page.
function readJobDays_(jobId, job) {
  if (Array.isArray(job.days)) return job.days; // saved by the older code
  if (!job.dayParts) return [];
  const props = PropertiesService.getScriptProperties();
  let text = "";
  for (let i = 0; i < job.dayParts; i += 1) {
    const part = props.getProperty(jobDaysKey_(jobId, job.daysPage, i));
    if (part == null) throw new Error(`job ${jobId} is missing saved page data`);
    text += part;
  }
  return JSON.parse(text);
}

// Write the new snapshot first, then point the job at it, then remove the old one,
// so a run stopped at any moment still leaves a whole snapshot behind.
function saveJobProgress_(jobId, job, page, days) {
  const props = PropertiesService.getScriptProperties();
  const text = JSON.stringify(days);
  const values = {};
  let parts = 0;
  for (let i = 0; i < text.length; i += JOB_DAYS_CHUNK) {
    values[jobDaysKey_(jobId, page, parts)] = text.slice(i, i + JOB_DAYS_CHUNK);
    parts += 1;
  }
  props.setProperties(values);
  const oldPage = job.daysPage;
  const oldParts = job.dayParts || 0;
  delete job.days;
  job.page = page;
  job.daysPage = page;
  job.dayParts = parts;
  job.tries = 0;
  keepRosterJob_(jobId, job);
  if (oldPage !== page) {
    for (let i = 0; i < oldParts; i += 1) props.deleteProperty(jobDaysKey_(jobId, oldPage, i));
  }
}

function dropRosterJob_(jobId) {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(`job:${jobId}`);
  props.getKeys()
    .filter((key) => key.indexOf(`job:${jobId}:`) === 0)
    .forEach((key) => props.deleteProperty(key));
  const queue = JSON.parse(props.getProperty("jobQueue") || "[]").filter((id) => id !== jobId);
  props.setProperty("jobQueue", JSON.stringify(queue));
}

function rosterHasRows_(document) {
  return (document.days || []).some((day) => (day.rows || []).length > 0);
}

function deleteMatchingTriggers_(handlerName) {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i += 1) {
    if (triggers[i].getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}

function downloadLineContent_(token, message) {
  const name = String((message && message.fileName) || "").toLowerCase();
  if (!name.endsWith(".pdf")) return { error: "請傳班表 PDF。" };
  if (message && message.fileSize && Number(message.fileSize) > MAX_MEDIA_BYTES) {
    return { error: "檔案超過 15MB。請壓縮後再傳整份 PDF。" };
  }

  const response = UrlFetchApp.fetch(`https://api-data.line.me/v2/bot/message/${message.id}/content`, {
    headers: { Authorization: `Bearer ${token}` },
    muteHttpExceptions: true,
  });
  if (response.getResponseCode() !== 200) {
    console.error(response.getContentText().slice(0, 300));
    return { error: "抓不到這個檔案，請再傳一次。" };
  }

  const blob = response.getBlob();
  const bytes = blob.getBytes();
  if (bytes.length > MAX_MEDIA_BYTES) {
    return { error: "檔案超過 15MB。請壓縮後再傳整份 PDF。" };
  }
  return { bytes, mime: "application/pdf" };
}

function askGemini_(config, media) {
  const prompt = [
    "你在讀國賓影城的掃描班表。這次可能是一整份 PDF，或其中一頁圖片。",
    "每一頁抽出頁首日期，以及每一列的員工代號、暱稱、開始時間、結束時間、時數、部門。",
    "青色橫條是部門。橫條下面的列都算這個部門，直到下一條橫條。去掉「平日」和「假日」，售票部寫 TC，樓層寫 FL。",
    "青色橫條「平日訓練員」或「假日訓練員」是訓練員區，不是第三個部門。這區的每一列仍是一班。",
    "代班人員欄的 (T) 是教學，不是部門。換行仍是同一則註記。",
    "CB、98、票捷都是 TC。CB 只做飲食，98 和票捷是售票系統教學。存檔的 department 寫 TC。F 是 FL。",
    "甜爆、L區、後場是 TC 的打烊分類，不要當成 trainer。這班的 department 寫 TC。training.department 寫科目，同時有多個就用 + 連接，例如 L區+後場；partner 寫對方名字，role 寫 trainer。不要另外寫只有科目的備註。",
    "暱稱可以是中文。中文暱稱原樣寫進 nickname 或 partner，不要翻成英文，也不要留空。",
    "(T) Lydia F Day1：點出 Lydia 的那列 role 為 trainer，department 為 FL，day 為 1，partner 為 Lydia。只有 (T) F Day1、沒有對方名字的那列 role 為 trainee，partner 留空。不要把訓練寫進時間或員編。",
    "(T) 劉哲廷 CB Day1、(T) Tina 98 Day3、(T) 泉筱雯 票捷 Day2 也是訓練，department 為 TC。",
    "表格下方、星號開頭、同時有暱稱、上下班和員編的，是補上的一班。CB、98、票捷、F 照上面換算。(T) 和 Day 仍寫進 training。同一人同一天已有相同上下班就不要再加一列。",
    "沒有上下班的星號句只放備註，例如「CB打烊完上樓學F打烊」。",
    "只有樓層會細清。寫到樓層或 FL，而且有打烊或細清，才加一則 notes：department 為 FL，kind 為 closing，text 為打烊細清。括號裡的原因不要。甜爆、L區、後場不是樓層細清。",
    "其他表格外的事項做成 notes：kind 為 remark，text 寫簡短事項。看得出部門就標 TC 或 FL，看不出就 department 留空。",
    "姓名和上下班看得清就留下那一列。只有看不清的那一格留空，不要整列放棄，也不要猜看不清的格子。",
    "時間用 24 小時制 HH:MM。抽出所有列，不要只留一個人。",
    "只回 JSON，格式：{\"days\":[{\"date\":\"YYYY-MM-DD\",\"notes\":[{\"department\":\"FL\",\"kind\":\"closing\",\"text\":\"打烊細清\"}],\"rows\":[{\"employee_id\":\"\",\"nickname\":\"\",\"department\":\"TC\",\"start_time\":\"HH:MM\",\"end_time\":\"HH:MM\",\"hours\":\"HH:MM\",\"training\":null}]}]}",
  ].join("\n");

  const models = [config.model].concat(GEMINI_FALLBACKS).filter((name, index, all) => name && all.indexOf(name) === index);
  let lastError = "Gemini 沒有回應。";

  for (let i = 0; i < models.length; i += 1) {
    const result = askGeminiModel_(config.geminiKey, models[i], prompt, media);
    if (result.days) {
      console.info(`Gemini model ${models[i]} returned ${result.days.length} day(s).`);
      return result;
    }
    lastError = result.error || lastError;
    console.error(`Gemini model ${models[i]}: ${lastError}`);
    const unavailable = /不開放|找不到模型|not found|not supported|no longer available|new users/i.test(lastError);
    if (!unavailable && lastError !== GEMINI_QUOTA_ERROR) {
      return { error: lastError };
    }
  }
  return { error: lastError };
}

function askGeminiModel_(apiKey, model, prompt, media) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(apiKey)}`;
  const payload = JSON.stringify({
    contents: [{
      role: "user",
      parts: [
        { text: prompt },
        { inlineData: { mimeType: media.mime, data: Utilities.base64Encode(media.bytes) } },
      ],
    }],
    // Send no temperature, top_p or top_k: Gemini Helium ignores or rejects them, and Gemini 3
    // models can repeat themselves until the output limit when temperature is lowered.
    generationConfig: {
      responseMimeType: "application/json",
      maxOutputTokens: GEMINI_MAX_OUTPUT_TOKENS,
    },
  });

  let response;
  try {
    response = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      muteHttpExceptions: true,
      payload,
    });
  } catch (error) {
    console.error(error);
    return { error: "讀班表逾時。請把 PDF 壓小一點再傳。" };
  }

  const raw = response.getContentText();
  if (response.getResponseCode() !== 200) {
    return { error: geminiError_(raw, model) };
  }

  try {
    const body = JSON.parse(raw);
    const candidate = (body.candidates || [])[0] || {};
    if (candidate.finishReason === "MAX_TOKENS") {
      console.error(`Gemini model ${model} hit the output limit.`);
      return { error: "這一頁 Gemini 回太長，沒寫完。" };
    }
    const parts = (candidate.content || {}).parts || [];
    let text = "";
    for (let i = 0; i < parts.length; i += 1) text += parts[i].text || "";
    const parsed = JSON.parse(text.replace(/```json/g, "").replace(/```/g, "").trim() || "{}");
    return { days: normalizeDays_(parsed) };
  } catch (error) {
    console.error(error);
    return { error: "Gemini 回傳的班表讀不下來，請再傳一次。" };
  }
}

function normalizeDays_(parsed) {
  if (Array.isArray(parsed.days)) return parsed.days;
  if (Array.isArray(parsed.pages)) return parsed.pages;
  if (parsed.date || parsed.rows) return [{ date: parsed.date || "", rows: parsed.rows || [] }];
  return [];
}

function geminiError_(raw, model) {
  try {
    const body = JSON.parse(raw);
    const message = (body.error && body.error.message) || raw;
    if (/not found|not supported|no longer available|new users/i.test(message)) {
      return `模型 ${model} 不開放給新帳號。可把 GEMINI_MODEL 設成 gemini-helium。`;
    }
    const status = body.error && body.error.status;
    const code = body.error && body.error.code;
    if (code === 429 || status === "RESOURCE_EXHAUSTED" || /quota|rate.?limit|exhausted/i.test(message)) {
      return GEMINI_QUOTA_ERROR;
    }
    if (/inline|too large|payload|size/i.test(message)) return "檔案對 Gemini 太大。請壓縮 PDF 後再傳。";
    return `Gemini：${String(message).slice(0, 180)}`;
  } catch (error) {
    return `Gemini 連線失敗（${model}）。`;
  }
}

function sha256Hex_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  let hex = "";
  for (let i = 0; i < digest.length; i += 1) {
    const value = digest[i] < 0 ? digest[i] + 256 : digest[i];
    hex += (`0${value.toString(16)}`).slice(-2);
  }
  return hex;
}

function rosterFolderId_() {
  return (PropertiesService.getScriptProperties().getProperty("ROSTER_FOLDER_ID") || "").trim();
}

function rosterFolder_() {
  const id = rosterFolderId_();
  if (!id) throw new Error("缺少腳本屬性：ROSTER_FOLDER_ID");
  return DriveApp.getFolderById(id);
}

function placeInRosterFolder_(file) {
  const id = rosterFolderId_();
  if (!id || !file) return file;
  const parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === id) return file;
  }
  file.moveTo(DriveApp.getFolderById(id));
  return file;
}

function rosterFileName_(hash) {
  return `ambify-bot-roster-${hash}.json`;
}

function rosterIndexKey_(hash) {
  return `roster:${hash}`;
}

function findRosterFile_(hash) {
  const id = PropertiesService.getScriptProperties().getProperty(rosterIndexKey_(hash));
  if (!id) return null;
  try {
    const file = DriveApp.getFileById(id);
    try {
      placeInRosterFolder_(file);
    } catch (error) {
      console.error(error);
    }
    return file;
  } catch (error) {
    console.error(error);
    return null;
  }
}

// CacheService values max out at 100KB (bytes), and Chinese text is 3 bytes per
// character, so keep chunks well under that.
const ROSTER_CACHE_CHUNK = 30000;
const ROSTER_CACHE_TTL = 21600;

function rosterCacheKey_(hash) {
  return `rc:${hash}`;
}

function readRosterCache_(hash) {
  try {
    const cache = CacheService.getScriptCache();
    const key = rosterCacheKey_(hash);
    const count = Number(cache.get(`${key}:n`));
    if (!count) return null;
    const keys = [];
    for (let i = 0; i < count; i += 1) keys.push(`${key}:${i}`);
    const chunks = cache.getAll(keys);
    let text = "";
    for (let i = 0; i < count; i += 1) {
      const part = chunks[`${key}:${i}`];
      if (part === undefined || part === null) return null;
      text += part;
    }
    const parsed = JSON.parse(text);
    return parsed && Array.isArray(parsed.days) ? parsed : null;
  } catch (error) {
    console.error(error);
    return null;
  }
}

function writeRosterCache_(hash, content) {
  try {
    const cache = CacheService.getScriptCache();
    const key = rosterCacheKey_(hash);
    const values = {};
    let count = 0;
    for (let i = 0; i < content.length; i += ROSTER_CACHE_CHUNK) {
      values[`${key}:${count}`] = content.slice(i, i + ROSTER_CACHE_CHUNK);
      count += 1;
    }
    values[`${key}:n`] = String(count);
    cache.putAll(values, ROSTER_CACHE_TTL);
  } catch (error) {
    console.error(error);
  }
}

function clearRosterCache_(hash) {
  try {
    const cache = CacheService.getScriptCache();
    const key = rosterCacheKey_(hash);
    const count = Number(cache.get(`${key}:n`)) || 0;
    const keys = [`${key}:n`];
    for (let i = 0; i < count; i += 1) keys.push(`${key}:${i}`);
    cache.removeAll(keys);
  } catch (error) {
    console.error(error);
  }
}

function loadRosterByHash_(hash) {
  if (!hash) return null;
  const cached = readRosterCache_(hash);
  if (cached) return cached;
  const file = findRosterFile_(hash);
  if (!file) return null;
  try {
    const text = file.getBlob().getDataAsString();
    const parsed = JSON.parse(text);
    if (!parsed || !Array.isArray(parsed.days)) return null;
    writeRosterCache_(hash, text);
    return parsed;
  } catch (error) {
    console.error(error);
    return null;
  }
}

function saveRosterByHash_(hash, document) {
  const name = rosterFileName_(hash);
  const content = JSON.stringify(document);
  clearRosterCache_(hash);
  setRosterRange_(hash, document);
  const existing = findRosterFile_(hash);
  if (existing) {
    existing.setContent(content);
    writeRosterCache_(hash, content);
    return existing;
  }
  const file = rosterFolder_().createFile(name, content, MimeType.PLAIN_TEXT);
  PropertiesService.getScriptProperties().setProperty(rosterIndexKey_(hash), file.getId());
  writeRosterCache_(hash, content);
  return file;
}

/** Loads saved rosters in upload order. `hashes` limits which ones; default is all. */
function savedRosterDocuments_(hashes) {
  const documents = [];
  (hashes || rosterHistory_()).forEach((hash) => {
    const roster = loadRosterByHash_(hash);
    if (roster) documents.push(roster);
  });
  return documents;
}

// Date range [min, max] of each saved roster, kept in one script property so a
// lookup can skip rosters that cannot matter without reading them from Drive.
function rosterRanges_() {
  try {
    const parsed = JSON.parse(PropertiesService.getScriptProperties().getProperty("rosterRanges") || "{}");
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch (error) {
    console.error(error);
    return {};
  }
}

function dateRangeOfDocument_(document) {
  const now = queryNow_();
  let min = "";
  let max = "";
  ((document && document.days) || []).forEach((day) => {
    const date = normalizeDate(day.date, now);
    if (!date) return;
    if (!min || date < min) min = date;
    if (!max || date > max) max = date;
  });
  return min ? [min, max] : null;
}

function setRosterRange_(hash, document) {
  const range = dateRangeOfDocument_(document);
  if (!range) return;
  const ranges = rosterRanges_();
  ranges[hash] = range;
  PropertiesService.getScriptProperties().setProperty("rosterRanges", JSON.stringify(ranges));
}

/** Ranges for every hash in `history`; rosters saved before this index existed are read once. */
function rosterRangesFor_(history) {
  const ranges = rosterRanges_();
  let changed = false;
  history.forEach((hash) => {
    if (ranges[hash]) return;
    const range = dateRangeOfDocument_(loadRosterByHash_(hash));
    if (!range) return;
    ranges[hash] = range;
    changed = true;
  });
  if (changed) PropertiesService.getScriptProperties().setProperty("rosterRanges", JSON.stringify(ranges));
  return ranges;
}

/**
 * Hashes a lookup can need: every roster that reaches this week or later, plus
 * the roster nearest before it (and any roster reaching that one's week), in case
 * nothing newer was uploaded. A roster with an unknown range is always kept.
 */
function lookupRosterHashes_(todayIso) {
  const history = rosterHistory_();
  const ranges = rosterRangesFor_(history);
  const thisWeekStart = weekRange(todayIso).start;
  let newestPast = "";
  history.forEach((hash) => {
    const range = ranges[hash];
    if (range && range[1] < thisWeekStart && range[1] > newestPast) newestPast = range[1];
  });
  const floor = newestPast && newestPast < thisWeekStart ? weekRange(newestPast).start : thisWeekStart;
  return history.filter((hash) => !ranges[hash] || ranges[hash][1] >= floor);
}

function monthStartIso_(todayIso) {
  return `${todayIso.slice(0, 7)}-01`;
}

function loadMergedRoster_() {
  const today = taipeiToday_();
  const history = rosterHistory_();
  const ranges = rosterRangesFor_(history);
  const monthStart = monthStartIso_(today);
  // The leaderboard only counts the current Taipei month.
  const hashes = history.filter((hash) => !ranges[hash] || ranges[hash][1] >= monthStart);
  const documents = savedRosterDocuments_(hashes);
  if (!documents.length) return null;
  return { days: mergeRosterDays(documents, queryNow_()) };
}

function loadLookupRoster_() {
  const documents = savedRosterDocuments_(lookupRosterHashes_(taipeiToday_()));
  if (!documents.length) return null;
  const days = lookupRosterDays(documents, taipeiToday_(), queryNow_());
  if (!days.length) return null;
  return { days };
}

function rosterHistory_() {
  const props = PropertiesService.getScriptProperties();
  let history = [];
  try {
    const parsed = JSON.parse(props.getProperty("rosterHistory") || "[]");
    if (Array.isArray(parsed)) history = parsed.filter(Boolean);
  } catch (error) {
    console.error(error);
  }
  const known = {};
  history.forEach((hash) => {
    known[hash] = true;
  });
  const extras = [];
  const all = props.getProperties();
  Object.keys(all).forEach((key) => {
    if (key.indexOf("roster:") !== 0) return;
    const hash = key.slice("roster:".length);
    if (!hash || known[hash]) return;
    const file = findRosterFile_(hash);
    extras.push({ hash, time: file ? file.getLastUpdated().getTime() : 0 });
  });
  extras.sort((left, right) => left.time - right.time);
  if (!extras.length) return history;
  extras.forEach((item) => history.push(item.hash));
  props.setProperty("rosterHistory", JSON.stringify(history));
  return history;
}

function rememberRosterHash_(hash) {
  if (!hash) return;
  const history = rosterHistory_().filter((item) => item !== hash);
  history.push(hash);
  PropertiesService.getScriptProperties().setProperty("rosterHistory", JSON.stringify(history));
}

function setCurrentRosterHash_(hash) {
  PropertiesService.getScriptProperties().setProperty("currentRosterHash", hash);
}

function sendText_(event, text) {
  sendMessage_(event, text);
}

function replyOrPush_(event, text) {
  sendMessage_(event, text);
}

function sendMessage_(event, text, items) {
  if (!text) return;
  const userId = event && event.source && event.source.userId;
  if (event && event.replyToken && replyMessage_(event.replyToken, text, items)) return;
  if (userId) pushMessage_(userId, text, items);
}

function replyMessage_(replyToken, text, items) {
  return postLineMessage_("https://api.line.me/v2/bot/message/reply", {
    replyToken,
    messages: [lineTextMessage_(text, items)],
  });
}

function pushText_(userId, text) {
  return pushMessage_(userId, text);
}

function pushMessage_(userId, text, items) {
  return postLineMessage_("https://api.line.me/v2/bot/message/push", {
    to: userId,
    messages: [lineTextMessage_(text, items)],
  });
}

function lineTextMessage_(text, items) {
  const message = { type: "text", text: String(text).slice(0, 4900) };
  if (items && items.length) message.quickReply = { items };
  return message;
}

function postLineMessage_(url, payload) {
  const token = config_().lineToken;
  if (!token) {
    console.error("LINE_CHANNEL_ACCESS_TOKEN is empty.");
    return false;
  }
  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: `Bearer ${token}` },
    muteHttpExceptions: true,
    payload: JSON.stringify(payload),
  });
  if (response.getResponseCode() === 200) return true;
  console.error(`${url} ${response.getResponseCode()} ${response.getContentText().slice(0, 300)}`);
  return false;
}

function verifyLineSignature_(body, signature) {
  const secret = config_().lineSecret;
  if (!secret || !signature) return false;
  const digest = Utilities.base64Encode(Utilities.computeHmacSha256Signature(body, secret));
  return digest === signature;
}

function seenEvent_(eventId) {
  if (!eventId) return false;
  const cache = CacheService.getScriptCache();
  if (cache.get(eventId)) return true;
  cache.put(eventId, "1", 600);
  return false;
}

function config_() {
  const props = PropertiesService.getScriptProperties();
  return {
    lineToken: (props.getProperty("LINE_CHANNEL_ACCESS_TOKEN") || "").trim(),
    lineSecret: (props.getProperty("LINE_CHANNEL_SECRET") || "").trim(),
    geminiKey: (props.getProperty("GEMINI_API_KEY") || "").trim(),
    model: (props.getProperty("GEMINI_MODEL") || "gemini-helium").trim(),
    adminId: (props.getProperty("ADMIN_LINE_USER_ID") || "").trim(),
  };
}

function userProps_(userId) {
  const key = `u:${userId || "unknown"}`;
  const props = PropertiesService.getScriptProperties();
  return {
    getProperty(name) {
      const all = JSON.parse(props.getProperty(key) || "{}");
      return all[name] || "";
    },
    setProperty(name, value) {
      const all = JSON.parse(props.getProperty(key) || "{}");
      all[name] = value;
      props.setProperty(key, JSON.stringify(all));
    },
    deleteProperty(name) {
      const all = JSON.parse(props.getProperty(key) || "{}");
      delete all[name];
      props.setProperty(key, JSON.stringify(all));
    },
  };
}

function queryNow_() {
  return new Date(Date.UTC(taipeiYear_(), 0, 1));
}

function taipeiYear_() {
  return Number(Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy"));
}

function taipeiToday_() {
  return Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd");
}

function shortError_(error) {
  return String((error && error.message) || error).slice(0, 180);
}

function header_(event, name) {
  const headers = (event && event.headers) || {};
  const wanted = name.toLowerCase();
  const found = Object.keys(headers).find((key) => key.toLowerCase() === wanted);
  return found ? headers[found] : "";
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}


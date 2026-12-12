const RESPONSE_SHEET_PROPERTY = "RESPONSES_SHEET_ID";
const RESPONSE_TAB = "Відповіді";
const SUMMARY_TAB = "Зведення";
const SITE_ORIGIN = "https://nessted.github.io";

const PROFILE_NAMES = [
  "Навчання до виснаження",
  "Режим нескінченного гортання",
  "Навчання без перерв",
  "Планувальник балансу",
  "Змішаний режим"
];

const VALID_ANSWERS = {
  q1: ["plan", "postpone", "overwork", "distracted"],
  q2: ["late-study", "phone", "finish-early", "uneven"],
  q3: ["pause", "skip-break", "phone-scroll", "no-movement"]
};

/**
 * Run once from the Apps Script editor.
 * Creates a private spreadsheet owned by the deploying Google account.
 */
function initialize() {
  const props = PropertiesService.getScriptProperties();
  let spreadsheet;
  const existingId = props.getProperty(RESPONSE_SHEET_PROPERTY);

  if (existingId) {
    spreadsheet = SpreadsheetApp.openById(existingId);
  } else {
    spreadsheet = SpreadsheetApp.create("Місія Баланс — відповіді класу");
    props.setProperty(RESPONSE_SHEET_PROPERTY, spreadsheet.getId());
  }

  let responses = spreadsheet.getSheetByName(RESPONSE_TAB);
  if (!responses) responses = spreadsheet.insertSheet(RESPONSE_TAB);
  if (responses.getLastRow() === 0) {
    responses.appendRow([
      "Час",
      "Прізвище",
      "Підготовка",
      "Відпочинок",
      "Перерви й рух",
      "Профіль",
      "Згода"
    ]);
    responses.setFrozenRows(1);
    responses.getRange(1, 1, 1, 7)
      .setFontWeight("bold")
      .setBackground("#DCEBDD")
      .setWrap(true);
    responses.setColumnWidths(1, 7, 170);
    responses.setColumnWidth(1, 190);
  }

  const legacyProfiles = {
    "Учёба до изнеможения": "Навчання до виснаження",
    "Скролл-режим": "Режим нескінченного гортання",
    "Режим без пауз": "Навчання без перерв",
    "Баланс-планировщик": "Планувальник балансу",
    "Смешанный режим": "Змішаний режим"
  };
  if (responses.getLastRow() > 1) {
    const profileRange = responses.getRange(2, 6, responses.getLastRow() - 1, 1);
    const values = profileRange.getValues();
    let changed = false;
    values.forEach(function(row) {
      if (legacyProfiles[row[0]]) {
        row[0] = legacyProfiles[row[0]];
        changed = true;
      }
    });
    if (changed) profileRange.setValues(values);
  }
  let summary = spreadsheet.getSheetByName(SUMMARY_TAB);
  if (!summary) summary = spreadsheet.insertSheet(SUMMARY_TAB);
  summary.clear();
  summary.getRange(1, 1, 1, 2).setValues([["Профіль", "Кількість"]]);
  summary.getRange(2, 1, PROFILE_NAMES.length, 1)
    .setValues(PROFILE_NAMES.map(function(name) { return [name]; }));
  for (let i = 0; i < PROFILE_NAMES.length; i++) {
    summary.getRange(i + 2, 2).setFormula(
      '=COUNTIF(\'' + RESPONSE_TAB + '\'!F:F;A' + (i + 2) + ')'
    );
  }
  summary.getRange(1, 1, 1, 2)
    .setFontWeight("bold")
    .setBackground("#DCEBDD");
  summary.setFrozenRows(1);
  summary.setColumnWidth(1, 250);
  summary.setColumnWidth(2, 110);
  summary.getCharts().forEach(function(chart) { summary.removeChart(chart); });
  const chart = summary.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(summary.getRange(1, 1, PROFILE_NAMES.length + 1, 2))
    .setNumHeaders(1)
    .setPosition(1, 4, 0, 0)
    .setOption("title", "Яких звичкових профілів у класі більше")
    .setOption("legend", { position: "none" })
    .setOption("colors", ["#4B8B6B"])
    .build();
  summary.insertChart(chart);
  return spreadsheet.getUrl();
}

/** Returns only aggregate category counts; never returns surnames or raw answers. */
function doGet(e) {
  const params = e && e.parameter ? e.parameter : {};
  if (params.action !== "summary") {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, service: "Місія Баланс" })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  const counts = {};
  PROFILE_NAMES.forEach(function(name) { counts[name] = 0; });
  const spreadsheetId = PropertiesService.getScriptProperties()
    .getProperty(RESPONSE_SHEET_PROPERTY);

  if (spreadsheetId) {
    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName(RESPONSE_TAB);
    if (sheet && sheet.getLastRow() > 1) {
      const profiles = sheet.getRange(2, 6, sheet.getLastRow() - 1, 1).getValues();
      profiles.forEach(function(row) {
        if (Object.prototype.hasOwnProperty.call(counts, row[0])) counts[row[0]]++;
      });
    }
  }

  const payload = JSON.stringify({
    labels: PROFILE_NAMES,
    counts: PROFILE_NAMES.map(function(name) { return counts[name]; }),
    total: PROFILE_NAMES.reduce(function(sum, name) { return sum + counts[name]; }, 0)
  });
  const callback = String(params.callback || "");
  if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(
      JSON.stringify({ error: "A valid callback parameter is required." })
    ).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput(callback + "(" + payload + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  const params = e && e.parameter ? e.parameter : {};
  const token = /^[a-f0-9-]{16,64}$/i.test(String(params.token || ""))
    ? String(params.token)
    : "";
  try {
    if (params.honeypot) return reply_(token, { ok: true });
    if (!token) throw new Error("Перезавантажте форму й спробуйте ще раз.");

    const payload = JSON.parse(String(params.payload || "{}"));
    if (payload.consent !== true) throw new Error("Потрібна згода на збереження відповіді.");
    if (!payload.answers || !Array.isArray(payload.answers) || payload.answers.length !== 3) {
      throw new Error("Потрібно відповісти на всі три питання.");
    }
    const questionKeys = ["q1", "q2", "q3"];
    questionKeys.forEach(function(key, i) {
      if (VALID_ANSWERS[key].indexOf(payload.answers[i]) === -1) {
        throw new Error("Відповідь не вдалося перевірити.");
      }
    });

    const spreadsheetId = PropertiesService.getScriptProperties()
      .getProperty(RESPONSE_SHEET_PROPERTY);
    if (!spreadsheetId) throw new Error("Таблицю ще не налаштовано.");

    const profile = classify_(payload.answers);
    const surname = String(payload.surname || "")
      .replace(/[<>\u0000-\u001f]/g, "")
      .trim()
      .slice(0, 60) || "Анонімно";
    const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
    const sheet = spreadsheet.getSheetByName(RESPONSE_TAB);
    if (!sheet) throw new Error("Аркуш відповідей не знайдено.");

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      sheet.appendRow([
        new Date(),
        surname,
        payload.answers[0],
        payload.answers[1],
        payload.answers[2],
        profile,
        "Так"
      ]);
    } finally {
      lock.releaseLock();
    }
    return reply_(token, { ok: true, profile: profile });
  } catch (error) {
    return reply_(token, {
      ok: false,
      error: String(error && error.message ? error.message : "Не вдалося зберегти відповідь.")
        .slice(0, 180)
    });
  }
}

function classify_(answers) {
  const scores = { study: 0, screen: 0, recovery: 0 };
  if (answers[0] === "postpone") scores.study += 1;
  if (answers[0] === "overwork") scores.study += 2;
  if (answers[0] === "distracted") scores.screen += 1;
  if (answers[1] === "late-study") scores.study += 1;
  if (answers[1] === "phone") scores.screen += 2;
  if (answers[1] === "uneven") scores.recovery += 1;
  if (answers[2] === "skip-break") scores.study += 1;
  if (answers[2] === "phone-scroll") scores.screen += 2;
  if (answers[2] === "no-movement") scores.recovery += 2;

  const max = Math.max(scores.study, scores.screen, scores.recovery);
  if (max === 0) return PROFILE_NAMES[3];
  const winners = Object.keys(scores).filter(function(key) { return scores[key] === max; });
  if (winners.length > 1) return PROFILE_NAMES[4];
  if (winners[0] === "study") return PROFILE_NAMES[0];
  if (winners[0] === "screen") return PROFILE_NAMES[1];
  return PROFILE_NAMES[2];
}

function reply_(token, result) {
  const message = JSON.stringify({
    type: "mission-balance-save",
    token: token,
    result: result
  });
  const html =
    "<!doctype html><meta charset='utf-8'><script>" +
    "top.postMessage(" + message + ", '" + SITE_ORIGIN + "');" +
    "</script>";
  return HtmlService.createHtmlOutput(html)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}




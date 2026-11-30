/**
 * 일정 리마인드 — 매일 아침 내 캘린더 브리핑을 Gmail로
 * 캘린더 → 앱스 스크립트 → 제미나이 → Gmail
 *
 * 실행 순서
 *   1) 프로젝트 설정(톱니바퀴) → 스크립트 속성 → GEMINI_KEY 저장
 *   2) setup 실행 → 권한 승인
 *   3) testSend 실행 → 내 Gmail에 "☀️ 오늘의 일정" 메일이 오면 성공
 *   4) installTrigger 실행 → 매일 아침 자동 발송
 *   회의 준비 모드: CONFIG.MODE 를 "meeting" 으로 바꾸고 저장 → testSend
 */

// ───────────────────── 여기만 바꾸면 됩니다 ─────────────────────
const CONFIG = {
  MODE: "cheer",            // "cheer" = 오늘의 한마디  ·  "meeting" = 회의 준비 브리핑
  SEND_HOUR: 7,             // 매일 발송 시각 (시)
  SEND_MINUTE: 30,          // 매일 발송 시각 (분) — 트리거는 7~8시 사이로 잡힘
  DAY_START_HOUR: 0,        // 이 시각 이전 일정은 제외 (예: 9 → 9시 이후 일정만)
  MASK_KEYWORDS: ["병원", "면접", "급여"],  // 제목에 이 단어가 있으면 제목만 보내고 설명은 가림
  MODEL: "gemini-3.6-flash", // 404 오류가 나면 AI Studio에서 현재 모델명 확인 후 수정
  SENDER_NAME: "내 일정 비서"
};
// ────────────────────────────────────────────────────────────────

/** 1) 최초 1회 — 권한 승인용 */
function setup() {
  CalendarApp.getDefaultCalendar().getName();   // 캘린더 권한
  GmailApp.getAliases();                          // Gmail 권한
  Logger.log("준비 완료. 이제 testSend 를 실행하세요.");
}

/** 2) 지금 바로 한 통 보내 보기 */
function testSend() {
  sendDailyDigest();
  Logger.log("발송했습니다. Gmail(스팸함 포함)을 확인하세요.");
}

/** 3) 매일 자동 발송 트리거 설치 (기존 것은 자동 삭제) */
function installTrigger() {
  removeTriggers();
  ScriptApp.newTrigger("sendDailyDigest")
    .timeBased().everyDays(1)
    .atHour(CONFIG.SEND_HOUR).nearMinute(CONFIG.SEND_MINUTE)
    .create();
  Logger.log("매일 " + CONFIG.SEND_HOUR + "시경 자동 발송 트리거를 설치했습니다.");
}

/** 자동 발송 멈추기 */
function removeTriggers() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "sendDailyDigest")
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/** 트리거가 매일 부르는 함수 */
function sendDailyDigest() {
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const events = getTodayEvents_(today);
  const dateLabel = Utilities.formatDate(today, tz, "M월 d일") + " (" + ["일","월","화","수","목","금","토"][today.getDay()] + ")";

  const scheduleText = events.length ? events.map(e => e.line).join("\n") : "오늘은 일정이 없습니다.";
  const aiText = askGemini_(buildPrompt_(dateLabel, events));

  const subject = "☀️ 오늘의 일정 · " + dateLabel + " (" + events.length + "건)";
  const html = buildHtml_(subject, events, aiText);
  GmailApp.sendEmail(Session.getActiveUser().getEmail(), subject, scheduleText + "\n\n" + aiText, { htmlBody: html, name: CONFIG.SENDER_NAME });
}

// ───────────────────────── 내부 함수 ─────────────────────────

/** 오늘 일정 읽기 → { line(메일용 한 줄), title, time, where, memo } 배열 */
function getTodayEvents_(day) {
  const tz = Session.getScriptTimeZone();
  const cal = CalendarApp.getDefaultCalendar();
  return cal.getEventsForDay(day)
    .filter(ev => ev.isAllDayEvent() || ev.getStartTime().getHours() >= CONFIG.DAY_START_HOUR)
    .sort((a, b) => a.getStartTime() - b.getStartTime())
    .map(ev => {
      const title = ev.getTitle() || "(제목 없음)";
      const masked = CONFIG.MASK_KEYWORDS.some(k => title.includes(k));
      const time = ev.isAllDayEvent() ? "종일"
        : Utilities.formatDate(ev.getStartTime(), tz, "HH:mm") + " – " + Utilities.formatDate(ev.getEndTime(), tz, "HH:mm");
      const where = masked ? "" : (ev.getLocation() || "");
      const memo = masked ? "" : (ev.getDescription() || "").replace(/<[^>]+>/g, "").trim();
      const line = time + "  " + title + (where ? "  📍" + where : "") + (memo ? "\n      " + memo.replace(/\n+/g, " / ") : "");
      return { title, time, where, memo, line };
    });
}

/** 제미나이에게 줄 지시문 — 모드에 따라 문장이 바뀝니다 (여기를 고치면 브리핑이 바뀝니다) */
function buildPrompt_(dateLabel, events) {
  const list = events.length ? events.map(e => "- " + e.line.replace(/\n\s+/g, " / ")).join("\n") : "- 일정 없음";

  if (CONFIG.MODE === "meeting") {
    return `너는 꼼꼼한 회의 준비 비서야. 오늘(${dateLabel}) 일정은 아래와 같아.
${list}

일정의 제목과 설명란 메모만 근거로 "회의 준비 브리핑"을 써 줘. 존댓말, 개조식, HTML 없이 일반 텍스트.
형식:
[회의 준비 브리핑]
1) 오늘 회의 전 확인할 것 (3가지, 각 한 줄)
2) 예상 질문 (3가지)
3) 오늘 우선순위 (한두 줄)
설명란에 없는 내용은 지어내지 말고 "확인 필요"라고 적어. 회의가 없으면 그날 일정 기준으로 준비할 것만 써 줘.`;
  }

  return `너는 다정하지만 군더더기 없는 일정 비서야. 오늘(${dateLabel}) 일정은 아래와 같아.
${list}

오늘 하루를 시작하는 사람에게 2~3문장으로 "오늘의 한마디"를 써 줘. 존댓말, 일정에 실제로 있는 내용만 언급, 과장 금지, HTML 없이 일반 텍스트. 일정이 없으면 여유 있는 하루를 잘 쓰는 한마디를 써 줘.`;
}

/** 제미나이 API 호출 — 키는 스크립트 속성 GEMINI_KEY */
function askGemini_(prompt) {
  const key = PropertiesService.getScriptProperties().getProperty("GEMINI_KEY");
  if (!key) return "(GEMINI_KEY가 없습니다 — 프로젝트 설정 › 스크립트 속성 확인)";
  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + CONFIG.MODEL + ":generateContent";
  try {
    const res = UrlFetchApp.fetch(url, {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      headers: { "x-goog-api-key": key },   // 2026년부터 발급되는 '인증 키'는 헤더로 보냅니다
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.4 } })
    });
    if (res.getResponseCode() !== 200) return "(AI 응답 오류 " + res.getResponseCode() + ") " + res.getContentText().slice(0, 200);
    const data = JSON.parse(res.getContentText());
    const parts = (((data.candidates || [])[0] || {}).content || {}).parts || [];
    return parts.map(p => p.text).join("").trim() || "(AI가 내용을 반환하지 않았습니다)";
  } catch (e) {
    return "(AI 호출 실패) " + e;
  }
}

/** 메일 본문 HTML */
function buildHtml_(subject, events, aiText) {
  const esc = s => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const rows = events.length ? events.map(e => `
    <tr>
      <td style="padding:8px 10px;color:#888;white-space:nowrap;vertical-align:top;font-size:13px">${esc(e.time)}</td>
      <td style="padding:8px 10px;font-size:14px">
        <b>${esc(e.title)}</b>${e.where ? `&nbsp; <span style="color:#666">📍 ${esc(e.where)}</span>` : ""}
        ${e.memo ? `<div style="color:#555;font-size:13px;margin-top:3px;white-space:pre-line">${esc(e.memo)}</div>` : ""}
      </td>
    </tr>`).join("") : `<tr><td colspan="2" style="padding:10px;color:#888">오늘은 일정이 없습니다.</td></tr>`;
  const boxTitle = CONFIG.MODE === "meeting" ? "회의 준비 브리핑" : "오늘의 한마디";
  return `
  <div style="font-family:-apple-system,'Malgun Gothic',sans-serif;max-width:640px;margin:0 auto;color:#222">
    <h2 style="font-size:18px;margin:0 0 12px">${esc(subject)}</h2>
    <table style="border-collapse:collapse;width:100%;border-top:1px solid #eee;border-bottom:1px solid #eee">${rows}</table>
    <div style="margin-top:16px;padding:14px 16px;background:#f5f7ff;border-left:4px solid #1E2761;border-radius:6px">
      <div style="font-size:12px;color:#1E2761;font-weight:bold;margin-bottom:6px">[${boxTitle}]</div>
      <div style="font-size:14px;line-height:1.6;white-space:pre-line">${esc(aiText)}</div>
    </div>
    <p style="color:#aaa;font-size:11px;margin-top:18px">— ${esc(CONFIG.SENDER_NAME)} · Apps Script + Gemini</p>
  </div>`;
}

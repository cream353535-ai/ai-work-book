/**
 * Apps Script 백엔드 서비스
 */

// 구글 시트 및 Gemini 설정
// 기록을 저장할 구글 시트의 ID를 넣습니다. 시트 주소에서 /d/ 와 /edit 사이의 긴 문자열입니다.
const SPREADSHEET_ID = "여기에_본인_구글시트_ID";
const SHEET_NAME = "기록";
// API 키는 코드에 적지 않습니다. 프로젝트 설정 > 스크립트 속성에 GEMINI_KEY 라는 이름으로 넣습니다.
const GEMINI_API_KEY = PropertiesService.getScriptProperties().getProperty("GEMINI_KEY");
const GEMINI_MODEL = "gemini-3.1-flash-lite";

/**
 * 웹 앱 접속 시 index.html 렌더링
 */
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('오늘 저녁 뭐 먹지? - 맞춤 저녁 메뉴 추천')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Gemini API 호출 및 메뉴 3가지 추천 요청
 * @param {Object} data - { imageBase64, imageMimeType, ingredientsText, duration, servings, isSpicy, isDiet }
 */
function getMenuRecommendations(data) {
  try {
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${GEMINI_API_KEY}`;
    
    // 프롬프트 작성
    const systemPrompt = `당신은 전문 셰프이자 영양사입니다. 
사용자가 제공한 냉장고 재료(사진 및/또는 텍스트)와 요구 조건을 바탕으로 오늘 저녁 메뉴 3가지를 추천해주세요.

[조건]
- 조리 시간: ${data.duration}
- 인원: ${data.servings}
- 매운맛 여부: ${data.isSpicy ? '매운맛 선호' : '순한맛/안매운맛 선호'}
- 다이어트 여부: ${data.isDiet ? '다이어트/저칼로리 식단 필수' : '일반식'}
- 기타/추가 재료: ${data.ingredientsText || '없음'}

[응답 형식]
응답은 반드시 마크다운 등 다른 텍스트 없이 순수한 JSON 형식만 반환해야 합니다.
구조는 다음과 같습니다:
{
  "detected_ingredients": "사진 및 텍스트에서 파악된 전체 재료 목록 요약",
  "recommendations": [
    {
      "id": 1,
      "name": "메뉴 이름",
      "summary": "메뉴 한 줄 설명",
      "shopping_list": ["부족한 재료1", "부족한 재료2"],
      "recipe": ["1. 조리 과정 1", "2. 조리 과정 2", "3. 조리 과정 3"]
    },
    ... (총 3개)
  ]
}`;

    let contentsParts = [];

    // 이미지가 첨부된 경우
    if (data.imageBase64 && data.imageMimeType) {
      contentsParts.push({
        inline_data: {
          mime_type: data.imageMimeType,
          data: data.imageBase64
        }
      });
    }

    contentsParts.push({
      text: systemPrompt
    });

    const payload = {
      contents: [{
        parts: contentsParts
      }],
      generationConfig: {
        response_mime_type: "application/json",
        temperature: 0.7
      }
    };

    const options = {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode !== 200) {
      throw new Error(`Gemini API 오류 (${responseCode}): ${responseText}`);
    }

    const jsonResult = JSON.parse(responseText);
    const candidateText = jsonResult.candidates[0].content.parts[0].text;
    
    // JSON 파싱 반환
    return JSON.parse(candidateText);

  } catch (error) {
    Logger.log("Error in getMenuRecommendations: " + error.toString());
    throw new Error(error.message || "메뉴 추천을 생성하는 도중 오류가 발생했습니다.");
  }
}

/**
 * 구글 시트에 선택 기록 및 별점 저장
 * @param {Object} logData - { ingredients, duration, servings, isSpicy, isDiet, selectedMenu, rating }
 */
function saveLogToSheet(logData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);
    
    if (!sheet) {
      throw new Error(`'${SHEET_NAME}' 이름의 시트를 찾을 수 없습니다.`);
    }

    const now = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
    
    // 필드 순서: 일시, 입력 재료, 조리 시간, 인원, 매운맛, 다이어트, 선택 메뉴, 별점
    const rowData = [
      now,
      logData.ingredients || "미입력",
      logData.duration || "",
      logData.servings || "",
      logData.isSpicy ? "매운맛" : "순한맛",
      logData.isDiet ? "다이어트식" : "일반식",
      logData.selectedMenu || "",
      logData.rating || 0
    ];

    sheet.appendRow(rowData);
    return { success: true };

  } catch (error) {
    Logger.log("Error in saveLogToSheet: " + error.toString());
    throw new Error("구글 시트에 저장하는 도중 오류가 발생했습니다: " + error.message);
  }
}

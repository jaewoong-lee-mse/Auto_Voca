function authorize() {
  UrlFetchApp.fetch("https://www.google.com");
}

function getApiKey() {
  return PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
}

const OPENAI_API_KEY = getApiKey();
const OPENAI_URL = "https://api.openai.com/v1/responses";

/**
 * IMPORTANT:
 * This function requires an installable trigger (On edit).
 * Please set the trigger manually in:
 * Extensions → Apps Script → Triggers
 *
 * Also, you must authorize the script when running it for the first time.
 */


function atEdit(e) {

  if (!e) return;

  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (col !== 1 || row === 1) return;

  const word = e.range.getValue();
  if (!word) return;

  if (sheet.getRange(row, 2).getValue()) return;

  const prompt = `
For the English word "${word}", provide:

Meaning: Korean meaning
Definition: English definition
Example: One natural example sentence
Synonyms: 2-3 synonyms
`;

  const options = {
    method: "post",
    headers: {
      "Authorization": "Bearer " + OPENAI_API_KEY,
      "Content-Type": "application/json"
    },
    payload: JSON.stringify({
      model: "gpt-4o-mini",
      input: prompt,
      temperature: 0.4
    }),
    muteHttpExceptions: true
  };

  try {
    const res = UrlFetchApp.fetch(OPENAI_URL, options);
    const json = JSON.parse(res.getContentText());

    if (json.error) {
      sheet.getRange(row, 2).setValue("API 오류: " + json.error.message);
      return;
    }

    const text = json.output[0].content[0].text;

    const meaning = text.match(/Meaning:\s*(.*)/i)?.[1] || "";
    const definition = text.match(/Definition:\s*(.*)/i)?.[1] || "";
    const example = text.match(/Example:\s*(.*)/i)?.[1] || "";
    const synonyms = text.match(/Synonyms:\s*(.*)/i)?.[1] || "";

    if (!meaning && !definition && !example) {
      sheet.getRange(row, 2).setValue("⚠️ 단어를 다시 입력해주세요.");
      return;
    }

    sheet.getRange(row, 2).setValue(meaning);
    sheet.getRange(row, 3).setValue(definition);
    sheet.getRange(row, 4).setValue(example);
    sheet.getRange(row, 5).setValue(synonyms);

  } catch (err) {
    sheet.getRange(row, 2).setValue("연결 실패: " + err.message);
  }
}


//열너비, 줄바꿈은 gui 로 합니다




function prepareRows() {
  const sheet = SpreadsheetApp.getActiveSheet();

  const targetRows = 1000; // 원하는 총 행 수
  const currentRows = sheet.getMaxRows();

  if (currentRows < targetRows) {
    sheet.insertRowsAfter(currentRows, targetRows - currentRows);
  }

  sheet.setRowHeights(2, targetRows - 1, 60);
}


function setRowHeight() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const totalRows = sheet.getMaxRows();

  sheet.setRowHeights(2, totalRows - 1, 60);
}

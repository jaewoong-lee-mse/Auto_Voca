/**
 * Free Dictionary API 호출
 * 단어 하나 → 사전 원본 JSON 반환
 * 구글 계정에 접근
 */
function getDictionary(word) {
  const url = "https://api.dictionaryapi.dev/api/v2/entries/en/" + encodeURIComponent(word);

  const res = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true
  });

  const text = res.getContentText();
  const json = JSON.parse(text);

  if (!Array.isArray(json)) return null;

  return json; // 첫 번째 결과만 사용
}



/**
 * 사전 데이터에서
 * word / partOfSpeech / definition 만 추출
 */
function extractWordPosDef(dictJson) {

  const result = [];
  const posCount = {};

  dictJson.forEach(entry => {
    const word = entry.word;

    entry.meanings.forEach(m => {
      const pos = m.partOfSpeech;

      if (!posCount[pos]) posCount[pos] = 0;

      m.definitions.forEach(d => {

        if (posCount[pos] >= 3) return;

        result.push({
          word: word,
          pos: pos,
          definition: d.definition
        });

        posCount[pos]++;

      });
    });
  });

  return result;
}


/**
 * 테스트용 핵심 추출 확인
 */
function testExtract() {
  const dict = getDictionary("run");
  const data = extractWordPosDef(dict);
  Logger.log(data);
}



function onEdit(e) {

  if (!e) return;

  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (col !== 1 || row === 1) return;

  const word = e.range.getValue();
  if (!word) return;

  const dict = getDictionary(word);
  if (!dict) {
    sheet.getRange(row, 2).setValue("사전 없음");
    return;
  }

  const extracted = extractWordPosDef(dict);
  if (!extracted.length) {
    sheet.getRange(row, 2).setValue("의미 없음");
    return;
  }

  extracted.forEach((item, i) => {
    sheet.getRange(row + i, 1).setValue(word);
    sheet.getRange(row + i, 2).setValue(i + 1);
    sheet.getRange(row + i, 3).setValue(item.pos);
    sheet.getRange(row + i, 4).setValue(item.definition);
  });
}

/**
 * 選択中の範囲に対して、列ごとにカラースケールを設定します。
 */
function applyColumnWiseColorScale() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getActiveRange();
  const startCol = range.getColumn();
  const lastCol = range.getLastColumn();
  const startRow = range.getRow();
  const numRows = range.getNumRows();

  // 既存の条件付き書式を取得
  let rules = sheet.getConditionalFormatRules();

  // 列ごとにループしてルールを作成
  for (let col = startCol; col <= lastCol; col++) {
    let colRange = sheet.getRange(startRow, col, numRows, 1);

    let rule = SpreadsheetApp.newConditionalFormatRule()
      .setGradientMaxpoint('#57bb8a') // 最大値の色（緑）
      .setGradientMinpoint('#ffffff') // 最小値の色（白）
      // 中間値を入れたい場合は .setGradientMidpoint('#ffd666') などを追加
      .setRanges([colRange])
      .build();

    rules.push(rule);
  }

  // ルールをシートに反映
  sheet.setConditionalFormatRules(rules);
}

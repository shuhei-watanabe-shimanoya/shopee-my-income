/************************************************************
 * 追記済みシート内で "ERROR" を含むセルを赤色で塗りつぶす
 * （全モール共通で利用可）
 ************************************************************/
function highlightErrorCells_(sheet) {
  if (!sheet) return;
  const range = sheet.getDataRange();
  const values = range.getValues();
  const backgrounds = range.getBackgrounds();

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      const val = String(values[r][c] || '').trim();
      if (val === 'ERROR') {
        backgrounds[r][c] = '#ff9999'; // ← 薄めの赤（濃くしたければ #ff6666 など）
      }
    }
  }
  range.setBackgrounds(backgrounds);
}

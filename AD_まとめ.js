/************************************************************
 * Shopee Adjustment 取込（SG／TH／TW／MY／PH 共通・完全版）
 * 仕様：
 *  - 追記：各シートの 2行目以降の「最初の完全空行」
 *  - 並び替え：B昇順 → A降順（2回）→ フィルタ(B非空) → もう一度B昇順
 *  - 空白対策：書込前後で2行目以降の空白行を一掃（末尾1行空きも潰す）
 *  - 失敗（NO_SHEET / HEADER_NOT_FOUND / NO_APPEND_ROWS / EXCEPTION）は
 *    必ず【Adjustmentへ取込】シートなし（FAILED_FOLDER_ID）へ“親差替え移動”
 *  - 完了後：結果をポップアップ表示（トリガー実行時はログ出力）
 * 前提：
 *  - 高度なGoogleサービス → Drive API v2 をON
 *  - GCP側の「Drive API」も有効化
 ************************************************************/

/* ===== 固定ID：シンガポール ===== */
const SG = {
  FROM_FOLDER_ID: '171ifEN4wFAoS6bSeYiwztSVTXF2v0lv_',   // 取込元：【取込】完了（SG）
  TO_FOLDER_ID:   '1eldfCTBBIF6iTBZrpJgHCPOAlPLEY4tA',   // 成功→【Adjustmentへ取込】完了
  FAILED_FOLDER_ID: '1lBvCNWUWVPnKN342aPgHmNQDs4j0b9Uv', // 失敗→【Adjustmentへ取込】シートなし
  SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  SHEET_NAME: 'シンガポール_Adjustment',
  START_ROW: 2,                         // ヘッダーは1行目固定、2行目以降に追記
  SRC_SHEET: 'Adjustment',              // Excel内の参照シート
  TZ: 'Asia/Tokyo',
  LABEL: 'SG Adjustment'
};

/* ===== 固定ID：タイ ===== */
const TH = {
  FROM_FOLDER_ID: '1LnJRUqWvxLqK7PwNDdUqt5f69jOqLqd1',   // 取込元：【取込】完了（TH）
  TO_FOLDER_ID:   '1F6Sc3pY-jzrUzd6Syrql-aMSiRRo9Agf',   // 成功→【Adjustmentへ取込】完了（TH）
  FAILED_FOLDER_ID: '1_rYYck40yihxFqrrMswbJO_dUEKwb3Ne', // 失敗→【Adjustmentへ取込】シートなし（TH）
  SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  SHEET_NAME: 'タイ_Adjustment',
  START_ROW: 2,
  SRC_SHEET: 'Adjustment',
  TZ: 'Asia/Tokyo',
  LABEL: 'TH Adjustment'
};

/* ===== 固定ID：台湾 ===== */
const TW = {
  FROM_FOLDER_ID: '1DHnnj8Mkwaj4JPoRh1eZjtYTtWf2sspJ',   // 取込元：【取込】完了（TW）
  TO_FOLDER_ID:   '1F9EhzqFANM8L6S1a_lRKDbdh76DJyz_8',   // ★完了フォルダID（同じ値を利用）
  FAILED_FOLDER_ID: '1WOpDk6rT5pzz74UeIQhfTx6Im7sZjMhB', // 失敗→【Adjustmentへ取込】シートなし（TW）
  SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  SHEET_NAME: '台湾_Adjustment',
  START_ROW: 2,
  SRC_SHEET: 'Adjustment',
  TZ: 'Asia/Tokyo',
  LABEL: 'TW Adjustment'
};

/* ===== 固定ID：マレーシア ===== */
const MY = {
  FROM_FOLDER_ID: '1voMhZ-W-YTd4gR23dN2spftSFzxd1QYK',   // 取込元：【取込】完了（MY）
  TO_FOLDER_ID:   '1l1gAil6sneiRO5jexF1R-8w-usMyxuft',   // ★完了フォルダID（同じ値を利用）
  FAILED_FOLDER_ID: '1-uMiJxOzDs2OhBXfmItaztGEu0SJeTiH', // 失敗→【Adjustmentへ取込】シートなし（MY）
  SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  SHEET_NAME: 'マレーシア_Adjustment',
  START_ROW: 2,
  SRC_SHEET: 'Adjustment',
  TZ: 'Asia/Tokyo',
  LABEL: 'MY Adjustment'
};

/* ===== 固定ID：フィリピン ===== */
const PH = {
  FROM_FOLDER_ID: '1eN6P358uH5Vyv8cdOjuO5juKRx4oxyPS',   // 取込元：【取込】完了（PH）
  TO_FOLDER_ID:   '1pBEge_aglHnaJCrCbiibiD3zFO7vDw8t',   // ★完了フォルダID（同じ値を利用）
  FAILED_FOLDER_ID: '1o7UHTisQ3l133ZW-n64CLamEOPLrDet-', // 失敗→【Adjustmentへ取込】シートなし（PH）
  SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  SHEET_NAME: 'フィリピン_Adjustment',
  START_ROW: 2,
  SRC_SHEET: 'Adjustment',
  TZ: 'Asia/Tokyo',
  LABEL: 'PH Adjustment'
};

/* ===== 期待ヘッダー（SG/TH/TW/MY/PH 共通） ===== */
const EXPECT_ADJ = [
  'Sequence No.','Adjustment level','Order id','cost header','scenario',
  'Adjustment amount','Adjustment remark'
];

/* ===== エントリ ===== */
function importShopeeAdjustmentSG() { return _importAdj_(SG, EXPECT_ADJ); }
function importShopeeAdjustmentTH() { return _importAdj_(TH, EXPECT_ADJ); }
function importShopeeAdjustmentTW() { return _importAdj_(TW, EXPECT_ADJ); }
function importShopeeAdjustmentMY() { return _importAdj_(MY, EXPECT_ADJ); }
function importShopeeAdjustmentPH() { return _importAdj_(PH, EXPECT_ADJ); }

/* =========================================================
 *                     本体処理
 * =======================================================*/
function _importAdj_(CFG, EXPECT_HEADERS){
  let processed = 0;
  let movedOK = 0;
  let movedNG = 0;
  let appendedTotal = 0;

  const outSS = SpreadsheetApp.openById(CFG.SPREADSHEET_ID);
  const outSheet = outSS.getSheetByName(CFG.SHEET_NAME);
  if (!outSheet) throw new Error('出力シートが見つからない: ' + CFG.SHEET_NAME);

  const files = DriveApp.getFolderById(CFG.FROM_FOLDER_ID).getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    if (!/\.xlsx$/i.test(name) || name.startsWith('~$')) continue;

    const baseName = name.replace(/\.xlsx$/i, '');
    let tmpId = null;
    let appended = 0;
    let reason = '';

    try {
      // Excel → 一時Googleスプレッドシート
      tmpId = _excelToGs_(file.getId(), 'TMP_' + name);

      const tmpSS = SpreadsheetApp.openById(tmpId);
      const src   = tmpSS.getSheetByName(CFG.SRC_SHEET);
      if (!src) {
        reason = 'NO_SHEET';
      } else {
        const vals   = src.getDataRange().getValues();
        const hdrRow = _findHeaderRowStrict_(vals, EXPECT_HEADERS);
        if (hdrRow < 0) {
          reason = 'HEADER_NOT_FOUND';
        } else {
          // ヘッダー正規化→列インデックス解決
          const header = vals[hdrRow].map(_normHdr_);
          const idxMap = {};
          header.forEach((h, i) => { if (h) idxMap[h] = i; });
          const alias  = _aliases_();
          const idxOf = (exp) => {
            const k = _normHdr_(exp);
            if (idxMap[k] != null) return idxMap[k];
            const alts = alias[k] || [];
            for (const a of alts) if (idxMap[a] != null) return idxMap[a];
            return -1;
          };

          // 出力行作成
          const today = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy/MM/dd');
          const outRows = [];
          for (let r = hdrRow + 1; r < vals.length; r++) {
            const row = vals[r];
            if (_isAllBlank_(row)) continue;
            const mapped = EXPECT_HEADERS.map(h => {
              const i = idxOf(h);
              return i >= 0 ? row[i] : 'ERROR';
            });
            if (_isAllBlank_(mapped)) continue;
            outRows.push([today, baseName, ...mapped]); // A:追加日 / B:ファイル名 / C以降:7列
          }

          if (outRows.length === 0) {
            reason = 'NO_APPEND_ROWS';
          } else {
            // 書込前：フィルタ解除＋空白詰め
            const f0 = outSheet.getFilter();
            if (f0) f0.remove();
            _compactGaps_(outSheet, CFG.START_ROW);

            // 2行目以降の最初の完全空行に書込（幅：2+7列）
            const width = 2 + EXPECT_HEADERS.length;
            const writeRow = _firstEmptyRow_(outSheet, CFG.START_ROW, width);
            outSheet.getRange(writeRow, 1, outRows.length, width).setValues(outRows);

            // 書込後：末尾空白を再度一掃
            _compactGaps_(outSheet, CFG.START_ROW);

            appended = outRows.length;
            appendedTotal += appended;
          }
        }
      }
    } catch (e) {
      reason = 'EXCEPTION: ' + e.message;
      Logger.log('FILE ERROR: ' + name + ' : ' + (e.stack || e.message));
    } finally {
      if (tmpId) _rm_(tmpId); // 一時は必ず削除
    }

    // 成否で“必ず移動”（親フォルダを宛先のみに置換）
    try {
      if (appended > 0 && !reason) {
        _moveStrict_(file.getId(), CFG.TO_FOLDER_ID);
        movedOK++;
      } else {
        _moveStrict_(file.getId(), CFG.FAILED_FOLDER_ID);
        movedNG++;
        Logger.log('失敗: ' + name + ' [' + (reason || 'UNKNOWN') + ']');
      }
    } catch (mv) {
      Logger.log('MOVE ERROR: ' + name + ' : ' + mv.message);
      movedNG++;
    }

    processed++;
  }

  if (appendedTotal > 0) {
    _postProcess_(outSheet, 2 + EXPECT_HEADERS.length, CFG.START_ROW);
  }

  // ★ 結果ポップアップ（国ごとにラベル変更）
  const label = CFG.LABEL || CFG.SHEET_NAME;
  const resultMsg =
    `【${label} 取込結果】\n` +
    `処理数：${processed}\n` +
    `成功移動：${movedOK}\n` +
    `失敗（シートなし）：${movedNG}\n` +
    `追記：${appendedTotal} 行`;

  try {
    SpreadsheetApp.getUi().alert(resultMsg);
  } catch (e) {
    Logger.log(resultMsg);
  }

  return appendedTotal;
}

/* ================= 後処理（並び替え・体裁） ================= */
function _postProcess_(sheet, lastCol, startRow){
  const f = sheet.getFilter();
  if (f) f.remove();

  const sortOnce = () => {
    const lastRow = sheet.getLastRow();
    if (lastRow < startRow) return;
    sheet.getRange(startRow, 1, lastRow - startRow + 1, lastCol)
         .sort([
           { column: 2, ascending: true },
           { column: 1, ascending: false }
         ]);
  };
  sortOnce();
  sortOnce(); // 安定させるため2回

  // B列が空の行は非表示（フィルタ）
  const lastRow2 = sheet.getLastRow();
  const filter = sheet.getRange(1, 1, lastRow2, lastCol).createFilter();
  try {
    filter.setColumnFilterCriteria(
      2,
      SpreadsheetApp.newFilterCriteria().whenCellNotEmpty().build()
    );
  } catch (_) {}

  // フィルタ後にもう一度B昇順
  sortOnce();

  try {
    sheet.autoResizeColumns(1, lastCol);
    if (sheet.getLastRow() >= startRow) {
      sheet.getRange(startRow, 1, sheet.getLastRow() - startRow + 1, 1)
           .setNumberFormat('@'); // 追加日を文字列表示
    }
  } catch (_) {}

  _highlightError_(sheet); // 'ERROR' を薄赤
}

/* =========== Drive：親フォルダを宛先だけに置換（AllDrives対応＋FB） =========== */
function _moveStrict_(fileId, destFolderId){
  const opt = { supportsAllDrives: true };

  try {
    const meta = Drive.Files.get(fileId, opt);
    const parents = (meta.parents || []).map(p => p.id);
    const remove = parents.filter(id => id !== destFolderId).join(',');

    // add → remove の順で確実に差替え
    Drive.Files.update({}, fileId, null, Object.assign({}, opt, { addParents: destFolderId }));
    if (remove) {
      Drive.Files.update({}, fileId, null, Object.assign({}, opt, { removeParents: remove }));
    }
    return;
  } catch (e1) {
    Logger.log('move step1 failed: ' + e1.message);
  }

  // DriveAppへフォールバック
  try {
    DriveApp.getFileById(fileId).moveTo(DriveApp.getFolderById(destFolderId));
    return;
  } catch (e2) {
    Logger.log('move step2 failed: ' + e2.message);
  }

  // 最終手段：コピー→元を削除（ゴミ箱）
  try {
    const f = DriveApp.getFileById(fileId);
    const dest = DriveApp.getFolderById(destFolderId);
    f.makeCopy(f.getName(), dest);
    f.setTrashed(true);
  } catch (e3) {
    Logger.log('move step3 failed: ' + e3.message);
  }
}

/* ================= ユーティリティ ================= */
function _firstEmptyRow_(sheet, startRow, width){
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return startRow;
  const vals = sheet.getRange(startRow, 1, lastRow - startRow + 1, width).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (vals[i].every(v => v === '' || v == null || (typeof v === 'string' && v.trim() === ''))) {
      return startRow + i;
    }
  }
  return lastRow + 1;
}

function _compactGaps_(sheet, startRow){
  const lastRow = sheet.getLastRow();
  if (lastRow < startRow) return;
  const vals = sheet.getRange(startRow, 1, lastRow - startRow + 1, sheet.getLastColumn()).getValues();
  let run = 0;
  for (let i = vals.length - 1; i >= 0; i--) {
    const blank = vals[i].every(v => v === '' || v == null || (typeof v === 'string' && v.trim() === ''));
    if (blank) {
      run++;
    } else if (run > 0) {
      sheet.deleteRows(startRow + i + 1, run);
      run = 0;
    }
  }
  if (run > 0) sheet.deleteRows(startRow, run);
}

function _findHeaderRowStrict_(data, expect){
  const norm = expect.map(_normHdr_);
  const must = ['Adjustment amount','Adjustment remark','Adjustment level'].map(_normHdr_);
  const N = Math.min(20, data.length);
  for (let r = 0; r < N; r++) {
    const row = data[r].map(_normHdr_);
    const hit = norm.filter(t => row.indexOf(t) >= 0).length;
    if (hit >= Math.ceil(expect.length * 0.5) && must.every(m => row.indexOf(m) >= 0)) return r;
  }
  return -1;
}

function _aliases_(){
  const n = _normHdr_;
  return {
    [n('Sequence No.')]: [n('Sequence'), n('sequenceno')],
    [n('Adjustment level')]: [n('adjusmentlevel'), n('adjustmentleve'), n('adjustmentlevel')],
    [n('Order id')]: [n('orderid')],
    [n('cost header')]: [n('costhead'), n('costheadername'), n('costheade')],
    [n('scenario')]: [n('scenarios')],
    [n('Adjustment amount')]: [n('adjamount'), n('adjustmentamountsgd'), n('adjustmentamount')],
    [n('Adjustment remark')]: [n('adjustmentremarks'), n('remarks')]
  };
}

function _normHdr_(h){
  return String(h || '').toLowerCase().trim()
    .replace(/\u00A0/g, ' ')
    .replace(/[\u2010-\u2015]/g, '-')
    .replace(/\s+/g, ' ')
    .replace(/[ \t\/:+._()-]+/g, '')
    .replace(/&/g, 'and');
}

function _isAllBlank_(arr){
  if (!arr || !arr.length) return true;
  for (const v of arr) {
    if (v === 'ERROR') return false;
    if (v === 0) return false;
    if (v !== '' && v != null) {
      if (typeof v === 'string') {
        if (v.trim() !== '') return false;
      } else {
        return false;
      }
    }
  }
  return true;
}

function _excelToGs_(fileId, title){
  const blob = DriveApp.getFileById(fileId).getBlob()
    .setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  const res = Drive.Files.insert(
    { title, mimeType: MimeType.GOOGLE_SHEETS },
    blob,
    { convert: true, supportsAllDrives: true }
  );
  return res.id;
}

function _rm_(id){
  try {
    Drive.Files.remove(id, { supportsAllDrives: true });
  } catch (_) {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (_2) {}
  }
}

function _highlightError_(sheet){
  const rng = sheet.getDataRange();
  const v   = rng.getValues();
  const bg  = rng.getBackgrounds();
  for (let r = 0; r < v.length; r++) {
    for (let c = 0; c < v[0].length; c++) {
      if (v[r][c] === 'ERROR') bg[r][c] = '#f4cccc';
    }
  }
  rng.setBackgrounds(bg);
}

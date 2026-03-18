/***** Shopee TW Income → 「台湾」に追記（ご指定ヘッダー準拠） *****/
const CONFIG_TW = {
  FROM_FOLDER_ID: '12aVGEDoRXfpMc_nTcKk8CrB8FPtXwZVH', // 【取込】前（TW）
  TO_FOLDER_ID:   '1DHnnj8Mkwaj4JPoRh1eZjtYTtWf2sspJ', // 【取込】完了（TW）
  OUTPUT_SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  OUTPUT_SHEET_NAME: '台湾',
  HEADER_ROW_INDEX_1BASED: 6,
  DATA_START_ROW_1BASED: 7,
  TIMEZONE: 'Asia/Tokyo'
};

/** 先頭2列（追加日, ファイル名）は出力側で付与。以降はご提示のTWヘッダー順に固定。 */
const EXPECT_HEADERS_TW = [
  'Sequence No.','Order ID','refund id','Username (Buyer)','Order Creation Date',
  'Buyer Payment Method','Payout Completed Date','Original product price','Your Seller product promotion',
  'Refund Amount','Rebate Provided by Shopee','Voucher Sponsored by Seller','Coin Cashback Sponsored by Seller',
  'Shipping Fee Paid by Buyer','Shipping Rebate From Shopee','Actual Shipping Fee','Reverse Shipping Fee',
  'installment tenure','Transaction Fee Rate (%)','AMS Commission Fee','Commission fee',
  'Overseas Return Service Failed Delivery','sp_income_detail_ors_fee_rr','Service Fee','Transaction Fee',
  'Total Released Amount (NT$)','Escrow Wallet','Voucher Code From Seller','Lost Compensation',
  'Estimated Order Weight','Shipping Fee Promotion by Seller'
];

/** エントリポイント（TW） */
function importShopeeIncomeTW() {
    let processed = 0, moved = 0, totalAppended = 0; // ← ここで宣言

  try {
    const outSS = SpreadsheetApp.openById(CONFIG_TW.OUTPUT_SPREADSHEET_ID);
    const sheet = outSS.getSheetByName(CONFIG_TW.OUTPUT_SHEET_NAME);
    if (!sheet) throw new Error('出力シート「' + CONFIG_TW.OUTPUT_SHEET_NAME + '」が見つかりません。');

    ensureTargetHeader_(sheet, EXPECT_HEADERS_TW);

    const fromFolder = DriveApp.getFolderById(CONFIG_TW.FROM_FOLDER_ID);
    const toFolder   = DriveApp.getFolderById(CONFIG_TW.TO_FOLDER_ID);

    const files = fromFolder.getFiles();
    let processed = 0, moved = 0, totalAppended = 0;

    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      if (name.startsWith('~$') || !/\.xlsx$/i.test(name)) { Logger.log(`Skip: ${name}`); continue; }

      const baseName = name.replace(/\.xlsx$/i, '');
      const tempId = convertExcelToSheet_(file.getId(), `TMP_${name}`);
      let appended = 0;

      try {
        const tmpSS = SpreadsheetApp.openById(tempId);
        const ws = tmpSS.getSheets()[0];
        const data = ws.getDataRange().getValues();

        const hdr0   = CONFIG_TW.HEADER_ROW_INDEX_1BASED - 1;
        const start0 = CONFIG_TW.DATA_START_ROW_1BASED  - 1;

        if (data.length <= hdr0 || data.length <= start0) {
          Logger.log(`No rows to import: ${name}`);
        } else {
          // 入力ヘッダーの正規化＆インデックス
          const inHeaderNorm = data[hdr0].map(h => normalizeHeader_(h));
          const idxMap = {};
          inHeaderNorm.forEach((h, i) => { if (h && idxMap[h] == null) idxMap[h] = i; });

          // 別名マップ（TW用）
          const alias = headerAliasesTW_();

          // 期待ヘッダー → 入力列インデックス解決
          const resolvedIdx = EXPECT_HEADERS_TW.map(exp => {
            const key = normalizeHeader_(exp);
            if (idxMap[key] != null) return idxMap[key];
            const alts = alias[key] || [];
            for (let a of alts) if (idxMap[a] != null) return idxMap[a];
            return -1; // 見つからない
          });

          const today = Utilities.formatDate(new Date(), CONFIG_TW.TIMEZONE, 'yyyy/MM/dd');
          const outRows = [];
          let missingAny = false;

          for (let r = start0; r < data.length; r++) {
            const src = data[r];
            if (isAllBlank_(src)) continue;

            const mapped = resolvedIdx.map(idx => {
              if (idx === -1) { missingAny = true; return 'ERROR'; }
              return src[idx];
            });

            if (isAllBlank_(mapped)) continue;
            outRows.push([today, baseName].concat(mapped));
          }

          if (outRows.length) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, outRows.length, 2 + EXPECT_HEADERS_TW.length).setValues(outRows);
            appended += outRows.length;
            totalAppended += appended;
            if (missingAny) Logger.log(`WARNING: Missing headers detected in ${name}（不足列は"ERROR"）。`);
          } else {
            Logger.log(`No append rows in ${name}`);
          }
        }
      } finally {
        removeFileById_(tempId);
      }

      if (appended > 0) { file.moveTo(toFolder); moved++; }
      processed++;
    }

    if (totalAppended > 0) postProcess_TW_(sheet, 2 + EXPECT_HEADERS_TW.length);

    Logger.log(`Done. processed:${processed}, moved:${moved}, appended:${totalAppended}`);
    try { 
      SpreadsheetApp.getUi().alert('Excelデータのインポート（TW）完了。追記行数: ' + totalAppended); 
    } catch (_) {}
  } catch (e) {
    Logger.log('ERROR: ' + e.message + '\n' + (e.stack || ''));
    throw e;
  }

  return totalAppended;  // ✅ ← try-catchの外・関数の最後に置く！
}

/** ===== 後処理：Order ID重複を薄赤、E列(日付=Order Creation Date)基準で降順、フィルタ作成 =====
 *  先頭に「追加日」「ファイル名」を付けているため、Order Creation Date は列7です。
 */
function postProcess_TW_(sheet, lastCol) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const startRow = 2;
  const numRows  = lastRow - 1;

  // D列（Order ID）は 先頭2列を足すと「列4」→重複を薄赤
  const orderIdRange = sheet.getRange(startRow, 4, numRows, 1);
  const vals = orderIdRange.getValues().map(r => String(r[0] || '').trim());
  const count = {};
  vals.forEach(v => { if (v) count[v] = (count[v] || 0) + 1; });

  orderIdRange.setBackground(null);
  orderIdRange.setBackgrounds(vals.map(v => [(v && count[v] > 1) ? '#f4cccc' : '']));

  // フィルタ再作成＋「Order Creation Date」（列7）降順
  const f = sheet.getFilter(); if (f) f.remove();
  sheet.getRange(startRow, 1, numRows, lastCol).sort({ column: 7, ascending: false });
  sheet.getRange(1, 1, lastRow, lastCol).createFilter();

  // 列幅ざっくり自動調整
  try { sheet.autoResizeColumns(1, lastCol); } catch (_) {}

  // ★ "ERROR" セルを赤塗り
  highlightErrorCells_(sheet);
}

/* ===== 取込先ヘッダー作成/整備（共通） ===== */
function ensureTargetHeader_(sheet, expectHeaders) {
  const header = ['追加日', 'ファイル名'].concat(expectHeaders);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  if (lastRow === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, header.length);
    return;
  }
  const exist = sheet.getRange(1, 1, 1, Math.max(lastCol, header.length)).getValues()[0];
  const isEmpty = exist.every(v => String(v || '').trim() === '');
  if (isEmpty) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, header.length);
  } else if (lastCol < header.length) {
    sheet.getRange(1, lastCol + 1, 1, header.length - lastCol)
         .setValues([header.slice(lastCol)]);
    sheet.setFrozenRows(1);
  }
}

/* ===== 変換・削除（Drive API v2／高度なGoogleサービス） ===== */
function convertExcelToSheet_(fileId, title) {
  const blob = DriveApp.getFileById(fileId)
    .getBlob()
    .setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  const resource = { title: title, mimeType: MimeType.GOOGLE_SHEETS };
  const r = Drive.Files.insert(resource, blob, { convert: true });
  return r.id;
}
function removeFileById_(fileId) {
  try { Drive.Files.remove(fileId); }
  catch (_) { try { DriveApp.getFileById(fileId).setTrashed(true); } catch (_) {} }
}

/* ===== 正規化・別名吸収・ユーティリティ（TW） ===== */
function normalizeHeader_(h) {
  let s = String(h || '');
  s = s.replace(/\u00A0/g, ' ')
       .replace(/[\u2010-\u2015]/g, '-')
       .toLowerCase().trim();

  // ゆらぎを潰す（空白・記号の削り／括弧内表記統一）
  s = s
    .replace(/\s*\(\s*incl\.\s*gst\s*\)/g, '(incl.gst)')
    .replace(/\s*\(\s*incl\.\s*sst\s*\)/g, '(incl.sst)')
    .replace(/\s*\(\s*excl\.\s*sst\s*\)/g, '(excl.sst)')
    .replace(/&/g, 'and')
    .replace(/\s+/g, ' ')
    .replace(/[ \t\/:+._()-]+/g, '');
  return s;
}

function headerAliasesTW_() {
  const n = normalizeHeader_;
  const m = {};

  // 代表的な大小文字／スペース／句読点差異
  m[n('Shipping provider')] = [ n('Shipping Provider'), n('Logistics Provider') ];
  m[n('Courier Name')]      = [ n('Courier'), n('Courier name') ];

  // Commission / Service / Transaction Fee 表記ゆらぎ
  m[n('Commission fee')] = [ n('Commission Fee'), n('Commission fee (Incl. GST)'), n('Commission Fee (incl. SST)') ];
  m[n('Service Fee')]    = [ n('Service Fee (incl. GST)'), n('Service fee (Incl. Gst)'), n('Service Fee (Incl. SST)') ];
  m[n('Transaction Fee')] = [ n('Transaction Fee (Incl. GST)'), n('Transaction Fee (Incl. SST)') ];

  // 返品サービス2種（TWは "Failed Delivery" と "sp_income_detail_ors_fee_rr" が来る想定）
  m[n('Overseas Return Service Failed Delivery')] = [
    n('Logistics+: Overseas Return Service-Fail Delivery Scenario'),
    n('Overseas Return Service - Fail Delivery Scenario')
  ];
  m[n('sp_income_detail_ors_fee_rr')] = [
    n('Logistics+: Overseas Return Service-Return Refund Scenario'),
    n('Overseas Return Service - Return Refund Scenario'),
    n('Overseas Return Service Return Refund')
  ];

  // 通貨表記差異
  m[n('Total Released Amount (NT$)')] = [
    n('Total Released Amount (TWD)'),
    n('Total Released Amount')
  ];

  // Buyer Payment Method Details の表記ゆれが来た場合に備え（TWヘッダには無いが保険）
  m[n('Buyer Payment Method')] = [ n('Buyer Payment Method Details (if applicable)') ];

  return m;
}

function isAllBlank_(arr) {
  if (!arr || !arr.length) return true;
  for (let v of arr) {
    if (v === 'ERROR') return false;
    if (v === 0) return false;
    if (v !== '' && v != null) {
      if (typeof v === 'string') { if (v.trim() !== '') return false; }
      else { return false; }
    }
  }
  return true;
}

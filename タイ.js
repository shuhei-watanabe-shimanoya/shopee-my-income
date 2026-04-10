/***** Shopee TH Income → 「タイ」に追記（APは空列、AQ〜AUを出力） *****/
const CONFIG_TH = {
  FROM_FOLDER_ID: '1ODvoSb5o7zranRgB1Rrlf5H8bOOklbAr', // 【取込】前（TH）
  TO_FOLDER_ID:   '1LnJRUqWvxLqK7PwNDdUqt5f69jOqLqd1', // 【取込】完了（TH）
  OUTPUT_SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  OUTPUT_SHEET_NAME: 'タイ',
  HEADER_ROW_INDEX_1BASED: 6,
  DATA_START_ROW_1BASED: 7,
  TIMEZONE: 'Asia/Tokyo'
};

/** 先頭2列（追加日, ファイル名）は出力側で付与する。以降はご指定の新ヘッダー順に完全一致させる。 */
const EXPECT_HEADERS_TH = [
  'Sequence No.','Order ID','refund id','Username (Buyer)','Order Creation Date',
  'Buyer Payment Method','Hot Listing','Buyer Payment Method Details_1(if applicable)',
  'Payment Details / Installment Plan','Transaction Fee Rate (%)','Payout Completed Date',
  'Original product price','Your Seller product promotion','Refund Amount',
  'Rebate Provided by Shopee','Voucher Sponsored by Seller','Coin Cashback Sponsored by Seller',
  'Shipping Fee Paid by Buyer','Shipping Rebate From Shopee','Actual Shipping Fee',
  'Reverse Shipping Fee','Return to Sender Shipping Fee','AMS Commission Fee','Commission fee',
  'Logistics+: Overseas Return Service Fee','Logistics+: Overseas Return Service-Fail Delivery Scenario',
  'Logistics+: Overseas Return Service-Return Refund Scenario','Service Fee','Platform Infrastructure Fee',
  'Transaction Fee','Value-Added Tax (VAT)','Buyer Paid Installation Fee','Actual Installation Fee',
  'Trade-in Bonus by Seller','Total Released Amount (฿)','Voucher Code From Seller','Lost Compensation',
  'Estimated Order Weight','Shipping Fee Promotion by Seller','Shipping provider','Courier Name',
  /* ← AP（空列／空見出し） */ '',
  // AQ〜AU
  'Cash refund to buyer amount',
  'Pro-rated coin offset for return refund Items',
  'Pro-rated Shopee voucher offset for returned items',
  'Pro-rated Bank Payment Channel Promotion  for return refund Items',
  'Pro-rated Shopee Payment Channel Promotion  for return refund Items'
];

/** エントリポイント */
function importShopeeIncomeTH() {
    let processed = 0, moved = 0, totalAppended = 0; // ← ここで宣言

  try {
    const outSS = SpreadsheetApp.openById(CONFIG_TH.OUTPUT_SPREADSHEET_ID);
    const sheet = outSS.getSheetByName(CONFIG_TH.OUTPUT_SHEET_NAME);
    if (!sheet) throw new Error('出力シート「' + CONFIG_TH.OUTPUT_SHEET_NAME + '」が見つかりません。');

    ensureTargetHeader_(sheet, EXPECT_HEADERS_TH);

    const fromFolder = DriveApp.getFolderById(CONFIG_TH.FROM_FOLDER_ID);
    const toFolder   = DriveApp.getFolderById(CONFIG_TH.TO_FOLDER_ID);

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

        const hdr0   = CONFIG_TH.HEADER_ROW_INDEX_1BASED - 1;
        const start0 = CONFIG_TH.DATA_START_ROW_1BASED  - 1;

        if (data.length <= hdr0 || data.length <= start0) {
          Logger.log(`No rows to import: ${name}`);
        } else {
          // 入力ヘッダーの正規化＆インデックス
          const inHeaderNorm = data[hdr0].map(h => normalizeHeader_(h));
          const idxMap = {};
          inHeaderNorm.forEach((h, i) => { if (h && idxMap[h] == null) idxMap[h] = i; });

          // 別名マップ
          const alias = headerAliasesTH_();

          // 期待ヘッダー → 入力列インデックス解決
          const resolvedIdx = EXPECT_HEADERS_TH.map(exp => {
            if (String(exp).trim() === '') return null; // AP空列
            const key = normalizeHeader_(exp);
            if (idxMap[key] != null) return idxMap[key];
            const alts = alias[key] || [];
            for (let a of alts) if (idxMap[a] != null) return idxMap[a];
            return -1; // 見つからない
          });

          const today = Utilities.formatDate(new Date(), CONFIG_TH.TIMEZONE, 'yyyy/MM/dd');
          const outRows = [];
          let missingAny = false;

          for (let r = start0; r < data.length; r++) {
            const src = data[r];
            if (isAllBlank_(src)) continue;

            const mapped = resolvedIdx.map(idx => {
              if (idx === null) return '';              // APは必ず空で出力
              if (idx === -1) { missingAny = true; return 'ERROR'; }
              return src[idx];
            });

            if (isAllBlank_(mapped)) continue;
            outRows.push([today, baseName].concat(mapped));
          }

          if (outRows.length) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, outRows.length, 2 + EXPECT_HEADERS_TH.length).setValues(outRows);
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

    if (totalAppended > 0) postProcess_TH_(sheet, 2 + EXPECT_HEADERS_TH.length);

    Logger.log(`Done. processed:${processed}, moved:${moved}, appended:${totalAppended}`);
    try { 
      SpreadsheetApp.getUi().alert('Excelデータのインポート（TH）完了。追記行数: ' + totalAppended); 
    } catch (_) {}
  } catch (e) {
    Logger.log('ERROR: ' + e.message + '\n' + (e.stack || ''));
    throw e;
  }

  return totalAppended;  // ✅ ← これを try-catch の「外」に配置！
}



/** ===== 後処理：Order ID重複を薄赤、G列(日付)降順、フィルタ作成 ===== */
function postProcess_TH_(sheet, lastCol) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const startRow = 2;
  const numRows  = lastRow - 1;

  // D列（Order ID）重複を薄赤
  const orderIdRange = sheet.getRange(startRow, 4, numRows, 1);
  const vals = orderIdRange.getValues().map(r => String(r[0] || '').trim());
  const count = {};
  vals.forEach(v => { if (v) count[v] = (count[v] || 0) + 1; });

  orderIdRange.setBackground(null);
  orderIdRange.setBackgrounds(vals.map(v => [(v && count[v] > 1) ? '#f4cccc' : '']));

  // フィルタ再作成＋G列（Order Creation Date）降順
  const f = sheet.getFilter(); if (f) f.remove();
  sheet.getRange(startRow, 1, numRows, lastCol).sort({ column: 7, ascending: false });
  sheet.getRange(1, 1, lastRow, lastCol).createFilter();

  // 列幅ざっくり自動調整
  try { sheet.autoResizeColumns(1, lastCol); } catch (_) {}

  // ★ "ERROR" セルを赤塗り
  highlightErrorCells_(sheet);
}

/* ===== 取込先ヘッダー作成/整備 ===== */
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

/* ===== 正規化・別名吸収・ユーティリティ ===== */
function normalizeHeader_(h) {
  let s = String(h || '');
  // NBSP/ダッシュ/記号の揺れ → 正規化
  s = s.replace(/\u00A0/g, ' ')
       .replace(/[\u2010-\u2015]/g, '-')
       .toLowerCase().trim();

  // 代表的な表記揺れを潰す（空白・記号類を除去し気味にする）
  s = s
    .replace(/\s*\(\s*incl\.\s*gst\s*\)/g, '(incl.gst)')
    .replace(/&/g, 'and')
    .replace(/\s+/g, ' ')
    .replace(/[ \t\/:+._()-]+/g, '');

  return s;
}

function headerAliasesTH_() {
  const n = normalizeHeader_;
  const m = {};

  // 代表的な揺れ（大文字小文字／スペース／句読点違いなど）
  m[n('Shipping provider')] = [ n('Shipping Provider'), n('Logistics Provider') ];
  m[n('Courier Name')]      = [ n('Courier'), n('Courier name') ];

  // Return to Sender/Seller の混在に対応
  m[n('Return to Sender Shipping Fee')] = [ n('Return to Seller Shipping Fee') ];

  // Commission / Service / Transaction の (Incl. GST) 有無ゆらぎ
  m[n('Commission fee')] = [ n('Commission fee (Incl. GST)'), n('Commission fee (Incl. Gst)'), n('Commission Fee') ];
  m[n('Service Fee')]    = [ n('Service Fee (incl. GST)'), n('Service fee (Incl. Gst)'), n('Service fee') ];
  m[n('Transaction Fee')] = [ n('Transaction Fee (Incl. GST)'), n('Transaction Fee (Incl. Gst)') ];

  // VAT/GSTのゆらぎ
  m[n('Value-Added Tax (VAT)')] = [
    n('Value-Added Tax'), n('VAT'),
    n('Goods & Services Tax'), n('Product Goods & Services Tax'), n('Shipping Goods & Services Tax')
  ];

  // Buyer Payment Method Details の表記ゆれ
  m[n('Buyer Payment Method Details_1(if applicable)')] = [
    n('Buyer Payment Method Details_1 (if applicable)'),
    n('Buyer Payment Method Details (if applicable)')
  ];

  // Logistics+ 接頭の半角/スペースゆらぎ
  m[n('Logistics+: Overseas Return Service Fee')] = [
    n('Logistics+ Overseas Return Service Fee'),
    n('Overseas Return Service Fee')
  ];
  m[n('Logistics+: Overseas Return Service-Fail Delivery Scenario')] = [
    n('Logistics+ Overseas Return Service - Fail Delivery Scenario'),
    n('Overseas Return Service - Fail Delivery Scenario')
  ];
  m[n('Logistics+: Overseas Return Service-Return Refund Scenario')] = [
    n('Logistics+ Overseas Return Service - Return Refund Scenario'),
    n('Overseas Return Service - Return Refund Scenario')
  ];

  // 返金関連の表記ゆれ
  m[n('Cash refund to buyer amount')] = [ n('Cash refund to buyer'), n('Cash Refund Amount to Buyer') ];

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



// test update
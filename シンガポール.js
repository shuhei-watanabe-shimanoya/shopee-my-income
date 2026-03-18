/***** Shopee SG Income → シンガポールシートに追記（AP=空見出し、AQ〜AUも出力） *****/
const CONFIG_SG = {
  FROM_FOLDER_ID: '15sWxkitBSNJVzDWZK1OphleLD3Rca0mB', // 【取込】前
  TO_FOLDER_ID:   '171ifEN4wFAoS6bSeYiwztSVTXF2v0lv_', // 【取込】済
  OUTPUT_SPREADSHEET_ID: '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU',
  OUTPUT_SHEET_NAME: 'シンガポール',
  HEADER_ROW_INDEX_1BASED: 6, // Excelのヘッダー行（1始まり）
  DATA_START_ROW_1BASED: 7,   // Excelのデータ開始行（1始まり）
  TIMEZONE: 'Asia/Tokyo'
};

/** C:AU（APは空見出し） */
const EXPECT_HEADERS_SG = [
  'Sequence No.','Order ID','refund id','Username (Buyer)','Order Creation Date',
  'Buyer Payment Method','Buyer Payment Method Details_1(if applicable)','Payment Details / Installment Plan',
  'Transaction Fee Rate (%)','Payout Completed Date','Original product price','Your Seller product promotion',
  'Refund Amount','Rebate Provided by Shopee','Voucher Sponsored by Seller','Coin Cashback Sponsored by Seller',
  'Shipping Fee Paid by Buyer','Shipping Rebate From Shopee','Actual Shipping Fee','Reverse Shipping Fee',
  'Return to Seller Shipping Fee','Shipping Fee Saver Program Savings','AMS Commission Fee',
  'Commission fee (Incl. GST)','Logistics+: Overseas Return Service Fee',
  'Logistics+: Overseas Return Service-Fail Delivery Scenario',
  'Logistics+: Overseas Return Service-Return Refund Scenario',
  'Service Fee (incl. GST)','Shipping Fee Saver Program Fee','Transaction Fee (Incl. Gst)',
  'Product Goods & Services Tax','Shipping Goods & Services Tax','Total Released Amount (S$)',
  'Voucher Code From Seller','Lost Compensation','Estimated Order Weight','Amount Paid By Buyer',
  'Shipping Fee Promotion by Seller','Shipping Provider','Courier Name',
  /* ← AP列（空見出し） */ '',
  'Cash refund to buyer amount',
  'Pro-rated coin offset for return refund Items',
  'Pro-rated Shopee voucher offset for returned items',
  'Pro-rated Bank Payment Channel Promotion for return refund Items',
  'Pro-rated Shopee Payment Channel Promotion for return refund Items'
];

/** エントリポイント */
function importShopeeIncomeSG() {
    let processed = 0, moved = 0, totalAppended = 0; // ← ここで宣言
  try {
    const fromFolder = DriveApp.getFolderById(CONFIG_SG.FROM_FOLDER_ID);
    const toFolder   = DriveApp.getFolderById(CONFIG_SG.TO_FOLDER_ID);
    const sheet = SpreadsheetApp
      .openById(CONFIG_SG.OUTPUT_SPREADSHEET_ID)
      .getSheetByName(CONFIG_SG.OUTPUT_SHEET_NAME);
    if (!sheet) throw new Error('出力シート（シンガポール）が見つかりません。');

    // 取込先のヘッダーを整備（未設定なら1行目に作成）
    ensureTargetHeader_(sheet, EXPECT_HEADERS_SG);

    const files = fromFolder.getFiles();
    let processed = 0, moved = 0, totalAppended = 0;

    while (files.hasNext()) {
      const file = files.next();
      const name = file.getName();
      if (name.startsWith('~$') || !/\.xlsx$/i.test(name)) {
        Logger.log(`Skip: ${name}`);
        continue;
      }

      const baseName = name.replace(/\.xlsx$/i, '');
      Logger.log(`Processing: ${name}`);

      const tempId = convertExcelToSheet_(file.getId(), `TMP_${name}`);
      let appended = 0;

      try {
        const tmpSS = SpreadsheetApp.openById(tempId);
        const ws = tmpSS.getSheets()[0];
        const data = ws.getDataRange().getValues();

        const hdr0   = CONFIG_SG.HEADER_ROW_INDEX_1BASED - 1;
        const start0 = CONFIG_SG.DATA_START_ROW_1BASED - 1;

        if (data.length <= hdr0 || data.length <= start0) {
          Logger.log(`No rows to import: ${name}`);
        } else {
          // 入力ヘッダーの正規化とインデックス化
          const inHeaderNorm = data[hdr0].map(h => normalizeHeader_(h));
          const idxMap = {};
          inHeaderNorm.forEach((h, i) => { if (h && idxMap[h] == null) idxMap[h] = i; });

          // 別名マップ
          const aliasMap = (typeof headerAliases_ === 'function') ? headerAliases_() : {};

          // 期待ヘッダー → 入力列インデックスを解決
          const resolvedIdx = EXPECT_HEADERS_SG.map(exp => {
            // 空見出し（AP列）：常に null → 空文字出力
            if (String(exp).trim() === '') return null;
            const key = normalizeHeader_(exp);
            if (idxMap[key] != null) return idxMap[key];
            const alts = aliasMap[key] || [];
            for (let a of alts) {
              if (idxMap[a] != null) return idxMap[a];
            }
            return -1; // 見つからない
          });

          const today = Utilities.formatDate(new Date(), CONFIG_SG.TIMEZONE, 'yyyy/MM/dd');
          const outRows = [];
          let missingAny = false;

          for (let r = start0; r < data.length; r++) {
            const src = data[r];
            // 完全空行はスキップ（Excel側で末尾に残骸が出がち）
            if (isAllBlank_(src)) continue;

            const mapped = resolvedIdx.map(idx => {
              if (idx === null) return '';      // 空見出し
              if (idx === -1) {                 // 欠落
                missingAny = true;
                return 'ERROR';
              }
              return src[idx];
            });

            if (isAllBlank_(mapped)) continue;
            outRows.push([today, baseName].concat(mapped));
          }

          if (outRows.length) {
            const startRow = sheet.getLastRow() + 1;
            sheet.getRange(startRow, 1, outRows.length, 2 + EXPECT_HEADERS_SG.length).setValues(outRows);
            appended = outRows.length;
            totalAppended += appended;
            if (missingAny) Logger.log(`WARNING: Missing headers detected in ${name}.（一部列が見つかりませんでした）`);
          } else {
            Logger.log(`No append rows in ${name}`);
          }
        }
      } catch (inner) {
        Logger.log('Inner ERROR: ' + inner.message + '\n' + (inner.stack || ''));
        throw inner;
      } finally {
        // 一時ファイルを削除
        removeFileById_(tempId);
      }

      // 1行以上取り込めたファイルのみ「取込済」へ移動
      if (appended > 0) {
        file.moveTo(toFolder);
        moved++;
      }
      processed++;
    }

    if (totalAppended > 0) {
      postProcess_(sheet, 2 + EXPECT_HEADERS_SG.length);
    }

    Logger.log(`Done. processed:${processed}, moved:${moved}, appended:${totalAppended}`);
    try {
      SpreadsheetApp.getUi().alert('Excelデータのインポート（SG）完了。追記行数: ' + totalAppended);
    } catch (_) {}
  } catch (e) {
    Logger.log('ERROR: ' + e.message + '\n' + (e.stack || ''));
    throw e;
  }

  return totalAppended;  // ✅ ← try-catch の外・関数の最後に追加
}

/** ▼▼ ユーティリティ群 ▼▼ */

/** 取込先シートのヘッダーを整備（なければ作成） */
function ensureTargetHeader_(sheet, expectHeaders) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  // 先頭行が空（または不足）なら上書きで見出し作成
  const header = ['追加日', 'ファイル名'].concat(expectHeaders);
  if (lastRow === 0) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, header.length);
    return;
  }

  // 既存ヘッダの長さが不足していたら補完
  const exist = sheet.getRange(1, 1, 1, Math.max(lastCol, header.length)).getValues()[0];
  const needRewrite = exist.filter(v => String(v || '').trim() !== '').length === 0;
  if (needRewrite) {
    sheet.getRange(1, 1, 1, header.length).setValues([header]);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, header.length);
  } else if (lastCol < header.length) {
    // 右側に不足分だけタイトルを書き足す
    sheet.getRange(1, lastCol + 1, 1, header.length - lastCol)
         .setValues([header.slice(lastCol)]);
    sheet.setFrozenRows(1);
  }
}

/** Excel(.xlsx) → Googleスプレッドへ変換し、そのファイルIDを返す（要：高度なDrive API有効化） */
function convertExcelToSheet_(xlsxFileId, newTitle) {
  // Drive.Files.copy を用いてMIME変換
  const resource = { title: newTitle, mimeType: 'application/vnd.google-apps.spreadsheet' };
  const converted = Drive.Files.copy(resource, xlsxFileId);
  return converted.id;
}

/** 一時ファイル削除（存在しなければ無視） */
function removeFileById_(fileId) {
  if (!fileId) return;
  try {
    Drive.Files.remove(fileId);
  } catch (e) {
    // 既に削除・権限なし等は無視
    Logger.log('removeFileById_ warn: ' + e.message);
  }
}

/** 見出し正規化：小文字化・空白正規化・全角半角のゆらぎをある程度吸収 */
function normalizeHeader_(v) {
  if (v == null) return '';
  let s = String(v).trim();

  // 全角→半角（英数・記号の基本変換）
  s = s.replace(/[！-～]/g, function(ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); });

  // スペース/連続空白統一、ハイフン前後の空白調整
  s = s.replace(/\s+/g, ' ')
       .replace(/\s*-\s*/g, '-')
       .replace(/\s*_\s*/g, '_')
       .replace(/\s*\(\s*/g, ' (')
       .replace(/\s*\)\s*/g, ') ')
       .replace(/\s+/g, ' ')
       .trim();

  return s.toLowerCase();
}

/** 全要素が空（空文字・null・undefined）判定 */
function isAllBlank_(arr) {
  if (!arr || !arr.length) return true;
  for (let i = 0; i < arr.length; i++) {
    const v = arr[i];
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

/** 追記後の後処理（列幅調整・フィルタ/ソート・表示形式・ERROR赤塗り） */
function postProcess_(sheet, totalCols) {
  try {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      // データなし（ヘッダのみ）
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, totalCols);
      return;
    }

    const startRow = 2;
    const numRows  = lastRow - 1;

    // 1) ヘッダ固定
    sheet.setFrozenRows(1);

    // 2) 表示形式：A列(追加日)と D列(Order ID) を文字列に固定
    //    ※ A列は yyyy/MM/dd の文字列を維持、D列は E+表記回避
    sheet.getRange(startRow, 1, numRows, 1).setNumberFormat('@'); // A列=追加日
    sheet.getRange(startRow, 4, numRows, 1).setNumberFormat('@'); // D列=Order ID

    // 3) 既存フィルタがあれば削除 → 再作成
    const f = sheet.getFilter(); if (f) f.remove();

    // 4) G列（Order Creation Date=列7）で降順ソート
    sheet.getRange(startRow, 1, numRows, totalCols).sort({ column: 7, ascending: false });

    // 5) フィルタ作成
    sheet.getRange(1, 1, lastRow, totalCols).createFilter();

    // 6) 列幅自動調整
    sheet.autoResizeColumns(1, totalCols);

    // 7) "ERROR" セルを赤塗り（共通ユーティリティ）
    if (typeof highlightErrorCells_ === 'function') {
      highlightErrorCells_(sheet);
    }
  } catch (e) {
    Logger.log('postProcess_ warn: ' + e.message);
  }
}

/** Shopee SGの列名ゆらぎを吸収するための別名マップ */
function headerAliases_() {
  const a = (s) => normalizeHeader_(s);
  return {
    [a('Commission fee (Incl. GST)')]: [
      a('Commission fee'),
      a('Commission Fee (incl. GST)'),
      a('Commission Fee (GST Included)'),
    ],
    [a('Service Fee (incl. GST)')]: [
      a('Service Fee'),
      a('Service fee (Incl. GST)'),
      a('Service Fee (GST Included)'),
    ],
    [a('Transaction Fee (Incl. Gst)')]: [
      a('Transaction Fee'),
      a('Transaction Fee (Incl. GST)'),
      a('Transaction fee incl. GST'),
    ],
    [a('Product Goods & Services Tax')]: [
      a('Product GST'),
      a('Product Goods and Services Tax'),
    ],
    [a('Shipping Goods & Services Tax')]: [
      a('Shipping GST'),
      a('Shipping Goods and Services Tax'),
    ],
    [a('Total Released Amount (S$)')]: [
      a('Total Released Amount'),
      a('Total Released Amount (SGD)'),
    ],
    [a('Voucher Code From Seller')]: [
      a('Voucher Code from Seller'),
      a('Seller Voucher Code'),
    ],
    [a('Logistics+: Overseas Return Service Fee')]: [
      a('Logistics+ Overseas Return Service Fee'),
      a('Overseas Return Service Fee'),
    ],
    [a('Logistics+: Overseas Return Service-Fail Delivery Scenario')]: [
      a('Logistics+ Overseas Return Service - Fail Delivery Scenario'),
      a('Overseas Return Service - Fail Delivery Scenario'),
    ],
    [a('Logistics+: Overseas Return Service-Return Refund Scenario')]: [
      a('Logistics+ Overseas Return Service - Return Refund Scenario'),
      a('Overseas Return Service - Return Refund Scenario'),
    ],
    [a('Buyer Payment Method Details_1(if applicable)')]: [
      a('Buyer Payment Method Details (if applicable)'),
      a('Buyer Payment Method Details_1 (if applicable)'),
    ],
    [a('Amount Paid By Buyer')]: [
      a('Buyer Paid Amount'),
      a('Amount paid by buyer'),
    ],
    [a('Shipping Provider')]: [
      a('Shipping provider'),
      a('Logistics Provider'),
    ],
    [a('Courier Name')]: [
      a('Courier'),
      a('Courier name'),
    ],
    [a('Cash refund to buyer amount')]: [
      a('Cash refund to buyer'),
      a('Cash Refund Amount to Buyer'),
    ],
    [a('Pro-rated coin offset for return refund Items')]: [
      a('Prorated coin offset for return refund items'),
      a('Pro rated coin offset for return refund items'),
    ],
    [a('Pro-rated Shopee voucher offset for returned items')]: [
      a('Prorated Shopee voucher offset for returned items'),
    ],
    [a('Pro-rated Bank Payment Channel Promotion for return refund Items')]: [
      a('Prorated Bank Payment Channel Promotion for return refund Items'),
      a('Bank Payment Channel Promotion (prorated) for return refund items'),
    ],
    [a('Pro-rated Shopee Payment Channel Promotion for return refund Items')]: [
      a('Prorated Shopee Payment Channel Promotion for return refund Items'),
      a('Shopee Payment Channel Promotion (prorated) for return refund items'),
    ],
  };
}

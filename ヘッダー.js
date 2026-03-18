/***** 全モール一括取込【Adjustment版】（件数表示つき簡潔版） *****/
function importShopeeAdjustmentALL() {
  // 表示名, 関数名 のペアを並べる（すべて return 件数 を返す想定）
  const jobs = [
    ['シンガポール Adjustment', 'importShopeeAdjustmentSG'],
    ['タイ Adjustment',         'importShopeeAdjustmentTH'],
    ['フィリピン Adjustment',   'importShopeeAdjustmentPH'],
    ['マレーシア Adjustment',   'importShopeeAdjustmentMY'],
    ['台湾 Adjustment',         'importShopeeAdjustmentTW'],
  ];

  const results = [];

  for (const [label, fnName] of jobs) {
    let count = 0;
    try {
      const fn = this[fnName];
      if (typeof fn !== 'function') throw new Error('関数が見つかりません');
      count = Number(fn()) || 0;
      results.push(`✅ ${label}：${count}件`);
    } catch (e) {
      results.push(`❌ ${label}：エラー（${e.message}）`);
    }
  }

  const msg = '全モール一括取込（Adjustment）結果\n\n' + results.join('\n');
  try { SpreadsheetApp.getUi().alert(msg); } catch (_) { Logger.log(msg); }
}

/***** メニュー（Adjustment取込を統合） *****/
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Myincome 取込')
    .addItem('シンガポール 取込', 'importShopeeIncomeSG')
    .addItem('タイ 取込',         'importShopeeIncomeTH')
    .addItem('フィリピン 取込',   'importShopeeIncomePH')
    .addItem('マレーシア 取込',   'importShopeeIncomeMY')
    .addItem('台湾 取込',         'importShopeeIncomeTW')
    .addSeparator()
    .addItem('全モール一括取込',  'importShopeeIncomeALL')
    .addSeparator()
    .addItem('シンガポール Adjustment取込', 'importShopeeAdjustmentSG')
    .addItem('タイ Adjustment取込',         'importShopeeAdjustmentTH')
    .addItem('フィリピン Adjustment取込',   'importShopeeAdjustmentPH')
    .addItem('マレーシア Adjustment取込',   'importShopeeAdjustmentMY')
    .addItem('台湾 Adjustment取込',         'importShopeeAdjustmentTW')
    .addSeparator()
    .addItem('全モール Adjustment一括取込', 'importShopeeAdjustmentALL')
    .addToUi();
}

/**
 * ============================================================================
 * 四維系統 (4DMS) 單元測試（歷史數據.js 的 calculateSlope + 核心純函式.js 的四組純函式）
 * ----------------------------------------------------------------------------
 * 使用方式：在 GAS 編輯器選 [run4DMSMetricsUnitTests] 按「執行」，看執行記錄。
 * 只有 invoke4DMSCompute_ 是轉接頭；其餘測試判定與容許誤差不可隨意放寬。
 * Alpha / 波動率：本版不測（Alpha 為單日算式、波動率為試算表原生公式）。
 * ============================================================================
 */

const TEST_4DMS_CONFIG_ = Object.freeze({
  SIMULATED_TRADING_DAYS: 252, // 模擬日報酬筆數
  MIRROR_TOLERANCE: 1e-6,      // 照鏡子 / 零變異容許誤差
  LEVERAGE_TOLERANCE: 0.02     // 2 倍槓桿容許誤差
});

/**
 * 【轉接頭】把模擬的日報酬陣列轉成 calculateSlope 吃的二維陣列（每列 = 一天，
 * 第 0 欄 = 標的報酬、第 1 欄 = 基準報酬），再呼叫正式的 calculateSlope（歷史數據.js）。
 * 價格陣列在此版不使用（正式函式吃的是報酬率欄位）。
 *
 * @return {{beta: number}}
 */
function invoke4DMSCompute_(targetPrices, benchPrices, targetReturns, benchReturns) {
  const n = Math.min(targetReturns.length, benchReturns.length);
  const rawData = [];
  for (let i = 0; i < n; i++) {
    rawData.push([targetReturns[i], benchReturns[i]]);
  }
  return { beta: calculateSlope(rawData, 0, 1) };
}

function run4DMSMetricsUnitTests() {
  const fx = buildSimulatedFixtures_(TEST_4DMS_CONFIG_.SIMULATED_TRADING_DAYS);
  const results = [];

  // 1. 照鏡子
  results.push(runCase_('1. 照鏡子測試 (標的 = 基準)', () => {
    const out = invoke4DMSCompute_(null, null, fx.benchReturns, fx.benchReturns);
    assertBetaFinite_(out);
    const issues = [];
    if (Math.abs(out.beta - 1) > TEST_4DMS_CONFIG_.MIRROR_TOLERANCE) {
      issues.push(`Beta 應為 1.0000，實測 ${fmtNum_(out.beta, 6)}`);
    }
    return { pass: issues.length === 0, summary: `Beta=${fmtNum_(out.beta, 4)}`, detail: issues.join('；') };
  }));

  // 2. 2 倍槓桿防反裝
  results.push(runCase_('2. 2 倍槓桿防反裝測試 (標的 = 2 x 基準)', () => {
    const out = invoke4DMSCompute_(null, null, fx.lev2xReturns, fx.benchReturns);
    assertBetaFinite_(out);
    const issues = [];
    if (Math.abs(out.beta - 0.5) < 0.05) {
      issues.push(`抓到現行犯！Beta=${fmtNum_(out.beta, 4)} ≈ 0.50，高度懷疑 X/Y 軸寫反`);
    } else if (Math.abs(out.beta - 2) > TEST_4DMS_CONFIG_.LEVERAGE_TOLERANCE) {
      issues.push(`Beta 應接近 2.0000，實測 ${fmtNum_(out.beta, 4)}`);
    }
    return { pass: issues.length === 0, summary: `Beta=${fmtNum_(out.beta, 4)}`, detail: issues.join('；') };
  }));

  // 3A. 零變異：標的恆定
  results.push(runCase_('3A. 零變異防呆 (標的報酬恆為 0)', () => {
    const out = invoke4DMSCompute_(null, null, fx.constReturns, fx.benchReturns);
    assertBetaFinite_(out);
    const issues = [];
    if (Math.abs(out.beta) > TEST_4DMS_CONFIG_.MIRROR_TOLERANCE) {
      issues.push(`無波動標的 Beta 應為 0，實測 ${fmtNum_(out.beta, 6)}`);
    }
    return { pass: issues.length === 0, summary: `Beta=${fmtNum_(out.beta, 4)}（無 NaN/Infinity）`, detail: issues.join('；') };
  }));

  // 3B. 零變異：基準恆定（分母為 0）
  results.push(runCase_('3B. 零變異防呆 (基準報酬恆為 0，分母為 0)', () => {
    const out = invoke4DMSCompute_(null, null, fx.benchReturns, fx.constReturns);
    assertBetaFinite_(out);
    const issues = [];
    if (Math.abs(out.beta) > TEST_4DMS_CONFIG_.MIRROR_TOLERANCE) {
      issues.push(`基準變異數為 0 時 Beta 應安全降級為 0，實測 ${fmtNum_(out.beta, 6)}`);
    }
    return { pass: issues.length === 0, summary: `Beta=${fmtNum_(out.beta, 4)}（成功扛住除以 0）`, detail: issues.join('；') };
  }));

  // 4. 拆股保護：塞入 ±50% 以外的異常單日報酬，應被略過
  results.push(runCase_('4. 拆股保護測試 (異常單日報酬須被略過)', () => {
    const issues = [];
    const summaries = [];

    // 4a. 標的出現假暴跌 -90%（例如拆分日），其餘為 2 倍基準；略過後 Beta 仍應 ≈ 2
    const tgt = fx.lev2xReturns.slice();
    tgt[100] = -0.9;
    const outA = invoke4DMSCompute_(null, null, tgt, fx.benchReturns);
    assertBetaFinite_(outA);
    summaries.push(`標的異常 Beta=${fmtNum_(outA.beta, 4)}`);
    if (Math.abs(outA.beta - 2) > TEST_4DMS_CONFIG_.LEVERAGE_TOLERANCE) {
      issues.push(`標的塞入 -90% 後 Beta 應仍接近 2.0000，實測 ${fmtNum_(outA.beta, 4)}（保護失效，被異常值拉歪）`);
    }

    // 4b. 基準出現異常 +80%（資料錯誤）；略過後 Beta 仍應 ≈ 1
    const bench = fx.benchReturns.slice();
    bench[150] = 0.8;
    const outB = invoke4DMSCompute_(null, null, fx.benchReturns, bench);
    assertBetaFinite_(outB);
    summaries.push(`基準異常 Beta=${fmtNum_(outB.beta, 4)}`);
    if (Math.abs(outB.beta - 1) > TEST_4DMS_CONFIG_.MIRROR_TOLERANCE) {
      issues.push(`基準塞入 +80% 後 Beta 應仍為 1.0000，實測 ${fmtNum_(outB.beta, 6)}（保護失效）`);
    }

    return { pass: issues.length === 0, summary: summaries.join('，'), detail: issues.join('；') };
  }));

  // ========================================================================
  // 以下為「核心純函式.js」的測試（回撤／月結／買賣／質押）
  // ========================================================================

  // 5. 回撤與累積獲利
  results.push(runCase_('5. 回撤與累積獲利 (computeDrawdownSnapshot_)', () => {
    const issues = [];
    const hist = (d, total, net, cum) => [d, total, net, 0, 0, 0, cum, 0, 0, 0, 0, 0];

    // 5a. 一路上漲：回撤為 0，累積獲利 = 上一筆累積 + 今日獲利
    let o = computeDrawdownSnapshot_(
      [hist('2026/11/01', 100, 50, 10), hist('2026/11/02', 110, 60, 20)],
      '2026/11/03', 120, 70, 5);
    if (!nearly_(o.marketDD, 0) || !nearly_(o.netDD, 0)) issues.push(`5a 一路上漲回撤應為 0，實測 ${fmtNum_(o.marketDD, 6)}/${fmtNum_(o.netDD, 6)}`);
    if (o.curMaxMarket !== 120 || o.curMaxNet !== 70) issues.push(`5a 高點應為 120/70，實測 ${o.curMaxMarket}/${o.curMaxNet}`);
    if (!nearly_(o.cumProfit, 25)) issues.push(`5a 累積獲利應為 25，實測 ${o.cumProfit}`);

    // 5b. 先漲後跌：回撤 = (現值 − 高點) ÷ 高點
    o = computeDrawdownSnapshot_(
      [hist('2026/11/01', 100, 50, 10), hist('2026/11/02', 200, 100, 30), hist('2026/11/03', 180, 90, 20)],
      '2026/11/04', 150, 80, -10);
    if (!nearly_(o.marketDD, -0.25)) issues.push(`5b 市值回撤應為 -0.25，實測 ${fmtNum_(o.marketDD, 6)}`);
    if (!nearly_(o.netDD, -0.2)) issues.push(`5b 淨值回撤應為 -0.20，實測 ${fmtNum_(o.netDD, 6)}`);
    if (!nearly_(o.cumProfit, 10)) issues.push(`5b 累積獲利應為 10（20 + -10），實測 ${o.cumProfit}`);

    // 5c. 今天已有一列（同日重跑）：今天那列不可計入歷史高點，累積獲利取「前一天」
    o = computeDrawdownSnapshot_(
      [hist('2026/11/01', 100, 50, 10), hist('2026/11/02', 110, 60, 20), hist('2026/11/03', 9999, 9999, 999)],
      '2026/11/03', 120, 70, 5);
    if (o.curMaxMarket !== 120 || o.curMaxNet !== 70) issues.push(`5c 今天舊列不應計入高點，實測 ${o.curMaxMarket}/${o.curMaxNet}`);
    if (!nearly_(o.cumProfit, 25)) issues.push(`5c 同日重跑累積獲利應為 25，實測 ${o.cumProfit}`);

    // 5d. 歷史為空
    o = computeDrawdownSnapshot_([], '2026/11/03', 100, 50, 7);
    if (!nearly_(o.cumProfit, 7) || !nearly_(o.marketDD, 0)) issues.push(`5d 空歷史應為累積=今日獲利、回撤 0，實測 ${o.cumProfit}/${o.marketDD}`);

    // 5e. 高點為 0、淨資產為負：不可出現 NaN / Infinity
    o = computeDrawdownSnapshot_([], '2026/11/03', 0, -5, 0);
    ['curMaxMarket', 'curMaxNet', 'marketDD', 'netDD', 'cumProfit'].forEach(k => {
      if (!Number.isFinite(o[k])) issues.push(`5e 欄位 ${k} 出現非有限數值：${o[k]}`);
    });

    // 5f. 破折號日期 "2026-11-03" 要能認出是今天（只驗高點不計入；累積獲利的日期寫法疑點見回報，不在此鎖定）
    o = computeDrawdownSnapshot_(
      [hist('2026-11-02', 110, 60, 20), hist('2026-11-03', 9999, 9999, 999)],
      '2026/11/03', 120, 70, 5);
    if (o.curMaxMarket !== 120 || o.curMaxNet !== 70) issues.push(`5f 破折號日期應被視為今天、不計入高點，實測 ${o.curMaxMarket}/${o.curMaxNet}`);

    return { pass: issues.length === 0, summary: '7 組情境', detail: issues.join('；') };
  }));

  // 6. 月結指標
  results.push(runCase_('6. 月結指標 (computeMonthlyMetrics_)', () => {
    const issues = [];
    const row = (d, total, net, mkt) => [d, total, net, 0, 0, 0, 0, mkt];
    const rows = [
      row('2026/10/31', 1000, 500, 0.01),
      row('2026/11/03', 1100, 600, 0.10),
      row('2026/11/28', 1200, 650, -0.10)
    ];

    // 6a. 一般月份
    let m = computeMonthlyMetrics_(rows, 2026, 11);
    if (m.startAsset !== 1000) issues.push(`6a 期初總資產應為 1000，實測 ${m.startAsset}`);
    if (!nearly_(m.netProfit, 150)) issues.push(`6a 淨獲利應為 150，實測 ${m.netProfit}`);
    if (!nearly_(m.monthReturn, 0.15)) issues.push(`6a 月報酬應為 0.15，實測 ${fmtNum_(m.monthReturn, 6)}`);
    if (!nearly_(m.marketReturn, -0.01)) issues.push(`6a 大盤複利 +10% 再 -10% 應為 -0.01，實測 ${fmtNum_(m.marketReturn, 6)}`);
    if (!nearly_(m.alpha, 0.16)) issues.push(`6a Alpha 應為 0.16，實測 ${fmtNum_(m.alpha, 6)}`);

    // 6b. 大盤欄是 "10%" 字串也要同樣結果
    const rowsStr = [
      row('2026/10/31', 1000, 500, '1%'),
      row('2026/11/03', 1100, 600, '10%'),
      row('2026/11/28', 1200, 650, '-10%')
    ];
    m = computeMonthlyMetrics_(rowsStr, 2026, 11);
    if (!nearly_(m.marketReturn, -0.01)) issues.push(`6b 字串百分比大盤報酬應為 -0.01，實測 ${fmtNum_(m.marketReturn, 6)}`);

    // 6c. 沒有上月資料：淨獲利、月報酬皆為 0
    m = computeMonthlyMetrics_([row('2026/11/03', 1100, 600, 0.1)], 2026, 11);
    if (m.netProfit !== 0 || m.monthReturn !== 0) issues.push(`6c 沒有上月資料應為 0，實測 ${m.netProfit}/${m.monthReturn}`);

    // 6d. 該月沒有任何資料：大盤報酬 0、淨獲利 0，不可 NaN
    m = computeMonthlyMetrics_(rows, 2026, 12);
    ['netProfit', 'monthReturn', 'marketReturn', 'alpha'].forEach(k => {
      if (!Number.isFinite(m[k])) issues.push(`6d 欄位 ${k} 非有限數值：${m[k]}`);
    });
    if (m.hasMarketData) issues.push('6d 該月無資料時 hasMarketData 應為 false');

    // 6e. 期初總資產為 0：月報酬安全降級為 0
    m = computeMonthlyMetrics_([row('2026/10/31', 0, 500, 0), row('2026/11/28', 1200, 650, 0)], 2026, 11);
    if (m.monthReturn !== 0) issues.push(`6e 分母為 0 時月報酬應為 0，實測 ${m.monthReturn}`);

    // 6f. 跨年（1 月看上年 12 月底）
    m = computeMonthlyMetrics_([row('2026/12/31', 2000, 1000, 0), row('2027/01/30', 2200, 1200, 0.02)], 2027, 1);
    if (!nearly_(m.netProfit, 200) || !nearly_(m.monthReturn, 0.1)) issues.push(`6f 跨年應為 200/0.10，實測 ${m.netProfit}/${fmtNum_(m.monthReturn, 6)}`);

    return { pass: issues.length === 0, summary: '6 組情境', detail: issues.join('；') };
  }));

  // 7. 現貨買賣
  results.push(runCase_('7. 現貨買賣 (applyStockTrade_)', () => {
    const issues = [];
    const base = { currentQty: 2000, currentCash: 100000, qty: 1000, cashDiff: 50000, hasCashSheet: true };

    let t = applyStockTrade_(Object.assign({}, base, { action: 'BUY' }));
    if (!t.ok || t.newQty !== 3000 || t.newCash !== 50000 || !t.cashChanged) issues.push(`7a 買進應為 3000 股/現金 50000，實測 ${JSON.stringify(t)}`);

    t = applyStockTrade_(Object.assign({}, base, { action: 'SELL' }));
    if (!t.ok || t.newQty !== 1000 || t.newCash !== 150000) issues.push(`7b 賣出應為 1000 股/現金 150000，實測 ${JSON.stringify(t)}`);

    t = applyStockTrade_(Object.assign({}, base, { action: 'SELL', qty: 2001 }));
    if (t.ok || t.newQty !== 2000 || t.newCash !== 100000 || t.cashChanged) issues.push(`7c 賣超過庫存必須拒絕且不動帳，實測 ${JSON.stringify(t)}`);

    [0, -5].forEach(q => {
      t = applyStockTrade_(Object.assign({}, base, { action: 'BUY', qty: q }));
      if (t.ok) issues.push(`7d 股數 ${q} 應被拒絕`);
    });

    t = applyStockTrade_(Object.assign({}, base, { action: 'SELL', qty: 2000 }));
    if (!t.ok || t.newQty !== 0 || !t.clearRow) issues.push(`7e 賣光應 newQty=0 且 clearRow=true，實測 ${JSON.stringify(t)}`);

    t = applyStockTrade_(Object.assign({}, base, { action: 'BUY', cashDiff: 0 }));
    if (t.cashChanged || t.newCash !== 100000) issues.push(`7f 現金變動為 0 不應動現金，實測 ${JSON.stringify(t)}`);

    t = applyStockTrade_(Object.assign({}, base, { action: 'BUY', hasCashSheet: false }));
    if (t.cashChanged || t.newCash !== 100000) issues.push(`7g 沒有資金分頁不應動現金，實測 ${JSON.stringify(t)}`);

    // 7h. 既有行為記錄：買進現金不足時，現金會變負數（目前並未擋下）
    t = applyStockTrade_(Object.assign({}, base, { action: 'BUY', currentCash: 10000 }));
    if (!t.ok || t.newCash !== -40000) issues.push(`7h（既有行為記錄）現金不足時現金應變 -40000，實測 ${JSON.stringify(t)}`);

    return { pass: issues.length === 0, summary: '8 組情境', detail: issues.join('；') };
  }));

  // 8. 質押劃撥
  results.push(runCase_('8. 質押劃撥 (applyPledgeTransfer_)', () => {
    const issues = [];
    const base = { totalQty: 6000, pledgedQty: 4000 };

    let r = applyPledgeTransfer_(Object.assign({}, base, { action: 'LOCK', qty: 2000 }));
    if (!r.ok || r.newPledged !== 6000) issues.push(`8a 質押 2000（剛好等於未質押）應成功，實測 ${JSON.stringify(r)}`);

    r = applyPledgeTransfer_(Object.assign({}, base, { action: 'LOCK', qty: 2001 }));
    if (r.ok || r.newPledged !== 4000) issues.push(`8b 質押超過未質押股數必須拒絕，實測 ${JSON.stringify(r)}`);

    r = applyPledgeTransfer_(Object.assign({}, base, { action: 'UNLOCK', qty: 4000 }));
    if (!r.ok || r.newPledged !== 0) issues.push(`8c 解除全部質押應成功，實測 ${JSON.stringify(r)}`);

    r = applyPledgeTransfer_(Object.assign({}, base, { action: 'UNLOCK', qty: 4001 }));
    if (r.ok || r.newPledged !== 4000) issues.push(`8d 解除超過已質押必須拒絕，實測 ${JSON.stringify(r)}`);

    [0, -1].forEach(q => {
      r = applyPledgeTransfer_(Object.assign({}, base, { action: 'LOCK', qty: q }));
      if (r.ok) issues.push(`8e 股數 ${q} 應被拒絕`);
    });

    // 8f. 資料異常：質押股數大於總庫存時，未質押視為 0，不可再質押
    r = applyPledgeTransfer_({ totalQty: 1000, pledgedQty: 1500, action: 'LOCK', qty: 1 });
    if (r.ok || r.unpledgedQty !== 0) issues.push(`8f 質押大於庫存時未質押應為 0 並拒絕，實測 ${JSON.stringify(r)}`);

    return { pass: issues.length === 0, summary: '6 組情境', detail: issues.join('；') };
  }));

  const passCount = results.filter(r => r.pass).length;
  const totalCount = results.length;
  const allPassed = passCount === totalCount;

  const lines = [
    '============================================================',
    ` 四維系統 (4DMS) 單元測試報告（Beta／回撤／月結／買賣／質押） — 總結：${allPassed ? 'ALL PASS' : 'HAS FAIL'} (${passCount}/${totalCount})`,
    '============================================================'
  ];
  results.forEach(r => {
    lines.push(`${r.pass ? '[PASS]' : '[FAIL]'} ${r.name}`);
    if (r.summary) lines.push(`       輸出：${r.summary}`);
    if (!r.pass && r.detail) lines.push(`       原因：${r.detail}`);
  });
  lines.push('============================================================');
  console.log(lines.join('\n'));

  return { allPassed, passCount, totalCount, results };
}

/** 確定性（每次執行完全一致）的模擬日報酬序列（只用報酬，價格不需要） */
function buildSimulatedFixtures_(days) {
  const n = Math.max(Number(days) || 252, 10);
  const benchReturns = [];
  const lev2xReturns = [];
  const constReturns = [];
  for (let i = 0; i < n; i++) {
    const r = 0.0004 + 0.012 * Math.sin((i + 1) * 0.7) + 0.006 * Math.cos((i + 1) * 1.9);
    benchReturns.push(r);
    lev2xReturns.push(2 * r);
    constReturns.push(0);
  }
  return { benchReturns, lev2xReturns, constReturns };
}

function runCase_(name, fn) {
  try {
    const res = fn();
    return { name, pass: Boolean(res && res.pass), summary: (res && res.summary) || '', detail: (res && res.detail) || '' };
  } catch (err) {
    return { name, pass: false, summary: '執行中斷', detail: `拋出未捕捉例外：${err && err.message ? err.message : String(err)}` };
  }
}

function assertBetaFinite_(out) {
  if (!out || typeof out !== 'object') throw new Error('回傳值不是有效物件');
  if (typeof out.beta !== 'number' || !Number.isFinite(out.beta)) {
    throw new Error(`欄位 [beta] 異常（值為 ${String(out.beta)}），疑似缺乏數值防呆`);
  }
}

function nearly_(a, b) {
  return Math.abs(a - b) <= 1e-9;
}

function fmtNum_(val, digits) {
  return Number.isFinite(val) ? val.toFixed(digits) : String(val);
}

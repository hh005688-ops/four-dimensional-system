/**
 * ============================================================================
 * 四維系統 (4DMS) Beta 專屬單元測試（只測 歷史數據.js 的 calculateSlope）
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

  const passCount = results.filter(r => r.pass).length;
  const totalCount = results.length;
  const allPassed = passCount === totalCount;

  const lines = [
    '============================================================',
    ` 四維系統 (4DMS) Beta 單元測試報告 — 總結：${allPassed ? 'ALL PASS' : 'HAS FAIL'} (${passCount}/${totalCount})`,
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

function fmtNum_(val, digits) {
  return Number.isFinite(val) ? val.toFixed(digits) : String(val);
}

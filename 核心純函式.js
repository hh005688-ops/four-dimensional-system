/**
 * ============================================================================
 * 四維系統 - 核心純函式（不碰 SpreadsheetApp，輸入進去、結果出來，方便單元測試）
 * ----------------------------------------------------------------------------
 * 這些函式是從原本的程式碼「原樣抽出」的，算式與口徑沒有更動：
 *   computeDrawdownSnapshot_  ← 每日紀錄.js / 快照刷新.js 的回撤與累積獲利
 *   computeMonthlyMetrics_    ← 月結紀錄.js 的月報酬／大盤報酬／Alpha
 *   applyStockTrade_          ← 調度交易.js 的現貨買賣（庫存與現金加減）
 *   applyPledgeTransfer_      ← 調度交易.js 的質押劃撥
 * ============================================================================
 */

/**
 * 預設的日期轉字串（yyyy/MM/dd）。GAS 裡呼叫端會傳入依試算表時區的 formatter；
 * 沒傳時（例如 Node 測試）用本地時間。
 */
function defaultFormatDate_(d) {
  var m = d.getMonth() + 1;
  var day = d.getDate();
  return d.getFullYear() + "/" + (m < 10 ? "0" + m : m) + "/" + (day < 10 ? "0" + day : day);
}

/**
 * 歷史高點、回撤與累積獲利。
 *
 * @param {Array<Array>} historyRows 每日紀錄的歷史列（欄位：A日期 B總資產 C淨資產 … G累積獲利），可為空
 * @param {string} todayStr 今天日期字串 yyyy/MM/dd（今天這一列不算進歷史高點與累積獲利）
 * @param {number} totalAsset 今日總資產
 * @param {number} netAsset 今日淨資產
 * @param {number} todayProfit 今日獲利
 * @param {function(Date):string} [formatDate] 日期格式化函式（GAS 傳 Utilities.formatDate 版本）
 * @return {{curMaxMarket:number, curMaxNet:number, marketDD:number, netDD:number, cumProfit:number}}
 */
function computeDrawdownSnapshot_(historyRows, todayStr, totalAsset, netAsset, todayProfit, formatDate) {
  var fmt = (typeof formatDate === 'function') ? formatDate : defaultFormatDate_;
  var rows = historyRows || [];
  var prevCumProfit = 0;
  var maxMarketVal = totalAsset;
  var maxNetVal = netAsset;

  for (var r = 0; r < rows.length; r++) {
    var hDate = rows[r][0];
    var hDateStr = (hDate instanceof Date)
      ? fmt(hDate)
      : String(hDate).replace(/-/g, "/").trim();

    if (hDateStr !== todayStr) {
      var mVal = Number(rows[r][1]) || 0;
      var nVal = Number(rows[r][2]) || 0;
      if (mVal > maxMarketVal) maxMarketVal = mVal;
      if (nVal > maxNetVal) maxNetVal = nVal;

      // 取最後一筆非今日的累積獲利
      if (r === rows.length - 1 || (r === rows.length - 2 && String(rows[rows.length - 1][0]).includes(todayStr))) {
        prevCumProfit = Number(rows[r][6]) || 0;
      }
    }
  }

  var curMaxMarket = Math.max(maxMarketVal, totalAsset);
  var curMaxNet    = Math.max(maxNetVal, netAsset);
  var marketDD     = curMaxMarket > 0 ? (totalAsset - curMaxMarket) / curMaxMarket : 0;
  var netDD        = curMaxNet > 0 ? (netAsset - curMaxNet) / curMaxNet : 0;
  var cumProfit    = prevCumProfit + todayProfit;

  return {
    curMaxMarket: curMaxMarket,
    curMaxNet: curMaxNet,
    marketDD: marketDD,
    netDD: netDD,
    cumProfit: cumProfit
  };
}

/**
 * 月結指標（月報酬、大盤複利報酬、Alpha）。口徑與原 recordMonthlySummary 完全相同：
 *   netProfit   = 月底淨資產 − 上月底淨資產
 *   monthReturn = netProfit ÷ 上月底「總資產」
 *   marketReturn= 當月每日大盤漲跌複利 − 1
 *   alpha       = monthReturn − marketReturn（直接相減，未乘 Beta）
 *
 * @param {Array<Array>} dailyRows 每日紀錄列（A日期 B總資產 C淨資產 … H大盤漲跌；H 可為小數或「1.5%」字串）
 * @param {number} year 西元年
 * @param {number} month 月份 1~12
 * @return {{startAsset:number, prevNetAsset:number, curNetAsset:number, netProfit:number, monthReturn:number, marketReturn:number, alpha:number, hasMarketData:boolean}}
 */
function computeMonthlyMetrics_(dailyRows, year, month) {
  var rows = dailyRows || [];
  var targetMonthIndex = month - 1;

  function parseToDate(val) {
    if (!val) return null;
    if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
    var d = new Date(val);
    return isNaN(d.getTime()) ? null : d;
  }

  var prevMonthLastRecord = null;
  var targetMonthLastRecord = null;
  var marketProduct = 1;
  var hasMarketData = false;

  var startOfCurrentMonth = new Date(year, targetMonthIndex, 1);
  var endOfCurrentMonth = new Date(year, targetMonthIndex + 1, 0, 23, 59, 59);

  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    var rowDate = parseToDate(row[0]);
    if (!rowDate) continue;

    var rowTotalAsset = Number(row[1]) || 0;
    var rowNetAsset = Number(row[2]) || 0;
    var rawMarketGain = row[7];
    var rowMarketReturn = 0;
    if (typeof rawMarketGain === 'number') {
      rowMarketReturn = rawMarketGain;
    } else if (typeof rawMarketGain === 'string') {
      rowMarketReturn = Number(rawMarketGain.replace(/[%,\s]/g, '')) / 100 || 0;
    }

    if (rowDate < startOfCurrentMonth) {
      prevMonthLastRecord = { totalAsset: rowTotalAsset, netAsset: rowNetAsset, date: rowDate };
    }

    if (rowDate >= startOfCurrentMonth && rowDate <= endOfCurrentMonth) {
      targetMonthLastRecord = { totalAsset: rowTotalAsset, netAsset: rowNetAsset, date: rowDate };
      marketProduct *= (1 + rowMarketReturn);
      hasMarketData = true;
    }
  }

  var startAsset = prevMonthLastRecord ? prevMonthLastRecord.totalAsset : 0;
  var prevNetAsset = prevMonthLastRecord ? prevMonthLastRecord.netAsset : 0;
  var curNetAsset = targetMonthLastRecord ? targetMonthLastRecord.netAsset : 0;

  var netProfit = (targetMonthLastRecord && prevMonthLastRecord) ? (curNetAsset - prevNetAsset) : 0;
  var monthReturn = (startAsset > 0) ? (netProfit / startAsset) : 0;
  var marketReturn = hasMarketData ? (marketProduct - 1) : 0;
  var alpha = monthReturn - marketReturn;

  return {
    startAsset: startAsset,
    prevNetAsset: prevNetAsset,
    curNetAsset: curNetAsset,
    netProfit: netProfit,
    monthReturn: monthReturn,
    marketReturn: marketReturn,
    alpha: alpha,
    hasMarketData: hasMarketData
  };
}

/**
 * 現貨買賣：算出新庫存與新交割款（不寫入任何東西）。
 *
 * @param {{currentQty:number, currentCash:number, action:string, qty:number, cashDiff:number, hasCashSheet:boolean}} p
 *   action 為 "BUY" 才是買進，其他一律當賣出（與原行為相同）
 * @return {{ok:boolean, error:string, newQty:number, newCash:number, cashChanged:boolean, clearRow:boolean}}
 */
function applyStockTrade_(p) {
  var qty = Number(p.qty) || 0;
  var cashDiff = Number(p.cashDiff) || 0;
  var currentQty = Number(p.currentQty) || 0;
  var currentCash = Number(p.currentCash) || 0;
  var isBuy = (p.action === "BUY");

  if (qty <= 0) {
    return { ok: false, error: "❌ 變動股數必須大於 0", newQty: currentQty, newCash: currentCash, cashChanged: false, clearRow: false };
  }

  var newQty = isBuy ? (currentQty + qty) : (currentQty - qty);
  if (newQty < 0) {
    return { ok: false, error: "❌ 庫存不足，無法賣出！", newQty: currentQty, newCash: currentCash, cashChanged: false, clearRow: false };
  }

  var cashChanged = false;
  var newCash = currentCash;
  if (cashDiff > 0 && p.hasCashSheet) {
    newCash = isBuy ? (currentCash - cashDiff) : (currentCash + cashDiff);
    cashChanged = true;
  }

  return { ok: true, error: "", newQty: newQty, newCash: newCash, cashChanged: cashChanged, clearRow: (newQty === 0) };
}

/**
 * 質押劃撥：算出新的質押股數（不寫入任何東西）。
 *
 * @param {{totalQty:number, pledgedQty:number, action:string, qty:number}} p
 *   action 為 "LOCK" 才是質押，其他一律當解除質押（與原行為相同）
 * @return {{ok:boolean, error:string, newPledged:number, unpledgedQty:number}}
 */
function applyPledgeTransfer_(p) {
  var qty = Number(p.qty) || 0;
  var totalQty = Number(p.totalQty) || 0;
  var pledgedQty = Number(p.pledgedQty) || 0;
  var unpledgedQty = Math.max(0, totalQty - pledgedQty);

  if (qty <= 0) {
    return { ok: false, error: "❌ 劃撥股數必須大於 0", newPledged: pledgedQty, unpledgedQty: unpledgedQty };
  }

  if (p.action === "LOCK") {
    if (qty > unpledgedQty) {
      return { ok: false, error: "❌ 未質押股數不足！(最多可撥: " + unpledgedQty + " 股)", newPledged: pledgedQty, unpledgedQty: unpledgedQty };
    }
    return { ok: true, error: "", newPledged: pledgedQty + qty, unpledgedQty: unpledgedQty };
  }

  if (qty > pledgedQty) {
    return { ok: false, error: "❌ 質押股數不足！(最多可解: " + pledgedQty + " 股)", newPledged: pledgedQty, unpledgedQty: unpledgedQty };
  }
  return { ok: true, error: "", newPledged: pledgedQty - qty, unpledgedQty: unpledgedQty };
}

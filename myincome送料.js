/***********************************************************
 * Shopee送料反映（重複スキップ＋色分け＋グレー維持）【符号反転対応版】
 * ・T+U を Order ID ごとに集計
 * ・出力時に合計値の符号を反転（-4.06 → 4.06、4.06 → -4.06）
 * ・重複は2行目以降を空欄＆薄赤、M≠Nは濃赤、グレー行は完全スキップ
 ***********************************************************/
function updateSLS_andHighlight_keepGray() {
  // ★IDを正しいものに修正
  const SOURCE_ID = '1eNpenC5gPTRVS1ttkf__pGiL6smZsXJyIbsyQrU4tuU'; // 代入元
  const SOURCE_GID = null; // 左端シートなら null のままでOK

  const destSS = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = destSS.getActiveSheet();
  if (!sheet) throw new Error('代入先のアクティブシートが取得できません。');

  // --- 1) 代入元を OrderID→(T+U) に集計 ---
  let srcSS, srcSheet;
  try {
    srcSS = SpreadsheetApp.openById(SOURCE_ID);
  } catch (e) {
    throw new Error('代入元を openById できません。ID/アクセス権を確認してください: ' + SOURCE_ID);
  }
  srcSheet = SOURCE_GID ? getSheetByGid_(srcSS, Number(SOURCE_GID)) : srcSS.getSheets()[0];
  if (!srcSheet) throw new Error('代入元シートが見つかりません（GID指定を確認）。');

  const srcVals = srcSheet.getDataRange().getValues();
  if (srcVals.length < 2) return;

  const header = srcVals[0].map(v => String(v).trim());
  const colD = findCol_(header, ['Order ID']) || 4;
  const colT = findCol_(header, ['Shipping Rebate From Shopee','Shipping Rebate']) || 20;
  const colU = findCol_(header, ['Actual Shipping Fee']) || 21;

  /** @type {Record<string, number>} */
  const idToSum = {};
  for (let i = 1; i < srcVals.length; i++) {
    const id = String(srcVals[i][colD - 1] ?? '').trim();
    if (!id) continue;
    const t = toNumber_(srcVals[i][colT - 1]);
    const u = toNumber_(srcVals[i][colU - 1]);
    idToSum[id] = (idToSum[id] || 0) + (t + u);
  }

  // --- 2) 代入先：重複スキップ＋色分け（グレーは完全スキップ） ---
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const ROW_START = 2;
  const COL_ORDER_ID = 4;  // D
  const COL_M = 13;        // M
  const COL_N = 14;        // N

  const numRows = lastRow - 1;
  const ids   = sheet.getRange(ROW_START, COL_ORDER_ID, numRows, 1).getValues();
  const mVals = sheet.getRange(ROW_START, COL_M,       numRows, 1).getValues();
  const nVals = sheet.getRange(ROW_START, COL_N,       numRows, 1).getValues();
  const bgA   = sheet.getRange(ROW_START, 1,           numRows, 1).getBackgrounds(); // グレー判定用
  const nBgNow= sheet.getRange(ROW_START, COL_N,       numRows, 1).getBackgrounds(); // N列の現背景

  const writtenIds = new Set();
  const outN  = nVals.map(r => [r[0]]);   // 既存値で初期化
  const outBg = nBgNow.map(r => [r[0]]);  // 既存背景で初期化

  for (let i = 0; i < numRows; i++) {
    const id = String(ids[i][0] ?? '').trim();
    const isGray = isGrayColor_(bgA[i][0]);
    if (!id || isGray) continue; // 値も背景もノータッチ

    if (writtenIds.has(id)) {
      outN[i][0]  = '';            // 重複2行目以降は空欄
      outBg[i][0] = '#ffecec';     // 薄赤
      continue;
    }

    writtenIds.add(id);

    // ★ここで符号反転して出力（合計が 4.06 → -4.06、-4.06 → 4.06）
    const summed = idToSum[id];
    const newVal = (summed == null) ? '' : -summed;

    const mNum = toNumber_(mVals[i][0]);
    const nNum = toNumber_(newVal);

    outN[i][0] = newVal;
    if (newVal === '') {
      outBg[i][0] = '#ffecec';     // 薄赤（未記載）
    } else if (Math.abs(mNum - nNum) > 0.0001) {
      outBg[i][0] = '#ff9999';     // 濃赤（M≠N）
    } // 一致は背景維持
  }

  sheet.getRange(ROW_START, COL_N, numRows, 1).setValues(outN);
  sheet.getRange(ROW_START, COL_N, numRows, 1).setBackgrounds(outBg);
}

/**************** ユーティリティ ****************/
function findCol_(headerRow, candidates) {
  const lower = headerRow.map(h => String(h).toLowerCase());
  for (const name of candidates) {
    const idx = lower.indexOf(String(name).toLowerCase());
    if (idx >= 0) return idx + 1;
  }
  return 0;
}
function toNumber_(v) {
  if (v === '' || v == null) return 0;
  const s = String(v).replace(/[,\s¥$]/g, '');
  const n = Number(s);
  return isNaN(n) ? 0 : n;
}
function getSheetByGid_(ss, gid) {
  return ss.getSheets().find(sh => sh.getSheetId() === gid) || null;
}
function isGrayColor_(hex) {
  if (!hex || !/^#?[0-9A-Fa-f]{6}$/.test(hex)) return false;
  const h = hex.replace('#','');
  const r = parseInt(h.substring(0,2),16);
  const g = parseInt(h.substring(2,4),16);
  const b = parseInt(h.substring(4,6),16);
  const max = Math.max(r,g,b), min = Math.min(r,g,b);
  const diff = max - min;
  return diff <= 18 && max >= 150 && max <= 240;
}

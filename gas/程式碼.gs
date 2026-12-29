// ==========================================
// 1. 基本設定（API Key 與資料夾 ID 皆由指令碼屬性讀取）
// ==========================================
const FOLDER_ID = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
const GEMINI_API_KEY = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');

// ==========================================
// 2. Web App API 入口（必須放在最外層！）
//    - .../exec              -> 回傳試算表中的投行/財報摘要
//    - .../exec?type=moneydj -> 即時回傳 MoneyDJ 台股類股流向（不寫入 Sheet）
//    - .../exec?type=news    -> 即時回傳 Google News 台美股新聞
// ==========================================
function doGet(e) {
  const type = (e && e.parameter && e.parameter.type) ? e.parameter.type : 'reports';

  // 分流 1：即時抓取 MoneyDJ 台股類股資金流向
  if (type === 'moneydj') {
    const flowData = fetchMoneyDJTwFlow();
    return ContentService.createTextOutput(JSON.stringify(flowData))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 分流 2：即時抓取 Google News 台美股新聞
  if (type === 'news') {
    const market = (e && e.parameter && e.parameter.market) ? e.parameter.market : 'tw';
    const newsData = fetchLatestMarketNews(market);
    return ContentService.createTextOutput(JSON.stringify(newsData))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // 分流 3（預設）：讀取 Google 試算表中的財報/投行報告
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const rows = sheet.getDataRange().getValues();
  if (!rows || rows.length < 2) {
    return ContentService.createTextOutput(JSON.stringify([]))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const headers = rows[0];
  const data = rows.slice(1).map((r, i) => {
    const obj = { id: 'gs-' + i };
    headers.forEach((h, idx) => {
      obj[h] = r[idx];
    });
    return obj;
  });

  return ContentService.createTextOutput(JSON.stringify(data.reverse()))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// 2.5 即時抓取 Google News RSS 台美股新聞
//     回傳格式符合前端 index.html：
//     { status: 'ok', items: [{ title, url, source, time }] }
// ==========================================
function fetchLatestMarketNews(market) {
  const isUs = String(market || 'tw').toLowerCase() === 'us';
  const query = isUs
    ? 'US stock market OR S&P 500 OR Nasdaq OR Nvidia OR semiconductor'
    : '台股 OR 外資 OR 加權指數 OR 半導體 OR 法人';
  const rssUrl = isUs
    ? `https://news.google.com/rss/search?q=${encodeURIComponent(query)}&hl=en-US&gl=US&ceid=US:en`
    : `https://news.google.com/rss/search?q=${encodeURIComponent(query)}&hl=zh-TW&gl=TW&ceid=TW:zh-Hant`;

  try {
    const res = UrlFetchApp.fetch(rssUrl, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) {
      return { status: 'error', items: [], message: 'HTTP ' + res.getResponseCode() };
    }

    const doc = XmlService.parse(res.getContentText('UTF-8'));
    const root = doc.getRootElement();
    const channel = root.getChild('channel');
    if (!channel) {
      return { status: 'ok', items: [] };
    }

    const rawItems = channel.getChildren('item').slice(0, 10);
    const items = rawItems.map(item => {
      const fullTitle = (item.getChildText('title') || '').trim();
      const url = (item.getChildText('link') || '#').trim();
      const sourceEl = item.getChild('source');
      const source = sourceEl ? sourceEl.getText().trim() : 'Google News';
      // Google News 標題常在尾端加上 " - 來源名稱"，清掉讓卡片標題更乾淨
      const suffix = source ? ` - ${source}` : '';
      const title = suffix && fullTitle.endsWith(suffix)
        ? fullTitle.slice(0, -suffix.length).trim()
        : fullTitle;

      const pubDateRaw = (item.getChildText('pubDate') || '').trim();
      let time = '';
      if (pubDateRaw) {
        const d = new Date(pubDateRaw);
        if (!isNaN(d.getTime())) {
          time = Utilities.formatDate(d, 'Asia/Taipei', 'MM/dd HH:mm');
        }
      }

      return { title, url, source, time };
    });

    return { status: 'ok', items };
  } catch (err) {
    Logger.log('Google News RSS 抓取失敗: ' + err);
    return { status: 'error', items: [], message: String(err) };
  }
}


// ==========================================
// 3. 即時抓取 MoneyDJ 台股類股資金流向
//    完整抓取「上市」與「上櫃」全部類股寫入「資金流向」分頁，
//    並比對「前一個交易日」的比重增減變化 (pp)；
//    回傳給網頁端時維持個別「前 3 名（淨流入）與後 3 名（淨流出）」
// ==========================================
function fetchMoneyDJTwFlow() {
  const url = 'https://www.moneydj.com/Z/ZB/ZBA/ZBA.djhtm';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = '資金流向';
  let flowSheet = ss.getSheetByName(sheetName);

  // 若尚無「資金流向」分頁，則自動建立並加上標題列
  if (!flowSheet) {
    flowSheet = ss.insertSheet(sheetName);
    flowSheet.appendRow(['日期', '類股名稱', '成交比重(%)', '更新時間']);
  }

  // ★ 防護 1：加上互斥鎖，避免同時有多個請求重複寫入
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const fallbackTodayStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    const nowTimeStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'HH:mm:ss');

    // ★ 防護 2：強化日期標準化，徹底統一為 yyyy-MM-dd
    const normalizeDateStr = (raw) => {
      if (!raw) return '';
      if (raw instanceof Date) {
        return Utilities.formatDate(raw, 'Asia/Taipei', 'yyyy-MM-dd');
      }
      const s = String(raw).trim().replace(/['"]/g, '').replace(/\//g, '-');
      const m = s.match(/(20\d{2})-(\d{1,2})-(\d{1,2})/);
      if (m) {
        return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
      }
      return s;
    };

    const extractPageDate = (plainText) => {
      const westMatch = plainText.match(/(20\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
      if (westMatch) {
        return `${westMatch[1]}-${westMatch[2].padStart(2, '0')}-${westMatch[3].padStart(2, '0')}`;
      }
      const rocMatch = plainText.match(/(1\d{2})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
      if (rocMatch) {
        const y = parseInt(rocMatch[1], 10) + 1911;
        return `${y}-${rocMatch[2].padStart(2, '0')}-${rocMatch[3].padStart(2, '0')}`;
      }
      return fallbackTodayStr;
    };

    const pickTop3AndBottom3 = (list) => {
      const topInflows = list
        .filter(r => r.value > 0)
        .sort((a, b) => b.value - a.value)
        .slice(0, 3);
      const topOutflows = list
        .filter(r => r.value < 0)
        .sort((a, b) => a.value - b.value)
        .slice(0, 3);
      const combined = [...topInflows, ...topOutflows];
      if (combined.length === 0) {
        return list.sort((a, b) => b.sharePct - a.sharePct).slice(0, 6);
      }
      return combined;
    };

    const buildResultFromDateMaps = (targetDate, currentMap, prevDate, prevMap) => {
      const twseRows = [];
      const otcRows = [];
      Object.keys(currentMap).forEach(sheetKey => {
        const sharePct = currentMap[sheetKey];
        const parts = sheetKey.split('_');
        const board = parts[0] === '上櫃' ? '上櫃' : '上市';
        const name = parts.slice(1).join('_') || sheetKey;
        const hasPrev = Object.prototype.hasOwnProperty.call(prevMap, sheetKey);
        const deltaPct = hasPrev ? Number((sharePct - prevMap[sheetKey]).toFixed(2)) : 0;

        const item = {
          market: 'tw',
          board: board,
          symbol: 'MDJ',
          name: `[${board}] ${name} (${sharePct.toFixed(1)}%)`,
          value: deltaPct,
          sharePct: sharePct,
          dataDate: targetDate,
          prevDate: prevDate || targetDate
        };

        if (board === '上櫃') {
          otcRows.push(item);
        } else {
          twseRows.push(item);
        }
      });

      return [
        ...pickTop3AndBottom3(twseRows),
        ...pickTop3AndBottom3(otcRows)
      ];
    };

    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    const html = res.getContentText('Big5');
    const clean = (s) => s.replace(/<[^>]+>/g, '').replace(/&nbsp;/g, '').replace(/\s+/g, ' ').trim();
    const pageDateStr = extractPageDate(clean(html));

    // 先讀取試算表歷史紀錄，依日期分組
    const allData = flowSheet.getDataRange().getValues();
    const dateGroups = {};
    for (let i = 1; i < allData.length; i++) {
      const dStr = normalizeDateStr(allData[i][0]);
      const sectorName = String(allData[i][1] || '').trim();
      const shareVal = parseFloat(allData[i][2]) || 0;
      if (!dStr || !sectorName) continue;
      if (!dateGroups[dStr]) dateGroups[dStr] = {};
      // 若歷史試算表內已有重複列，保留第一筆或最新一筆皆不會影響後續阻擋
      if (!Object.prototype.hasOwnProperty.call(dateGroups[dStr], sectorName)) {
        dateGroups[dStr][sectorName] = shareVal;
      }
    }

    const sortedDates = Object.keys(dateGroups).sort();
    let prevDate = '';
    for (const d of sortedDates) {
      if (d < pageDateStr) prevDate = d;
    }
    const prevMap = prevDate ? dateGroups[prevDate] : {};

    // ★ 防護 3：只要試算表裡已有 pageDateStr 任何資料，直接回傳原資料，絕對不再寫入
    if (dateGroups[pageDateStr] && Object.keys(dateGroups[pageDateStr]).length > 0) {
      Logger.log(`試算表已有 ${pageDateStr} 資料 (${Object.keys(dateGroups[pageDateStr]).length} 筆)，直接沿用原資料。`);
      return buildResultFromDateMaps(pageDateStr, dateGroups[pageDateStr], prevDate, prevMap);
    }

    // 若試算表尚無該日資料，才解析並完整寫入「上市」與「上櫃」全部類股
    const newDayMap = {};
    const rowsToAppend = [];
    const seenKeys = {};
    let currentBoard = '上市';

    const trMatches = html.match(/<tr[\s\S]*?<\/tr>/gi) || [];

    for (const tr of trMatches) {
      const rowText = clean(tr);
      if (rowText.includes('上櫃')) {
        currentBoard = '上櫃';
      } else if (rowText.includes('上市')) {
        currentBoard = '上市';
      }

      const cellMatches = tr.match(/<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi);
      if (!cellMatches || cellMatches.length < 2) continue;
      const cells = cellMatches.map(clean);

      for (let c = 0; c < cells.length; c++) {
        const valStr = cells[c];
        if (!valStr.includes('%')) continue;

        const sharePct = parseFloat(valStr.replace(/[%+,]/g, ''));
        if (isNaN(sharePct) || sharePct < 0 || sharePct > 100) continue;

        let name = '';
        for (let k = c - 1; k >= 0; k--) {
          const candidate = cells[k];
          if (!candidate) continue;
          if (/^[-+]?[\d,.]+%?$/.test(candidate)) continue;
          name = candidate;
          break;
        }

        if (
          !name ||
          name.length > 14 ||
          name.includes('類股') ||
          name.includes('產業') ||
          name.includes('名稱') ||
          name.includes('合計') ||
          name.includes('成交') ||
          name.includes('比重') ||
          name.includes('上市') ||
          name.includes('上櫃')
        ) {
          continue;
        }

        const sheetKey = `${currentBoard}_${name}`;
        if (seenKeys[sheetKey]) continue;
        seenKeys[sheetKey] = true;

        newDayMap[sheetKey] = sharePct;
        rowsToAppend.push([pageDateStr, sheetKey, sharePct, nowTimeStr]);
      }
    }

    if (rowsToAppend.length > 0) {
      const startRow = flowSheet.getLastRow() + 1;
      const targetRange = flowSheet.getRange(startRow, 1, rowsToAppend.length, 4);
      // 強制將 A 欄日期設為純文字格式，避免試算表自動轉成 Date 物件造成比對誤差
      flowSheet.getRange(startRow, 1, rowsToAppend.length, 1).setNumberFormat('@');
      targetRange.setValues(rowsToAppend);
    }

    return buildResultFromDateMaps(pageDateStr, newDayMap, prevDate, prevMap);
  } catch (err) {
    Logger.log('MoneyDJ 抓取失敗: ' + err);
    return [];
  } finally {
    lock.releaseLock();
  }
}

// ==========================================
// 4. 掃描 Google Drive 資料夾並用 Gemini 摘要報告
// ==========================================
function processNewReports() {
  if (!FOLDER_ID) {
    throw new Error('找不到 FOLDER_ID，請先至專案設定 → 指令碼屬性設定。');
  }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFiles();

  // 取得已處理過的檔名，避免重複摘要
  const lastRow = sheet.getLastRow();
  const processedFiles = lastRow > 1 ? sheet.getRange(2, 9, lastRow - 1, 1).getValues().flat() : [];

  while (files.hasNext()) {
    const file = files.next();
    const fileName = file.getName();
    if (processedFiles.includes(fileName)) continue;
    if (file.getMimeType() !== MimeType.PDF) continue;

    const summaryJson = callGeminiWithPdf(file);
    if (summaryJson) {
      sheet.appendRow([
        summaryJson.symbol || '',
        summaryJson.market || 'tw',
        summaryJson.source || '',
        summaryJson.rating || '中立 / 持有',
        summaryJson.target || '',
        summaryJson.thesis || '',
        summaryJson.risk || '',
        Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd'),
        fileName
      ]);
    }
  }
}

// ==========================================
// 5. 呼叫 Gemini API (gemini-3.5-flash-lite) 解析 PDF
// ==========================================
function callGeminiWithPdf(file) {
  if (!GEMINI_API_KEY) {
    throw new Error('找不到 GEMINI_API_KEY，請先至專案設定 → 指令碼屬性設定。');
  }
  const base64Pdf = Utilities.base64Encode(file.getBlob().getBytes());
  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${GEMINI_API_KEY}`;

  const fileName = file.getName();
  const prompt = `你是一位資深台美股分析師。請閱讀這份投行/投顧報告 PDF（檔名參考：${fileName}），並嚴格只輸出 JSON 格式（不要加 markdown 標記）。
注意：請務必依據 PDF 內文與檔名填入真實的標的代號、機構名稱與數據，絕對不要憑空猜測或照抄格式說明。欄位如下：
  {
    "symbol": "標的代號與名稱（台股格式為「代號 名稱」，美股填英文 Ticker）",
    "market": "tw 或 us",
    "source": "報告出具機構名稱",
    "rating": "買進 / 優於大盤 或 中立 / 持有 或 減碼 / 劣於大盤 或 未評等",
    "target": 目標價純數字或 null,
    "thesis": "1-2句濃縮核心看多或看空論點",
    "risk": "1句 If-Then 風險驗證點（格式：IF 條件 -> THEN 動作）"
  }`;

  const payload = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: 'application/pdf', data: base64Pdf } }
      ]
    }]
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  const res = UrlFetchApp.fetch(url, options);
  const json = JSON.parse(res.getContentText());

  try {
    const rawText = json.candidates[0].content.parts[0].text
      .replace(/```json/gi, '')
      .replace(/```/g, '')
      .trim();
    return JSON.parse(rawText);
  } catch (e) {
    Logger.log('解析失敗: ' + res.getContentText());
    return null;
  }
}

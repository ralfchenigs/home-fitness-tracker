/**
 * 專屬居家重訓追蹤系統 - Google Apps Script 後端自動化腳本
 * 
 * 設定步驟：
 * 1. 開啟一個新的 Google 試算表，點選上方選單「擴充功能」>「Apps Script」
 * 2. 將本檔案所有程式碼貼上並儲存
 * 3. 點選左側齒輪「專案設定」>「指令碼屬性」> 新增屬性：
 *    - 屬性名稱：GEMINI_API_KEY
 *    - 值：貼上你在 Google AI Studio 申請的免費版 API Key
 * 4. 點選右上角「部署」>「新增部署作業」> 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 *    - 複製產生的「網頁應用程式 URL」，貼到手機網頁的「雲端設定」中
 * 5. 點選左側鬧鐘「觸發條件」> 新增兩個週計時器：
 *    - 函式：morningCheckIn | 時間驅動 | 週計時器 | 每週三 | 上午8點到9點
 *    - 函式：morningCheckIn | 時間驅動 | 週計時器 | 每週五 | 上午8點到9點
 */

const SHEET_NAME = 'Workouts';
const GEMINI_MODEL = 'gemini-3.5-flash-lite';

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      '紀錄時間',
      '運動日期',
      '菜單類型',
      '完成項目',
      '未完成項目',
      '完成率(%)',
      'RPE強度(1-10)',
      '意見回饋與備註'
    ]);
    sheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  return sheet;
}

/**
 * 接收手機網頁傳來的運動紀錄 (使用 text/plain 避免 CORS preflight 問題)
 */
function doPost(e) {
  try {
    const raw = e.postData && e.postData.contents ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    if (data.action === 'ping') {
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', message: '連線成功！Google 試算表已就緒。' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'askCoach') {
      const sheet = getOrCreateSheet_();
      const tz = 'Asia/Taipei';
      const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      const lastRow = sheet.getLastRow();
      let logsText = '';
      if (lastRow > 1) {
        const startRow = Math.max(2, lastRow - 5);
        const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, 8).getValues();
        logsText = rows.map(r => {
          const d = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]);
          return `- 日期：${d} | 菜單：${r[2]} | 完成率：${r[5]}% | RPE強度：${r[6]}/10 | 完成：${r[3] || '無'} | 未完成：${r[4] || '無'} | 回饋：${r[7] || '無'}`;
        }).join('\n');
      }
      if (!logsText && data.logsSummary) {
        logsText = data.logsSummary;
      }
      if (!logsText) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: 'ok', feedback: '目前還沒有訓練紀錄喔！先去「📋 今日訓練」完成並儲存一次運動紀錄，我就能幫你分析強度與菜單了。' }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const feedback = callGeminiCoach_(logsText, todayStr);
      return ContentService
        .createTextOutput(JSON.stringify({ status: 'ok', feedback: feedback }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === 'generateMenu') {
      const equip = (data.equipment && data.equipment.length) ? data.equipment.join('、') : '徒手、椅子、瑜珈墊';
      const condition = data.condition || '精神正常、全身均衡訓練';
      const currentMenu = data.currentMenu || '';
      const result = callGeminiGenerateMenu_(equip, condition, currentMenu);
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const sheet = getOrCreateSheet_();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    const workoutDate = data.date || Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

    sheet.appendRow([
      nowStr,
      workoutDate,
      data.menuName || '',
      (data.completed || []).join('、'),
      (data.missed || []).join('、'),
      data.completionRate != null ? data.completionRate : 0,
      data.rpe != null ? data.rpe : '',
      data.notes || ''
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', message: '已成功寫入 Google 試算表' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', service: 'Home Fitness Tracker API' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 週三、週五早上自動檢查昨晚（週二、週四）的運動狀態並寄出 AI 教練回饋
 */
function morningCheckIn() {
  const sheet = getOrCreateSheet_();
  const email = Session.getEffectiveUser().getEmail();
  const tz = 'Asia/Taipei';

  const now = new Date();
  const yesterday = new Date(now.getTime() - 24 * 60 * 60 * 1000);
  const yesterdayStr = Utilities.formatDate(yesterday, tz, 'yyyy-MM-dd');
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  const lastRow = sheet.getLastRow();
  let rows = [];
  if (lastRow > 1) {
    rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  }

  // 尋找昨天是否有紀錄
  const yesterdayLogs = rows.filter(r => {
    const d = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]).trim();
    return d === yesterdayStr;
  });

  if (yesterdayLogs.length === 0) {
    // 情況一：昨晚忘了運動或沒有紀錄
    const subject = `【居家重訓提醒】${yesterdayStr} 昨晚似乎沒運動喔，今天補個 10 分鐘吧！`;
    const body = [
      '早安！我是你的 AI 健身追蹤助理。',
      '',
      `系統檢查到昨天（${yesterdayStr}）沒有重訓打卡紀錄。`,
      '沒關係，46 歲最重要的是「不斷線」，不是每次都要完美！',
      '',
      '👉 今日補救建議：',
      '今晚找 10 分鐘，開啟手機健身網頁選「10 分鐘保底模式（只做 1 輪）」，動一動身體流點微汗就算達標！',
      '',
      '如果昨晚是因為身體不適或太累休息，也歡迎打開網頁記錄一下原因，我們再一起微調強度。'
    ].join('\n');

    MailApp.sendEmail(email, subject, body);
    return;
  }

  // 情況二：昨晚有運動，整理最近最多 4 次紀錄交給 Gemini 分析
  const recentRows = rows.slice(-4).map(r => {
    const d = r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]);
    return `- 日期：${d} | 菜單：${r[2]} | 完成率：${r[5]}% | RPE強度：${r[6]}/10 | 完成：${r[3] || '無'} | 未完成：${r[4] || '無'} | 回饋：${r[7] || '無'}`;
  }).join('\n');

  const aiFeedback = callGeminiCoach_(recentRows, yesterdayStr);
  const subject = `【AI 健身早報】${yesterdayStr} 訓練完成！這是你的專屬回饋與調整建議`;
  const body = [
    `早安！昨天（${yesterdayStr}）完成運動了，很棒！`,
    '',
    '📊 近期訓練紀錄：',
    recentRows,
    '',
    '🧠 AI 教練點評與建議：',
    aiFeedback,
    '',
    `（自動發送日期：${todayStr}）`
  ].join('\n');

  MailApp.sendEmail(email, subject, body);
}

/**
 * 呼叫免費版 Gemini API 生成個人化回饋
 */
function callGeminiCoach_(recentLogsText, targetDate) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return '⚠️ 尚未在 Apps Script 專案設定的「指令碼屬性」中填入 GEMINI_API_KEY，因此無法生成 AI 點評。請先完成設定後再試一次。';
  }

  const prompt = [
    '你是一位專門指導 46 歲居家重訓初學者的專業健身教練，語氣溫暖、務實、重視關節保護與長期可持續性。',
    `請根據以下這位學員截至 ${targetDate} 的近期居家重訓紀錄，給出繁體中文回饋（約 200～300 字）：`,
    '',
    recentLogsText,
    '',
    '請包含以下三個重點：',
    '1. 【昨日表現與強度判斷】：根據完成率、未完成項目與 RPE(1-10) 判斷目前強度是「太輕鬆（可加量）」、「剛剛好」還是「太吃力/有風險（需減量）」。',
    '2. 【未完成項目或意見回饋處理】：針對他沒做到的動作或寫的備註給予具體替代或改善建議。',
    '3. 【下次菜單微調建議】：明確告訴他下一次訓練該維持現狀、加次數/輪數，還是退階保護關節。'
  ].join('\n');

  const raw = callGeminiRaw_(prompt, false);
  return raw.ok ? raw.text : raw.error;
}

/**
 * 請 Gemini 根據現有器材與今日狀態，回傳嚴格 JSON 格式且依「站姿→撐高→坐姿→地板」連貫排序的菜單
 */
function callGeminiGenerateMenu_(equip, condition, currentMenu) {
  const prompt = [
    '你是指導 46 歲居家重訓學員的專業教練。請根據以下條件設計今日 4～5 個動作的居家重訓菜單：',
    `- 可用器材：${equip}`,
    `- 今日狀態與需求：${condition}`,
    currentMenu ? `- 目前菜單參考：${currentMenu}` : '',
    '',
    '【極重要排序規則】：必須嚴格按照「姿勢連貫性」由小到大排序（stance: 1=站姿, 2=扶桌/椅子撐高, 3=坐姿, 4=地板躺/趴），絕對不要讓學員在地板和站姿之間來回爬起躺下！',
    '只能回傳純 JSON 物件（不要任何 markdown 標記或額外文字），格式如下：',
    '{',
    '  "summary": "一句話說明今天這份菜單的重點（25字內）",',
    '  "exercises": [',
    '    {',
    '      "name": "動作名稱",',
    '      "category": "下肢推|上肢推|上肢拉|下肢拉|核心",',
    '      "stance": 1,',
    '      "mode": "reps|timed",',
    '      "sets": 2,',
    '      "reps": 10,',
    '      "seconds": 30,',
    '      "rest": 45,',
    '      "svgType": "squat|lunge|pushup_incline|pushup_floor|bench_press|row|ytw|bridge|hinge|deadbug|plank",',
    '      "tip": "15字以內動作保護提醒"',
    '    }',
    '  ]',
    '}'
  ].join('\n');

  const raw = callGeminiRaw_(prompt, true);
  if (!raw.ok) {
    return { status: 'error', message: raw.error };
  }
  try {
    const cleaned = raw.text.replace(/```json/gi, '').replace(/```/g, '').trim();
    const parsed = JSON.parse(cleaned);
    if (!parsed.exercises || !Array.isArray(parsed.exercises)) {
      return { status: 'error', message: 'AI 回傳格式缺少 exercises 陣列' };
    }
    parsed.exercises.sort((a, b) => (a.stance || 2) - (b.stance || 2));
    return {
      status: 'ok',
      summary: parsed.summary || 'AI 已為你排出姿勢連貫的今日菜單',
      exercises: parsed.exercises
    };
  } catch (err) {
    return { status: 'error', message: '解析 AI 菜單 JSON 失敗：' + err.toString() };
  }
}

/**
 * 共用 Gemini 呼叫引擎（含自動重試與備援模型切換）
 */
function callGeminiRaw_(prompt, jsonMode) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return { ok: false, error: '⚠️ 尚未在 Apps Script 專案設定的「指令碼屬性」中填入 GEMINI_API_KEY。' };
  }

  const genConfig = {
    temperature: jsonMode ? 0.3 : 0.6,
    maxOutputTokens: 1000
  };
  if (jsonMode) {
    genConfig.responseMimeType = 'application/json';
  }

  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: genConfig
  };

  let candidateModels = [GEMINI_MODEL];
  let lastErrorText = '';

  for (let pass = 0; pass < 2; pass++) {
    for (let i = 0; i < candidateModels.length; i++) {
      const modelName = candidateModels[i];
      for (let attempt = 0; attempt < 2; attempt++) {
        try {
          const url = `https://generativelanguage.googleapis.com/v1beta/models/${modelName}:generateContent?key=${encodeURIComponent(apiKey)}`;
          const res = UrlFetchApp.fetch(url, {
            method: 'post',
            contentType: 'application/json',
            payload: JSON.stringify(payload),
            muteHttpExceptions: true
          });
          const code = res.getResponseCode();
          const text = res.getContentText();
          const json = JSON.parse(text);

          if (code === 200 && json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts) {
            return { ok: true, text: json.candidates[0].content.parts.map(p => p.text).join('\n') };
          }
          lastErrorText = `[${modelName} HTTP ${code}] ${text}`;
          if (code === 503 || code === 429) {
            Utilities.sleep(1500);
            continue;
          }
          break;
        } catch (err) {
          lastErrorText = `[${modelName}] ${err.toString()}`;
        }
      }
    }

    if (pass === 0) {
      const discovered = fetchAvailableFlashModels_(apiKey).filter(m => m !== GEMINI_MODEL);
      if (discovered.length === 0) break;
      candidateModels = discovered.slice(0, 4);
    }
  }

  return { ok: false, error: 'Gemini API 暫時無法回應（已自動重試並嘗試備援模型）：\n' + lastErrorText };
}

/**
 * 動態查詢目前 API Key 可用的 generateContent 模型（優先 flash / lite）
 */
function fetchAvailableFlashModels_(apiKey) {
  try {
    const url = `https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(apiKey)}`;
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const data = JSON.parse(res.getContentText());
    const models = (data.models || [])
      .filter(m => (m.supportedGenerationMethods || []).includes('generateContent'))
      .map(m => m.name.replace(/^models\//, ''))
      .filter(name => name.includes('gemini') && !name.includes('embedding'));

    // 優先排序：flash-lite > flash > 其他 gemini
    models.sort((a, b) => {
      const score = n => (n.includes('lite') ? 0 : n.includes('flash') ? 1 : 2);
      return score(a) - score(b);
    });
    return models;
  } catch (e) {
    return [];
  }
}

/**
 * 一鍵測試 Gemini AI 是否正常（不寄信，直接印在執行紀錄）
 */
function testGeminiConnection() {
  const sample = '- 日期：2026-11-29 | 菜單：A 菜單(基礎) | 完成率：80% | RPE強度：7/10 | 完成：椅子深蹲、扶桌伏地挺身、雙腳臀橋、死蟲式 | 未完成：彈力帶划船(沒時間) | 回饋：整體感覺不錯';
  const reply = callGeminiCoach_(sample, '2026-11-29');
  Logger.log(reply);
}

/**
 * 一鍵自動建立週三、週五早上 08:00-09:00 (台北時間) 的排程觸發條件
 * 使用方式：在 Apps Script 編輯器上方選取 setupWeeklyTriggers 並按「執行」即可
 */
function setupWeeklyTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'morningCheckIn') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('morningCheckIn')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.WEDNESDAY)
    .atHour(8)
    .inTimezone('Asia/Taipei')
    .create();
  ScriptApp.newTrigger('morningCheckIn')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(8)
    .inTimezone('Asia/Taipei')
    .create();
  Logger.log('✅ 已自動建立每週三、週五早上 08:00-09:00 的 morningCheckIn 排程！');
}

/**
 * 手動測試用：可在 Apps Script 編輯器上方選取此函式並按「執行」，測試寄信與 Gemini 是否正常
 */
function testMorningCheckIn() {
  morningCheckIn();
}

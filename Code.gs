/**
 * sheet-price-alert
 * Google Sheets 기반 가격 변동 감지 & 이메일/텔레그램 알림
 * 
 * 시트 구조:
 *   [모니터링 대상] 이름 | URL | 셀렉터/JSON경로 | 목표가 | 변동기준(%) | 변동기준(원) | 최종가격 | 최종수집 | 상태
 *   [가격 이력]     타임스탬프 | 이름 | 가격 | 변동액 | 변동률(%)
 *   [대시보드]      자사 vs 경쟁사 비교 (자동 생성)
 */

// ============================================================
// 초기 설정
// ============================================================

/**
 * 최초 실행 - 시트 구조 생성 + 트리거 등록
 */
function setup() {
  createSheets_();
  createTrigger_();
  SpreadsheetApp.getActive().toast('✅ 설정 완료! 모니터링 대상 시트에 URL을 추가하세요.');
}

function createSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 모니터링 대상 시트
  let targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  if (!targets) {
    targets = ss.insertSheet(CONFIG.SHEET_TARGETS);
    targets.getRange('A1:I1').setValues([[
      '이름', 'URL', '파싱규칙', '목표가(원)', '변동기준(%)',
      '변동기준(원)', '최종가격', '최종수집', '상태'
    ]]);
    targets.getRange('A1:I1').setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
    targets.setFrozenRows(1);
    targets.setColumnWidth(2, 300);
    targets.setColumnWidth(3, 200);

    // 샘플 데이터
    targets.getRange('A2:F2').setValues([[
      '샘플상품', 'https://example.com/product', 'price":\\s*(\\d[\\d,]+)', 50000, 5, 1000
    ]]);
  }

  // 가격 이력 시트
  let history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history) {
    history = ss.insertSheet(CONFIG.SHEET_HISTORY);
    history.getRange('A1:E1').setValues([['타임스탬프', '이름', '가격(원)', '변동액', '변동률(%)']]);
    history.getRange('A1:E1').setFontWeight('bold').setBackground('#34a853').setFontColor('white');
    history.setFrozenRows(1);
  }

  // 대시보드 시트
  let dash = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!dash) {
    dash = ss.insertSheet(CONFIG.SHEET_DASHBOARD);
    dash.getRange('A1').setValue('📊 가격 비교 대시보드').setFontSize(16).setFontWeight('bold');
    dash.getRange('A3:E3').setValues([['이름', '현재가', '최저가', '최고가', '평균가']]);
    dash.getRange('A3:E3').setFontWeight('bold').setBackground('#fbbc04');
  }
}

function createTrigger_() {
  // 기존 트리거 제거
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'checkPrices') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkPrices')
    .timeBased()
    .everyMinutes(CONFIG.CHECK_INTERVAL_MIN)
    .create();
  Logger.log('트리거 등록: ' + CONFIG.CHECK_INTERVAL_MIN + '분 간격');
}

// ============================================================
// 가격 수집 & 변동 감지
// ============================================================

/**
 * 메인 함수 - 모든 대상의 가격을 수집하고 변동 감지
 */
function checkPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  if (!targets) { Logger.log('모니터링 대상 시트 없음'); return; }

  const data = targets.getDataRange().getValues();
  const alerts = [];
  const now = new Date();

  for (let i = 1; i < data.length; i++) {
    const [name, url, rule, targetPrice, threshPct, threshAbs, lastPrice] = data[i];
    if (!url) continue;

    try {
      const newPrice = fetchPrice_(url, rule);
      if (newPrice === null) {
        targets.getRange(i + 1, 9).setValue('❌ 파싱실패');
        continue;
      }

      // 시트 업데이트
      targets.getRange(i + 1, 7).setValue(newPrice);             // 최종가격
      targets.getRange(i + 1, 8).setValue(now);                  // 최종수집
      targets.getRange(i + 1, 9).setValue('✅ 정상');            // 상태

      // 이력 기록
      const diff = lastPrice ? newPrice - lastPrice : 0;
      const diffPct = lastPrice ? ((diff / lastPrice) * 100) : 0;
      recordHistory_(ss, now, name, newPrice, diff, diffPct);

      // 변동 감지
      const pctThreshold = threshPct || CONFIG.DEFAULT_THRESHOLD_PCT;
      const absThreshold = threshAbs || CONFIG.DEFAULT_THRESHOLD_ABS;

      if (lastPrice && (Math.abs(diffPct) >= pctThreshold || Math.abs(diff) >= absThreshold)) {
        alerts.push({
          name, newPrice, lastPrice, diff, diffPct,
          type: diff > 0 ? '🔺 상승' : '🔻 하락'
        });
      }

      // 목표가 도달
      if (targetPrice && newPrice <= targetPrice && (!lastPrice || lastPrice > targetPrice)) {
        alerts.push({
          name, newPrice, lastPrice: lastPrice || 0, diff, diffPct,
          type: '🎯 목표가 도달'
        });
      }

    } catch (e) {
      Logger.log('수집 오류 [' + name + ']: ' + e.message);
      targets.getRange(i + 1, 9).setValue('❌ ' + e.message.substring(0, 30));
    }

    Utilities.sleep(1000); // rate limit
  }

  if (alerts.length > 0) {
    sendAlerts_(alerts);
  }

  updateDashboard_(ss);
}

/**
 * URL에서 가격 추출
 */
function fetchPrice_(url, rule) {
  const options = {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': CONFIG.USER_AGENT }
  };

  const response = UrlFetchApp.fetch(url, options);
  const content = response.getContentText();

  if (!rule || rule.toString().trim() === '') {
    // 기본: 숫자 패턴에서 가격 추출
    rule = 'price["\']?\\s*[:=]\\s*["\']?([\\d,]+)';
  }

  // JSON 경로 ($.store.price 형식)
  if (rule.toString().startsWith('$.')) {
    return extractJsonPrice_(content, rule);
  }

  // Regex 파싱
  const regex = new RegExp(rule);
  const match = content.match(regex);
  if (match && match[1]) {
    return parsePrice_(match[1]);
  }

  return null;
}

/**
 * JSON 경로로 가격 추출
 */
function extractJsonPrice_(content, path) {
  try {
    let obj = JSON.parse(content);
    const keys = path.replace('$.', '').split('.');
    for (const key of keys) {
      const arrMatch = key.match(/(\w+)\[(\d+)\]/);
      if (arrMatch) {
        obj = obj[arrMatch[1]][parseInt(arrMatch[2])];
      } else {
        obj = obj[key];
      }
      if (obj === undefined) return null;
    }
    return typeof obj === 'number' ? obj : parsePrice_(String(obj));
  } catch (e) {
    return null;
  }
}

/**
 * 문자열에서 숫자 추출
 */
function parsePrice_(str) {
  const cleaned = str.replace(/[^0-9.]/g, '');
  const num = parseFloat(cleaned);
  return isNaN(num) ? null : num;
}

// ============================================================
// 가격 이력 & 대시보드
// ============================================================

function recordHistory_(ss, timestamp, name, price, diff, diffPct) {
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history) return;
  history.appendRow([timestamp, name, price, diff, Math.round(diffPct * 100) / 100]);
}

/**
 * 대시보드 업데이트 - 상품별 현재가/최저가/최고가/평균가
 */
function updateDashboard_(ss) {
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  const dash = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!history || !dash) return;

  const data = history.getDataRange().getValues();
  if (data.length < 2) return;

  // 상품별 집계
  const stats = {};
  for (let i = 1; i < data.length; i++) {
    const [, name, price] = data[i];
    if (!name || !price) continue;
    if (!stats[name]) stats[name] = { prices: [], current: price };
    stats[name].prices.push(price);
    stats[name].current = price;
  }

  // 대시보드 데이터 작성
  const rows = Object.entries(stats).map(([name, s]) => {
    const min = Math.min(...s.prices);
    const max = Math.max(...s.prices);
    const avg = Math.round(s.prices.reduce((a, b) => a + b, 0) / s.prices.length);
    return [name, s.current, min, max, avg];
  });

  if (rows.length > 0) {
    const range = dash.getRange(4, 1, rows.length, 5);
    // 기존 데이터 클리어
    if (dash.getLastRow() > 3) {
      dash.getRange(4, 1, dash.getLastRow() - 3, 5).clearContent();
    }
    range.setValues(rows);
  }

  // 차트 업데이트
  updateChart_(ss);
}

/**
 * 가격 추이 차트 자동 생성
 */
function updateChart_(ss) {
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history || history.getLastRow() < 3) return;

  // 기존 차트 제거
  history.getCharts().forEach(c => history.removeChart(c));

  const chart = history.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(history.getRange('A1:C' + history.getLastRow()))
    .setPosition(1, 7, 0, 0)
    .setOption('title', '📈 가격 추이')
    .setOption('hAxis.title', '시간')
    .setOption('vAxis.title', '가격(원)')
    .setOption('width', 600)
    .setOption('height', 400)
    .setOption('legend.position', 'bottom')
    .build();

  history.insertChart(chart);
}

// ============================================================
// 알림 발송
// ============================================================

function sendAlerts_(alerts) {
  const message = formatAlertMessage_(alerts);

  // 이메일 알림
  if (CONFIG.ALERT_EMAIL) {
    sendEmail_(message, alerts);
  }

  // 텔레그램 알림
  if (CONFIG.TELEGRAM_BOT_TOKEN && CONFIG.TELEGRAM_CHAT_ID) {
    sendTelegram_(message);
  }
}

function formatAlertMessage_(alerts) {
  const lines = ['⚡ 가격 변동 알림 (' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + ')\n'];

  alerts.forEach(a => {
    lines.push(
      a.type + ' ' + a.name,
      '  ' + formatNumber_(a.lastPrice) + '원 → ' + formatNumber_(a.newPrice) + '원',
      '  변동: ' + (a.diff > 0 ? '+' : '') + formatNumber_(a.diff) + '원 (' +
        (a.diffPct > 0 ? '+' : '') + a.diffPct.toFixed(1) + '%)',
      ''
    );
  });

  return lines.join('\n');
}

function formatNumber_(n) {
  return n ? n.toLocaleString('ko-KR') : '0';
}

/**
 * 이메일 알림
 */
function sendEmail_(message, alerts) {
  const subject = '💰 가격 변동 알림 - ' + alerts.length + '건';

  // HTML 이메일
  const html = '<div style="font-family:sans-serif;max-width:600px;margin:0 auto">'
    + '<h2 style="color:#1a73e8">💰 가격 변동 알림</h2>'
    + '<p style="color:#666">' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') + '</p>'
    + alerts.map(a =>
        '<div style="border-left:4px solid ' + (a.diff > 0 ? '#ea4335' : '#34a853') + ';padding:12px;margin:8px 0;background:#f8f9fa">'
        + '<strong>' + a.type + ' ' + a.name + '</strong><br>'
        + formatNumber_(a.lastPrice) + '원 → <strong>' + formatNumber_(a.newPrice) + '원</strong><br>'
        + '<span style="color:' + (a.diff > 0 ? '#ea4335' : '#34a853') + '">'
        + (a.diff > 0 ? '+' : '') + formatNumber_(a.diff) + '원 (' + (a.diffPct > 0 ? '+' : '') + a.diffPct.toFixed(1) + '%)</span>'
        + '</div>'
      ).join('')
    + '<hr style="border:none;border-top:1px solid #eee;margin:20px 0">'
    + '<p style="color:#999;font-size:12px">sheet-price-alert에서 발송</p>'
    + '</div>';

  MailApp.sendEmail({
    to: CONFIG.ALERT_EMAIL,
    subject: subject,
    htmlBody: html,
    body: message
  });
}

/**
 * 텔레그램 알림
 */
function sendTelegram_(message) {
  const url = 'https://api.telegram.org/bot' + CONFIG.TELEGRAM_BOT_TOKEN + '/sendMessage';
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: CONFIG.TELEGRAM_CHAT_ID,
      text: message,
      parse_mode: 'HTML'
    }),
    muteHttpExceptions: true
  });
}

// ============================================================
// 유틸리티 & 메뉴
// ============================================================

/**
 * 커스텀 메뉴 추가
 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 가격 알림')
    .addItem('🔄 지금 가격 체크', 'checkPrices')
    .addItem('⚙️ 초기 설정', 'setup')
    .addItem('📊 대시보드 새로고침', 'refreshDashboard')
    .addItem('🗑️ 오래된 이력 삭제', 'cleanOldHistory')
    .addItem('📧 테스트 알림 발송', 'testAlert')
    .addToUi();
}

function refreshDashboard() {
  updateDashboard_(SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getActive().toast('✅ 대시보드 업데이트 완료');
}

/**
 * 오래된 이력 삭제
 */
function cleanOldHistory() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history) return;

  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - CONFIG.HISTORY_DAYS);

  const data = history.getDataRange().getValues();
  let deleteCount = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] < cutoff) {
      history.deleteRow(i + 1);
      deleteCount++;
    }
  }

  SpreadsheetApp.getActive().toast('🗑️ ' + deleteCount + '건 삭제됨');
}

/**
 * 테스트 알림
 */
function testAlert() {
  const testAlerts = [{
    name: '테스트 상품',
    newPrice: 45000,
    lastPrice: 50000,
    diff: -5000,
    diffPct: -10,
    type: '🔻 하락'
  }];
  sendAlerts_(testAlerts);
  SpreadsheetApp.getActive().toast('📧 테스트 알림 발송 완료');
}

/**
 * 수동으로 가격 추가 (API 연동용)
 */
function addTarget(name, url, rule, targetPrice) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  if (!targets) { setup(); }
  targets.appendRow([name, url, rule || '', targetPrice || '', CONFIG.DEFAULT_THRESHOLD_PCT, CONFIG.DEFAULT_THRESHOLD_ABS, '', '', '대기']);
}

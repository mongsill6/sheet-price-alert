/**
 * Sheet Price Alert - 메인 코드
 * 
 * Google Sheets 기반 가격 모니터링 및 알림 시스템
 * 이커머스 상품 가격을 자동 수집하고, 변동 시 이메일/텔레그램으로 알림을 보냅니다.
 */

// ==================== 가격 수집 ====================

/**
 * 모든 대상의 가격을 수집합니다.
 */
function collectAllPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  
  if (!targets || !history) {
    Logger.log('시트가 없습니다. 먼저 초기 설정을 실행하세요.');
    return;
  }
  
  const data = targets.getDataRange().getValues();
  const now = new Date();
  const alerts = [];
  
  for (let i = 1; i < data.length; i++) {
    const [name, url, method, rule, isOwn, currentPrice, prevPrice, targetPrice] = data[i];
    if (!url) continue;
    
    try {
      const newPrice = fetchPrice(url, method, rule);
      if (newPrice === null) {
        Logger.log(`가격 파싱 실패: ${name}`);
        continue;
      }
      
      // 시트 업데이트
      const row = i + 1;
      targets.getRange(row, 6).setValue(newPrice);           // 현재가격
      targets.getRange(row, 7).setValue(currentPrice || ''); // 이전가격
      targets.getRange(row, 9).setValue(now);                // 마지막수집
      
      // 변동 계산
      const diff = currentPrice ? newPrice - currentPrice : 0;
      const diffPct = currentPrice ? ((diff / currentPrice) * 100) : 0;
      
      // 이력 기록
      history.appendRow([now, name, newPrice, diff, Math.round(diffPct * 100) / 100]);
      
      // 알림 조건 체크
      const alert = checkAlertCondition(name, newPrice, currentPrice, targetPrice, diff, diffPct);
      if (alert) alerts.push(alert);
      
    } catch (e) {
      Logger.log(`수집 오류 [${name}]: ${e.message}`);
    }
  }
  
  // 알림 발송
  if (alerts.length > 0) {
    sendAlerts(alerts);
  }
  
  // 대시보드 갱신
  updateDashboard();
  
  Logger.log(`수집 완료: ${data.length - 1}개 대상, ${alerts.length}개 알림`);
}

/**
 * URL에서 가격을 파싱합니다.
 */
function fetchPrice(url, method, rule) {
  const options = {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'User-Agent': CONFIG.USER_AGENT },
  };
  
  const response = UrlFetchApp.fetch(url, options);
  const content = response.getContentText();
  
  switch (method) {
    case 'json':
      return parseJsonPrice(content, rule);
    case 'selector':
      return parseSelectorPrice(content, rule);
    case 'regex':
    default:
      return parseRegexPrice(content, rule);
  }
}

/**
 * 정규식으로 가격 파싱
 * rule 예: "price":\s*(\d+)  또는  <span class="price">(\d[\d,]+)
 */
function parseRegexPrice(content, rule) {
  const defaultPattern = /[\d,]+(?:\.\d+)?/;
  const pattern = rule ? new RegExp(rule) : defaultPattern;
  const match = content.match(pattern);
  if (!match) return null;
  const priceStr = (match[1] || match[0]).replace(/,/g, '');
  const price = parseFloat(priceStr);
  return isNaN(price) ? null : price;
}

/**
 * JSON 경로로 가격 파싱
 * rule 예: data.product.price  또는  items[0].salePrice
 */
function parseJsonPrice(content, rule) {
  try {
    const json = JSON.parse(content);
    if (!rule) return null;
    const keys = rule.replace(/\[(\d+)\]/g, '.$1').split('.');
    let val = json;
    for (const k of keys) {
      if (val == null) return null;
      val = val[k];
    }
    return typeof val === 'number' ? val : parseFloat(String(val).replace(/,/g, ''));
  } catch (e) {
    return null;
  }
}

/**
 * CSS 셀렉터 유사 파싱 (class/id 기반 추출)
 * rule 예: class=price  또는  id=productPrice
 */
function parseSelectorPrice(content, rule) {
  if (!rule) return null;
  const [attr, value] = rule.split('=');
  const pattern = new RegExp(`${attr}=["']?[^"']*${value}[^"']*["']?[^>]*>([^<]+)`, 'i');
  const match = content.match(pattern);
  if (!match) return null;
  const priceStr = match[1].replace(/[^\d.]/g, '');
  return priceStr ? parseFloat(priceStr) : null;
}

// ==================== 변동 감지 ====================

/**
 * 알림 조건을 체크합니다.
 */
function checkAlertCondition(name, newPrice, oldPrice, targetPrice, diff, diffPct) {
  if (!oldPrice) return null;
  
  const absDiff = Math.abs(diff);
  const absPct = Math.abs(diffPct);
  const alerts = [];
  
  // 퍼센트 기준
  if (absPct >= CONFIG.THRESHOLD_PERCENT) {
    alerts.push(diff > 0 ? '📈 가격 상승' : '📉 가격 하락');
  }
  
  // 절대값 기준
  if (absDiff >= CONFIG.THRESHOLD_ABSOLUTE) {
    alerts.push(`💰 ${absDiff.toLocaleString()}원 변동`);
  }
  
  // 목표가 도달
  if (targetPrice && newPrice <= targetPrice && oldPrice > targetPrice) {
    alerts.push('🎯 목표가 도달!');
  }
  
  if (alerts.length === 0) return null;
  
  return {
    name,
    newPrice,
    oldPrice,
    diff,
    diffPct: Math.round(diffPct * 100) / 100,
    targetPrice,
    reasons: alerts,
  };
}

// ==================== 알림 발송 ====================

/**
 * 알림을 이메일/텔레그램으로 발송합니다.
 */
function sendAlerts(alerts) {
  const message = formatAlertMessage(alerts);
  
  if (CONFIG.EMAIL_ENABLED) {
    sendEmailAlert(message, alerts);
  }
  if (CONFIG.TELEGRAM_ENABLED && CONFIG.TELEGRAM_BOT_TOKEN) {
    sendTelegramAlert(message);
  }
}

/**
 * 알림 메시지 포맷
 */
function formatAlertMessage(alerts) {
  const lines = ['🔔 가격 변동 알림\n'];
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  lines.push(`⏰ ${now}\n`);
  
  for (const a of alerts) {
    lines.push(`━━━━━━━━━━━━━━━`);
    lines.push(`📦 ${a.name}`);
    lines.push(`${a.reasons.join(' | ')}`);
    lines.push(`이전: ${a.oldPrice.toLocaleString()}원 → 현재: ${a.newPrice.toLocaleString()}원`);
    lines.push(`변동: ${a.diff > 0 ? '+' : ''}${a.diff.toLocaleString()}원 (${a.diffPct > 0 ? '+' : ''}${a.diffPct}%)`);
    if (a.targetPrice) lines.push(`🎯 목표가: ${a.targetPrice.toLocaleString()}원`);
    lines.push('');
  }
  
  return lines.join('\n');
}

/**
 * 이메일 알림 발송
 */
function sendEmailAlert(message, alerts) {
  const subject = `💰 가격 변동 알림 (${alerts.length}건)`;
  const htmlBody = message.replace(/\n/g, '<br>');
  
  MailApp.sendEmail({
    to: CONFIG.EMAIL_RECIPIENTS,
    subject: subject,
    body: message,
    htmlBody: `<div style="font-family:sans-serif;font-size:14px">${htmlBody}</div>`,
  });
}

/**
 * 텔레그램 알림 발송
 */
function sendTelegramAlert(message) {
  const url = `https://api.telegram.org/bot${CONFIG.TELEGRAM_BOT_TOKEN}/sendMessage`;
  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({
      chat_id: CONFIG.TELEGRAM_CHAT_ID,
      text: message,
      parse_mode: 'HTML',
    }),
    muteHttpExceptions: true,
  });
}

// ==================== 대시보드 ====================

/**
 * 경쟁사 vs 자사 비교 대시보드 갱신
 */
function updateDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  const dashboard = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!targets || !dashboard) return;
  
  const data = targets.getDataRange().getValues();
  
  // 자사/경쟁사 분류
  const ownProducts = {};
  const competitors = [];
  
  for (let i = 1; i < data.length; i++) {
    const [name, , , , isOwn, price] = data[i];
    if (!name || !price) continue;
    if (isOwn === true || isOwn === 'Y' || isOwn === '자사') {
      ownProducts[name] = price;
    } else {
      competitors.push({ name, price, productName: name.split('-')[0].trim() });
    }
  }
  
  // 대시보드 데이터 생성
  const rows = [];
  for (const comp of competitors) {
    const ownPrice = ownProducts[comp.productName];
    if (ownPrice) {
      const diff = ownPrice - comp.price;
      const diffPct = Math.round((diff / comp.price) * 10000) / 100;
      rows.push([comp.productName, ownPrice, comp.name, comp.price, diff, diffPct]);
    }
  }
  
  // 기존 데이터 클리어 후 입력
  if (rows.length > 0) {
    const range = dashboard.getRange(2, 1, dashboard.getMaxRows() - 1, 6);
    range.clearContent();
    dashboard.getRange(2, 1, rows.length, 6).setValues(rows);
    
    // 조건부 서식 (자사가 비싸면 빨강, 싸면 초록)
    const diffRange = dashboard.getRange(2, 5, rows.length, 1);
    diffRange.setNumberFormat('#,##0');
  }
}

// ==================== 차트 ====================

/**
 * 가격 이력 차트를 자동 생성합니다.
 */
function createPriceChart() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history) return;
  
  const data = history.getDataRange().getValues();
  if (data.length < 2) {
    SpreadsheetApp.getUi().alert('이력 데이터가 부족합니다.');
    return;
  }
  
  // 기존 차트 제거
  history.getCharts().forEach(c => history.removeChart(c));
  
  // 상품별 데이터 분리
  const products = {};
  for (let i = 1; i < data.length; i++) {
    const [date, name, price] = data[i];
    if (!products[name]) products[name] = [];
    products[name].push([date, price]);
  }
  
  // 통합 차트용 시트 데이터 구성
  const chartBuilder = history.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(history.getRange(1, 1, data.length, 1))  // 날짜
    .addRange(history.getRange(1, 3, data.length, 1))  // 가격
    .setPosition(1, 7, 0, 0)
    .setOption('title', '📊 가격 추이')
    .setOption('width', CONFIG.CHART_WIDTH)
    .setOption('height', CONFIG.CHART_HEIGHT)
    .setOption('legend', { position: 'bottom' })
    .setOption('hAxis', { title: '날짜', format: 'MM/dd' })
    .setOption('vAxis', { title: '가격 (원)', format: '#,###' });
  
  history.insertChart(chartBuilder.build());
  Logger.log('차트 생성 완료');
}

// ==================== 유틸리티 ====================

/**
 * 수동 테스트용 - 단일 URL 가격 확인
 */
function testFetchPrice() {
  const url = 'https://example.com/product';
  const price = fetchPrice(url, 'regex', '"price":\\s*(\\d+)');
  Logger.log(`가격: ${price}`);
}

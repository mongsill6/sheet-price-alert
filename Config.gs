/**
 * Sheet Price Alert - 설정 파일
 * 
 * 사용 전 아래 값을 본인 환경에 맞게 수정하세요.
 */

const CONFIG = {
  // === 시트 이름 ===
  SHEET_TARGETS: '모니터링대상',      // 모니터링 URL/API 목록
  SHEET_HISTORY: '가격이력',          // 가격 수집 이력
  SHEET_DASHBOARD: '비교대시보드',    // 경쟁사 vs 자사 비교
  
  // === 알림 설정 ===
  EMAIL_ENABLED: true,
  EMAIL_RECIPIENTS: 'your-email@gmail.com',  // 쉼표로 복수 가능
  
  TELEGRAM_ENABLED: false,
  TELEGRAM_BOT_TOKEN: '',           // @BotFather에서 발급
  TELEGRAM_CHAT_ID: '',             // 채팅 ID
  
  // === 변동 감지 기준 ===
  THRESHOLD_PERCENT: 5,             // N% 이상 변동 시 알림
  THRESHOLD_ABSOLUTE: 1000,         // N원 이상 변동 시 알림
  
  // === 수집 설정 ===
  FETCH_TIMEOUT: 10000,             // URL 요청 타임아웃 (ms)
  USER_AGENT: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
  
  // === 차트 설정 ===
  CHART_WIDTH: 800,
  CHART_HEIGHT: 400,
};

/**
 * 초기 시트 구조 생성
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 모니터링대상 시트
  let targets = ss.getSheetByName(CONFIG.SHEET_TARGETS);
  if (!targets) {
    targets = ss.insertSheet(CONFIG.SHEET_TARGETS);
    targets.getRange('A1:I1').setValues([[
      '이름', 'URL', '파싱방식', '파싱규칙', '자사여부',
      '현재가격', '이전가격', '목표가격', '마지막수집'
    ]]);
    targets.getRange('A1:I1').setFontWeight('bold').setBackground('#4285F4').setFontColor('white');
    targets.setFrozenRows(1);
    // 파싱방식 드롭다운
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['regex', 'json', 'selector'], true).build();
    targets.getRange('C2:C100').setDataValidation(rule);
  }
  
  // 가격이력 시트
  let history = ss.getSheetByName(CONFIG.SHEET_HISTORY);
  if (!history) {
    history = ss.insertSheet(CONFIG.SHEET_HISTORY);
    history.getRange('A1:E1').setValues([[
      '수집일시', '이름', '가격', '변동액', '변동률(%)'
    ]]);
    history.getRange('A1:E1').setFontWeight('bold').setBackground('#34A853').setFontColor('white');
    history.setFrozenRows(1);
  }
  
  // 비교대시보드 시트
  let dashboard = ss.getSheetByName(CONFIG.SHEET_DASHBOARD);
  if (!dashboard) {
    dashboard = ss.insertSheet(CONFIG.SHEET_DASHBOARD);
    dashboard.getRange('A1:F1').setValues([[
      '상품명', '자사가격', '경쟁사명', '경쟁사가격', '가격차이', '차이율(%)'
    ]]);
    dashboard.getRange('A1:F1').setFontWeight('bold').setBackground('#FBBC04').setFontColor('#333');
    dashboard.setFrozenRows(1);
  }
  
  SpreadsheetApp.getUi().alert('✅ 시트 구조가 생성되었습니다!');
}

/**
 * 트리거 설정 (매시간 자동 수집)
 */
function createTimeTrigger() {
  // 기존 트리거 제거
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'collectAllPrices') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('collectAllPrices')
    .timeBased()
    .everyHours(1)
    .create();
  SpreadsheetApp.getUi().alert('✅ 매시간 자동 수집 트리거가 설정되었습니다!');
}

/**
 * 커스텀 메뉴 추가
 */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('💰 가격 모니터링')
    .addItem('📋 초기 설정', 'setupSheets')
    .addItem('🔄 지금 수집', 'collectAllPrices')
    .addItem('📊 차트 생성', 'createPriceChart')
    .addItem('📈 대시보드 갱신', 'updateDashboard')
    .addSeparator()
    .addItem('⏰ 자동 수집 설정', 'createTimeTrigger')
    .addToUi();
}

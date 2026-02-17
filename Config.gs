/**
 * sheet-price-alert - 설정
 * 스크립트 속성(Script Properties)에서 설정하거나 아래 기본값 사용
 */

const CONFIG = {
  // 텔레그램 봇 설정
  TELEGRAM_BOT_TOKEN: PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN') || '',
  TELEGRAM_CHAT_ID: PropertiesService.getScriptProperties().getProperty('TELEGRAM_CHAT_ID') || '',

  // 이메일 알림 수신자 (쉼표 구분)
  ALERT_EMAIL: PropertiesService.getScriptProperties().getProperty('ALERT_EMAIL') || Session.getActiveUser().getEmail(),

  // 시트 이름
  SHEET_TARGETS: '모니터링 대상',
  SHEET_HISTORY: '가격 이력',
  SHEET_DASHBOARD: '대시보드',

  // 기본 변동 감지 기준
  DEFAULT_THRESHOLD_PCT: 5,      // 퍼센트 변동 기준 (%)
  DEFAULT_THRESHOLD_ABS: 1000,   // 절대값 변동 기준 (원)

  // 수집 간격 (분) - 트리거 설정용
  CHECK_INTERVAL_MIN: 60,

  // 가격 이력 보관 일수
  HISTORY_DAYS: 90,

  // User-Agent
  USER_AGENT: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
};

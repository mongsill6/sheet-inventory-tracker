/**
 * sheet-inventory-tracker - Config.gs
 * 설정 및 상수 정의
 */

const CONFIG = {
  // ===== 시트 이름 =====
  SHEETS: {
    DASHBOARD: '대시보드',
    INVENTORY: '재고현황',
    INBOUND: '입고기록',
    OUTBOUND: '출고기록',
    THRESHOLD: '임계치설정',
    CHANNELS: '채널배분',
    ANALYSIS: '분석'
  },

  // ===== 재고 상태 =====
  STATUS: {
    NORMAL: '정상',
    LOW: '부족',
    CRITICAL: '긴급',
    OUT_OF_STOCK: '품절'
  },

  // ===== 알림 설정 =====
  ALERT: {
    EMAIL: 'your-email@gmail.com',  // 알림 수신 이메일
    SUBJECT_PREFIX: '[재고알림]',
    CHECK_INTERVAL_HOURS: 4  // 재고 체크 주기 (시간)
  },

  // ===== 이커머스 채널 =====
  CHANNELS: ['쿠팡', '네이버', '11번가', 'G마켓', '옥션', '자사몰'],

  // ===== 대시보드 색상 =====
  COLORS: {
    HEADER: '#1a73e8',
    HEADER_TEXT: '#ffffff',
    NORMAL: '#e6f4ea',
    LOW: '#fef7e0',
    CRITICAL: '#fce8e6',
    OUT_OF_STOCK: '#f8d7da',
    BORDER: '#dadce0'
  },

  // ===== ROP 계산 =====
  ROP: {
    LEAD_TIME_DAYS: 7,        // 기본 리드타임 (일)
    SAFETY_STOCK_FACTOR: 1.5, // 안전재고 계수
    ANALYSIS_PERIOD_DAYS: 30  // 소진율 분석 기간 (일)
  }
};

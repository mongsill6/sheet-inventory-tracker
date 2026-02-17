/**
 * sheet-inventory-tracker - Code.gs
 * Google Sheets 기반 재고 관리 + 임계치 알림 시스템
 * 
 * 기능:
 * - 재고 현황 대시보드 (SKU별 수량, 위치, 상태)
 * - 임계치 설정 → 재고 부족 시 이메일 자동 발송
 * - 입출고 기록 자동화
 * - 재주문점(ROP) 자동 계산 (평균 소진율 기반)
 * - 재고 회전율 분석
 * - 이커머스 채널별 재고 배분 관리
 */

// ============================================================
// 메뉴 & 초기화
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📦 재고관리')
    .addItem('🔄 대시보드 새로고침', 'refreshDashboard')
    .addSeparator()
    .addItem('📥 입고 등록', 'showInboundDialog')
    .addItem('📤 출고 등록', 'showOutboundDialog')
    .addSeparator()
    .addItem('⚠️ 재고 알림 체크', 'checkAndAlert')
    .addItem('📊 회전율 분석', 'analyzeInventoryTurnover')
    .addItem('🔢 ROP 재계산', 'recalculateAllROP')
    .addSeparator()
    .addItem('⚙️ 초기 설정', 'initializeSheets')
    .addToUi();
}

function initializeSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  _createInventorySheet(ss);
  _createInboundSheet(ss);
  _createOutboundSheet(ss);
  _createThresholdSheet(ss);
  _createChannelsSheet(ss);
  _createAnalysisSheet(ss);
  _createDashboardSheet(ss);
  
  refreshDashboard();
  
  SpreadsheetApp.getUi().alert('✅ 초기 설정이 완료되었습니다!\n\n각 시트에 데이터를 입력한 후 대시보드를 새로고침하세요.');
}

// ============================================================
// 시트 생성
// ============================================================

function _createInventorySheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.INVENTORY);
  
  const headers = ['SKU', '상품명', '카테고리', '현재수량', '위치(창고)', '단가(원)', '상태', '최종수정일'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 120);
  
  // 데이터 유효성 - 상태 열
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([CONFIG.STATUS.NORMAL, CONFIG.STATUS.LOW, CONFIG.STATUS.CRITICAL, CONFIG.STATUS.OUT_OF_STOCK])
    .build();
  sheet.getRange(2, 7, 500).setDataValidation(statusRule);
  
  return sheet;
}

function _createInboundSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.INBOUND);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.INBOUND);
  
  const headers = ['일시', 'SKU', '상품명', '수량', '공급처', '입고단가(원)', '비고'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function _createOutboundSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.OUTBOUND);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.OUTBOUND);
  
  const headers = ['일시', 'SKU', '상품명', '수량', '출고채널', '주문번호', '비고'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function _createThresholdSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.THRESHOLD);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.THRESHOLD);
  
  const headers = ['SKU', '상품명', '최소수량(부족)', '긴급수량', '리드타임(일)', 'ROP(자동계산)', '최종알림일'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function _createChannelsSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.CHANNELS);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.CHANNELS);
  
  const headers = ['SKU', '상품명', '총재고'].concat(CONFIG.CHANNELS).concat(['미배분']);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function _createAnalysisSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.ANALYSIS);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.ANALYSIS);
  
  const headers = ['SKU', '상품명', '30일출고량', '일평균소진', '회전율', 'ROP', '예상소진일', '등급'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function _createDashboardSheet(ss) {
  let sheet = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEETS.DASHBOARD, 0);
  return sheet;
}

// ============================================================
// 입출고 처리
// ============================================================

function showInboundDialog() {
  const html = HtmlService.createHtmlOutput(`
    <style>body{font-family:sans-serif;padding:16px}label{display:block;margin:8px 0 4px;font-weight:bold}input,select{width:100%;padding:8px;box-sizing:border-box;border:1px solid #ccc;border-radius:4px}button{margin-top:16px;padding:10px 24px;background:#1a73e8;color:#fff;border:none;border-radius:4px;cursor:pointer;font-size:14px}</style>
    <h3>📥 입고 등록</h3>
    <label>SKU</label><input id="sku">
    <label>상품명</label><input id="name">
    <label>수량</label><input id="qty" type="number">
    <label>공급처</label><input id="supplier">
    <label>입고단가</label><input id="price" type="number">
    <label>비고</label><input id="note">
    <button onclick="submit()">등록</button>
    <script>
    function submit(){
      const d={sku:document.getElementById('sku').value,name:document.getElementById('name').value,qty:+document.getElementById('qty').value,supplier:document.getElementById('supplier').value,price:+document.getElementById('price').value,note:document.getElementById('note').value};
      google.script.run.withSuccessHandler(()=>{alert('입고 등록 완료!');google.script.host.close()}).processInbound(d);
    }
    </script>
  `).setWidth(400).setHeight(480);
  SpreadsheetApp.getUi().showModalDialog(html, '📥 입고 등록');
}

function showOutboundDialog() {
  const html = HtmlService.createHtmlOutput(`
    <style>body{font-family:sans-serif;padding:16px}label{display:block;margin:8px 0 4px;font-weight:bold}input,select{width:100%;padding:8px;box-sizing:border-box;border:1px solid #ccc;border-radius:4px}button{margin-top:16px;padding:10px 24px;background:#e8501a;color:#fff;border:none;border-radius:4px;cursor:pointer;font-size:14px}</style>
    <h3>📤 출고 등록</h3>
    <label>SKU</label><input id="sku">
    <label>상품명</label><input id="name">
    <label>수량</label><input id="qty" type="number">
    <label>출고채널</label><select id="channel"><option>쿠팡</option><option>네이버</option><option>11번가</option><option>G마켓</option><option>옥션</option><option>자사몰</option></select>
    <label>주문번호</label><input id="order">
    <label>비고</label><input id="note">
    <button onclick="submit()">등록</button>
    <script>
    function submit(){
      const d={sku:document.getElementById('sku').value,name:document.getElementById('name').value,qty:+document.getElementById('qty').value,channel:document.getElementById('channel').value,order:document.getElementById('order').value,note:document.getElementById('note').value};
      google.script.run.withSuccessHandler(()=>{alert('출고 등록 완료!');google.script.host.close()}).processOutbound(d);
    }
    </script>
  `).setWidth(400).setHeight(520);
  SpreadsheetApp.getUi().showModalDialog(html, '📤 출고 등록');
}

function processInbound(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inSheet = ss.getSheetByName(CONFIG.SHEETS.INBOUND);
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  
  // 입고 기록 추가
  inSheet.appendRow([new Date(), data.sku, data.name, data.qty, data.supplier, data.price, data.note]);
  
  // 재고 현황 업데이트
  _updateInventoryQty(invSheet, data.sku, data.name, data.qty);
}

function processOutbound(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const outSheet = ss.getSheetByName(CONFIG.SHEETS.OUTBOUND);
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  
  // 출고 기록 추가
  outSheet.appendRow([new Date(), data.sku, data.name, data.qty, data.channel, data.order, data.note]);
  
  // 재고 차감
  _updateInventoryQty(invSheet, data.sku, data.name, -data.qty);
  
  // 임계치 체크
  checkAndAlert();
}

function _updateInventoryQty(sheet, sku, name, delta) {
  const data = sheet.getDataRange().getValues();
  let found = false;
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === sku) {
      const newQty = (data[i][3] || 0) + delta;
      sheet.getRange(i + 1, 4).setValue(Math.max(0, newQty));
      sheet.getRange(i + 1, 8).setValue(new Date());
      _updateStatus(sheet, i + 1, Math.max(0, newQty), sku);
      found = true;
      break;
    }
  }
  
  if (!found && delta > 0) {
    sheet.appendRow([sku, name, '', delta, '', '', CONFIG.STATUS.NORMAL, new Date()]);
  }
}

function _updateStatus(sheet, row, qty, sku) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const thSheet = ss.getSheetByName(CONFIG.SHEETS.THRESHOLD);
  if (!thSheet) return;
  
  const thData = thSheet.getDataRange().getValues();
  for (let i = 1; i < thData.length; i++) {
    if (thData[i][0] === sku) {
      const minQty = thData[i][2] || 0;
      const critQty = thData[i][3] || 0;
      let status = CONFIG.STATUS.NORMAL;
      if (qty <= 0) status = CONFIG.STATUS.OUT_OF_STOCK;
      else if (qty <= critQty) status = CONFIG.STATUS.CRITICAL;
      else if (qty <= minQty) status = CONFIG.STATUS.LOW;
      sheet.getRange(row, 7).setValue(status);
      return;
    }
  }
}

// ============================================================
// 알림 시스템
// ============================================================

function checkAndAlert() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  const thSheet = ss.getSheetByName(CONFIG.SHEETS.THRESHOLD);
  
  if (!invSheet || !thSheet) return;
  
  const invData = invSheet.getDataRange().getValues();
  const thData = thSheet.getDataRange().getValues();
  
  const thresholds = {};
  for (let i = 1; i < thData.length; i++) {
    thresholds[thData[i][0]] = {
      row: i + 1,
      name: thData[i][1],
      minQty: thData[i][2],
      critQty: thData[i][3],
      lastAlert: thData[i][6]
    };
  }
  
  const alerts = [];
  
  for (let i = 1; i < invData.length; i++) {
    const sku = invData[i][0];
    const qty = invData[i][3];
    const name = invData[i][1];
    const th = thresholds[sku];
    if (!th) continue;
    
    let level = null;
    if (qty <= 0) level = '🔴 품절';
    else if (qty <= (th.critQty || 0)) level = '🟠 긴급';
    else if (qty <= (th.minQty || 0)) level = '🟡 부족';
    
    if (level) {
      alerts.push({ sku, name, qty, level, minQty: th.minQty, row: th.row });
    }
    
    // 재고 상태 동기화
    let status = CONFIG.STATUS.NORMAL;
    if (qty <= 0) status = CONFIG.STATUS.OUT_OF_STOCK;
    else if (qty <= (th.critQty || 0)) status = CONFIG.STATUS.CRITICAL;
    else if (qty <= (th.minQty || 0)) status = CONFIG.STATUS.LOW;
    invSheet.getRange(i + 1, 7).setValue(status);
  }
  
  if (alerts.length > 0) {
    _sendAlertEmail(alerts);
    const now = new Date();
    alerts.forEach(a => {
      thSheet.getRange(a.row, 7).setValue(now);
    });
  }
  
  return alerts.length;
}

function _sendAlertEmail(alerts) {
  let body = '⚠️ 재고 부족 알림\n\n';
  body += `확인 시각: ${new Date().toLocaleString('ko-KR')}\n\n`;
  
  alerts.forEach(a => {
    body += `${a.level} [${a.sku}] ${a.name}\n`;
    body += `  현재: ${a.qty}개 / 최소: ${a.minQty}개\n\n`;
  });
  
  body += `\n📋 스프레드시트: ${SpreadsheetApp.getActiveSpreadsheet().getUrl()}`;
  
  MailApp.sendEmail({
    to: CONFIG.ALERT.EMAIL,
    subject: `${CONFIG.ALERT.SUBJECT_PREFIX} ${alerts.length}건의 재고 부족 알림`,
    body: body
  });
}

// 트리거용 - 주기적 알림 체크
function scheduledAlertCheck() {
  checkAndAlert();
}

// ============================================================
// ROP (재주문점) 자동 계산
// ============================================================

function recalculateAllROP() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const outSheet = ss.getSheetByName(CONFIG.SHEETS.OUTBOUND);
  const thSheet = ss.getSheetByName(CONFIG.SHEETS.THRESHOLD);
  
  if (!outSheet || !thSheet) return;
  
  const outData = outSheet.getDataRange().getValues();
  const thData = thSheet.getDataRange().getValues();
  
  const now = new Date();
  const periodStart = new Date(now.getTime() - CONFIG.ROP.ANALYSIS_PERIOD_DAYS * 86400000);
  
  // SKU별 출고량 집계
  const consumption = {};
  for (let i = 1; i < outData.length; i++) {
    const date = new Date(outData[i][0]);
    if (date < periodStart) continue;
    const sku = outData[i][1];
    consumption[sku] = (consumption[sku] || 0) + (outData[i][3] || 0);
  }
  
  // ROP 계산 및 업데이트
  for (let i = 1; i < thData.length; i++) {
    const sku = thData[i][0];
    const leadTime = thData[i][4] || CONFIG.ROP.LEAD_TIME_DAYS;
    const totalOut = consumption[sku] || 0;
    const dailyAvg = totalOut / CONFIG.ROP.ANALYSIS_PERIOD_DAYS;
    const rop = Math.ceil(dailyAvg * leadTime * CONFIG.ROP.SAFETY_STOCK_FACTOR);
    
    thSheet.getRange(i + 1, 6).setValue(rop);
  }
  
  SpreadsheetApp.getActiveSpreadsheet().toast('ROP 재계산 완료!', '📦 재고관리');
}

// ============================================================
// 재고 회전율 분석
// ============================================================

function analyzeInventoryTurnover() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  const outSheet = ss.getSheetByName(CONFIG.SHEETS.OUTBOUND);
  const thSheet = ss.getSheetByName(CONFIG.SHEETS.THRESHOLD);
  let anaSheet = ss.getSheetByName(CONFIG.SHEETS.ANALYSIS);
  
  if (!invSheet || !outSheet) return;
  if (!anaSheet) anaSheet = _createAnalysisSheet(ss);
  
  const invData = invSheet.getDataRange().getValues();
  const outData = outSheet.getDataRange().getValues();
  
  const now = new Date();
  const periodStart = new Date(now.getTime() - CONFIG.ROP.ANALYSIS_PERIOD_DAYS * 86400000);
  
  // 출고 집계
  const consumption = {};
  for (let i = 1; i < outData.length; i++) {
    const date = new Date(outData[i][0]);
    if (date < periodStart) continue;
    const sku = outData[i][1];
    consumption[sku] = (consumption[sku] || 0) + (outData[i][3] || 0);
  }
  
  // 리드타임 가져오기
  const leadTimes = {};
  if (thSheet) {
    const thData = thSheet.getDataRange().getValues();
    for (let i = 1; i < thData.length; i++) {
      leadTimes[thData[i][0]] = thData[i][4] || CONFIG.ROP.LEAD_TIME_DAYS;
    }
  }
  
  // 분석 결과 생성
  const results = [];
  for (let i = 1; i < invData.length; i++) {
    const sku = invData[i][0];
    const name = invData[i][1];
    const currentQty = invData[i][3] || 0;
    const totalOut = consumption[sku] || 0;
    const dailyAvg = totalOut / CONFIG.ROP.ANALYSIS_PERIOD_DAYS;
    const turnover = currentQty > 0 ? (totalOut / currentQty).toFixed(2) : 'N/A';
    const leadTime = leadTimes[sku] || CONFIG.ROP.LEAD_TIME_DAYS;
    const rop = Math.ceil(dailyAvg * leadTime * CONFIG.ROP.SAFETY_STOCK_FACTOR);
    const daysLeft = dailyAvg > 0 ? Math.floor(currentQty / dailyAvg) : '∞';
    
    let grade = 'C';
    if (turnover !== 'N/A') {
      if (turnover >= 3) grade = 'A';
      else if (turnover >= 1) grade = 'B';
    }
    
    results.push([sku, name, totalOut, dailyAvg.toFixed(1), turnover, rop, daysLeft, grade]);
  }
  
  if (results.length > 0) {
    // 기존 데이터 클리어
    const lastRow = anaSheet.getLastRow();
    if (lastRow > 1) anaSheet.getRange(2, 1, lastRow - 1, 8).clearContent();
    
    anaSheet.getRange(2, 1, results.length, 8).setValues(results);
    
    // 등급별 색상
    for (let i = 0; i < results.length; i++) {
      const grade = results[i][7];
      let color = CONFIG.COLORS.NORMAL;
      if (grade === 'B') color = CONFIG.COLORS.LOW;
      else if (grade === 'C') color = CONFIG.COLORS.CRITICAL;
      anaSheet.getRange(i + 2, 8).setBackground(color);
    }
  }
  
  SpreadsheetApp.getActiveSpreadsheet().toast(`${results.length}개 SKU 분석 완료!`, '📊 회전율 분석');
}

// ============================================================
// 채널별 재고 배분
// ============================================================

function syncChannelAllocation() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  const chSheet = ss.getSheetByName(CONFIG.SHEETS.CHANNELS);
  
  if (!invSheet || !chSheet) return;
  
  const invData = invSheet.getDataRange().getValues();
  const chData = chSheet.getDataRange().getValues();
  
  // 총재고 동기화
  for (let i = 1; i < chData.length; i++) {
    const sku = chData[i][0];
    for (let j = 1; j < invData.length; j++) {
      if (invData[j][0] === sku) {
        chSheet.getRange(i + 1, 3).setValue(invData[j][3]); // 총재고
        
        // 미배분 = 총재고 - 채널합
        let allocated = 0;
        for (let c = 3; c < 3 + CONFIG.CHANNELS.length; c++) {
          allocated += chData[i][c] || 0;
        }
        chSheet.getRange(i + 1, 3 + CONFIG.CHANNELS.length + 1).setValue(invData[j][3] - allocated);
        break;
      }
    }
  }
}

// ============================================================
// 대시보드
// ============================================================

function refreshDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
  if (!dash) dash = ss.insertSheet(CONFIG.SHEETS.DASHBOARD, 0);
  
  dash.clear();
  
  const invSheet = ss.getSheetByName(CONFIG.SHEETS.INVENTORY);
  if (!invSheet || invSheet.getLastRow() < 2) {
    dash.getRange('A1').setValue('📦 재고 대시보드').setFontSize(18).setFontWeight('bold');
    dash.getRange('A3').setValue('재고현황 시트에 데이터를 입력하세요.');
    return;
  }
  
  const invData = invSheet.getDataRange().getValues();
  
  // 요약 통계
  let totalSKU = invData.length - 1;
  let totalQty = 0, normalCnt = 0, lowCnt = 0, critCnt = 0, oosCnt = 0;
  
  for (let i = 1; i < invData.length; i++) {
    totalQty += invData[i][3] || 0;
    switch (invData[i][6]) {
      case CONFIG.STATUS.LOW: lowCnt++; break;
      case CONFIG.STATUS.CRITICAL: critCnt++; break;
      case CONFIG.STATUS.OUT_OF_STOCK: oosCnt++; break;
      default: normalCnt++;
    }
  }
  
  // 헤더
  dash.getRange('A1').setValue('📦 재고 관리 대시보드').setFontSize(20).setFontWeight('bold');
  dash.getRange('A2').setValue(`최종 업데이트: ${new Date().toLocaleString('ko-KR')}`).setFontColor('#666');
  
  // 요약 카드
  const summary = [
    ['총 SKU', '총 재고수량', '✅ 정상', '⚠️ 부족', '🔴 긴급', '❌ 품절'],
    [totalSKU, totalQty, normalCnt, lowCnt, critCnt, oosCnt]
  ];
  dash.getRange(4, 1, 2, 6).setValues(summary);
  dash.getRange(4, 1, 1, 6).setFontWeight('bold').setBackground('#f1f3f4');
  dash.getRange(5, 3).setBackground(CONFIG.COLORS.NORMAL);
  dash.getRange(5, 4).setBackground(CONFIG.COLORS.LOW);
  dash.getRange(5, 5).setBackground(CONFIG.COLORS.CRITICAL);
  dash.getRange(5, 6).setBackground(CONFIG.COLORS.OUT_OF_STOCK);
  
  // 주의 필요 SKU 목록
  dash.getRange('A8').setValue('⚠️ 주의 필요 SKU').setFontSize(14).setFontWeight('bold');
  
  const alertHeaders = ['SKU', '상품명', '현재수량', '상태', '위치'];
  dash.getRange(9, 1, 1, 5).setValues([alertHeaders])
    .setBackground(CONFIG.COLORS.HEADER)
    .setFontColor(CONFIG.COLORS.HEADER_TEXT)
    .setFontWeight('bold');
  
  let alertRow = 10;
  for (let i = 1; i < invData.length; i++) {
    const status = invData[i][6];
    if (status && status !== CONFIG.STATUS.NORMAL) {
      dash.getRange(alertRow, 1, 1, 5).setValues([[
        invData[i][0], invData[i][1], invData[i][3], status, invData[i][4]
      ]]);
      
      let bgColor = CONFIG.COLORS.LOW;
      if (status === CONFIG.STATUS.CRITICAL) bgColor = CONFIG.COLORS.CRITICAL;
      else if (status === CONFIG.STATUS.OUT_OF_STOCK) bgColor = CONFIG.COLORS.OUT_OF_STOCK;
      dash.getRange(alertRow, 1, 1, 5).setBackground(bgColor);
      alertRow++;
    }
  }
  
  if (alertRow === 10) {
    dash.getRange(10, 1).setValue('모든 재고가 정상입니다! 🎉');
  }
  
  // 열 너비 조정
  dash.setColumnWidths(1, 6, 130);
  
  // 채널 배분 동기화
  syncChannelAllocation();
  
  ss.toast('대시보드가 업데이트되었습니다!', '📦 재고관리');
}

// ============================================================
// 트리거 설정
// ============================================================

function setupTriggers() {
  // 기존 트리거 제거
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  
  // 주기적 재고 체크 (매 4시간)
  ScriptApp.newTrigger('scheduledAlertCheck')
    .timeBased()
    .everyHours(CONFIG.ALERT.CHECK_INTERVAL_HOURS)
    .create();
  
  // 매일 아침 대시보드 새로고침
  ScriptApp.newTrigger('refreshDashboard')
    .timeBased()
    .atHour(9)
    .everyDays(1)
    .create();
  
  // 매주 월요일 ROP 재계산
  ScriptApp.newTrigger('recalculateAllROP')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8)
    .create();
}

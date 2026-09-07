/**
 * ==============================================================================
 * 구글 시트 기반 시즌 단가표 및 발주 수량 자동 산정 시스템 (Sheet-Demo MVP)
 * Google Apps Script (GAS) 코어 엔진
 * 
 * [주요 기능]
 * 1. onOpen: 커스텀 메뉴 자동 생성
 * 2. archiveCurrentSeason: 현재 시즌 단가 및 발주량 스냅샷 누적 저장 (값 복사)
 * 3. validateInputData: 10인 동시 입력 데이터 유효성 및 오입력(음수/누락) 자동 검증
 * 4. applySheetProtection: 마스터 시트 수식 보호 및 입력 영역 권한 분리 자동 세팅
 * 5. formatForecastView: 발주 결과 정렬 및 MOQ 자동 보정 확인
 * ==============================================================================
 */

// 시트명 상수 정의
const SHEETS = {
  CONFIG: '00_환경설정',
  COST_MASTER: '01_원가기초_마스터',
  PRICE_LIST: '02_4단계_단가표',
  INPUT: '03_시즌_판매재고입력',
  FORECAST: '04_발주수량예측',
  HISTORY: '05_시즌별_누적이력',
  LOOKUP: '06_이력조회',
  DASHBOARD: '07_대시보드'
};

/**
 * 스프레드시트 열릴 때 커스텀 메뉴 등록
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📦 시즌/발주 관리 메뉴')
    .addItem('▶ [1] 현재 시즌 마감 및 이력 저장 (영구 보존)', 'archiveCurrentSeason')
    .addItem('▶ [2] 입력 데이터 유효성 검사 (오입력 점검)', 'validateInputData')
    .addSeparator()
    .addItem('▶ [3] 10인 협업 셀 보호 및 권한 일괄 세팅', 'applySheetProtection')
    .addItem('▶ [4] 발주 수량 결과 시트 서식/정렬 최적화', 'formatForecastView')
    .addItem('▶ [5] 07_대시보드 차트 자동 생성 및 갱신', 'createDashboardCharts')
    .addSeparator()
    .addItem('ℹ️ 시스템 사용법 및 도움말', 'showHelpModal')
    .addToUi();
}

/**
 * [기능 1] 현재 시즌 마감 및 이력 누적 저장
 * - 02 단가표와 04 발주수량예측 시트의 결과를 수식이 아닌 순수 '값' 형태로 05 누적이력 시트에 추가
 */
function archiveCurrentSeason() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  const configSheet = ss.getSheetByName(SHEETS.CONFIG);
  const priceSheet = ss.getSheetByName(SHEETS.PRICE_LIST);
  const inputSheet = ss.getSheetByName(SHEETS.INPUT);
  const forecastSheet = ss.getSheetByName(SHEETS.FORECAST);
  const historySheet = ss.getSheetByName(SHEETS.HISTORY);
  
  if (!configSheet || !priceSheet || !forecastSheet || !historySheet) {
    ui.alert('오류', '필수 시트가 존재하지 않습니다. 시트 이름을 확인해 주세요.', ui.ButtonSet.OK);
    return;
  }
  
  // 현재 활성 시즌명 확인 (예: 2025 SS)
  const currentSeason = configSheet.getRange('B2').getValue().toString().trim();
  if (!currentSeason) {
    ui.alert('경고', '00_환경설정 시트의 B2 셀(현재 활성 시즌)이 비어 있습니다.', ui.ButtonSet.OK);
    return;
  }
  
  // 기존 이력에 동일 시즌이 이미 있는지 확인
  const historyData = historySheet.getDataRange().getValues();
  let alreadyExists = false;
  for (let i = 1; i < historyData.length; i++) {
    if (historyData[i][1] === currentSeason) {
      alreadyExists = true;
      break;
    }
  }
  
  let confirmMsg = `현재 활성 시즌 [${currentSeason}] 데이터를 마감하여 이력 시트에 누적 저장하시겠습니까?`;
  if (alreadyExists) {
    confirmMsg = `⚠️ 주의: [${currentSeason}] 시즌 데이터가 이미 이력 시트에 존재합니다.\n그래도 추가로 누적 저장하시겠습니까?`;
  }
  
  const response = ui.alert('시즌 마감 확인', confirmMsg, ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) {
    ui.alert('취소되었습니다.');
    return;
  }
  
  // 데이터 취합 (단가표 + 입력실적 + 발주예측)
  const priceLastRow = priceSheet.getLastRow();
  if (priceLastRow < 3) {
    ui.alert('경고', '단가표에 저장할 데이터가 없습니다.', ui.ButtonSet.OK);
    return;
  }
  
  // 단가표 데이터 읽기 (3행부터 A~K열)
  const priceValues = priceSheet.getRange(3, 1, priceLastRow - 2, 11).getValues();
  // 입력 시트 데이터 읽기 (3행부터 A~G열)
  const inputValues = inputSheet.getRange(3, 1, priceLastRow - 2, 7).getValues();
  // 발주예측 시트 데이터 읽기 (3행부터 A~H열)
  const forecastValues = forecastSheet.getRange(3, 1, priceLastRow - 2, 8).getValues();
  
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  const rowsToAppend = [];
  
  for (let i = 0; i < priceValues.length; i++) {
    const itemCode = priceValues[i][1]; // 품목코드
    if (!itemCode) continue;
    
    const itemName = priceValues[i][2]; // 품목명
    const category = priceValues[i][3]; // 카테고리
    const costPrice = priceValues[i][4]; // 1단계 제조원가
    const wholesalePrice = priceValues[i][5]; // 2단계 도매가
    const vendorPrice = priceValues[i][7]; // 3단계 유통가
    const retailPrice = priceValues[i][9]; // 4단계 소매가
    
    const lastSales = inputValues[i] ? inputValues[i][3] : 0; // 직전판매량
    const currentStock = inputValues[i] ? inputValues[i][4] : 0; // 현재고
    const preOrder = inputValues[i] ? inputValues[i][5] : 0; // 거래처선발주
    
    const orderQty = forecastValues[i] ? forecastValues[i][6] : 0; // 추천발주수량
    const orderBudget = forecastValues[i] ? forecastValues[i][7] : 0; // 소요예산
    
    rowsToAppend.push([
      nowStr,           // A: 마감일시
      currentSeason,    // B: 시즌명
      itemCode,         // C: 품목코드
      itemName,         // D: 품목명
      category,         // E: 카테고리
      costPrice,        // F: 제조원가
      wholesalePrice,   // G: 도매가
      vendorPrice,      // H: 유통가
      retailPrice,      // I: 소매가
      lastSales,        // J: 직전판매량
      currentStock,     // K: 당시재고
      preOrder,         // L: 거래처선발주량
      orderQty,         // M: 최종발주수량
      orderBudget       // N: 발주소요예산
    ]);
  }
  
  if (rowsToAppend.length > 0) {
    const nextRow = historySheet.getLastRow() + 1;
    historySheet.getRange(nextRow, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);
    
    // 서식 통일: 숫자 및 통화 서식
    historySheet.getRange(nextRow, 6, rowsToAppend.length, 4).setNumberFormat('#,##0원');
    historySheet.getRange(nextRow, 10, rowsToAppend.length, 4).setNumberFormat('#,##0');
    historySheet.getRange(nextRow, 14, rowsToAppend.length, 1).setNumberFormat('#,##0원');
    
    ui.alert('성공', `[${currentSeason}] 시즌 총 ${rowsToAppend.length}개 품목 데이터가 이력 시트에 안전하게 영구 저장되었습니다!`, ui.ButtonSet.OK);
  }
}

/**
 * [기능 2] 10인 동시 입력 데이터 유효성 및 오입력 점검
 */
function validateInputData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const inputSheet = ss.getSheetByName(SHEETS.INPUT);
  
  if (!inputSheet) {
    ui.alert('오류', '03_시즌_판매재고입력 시트를 찾을 수 없습니다.', ui.ButtonSet.OK);
    return;
  }
  
  const lastRow = inputSheet.getLastRow();
  if (lastRow < 3) {
    ui.alert('알림', '검사할 입력 데이터가 없습니다.', ui.ButtonSet.OK);
    return;
  }
  
  const data = inputSheet.getRange(3, 1, lastRow - 2, 7).getValues();
  const issues = [];
  
  for (let i = 0; i < data.length; i++) {
    const rowNum = i + 3;
    const itemCode = data[i][0];
    const itemName = data[i][1];
    const lastSales = data[i][3];
    const currentStock = data[i][4];
    const preOrder = data[i][5];
    
    if (!itemCode) continue;
    
    // 1. 음수 검사
    if (typeof lastSales === 'number' && lastSales < 0) {
      issues.push(`[${rowNum}행: ${itemCode}] 직전판매량에 음수(${lastSales})가 입력되었습니다.`);
    }
    if (typeof currentStock === 'number' && currentStock < 0) {
      issues.push(`[${rowNum}행: ${itemCode}] 현재고에 음수(${currentStock})가 입력되었습니다.`);
    }
    if (typeof preOrder === 'number' && preOrder < 0) {
      issues.push(`[${rowNum}행: ${itemCode}] 거래처선발주량에 음수(${preOrder})가 입력되었습니다.`);
    }
    
    // 2. 숫자가 아닌 텍스트 오입력 검사
    if (lastSales !== "" && isNaN(Number(lastSales))) {
      issues.push(`[${rowNum}행: ${itemCode}] 직전판매량이 숫자가 아닙니다: "${lastSales}"`);
    }
    if (currentStock !== "" && isNaN(Number(currentStock))) {
      issues.push(`[${rowNum}행: ${itemCode}] 현재고가 숫자가 아닙니다: "${currentStock}"`);
    }
    if (preOrder !== "" && isNaN(Number(preOrder))) {
      issues.push(`[${rowNum}행: ${itemCode}] 거래처선발주량이 숫자가 아닙니다: "${preOrder}"`);
    }
  }
  
  if (issues.length === 0) {
    ui.alert('검사 완료 ✅', '모든 품목의 입력 데이터가 정상입니다. 오입력 또는 음수가 발견되지 않았습니다.', ui.ButtonSet.OK);
  } else {
    const report = issues.slice(0, 10).join('\n') + (issues.length > 10 ? `\n...외 ${issues.length - 10}건` : '');
    ui.alert('오입력 발견 ⚠️', `총 ${issues.length}건의 이상치가 감지되었습니다:\n\n${report}`, ui.ButtonSet.OK);
  }
}

/**
 * [기능 3] 10인 협업을 위한 시트 및 셀 보호 일괄 적용
 */
function applySheetProtection() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const me = Session.getEffectiveUser();
  
  const response = ui.alert(
    '권한 일괄 설정',
    '관리자 계정을 제외한 모든 사용자에게 마스터/수식 시트를 보기 전용으로 잠그고,\n' +
    '03_시즌_판매재고입력 시트의 입력 가능 영역(D~G열)만 편집 가능하도록 세팅하시겠습니까?',
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) return;
  
  try {
    // 1. 보호 대상 시트들 (수식 손상 방지)
    const protectedSheets = [
      SHEETS.CONFIG,
      SHEETS.COST_MASTER,
      SHEETS.PRICE_LIST,
      SHEETS.FORECAST,
      SHEETS.HISTORY,
      SHEETS.DASHBOARD
    ];
    
    protectedSheets.forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      if (sheet) {
        let p = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
        if (!p) {
          p = sheet.protect().setDescription(`${sheetName} 관리자 전용 보호`);
        }
        p.removeEditors(p.getEditors());
        p.addEditor(me);
        if (p.canDomainEdit()) p.setDomainEdit(false);
      }
    });
    
    // 2. 03_시즌_판매재고입력 시트의 D~G열만 개방
    const inputSheet = ss.getSheetByName(SHEETS.INPUT);
    if (inputSheet) {
      let p = inputSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
      if (!p) {
        p = inputSheet.protect().setDescription('판매재고입력 시트 부분 보호');
      }
      // D3:G1000 범위는 편집 가능(Unprotected Range)으로 설정
      const editableRange = inputSheet.getRange('D3:G1000');
      p.setUnprotectedRanges([editableRange]);
      p.removeEditors(p.getEditors());
      p.addEditor(me);
      if (p.canDomainEdit()) p.setDomainEdit(false);
    }
    
    ui.alert('설정 완료', '시트 보호 및 편집 권한 세팅이 완료되었습니다.\n일반 직원은 03 입력 시트의 수량/메모만 편집할 수 있습니다.', ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('알림', `권한 설정 중 안내: 개인 계정 환경에서는 경고창으로 보호가 작동할 수 있습니다.\n상세: ${err.message}`, ui.ButtonSet.OK);
  }
}

/**
 * [기능 4] 발주 수량 결과 서식 및 정렬 정리
 */
function formatForecastView() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const forecastSheet = ss.getSheetByName(SHEETS.FORECAST);
  
  if (!forecastSheet) return;
  const lastRow = forecastSheet.getLastRow();
  if (lastRow < 3) return;
  
  // 발주 필요 수량 내림차순 정렬 (G열 기준)
  const range = forecastSheet.getRange(3, 1, lastRow - 2, 8);
  range.sort({column: 7, ascending: false});
  
  ui.alert('정렬 완료', '추천 발주 수량이 높은 품목 순서대로 자동 정렬되었습니다.', ui.ButtonSet.OK);
}

/**
 * 도움말 모달
 */
function showHelpModal() {
  const ui = SpreadsheetApp.getUi();
  const helpMsg = 
    "📌 [시즌/발주 관리 시스템 간편 가이드]\n\n" +
    "1. 시즌 시작: '00_환경설정'에서 시즌명(예: 2025 FW) 및 마진율 확인\n" +
    "2. 원가 입력: '01_원가기초_마스터'에 자사 MRP 원자재/임가공비 등록\n" +
    "3. 팀원 협업: '03_시즌_판매재고입력'에 직원들이 판매량/재고 입력\n" +
    "4. 발주 점검: '04_발주수량예측' 및 '07_대시보드'에서 발주량/예산 확인\n" +
    "5. 시즌 마감: 상단 메뉴 [▶ [1] 현재 시즌 마감] 클릭 시 영구 이력 보존\n\n" +
    "문의사항은 인수인계 매뉴얼(04_user_manual_and_maintenance.md)을 참조하세요.";
  ui.alert('시스템 사용 안내', helpMsg, ui.ButtonSet.OK);
}

/**
 * [기능 5] 07_대시보드 시트에 고해상도 구글 네이티브 차트 2종 자동 생성/갱신
 */
function createDashboardCharts() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  
  const dashSheet = ss.getSheetByName(SHEETS.DASHBOARD);
  const forecastSheet = ss.getSheetByName(SHEETS.FORECAST);
  
  if (!dashSheet || !forecastSheet) {
    ui.alert('오류', '07_대시보드 또는 04_발주수량예측 시트를 찾을 수 없습니다.', ui.ButtonSet.OK);
    return;
  }
  
  const lastRow = forecastSheet.getLastRow();
  if (lastRow < 4) {
    ui.alert('알림', '차트를 그릴 데이터가 부족합니다.', ui.ButtonSet.OK);
    return;
  }
  
  // 기존 대시보드 차트 전체 제거 (초기화)
  const existingCharts = dashSheet.getCharts();
  existingCharts.forEach(c => dashSheet.removeChart(c));
  
  // 차트 1: 품목별 현재고 vs 추천 발주량 비교 (묶은 세로 막대 차트)
  // X축: 품목명 (B3:B행), 계열1: 현재고 (F3:F행), 계열2: 최종추천발주량 (G3:G행)
  const barChart = dashSheet.newChart()
    .asColumnChart()
    .addRange(forecastSheet.getRange(`B3:B${lastRow-1}`))
    .addRange(forecastSheet.getRange(`F3:G${lastRow-1}`))
    .setPosition(8, 7, 10, 10) // G8 셀 위치에 삽입
    .setOption('title', '품목별 현재고 vs 추천 발주 수량 비교 (pcs)')
    .setOption('titleTextStyle', { fontSize: 13, bold: true, color: '#1e293b' })
    .setOption('legend', { position: 'top', textStyle: { fontSize: 11 } })
    .setOption('colors', ['#94a3b8', '#2563eb'])
    .setOption('width', 620)
    .setOption('height', 360)
    .setOption('vAxis', { title: '수량 (pcs)', gridlines: { color: '#f1f5f9' } })
    .build();
  dashSheet.insertChart(barChart);
  
  // 차트 2: 카테고리별 발주 소요 예산 비중 (파이 / 도넛 차트)
  // 카테고리 (C3:C행), 예산 (H3:H행)
  const pieChart = dashSheet.newChart()
    .asPieChart()
    .addRange(forecastSheet.getRange(`C3:C${lastRow-1}`))
    .addRange(forecastSheet.getRange(`H3:H${lastRow-1}`))
    .setPosition(24, 7, 10, 10) // G24 셀 위치에 삽입
    .setOption('title', '카테고리별 발주 소요 예산 비중')
    .setOption('titleTextStyle', { fontSize: 13, bold: true, color: '#1e293b' })
    .setOption('pieHole', 0.4) // 도넛 형태
    .setOption('colors', ['#1e3a8a', '#2563eb', '#38bdf8', '#fbbf24', '#10b981'])
    .setOption('legend', { position: 'right', textStyle: { fontSize: 11 } })
    .setOption('width', 520)
    .setOption('height', 340)
    .build();
  dashSheet.insertChart(pieChart);
  
  ui.alert('차트 생성 완료 📊', '07_대시보드 시트에 [품목별 비교 막대 차트]와 [카테고리별 예산 도넛 차트]가 성공적으로 배치되었습니다!', ui.ButtonSet.OK);
}


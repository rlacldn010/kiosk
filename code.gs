/**
 * ===================================================================
 *  키오스크 주문 시스템 - Google Apps Script 백엔드 (v2)
 * ===================================================================
 *
 * [설치 방법]
 * 1. sheet.google.com 에서 새 스프레드시트 생성 (이름 예: "키오스크 DB")
 *    (이미 쓰던 시트가 있다면 그대로 사용해도 됩니다 - 아래 코드가 기존 시트를
 *     자동으로 새 구조에 맞게 업그레이드합니다.)
 * 2. 상단 메뉴 [확장 프로그램] > [Apps Script] 클릭
 * 3. 기존 코드를 모두 지우고 이 파일 내용 전체를 붙여넣기
 * 4. 저장(디스크 아이콘) 후, 함수 선택 드롭다운에서 "setup" 선택 → 실행(▶) 버튼 클릭
 *    - 최초 실행 시 권한 승인 창이 뜨면 "고급" > "이동(안전하지 않음)" > 허용 진행
 *      (이번 버전은 사진을 구글 드라이브에 저장하기 때문에 드라이브 권한도 추가로 승인해야 합니다)
 *    - 이 작업으로 Categories / Menu / Orders 시트가 자동 생성(또는 업그레이드)되고
 *      샘플 메뉴가 들어갑니다
 * 5. 우측 상단 [배포] > [새 배포]
 *    - 유형 선택(톱니바퀴): "웹 앱"
 *    - 설명: 아무거나 입력
 *    - 실행 계정: "나(본인 이메일)"
 *    - 액세스 권한: "액세스 권한이 있는 사용자: 전체" (★ 반드시 "전체"로 설정해야 키오스크에서 접속 가능)
 *    - [배포] 클릭 → 나오는 웹 앱 URL(https://script.google.com/macros/s/....../exec) 을 복사
 * 6. 이 URL을 키오스크 화면과 관리자 화면 최초 실행 시 "구글 앱스크립트 URL" 입력창에 붙여넣기
 *
 * [기존에 쓰던 URL이 있다면]
 * - 새로 배포하지 않아도 됩니다. [배포] > [배포 관리] > 연필(수정) 아이콘 > 버전: "새 버전" 선택
 *   후 [배포]만 하면, 기존 웹 앱 URL 그대로 새 코드가 반영됩니다.
 *   (반드시 "새 버전"으로 재배포해야 수정사항이 실제 URL에 반영됩니다)
 *
 * [관리자 비밀번호]
 * - 최초에는 비밀번호가 "0000" 으로 설정되어 있습니다.
 * - 관리자 화면 > 설정 탭에서 현재 비밀번호(처음엔 0000)를 입력하고 새 비밀번호로 바꿀 수 있습니다.
 *
 * [메뉴 사진]
 * - 관리자 화면에서 "사진 선택" 버튼으로 내 컴퓨터의 사진 파일을 올리면, 이 스크립트가
 *   자동으로 구글 드라이브에 "키오스크 메뉴사진" 폴더를 만들어 저장하고, 링크가 있는
 *   사람은 누구나 볼 수 있도록 공유 설정한 뒤 그 주소를 메뉴에 저장합니다.
 *
 * [스탬프 리워드 설정]
 * - 관리자 화면 > 설정 탭에서 "목표 개수"와 "리워드 내용"을 입력하면, 키오스크에서 손님이
 *   휴대폰 번호를 입력했을 때 현재 적립 개수와 함께 리워드까지 몇 개 남았는지 자동으로 보여줍니다.
 * ===================================================================
 */

var SHEET_CATEGORIES = 'Categories';
var SHEET_MENU = 'Menu';
var SHEET_ORDERS = 'Orders';
var DRIVE_FOLDER_NAME = '키오스크 메뉴사진';
var DEFAULT_ADMIN_PASSWORD = '0000';
var DEFAULT_REWARD_STAMP_COUNT = '10';

// ------------------------------------------------------------------
// 진입점 (웹 요청 처리)
// ------------------------------------------------------------------

function doGet(e) {
  var action = e.parameter.action;
  try {
    ensureSheets_();
    if (action === 'menu') return jsonOut_(getMenuData_());
    if (action === 'orders') return jsonOut_(getPendingOrders_());
    if (action === 'allOrders') return jsonOut_(getRecentOrders_(50));
    if (action === 'ping') return jsonOut_({ ok: true, message: '연결 성공' });
    if (action === 'settings') return jsonOut_(getPublicSettings_());
    if (action === 'stampList') return jsonOut_(getStampList_());
    if (action === 'stamp') return jsonOut_(getStampDetail_(e.parameter.phone));
    return jsonOut_({ error: '알 수 없는 action: ' + action });
  } catch (err) {
    return jsonOut_({ error: String(err) });
  }
}

function doPost(e) {
  try {
    ensureSheets_();
    var body = JSON.parse(e.postData.contents);
    var action = body.action;
    if (action === 'placeOrder') return jsonOut_(placeOrder_(body.items, body.total, body.memo, body.phone));
    if (action === 'confirmOrder') return jsonOut_(confirmOrder_(body.orderNumber));
    if (action === 'saveMenu') return jsonOut_(saveMenu_(body.categories, body.items));
    if (action === 'deleteOrder') return jsonOut_(deleteOrder_(body.orderNumber));
    if (action === 'deleteAllOrders') return jsonOut_(deleteAllOrders_());
    if (action === 'checkPassword') return jsonOut_(checkPassword_(body.password));
    if (action === 'saveSettings') return jsonOut_(saveSettings_(body.currentPassword, body.settings));
    if (action === 'uploadImage') return jsonOut_(uploadImage_(body.filename, body.mimeType, body.dataBase64));
    return jsonOut_({ error: '알 수 없는 action: ' + action });
  } catch (err) {
    return jsonOut_({ error: String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ------------------------------------------------------------------
// 초기 세팅 (시트/헤더/샘플데이터 생성 및 기존 시트 업그레이드)
// ------------------------------------------------------------------

function setup() {
  ensureSheets_();
}

function ensureSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var catSheet = ss.getSheetByName(SHEET_CATEGORIES);
  if (!catSheet) {
    catSheet = ss.insertSheet(SHEET_CATEGORIES);
    catSheet.appendRow(['CategoryID', 'Name', 'SortOrder']);
    catSheet.appendRow(['cat1', '버거', 1]);
    catSheet.appendRow(['cat2', '사이드', 2]);
    catSheet.appendRow(['cat3', '음료', 3]);
  }

  var menuSheet = ss.getSheetByName(SHEET_MENU);
  if (!menuSheet) {
    menuSheet = ss.insertSheet(SHEET_MENU);
    menuSheet.appendRow(['ItemID', 'CategoryID', 'Name', 'Price', 'SoldOut', 'SortOrder', 'ImageUrl', 'HasOptions', 'OptionsJSON', 'Description']);
    menuSheet.appendRow(['item1', 'cat1', '치즈버거', 5900, false, 1, '', false, '[]', '']);
    menuSheet.appendRow(['item2', 'cat1', '불고기버거', 6500, false, 2, '', false, '[]', '']);
    menuSheet.appendRow(['item3', 'cat2', '감자튀김', 2500, false, 1, '', false, '[]', '']);
    menuSheet.appendRow(['item4', 'cat2', '너겟(6조각)', 3500, false, 2, '', false, '[]', '']);
    menuSheet.appendRow(['item5', 'cat3', '콜라', 2000, false, 1, '', false, '[]', '']);
    menuSheet.appendRow(['item6', 'cat3', '사이다', 2000, false, 2, '', false, '[]', '']);
  } else {
    migrateMenuSheet_(menuSheet);
  }

  var orderSheet = ss.getSheetByName(SHEET_ORDERS);
  if (!orderSheet) {
    orderSheet = ss.insertSheet(SHEET_ORDERS);
    orderSheet.appendRow(['OrderNumber', 'Phone', 'ItemsJSON', 'Total', 'Memo', 'Status', 'CreatedAt']);
  } else {
    migrateOrdersSheet_(orderSheet);
  }
  // Phone 컬럼을 텍스트 서식으로 고정 (안 그러면 숫자로 인식되어 앞자리 0이 사라짐)
  orderSheet.getRange('B2:B').setNumberFormat('@');

  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('adminPassword') === null) props.setProperty('adminPassword', DEFAULT_ADMIN_PASSWORD);
  if (props.getProperty('shopName') === null) props.setProperty('shopName', '주문하기');
  if (props.getProperty('logoUrl') === null) props.setProperty('logoUrl', '');
  if (props.getProperty('rewardStampCount') === null) props.setProperty('rewardStampCount', DEFAULT_REWARD_STAMP_COUNT);
  if (props.getProperty('rewardName') === null) props.setProperty('rewardName', '');
}

// 예전 버전 시트(사진/옵션 컬럼 없음)를 새 구조로 업그레이드
function migrateMenuSheet_(menuSheet) {
  var lastCol = menuSheet.getLastColumn();
  var header = lastCol ? menuSheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
  var needed = ['ImageUrl', 'HasOptions', 'OptionsJSON', 'Description'];
  needed.forEach(function (colName) {
    if (header.indexOf(colName) === -1) {
      menuSheet.insertColumnAfter(menuSheet.getLastColumn());
      menuSheet.getRange(1, menuSheet.getLastColumn()).setValue(colName);
      header.push(colName);
    }
  });
}

// 예전 버전 시트(휴대폰 번호 컬럼 없음)를 새 구조로 업그레이드
function migrateOrdersSheet_(orderSheet) {
  var lastCol = orderSheet.getLastColumn();
  if (lastCol === 0) {
    orderSheet.appendRow(['OrderNumber', 'Phone', 'ItemsJSON', 'Total', 'Memo', 'Status', 'CreatedAt']);
    return;
  }
  var header = orderSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('Phone') === -1) {
    // 예전 순서: OrderNumber, ItemsJSON, Total, Memo, Status, CreatedAt
    orderSheet.insertColumnBefore(2);
    orderSheet.getRange(1, 2).setValue('Phone');
    // 기존 주문들은 Phone 이 비어있는 채로 유지됩니다 (과거 주문이라 번호가 없었으므로 정상입니다)
  }
}

// ------------------------------------------------------------------
// 메뉴 / 카테고리
// ------------------------------------------------------------------

function getMenuData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var catRows = ss.getSheetByName(SHEET_CATEGORIES).getDataRange().getValues();
  var categories = [];
  for (var i = 1; i < catRows.length; i++) {
    var r = catRows[i];
    if (!r[0]) continue;
    categories.push({ id: String(r[0]), name: String(r[1]), sortOrder: Number(r[2]) || 0 });
  }
  categories.sort(function (a, b) { return a.sortOrder - b.sortOrder; });

  var menuRows = ss.getSheetByName(SHEET_MENU).getDataRange().getValues();
  var items = [];
  for (var j = 1; j < menuRows.length; j++) {
    var m = menuRows[j];
    if (!m[0]) continue;
    items.push({
      id: String(m[0]),
      categoryId: String(m[1]),
      name: String(m[2]),
      price: Number(m[3]) || 0,
      soldOut: m[4] === true || m[4] === 'TRUE' || m[4] === 'true',
      sortOrder: Number(m[5]) || 0,
      imageUrl: m[6] ? String(m[6]) : '',
      hasOptions: m[7] === true || m[7] === 'TRUE' || m[7] === 'true',
      options: safeParse_(m[8]),
      description: m[9] ? String(m[9]) : ''
    });
  }
  items.sort(function (a, b) { return a.sortOrder - b.sortOrder; });

  return { categories: categories, items: items };
}

function saveMenu_(categories, items) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var catSheet = ss.getSheetByName(SHEET_CATEGORIES);
  catSheet.clear();
  catSheet.appendRow(['CategoryID', 'Name', 'SortOrder']);
  (categories || []).forEach(function (c, idx) {
    catSheet.appendRow([c.id, c.name, idx + 1]);
  });

  var menuSheet = ss.getSheetByName(SHEET_MENU);
  menuSheet.clear();
  menuSheet.appendRow(['ItemID', 'CategoryID', 'Name', 'Price', 'SoldOut', 'SortOrder', 'ImageUrl', 'HasOptions', 'OptionsJSON', 'Description']);
  (items || []).forEach(function (m, idx) {
    menuSheet.appendRow([
      m.id, m.categoryId, m.name, m.price, !!m.soldOut, idx + 1,
      m.imageUrl || '', !!m.hasOptions, JSON.stringify(m.options || []), m.description || ''
    ]);
  });

  return { ok: true, savedAt: new Date().toISOString() };
}

// ------------------------------------------------------------------
// 사진 업로드 (구글 드라이브)
// ------------------------------------------------------------------

function uploadImage_(filename, mimeType, dataBase64) {
  if (!dataBase64) return { ok: false, error: '이미지 데이터가 없습니다.' };
  try {
    var folder = getOrCreateImageFolder_();
    var bytes = Utilities.base64Decode(dataBase64);
    var safeName = filename || ('menu_' + Date.now() + '.jpg');
    var blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', safeName);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    var fileId = file.getId();
    var url = 'https://lh3.googleusercontent.com/d/' + fileId;
    return { ok: true, url: url, fileId: fileId };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

function getOrCreateImageFolder_() {
  var folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

// ------------------------------------------------------------------
// 설정 (상점이름 / 로고 / 관리자 비밀번호 / 스탬프 리워드)
// ------------------------------------------------------------------

function getPublicSettings_() {
  var props = PropertiesService.getScriptProperties();
  return {
    shopName: props.getProperty('shopName') || '주문하기',
    logoUrl: props.getProperty('logoUrl') || '',
    rewardStampCount: Number(props.getProperty('rewardStampCount') || DEFAULT_REWARD_STAMP_COUNT) || 0,
    rewardName: props.getProperty('rewardName') || ''
  };
}

function checkPassword_(password) {
  var props = PropertiesService.getScriptProperties();
  var stored = props.getProperty('adminPassword') || DEFAULT_ADMIN_PASSWORD;
  return { ok: String(password) === String(stored) };
}

function saveSettings_(currentPassword, settings) {
  var props = PropertiesService.getScriptProperties();
  var stored = props.getProperty('adminPassword') || DEFAULT_ADMIN_PASSWORD;
  if (String(currentPassword || '') !== String(stored)) {
    return { ok: false, error: '현재 비밀번호가 일치하지 않습니다.' };
  }
  settings = settings || {};
  if (typeof settings.shopName === 'string') props.setProperty('shopName', settings.shopName);
  if (typeof settings.logoUrl === 'string') props.setProperty('logoUrl', settings.logoUrl);
  if (settings.adminPassword) props.setProperty('adminPassword', String(settings.adminPassword));
  if (settings.rewardStampCount !== undefined && settings.rewardStampCount !== null && String(settings.rewardStampCount) !== '') {
    props.setProperty('rewardStampCount', String(Number(settings.rewardStampCount) || 0));
  }
  if (typeof settings.rewardName === 'string') props.setProperty('rewardName', settings.rewardName);
  return { ok: true };
}

// ------------------------------------------------------------------
// 주문
// ------------------------------------------------------------------

function placeOrder_(items, total, memo, phone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orderSheet = ss.getSheetByName(SHEET_ORDERS);

  var orderNumber = generateOrderNumber_();
  var normalizedPhone = normalizePhone_(phone);
  orderSheet.appendRow([
    orderNumber,
    normalizedPhone,
    JSON.stringify(items || []),
    Number(total) || 0,
    memo || '',
    'pending',
    new Date().toISOString()
  ]);

  var result = { ok: true, orderNumber: orderNumber };
  if (normalizedPhone) {
    result.stampCount = countStampsForPhone_(normalizedPhone);
  }
  return result;
}

function normalizePhone_(phone) {
  if (!phone) return '';
  return String(phone).replace(/[^0-9]/g, '');
}

function generateOrderNumber_() {
  var props = PropertiesService.getScriptProperties();
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', 'yyyyMMdd');
  var lastDate = props.getProperty('lastOrderDate');
  var seq = 1;
  if (lastDate === today) {
    seq = Number(props.getProperty('lastOrderSeq') || '0') + 1;
  }
  props.setProperty('lastOrderDate', today);
  props.setProperty('lastOrderSeq', String(seq));
  // 4자리 번호, 매일 1번부터 다시 시작 (예: 0001, 0002 ...)
  return ('0000' + seq).slice(-4);
}

function confirmOrder_(orderNumber) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orderSheet = ss.getSheetByName(SHEET_ORDERS);
  var data = orderSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(orderNumber)) {
      orderSheet.getRange(i + 1, 6).setValue('confirmed'); // Status 열 (F열)
      return { ok: true };
    }
  }
  return { ok: false, error: '주문을 찾을 수 없습니다: ' + orderNumber };
}

function deleteOrder_(orderNumber) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orderSheet = ss.getSheetByName(SHEET_ORDERS);
  var data = orderSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(orderNumber)) {
      orderSheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: '주문을 찾을 수 없습니다: ' + orderNumber };
}

function deleteAllOrders_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var orderSheet = ss.getSheetByName(SHEET_ORDERS);
  var lastRow = orderSheet.getLastRow();
  if (lastRow > 1) {
    orderSheet.deleteRows(2, lastRow - 1);
  }
  return { ok: true };
}

function getPendingOrders_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    var r = data[i];
    if (r[5] === 'pending') {
      result.push({
        orderNumber: String(r[0]),
        phone: r[1] || '',
        items: safeParse_(r[2]),
        total: Number(r[3]) || 0,
        memo: r[4] || '',
        status: r[5],
        createdAt: r[6]
      });
    }
  }
  return result;
}

function getRecentOrders_(limit) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  var result = [];
  for (var i = data.length - 1; i >= 1 && result.length < limit; i--) {
    var r = data[i];
    if (!r[0]) continue;
    result.push({
      orderNumber: String(r[0]),
      phone: r[1] || '',
      items: safeParse_(r[2]),
      total: Number(r[3]) || 0,
      memo: r[4] || '',
      status: r[5],
      createdAt: r[6]
    });
  }
  return result;
}

function safeParse_(str) {
  try { return JSON.parse(str); } catch (e) { return []; }
}

// ------------------------------------------------------------------
// 스탬프(적립) 조회
// ------------------------------------------------------------------

// 주문 시 입력된 휴대폰 번호별로 지금까지 몇 번(=몇 개) 적립됐는지 집계
function countStampsForPhone_(normalizedPhone) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    if (normalizePhone_(data[i][1]) === normalizedPhone) count++;
  }
  return count;
}

// 적립 내역이 있는 모든 번호를 최근 주문순으로 나열 (관리자 화면에서 자동으로 뿌려줌)
function getStampList_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  var map = {}; // phone -> {phone, count, lastAt}
  for (var i = 1; i < data.length; i++) {
    var phone = normalizePhone_(data[i][1]);
    if (!phone) continue;
    var createdAt = data[i][6];
    if (!map[phone]) map[phone] = { phone: phone, count: 0, lastAt: createdAt };
    map[phone].count++;
    if (new Date(createdAt) > new Date(map[phone].lastAt)) map[phone].lastAt = createdAt;
  }
  var list = Object.keys(map).map(function (p) { return map[p]; });
  list.sort(function (a, b) { return new Date(b.lastAt) - new Date(a.lastAt); });
  return list;
}

// 특정 번호의 상세 적립 내역 (몇 개 / 언제 / 몇 시에 적립됐는지)
function getStampDetail_(phone) {
  var normalizedPhone = normalizePhone_(phone);
  if (!normalizedPhone) return { ok: false, error: '휴대폰 번호가 필요합니다.' };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  var history = [];
  for (var i = 1; i < data.length; i++) {
    if (normalizePhone_(data[i][1]) === normalizedPhone) {
      history.push({
        orderNumber: String(data[i][0]),
        total: Number(data[i][3]) || 0,
        status: data[i][5],
        createdAt: data[i][6]
      });
    }
  }
  history.sort(function (a, b) { return new Date(b.createdAt) - new Date(a.createdAt); });

  return { ok: true, phone: normalizedPhone, count: history.length, history: history };
}
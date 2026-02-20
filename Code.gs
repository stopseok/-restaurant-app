// ============================================
// Google Apps Script Backend - 식당 관리 시스템
// Users 시트 컬럼 구조 (고정 8열):
// A(0):userId | B(1):password | C(2):name | D(3):department
// E(4):email  | F(5):role     | G(6):createdAt | H(7):restaurantId
//
// Departments 시트 컬럼 구조 (2열):
// A(0):departmentName | B(1):createdAt
//
// [변경사항]
// 1. 비밀번호 SHA-256 해시 저장/비교
// 2. 이메일 선택 입력 (빈값 허용)
// 3. 비밀번호 숫자 입력 시 로그인 실패 버그 수정
// ============================================

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('식당 관리 시스템')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setSandboxMode(HtmlService.SandboxMode.IFRAME);
}

// ============================================
// ★ 비밀번호 해시 함수 (SHA-256)
// ============================================
function hashPassword(password) {
  // 비밀번호를 문자열로 정규화한 뒤 SHA-256 해시 → hex string 반환
  var pw = String(password).trim();
  var rawBytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    pw,
    Utilities.Charset.UTF_8
  );
  // byte 배열 → hex string 변환 (음수 byte 보정)
  return rawBytes.map(function(b) {
    var hex = (b < 0 ? b + 256 : b).toString(16);
    return hex.length === 1 ? '0' + hex : hex;
  }).join('');
}

// ============================================
// 인증
// ============================================
function login(userId, password) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '등록된 사용자가 없습니다.' };

  var totalCols = sheet.getLastColumn();
  var data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();

  // 입력된 비밀번호를 해시로 변환
  var inputHash = hashPassword(password);

  for (var i = 0; i < data.length; i++) {
    var rowUserId = String(data[i][0]).trim();

    // ★ 핵심 수정: 셀에 숫자(1234 등)가 저장되면 Number로 읽힘
    //   → String() 변환 후 trim()으로 타입 통일
    var rowPwStr = String(data[i][1]).trim();

    if (rowUserId !== String(userId).trim()) continue;

    // 저장된 값이 64자리 hex(SHA-256 해시)인지 판별
    var isHashed = /^[0-9a-f]{64}$/.test(rowPwStr);

    var matched = false;
    if (isHashed) {
      // 해시끼리 비교
      matched = (rowPwStr === inputHash);
    } else {
      // 아직 평문 저장된 계정 → 평문 비교 후 자동 해시 마이그레이션
      matched = (rowPwStr === String(password).trim());
      if (matched) {
        sheet.getRange(i + 2, 2).setValue(inputHash);
        Logger.log('비밀번호 해시 자동 마이그레이션: ' + rowUserId);
      }
    }

    if (matched) {
      var restaurantId = totalCols >= 8 ? String(data[i][7] || '') : '';
      return {
        success: true,
        user: {
          userId:       String(data[i][0]),
          name:         String(data[i][2]),
          department:   String(data[i][3]),
          email:        String(data[i][4]),
          role:         String(data[i][5]),
          restaurantId: restaurantId
        }
      };
    }
  }
  return { success: false, message: '아이디 또는 비밀번호가 일치하지 않습니다.' };
}

function checkUserId(userId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { available: true, message: '사용 가능한 아이디입니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(userId).trim()) {
      return { available: false, message: '이미 사용 중인 아이디입니다.' };
    }
  }
  return { available: true, message: '사용 가능한 아이디입니다.' };
}

// ★ 이메일 선택 입력: email 빈값 허용
function registerUser(userId, password, name, department, email) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var check = checkUserId(userId);
  if (!check.available) return { success: false, message: check.message };

  // 비밀번호 해시 저장
  var hashedPw = hashPassword(password);

  sheet.appendRow([userId, hashedPw, name, department, email || '', 'user', new Date(), '']);

  try {
    if (email && email.trim()) {
      sendRegistrationCompleteEmail(email.trim(), name, userId, department);
    } else {
      MailApp.sendEmail('jiseok_jung@kolon.com', '[식당 관리 시스템] 신규 회원',
        '아이디: ' + userId + '\n이름: ' + name + '\n부서: ' + department + '\n이메일: (미입력)');
    }
  } catch(e) { Logger.log('메일 실패: ' + e); }

  return { success: true, message: '회원가입이 완료되었습니다.' };
}

function sendRegistrationCompleteEmail(email, name, userId, department) {
  MailApp.sendEmail(email, '[식당 관리 시스템] 회원가입 완료',
    name + '님, 가입이 완료되었습니다.\n아이디: ' + userId);
  MailApp.sendEmail('jiseok_jung@kolon.com', '[식당 관리 시스템] 신규 회원',
    '아이디: ' + userId + '\n이름: ' + name + '\n부서: ' + department + '\n이메일: ' + email);
}

// ============================================
// 식당
// ============================================
function getRestaurants() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Restaurants');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 2).getValues()
    .filter(function(r) { return r[0]; })
    .map(function(r) { return { id: String(r[0]), name: String(r[1]) }; });
}

function addRestaurant(restaurantName) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Restaurants');
  var id = 'R' + new Date().getTime();
  sheet.appendRow([id, restaurantName, new Date()]);
  return { success: true, restaurantId: id };
}

function deleteRestaurant(restaurantId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Restaurants');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '식당을 찾을 수 없습니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(restaurantId)) {
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, message: '식당을 찾을 수 없습니다.' };
}

// ============================================
// 메뉴
// ============================================
function getMenus(restaurantId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Menus');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
  return data
    .filter(function(r) { return r[0] && (!restaurantId || String(r[1]) === String(restaurantId)); })
    .map(function(r) { return { id: String(r[0]), restaurantId: String(r[1]), name: String(r[2]), price: Number(r[3]) || 0 }; });
}

function addMenu(restaurantId, menuName, menuPrice) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Menus');
  var id = 'M' + new Date().getTime();
  sheet.appendRow([id, restaurantId, menuName, Number(menuPrice) || 0, new Date()]);
  return { success: true, menuId: id };
}

function updateMenu(menuId, menuName, menuPrice) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Menus');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '메뉴를 찾을 수 없습니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(menuId)) {
      sheet.getRange(i + 2, 3).setValue(menuName);
      sheet.getRange(i + 2, 4).setValue(Number(menuPrice));
      return { success: true };
    }
  }
  return { success: false, message: '메뉴를 찾을 수 없습니다.' };
}

function deleteMenu(menuId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Menus');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '메뉴를 찾을 수 없습니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(menuId)) {
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, message: '메뉴를 찾을 수 없습니다.' };
}

// ============================================
// 주문
// ============================================
function addOrder(userId, userName, department, restaurantId, restaurantName, menuName, price) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  sheet.appendRow(['O' + new Date().getTime(), userId, userName, department, restaurantId, restaurantName, menuName, price, new Date()]);
  return { success: true };
}

function toDateStr_(val) {
  if (!val) return '';
  try {
    var d = (val instanceof Date) ? val : new Date(val);
    if (isNaN(d.getTime())) return '';
    return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd');
  } catch(e) { return ''; }
}

function toIsoStr_(val) {
  if (!val) return '';
  try {
    var d = (val instanceof Date) ? val : new Date(val);
    if (isNaN(d.getTime())) return '';
    return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  } catch(e) { return ''; }
}

function getTodayOrders(restaurantId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { orders: [], totalAmount: 0 };
  var data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  var todayStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  var orders = [], total = 0;
  for (var i = 0; i < data.length; i++) {
    if (!data[i][0]) continue;
    var dateStr = toDateStr_(data[i][8]);
    if (!dateStr) continue;
    if (dateStr === todayStr && (!restaurantId || String(data[i][4]).trim() === String(restaurantId).trim())) {
      var price = Number(data[i][7]) || 0;
      orders.push({
        orderId: String(data[i][0]), userId: String(data[i][1]),
        userName: String(data[i][2]), department: String(data[i][3]),
        restaurantName: String(data[i][5]), menuName: String(data[i][6]),
        price: price, orderDate: toIsoStr_(data[i][8])
      });
      total += price;
    }
  }
  return { orders: orders, totalAmount: total };
}

function getOrdersByPeriod(restaurantId, startDate, endDate) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { orders: [], totalAmount: 0 };
  var data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  var normStart = String(startDate).replace(/\//g,'-').replace(/\./g,'-').substring(0,10);
  var normEnd   = String(endDate).replace(/\//g,'-').replace(/\./g,'-').substring(0,10);
  var orders = [], total = 0;
  for (var i = 0; i < data.length; i++) {
    if (!data[i][0]) continue;
    var dateStr = toDateStr_(data[i][8]);
    if (!dateStr) continue;
    if (dateStr >= normStart && dateStr <= normEnd &&
        (!restaurantId || String(data[i][4]).trim() === String(restaurantId).trim())) {
      var price = Number(data[i][7]) || 0;
      orders.push({
        orderId: String(data[i][0]), userId: String(data[i][1]),
        userName: String(data[i][2]), department: String(data[i][3]),
        restaurantName: String(data[i][5]), menuName: String(data[i][6]),
        price: price, orderDate: toIsoStr_(data[i][8])
      });
      total += price;
    }
  }
  return { orders: orders, totalAmount: total };
}

function getAllRestaurantOrders(startDate, endDate) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
  var normStart = String(startDate).replace(/\//g,'-').replace(/\./g,'-').substring(0,10);
  var normEnd   = String(endDate).replace(/\//g,'-').replace(/\./g,'-').substring(0,10);
  var map = {};
  for (var i = 0; i < data.length; i++) {
    if (!data[i][0]) continue;
    var dateStr = toDateStr_(data[i][8]);
    if (!dateStr || dateStr < normStart || dateStr > normEnd) continue;
    var rId = String(data[i][4]), rName = String(data[i][5]);
    if (!map[rId]) map[rId] = { restaurantId: rId, restaurantName: rName, orders: [], totalAmount: 0 };
    var price = Number(data[i][7]) || 0;
    map[rId].orders.push({
      orderId: String(data[i][0]), userId: String(data[i][1]),
      userName: String(data[i][2]), department: String(data[i][3]),
      menuName: String(data[i][6]), price: price, orderDate: toIsoStr_(data[i][8])
    });
    map[rId].totalAmount += price;
  }
  return Object.values(map);
}

// ============================================
// 회원 관리
// ============================================
function getMembers() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var totalCols = sheet.getLastColumn();
  var data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();
  return data.filter(function(r) { return r[0]; }).map(function(r) {
    return {
      userId: String(r[0]), name: String(r[2]), department: String(r[3]),
      email: String(r[4]), role: String(r[5]),
      restaurantId: totalCols >= 8 ? String(r[7] || '') : ''
    };
  });
}

function getAdminRestaurant(userId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  var totalCols = sheet.getLastColumn();
  if (totalCols < 8) return null;
  var data = sheet.getRange(2, 1, lastRow - 1, totalCols).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) {
      var rId = String(data[i][7] || '');
      if (!rId) return null;
      var restaurants = getRestaurants();
      return restaurants.find(function(r) { return r.id === rId; }) || null;
    }
  }
  return null;
}

// ★ 마스터가 회원 추가 시에도 비밀번호 해시 저장, 이메일 선택
function addMemberByMaster(userId, password, name, department, email, role, restaurantId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var check = checkUserId(userId);
  if (!check.available) return { success: false, message: check.message };
  var validRoles = ['user', 'admin', 'master'];
  var safeRole = validRoles.indexOf(role) !== -1 ? role : 'user';
  var safeRestaurantId = (safeRole === 'admin' && restaurantId) ? restaurantId : '';
  var hashedPw = hashPassword(password);
  sheet.appendRow([userId, hashedPw, name, department, email || '', safeRole, new Date(), safeRestaurantId]);
  return { success: true, message: '회원이 추가되었습니다.' };
}

function deleteMember(userId) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '회원을 찾을 수 없습니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === String(userId)) {
      if (String(data[i][5]) === 'master') return { success: false, message: '마스터 계정은 삭제할 수 없습니다.' };
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, message: '회원을 찾을 수 없습니다.' };
}

// ============================================
// 부서 관리
// ============================================
function getDepartments() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Departments');
  if (!sheet) {
    sheet = ss.insertSheet('Departments');
    sheet.appendRow(['departmentName', 'createdAt']);
    var defaults = ['지원','마케팅','레스토랑-조리','레스토랑-홀','레스토랑-바','카페','시설','주차','하우스키핑','퍼블릭'];
    defaults.forEach(function(d) { sheet.appendRow([d, new Date()]); });
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    .filter(function(r) { return r[0]; })
    .map(function(r) { return String(r[0]); });
}

function addDepartment(departmentName) {
  if (!departmentName || !departmentName.trim()) return { success: false, message: '부서 이름을 입력하세요.' };
  var name = departmentName.trim();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Departments');
  if (!sheet) { sheet = ss.insertSheet('Departments'); sheet.appendRow(['departmentName','createdAt']); }
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var existing = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < existing.length; i++) {
      if (String(existing[i][0]).trim() === name) return { success: false, message: '이미 존재하는 부서입니다.' };
    }
  }
  sheet.appendRow([name, new Date()]);
  return { success: true, message: '부서가 추가되었습니다.' };
}

function deleteDepartment(departmentName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Departments');
  if (!sheet) return { success: false, message: '부서를 찾을 수 없습니다.' };
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return { success: false, message: '부서를 찾을 수 없습니다.' };
  var data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(departmentName).trim()) {
      sheet.deleteRow(i + 2);
      return { success: true };
    }
  }
  return { success: false, message: '부서를 찾을 수 없습니다.' };
}

// ============================================
// 초기화 (시트 세팅)
// ============================================
function initializeSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var users = ss.getSheetByName('Users');
  if (!users) {
    users = ss.insertSheet('Users');
    users.appendRow(['userId','password','name','department','email','role','createdAt','restaurantId']);
    users.appendRow(['master', hashPassword('master123'), '마스터 관리자','IT','jiseok_jung@kolon.com','master',new Date(),'']);
  }
  if (!ss.getSheetByName('Restaurants')) { var r = ss.insertSheet('Restaurants'); r.appendRow(['restaurantId','restaurantName','createdAt']); }
  if (!ss.getSheetByName('Menus'))       { var m = ss.insertSheet('Menus');       m.appendRow(['menuId','restaurantId','menuName','price','createdAt']); }
  if (!ss.getSheetByName('Orders'))      { var o = ss.insertSheet('Orders');      o.appendRow(['orderId','userId','userName','department','restaurantId','restaurantName','menuName','price','orderDate']); }
  getDepartments();
  Logger.log('초기화 완료');
}

// ============================================
// ★ 기존 평문 비밀번호 일괄 해시 마이그레이션
//   GAS 편집기에서 한 번 직접 실행하세요!
// ============================================
function migratePasswordsToHash() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  if (!sheet) { Logger.log('Users 시트 없음'); return; }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('데이터 없음'); return; }
  var data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var count = 0;
  for (var i = 0; i < data.length; i++) {
    var pw = String(data[i][1]).trim();
    if (/^[0-9a-f]{64}$/.test(pw)) continue; // 이미 해시됨
    sheet.getRange(i + 2, 2).setValue(hashPassword(pw));
    count++;
    Logger.log('마이그레이션: ' + String(data[i][0]));
  }
  Logger.log('총 ' + count + '개 계정 해시 마이그레이션 완료');
}

// ============================================
// Users 시트 마이그레이션 (7열 → 8열)
// ============================================
function migrateUsersSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Users');
  if (!sheet) { Logger.log('Users 시트 없음'); return; }
  var lastCol = sheet.getLastColumn();
  var lastRow = sheet.getLastRow();
  if (lastCol >= 8) { Logger.log('이미 8열 이상 — 마이그레이션 불필요'); return; }
  sheet.getRange(1, 8).setValue('restaurantId');
  if (lastRow >= 2) {
    var emptyCol = [];
    for (var i = 0; i < lastRow - 1; i++) emptyCol.push(['']);
    sheet.getRange(2, 8, lastRow - 1, 1).setValues(emptyCol);
  }
  Logger.log('마이그레이션 완료!');
}

// ============================================
// 디버그 유틸
// ============================================
function debugUsers() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  data.forEach(function(r, i) {
    var pw = String(r[1]);
    Logger.log('행'+(i+2)+' | userId:['+r[0]+'] | pw(앞16자):['+pw.substring(0,16)+'...]');
  });
}

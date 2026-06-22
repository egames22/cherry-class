var ORJO_SHEET_NAME = '오르조';
var CHERRY_SHEET_NAME = '체리';

// =====================================================
// 웹앱 진입점 — 링크를 열면 이 함수가 실행됩니다
// =====================================================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('학습 플랫폼 명단 등록')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =====================================================
// 제출 처리 — 프론트엔드에서 호출하는 메인 함수
// =====================================================
function submitData(formData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = formData.platform === 'orjo' ? ORJO_SHEET_NAME : CHERRY_SHEET_NAME;
    var sheet = getOrCreateSheet(ss, sheetName);

    var duplicateRow = findDuplicateRow(sheet, formData);

    if (duplicateRow > 0 && !formData.forceUpdate) {
      return { status: 'duplicate' };
    }

    var rowData = buildRowData(formData);

    if (duplicateRow > 0) {
      sheet.getRange(duplicateRow, 1, 1, rowData.length).setValues([rowData]);
    } else {
      sheet.appendRow(rowData);
    }

    return { status: 'success' };

  } catch (e) {
    return { status: 'error', message: '오류가 발생했습니다: ' + e.message };
  }
}

// =====================================================
// 시트가 없으면 자동으로 만들고 헤더를 설정합니다
// =====================================================
function getOrCreateSheet(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (sheet) return sheet;

  sheet = ss.insertSheet(sheetName);

  if (sheetName === ORJO_SHEET_NAME) {
    sheet.getRange(1, 1, 1, 5).setValues([
      ['type', 'grade', 'name', 'email', 'password(6자리이상)']
    ]);
  } else {
    sheet.getRange(1, 1).setValue('학교명');
    sheet.getRange(2, 1).setValue('패스만료기한');
    sheet.getRange(2, 2).setValue('2026-00-00');
    sheet.getRange(4, 1, 1, 7).setValues([
      ['구분', '학년', '반', '학번', '성명', '아이디(email)', '비밀번호\n(4자리수 이상)']
    ]);
    sheet.getRange(4, 7).setWrap(true);
  }

  return sheet;
}

// =====================================================
// 중복 행 찾기 — 중복이면 행 번호(1-indexed) 반환, 없으면 0
// =====================================================
function findDuplicateRow(sheet, formData) {
  var lastRow = sheet.getLastRow();
  var dataStartIndex = formData.platform === 'cherry' ? 4 : 1;

  if (lastRow <= dataStartIndex) return 0;

  var data = sheet.getDataRange().getValues();

  for (var i = dataStartIndex; i < data.length; i++) {
    var row = data[i];

    if (formData.platform === 'orjo') {
      if (formData.role === 'teacher') {
        if (row[0] === '선생님' && row[2] === formData.name) return i + 1;
      } else {
        if (row[0] === '학생' && row[1] === (formData.grade + '학년') && row[2] === formData.name) return i + 1;
      }
    } else {
      if (formData.role === 'teacher') {
        if (row[0] === '선생님' && row[4] === formData.name) return i + 1;
      } else {
        var hakbun = 10000 + parseInt(formData.classNum) * 100 + parseInt(formData.studentNum);
        if (row[0] === '학생' && row[3] === hakbun) return i + 1;
      }
    }
  }

  return 0;
}

// =====================================================
// 저장할 행 데이터 생성
// =====================================================
function buildRowData(formData) {
  var email = formData.userId + '@nsgch.kr';

  if (formData.platform === 'orjo') {
    if (formData.role === 'teacher') {
      return ['선생님', '', formData.name, email, formData.password];
    } else {
      return ['학생', formData.grade + '학년', formData.name, email, formData.password];
    }
  } else {
    if (formData.role === 'teacher') {
      return ['선생님', '', '', '', formData.name, email, formData.password];
    } else {
      var hakbun = 10000 + parseInt(formData.classNum) * 100 + parseInt(formData.studentNum);
      return ['학생', 1, parseInt(formData.classNum), hakbun, formData.name, email, formData.password];
    }
  }
}

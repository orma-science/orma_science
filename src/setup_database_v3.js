function setupAcademyDB_V3() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = SHEET_NAMES ? SHEET_NAMES.teachers : '설정_강사정보';
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = ['아이디', '비밀번호', '강사명', '담당반(쉼표로구분)', '비고'];

    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#B2EBF2')
      .setHorizontalAlignment('center');

    sheet.setColumnWidths(1, 5, 120);
    sheet.setColumnWidth(4, 200);

    const sampleData = [
      ['teacher1', '1234', '김강사', '신안_고등수학A, 신안_중등수학B', '신안점 전임'],
      ['teacher2', '5678', '이강사', '혁신_중등영어B', '혁신점 전임'],
      ['master', '0000', '원장님', 'ALL', '모든 반 볼 수 있음(예시)']
    ];

    sheet.getRange(2, 1, sampleData.length, sampleData[0].length).setValues(sampleData);
    ss.toast("'설정_강사정보' 시트가 생성되었습니다. 이곳에서 아이디/비번을 관리하세요.", '완료', 5);
  } else {
    ss.toast("이미 '설정_강사정보' 시트가 존재합니다.", '알림', 3);
  }
}

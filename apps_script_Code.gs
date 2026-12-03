/**
 * 고등학교 인공지능 기초 · Ⅲ. 인공지능의 사회적 영향 (인공지능과 윤리 단원 정리)
 * 자동 채점 결과 저장용 Google Apps Script
 *
 * [배포 방법]
 * 1. https://script.google.com 에서 [새 프로젝트] 생성 후 이 코드를 붙여넣기 합니다.
 * 2. 상단 함수 선택에서 `testCreateSampleSheet`를 선택해 1회 실행하여 Google Drive/Sheets 권한을 승인합니다.
 *    (승인 후 work1203 폴더에 테스트 시트가 정상 생성되면 테스트 시트는 삭제해도 됩니다.)
 * 3. 우측 상단 [배포] -> [새 배포] -> 유형: [웹 앱] 선택
 *    - 다음 사용자 권한으로 실행: 나 (내 계정)
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 4. 배포 후 발급된 웹 앱 URL (`https://script.google.com/macros/s/.../exec`)을
 *    `ai_ethics_quiz.html` 파일 상단의 `APPS_SCRIPT_URL` 값에 붙여넣고 GitHub Pages로 배포하세요.
 */

// 생성된 Google Drive 'work1203' 폴더 ID
const TARGET_FOLDER_ID = '1QYY9R6q3I_lr5SEEaBowBgFuFWPW5bpP';
const TARGET_FOLDER_NAME = 'work1203';
const TIMEZONE = 'Asia/Seoul';

/**
 * 웹 앱 상태 확인용 GET 핸들러 (브라우저에서 URL 접속 테스트용)
 */
function doGet() {
  return createJsonResponse({
    ok: true,
    service: 'AI Ethics Unit Quiz Auto-Grader',
    targetFolderId: TARGET_FOLDER_ID,
    timestamp: Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss')
  });
}

/**
 * 웹페이지에서 학생 제출 데이터를 받아 work1203 폴더에 학생별 Google Sheet 생성/업데이트
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    // 동시 제출(학급 전체 동시 클릭 등) 충돌 방지: 최대 20초 대기
    lock.waitLock(20000);

    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ ok: false, error: '전달된 데이터가 없습니다.' });
    }

    const payload = JSON.parse(e.postData.contents);
    const studentId = String(payload.studentId || '').trim();
    const studentName = String(payload.studentName || '').trim();

    if (!studentId || !studentName) {
      return createJsonResponse({ ok: false, error: '학번과 이름은 필수 입력 항목입니다.' });
    }

    const result = saveStudentResultToDrive(payload, studentId, studentName);
    return createJsonResponse({
      ok: true,
      message: `${studentId} ${studentName} 학생의 채점 시트가 저장되었습니다.`,
      fileName: result.fileName,
      fileId: result.fileId,
      fileUrl: result.fileUrl,
      attemptCount: result.attemptCount
    });
  } catch (err) {
    return createJsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err)
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 대상 폴더(work1203) 가져오기 (ID 우선, 없으면 이름으로 조회/생성)
 */
function getTargetFolder() {
  try {
    const folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    if (folder && !folder.isTrashed()) {
      return folder;
    }
  } catch (e) {
    // 다른 계정에서 실행했거나 폴더 ID가 바뀐 경우 폴더 이름으로 폴백
  }

  const folders = DriveApp.getFoldersByName(TARGET_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(TARGET_FOLDER_NAME);
}

/**
 * 학생별 스프레드시트를 work1203 폴더에 생성(또는 재제출 시 업데이트)하고 결과 기록
 */
function saveStudentResultToDrive(payload, studentId, studentName) {
  const folder = getTargetFolder();
  const safeId = sanitizeFileName(studentId);
  const safeName = sanitizeFileName(studentName);
  const fileName = `${safeId}_${safeName}_인공지능윤리_단원정리`;

  let spreadsheet;
  let file;
  const existingFiles = folder.getFilesByName(fileName);

  if (existingFiles.hasNext()) {
    file = existingFiles.next();
    spreadsheet = SpreadsheetApp.openById(file.getId());
  } else {
    spreadsheet = SpreadsheetApp.create(fileName);
    file = DriveApp.getFileById(spreadsheet.getId());
    file.moveTo(folder);
  }

  const nowStr = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  // 1) '제출 이력' 시트 기록 (재제출 차수 추적)
  const historySheet = getOrCreateSheet(spreadsheet, '제출 이력');
  if (historySheet.getLastRow() === 0) {
    historySheet.appendRow([
      '차수', '제출 일시', '학번', '이름', '점수(100점)', '정답 수',
      'O/X(2)', '단어 고르기(2)', '빈칸 채우기(4)', '선 긋기(4)'
    ]);
    styleHeaderRow(historySheet, 1, 10);
  }
  const attemptCount = historySheet.getLastRow(); // 헤더 1행 제외하면 다음 차수 번호와 일치
  const sec = payload.sectionScores || {};
  historySheet.appendRow([
    `${attemptCount}차`,
    nowStr,
    studentId,
    studentName,
    payload.scorePercent ?? 0,
    `${payload.correctCount ?? 0} / ${payload.totalCount ?? 12}`,
    sec.ox ? `${sec.ox.ok}/${sec.ox.total}` : '-',
    sec.choice ? `${sec.choice.ok}/${sec.choice.total}` : '-',
    sec.blank ? `${sec.blank.ok}/${sec.blank.total}` : '-',
    sec.match ? `${sec.match.ok}/${sec.match.total}` : '-'
  ]);
  historySheet.autoResizeColumns(1, 10);

  // 2) '채점 결과' 시트 구성 (최신 제출 기준)
  let resultSheet = spreadsheet.getSheetByName('채점 결과');
  if (!resultSheet) {
    // 새로 만든 스프레드시트의 기본 시트('시트1' 또는 'Sheet1')를 '채점 결과'로 이름 변경
    const defaultSheet = spreadsheet.getSheets()[0];
    if (defaultSheet && defaultSheet.getName() !== '제출 이력') {
      defaultSheet.setName('채점 결과');
      resultSheet = defaultSheet;
    } else {
      resultSheet = spreadsheet.insertSheet('채점 결과', 0);
    }
  } else {
    resultSheet.clear();
  }
  // '채점 결과' 시트를 항상 첫 번째 탭으로 배치
  spreadsheet.setActiveSheet(resultSheet);
  spreadsheet.moveActiveSheet(1);

  // 제목 배너
  resultSheet.getRange('A1:F1').merge()
    .setValue('Ⅲ. 인공지능의 사회적 영향 · 인공지능과 윤리 단원 정리 채점 결과')
    .setFontSize(13)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#1e3a8a')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  resultSheet.setRowHeight(1, 34);

  // 학생 요약 정보
  const summaryRows = [
    ['학번', studentId, '이름', studentName, '제출 차수', `${attemptCount}차`],
    ['제출 일시', nowStr, '환산 점수', `${payload.scorePercent ?? 0}점`, '정답 문항 수', `${payload.correctCount ?? 0} / ${payload.totalCount ?? 12}`],
    [
      '유형별 득점',
      `O/X: ${sec.ox ? sec.ox.ok + '/' + sec.ox.total : '-'}`,
      `단어 고르기: ${sec.choice ? sec.choice.ok + '/' + sec.choice.total : '-'}`,
      `빈칸 채우기: ${sec.blank ? sec.blank.ok + '/' + sec.blank.total : '-'}`,
      `선 긋기: ${sec.match ? sec.match.ok + '/' + sec.match.total : '-'}`,
      ''
    ]
  ];
  resultSheet.getRange(3, 1, summaryRows.length, 6).setValues(summaryRows);
  resultSheet.getRange('A3:A5').setFontWeight('bold').setBackground('#eff6ff');
  resultSheet.getRange('C3:C4').setFontWeight('bold').setBackground('#eff6ff');
  resultSheet.getRange('E3:E4').setFontWeight('bold').setBackground('#eff6ff');
  resultSheet.getRange('D4').setFontWeight('bold').setFontSize(12).setFontColor('#1d4ed8');
  resultSheet.getRange('A3:F5').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // 문항별 채점 표 헤더 (7행)
  const tableStartRow = 7;
  const headers = ['번호', '유형', '문항 내용', '학생 답안', '교과서 정답', '채점 결과'];
  resultSheet.getRange(tableStartRow, 1, 1, 6).setValues([headers]);
  styleHeaderRow(resultSheet, tableStartRow, 6);

  // 문항별 채점 내용 (1~12번)
  const details = Array.isArray(payload.details) ? payload.details : [];
  if (details.length > 0) {
    const detailRows = details.map(item => [
      item.number,
      item.category,
      item.question,
      item.userAnswer || '(미응답)',
      item.correctAnswer,
      item.statusLabel || (item.isCorrect ? '정답' : '오답')
    ]);
    resultSheet.getRange(tableStartRow + 1, 1, detailRows.length, 6).setValues(detailRows);
    resultSheet.getRange(tableStartRow + 1, 1, detailRows.length, 6)
      .setVerticalAlignment('middle')
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);

    // 정오답 셀 색상 적용
    for (let i = 0; i < details.length; i++) {
      const rowIdx = tableStartRow + 1 + i;
      const statusCell = resultSheet.getRange(rowIdx, 6);
      statusCell.setHorizontalAlignment('center').setFontWeight('bold');
      if (details[i].isCorrect) {
        statusCell.setBackground('#ecfdf5').setFontColor('#065f46');
      } else if (details[i].isPartial) {
        statusCell.setBackground('#fffbeb').setFontColor('#92400e');
      } else {
        statusCell.setBackground('#fef2f2').setFontColor('#991b1b');
      }
      resultSheet.getRange(rowIdx, 1).setHorizontalAlignment('center');
      resultSheet.getRange(rowIdx, 2).setHorizontalAlignment('center');
    }
  }

  // 역량 Check! 섹션
  const compStartRow = tableStartRow + details.length + 3;
  const checkedComps = Array.isArray(payload.competencies) ? payload.competencies : [];
  resultSheet.getRange(compStartRow, 1, 1, 6).merge()
    .setValue('역량 Check! 자가 점검 결과')
    .setFontWeight('bold')
    .setBackground('#f0fdfa')
    .setFontColor('#0f766e');
  resultSheet.getRange(compStartRow + 1, 1, 1, 6).merge()
    .setValue(checkedComps.length > 0 ? checkedComps.join(', ') : '(체크한 역량 없음)')
    .setWrap(true);
  resultSheet.getRange(compStartRow, 1, 2, 6)
    .setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // 열 너비 보기 좋게 지정
  resultSheet.setColumnWidth(1, 70);
  resultSheet.setColumnWidth(2, 110);
  resultSheet.setColumnWidth(3, 420);
  resultSheet.setColumnWidth(4, 170);
  resultSheet.setColumnWidth(5, 170);
  resultSheet.setColumnWidth(6, 95);

  // 3) '사례 토론 기록' 시트 (p.160~161 내용이 하나라도 입력된 경우 기록)
  const cs = payload.caseStudy || {};
  const hasCaseStudy = Boolean(cs.essay1 || cs.stance || cs.essay2 || cs.essay3 || cs.essay4 || cs.limeChoice);
  if (hasCaseStudy) {
    const caseSheet = getOrCreateSheet(spreadsheet, '사례 토론 기록');
    caseSheet.clear();
    const caseRows = [
      ['항목', '학생 작성 내용'],
      ['[지식·이해 1] 판단 기준 편향 시 문제점', cs.essay1 || ''],
      ['[과정·기능 2] 선택한 입장', cs.stance || ''],
      ['[과정·기능 2] 입장 선택 이유', cs.essay2 || ''],
      ['[가치·태도 3] 책임성·공정성·투명성 확보 방안', cs.essay3 || ''],
      ['[선택 활동 · 보충] 미래의 나 AI 윤리 문제', cs.essay4 || ''],
      ['[선택 활동 · 심화] LIME 확인 퀴즈 응답', cs.limeChoice || '']
    ];
    caseSheet.getRange(1, 1, caseRows.length, 2).setValues(caseRows);
    styleHeaderRow(caseSheet, 1, 2);
    caseSheet.getRange(2, 1, caseRows.length - 1, 2)
      .setWrap(true)
      .setVerticalAlignment('top')
      .setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
    caseSheet.getRange(2, 1, caseRows.length - 1, 1).setFontWeight('bold').setBackground('#f8fafc');
    caseSheet.setColumnWidth(1, 280);
    caseSheet.setColumnWidth(2, 560);
  }

  SpreadsheetApp.flush();

  return {
    fileName: fileName,
    fileId: file.getId(),
    fileUrl: spreadsheet.getUrl(),
    attemptCount: attemptCount
  };
}

function getOrCreateSheet(spreadsheet, name) {
  let sheet = spreadsheet.getSheetByName(name);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(name);
  }
  return sheet;
}

function styleHeaderRow(sheet, rowIndex, colCount) {
  sheet.getRange(rowIndex, 1, 1, colCount)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#334155')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(rowIndex, 28);
}

function sanitizeFileName(str) {
  return String(str).replace(/[\\/:*?"<>|]/g, '_').trim();
}

function createJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 권한 승인 및 동작 테스트용 함수 (Apps Script 편집기에서 1회 실행해 보세요)
 */
function testCreateSampleSheet() {
  const samplePayload = {
    studentId: '10101',
    studentName: '테스트학생',
    scorePercent: 92,
    correctCount: 11,
    totalCount: 12,
    sectionScores: {
      ox: { ok: 1, total: 2 },
      choice: { ok: 2, total: 2 },
      blank: { ok: 4, total: 4 },
      match: { ok: 4, total: 4 }
    },
    details: [
      { number: 1, category: 'O, X 표기', question: '인공지능은 다양한 분야와 융합하여 사회 전반에 영향을 미치고 있다.', userAnswer: '○', correctAnswer: '○', isCorrect: true, statusLabel: '정답' },
      { number: 2, category: 'O, X 표기', question: '인간과 인공지능이 공존하는 삶은 부정적 측면이 많아 ... 도입하지 말아야 한다.', userAnswer: '○', correctAnswer: '×', isCorrect: false, statusLabel: '오답' }
    ],
    competencies: ['인공지능 문제 해결력', '데이터 문해력', '인공지능 윤리 의식'],
    caseStudy: {
      essay1: '특정 복장에 대한 편향으로 무고한 시민을 오인할 수 있다.',
      stance: '개인의 자유',
      essay2: '무죄 추정의 원칙과 사생활 보호가 중요하다.'
    }
  };
  const res = saveStudentResultToDrive(samplePayload, samplePayload.studentId, samplePayload.studentName);
  Logger.log('테스트 시트 생성 완료: ' + JSON.stringify(res));
}

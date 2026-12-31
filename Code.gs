/**
 * 학급 문답 다이어리 웹앱 - Google Apps Script (GAS) 양방향 전체 데이터 연동 코드
 * 
 * [자동 생성되는 4개 시트 탭]
 * 1. 학급정보 : 학급코드, 학급명, 관리자비밀번호, 연동URL, 최종수정일시
 * 2. 학생명단 : 학급코드, 학생ID, 번호, 이름, 상태(정상/삭제)
 * 3. 질문목록 : 학급코드, 질문ID, 질문내용, 공개여부, 등록일, 상태(정상/삭제), 순서
 * 4. 문답기록 : 학급코드, 학급명, 학생번호, 이름, 질문ID, 질문내용, 답변내용, 선택이모지, 제출일시, 공개여부
 * 
 * [배포 방법]
 * 1. 구글 스프레드시트 [확장 프로그램] -> [Apps Script] 열기
 * 2. 아래 코드로 전체 교체 후 저장(Ctrl+S)
 * 3. [배포] -> [배포 관리] -> 연필 아이콘(수정) -> 버전: '새 버전' 선택 후 [배포]
 */

// GET: 배포 URL 접속 시 웹앱 화면(index.html) 제공 + API 요청 시 JSON 응답
function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : '';
    const classCode = (e && e.parameter && e.parameter.code) ? String(e.parameter.code).trim() : '';

    // 1. 웹앱에서 데이터를 불러오는 API 요청일 때
    if (action === 'load' && classCode) {
      const payload = loadClassData(ss, classCode);
      return ContentService
        .createTextOutput(JSON.stringify({ result: 'success', data: payload }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // 2. 일반 접속(배포 링크 클릭) 시 웹앱 화면(index.html) 반환
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('우리 반 마음 기록장')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// POST: 웹앱의 모든 변경사항을 구글 시트에 기록/수정할 때 사용
function doPost(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const body = JSON.parse(e.postData.contents);
    const action = body.action || '';
    const data = body.data || {};

    // 1. 전체 일괄 동기화 (해당 학급의 기존 학생·질문·답변 행을 정리 후 최신 상태로 덮어쓰기)
    if (action === 'sync_all') {
      if (data.classInfo) {
        const classCode = String(data.classInfo.code || '').trim();
        upsertClassInfo(ss, data.classInfo);
        deleteRowsByClassCode(ss, '학생명단', classCode);
        deleteRowsByClassCode(ss, '질문목록', classCode);
        deleteRowsByClassCode(ss, '문답기록', classCode);

        if (Array.isArray(data.students)) {
          data.students.forEach(s => upsertStudent(ss, classCode, s, '정상'));
        }
        if (Array.isArray(data.questions)) {
          data.questions.forEach((q, idx) => upsertQuestion(ss, classCode, q, '정상', idx));
        }
        if (Array.isArray(data.answers)) {
          data.answers.forEach(a => upsertAnswer(ss, a));
        }
      }
    }
    // 2. 학생 명단 일괄 추가
    else if (action === 'bulk_students') {
      if (Array.isArray(data.students)) {
        data.students.forEach(s => upsertStudent(ss, data.classCode, s, '정상'));
      }
    }
    // 3. 개별 실시간 동기화
    else if (action === 'save_class') {
      upsertClassInfo(ss, data);
    } else if (action === 'save_student') {
      upsertStudent(ss, data.classCode, data.student, data.status || '정상');
    } else if (action === 'save_question') {
      upsertQuestion(ss, data.classCode, data.question, data.status || '정상', data.order);
    } else if (action === 'save_answer') {
      upsertAnswer(ss, data);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ result: 'success', action: action }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 특정 학급 코드의 모든 데이터를 읽어 객체로 반환
function loadClassData(ss, classCode) {
  const classSheet = ss.getSheetByName('학급정보');
  if (!classSheet) return null;

  const classRows = classSheet.getDataRange().getValues();
  let classInfo = null;
  for (let i = 1; i < classRows.length; i++) {
    if (String(classRows[i][0]).trim() === classCode) {
      classInfo = {
        code: String(classRows[i][0]).trim(),
        name: String(classRows[i][1] || ''),
        adminPin: String(classRows[i][2] || ''),
        sheetWebhookUrl: String(classRows[i][3] || ''),
        students: [],
        questions: [],
        answers: []
      };
      break;
    }
  }
  if (!classInfo) return null;

  // 학생명단 로드
  const stuSheet = ss.getSheetByName('학생명단');
  if (stuSheet) {
    const stuRows = stuSheet.getDataRange().getValues();
    for (let i = 1; i < stuRows.length; i++) {
      if (String(stuRows[i][0]).trim() === classCode && String(stuRows[i][4] || '정상') !== '삭제') {
        classInfo.students.push({
          id: String(stuRows[i][1]),
          number: Number(stuRows[i][2]),
          name: String(stuRows[i][3] || '')
        });
      }
    }
    classInfo.students.sort((a, b) => a.number - b.number);
  }

  // 질문목록 로드
  const qSheet = ss.getSheetByName('질문목록');
  if (qSheet) {
    const qRows = qSheet.getDataRange().getValues();
    const loadedQuestions = [];
    for (let i = 1; i < qRows.length; i++) {
      if (String(qRows[i][0]).trim() === classCode && String(qRows[i][5] || '정상') !== '삭제') {
        loadedQuestions.push({
          id: String(qRows[i][1]),
          text: String(qRows[i][2] || ''),
          isPublic: String(qRows[i][3]) === '공개',
          createdAt: String(qRows[i][4] || ''),
          order: qRows[i][6] !== undefined && qRows[i][6] !== '' ? Number(qRows[i][6]) : i
        });
      }
    }
    loadedQuestions.sort((a, b) => a.order - b.order);
    classInfo.questions = loadedQuestions;
  }

  // 문답기록 로드
  const aSheet = ss.getSheetByName('문답기록');
  if (aSheet) {
    const aRows = aSheet.getDataRange().getValues();
    for (let i = 1; i < aRows.length; i++) {
      if (String(aRows[i][0]).trim() === classCode) {
        const stuNum = Number(aRows[i][2]);
        const stuName = String(aRows[i][3] || '');
        const matchedStu = classInfo.students.find(s => s.number === stuNum && s.name === stuName)
          || classInfo.students.find(s => s.name === stuName);
        classInfo.answers.push({
          id: 'a_' + classCode + '_' + String(aRows[i][4]) + '_' + (matchedStu ? matchedStu.id : stuNum),
          questionId: String(aRows[i][4]),
          studentId: matchedStu ? matchedStu.id : ('unknown_' + stuNum),
          text: String(aRows[i][6] || ''),
          emoji: String(aRows[i][7] || '😊'),
          updatedAt: String(aRows[i][8] || ''),
          isPublic: String(aRows[i][9]) === '공개'
        });
      }
    }
  }

  return classInfo;
}

// 공용: 시트가 없으면 자동 생성하고 헤더 추가
function getOrCreateSheet(ss, sheetName, headers) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#F2ECE1');
  }
  return sheet;
}

// 공용: 특정 학급코드의 기존 행을 모두 삭제 (전체 동기화 시 중복 방지)
function deleteRowsByClassCode(ss, sheetName, classCode) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues();
  const targetCode = String(classCode || '').trim();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).trim() === targetCode) {
      sheet.deleteRow(i + 1);
    }
  }
}

// 1) 학급정보 시트 기록/수정
function upsertClassInfo(ss, info) {
  const sheet = getOrCreateSheet(ss, '학급정보', [
    '학급코드', '학급명', '관리자비밀번호', '연동URL', '최종수정일시'
  ]);
  const rows = sheet.getDataRange().getValues();
  const targetCode = String(info.code || '').trim();
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const rowData = [
    targetCode,
    info.name || '',
    info.adminPin || '',
    info.sheetWebhookUrl || '',
    nowStr
  ];

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === targetCode) {
      sheet.getRange(i + 1, 1, 1, rowData.length).setValues([rowData]);
      return;
    }
  }
  sheet.appendRow(rowData);
}

// 2) 학생명단 시트 기록/수정/실제삭제
function upsertStudent(ss, classCode, student, status) {
  const sheet = getOrCreateSheet(ss, '학생명단', [
    '학급코드', '학생ID', '번호', '이름', '상태'
  ]);
  const rows = sheet.getDataRange().getValues();
  const targetCode = String(classCode || '').trim();
  const targetId = String(student.id || '').trim();

  // 기존 중복 행 정리
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).trim() === targetCode && String(rows[i][1]).trim() === targetId) {
      sheet.deleteRow(i + 1);
    }
  }

  // 삭제 요청이면 종료
  if (status === '삭제') return;

  const rowData = [
    targetCode,
    targetId,
    student.number || '',
    student.name || '',
    '정상'
  ];
  sheet.appendRow(rowData);
}

// 3) 질문목록 시트 기록/수정/실제삭제 (공개/비공개 수정 시 중복 행 방지)
function upsertQuestion(ss, classCode, question, status, order) {
  const sheet = getOrCreateSheet(ss, '질문목록', [
    '학급코드', '질문ID', '질문내용', '공개여부', '등록일', '상태', '순서'
  ]);
  const rows = sheet.getDataRange().getValues();
  const targetCode = String(classCode || '').trim();
  const targetId = String(question.id || '').trim();

  // 기존에 같은 학급코드 + 질문ID로 남아있는 행(중복 포함)을 모두 찾아 제거
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).trim() === targetCode && String(rows[i][1]).trim() === targetId) {
      sheet.deleteRow(i + 1);
    }
  }

  // 삭제 요청이면 질문 행 제거와 함께 관련 문답기록 행도 완전히 삭제하고 종료
  if (status === '삭제') {
    const ansSheet = ss.getSheetByName('문답기록');
    if (ansSheet) {
      const ansRows = ansSheet.getDataRange().getValues();
      for (let i = ansRows.length - 1; i >= 1; i--) {
        if (String(ansRows[i][0]).trim() === targetCode && String(ansRows[i][4]).trim() === targetId) {
          ansSheet.deleteRow(i + 1);
        }
      }
    }
    return;
  }

  // 최신 상태(공개/비공개, 질문내용, 순서)의 행 1개만 새로 기록
  const rowData = [
    targetCode,
    targetId,
    question.text || '',
    question.isPublic ? '공개' : '비공개',
    question.createdAt || '',
    '정상',
    order !== undefined && order !== null ? order : (question.order !== undefined ? question.order : 0)
  ];
  sheet.appendRow(rowData);
}

// 4) 문답기록 시트 기록/수정 (동명이인 대비: 번호 + 이름 + 질문ID 기준)
function upsertAnswer(ss, data) {
  const sheet = getOrCreateSheet(ss, '문답기록', [
    '학급코드', '학급명', '학생번호', '이름', '질문ID', '질문내용', '답변내용', '선택이모지', '제출일시', '공개여부'
  ]);
  const rows = sheet.getDataRange().getValues();
  const targetCode = String(data.classCode || '').trim();
  const targetNum = String(data.studentNumber || '').trim();
  const targetName = String(data.studentName || '').trim();
  const targetQId = String(data.questionId || '').trim();

  // 기존 중복 행 정리
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      String(rows[i][0]).trim() === targetCode &&
      String(rows[i][2]).trim() === targetNum &&
      String(rows[i][3]).trim() === targetName &&
      String(rows[i][4]).trim() === targetQId
    ) {
      sheet.deleteRow(i + 1);
    }
  }

  const rowData = [
    targetCode,
    data.className || '',
    data.studentNumber || '',
    targetName,
    targetQId,
    data.questionText || '',
    data.answerText || '',
    data.emoji || '',
    data.updatedAt || '',
    data.isPublic || '비공개'
  ];
  sheet.appendRow(rowData);
}

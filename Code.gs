const QUESTIONS = '문제 은행';
const RESULTS = '결과 확인';
const SETTINGS = '시험 설정';
const QUESTION_HEADERS = ['문항 ID', '유형', '질문', '보기 1', '보기 2', '보기 3', '보기 4', '정답', '해설'];
const RESULT_HEADERS = ['제출 시각', '학번', '이름', '정답 수', '총 문항', '정답률', '판정', '미응답 수', '오답 문항', '미응답 문항', '문항별 제출 답안', '시험 제목', '통과 기준', '시험 버전', '제출 ID'];
const SETTINGS_HEADERS = ['설정 항목', '값', '설명'];
const LAYOUT_VERSION = '2';
const MAX_QUESTIONS = 120;
const MAX_ANSWER_LENGTH = 250;

function onOpen(event) {
  SpreadsheetApp.getUi().createMenu('교실 퀴즈')
    .addItem('시험 시트 초기 설정', 'initializeQuiz_').addToUi();
  const book = event?.source ?? SpreadsheetApp.getActiveSpreadsheet();
  try {
    setupQuizSheets_(book, true);
  } catch (error) {
    console.warn('교실 퀴즈 자동 설정 실패', error);
    book.toast('자동 설정을 완료하지 못했습니다. 교실 퀴즈 → 시험 시트 초기 설정을 실행해 주세요.',
      '교실 퀴즈', 8);
  }
}

function initializeQuiz_() {
  setupQuizSheets_(SpreadsheetApp.getActiveSpreadsheet(), false);
}

function quizSheetsReady_(book, properties) {
  return properties.getProperty('QUIZ_LAYOUT_VERSION') === LAYOUT_VERSION
    && properties.getProperty('QUIZ_SPREADSHEET_ID') === book.getId()
    && [QUESTIONS, RESULTS, SETTINGS].every(name => book.getSheetByName(name));
}

function setupQuizSheets_(book, automatic) {
  const properties = PropertiesService.getScriptProperties();
  if (automatic && quizSheetsReady_(book, properties)) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(automatic ? 3000 : 30000);
  try {
    if (automatic && quizSheetsReady_(book, properties)) return;
    const onlySheet = book.getSheets().length === 1 ? book.getSheets()[0] : null;
    const blankSheet = onlySheet && !onlySheet.getLastRow()
      && ![RESULTS, SETTINGS].includes(onlySheet.getName())
      ? onlySheet : null;
    const questionsSource = locateSheet_(book, [QUESTIONS, '시트1'], QUESTION_HEADERS) || blankSheet;
    const resultsSource = locateSheet_(book, [RESULTS, '시트2', '응시 결과'], RESULT_HEADERS);
    const settingsSource = locateSheet_(book, [SETTINGS], SETTINGS_HEADERS);
    const questionSheet = prepareSheet_(book, questionsSource, QUESTIONS, QUESTION_HEADERS);
    const results = prepareSheet_(book, resultsSource, RESULTS, RESULT_HEADERS);
    const settings = prepareSheet_(book, settingsSource, SETTINGS, SETTINGS_HEADERS);
    initializeSettings_(settings, questionSheet);
    questionSheet.getRange('A:I').setNumberFormat('@');
    questionSheet.setColumnWidth(3, 400).setColumnWidth(9, 420);
    results.setColumnWidth(1, 160).setColumnWidth(11, 300).setColumnWidth(12, 230);
    results.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    results.getRange('B:C').setNumberFormat('@');
    results.getRange('F:F').setNumberFormat('0.0%');
    results.getRange('K:K').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP);
    results.hideColumns(14, 2);
    if (!results.getFilter()) results.getRange(1, 1, results.getMaxRows(), 13).createFilter();
    book.setSpreadsheetTimeZone('Asia/Seoul');
    SpreadsheetApp.flush();
    properties.setProperties({
      QUIZ_SPREADSHEET_ID: book.getId(),
      QUIZ_LAYOUT_VERSION: LAYOUT_VERSION
    });
  } finally {
    lock.releaseLock();
  }
  book.toast('문제 은행, 결과 확인, 시험 설정 탭을 준비했습니다.', '교실 퀴즈');
}

function locateSheet_(book, names, headers) {
  const sheets = names.map(name => book.getSheetByName(name)).filter(Boolean);
  if (sheets.length > 1) {
    const sheetNames = sheets.map(sheet => '「' + sheet.getName() + '」').join(', ');
    throw new Error(sheetNames + ' 탭이 모두 있습니다. 사용할 탭을 하나 정하고 나머지 탭의 이름을 바꿔 주세요.');
  }
  const [sheet] = sheets;
  if (sheet && sheet.getLastRow()) {
    const values = sheet.getRange(1, 1, 1, headers.length).getDisplayValues()[0];
    if (values.some((value, index) => value !== headers[index])) {
      throw new Error('「' + sheet.getName() + '」 시트의 1행 열 제목을 확인해 주세요.');
    }
  }
  return sheet;
}

function prepareSheet_(book, source, name, headers) {
  const sheet = source || book.insertSheet(name);
  if (sheet.getName() !== name) sheet.setName(name);
  if (!sheet.getLastRow()) writeHeader_(sheet.getRange(1, 1, 1, headers.length), headers);
  sheet.setFrozenRows(1);
  return sheet;
}

function writeHeader_(range, headers) {
  range.setValues([headers]).setBackground('#0b5c49').setFontColor('#ffffff').setFontWeight('bold');
}

function initializeSettings_(sheet, questionSheet) {
  const defaults = [
    ['시험 제목', '교실 퀴즈', '학생용 첫 화면에 표시됩니다.'],
    ['안내 문구', '', '비워 둘 수 있습니다.'],
    ['통과 기준', '1', '통과에 필요한 정답 수입니다.'],
    ['응시 가능', '아니오', '예는 응시 개방, 아니오는 새 응시와 신규 제출 마감입니다.'],
    ['응시 코드', Utilities.getUuid().slice(0, 6).toUpperCase(), '비워 두면 코드 입력 없이 응시할 수 있습니다.']
  ];
  const embedded = questionSheet.getMaxColumns() >= 13
    ? questionSheet.getRange(1, 11, defaults.length + 1, SETTINGS_HEADERS.length) : null;
  const [embeddedHeader, ...embeddedRows] = embedded ? embedded.getDisplayValues() : [[]];
  const hasEmbeddedSettings = SETTINGS_HEADERS.every((label, index) => label === embeddedHeader[index])
    && defaults.every(([label]) => embeddedRows.some(([key]) => key.trim() === label));
  const oldValues = new Map(hasEmbeddedSettings
    ? embeddedRows.map(([label, value]) => [label.trim(), value]) : []);

  let lastRow = sheet.getLastRow();
  const previousRows = sheet.getRange(2, 1, Math.max(1, lastRow - 1), 1).getDisplayValues();
  const rowsByLabel = new Map(previousRows.map(([label], index) => [label.trim(), index + 2]));
  defaults.forEach(([label, value, description]) => {
    const row = rowsByLabel.get(label);
    if (!row) {
      lastRow++;
      sheet.getRange(lastRow, 2).setNumberFormat('@');
      sheet.getRange(lastRow, 1, 1, SETTINGS_HEADERS.length)
        .setValues([[label, sheetText_(oldValues.get(label) ?? value), description]]);
    } else if (oldValues.has(label)) {
      sheet.getRange(row, 2).setNumberFormat('@').setValue(sheetText_(oldValues.get(label)));
    }
  });
  if (hasEmbeddedSettings) {
    SpreadsheetApp.flush();
    embedded.clearContent();
  }
  sheet.setColumnWidth(1, 135).setColumnWidth(2, 360).setColumnWidth(3, 440);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('교실 퀴즈')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getQuizInfo() {
  return publicCall_(() => {
    const settings = readSettings_(getBook_());
    return { title: settings.title, description: settings.description, open: settings.open,
      needsCode: Boolean(settings.code) };
  });
}

function startQuiz(code) {
  return publicCall_(() => {
    const book = getBook_();
    const settings = readSettings_(book);
    checkAccess_(settings, code);
    const bank = readBank_(book, settings);
    return {
      submissionId: Utilities.getUuid(), version: bank.version, pass: bank.pass,
      questions: bank.questions.map(question => ({
        id: question.id, type: question.type, prompt: question.prompt, options: question.options
      }))
    };
  });
}

function submitQuiz(payload) {
  return publicCall_(() => {
    const attempt = validateSubmission_(payload);
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) userError_('제출이 몰리고 있습니다. 잠시 뒤 다시 제출해 주세요.');
    try {
      const book = getBook_();
      const results = book.getSheetByName(RESULTS);
      const existing = findReceipt_(results, attempt);
      if (existing) return existing;
      const settings = readSettings_(book);
      checkAccess_(settings, attempt.code);
      const bank = readBank_(book, settings);
      if (bank.version !== attempt.version) {
        userError_('시험 설정이나 문항이 변경되었습니다. 첫 화면을 다시 열어 응시해 주세요.');
      }
      const grade = grade_(bank, attempt.answers);
      const row = results.getLastRow() + 1;
      if (row > results.getMaxRows()) results.insertRowsAfter(results.getMaxRows(), 100);
      results.getRange(row, 1, 1, RESULT_HEADERS.length).setValues([[
        new Date(), sheetText_(attempt.number), sheetText_(attempt.name), grade.correct, grade.total,
        grade.correct / grade.total, grade.passed ? '통과' : '기준 미달', grade.missing.length,
        sheetText_(grade.wrong.join(', ')), sheetText_(grade.missing.join(', ')),
        sheetText_(grade.details.join('\n')), sheetText_(settings.title), bank.pass, bank.version,
        attempt.submissionId
      ]]);
      SpreadsheetApp.flush();
      return receipt_(grade.correct, grade.total, bank.pass, grade.missing.length);
    } finally {
      lock.releaseLock();
    }
  });
}

function publicCall_(run) {
  try {
    return { ok: true, data: run() };
  } catch (error) {
    return { ok: false, message: error.studentMessage || '처리 중 오류가 발생했습니다. 다시 시도하거나 담당 교사에게 알려 주세요.' };
  }
}

function userError_(message) {
  const error = new Error(message);
  error.studentMessage = message;
  throw error;
}

function getBook_() {
  const id = PropertiesService.getScriptProperties().getProperty('QUIZ_SPREADSHEET_ID');
  if (!id) userError_('시험 준비 중입니다. 담당 교사에게 알려 주세요.');
  return SpreadsheetApp.openById(id);
}

function readSettings_(book) {
  const sheet = book.getSheetByName(SETTINGS);
  const rows = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), 2).getDisplayValues();
  const values = new Map(rows.map(([label, value]) => [label.trim(), value.trim()]));
  const title = values.get('시험 제목');
  const pass = Number(values.get('통과 기준'));
  const open = values.get('응시 가능');
  const code = values.get('응시 코드') || '';
  if (!title || title.length > 120 || !Number.isInteger(pass) || pass < 1
      || !['예', '아니오'].includes(open) || code.length > 50) {
    userError_('시험 설정을 확인 중입니다. 담당 교사에게 알려 주세요.');
  }
  return { title, pass, open: open === '예', code, description: values.get('안내 문구') || '' };
}

function checkAccess_(settings, code) {
  if (!settings.open) userError_('현재 응시 또는 제출이 마감되었습니다. 담당 교사에게 알려 주세요.');
  if (settings.code && (typeof code !== 'string' || code.trim() !== settings.code)) {
    userError_('응시 코드가 맞지 않습니다. 담당 교사에게 받은 코드를 확인해 주세요.');
  }
}

function readBank_(book, settings) {
  const sheet = book.getSheetByName(QUESTIONS);
  const rows = sheet.getRange(2, 1, Math.max(1, sheet.getLastRow() - 1), QUESTION_HEADERS.length).getDisplayValues();
  const ids = new Set();
  const questions = [];
  rows.forEach((cells, index) => {
    const [id, type, prompt, ...rest] = cells.map(value => value.trim());
    if (!cells.some(cell => cell.trim())) return;
    const fail = () => userError_(QUESTIONS + ' 탭의 ' + (index + 2) + '행을 확인해 주세요. 담당 교사에게 알려 주세요.');
    if (!/^[A-Za-z0-9_-]{1,30}$/.test(id) || ids.has(id) || !prompt || prompt.length > 1000) fail();
    const [one, two, three, four, key] = rest;
    if (type === '객관식') {
      const options = [one, two, three, four];
      while (options.length && !options[options.length - 1]) options.pop();
      const answer = Number(key) - 1;
      if (options.length < 2 || options.some(option => !option || option.length > MAX_ANSWER_LENGTH)
          || new Set(options).size !== options.length || !/^[1-4]$/.test(key) || answer >= options.length) fail();
      questions.push({ id, type: 'choice', prompt, options, answer });
    } else if (type === '단답형') {
      const accepted = key.split('|').map(value => normalize_(value)).filter(Boolean);
      if (!accepted.length || accepted.some(value => value.length > MAX_ANSWER_LENGTH)) fail();
      questions.push({ id, type: 'short', prompt, options: [], accepted });
    } else {
      fail();
    }
    ids.add(id);
  });
  if (!questions.length || questions.length > MAX_QUESTIONS || settings.pass > questions.length) {
    userError_('문항 수나 통과 기준을 확인 중입니다. 담당 교사에게 알려 주세요.');
  }
  const content = JSON.stringify([settings.title, settings.pass, questions]);
  const version = Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, content, Utilities.Charset.UTF_8)).replace(/=+$/, '');
  return { pass: settings.pass, questions, version };
}

function normalize_(value) {
  return value.normalize('NFKC').replace(/\s+/g, '').toLocaleLowerCase('ko');
}

function validateSubmission_(payload) {
  const invalid = () => userError_('제출 형식을 확인할 수 없습니다. 시험을 다시 열어 주세요.');
  if (!payload || typeof payload !== 'object') invalid();
  const { submissionId, version, code, answers } = payload;
  const number = typeof payload.number === 'string' ? payload.number.trim() : '';
  const name = typeof payload.name === 'string' ? payload.name.trim() : '';
  if (!/^[0-9]{1,20}$/.test(number) || !name || name.length > 50 || /[\u0000-\u001f]/.test(name)) {
    userError_('학번은 숫자로 입력하고 이름을 확인해 주세요.');
  }
  if (typeof submissionId !== 'string' || !/^[a-f0-9-]{36}$/i.test(submissionId)
      || typeof version !== 'string' || !/^[\w-]{43}$/.test(version)
      || typeof code !== 'string' || code.length > 50 || !Array.isArray(answers)
      || answers.length < 1 || answers.length > MAX_QUESTIONS) invalid();
  return { submissionId, version, number, name, code, answers };
}

function grade_(bank, answers) {
  if (answers.length !== bank.questions.length) userError_('답안 수가 문항 수와 일치하지 않습니다.');
  const grade = { correct: 0, total: bank.questions.length, wrong: [], missing: [], details: [] };
  bank.questions.forEach((question, index) => {
    const answer = answers[index];
    const label = question.id;
    if (answer === null || (question.type === 'short' && typeof answer === 'string' && !answer.trim())) {
      grade.missing.push(label);
      grade.details.push(label + ' [미응답]');
      return;
    }
    let right, shown;
    if (question.type === 'choice') {
      if (!Number.isInteger(answer) || answer < 0 || answer >= question.options.length) userError_('객관식 답안을 확인해 주세요.');
      right = answer === question.answer;
      shown = (answer + 1) + '. ' + question.options[answer];
    } else {
      if (typeof answer !== 'string' || answer.length > MAX_ANSWER_LENGTH) userError_('단답형 답안을 확인해 주세요.');
      right = question.accepted.includes(normalize_(answer));
      shown = answer.trim();
    }
    if (right) grade.correct++;
    else grade.wrong.push(label);
    grade.details.push(label + (right ? ' [정답] ' : ' [오답] ') + shown.replace(/\s+/g, ' '));
  });
  grade.passed = grade.correct >= bank.pass;
  return grade;
}

function sheetText_(value) {
  return /^[\s']*[=+@-]|^'/.test(value) ? "'" + value : value;
}

function findReceipt_(sheet, attempt) {
  const count = sheet.getLastRow() - 1;
  if (count < 1) return null;
  const found = sheet.getRange(2, 15, count, 1).createTextFinder(attempt.submissionId)
    .matchEntireCell(true).findNext();
  if (!found) return null;
  const row = sheet.getRange(found.getRow(), 1, 1, RESULT_HEADERS.length).getDisplayValues()[0];
  if (row[1] !== attempt.number || row[2] !== attempt.name || row[13] !== attempt.version) {
    userError_('기존 제출 정보와 일치하지 않습니다. 시험을 다시 열어 주세요.');
  }
  return receipt_(Number(row[3]), Number(row[4]), Number(row[12]), Number(row[7]));
}

function receipt_(correct, total, pass, missing) {
  return { correct, total, pass, missing, passed: correct >= pass };
}

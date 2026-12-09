const SHEETS = {
  settings: '설정',
  dates: '날짜',
  cakes: '케이크',
  questions: '설문',
  reservations: '예약',
  status: '현황',
};

const RES_HEADERS = ['접수시각', '예약번호', '픽업날짜', '이름', '연락처', '수량', '상태'];
const RES_COL = { date: 2, phone: 4, qty: 5, status: 6 };
const STATUS_CANCELLED = '취소';
const STATUSES = ['접수', '확정', STATUS_CANCELLED];
const QUESTION_TYPES = ['단답', '장문', '선택', '복수선택'];
const DATE_FIXED_HEADERS = ['날짜', '마감'];
const STATUS_HEADERS = ['날짜 (수정금지)', '케이크', '하루 수량', '예약된 수량', '남은 수량', '상태'];
const MAX_TEXT = 500;
const LOCK_LABEL = ' (수정금지)';
const LOCK_COLOR = '#d93025';
const GUARD_PREFIX = '베이글리 수정금지: ';
const HEADER_BG = '#efe6d8';
const INITIAL_CAKE_QTY = 10;

const DEFAULT_SETTINGS = [
  ['가게 이름', '베이글리'],
  ['제목', '크리스마스 케이크 예약'],
  ['안내 문구', '픽업 날짜를 고르고 예약서를 작성해 주세요. 날짜마다 준비한 수량이 다 차면 마감됩니다.'],
  ['예약 받기', true],
  ['1인당 최대 수량', 3],
  ['남은 수량 보여주기', true],
  ['완료 안내', '예약이 접수되었습니다. 확인 후 연락드리겠습니다.'],
];

const DEFAULT_DATES = ['2026-12-24', '2026-12-25', '2026-12-26'];

const DEFAULT_CAKES = [
  ['딸기 생크림 케이크', '', '', true, INITIAL_CAKE_QTY],
  ['초코 케이크', '', '', true, INITIAL_CAKE_QTY],
];

const DEFAULT_QUESTIONS = [
  ['픽업 시간', '선택', '11:00~13:00, 13:00~15:00, 15:00~17:00', true, true, ''],
  ['레터링 문구', '단답', '', false, true, '원하시는 경우에만 적어 주세요.'],
  ['요청사항', '장문', '', false, true, ''],
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('베이글리 예약')
    .addItem('시트 초기 설정', 'setup')
    .addItem('선택한 예약 취소', 'cancelSelected')
    .addItem('수량 다시 계산', 'refreshCounts')
    .addToUi();
}

// 이미 내용이 있는 탭은 건드리지 않는다. 운영 중에 다시 실행해도 데이터가 지워지지 않아야 한다.
// 예외는 예전 구조의 날짜 탭이다. 날짜와 마감 체크만 옮기고 새 구조로 다시 만든다.
function setup() {
  const ss = SpreadsheetApp.getActive();

  const settings = getOrCreateSheet_(ss, SHEETS.settings);
  if (settings.getLastRow() === 0) {
    settings.getRange(1, 1, 1, 2).setValues([['항목', '값']]);
    settings.getRange(2, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS);
    DEFAULT_SETTINGS.forEach(function (row, i) {
      if (typeof row[1] === 'boolean') settings.getRange(i + 2, 2).insertCheckboxes();
    });
    styleHeader_(settings, 2);
    settings.setColumnWidth(1, 200);
    settings.setColumnWidth(2, 520);
  }
  renameSetting_(settings, '한 번에 예약 가능한 수량', '1인당 최대 수량');
  deleteSetting_(settings, '하루 기본 수량');

  const cakes = getOrCreateSheet_(ss, SHEETS.cakes);
  if (cakes.getLastRow() === 0) {
    cakes.getRange(1, 1, 1, 5).setValues([['케이크 이름', '가격', '설명', '판매', '하루 기본 수량']]);
    cakes.getRange(2, 1, DEFAULT_CAKES.length, 5).setValues(DEFAULT_CAKES);
    cakes.getRange(2, 4, 30, 1).insertCheckboxes();
    cakes.setColumnWidth(1, 200);
    cakes.setColumnWidth(3, 320);
  } else if (String(cakes.getRange(1, 5).getValue()).trim() === '') {
    cakes.getRange(1, 5).setValue('하루 기본 수량');
    readRows_(cakes, 5).forEach(function (row, i) {
      if (String(row[0]).trim() && row[4] === '') cakes.getRange(i + 2, 5).setValue(INITIAL_CAKE_QTY);
    });
  }
  styleHeader_(cakes, 5);
  cakes.getRange(1, 1).setNote('이름을 바꾸면 예약 탭과 날짜 탭에 새 열이 생깁니다. 예약을 받기 시작한 뒤에는 이름을 바꾸지 않는 편이 좋습니다.');
  cakes.getRange(1, 2).setNote('숫자만 적습니다. 비워 두면 가격을 보여주지 않습니다.');
  cakes.getRange(1, 4).setNote('체크를 풀면 모든 날짜에서 케이크가 사라집니다.');
  cakes.getRange(1, 5).setNote('날짜 탭에서 따로 적지 않은 날에 받는 수량입니다.');

  const dates = getOrCreateSheet_(ss, SHEETS.dates);
  let dateRows = DEFAULT_DATES.map(function (d) { return [d, false]; });
  const oldLayout = String(dates.getRange(1, 2).getValue()).indexOf('하루 수량') === 0;
  if (oldLayout) {
    const tz = ss.getSpreadsheetTimeZone();
    dateRows = readRows_(dates, 3)
      .filter(function (row) { return String(row[0]).trim() !== ''; })
      .map(function (row) { return [toDateKey_(row[0], tz), row[2] === true]; });
    dates.getRange(1, 1, dates.getMaxRows(), dates.getMaxColumns()).clearDataValidations();
    dates.clear();
    dates.clearNotes();
  }
  if (dates.getLastRow() === 0) {
    dates.getRange(1, 1, 1, 2).setValues([DATE_FIXED_HEADERS]);
    dates.getRange(2, 1, 30, 1).setNumberFormat('@');
    if (dateRows.length) dates.getRange(2, 1, dateRows.length, 2).setValues(dateRows);
    dates.getRange(2, 2, 30, 1).insertCheckboxes();
    dates.getRange(1, 1).setNote('2026-12-24 형식으로 적습니다. 행을 추가하면 예약 페이지에 날짜가 생깁니다.');
    dates.getRange(1, 2).setNote('체크하면 수량이 남아 있어도 그 날짜는 예약을 받지 않습니다.');
  }

  const questions = getOrCreateSheet_(ss, SHEETS.questions);
  if (questions.getLastRow() === 0) {
    const rows = 30;
    questions.getRange(1, 1, 1, 6).setValues([['질문', '유형', '선택지', '필수', '사용', '도움말']]);
    questions.getRange(2, 1, DEFAULT_QUESTIONS.length, 6).setValues(DEFAULT_QUESTIONS);
    questions.getRange(2, 2, rows, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(QUESTION_TYPES, true).setAllowInvalid(false).build()
    );
    questions.getRange(2, 4, rows, 2).insertCheckboxes();
    questions.getRange(1, 3).setNote('선택, 복수선택 유형일 때 쉼표로 구분해서 적습니다.');
    questions.getRange(1, 5).setNote('체크를 풀면 예약 페이지에서 질문이 사라집니다.');
    styleHeader_(questions, 6);
    questions.setColumnWidth(1, 180);
    questions.setColumnWidth(3, 360);
    questions.setColumnWidth(6, 280);
  }

  const reservations = getOrCreateSheet_(ss, SHEETS.reservations);
  if (reservations.getLastRow() === 0) {
    reservations.getRange(1, 1, 1, RES_HEADERS.length).setValues([RES_HEADERS]);
    reservations.getRange('C:C').setNumberFormat('@');
    reservations.getRange('E:E').setNumberFormat('@');
    styleHeader_(reservations, RES_HEADERS.length);
  }
  reservations.getRange(1, 7).setNote('취소로 바꾸면 그 예약은 수량에서 빠지고 자리가 다시 열립니다. 접수나 확정으로 되돌리면 다시 수량에 들어갑니다.');
  reservations.getRange('G2:G').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build()
  );
  if (reservations.getConditionalFormatRules().length === 0) {
    reservations.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=$G2="' + STATUS_CANCELLED + '"')
        .setFontColor('#a39b91')
        .setStrikethrough(true)
        .setBackground('#f4f0e8')
        .setRanges([reservations.getRange('A2:Z')])
        .build(),
    ]);
  }

  const status = getOrCreateSheet_(ss, SHEETS.status);

  refreshCounts_();
  applyGuards_(settings, dates, cakes, questions, reservations, status);
  SpreadsheetApp.flush();
}

// 빨간 글씨는 손대면 예약이 깨지는 칸이다. 경고만 띄우는 보호를 걸어서 실수로 고치려 하면 확인 창이 뜬다.
function applyGuards_(settings, dates, cakes, questions, reservations, status) {
  [settings, dates, cakes, questions, reservations, status].forEach(function (sheet) {
    [SpreadsheetApp.ProtectionType.RANGE, SpreadsheetApp.ProtectionType.SHEET].forEach(function (type) {
      sheet.getProtections(type).forEach(function (p) {
        if (String(p.getDescription()).indexOf(GUARD_PREFIX) === 0) p.remove();
      });
    });
  });
  const guard = function (range, reason) {
    range.setFontColor(LOCK_COLOR);
    range.protect().setDescription(GUARD_PREFIX + reason).setWarningOnly(true);
  };
  const label = function (cell) {
    const text = String(cell.getValue()).trim();
    if (text && text.indexOf(LOCK_LABEL.trim()) === -1) cell.setValue(text + LOCK_LABEL);
  };
  const headerReason = '제목 줄입니다. 열 이름과 순서를 바꾸거나 열을 지우지 않습니다.';

  label(settings.getRange('A1'));
  guard(settings.getRange('A:A'), '항목 이름을 바꾸면 그 설정을 읽지 못합니다. 값 칸만 고칩니다.');

  guard(dates.getRange('1:1'), headerReason + ' 케이크 열은 케이크 탭에 이름을 적으면 자동으로 생깁니다.');
  guard(cakes.getRange('1:1'), headerReason);
  guard(questions.getRange('1:1'), headerReason);

  label(reservations.getRange('A1'));
  label(reservations.getRange('B1'));
  guard(reservations.getRange('1:1'), headerReason);
  guard(reservations.getRange('A:B'), '접수시각과 예약번호는 자동으로 적힙니다.');

  status.getRange(1, 1, status.getMaxRows(), status.getMaxColumns()).setFontColor(LOCK_COLOR);
  status.protect().setDescription(GUARD_PREFIX + '스크립트가 계산해서 적는 탭입니다. 수량은 케이크 탭과 날짜 탭에서 바꿉니다.').setWarningOnly(true);
}

function onEdit(e) {
  const name = e.range.getSheet().getName();
  if (name === SHEETS.reservations || name === SHEETS.dates || name === SHEETS.cakes) refreshCounts_();
}

// 현황 탭은 수식이 아니라 값으로 적는다. 날짜 칸이 글자든 날짜 형식이든 같은 기준으로 세기 위해서다.
function refreshCounts_() {
  const ss = SpreadsheetApp.getActive();
  ensureDateColumns_(ss);

  const state = readState_(ss);
  const rows = [];
  state.days.forEach(function (day) {
    day.cakes.forEach(function (c) {
      let text = '예약 가능';
      if (c.limit <= 0) text = '판매 안 함';
      else if (day.closedByAdmin) text = '마감';
      else if (c.remaining <= 0) text = '품절';
      rows.push([day.date, c.name, c.limit, c.reserved, c.remaining, text]);
    });
  });

  const sheet = getOrCreateSheet_(ss, SHEETS.status);
  sheet.clearContents();
  sheet.getRange(1, 1, 1, STATUS_HEADERS.length).setValues([STATUS_HEADERS]).setFontWeight('bold').setBackground(HEADER_BG);
  sheet.setFrozenRows(1);
  sheet.getRange('A:A').setNumberFormat('@');
  if (rows.length) sheet.getRange(2, 1, rows.length, STATUS_HEADERS.length).setValues(rows);
}

function refreshCounts() {
  refreshCounts_();
}

function ensureDateColumns_(ss) {
  const sheet = ss.getSheetByName(SHEETS.dates);
  if (!sheet || sheet.getLastRow() === 0) return;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
  readCakes_(ss).forEach(function (cake) {
    if (headers.indexOf(cake.name) !== -1) return;
    headers.push(cake.name);
    sheet.getRange(1, headers.length)
      .setValue(cake.name)
      .setFontWeight('bold')
      .setBackground(HEADER_BG)
      .setFontColor(LOCK_COLOR)
      .setNote('이 날짜에 받을 수량입니다. 비워 두면 케이크 탭의 하루 기본 수량을 쓰고, 0을 적으면 그날은 이 케이크를 팔지 않습니다.');
  });
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground(HEADER_BG);
  sheet.setFrozenRows(1);
}

function cancelSelected() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHEETS.reservations) {
    ui.alert('예약 탭에서 취소할 예약의 행을 고른 뒤 다시 눌러 주세요.');
    return;
  }

  const rowSet = {};
  sheet.getActiveRangeList().getRanges().forEach(function (range) {
    for (let r = range.getRow(); r <= range.getLastRow(); r++) {
      if (r >= 2 && r <= sheet.getLastRow()) rowSet[r] = true;
    }
  });

  const targets = [];
  Object.keys(rowSet).map(Number).sort(function (a, b) { return a - b; }).forEach(function (r) {
    const row = sheet.getRange(r, 1, 1, RES_HEADERS.length).getValues()[0];
    if (!row[1] || String(row[RES_COL.status]).trim() === STATUS_CANCELLED) return;
    targets.push({ row: r, text: row[1] + ' ' + row[3] + ' (' + row[RES_COL.date] + ', ' + row[RES_COL.qty] + '개)' });
  });

  if (!targets.length) {
    ui.alert('취소할 예약이 없습니다. 이미 취소된 예약이거나 빈 행입니다.');
    return;
  }

  const lines = targets.map(function (t) { return t.text; }).join('\n');
  const answer = ui.alert('예약 ' + targets.length + '건을 취소할까요?', lines, ui.ButtonSet.OK_CANCEL);
  if (answer !== ui.Button.OK) return;

  targets.forEach(function (t) { sheet.getRange(t.row, RES_COL.status + 1).setValue(STATUS_CANCELLED); });
  refreshCounts_();
  ui.alert(targets.length + '건을 취소했습니다. 그만큼 예약 자리가 다시 열렸습니다.');
}

function doGet() {
  return json_(buildConfig_());
}

function doPost(e) {
  let payload;
  try {
    payload = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: '요청 형식이 올바르지 않습니다.' });
  }

  // 사람에게는 보이지 않는 입력칸이다. 값이 들어 있으면 자동 입력으로 보고 저장하지 않는다.
  if (payload.website) return json_({ ok: true, reservationId: '' });

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return json_({ ok: false, error: '지금 예약이 몰리고 있습니다. 잠시 후 다시 시도해 주세요.' });
  }

  try {
    return json_(reserve_(payload));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: '예약을 저장하지 못했습니다. 잠시 후 다시 시도해 주세요.' });
  } finally {
    lock.releaseLock();
  }
}

function reserve_(payload) {
  const config = buildConfig_();
  if (!config.open) return fail_('지금은 예약을 받지 않습니다.', config);

  const name = clean_(payload.name);
  const phone = String(payload.phone || '').replace(/[^0-9]/g, '');
  const dateKey = clean_(payload.date);
  const limitText = '1인당 ' + config.maxPerPerson + '개까지 예약할 수 있습니다.';

  const day = config.dates.filter(function (d) { return d.date === dateKey; })[0];
  if (!day) return fail_('선택한 날짜는 예약할 수 없습니다.', config);
  if (day.closed) return fail_('선택한 날짜는 마감되었습니다.', config);

  const items = payload.items || {};
  const qtyByCake = {};
  let quantity = 0;
  for (let i = 0; i < config.cakes.length; i++) {
    const cakeName = config.cakes[i].name;
    const n = Number(items[cakeName] || 0);
    if (!Number.isInteger(n) || n < 0) return fail_('수량을 확인해 주세요.', config);
    if (n === 0) continue;
    const stock = day.cakes.filter(function (c) { return c.name === cakeName; })[0];
    if (!stock) return fail_('"' + cakeName + '"는 선택한 날짜에 예약할 수 없습니다.', config);
    if (n > stock.remaining) {
      const left = stock.remaining > 0 ? stock.remaining + '개만 남았습니다.' : '마감되었습니다.';
      return fail_('"' + cakeName + '"는 선택한 날짜에 ' + left, config);
    }
    qtyByCake[cakeName] = n;
    quantity += n;
  }

  if (quantity < 1) return fail_('케이크를 1개 이상 골라 주세요.', config);
  if (quantity > config.maxPerPerson) return fail_(limitText, config);
  if (!name) return fail_('이름을 입력해 주세요.', config);
  if (phone.length < 9 || phone.length > 11) return fail_('연락처를 확인해 주세요.', config);

  const already = countByPhone_(phone);
  if (already + quantity > config.maxPerPerson) {
    return fail_('이 연락처로 이미 ' + already + '개를 예약하셨습니다. ' + limitText, config);
  }

  const answers = payload.answers || {};
  const answerByLabel = {};
  for (let i = 0; i < config.questions.length; i++) {
    const q = config.questions[i];
    const raw = answers[q.label];
    const value = Array.isArray(raw) ? raw.map(clean_).filter(String).join(', ') : clean_(raw);
    if (q.required && !value) return fail_('"' + q.label + '" 항목을 입력해 주세요.', config);
    answerByLabel[q.label] = value;
  }

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.reservations);
  const headers = ensureAnswerColumns_(sheet, Object.keys(qtyByCake).concat(Object.keys(answerByLabel)));
  const reservationId = 'BG-' + ('0000' + sheet.getLastRow()).slice(-4);

  const row = headers.map(function (h) {
    switch (h) {
      case '접수시각': return new Date();
      case '예약번호': return reservationId;
      case '픽업날짜': return dateKey;
      case '이름': return safeCell_(name);
      case '연락처': return formatPhone_(phone);
      case '수량': return quantity;
      case '상태': return '접수';
      default:
        if (Object.prototype.hasOwnProperty.call(qtyByCake, h)) return qtyByCake[h];
        return safeCell_(answerByLabel[h] || '');
    }
  });
  sheet.appendRow(row);
  refreshCounts_();
  SpreadsheetApp.flush();

  return { ok: true, reservationId: reservationId, message: config.doneMessage, config: buildConfig_() };
}

function buildConfig_() {
  const ss = SpreadsheetApp.getActive();
  const state = readState_(ss);
  const settings = state.settings;

  const dates = state.days.map(function (day) {
    const cakes = day.cakes
      .filter(function (c) { return c.limit > 0; })
      .map(function (c) { return { name: c.name, remaining: c.remaining }; });
    const remaining = cakes.reduce(function (sum, c) { return sum + c.remaining; }, 0);
    return { date: day.date, remaining: remaining, closed: day.closedByAdmin || remaining <= 0, cakes: cakes };
  });

  const cakeNames = state.cakes.map(function (c) { return c.name; });
  const questions = [];
  readRows_(ss.getSheetByName(SHEETS.questions), 6).forEach(function (row) {
    const label = String(row[0]).trim();
    if (!label || row[4] !== true || RES_HEADERS.indexOf(label) !== -1 || cakeNames.indexOf(label) !== -1) return;
    const type = QUESTION_TYPES.indexOf(row[1]) === -1 ? '단답' : row[1];
    questions.push({
      label: label,
      type: type,
      options: String(row[2]).split(',').map(function (s) { return s.trim(); }).filter(String),
      required: row[3] === true,
      help: String(row[5]).trim(),
    });
  });

  return {
    ok: true,
    shopName: String(settings['가게 이름'] || '베이글리'),
    title: String(settings['제목'] || '크리스마스 케이크 예약'),
    notice: String(settings['안내 문구'] || ''),
    doneMessage: String(settings['완료 안내'] || '예약이 접수되었습니다.'),
    open: settings['예약 받기'] !== false,
    maxPerPerson: toPositiveInt_(settings['1인당 최대 수량'], 3),
    showRemaining: settings['남은 수량 보여주기'] !== false,
    dates: dates,
    cakes: state.cakes.map(function (c) { return { name: c.name, price: c.price, desc: c.desc }; }),
    questions: questions,
  };
}

// 날짜마다 케이크별 하루 수량, 예약된 수량, 남은 수량을 한 번에 계산한다.
function readState_(ss) {
  const tz = ss.getSpreadsheetTimeZone();
  const cakes = readCakes_(ss);
  const reserved = countReserved_(ss, tz);

  const days = [];
  const sheet = ss.getSheetByName(SHEETS.dates);
  if (sheet && sheet.getLastRow() >= 2) {
    const width = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
    const seen = {};
    readRows_(sheet, width).forEach(function (row) {
      const key = toDateKey_(row[0], tz);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(key) || seen[key]) return;
      seen[key] = true;
      const taken = reserved[key] || {};
      days.push({
        date: key,
        closedByAdmin: row[1] === true,
        cakes: cakes.map(function (cake) {
          const col = headers.indexOf(cake.name);
          const cell = col >= DATE_FIXED_HEADERS.length ? row[col] : '';
          const limit = cell === '' ? cake.defaultQty : toPositiveInt_(cell, cake.defaultQty);
          const count = taken[cake.name] || 0;
          return { name: cake.name, limit: limit, reserved: count, remaining: Math.max(0, limit - count) };
        }),
      });
    });
    days.sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  }

  return { settings: readSettings_(ss), cakes: cakes, days: days };
}

function readCakes_(ss) {
  const cakes = [];
  readRows_(ss.getSheetByName(SHEETS.cakes), 5).forEach(function (row) {
    const name = String(row[0]).trim();
    if (!name || row[3] !== true) return;
    if (RES_HEADERS.indexOf(name) !== -1 || DATE_FIXED_HEADERS.indexOf(name) !== -1) return;
    if (cakes.some(function (c) { return c.name === name; })) return;
    cakes.push({
      name: name,
      price: Number(row[1]) || 0,
      desc: String(row[2]).trim(),
      defaultQty: toPositiveInt_(row[4], 0),
    });
  });
  return cakes;
}

function readSettings_(ss) {
  const map = {};
  readRows_(ss.getSheetByName(SHEETS.settings), 2).forEach(function (row) {
    const key = String(row[0]).trim();
    if (key) map[key] = row[1];
  });
  return map;
}

// 예약 탭에서 케이크 이름으로 된 열의 숫자를 날짜별로 더한다.
function countReserved_(ss, tz) {
  const counts = {};
  const sheet = ss.getSheetByName(SHEETS.reservations);
  if (!sheet || sheet.getLastRow() < 2) return counts;
  const width = sheet.getLastColumn();
  const headers = readHeaders_(sheet, width);
  readRows_(sheet, width).forEach(function (row) {
    if (String(row[RES_COL.status]).trim() === STATUS_CANCELLED) return;
    const key = toDateKey_(row[RES_COL.date], tz);
    if (!key) return;
    const byCake = counts[key] || (counts[key] = {});
    for (let c = RES_HEADERS.length; c < width; c++) {
      const n = typeof row[c] === 'number' ? row[c] : 0;
      if (n > 0) byCake[headers[c]] = (byCake[headers[c]] || 0) + n;
    }
  });
  return counts;
}

function countByPhone_(phoneDigits) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEETS.reservations);
  let total = 0;
  readRows_(sheet, RES_HEADERS.length).forEach(function (row) {
    if (String(row[RES_COL.status]).trim() === STATUS_CANCELLED) return;
    if (String(row[RES_COL.phone]).replace(/[^0-9]/g, '') !== phoneDigits) return;
    total += Number(row[RES_COL.qty]) || 0;
  });
  return total;
}

function readHeaders_(sheet, width) {
  return sheet.getRange(1, 1, 1, width).getValues()[0].map(function (h) {
    return String(h).replace(LOCK_LABEL.trim(), '').trim();
  });
}

function ensureAnswerColumns_(sheet, labels) {
  const headers = readHeaders_(sheet, Math.max(sheet.getLastColumn(), RES_HEADERS.length));
  labels.forEach(function (label) {
    if (headers.indexOf(label) === -1) {
      headers.push(label);
      sheet.getRange(1, headers.length).setValue(label).setFontWeight('bold').setBackground(HEADER_BG).setFontColor(LOCK_COLOR);
    }
  });
  return headers;
}

function readRows_(sheet, width) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues();
}

function toDateKey_(value, tz) {
  if (value instanceof Date) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  return String(value).trim();
}

function toPositiveInt_(value, fallback) {
  const n = Math.floor(Number(value));
  return n >= 0 && value !== '' && !isNaN(n) ? n : fallback;
}

function clean_(value) {
  return String(value == null ? '' : value).trim().slice(0, MAX_TEXT);
}

// 시트가 수식으로 해석하지 못하게 한다.
function safeCell_(value) {
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

function formatPhone_(digits) {
  if (digits.length === 11) return digits.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3');
  if (digits.length === 10) return digits.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3');
  return digits;
}

function renameSetting_(sheet, from, to) {
  const keys = readRows_(sheet, 1);
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === from) sheet.getRange(i + 2, 1).setValue(to);
  }
}

function deleteSetting_(sheet, key) {
  const keys = readRows_(sheet, 1);
  for (let i = keys.length - 1; i >= 0; i--) {
    if (String(keys[i][0]).trim() === key) sheet.deleteRow(i + 2);
  }
}

function fail_(message, config) {
  return { ok: false, error: message, config: config };
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function styleHeader_(sheet, width) {
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground(HEADER_BG);
  sheet.setFrozenRows(1);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

const SHEET_NAMES = [
  'Settings',
  'Teachers',
  'Students',
  'Classes',
  'ClassStudents',
  'Lessons',
  'LessonItems',
  'Vocabulary',
  'Grammar',
  'Homework',
  'OfflineAttendance',
  'Progress',
  'Checkins',
  'Scores',
  'DailyReports'
];

const TIMEZONE = 'Asia/Ho_Chi_Minh';

function doGet(e) {
  return json({
    ok: true,
    message: 'English Class Quest API running',
    time: nowText()
  });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = req.action;

    if (action === 'getAll') {
      return json({ ok: true, data: getAll(req.sheets || SHEET_NAMES) });
    }

    if (action === 'login') {
      return json({ ok: true, user: login(req.username, req.password, req.role) });
    }

    if (action === 'upsertRow') {
      return json({ ok: true, row: upsertRow(req.sheet, req.key, req.row) });
    }

    if (action === 'deleteRow') {
      return json({ ok: true, deleted: deleteRow(req.sheet, req.key, req.value) });
    }

    if (action === 'checkinToday') {
      return json(checkinToday(req));
    }

    return json({ ok: false, message: 'Unknown action: ' + action });
  } catch (err) {
    return json({
      ok: false,
      message: String(err && err.message ? err.message : err)
    });
  }
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sh(name) {
  const sheet = ss().getSheetByName(name);
  if (!sheet) throw new Error('Không tìm thấy sheet: ' + name);
  return sheet;
}

function todayText() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
}

function nowText() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
}

function idTime() {
  return Utilities.formatDate(new Date(), TIMEZONE, 'yyyyMMddHHmmss');
}

function normalizeDateValue(value, header) {
  if (value === null || value === undefined || value === '') return '';

  const h = String(header || '').toLowerCase();

  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    if (
      h.includes('created_at') ||
      h.includes('completed_at') ||
      h.includes('sent_at') ||
      h.includes('updated_at')
    ) {
      return Utilities.formatDate(value, TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    }
    return Utilities.formatDate(value, TIMEZONE, 'yyyy-MM-dd');
  }

  const s = String(value).trim();

  if (/^\d{4}-\d{2}-\d{2}T/.test(s) && !h.includes('_at')) {
    return s.slice(0, 10);
  }

  return s;
}

function getRows(sheetName) {
  const sheet = sh(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length < 1) return [];

  const headers = values[0].map(h => String(h).trim());

  return values
    .slice(1)
    .filter(row => row.some(v => v !== '' && v !== null))
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => {
        obj[h] = normalizeDateValue(row[i], h);
      });
      return obj;
    });
}

function getAll(names) {
  const out = {};
  (names || SHEET_NAMES).forEach(name => {
    try {
      out[name] = getRows(name);
    } catch (err) {
      out[name] = [];
    }
  });
  return out;
}

function normalizeRole(role) {
  if (role === 'teacher') return ['teacher', 'assistant', 'admin'];
  return [role];
}

function login(username, password, role) {
  username = String(username || '').trim();
  password = String(password || '').trim();
  role = String(role || '').trim();

  if (!username || !password) {
    throw new Error('Thiếu tài khoản hoặc mật khẩu.');
  }

  if (role === 'student') {
    const student = getRows('Students').find(x =>
      String(x.username) === username &&
      String(x.password) === password &&
      String(x.status || 'active') === 'active'
    );

    if (!student) {
      throw new Error('Sai tài khoản/mật khẩu học sinh hoặc chọn sai vai trò.');
    }

    return {
      id: student.student_id,
      username: student.username,
      full_name: student.full_name,
      role: 'student',
      avatar: student.avatar || ''
    };
  }

  const teacher = getRows('Teachers').find(x =>
    String(x.username) === username &&
    String(x.password) === password &&
    String(x.status || 'active') === 'active'
  );

  if (!teacher) {
    throw new Error('Sai tài khoản/mật khẩu giáo viên hoặc chọn sai vai trò.');
  }

  const teacherType = String(teacher.teacher_type || teacher.role || 'teacher');

  if (role && role !== 'teacher') {
    const allow = normalizeRole(role);
    if (!allow.includes(teacherType)) {
      throw new Error('Tài khoản không thuộc vai trò này.');
    }
  }

  return {
    id: teacher.teacher_id,
    username: teacher.username,
    full_name: teacher.full_name,
    role: teacherType,
    avatar: teacher.avatar || ''
  };
}

function upsertRow(sheetName, key, row) {
  if (!sheetName || !key || !row) {
    throw new Error('Thiếu sheet/key/row.');
  }

  const sheet = sh(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length < 1) {
    throw new Error('Sheet chưa có dòng tiêu đề: ' + sheetName);
  }

  const headers = values[0].map(h => String(h).trim());
  const keyIndex = headers.indexOf(key);

  if (keyIndex < 0) {
    throw new Error('Không có cột key "' + key + '" trong sheet ' + sheetName);
  }

  const rowObj = {};
  headers.forEach(h => {
    rowObj[h] = row[h] !== undefined && row[h] !== null ? row[h] : '';
  });

  const keyVal = String(rowObj[key] || '').trim();
  if (!keyVal) throw new Error('Thiếu giá trị key: ' + key);

  let targetRow = -1;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][keyIndex]) === keyVal) {
      targetRow = i + 1;
      break;
    }
  }

  const arr = headers.map(h => rowObj[h]);

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, headers.length).setValues([arr]);
  } else {
    sheet.appendRow(arr);
  }

  return rowObj;
}

function deleteRow(sheetName, key, value) {
  const sheet = sh(sheetName);
  const values = sheet.getDataRange().getValues();

  if (values.length < 1) return false;

  const headers = values[0].map(h => String(h).trim());
  const idx = headers.indexOf(key);

  if (idx < 0) throw new Error('Không có cột "' + key + '" trong sheet ' + sheetName);

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][idx]) === String(value)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }

  return false;
}

function getStudentActiveClass(student_id) {
  const rows = getRows('ClassStudents');
  const found = rows.find(x =>
    String(x.student_id) === String(student_id) &&
    String(x.status || 'active') === 'active'
  );
  return found ? String(found.class_id || '') : '';
}

function getCurrentLessonId(class_id) {
  const lessons = getRows('Lessons')
    .filter(x => String(x.class_id) === String(class_id))
    .sort((a, b) => String(a.lesson_date || '').localeCompare(String(b.lesson_date || '')));

  if (!lessons.length) return '';

  const today = todayText();
  const past = lessons.filter(x => String(x.lesson_date || '') <= today);
  if (past.length) return String(past[past.length - 1].lesson_id || '');

  return String(lessons[0].lesson_id || '');
}

function checkinToday(req) {
  const student_id = String(req.student_id || '').trim();
  if (!student_id) throw new Error('Thiếu student_id khi check-in.');

  const date = todayText();
  const class_id = String(req.class_id || getStudentActiveClass(student_id) || '').trim();
  const lesson_id = String(req.lesson_id || getCurrentLessonId(class_id) || '').trim();

  const checkins = getRows('Checkins');
  const existing = checkins.find(x =>
    String(x.date).slice(0, 10) === date &&
    String(x.student_id) === student_id
  );

  if (existing) {
    return {
      ok: true,
      already: true,
      message: 'Đã check-in hôm nay',
      row: existing,
      data: getAll(SHEET_NAMES)
    };
  }

  const stamp = idTime();

  const checkinRow = {
    checkin_id: 'CK' + stamp + Math.floor(Math.random() * 1000),
    date: date,
    student_id: student_id,
    class_id: class_id,
    lesson_id: lesson_id,
    checkin_type: 'online_review',
    score: 5,
    created_at: nowText()
  };

  upsertRow('Checkins', 'checkin_id', checkinRow);

  const scoreRow = {
    score_id: 'SC' + stamp + Math.floor(Math.random() * 1000),
    date: date,
    student_id: student_id,
    class_id: class_id,
    lesson_id: lesson_id,
    score_type: 'checkin',
    score: 5,
    description: 'Check-in ôn bài'
  };

  upsertRow('Scores', 'score_id', scoreRow);

  SpreadsheetApp.flush();

  return {
    ok: true,
    already: false,
    message: 'Check-in thành công',
    row: checkinRow,
    score: scoreRow,
    data: getAll(SHEET_NAMES)
  };
}

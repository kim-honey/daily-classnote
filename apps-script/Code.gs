/** @OnlyCurrentDoc */
// ↑ 이 줄이 있으면 권한이 "이 시트 하나"로만 좁혀진다. 지우지 말 것.

/**
 * 하루 기록장 - Apps Script 버전
 * 2단계: 로그인 (처음 학급 설정, 교사·학생 로그인, 학생 명단 표, 첫 로그인 때 이름·비밀번호 정하기)
 * 3단계: 시간표(기본·날짜별 변경)와 학급 알림, 학생 첫 화면
 *
 * 이 스크립트는 구글 시트에 붙어 있는(시트 메뉴 > 확장 프로그램 > Apps Script) 스크립트다.
 * 데이터는 모두 이 시트의 탭에 저장된다. 시트 파일은 절대 학생에게 공유하지 않는다.
 *
 * [보안 규칙]
 * - 화면(학생 브라우저)은 이름이 _ 로 끝나지 않는 함수를 모두 부를 수 있다.
 *   그래서 공개 함수는 맨 앞에서 반드시 로그인(토큰)과 역할을 확인한다.
 * - 이름이 _ 로 끝나는 함수는 화면에서 부를 수 없는 내부용 함수다.
 */

var APP_NAME = '하루 기록장';
// 탭 아이콘(파비콘). 공개 GitHub 저장소의 그림 주소 (.png로 끝나야 함)
var FAVICON_URL = 'https://raw.githubusercontent.com/kim-honey/daily-classnote/main/assets/favicon-192.png';
var TZ = 'Asia/Seoul';
var SESSION_SECONDS = 6 * 60 * 60; // 로그인 유지 시간: 6시간 (구글 캐시 최대값)
var MAX_FAILS = 5;                  // 비밀번호를 이만큼 틀리면
var LOCK_SECONDS = 5 * 60;          // 5분 동안 로그인 잠금
var HASH_ROUNDS = 200;              // 비밀번호 암호화 반복 횟수
var INITIAL_PASSWORD = '1234';      // 학생 처음 비밀번호 (초기화할 때도 이것)

/** 탭 이름과 첫 줄(머리글). PRD 7장 + 16장 보완 기준. */
var SHEETS = {
  classes:           ['class_code', 'class_name', 'semester', 'created_at'],
  // nickname = 학생이 첫 로그인 때 정한 이름(실명 또는 별명). real_name = 교사가 넣은 실명, 교사만 봄
  users:             ['user_id', 'role', 'class_code', 'number', 'nickname',
                      'password_hash', 'salt', 'must_change_password', 'created_at', 'updated_at',
                      'real_name'],
  timetable_default: ['class_code', 'weekday', 'period', 'subject'],
  timetable_override:['class_code', 'date', 'period', 'subject'],
  notices:           ['notice_id', 'class_code', 'date', 'content', 'created_at'],
  // kind: morning(아침 안내) / reflection(하루 끝 안내) / activity(아침활동 지정). date 빈칸 = 기본값
  prompt_settings:   ['class_code', 'kind', 'date', 'text'],
  morning_records:   ['record_id', 'student_id', 'date', 'activity', 'activity_note',
                      'goal', 'mood', 'created_at', 'updated_at'],
  period_records:    ['record_id', 'student_id', 'date', 'period', 'subject',
                      'learned', 'understanding', 'created_at', 'updated_at'],
  reflections:       ['record_id', 'student_id', 'date', 'content', 'created_at', 'updated_at'],
  record_revisions:  ['revision_id', 'target_type', 'target_id', 'field',
                      'old_value', 'new_value', 'edited_by', 'edited_at'],
  teacher_notes:     ['note_id', 'teacher_id', 'student_id', 'date', 'content', 'created_at', 'updated_at'],
  attendance:        ['student_id', 'date', 'status', 'memo', 'updated_at']
};

/** 기본 안내 문구 (PRD 5-3, 16장) */
var DEFAULT_PROMPTS = [
  ['', 'morning',    '', '오늘의 목표를 한 줄로 적어 볼까요?'],
  ['', 'reflection', '', '오늘 하루를 돌아보며 쓰고 싶은 말을 자유롭게 적어 보세요.'],
  ['', 'activity',   '', '독서']
];


/* =====================================================================
 * 1. 웹앱 입구
 * ===================================================================== */

/** 웹앱 주소로 들어오면 화면을 보여 준다. */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_NAME)
    .setFaviconUrl(FAVICON_URL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Vercel 앞문 페이지 안에 이 앱을 넣을 수 있게 허락 (구글은 "모든 사이트 허락"만 제공)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * [선생님이 편집기에서 실행] 필요한 탭을 모두 만들고 머리글을 넣는다.
 * 코드가 바뀌어 새 칸(열)이 생기면, 다시 실행해서 빠진 칸을 오른쪽 끝에 추가한다.
 * 이미 있는 탭·데이터는 지우지 않으므로 여러 번 실행해도 안전하다.
 */
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var created = [];
  var added = [];

  Object.keys(SHEETS).forEach(function (name) {
    var headers = SHEETS[name];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      created.push(name);
    }
    var lastCol = sheet.getLastColumn();
    var current = lastCol ? sheet.getRange(1, 1, 1, lastCol).getValues()[0] : [];
    // 머리글은 앞에서부터 같은 순서여야 한다. 빠진 뒤쪽 칸만 추가한다.
    for (var c = 0; c < headers.length; c++) {
      if (current[c] && current[c] !== headers[c]) {
        throw new Error(name + ' 탭의 ' + (c + 1) + '번째 칸 이름이 "' + headers[c] + '"이어야 하는데 "' + current[c] + '"예요.');
      }
    }
    if (current.length < headers.length) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, sheet.getMaxRows(), headers.length).setNumberFormat('@');
      if (current.length) added.push(name + '(' + headers.slice(current.length).join(', ') + ')');
    }
  });

  var prompts = ss.getSheetByName('prompt_settings');
  if (prompts.getLastRow() === 1) {
    prompts.getRange(2, 1, DEFAULT_PROMPTS.length, 4).setValues(DEFAULT_PROMPTS);
  }

  ['시트1', 'Sheet1'].forEach(function (name) {
    var s = ss.getSheetByName(name);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  Logger.log(created.length ? '새로 만든 탭: ' + created.join(', ') : '모든 탭이 이미 있습니다.');
  if (added.length) Logger.log('새로 추가한 칸: ' + added.join(' / '));
  Logger.log('준비 완료!');
}

/** 탭과 머리글(칸)이 코드와 맞는지 확인. 빠진 게 있으면 그 이름 목록을 돌려준다. */
function missingSheets_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return Object.keys(SHEETS).filter(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) return true;
    return sheet.getLastColumn() < SHEETS[name].length;
  });
}


/* =====================================================================
 * 2. 화면에서 부르는 함수 - 로그인 전
 * ===================================================================== */

/** 첫 화면이 열릴 때: 시트 준비 여부, 처음 설정이 필요한지 알려 준다. */
function getAppState() {
  var missing = missingSheets_();
  return {
    appName: APP_NAME,
    sheetsReady: missing.length === 0,
    needsSetup: missing.length === 0 && !findTeacher_()
  };
}

/**
 * 처음 한 번: 학급과 선생님 계정을 만든다.
 * 선생님 계정이 이미 있으면 거절한다 (다른 사람이 나중에 다시 부를 수 없음).
 */
function setupClass(form) {
  return withLock_(function () {
    if (findTeacher_()) throw new Error('이미 학급 설정이 끝났어요. 로그인해 주세요.');

    var className = clean_(form.className);
    var classCode = clean_(form.classCode).toLowerCase();
    var semester  = clean_(form.semester);
    var teacherId = clean_(form.teacherId).toLowerCase();
    var password  = String(form.password || '');

    if (!className) throw new Error('학급 이름을 적어 주세요.');
    if (!/^[a-z0-9]{3,12}$/.test(classCode)) throw new Error('학급 코드는 영어 소문자·숫자 3~12자로 적어 주세요.');
    if (!semester) throw new Error('학기를 적어 주세요.');
    if (!/^[a-z0-9_]{3,20}$/.test(teacherId)) throw new Error('선생님 아이디는 영어 소문자·숫자 3~20자로 적어 주세요.');
    if (password.length < 8) throw new Error('선생님 비밀번호는 8자 이상으로 정해 주세요.');

    var now = now_();
    appendRow_('classes', { class_code: classCode, class_name: className, semester: semester, created_at: now });

    var salt = newSalt_();
    var teacher = {
      user_id: teacherId, role: 'teacher', class_code: classCode, number: '', nickname: '선생님',
      password_hash: hash_(password, salt), salt: salt, must_change_password: 'N',
      created_at: now, updated_at: now
    };
    appendRow_('users', teacher);

    // 학급 코드를 안내 문구 기본값에도 채워 둔다
    fillPromptClassCode_(classCode);

    return startSession_(teacher);
  });
}

/**
 * 로그인.
 * 학생: { type:'student', classCode, number, password }
 * 교사: { type:'teacher', teacherId, password }
 */
function login(form) {
  var type = form.type === 'teacher' ? 'teacher' : 'student';
  var password = String(form.password || '');
  var user, lockKey;

  if (type === 'student') {
    var classCode = clean_(form.classCode).toLowerCase();
    var number = toNumber_(form.number);
    if (!classCode || !number) throw new Error('학급 코드와 번호를 적어 주세요.');
    lockKey = 'fail_s_' + classCode + '_' + number;
    user = findUser_(function (u) {
      return u.role === 'student' && u.class_code === classCode && Number(u.number) === number;
    });
  } else {
    var teacherId = clean_(form.teacherId).toLowerCase();
    if (!teacherId) throw new Error('아이디를 적어 주세요.');
    lockKey = 'fail_t_' + teacherId;
    user = findUser_(function (u) { return u.role === 'teacher' && u.user_id === teacherId; });
  }

  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get(lockKey) || 0);
  if (fails >= MAX_FAILS) {
    throw new Error('비밀번호를 여러 번 틀렸어요. 5분 뒤에 다시 해 보세요.');
  }

  if (!user || hash_(password, user.salt) !== user.password_hash) {
    cache.put(lockKey, String(fails + 1), LOCK_SECONDS);
    var left = MAX_FAILS - fails - 1;
    throw new Error(type === 'student'
      ? '학급 코드, 번호, 비밀번호를 다시 확인해 주세요.' + (left > 0 ? ' (남은 기회 ' + left + '번)' : '')
      : '아이디나 비밀번호가 맞지 않아요.' + (left > 0 ? ' (남은 기회 ' + left + '번)' : ''));
  }

  cache.remove(lockKey);
  return startSession_(user);
}


/* =====================================================================
 * 3. 화면에서 부르는 함수 - 로그인 후 (모두 token 확인)
 * ===================================================================== */

/** 새로고침했을 때 로그인 상태 이어 가기 */
function getMe(token) {
  var me = requireUser_(token, null, true);
  return publicUser_(me);
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

/**
 * 학생 첫 로그인 마무리: 친구들에게 보일 이름(실명 또는 별명)과 새 비밀번호를 정한다.
 * 비밀번호를 초기화한 뒤 다시 들어올 때도 이 화면을 거친다 (이름은 그대로 두거나 바꿀 수 있음).
 */
function finishFirstLogin(token, nickname, newPassword) {
  var me = requireUser_(token, 'student', true);
  if (me.must_change_password !== 'Y') throw new Error('이미 처음 설정을 마쳤어요.');
  nickname = clean_(nickname);
  if (!nickname) throw new Error('친구들에게 보일 이름을 적어 주세요.');
  if (nickname.length > 10) throw new Error('이름은 10자까지 쓸 수 있어요.');
  checkNewPassword_(me, newPassword);

  return withLock_(function () {
    var salt = newSalt_();
    updateRow_('users', me._row, {
      nickname: nickname, password_hash: hash_(String(newPassword), salt), salt: salt,
      must_change_password: 'N', updated_at: now_()
    });
    me.nickname = nickname;
    me.must_change_password = 'N';
    return publicUser_(me);
  });
}

/** 비밀번호 바꾸기 (지금 비밀번호 확인 필요). 나중에 '내 정보' 화면에서 쓴다. */
function changePassword(token, currentPassword, newPassword) {
  var me = requireUser_(token, null);
  if (hash_(String(currentPassword || ''), me.salt) !== me.password_hash) {
    throw new Error('지금 비밀번호가 맞지 않아요.');
  }
  checkNewPassword_(me, newPassword);

  return withLock_(function () {
    var salt = newSalt_();
    updateRow_('users', me._row, {
      password_hash: hash_(String(newPassword), salt), salt: salt, updated_at: now_()
    });
    return publicUser_(me);
  });
}


/* ----- 교사 전용 ----- */

/** 우리 반 학생 목록 (실명은 교사에게만 보냄) */
function listStudents(token) {
  var teacher = requireUser_(token, 'teacher');
  return readAll_('users')
    .filter(function (u) { return u.role === 'student' && u.class_code === teacher.class_code; })
    .sort(function (a, b) { return Number(a.number) - Number(b.number); })
    .map(function (u) {
      return {
        number: Number(u.number), realName: u.real_name, nickname: u.nickname,
        firstLogin: u.must_change_password === 'Y'
      };
    });
}

/**
 * 학생 명단 저장: [{number, realName}, ...]
 * - 없는 번호는 새 계정을 만든다 (처음 비밀번호 1234, 첫 로그인 때 바꿈)
 * - 있는 번호는 실명만 고친다 (비밀번호·학생이 정한 이름은 그대로)
 */
function saveRoster(token, list) {
  var teacher = requireUser_(token, 'teacher');
  if (!list || !list.length) throw new Error('붙여 넣은 명단이 없어요.');
  if (list.length > 50) throw new Error('한 번에 50명까지 넣을 수 있어요.');

  var seen = {};
  var clean = list.map(function (item) {
    var n = toNumber_(item.number);
    if (!n || n > 50) throw new Error('번호는 1~50 사이여야 해요: ' + item.number);
    if (seen[n]) throw new Error(n + '번이 두 번 들어 있어요.');
    seen[n] = true;
    var name = clean_(item.realName);
    if (name.length > 20) throw new Error(n + '번 이름이 너무 길어요.');
    return { number: n, realName: name };
  });

  return withLock_(function () {
    var byNumber = {};
    readAll_('users').forEach(function (u) {
      if (u.role === 'student' && u.class_code === teacher.class_code) byNumber[Number(u.number)] = u;
    });

    var now = now_();
    var rows = [];
    var updated = 0;
    clean.forEach(function (item) {
      var u = byNumber[item.number];
      if (u) {
        if (item.realName && item.realName !== u.real_name) {
          updateRow_('users', u._row, { real_name: item.realName, updated_at: now });
          updated++;
        }
        return;
      }
      var salt = newSalt_();
      rows.push({
        user_id: teacher.class_code + '-' + item.number, role: 'student', class_code: teacher.class_code,
        number: item.number, nickname: '', real_name: item.realName,
        password_hash: hash_(INITIAL_PASSWORD, salt), salt: salt,
        must_change_password: 'Y', created_at: now, updated_at: now
      });
    });
    appendRows_('users', rows);
    return { created: rows.length, updated: updated, initialPassword: INITIAL_PASSWORD };
  });
}

/** 학생 비밀번호 초기화: 처음 비밀번호(1234)로 되돌리고, 다음 로그인 때 다시 정하게 한다. */
function resetStudentPassword(token, number) {
  var teacher = requireUser_(token, 'teacher');
  number = toNumber_(number);

  return withLock_(function () {
    var student = findUser_(function (u) {
      return u.role === 'student' && u.class_code === teacher.class_code && Number(u.number) === number;
    });
    if (!student) throw new Error(number + '번 학생이 없어요.');

    var salt = newSalt_();
    updateRow_('users', student._row, {
      password_hash: hash_(INITIAL_PASSWORD, salt), salt: salt, must_change_password: 'Y', updated_at: now_()
    });
    CacheService.getScriptCache().remove('fail_s_' + teacher.class_code + '_' + number);
    return { number: number, password: INITIAL_PASSWORD };
  });
}


/* ----- 3단계: 시간표·알림 ----- */

var WEEKDAY_NAMES = ['일', '월', '화', '수', '목', '금', '토'];
var PERIODS = 6;

/**
 * 오늘 화면 (학생 첫 화면): 오늘 날짜, 오늘 시간표, 학급 알림
 * 선생님도 불러서 '학생 화면 미리 보기'에 쓸 수 있다.
 */
function getHome(token, date) {
  var me = requireUser_(token, null);
  var today = today_();
  var d = recordDate_(date, today);
  var isStudent = me.role === 'student';
  var day = dayTimetable_(me.class_code, d);
  var revs = isStudent ? revisionCounts_(me.user_id) : {};
  var records = isStudent ? periodRecordsOf_(me.user_id, d, revs) : {};
  // 시간표가 나중에 바뀌어 과목이 비어도, 그날 쓴 기록이 있으면 그 과목으로 보여 준다
  var periods = day.periods.map(function (p) {
    var r = records[p.period];
    return { period: p.period, subject: p.subject || (r ? r.subject : '') };
  });
  var from = addDays_(today, -6);
  var notices = d !== today ? [] : readAll_('notices')
    .filter(function (n) { return n.class_code === me.class_code && n.date <= today && n.date >= from; })
    .sort(function (a, b) { return (b.date + b.created_at).localeCompare(a.date + a.created_at); })
    .map(function (n) { return { date: n.date, content: n.content, isToday: n.date === today }; });
  var morning = isStudent ? morningOf_(me.user_id, d, revs) : null;
  return {
    date: d,
    today: today,
    isToday: d === today,
    weekdayName: WEEKDAY_NAMES[weekdayOf_(d)],
    periods: periods,
    isOverride: day.isOverride,
    notices: notices,
    records: records,
    attendance: isStudent ? attendanceOf_(me.user_id, d).status : '',
    morning: {
      // 지난 날은 저장할 때 남긴 그날 활동을 우선 보여 준다
      activity: morning && morning.activity ? morning.activity : promptFor_(me.class_code, 'activity', d),
      prompt: promptFor_(me.class_code, 'morning', d),
      record: morning
    },
    reflection: {
      prompt: promptFor_(me.class_code, 'reflection', d),
      record: isStudent ? reflectionOf_(me.user_id, d, revs) : null
    }
  };
}

/* ===================== 4단계: 교시 기록 ===================== */

/** 이해도 이모지 3단계 (PRD R-4) */
var UNDERSTANDING = ['😀', '😐', '😵'];
var LEARNED_MAX = 100; // 배운 것 한 줄 최대 글자 수

/**
 * [학생] 교시 기록 저장 (오늘만). 배운 것 한 줄과 이해도 둘 다 필수.
 * 이미 있으면 고치고, 바뀐 칸은 record_revisions에 이력으로 남긴다 (PRD H-2).
 */
function savePeriodRecord(token, period, learned, understanding, date) {
  var me = requireUser_(token, 'student');
  var d = recordDate_(date, today_());
  var p = toNumber_(period);
  if (p < 1 || p > PERIODS) throw new Error('교시를 다시 골라 주세요.');
  learned = safeText_(clean_(learned).replace(/\s+/g, ' '));
  if (!learned) throw new Error('배운 것을 한 줄 적어 주세요.');
  if (learned.length > LEARNED_MAX) throw new Error('한 줄은 ' + LEARNED_MAX + '자까지 쓸 수 있어요.');
  understanding = clean_(understanding);
  if (UNDERSTANDING.indexOf(understanding) < 0) throw new Error('이해도 이모지를 골라 주세요.');

  return withLock_(function () {
    var match = function (r) { return r.student_id === me.user_id && r.date === d && Number(r.period) === p; };
    var old = readAll_('period_records').filter(match)[0];
    var subject = old ? old.subject : dayTimetable_(me.class_code, d).periods[p - 1].subject;
    if (!subject) throw new Error((d === today_() ? '오늘 ' : '그날 ') + p + '교시는 수업이 없어요.');
    var res = upsertRecord_('period_records', 'period', me, match,
      { learned: learned, understanding: understanding },
      { date: d, period: p, subject: subject });
    return {
      saved: true, isNew: res.isNew, changed: res.changed,
      record: { learned: learned, understanding: understanding, subject: subject, revCount: res.revCount }
    };
  });
}

/* ===================== 5단계: 아침 기록 · 하루 끝 성찰 ===================== */

/** 기분 이모지 7개 (PRD 16장) */
var MOODS = ['😄', '🙂', '😐', '😢', '😠', '😴', '😟'];
var MORNING_MAX = 200;      // 하루를 시작하며 최대 글자 수
var REFLECTION_MAX = 1000;  // 하루를 마치며 최대 글자 수
var PROMPT_MAX = 100;       // 안내 문구 최대 글자 수
var ACTIVITY_MAX = 20;      // 아침활동 이름 최대 글자 수
var PROMPT_KINDS = ['activity', 'morning', 'reflection'];

/**
 * [학생] 아침 기록 저장 (오늘만). 기분 이모지는 필수, 하루를 시작하며(goal 칸)는 선택.
 * 아침활동은 학생이 쓰지 않고, 저장할 때 그날 선생님이 정한 활동을 함께 적어 둔다.
 */
function saveMorning(token, mood, text, date) {
  var me = requireUser_(token, 'student');
  var d = recordDate_(date, today_());
  mood = clean_(mood);
  if (MOODS.indexOf(mood) < 0) throw new Error('기분 이모지를 골라 주세요.');
  text = safeText_(clean_(text));
  if (text.length > MORNING_MAX) throw new Error('하루를 시작하며는 ' + MORNING_MAX + '자까지 쓸 수 있어요.');
  var activity = promptFor_(me.class_code, 'activity', d);
  return withLock_(function () {
    var res = upsertRecord_('morning_records', 'morning', me,
      function (r) { return r.student_id === me.user_id && r.date === d; },
      { mood: mood, goal: text }, { date: d, activity: activity, activity_note: '' });
    return { saved: true, record: { mood: mood, goal: text, activity: res.record.activity, revCount: res.revCount } };
  });
}

/** [학생] 하루 끝 성찰 저장 (오늘만). 내용 필수 */
function saveReflection(token, content, date) {
  var me = requireUser_(token, 'student');
  var d = recordDate_(date, today_());
  content = safeText_(clean_(content).replace(/\r/g, ''));
  if (!content) throw new Error('하루를 마치며 하고 싶은 말을 적어 주세요.');
  if (content.length > REFLECTION_MAX) throw new Error(REFLECTION_MAX + '자까지 쓸 수 있어요.');
  return withLock_(function () {
    var res = upsertRecord_('reflections', 'reflection', me,
      function (r) { return r.student_id === me.user_id && r.date === d; },
      { content: content }, { date: d });
    return { saved: true, record: { content: content, revCount: res.revCount } };
  });
}

/**
 * 학생 기록 한 줄을 만들거나 고친다 (match = 같은 기록 찾는 조건).
 * 바뀐 칸(fields)은 record_revisions에 남긴다. extra = 새로 만들 때만 넣는 칸
 */
function upsertRecord_(sheet, targetType, me, match, fields, extra) {
  var now = now_();
  var old = readAll_(sheet).filter(match)[0];
  if (!old) {
    var obj = { record_id: newId_(), student_id: me.user_id, created_at: now, updated_at: now };
    Object.keys(extra).forEach(function (k) { obj[k] = extra[k]; });
    Object.keys(fields).forEach(function (k) { obj[k] = fields[k]; });
    appendRow_(sheet, obj);
    return { record: obj, isNew: true, changed: 0, revCount: 0 };
  }
  var revs = [];
  Object.keys(fields).forEach(function (f) {
    if (old[f] !== String(fields[f])) revs.push({
      revision_id: newId_(), target_type: targetType, target_id: old.record_id, field: f,
      old_value: old[f], new_value: fields[f], edited_by: me.user_id, edited_at: now
    });
  });
  if (revs.length) {
    var changes = { updated_at: now };
    Object.keys(fields).forEach(function (k) { changes[k] = fields[k]; old[k] = fields[k]; });
    updateRow_(sheet, old._row, changes);
    appendRows_('record_revisions', revs);
  }
  var count = readAll_('record_revisions').filter(function (r) { return r.target_id === old.record_id; }).length;
  return { record: old, isNew: false, changed: revs.length, revCount: count };
}

function morningOf_(studentId, date, revs) {
  var r = readAll_('morning_records').filter(function (x) {
    return x.student_id === studentId && x.date === date;
  })[0];
  return r ? { mood: r.mood, goal: r.goal, activity: r.activity, revCount: (revs || {})[r.record_id] || 0 } : null;
}

function reflectionOf_(studentId, date, revs) {
  var r = readAll_('reflections').filter(function (x) {
    return x.student_id === studentId && x.date === date;
  })[0];
  return r ? { content: r.content, revCount: (revs || {})[r.record_id] || 0 } : null;
}

/** 그날 쓸 문구: 날짜별 지정 → 학급 기본값 → 앱 기본값 */
function promptFor_(classCode, kind, date) {
  var rows = readAll_('prompt_settings').filter(function (r) {
    return r.class_code === classCode && r.kind === kind;
  });
  var day = rows.filter(function (r) { return r.date === date && r.text; })[0];
  if (day) return day.text;
  var def = rows.filter(function (r) { return !r.date && r.text; })[0];
  if (def) return def.text;
  var app = DEFAULT_PROMPTS.filter(function (p) { return p[1] === kind; })[0];
  return app ? app[3] : '';
}

/** [교사] 아침활동·안내 문구: 기본값과 오늘 이후 날짜별 지정 목록 */
function getPromptSettings(token) {
  var teacher = requireUser_(token, 'teacher');
  var today = today_();
  var defaults = {};
  PROMPT_KINDS.forEach(function (k) { defaults[k] = promptFor_(teacher.class_code, k, ''); });
  return { defaults: defaults, dates: promptDates_(teacher.class_code, today) };
}

/** [교사] 기본값 저장. settings = {activity, morning, reflection} (빈칸이면 앱 기본값) */
function savePromptDefaults(token, settings) {
  var teacher = requireUser_(token, 'teacher');
  var rows = cleanPrompts_(teacher.class_code, '', settings);
  return withLock_(function () {
    rewriteRows_('prompt_settings', function (r) {
      return r.class_code === teacher.class_code && !r.date;
    }, rows);
    return getPromptSettings(token);
  });
}

/** [교사] 한 날짜의 지정값. 빈칸 = 그날은 기본값대로 */
function getPromptDay(token, date) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  var out = { date: date, weekdayName: WEEKDAY_NAMES[weekdayOf_(date)] };
  PROMPT_KINDS.forEach(function (k) { out[k] = ''; });
  readAll_('prompt_settings').forEach(function (r) {
    if (r.class_code === teacher.class_code && r.date === date && PROMPT_KINDS.indexOf(r.kind) >= 0) out[r.kind] = r.text;
  });
  return out;
}

/** [교사] 한 날짜만 바꾸기. 모두 빈칸이면 그날 지정이 지워진다 */
function savePromptDay(token, date, settings) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  var rows = cleanPrompts_(teacher.class_code, date, settings);
  return withLock_(function () {
    rewriteRows_('prompt_settings', function (r) {
      return r.class_code === teacher.class_code && r.date === date;
    }, rows);
    return { date: date, dates: promptDates_(teacher.class_code, today_()) };
  });
}

function cleanPrompts_(classCode, date, settings) {
  settings = settings || {};
  var rows = [];
  PROMPT_KINDS.forEach(function (k) {
    var text = safeText_(clean_(settings[k]).replace(/\s+/g, ' '));
    var max = k === 'activity' ? ACTIVITY_MAX : PROMPT_MAX;
    if (text.length > max) throw new Error((k === 'activity' ? '아침활동은 ' : '안내 문구는 ') + max + '자까지 쓸 수 있어요.');
    if (text) rows.push({ class_code: classCode, kind: k, date: date, text: text });
  });
  return rows;
}

function promptDates_(classCode, fromDate) {
  var seen = {};
  readAll_('prompt_settings').forEach(function (r) {
    if (r.class_code === classCode && r.date && r.date >= fromDate && r.text) seen[r.date] = true;
  });
  return Object.keys(seen).sort().map(function (d) {
    return { date: d, weekdayName: WEEKDAY_NAMES[weekdayOf_(d)] };
  });
}

/** 한 학생의 하루 교시 기록 → { 교시번호: {learned, understanding, subject} } */
function periodRecordsOf_(studentId, date, revs) {
  var out = {};
  readAll_('period_records').forEach(function (r) {
    if (r.student_id === studentId && r.date === date) {
      out[r.period] = {
        learned: r.learned, understanding: r.understanding, subject: r.subject,
        revCount: (revs || {})[r.record_id] || 0
      };
    }
  });
  return out;
}

/* ===================== 7단계: 선생님 기능 ===================== */

/** 출결 종류. NO_RECORD = 기록을 요구하지 않는 날 (PRD D-3) */
var ATTENDANCE = ['결석', '조퇴', '지각', '교외체험학습'];
var ATTENDANCE_NO_RECORD = ['결석', '교외체험학습'];
var NOTE_MAX = 1000;

function attendanceOf_(studentId, date) {
  var r = readAll_('attendance').filter(function (a) { return a.student_id === studentId && a.date === date; })[0];
  return r ? { status: r.status, memo: r.memo } : { status: '', memo: '' };
}

/** 우리 반 학생 찾기 (번호로) */
function classStudent_(teacher, number) {
  var n = toNumber_(number);
  var u = findUser_(function (x) {
    return x.role === 'student' && x.class_code === teacher.class_code && Number(x.number) === n;
  });
  if (!u) throw new Error('학생을 찾을 수 없어요.');
  return u;
}

/** [교사] 날짜별 반 전체 기록 한눈에 보기 */
function getClassDay(token, date) {
  var teacher = requireUser_(token, 'teacher');
  var d = recordDate_(date, today_());
  var students = readAll_('users')
    .filter(function (u) { return u.role === 'student' && u.class_code === teacher.class_code; })
    .sort(function (a, b) { return Number(a.number) - Number(b.number); });
  var byId = {};
  students.forEach(function (u) {
    byId[u.user_id] = {
      number: Number(u.number), realName: u.real_name, nickname: u.nickname,
      firstLogin: u.must_change_password === 'Y',
      attendance: '', mood: '', hasGoal: false, periods: {}, hasReflection: false
    };
  });
  readAll_('attendance').forEach(function (a) { if (a.date === d && byId[a.student_id]) byId[a.student_id].attendance = a.status; });
  readAll_('morning_records').forEach(function (r) {
    if (r.date === d && byId[r.student_id]) { byId[r.student_id].mood = r.mood; byId[r.student_id].hasGoal = !!r.goal; }
  });
  readAll_('period_records').forEach(function (r) {
    if (r.date === d && byId[r.student_id]) byId[r.student_id].periods[r.period] = r.understanding;
  });
  readAll_('reflections').forEach(function (r) {
    if (r.date === d && byId[r.student_id]) byId[r.student_id].hasReflection = true;
  });
  var day = dayTimetable_(teacher.class_code, d);
  return {
    date: d, today: today_(), weekdayName: WEEKDAY_NAMES[weekdayOf_(d)],
    periods: day.periods,
    students: students.map(function (u) { return byId[u.user_id]; })
  };
}

/** [교사] 한 학생의 하루 기록 자세히 + 관찰 메모 */
function getStudentDay(token, number, date) {
  var teacher = requireUser_(token, 'teacher');
  var d = recordDate_(date, today_());
  var st = classStudent_(teacher, number);
  var revs = revisionCounts_(st.user_id);
  var records = periodRecordsOf_(st.user_id, d, revs);
  var day = dayTimetable_(teacher.class_code, d);
  var periods = day.periods.map(function (p) {
    var r = records[p.period] || null;
    return { period: p.period, subject: p.subject || (r ? r.subject : ''), record: r };
  }).filter(function (p) { return p.subject; });
  var morning = morningOf_(st.user_id, d, revs);
  return {
    date: d, weekdayName: WEEKDAY_NAMES[weekdayOf_(d)],
    student: { number: Number(st.number), realName: st.real_name, nickname: st.nickname },
    attendance: attendanceOf_(st.user_id, d),
    morning: { activity: morning && morning.activity ? morning.activity : promptFor_(teacher.class_code, 'activity', d), record: morning },
    periods: periods,
    reflection: reflectionOf_(st.user_id, d, revs),
    notes: notesOf_(teacher, st)
  };
}

/** [교사] 출결 처리. status 빈칸 = 출석(처리 지움) */
function setAttendance(token, number, date, status, memo) {
  var teacher = requireUser_(token, 'teacher');
  var d = checkDate_(date);
  var st = classStudent_(teacher, number);
  status = clean_(status);
  if (status && ATTENDANCE.indexOf(status) < 0) throw new Error('출결 상태를 다시 골라 주세요.');
  memo = safeText_(clean_(memo));
  if (memo.length > 100) throw new Error('출결 메모는 100자까지 쓸 수 있어요.');
  return withLock_(function () {
    rewriteRows_('attendance', function (a) { return a.student_id === st.user_id && a.date === d; },
      status ? [{ student_id: st.user_id, date: d, status: status, memo: memo, updated_at: now_() }] : []);
    return { status: status, memo: status ? memo : '' };
  });
}

/** [교사] 관찰 메모 쓰기·고치기 (noteId가 있으면 고침). 교사만 볼 수 있다 */
function saveTeacherNote(token, number, date, content, noteId) {
  var teacher = requireUser_(token, 'teacher');
  var st = classStudent_(teacher, number);
  var d = checkDate_(date);
  content = safeText_(clean_(content).replace(/\r/g, ''));
  if (!content) throw new Error('메모 내용을 적어 주세요.');
  if (content.length > NOTE_MAX) throw new Error('메모는 ' + NOTE_MAX + '자까지 쓸 수 있어요.');
  return withLock_(function () {
    var now = now_();
    if (noteId) {
      var old = readAll_('teacher_notes').filter(function (n) {
        return n.note_id === String(noteId) && n.teacher_id === teacher.user_id && n.student_id === st.user_id;
      })[0];
      if (!old) throw new Error('메모를 찾을 수 없어요.');
      updateRow_('teacher_notes', old._row, { content: content, updated_at: now });
    } else {
      appendRow_('teacher_notes', {
        note_id: newId_(), teacher_id: teacher.user_id, student_id: st.user_id,
        date: d, content: content, created_at: now, updated_at: now
      });
    }
    return { notes: notesOf_(teacher, st) };
  });
}

/** [교사] 관찰 메모 지우기 */
function deleteTeacherNote(token, number, noteId) {
  var teacher = requireUser_(token, 'teacher');
  var st = classStudent_(teacher, number);
  return withLock_(function () {
    rewriteRows_('teacher_notes', function (n) {
      return n.note_id === String(noteId) && n.teacher_id === teacher.user_id && n.student_id === st.user_id;
    }, []);
    return { notes: notesOf_(teacher, st) };
  });
}

function notesOf_(teacher, st) {
  return readAll_('teacher_notes')
    .filter(function (n) { return n.teacher_id === teacher.user_id && n.student_id === st.user_id; })
    .sort(function (a, b) { return (b.date + b.created_at).localeCompare(a.date + a.created_at); })
    .map(function (n) { return { id: n.note_id, date: n.date, content: n.content }; });
}

/* ===================== 8단계: 모아 보기 ===================== */

/** 볼 학생: 학생은 자기 자신, 교사는 번호로 고른 우리 반 학생 */
function viewTarget_(token, studentNumber) {
  var me = requireUser_(token, null);
  if (me.role === 'student') return { me: me, st: me };
  return { me: me, st: classStudent_(me, studentNumber) };
}

/** 여러 날 시간표를 한 번에 읽는 도구 (시트를 날마다 다시 읽지 않게) */
function timetableReader_(classCode) {
  var defaults = {}, overrides = {};
  readAll_('timetable_default').forEach(function (r) {
    if (r.class_code !== classCode) return;
    (defaults[r.weekday] = defaults[r.weekday] || {})[r.period] = r.subject;
  });
  readAll_('timetable_override').forEach(function (r) {
    if (r.class_code !== classCode) return;
    (overrides[r.date] = overrides[r.date] || {})[r.period] = r.subject;
  });
  return function (date) {
    var src = overrides[date] || defaults[String(weekdayOf_(date))] || {};
    var out = [];
    for (var p = 1; p <= PERIODS; p++) out.push({ period: p, subject: src[p] || src[String(p)] || '' });
    return out;
  };
}

/** 기간 안의 한 학생 기록을 날짜별로 모은다 */
function recordsByDate_(studentId, from, to) {
  var by = {};
  function day(d) { return by[d] = by[d] || { periods: {}, morning: null, reflection: null, attendance: '' }; }
  function inRange(r) { return r.student_id === studentId && r.date >= from && r.date <= to; }
  readAll_('period_records').forEach(function (r) {
    if (inRange(r)) day(r.date).periods[r.period] = { subject: r.subject, learned: r.learned, understanding: r.understanding };
  });
  readAll_('morning_records').forEach(function (r) {
    if (inRange(r)) day(r.date).morning = { mood: r.mood, goal: r.goal, activity: r.activity };
  });
  readAll_('reflections').forEach(function (r) {
    if (inRange(r)) day(r.date).reflection = { content: r.content };
  });
  readAll_('attendance').forEach(function (r) {
    if (inRange(r)) day(r.date).attendance = r.status;
  });
  return by;
}

/** 그날 수업 목록: 시간표 과목, 시간표가 비었으면 기록에 남은 과목 */
function lessonsOf_(timetable, rec) {
  return timetable.map(function (p) {
    var r = rec ? rec.periods[p.period] : null;
    return { period: p.period, subject: p.subject || (r ? r.subject : ''), record: r || null };
  }).filter(function (p) { return p.subject; });
}

/** 달력: month = 'yyyy-MM' (빈칸이면 이번 달) */
function getMonth(token, month, studentNumber) {
  var t = viewTarget_(token, studentNumber);
  var today = today_();
  month = clean_(month) || today.slice(0, 7);
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('달을 다시 골라 주세요.');
  if (month > today.slice(0, 7)) month = today.slice(0, 7);
  var first = month + '-01';
  var last = addDays_(addDays_(first, 32).slice(0, 7) + '-01', -1);
  var tt = timetableReader_(t.st.class_code);
  var recs = recordsByDate_(t.st.user_id, first, last);
  var days = [];
  for (var d = first; d <= last; d = addDays_(d, 1)) {
    var rec = recs[d];
    var lessons = lessonsOf_(tt(d), rec);
    var done = lessons.filter(function (l) { return l.record; }).length;
    days.push({
      date: d, weekday: weekdayOf_(d), future: d > today,
      mood: rec && rec.morning ? rec.morning.mood : '',
      lessons: lessons.length, done: done,
      reflection: !!(rec && rec.reflection),
      attendance: rec ? rec.attendance : ''
    });
  }
  return { month: month, today: today, thisMonth: today.slice(0, 7), days: days };
}

/** 주간 돌아보기: date가 들어 있는 주(월~금) */
function getWeek(token, date, studentNumber) {
  var t = viewTarget_(token, studentNumber);
  var today = today_();
  var d = recordDate_(date, today);
  var w = weekdayOf_(d);
  var monday = addDays_(d, w === 0 ? -6 : 1 - w);
  var friday = addDays_(monday, 4);
  var tt = timetableReader_(t.st.class_code);
  var recs = recordsByDate_(t.st.user_id, monday, friday);
  var counts = { '😀': 0, '😐': 0, '😵': 0 };
  var hard = [], bySubject = {};
  var days = [];
  for (var i = 0; i < 5; i++) {
    var day = addDays_(monday, i);
    var rec = recs[day];
    var lessons = day > today ? [] : lessonsOf_(tt(day), rec);
    lessons.forEach(function (l) {
      if (!l.record) return;
      var u = l.record.understanding;
      if (counts.hasOwnProperty(u)) counts[u]++;
      if (u === '😵') hard.push({ date: day, weekdayName: WEEKDAY_NAMES[weekdayOf_(day)], period: l.period, subject: l.subject, learned: l.record.learned });
      (bySubject[l.subject] = bySubject[l.subject] || []).push(u);
    });
    days.push({
      date: day, weekdayName: WEEKDAY_NAMES[weekdayOf_(day)], future: day > today,
      attendance: rec ? rec.attendance : '',
      morning: rec ? rec.morning : null,
      lessons: lessons,
      reflection: rec && rec.reflection ? rec.reflection.content : ''
    });
  }
  return {
    monday: monday, friday: friday, today: today,
    isThisWeek: today >= monday && today <= addDays_(monday, 6),
    student: t.me.role === 'teacher' ? { number: Number(t.st.number), realName: t.st.real_name, nickname: t.st.nickname } : null,
    days: days, counts: counts, hard: hard,
    bySubject: Object.keys(bySubject).map(function (k) { return { subject: k, emojis: bySubject[k] }; })
  };
}

/* ===================== 6단계: 지난 기록과 변경 이력 ===================== */

/** 기록할 날짜: 빈칸이면 오늘. 앞으로 올 날짜는 안 됨 */
function recordDate_(date, today) {
  if (!clean_(date)) return today;
  var d = checkDate_(date);
  if (d > today) throw new Error('앞으로 올 날짜에는 아직 기록할 수 없어요.');
  return d;
}

/** 한 학생의 기록별 고친 횟수 { record_id: 횟수 } */
function revisionCounts_(studentId) {
  var ids = {};
  ['period_records', 'morning_records', 'reflections'].forEach(function (name) {
    readAll_(name).forEach(function (r) { if (r.student_id === studentId) ids[r.record_id] = true; });
  });
  var out = {};
  readAll_('record_revisions').forEach(function (v) {
    if (ids[v.target_id]) out[v.target_id] = (out[v.target_id] || 0) + 1;
  });
  return out;
}

var HISTORY_SHEETS = { period: 'period_records', morning: 'morning_records', reflection: 'reflections' };

/**
 * 기록 하나의 변경 이력 (PRD H-3, H-4). 학생은 자기 것만, 교사는 우리 반 학생 것을 본다.
 * type = period / morning / reflection, period는 교시 기록일 때만. 교사는 studentNumber(번호)를 준다.
 */
function getRecordHistory(token, type, date, period, studentNumber) {
  var me = requireUser_(token, null);
  var owner = me;
  if (me.role === 'teacher') {
    owner = findUser_(function (u) {
      return Number(u.number) === toNumber_(studentNumber) && u.role === 'student' && u.class_code === me.class_code;
    });
    if (!owner) throw new Error('학생을 찾을 수 없어요.');
  }
  var sheet = HISTORY_SHEETS[type];
  if (!sheet) throw new Error('기록 종류를 다시 골라 주세요.');
  var d = checkDate_(date);
  var p = toNumber_(period);
  var rec = readAll_(sheet).filter(function (r) {
    return r.student_id === owner.user_id && r.date === d && (type !== 'period' || Number(r.period) === p);
  })[0];
  if (!rec) return { exists: false, revisions: [] };
  var revisions = readAll_('record_revisions')
    .filter(function (v) { return v.target_id === rec.record_id; })
    .sort(function (a, b) { return a.edited_at.localeCompare(b.edited_at); })
    .map(function (v) { return { field: v.field, oldValue: v.old_value, newValue: v.new_value, at: v.edited_at }; });
  var current = {};
  ['learned', 'understanding', 'subject', 'mood', 'goal', 'content'].forEach(function (k) {
    if (rec.hasOwnProperty(k)) current[k] = rec[k];
  });
  return { exists: true, createdAt: rec.created_at, current: current, revisions: revisions };
}

/** [교사] 기본 시간표(월~금 × 1~6교시)와 앞으로 바뀌는 날짜 목록 */
function getTimetable(token) {
  var teacher = requireUser_(token, 'teacher');
  var grid = {};
  for (var w = 1; w <= 5; w++) grid[w] = emptyPeriods_();
  readAll_('timetable_default').forEach(function (r) {
    if (r.class_code !== teacher.class_code) return;
    var w = Number(r.weekday), p = Number(r.period);
    if (w >= 1 && w <= 5 && p >= 1 && p <= PERIODS) grid[w][p - 1] = r.subject;
  });
  return { grid: grid, overrideDates: overrideDates_(teacher.class_code, today_()) };
}

/** [교사] 기본 시간표 저장. grid = {1: [6개 과목], ..., 5: [...]} (빈칸 = 수업 없음) */
function saveDefaultTimetable(token, grid) {
  var teacher = requireUser_(token, 'teacher');
  var rows = [];
  for (var w = 1; w <= 5; w++) {
    var day = (grid && grid[w]) || [];
    for (var p = 1; p <= PERIODS; p++) {
      var subject = cleanSubject_(day[p - 1]);
      if (subject) rows.push({ class_code: teacher.class_code, weekday: w, period: p, subject: subject });
    }
  }
  return withLock_(function () {
    rewriteRows_('timetable_default', function (r) { return r.class_code === teacher.class_code; }, rows);
    return { saved: rows.length };
  });
}

/** [교사] 특정 날짜의 시간표 (바뀐 시간표가 있으면 그것, 없으면 기본) */
function getDayTimetable(token, date) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  var day = dayTimetable_(teacher.class_code, date);
  return {
    date: date, weekdayName: WEEKDAY_NAMES[weekdayOf_(date)],
    subjects: day.periods.map(function (x) { return x.subject; }),
    isOverride: day.isOverride
  };
}

/**
 * [교사] 이 날만 시간표 바꾸기. subjects = 6개 (빈칸 = 그 교시 수업 없음)
 * 저장하면 그날은 기본 시간표 대신 이 시간표가 통째로 쓰인다.
 */
function saveDayOverride(token, date, subjects) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  var rows = [];
  for (var p = 1; p <= PERIODS; p++) {
    // 빈 교시도 한 줄로 저장해야 "이 날은 바뀐 시간표"라는 표시가 남는다
    rows.push({ class_code: teacher.class_code, date: date, period: p, subject: cleanSubject_((subjects || [])[p - 1]) });
  }
  return withLock_(function () {
    rewriteRows_('timetable_override', function (r) {
      return r.class_code === teacher.class_code && r.date === date;
    }, rows);
    return { date: date, overrideDates: overrideDates_(teacher.class_code, today_()) };
  });
}

/** [교사] 바꾼 날짜를 기본 시간표로 되돌리기 */
function clearDayOverride(token, date) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  return withLock_(function () {
    rewriteRows_('timetable_override', function (r) {
      return r.class_code === teacher.class_code && r.date === date;
    }, []);
    return { date: date, overrideDates: overrideDates_(teacher.class_code, today_()) };
  });
}

/** [교사] 최근·예정 알림 목록 */
function listNotices(token) {
  var teacher = requireUser_(token, 'teacher');
  var from = addDays_(today_(), -30);
  return readAll_('notices')
    .filter(function (n) { return n.class_code === teacher.class_code && n.date >= from; })
    .sort(function (a, b) { return (b.date + b.created_at).localeCompare(a.date + a.created_at); })
    .map(function (n) { return { id: n.notice_id, date: n.date, content: n.content }; });
}

/** [교사] 알림 올리기. date = 학생에게 보일 날짜 (오늘 또는 미리 올려 두는 날) */
function addNotice(token, date, content) {
  var teacher = requireUser_(token, 'teacher');
  date = checkDate_(date);
  content = clean_(content);
  if (!content) throw new Error('알림 내용을 적어 주세요.');
  if (content.length > 500) throw new Error('알림은 500자까지 쓸 수 있어요.');
  return withLock_(function () {
    appendRow_('notices', {
      notice_id: Utilities.getUuid().slice(0, 8), class_code: teacher.class_code,
      date: date, content: content, created_at: now_()
    });
    return true;
  });
}

/** [교사] 알림 지우기 (잘못 올린 알림) */
function deleteNotice(token, noticeId) {
  var teacher = requireUser_(token, 'teacher');
  return withLock_(function () {
    rewriteRows_('notices', function (n) {
      return n.class_code === teacher.class_code && n.notice_id === String(noticeId);
    }, []);
    return true;
  });
}

/* =====================================================================
 * 4. 내부용 함수 (이름이 _ 로 끝남 → 화면에서 부를 수 없음)
 * ===================================================================== */

function startSession_(user) {
  var token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('sess_' + token, user.user_id, SESSION_SECONDS);
  return { token: token, user: publicUser_(user) };
}

/**
 * 토큰으로 로그인한 사람을 찾는다.
 * role: 'teacher' / 'student' / null(누구나)
 * allowMustChange: 첫 로그인 비밀번호를 아직 안 바꿨어도 허용할지
 */
function requireUser_(token, role, allowMustChange) {
  if (!token) throw new Error('LOGIN_EXPIRED');
  var cache = CacheService.getScriptCache();
  var userId = cache.get('sess_' + token);
  if (!userId) throw new Error('LOGIN_EXPIRED');

  var user = findUser_(function (u) { return u.user_id === userId; });
  if (!user) throw new Error('LOGIN_EXPIRED');
  if (role && user.role !== role) throw new Error('이 기능은 사용할 수 없어요.');
  if (!allowMustChange && user.must_change_password === 'Y') throw new Error('MUST_CHANGE');

  cache.put('sess_' + token, userId, SESSION_SECONDS); // 쓰는 동안 로그인 시간 연장
  return user;
}

/** 화면에 보내도 되는 정보만 골라서 보낸다 (비밀번호 관련 칸은 절대 보내지 않음) */
function publicUser_(u) {
  var cls = readAll_('classes').filter(function (c) { return c.class_code === u.class_code; })[0];
  return {
    role: u.role,
    classCode: u.class_code,
    className: cls ? cls.class_name : '',
    number: u.number ? Number(u.number) : null,
    nickname: u.nickname,
    displayName: u.role === 'teacher' ? '선생님' : (u.nickname || (u.number + '번')),
    mustChange: u.must_change_password === 'Y'
  };
}

function findTeacher_() {
  return findUser_(function (u) { return u.role === 'teacher'; });
}

function findUser_(test) {
  return readAll_('users').filter(test)[0] || null;
}

function fillPromptClassCode_(classCode) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('prompt_settings');
  var last = sh.getLastRow();
  if (last < 2) return;
  var range = sh.getRange(2, 1, last - 1, 1);
  var values = range.getValues().map(function (r) { return [r[0] === '' ? classCode : r[0]]; });
  range.setNumberFormat('@').setValues(values);
}

/** 탭 전체를 읽어 {머리글: 값} 목록으로 돌려준다. _row = 시트의 실제 줄 번호 */
function readAll_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var values = sh.getDataRange().getValues();
  var headers = SHEETS[name];
  var list = [];
  for (var i = 1; i < values.length; i++) {
    var obj = { _row: i + 1 };
    headers.forEach(function (h, c) {
      var v = values[i][c];
      if (v instanceof Date) v = Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
      obj[h] = v === null || v === undefined ? '' : String(v);
    });
    list.push(obj);
  }
  return list;
}

/** 여러 줄 추가. 모든 값을 글자로 저장 (날짜·번호 자동 변환 방지) */
function appendRows_(name, objs) {
  if (!objs.length) return;
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var headers = SHEETS[name];
  var values = objs.map(function (o) {
    return headers.map(function (h) { return o[h] === null || o[h] === undefined ? '' : String(o[h]); });
  });
  sh.getRange(sh.getLastRow() + 1, 1, values.length, headers.length).setNumberFormat('@').setValues(values);
}

function appendRow_(name, obj) {
  appendRows_(name, [obj]);
}

/** 한 줄에서 바뀐 칸만 고친다 */
function updateRow_(name, rowNumber, changes) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var headers = SHEETS[name];
  var range = sh.getRange(rowNumber, 1, 1, headers.length);
  var row = range.getValues()[0];
  headers.forEach(function (h, c) {
    if (changes.hasOwnProperty(h)) row[c] = String(changes[h]);
  });
  range.setNumberFormat('@').setValues([row]);
}

/** 동시에 여러 명이 저장해도 섞이지 않게 한 번에 한 명씩 처리 */
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('사람이 많아서 잠시 기다려야 해요. 다시 눌러 주세요.');
  try {
    var result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/** 비밀번호 암호화: 소금(salt)을 섞어 SHA-256을 여러 번 반복 */
function hash_(password, salt) {
  var h = salt;
  for (var i = 0; i < HASH_ROUNDS; i++) {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + ':' + password, Utilities.Charset.UTF_8);
    h = Utilities.base64Encode(bytes);
  }
  return h;
}

function newSalt_() {
  return Utilities.getUuid().replace(/-/g, '');
}

/** 기록 번호 (짧은 무작위 글자) */
function newId_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

/** 새 비밀번호 규칙: 학생 4자 이상, 교사 8자 이상, 1234·지금 비밀번호와 달라야 함 */
function checkNewPassword_(me, newPassword) {
  newPassword = String(newPassword || '');
  var min = me.role === 'teacher' ? 8 : 4;
  if (newPassword.length < min) throw new Error('새 비밀번호는 ' + min + '자 이상으로 정해 주세요.');
  if (newPassword === INITIAL_PASSWORD) throw new Error('1234는 쓸 수 없어요. 나만 아는 비밀번호로 정해 주세요.');
  if (hash_(newPassword, me.salt) === me.password_hash) throw new Error('지금 비밀번호와 다른 비밀번호로 정해 주세요.');
}

/* ----- 시간표·날짜 내부용 ----- */

function emptyPeriods_() {
  var a = [];
  for (var i = 0; i < PERIODS; i++) a.push('');
  return a;
}

/** 그날 시간표: 바뀐 시간표(override)가 있으면 그것, 없으면 요일별 기본 시간표 */
function dayTimetable_(classCode, date) {
  var subjects = emptyPeriods_();
  var overrides = readAll_('timetable_override').filter(function (r) {
    return r.class_code === classCode && r.date === date;
  });
  var isOverride = overrides.length > 0;
  if (isOverride) {
    overrides.forEach(function (r) {
      var p = Number(r.period);
      if (p >= 1 && p <= PERIODS) subjects[p - 1] = r.subject;
    });
  } else {
    var w = weekdayOf_(date);
    readAll_('timetable_default').forEach(function (r) {
      var p = Number(r.period);
      if (r.class_code === classCode && Number(r.weekday) === w && p >= 1 && p <= PERIODS) subjects[p - 1] = r.subject;
    });
  }
  return {
    isOverride: isOverride,
    periods: subjects.map(function (s, i) { return { period: i + 1, subject: s }; })
  };
}

/** 오늘 이후로 시간표가 바뀌는 날짜 목록 */
function overrideDates_(classCode, fromDate) {
  var seen = {};
  readAll_('timetable_override').forEach(function (r) {
    if (r.class_code === classCode && r.date >= fromDate) seen[r.date] = true;
  });
  return Object.keys(seen).sort().map(function (d) {
    return { date: d, weekdayName: WEEKDAY_NAMES[weekdayOf_(d)] };
  });
}

/** 탭에서 조건에 맞는 줄을 지우고 새 줄을 넣는다 (나머지 줄은 그대로) */
function rewriteRows_(name, removeTest, newObjs) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  var headers = SHEETS[name];
  var keep = readAll_(name).filter(function (r) { return !removeTest(r); });
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, headers.length).clearContent();
  appendRows_(name, keep.concat(newObjs));
}

function today_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function checkDate_(date) {
  date = clean_(date);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('날짜를 다시 골라 주세요.');
  return date;
}

/** 'yyyy-MM-dd' → 요일 숫자 (0=일, 1=월 … 6=토) */
function weekdayOf_(date) {
  var p = date.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]).getDay();
}

function addDays_(date, n) {
  var p = date.split('-').map(Number);
  var d = new Date(p[0], p[1] - 1, p[2] + n);
  return d.getFullYear() + '-' + pad2_(d.getMonth() + 1) + '-' + pad2_(d.getDate());
}

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function cleanSubject_(v) {
  var s = clean_(v);
  if (s.length > 30) throw new Error('과목·주제는 30자까지 쓸 수 있어요: ' + s.slice(0, 10) + '…');
  return s;
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

/** 시트가 수식으로 읽지 않게: 맨 앞 "="를 전각 "＝"로 바꾼다 */
function safeText_(v) {
  return String(v).replace(/^=/, '＝');
}

function clean_(v) {
  return String(v === null || v === undefined ? '' : v).trim();
}

function toNumber_(v) {
  var n = parseInt(v, 10);
  return isNaN(n) || n < 1 ? 0 : n;
}

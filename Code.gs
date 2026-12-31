/**
 * 우리반 패들렛 - 구글 앱스 스크립트 (서버)
 *
 * 글과 댓글은 이 스프레드시트에, 사진과 파일은 구글 드라이브 폴더에 저장합니다.
 * 처음 한 번 setup 함수를 실행한 뒤 웹 앱으로 배포하세요.
 */

const TABLES = {
  '보드': ['번호', '제목', '설명', '모양', '칸', '배경', '글쓰기', '댓글', '좋아요', '승인제', '공개', '상태', '만든때'],
  '글': ['번호', '보드', '작성자', '제목', '내용', '색', '칸', '링크', '파일', '좋아요', '고정', '상태', '만든때', '고친때', '작성키'],
  '댓글': ['번호', '글', '보드', '작성자', '내용', '상태', '만든때', '작성키'],
  '명단': ['번호', '이름'],
  '설정': ['항목', '값', '설명']
};
const MAX_FILE_MB = 10;

/* ───────── 처음 설정 ───────── */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('우리반 패들렛')
    .addItem('처음 설정하기', 'setup')
    .addToUi();
}

// 시트를 직접 고쳤을 때도 화면이 새로고침되게 합니다.
function onEdit() {
  bump_();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(TABLES).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    const head = TABLES[name];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e8f0ec');
    sh.setFrozenRows(1);
    if (name === '설정') {
      const rows = [
        ['학급이름', '우리반 패들렛', '화면 맨 위에 보이는 이름'],
        ['학급코드', randomCode_(6), '학생들이 들어올 때 쓰는 코드'],
        ['선생님비밀번호', randomCode_(10), '선생님만 아는 비밀번호'],
        ['사진링크공개', '예', '예: 사진이 빨리 뜸 (주소를 아는 사람은 볼 수 있음) / 아니오: 학급코드로 들어온 사람만 봄 (느림)']
      ];
      sh.getRange(2, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
      sh.setColumnWidth(1, 130).setColumnWidth(2, 180).setColumnWidth(3, 560);
    }
  });
  folder_();
  bump_();
}

function randomCode_(n) {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789'; // 헷갈리는 글자(0, o, 1, l, i) 제외
  let s = '';
  for (let i = 0; i < n; i++) s += chars.charAt(Math.floor(Math.random() * chars.length));
  return s;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 폴더가 지워졌으면 새로 만듭니다 */ }
  }
  const folder = DriveApp.createFolder('우리반 패들렛 사진과 파일');
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

/* ───────── 요청 받기 ───────── */

function doGet() {
  return json_({ ok: true, data: '우리반 패들렛 서버가 잘 켜져 있습니다.' });
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.action === 'hello') return json_({ ok: true, data: { className: settings_()['학급이름'] } });
    const me = whoami_(q);
    const fn = Object.prototype.hasOwnProperty.call(ACTIONS, q.action) ? ACTIONS[q.action] : null;
    if (!fn) fail_('알 수 없는 요청이에요.');
    return json_({ ok: true, data: fn(q, me) });
  } catch (err) {
    return json_({ ok: false, code: err.code || '', error: err.friendly ? err.message : '서버 오류: ' + err.message });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function fail_(msg, code) {
  const e = new Error(msg);
  e.friendly = true;
  e.code = code || '';
  throw e;
}

function whoami_(q) {
  const s = settings_();
  const key = hash_(String(q.key || ''));
  if (q.tpw) {
    if (s['선생님비밀번호'] && String(q.tpw) === s['선생님비밀번호']) return { teacher: true, name: '선생님', key: key };
    Utilities.sleep(800);
    fail_('비밀번호가 맞지 않아요.', 'AUTH');
  }
  if (!s['학급코드'] || String(q.code || '').trim().toLowerCase() !== s['학급코드'].toLowerCase()) {
    Utilities.sleep(800);
    fail_('학급 코드가 맞지 않아요.', 'AUTH');
  }
  return { teacher: false, name: text_(q.name, 20), key: key };
}

/* ───────── 할 수 있는 일 ───────── */

const ACTIONS = {
  login: function (q, me) {
    return {
      teacher: me.teacher,
      className: settings_()['학급이름'],
      roster: me.teacher ? [] : read_('명단').map(function (r) { return r['이름'].trim(); }).filter(String)
    };
  },

  boards: function (q, me) {
    const count = {};
    read_('글').forEach(function (p) {
      if (p['상태'] === '게시') count[p['보드']] = (count[p['보드']] || 0) + 1;
    });
    return read_('보드')
      .filter(function (b) { return b['상태'] !== '삭제' && (me.teacher || b['공개'] === 'Y'); })
      .map(function (b) { const o = boardOut_(b); o.count = count[o.id] || 0; return o; })
      .reverse();
  },

  board: function (q, me) {
    const v = version_(); // 자료를 읽기 전에 버전을 먼저 읽어야 중간에 생긴 글을 놓치지 않습니다.
    if (q.v && q.v === v) return { same: true };
    const b = board_(q.id, me);
    const seen = {};
    const posts = read_('글').filter(function (p) {
      return p['보드'] === q.id && canSee_(p, me);
    }).map(function (p) { seen[p['번호']] = true; return postOut_(p, me); });
    const comments = read_('댓글').filter(function (c) {
      return c['보드'] === q.id && c['상태'] !== '삭제' && seen[c['글']];
    }).map(function (c) {
      return { id: c['번호'], post: c['글'], name: c['작성자'], body: c['내용'], at: Number(c['만든때']) || 0, mine: c['작성키'] === me.key };
    });
    return { v: v, board: boardOut_(b), posts: posts, comments: comments };
  },

  savePost: function (q, me) {
    const p = q.post || {};
    const b = board_(p.board, me);
    if (!me.teacher && b['글쓰기'] !== 'Y') fail_('지금은 글을 쓸 수 없는 보드예요.');
    needName_(me);
    const title = text_(p.title, 100), body = text_(p.body, 5000), link = link_(p.link);
    if (p.id) own_('글', p.id, me); // 파일을 올리기 전에 권한부터 확인
    if (!title && !body && !link && !p.file && !p.keepFile) fail_('내용을 적거나 사진을 넣어 주세요.');
    const file = p.file ? upload_(p.file, me) : '';

    return write_(function () {
      const now = String(Date.now());
      const fields = { '제목': title, '내용': body, '링크': link, '색': text_(p.color, 20), '칸': text_(p.col, 50) };
      if (p.id) {
        const row = own_('글', p.id, me);
        const old = row['파일'];
        Object.assign(row, fields, { '고친때': now });
        if (file || !p.keepFile) {
          row['파일'] = file;
          trashFile_(old);
        }
        if (!me.teacher && b['승인제'] === 'Y') row['상태'] = '대기';
        update_('글', row);
        return postOut_(row, me);
      }
      const row = Object.assign({
        '번호': id_(), '보드': p.board, '작성자': me.name, '파일': file, '좋아요': '', '고정': 'N',
        '상태': (!me.teacher && b['승인제'] === 'Y') ? '대기' : '게시',
        '만든때': now, '고친때': '', '작성키': me.key
      }, fields);
      append_('글', row);
      return postOut_(row, me);
    });
  },

  delPost: function (q, me) {
    return write_(function () {
      const row = own_('글', q.id, me);
      row['상태'] = '삭제'; // 시트에서 '게시'로 바꾸면 되살릴 수 있습니다.
      update_('글', row);
      return true;
    });
  },

  like: function (q, me) {
    return write_(function () {
      const row = post_(q.id, me);
      if (board_(row['보드'], me)['좋아요'] !== 'Y') fail_('좋아요를 쓰지 않는 보드예요.');
      const keys = row['좋아요'].split(',').filter(String).filter(function (k) { return k !== me.key; });
      if (q.on) keys.push(me.key);
      row['좋아요'] = keys.join(',');
      update_('글', row);
      return keys.length;
    });
  },

  pin: function (q, me) {
    teacherOnly_(me);
    return write_(function () {
      const row = post_(q.id, me);
      row['고정'] = q.on ? 'Y' : 'N';
      update_('글', row);
      return true;
    });
  },

  approve: function (q, me) {
    teacherOnly_(me);
    return write_(function () {
      const row = post_(q.id, me);
      row['상태'] = '게시';
      update_('글', row);
      return true;
    });
  },

  addComment: function (q, me) {
    needName_(me);
    const body = text_(q.body, 500);
    if (!body) fail_('댓글 내용을 적어 주세요.');
    return write_(function () {
      const p = post_(q.post, me);
      if (board_(p['보드'], me)['댓글'] !== 'Y') fail_('댓글을 쓰지 않는 보드예요.');
      append_('댓글', {
        '번호': id_(), '글': q.post, '보드': p['보드'], '작성자': me.name, '내용': body,
        '상태': '게시', '만든때': String(Date.now()), '작성키': me.key
      });
      return true;
    });
  },

  delComment: function (q, me) {
    return write_(function () {
      const row = own_('댓글', q.id, me);
      row['상태'] = '삭제';
      update_('댓글', row);
      return true;
    });
  },

  saveBoard: function (q, me) {
    teacherOnly_(me);
    const b = q.board || {};
    const title = text_(b.title, 60);
    if (!title) fail_('보드 제목을 적어 주세요.');
    const yn = function (x) { return x ? 'Y' : 'N'; };
    const fields = {
      '제목': title, '설명': text_(b.desc, 300),
      '모양': ['담벼락', '선반', '줄'].indexOf(b.layout) >= 0 ? b.layout : '담벼락',
      '칸': (b.cols || []).map(function (c) { return text_(c, 50).replace(/,/g, ' '); }).filter(String).slice(0, 40).join(', '),
      '배경': text_(b.bg, 20), '글쓰기': yn(b.write), '댓글': yn(b.comment), '좋아요': yn(b.like),
      '승인제': yn(b.approve), '공개': yn(b.open)
    };
    return write_(function () {
      if (b.id) {
        const row = Object.assign(board_(b.id, me), fields);
        update_('보드', row);
        return boardOut_(row);
      }
      const row = Object.assign({ '번호': id_(), '상태': '사용', '만든때': String(Date.now()) }, fields);
      append_('보드', row);
      return boardOut_(row);
    });
  },

  delBoard: function (q, me) {
    teacherOnly_(me);
    return write_(function () {
      const row = board_(q.id, me);
      row['상태'] = '삭제';
      update_('보드', row);
      return true;
    });
  },

  // 링크 공개를 끈 사진, 또는 드라이브에서 바로 뜨지 않는 사진을 대신 읽어 줍니다.
  // 이 보드에 올라온 파일만 내어 줍니다.
  file: function (q, me) {
    const p = post_(q.post, me);
    board_(p['보드'], me);
    const f = fileOut_(p['파일']);
    if (!f) fail_('파일이 없어요.');
    const blob = DriveApp.getFileById(f.id).getBlob();
    return { mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
  }
};

/* ───────── 확인하기 ───────── */

function teacherOnly_(me) { if (!me.teacher) fail_('선생님만 할 수 있어요.'); }
function needName_(me) { if (!me.name) fail_('이름을 먼저 적어 주세요.', 'AUTH'); }

function board_(id, me) {
  const b = read_('보드').filter(function (r) { return r['번호'] === id && r['상태'] !== '삭제'; })[0];
  if (!b || (!me.teacher && b['공개'] !== 'Y')) fail_('없는 보드이거나 선생님이 닫아 둔 보드예요.', 'GONE');
  return b;
}

function canSee_(p, me) {
  return p['상태'] === '게시' || (p['상태'] === '대기' && (me.teacher || p['작성키'] === me.key));
}

function post_(id, me) {
  const p = read_('글').filter(function (r) { return r['번호'] === id; })[0];
  if (!p || !canSee_(p, me)) fail_('이미 지워진 글이에요.');
  return p;
}

function own_(table, id, me) {
  const r = read_(table).filter(function (x) { return x['번호'] === id && x['상태'] !== '삭제'; })[0];
  if (!r) fail_('이미 지워졌어요.');
  if (!me.teacher && r['작성키'] !== me.key) fail_('내가 쓴 것만 고치거나 지울 수 있어요.');
  return r;
}

function text_(v, max) { return String(v == null ? '' : v).trim().slice(0, max); }

function link_(v) {
  let s = text_(v, 1000);
  if (!s) return '';
  if (!/^[a-z][a-z0-9+.-]*:/i.test(s)) s = 'https://' + s;
  if (!/^https?:\/\/\S+$/i.test(s)) fail_('링크 주소를 다시 확인해 주세요.');
  return s;
}

/* ───────── 화면으로 보낼 모양 ───────── */

function boardOut_(b) {
  return {
    id: b['번호'], title: b['제목'], desc: b['설명'], layout: b['모양'], bg: b['배경'],
    cols: b['칸'].split(',').map(function (c) { return c.trim(); }).filter(String),
    write: b['글쓰기'] === 'Y', comment: b['댓글'] === 'Y', like: b['좋아요'] === 'Y',
    approve: b['승인제'] === 'Y', open: b['공개'] === 'Y'
  };
}

function postOut_(p, me) {
  const likes = p['좋아요'].split(',').filter(String);
  return {
    id: p['번호'], name: p['작성자'], title: p['제목'], body: p['내용'], color: p['색'], col: p['칸'],
    link: p['링크'], file: fileOut_(p['파일']), likes: likes.length, liked: likes.indexOf(me.key) >= 0,
    pin: p['고정'] === 'Y', wait: p['상태'] === '대기', at: Number(p['만든때']) || 0,
    edited: !!p['고친때'], mine: p['작성키'] === me.key
  };
}

function fileOut_(s) {
  try { return s ? JSON.parse(s) : null; } catch (e) { return null; }
}

/* ───────── 드라이브 ───────── */

function upload_(f, me) {
  const data = String(f.data || '');
  if (data.length * 0.75 > MAX_FILE_MB * 1024 * 1024) fail_('파일은 ' + MAX_FILE_MB + 'MB까지 올릴 수 있어요.');
  const name = text_(f.name, 100) || '파일';
  const mime = text_(f.mime, 100) || 'application/octet-stream';
  const blob = Utilities.newBlob(Utilities.base64Decode(data), mime, me.name + '_' + name);
  const file = folder_().createFile(blob);
  let pub = false;
  if (settings_()['사진링크공개'] !== '아니오') {
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      pub = true;
    } catch (e) { /* 학교 계정 정책으로 막혀 있으면 서버가 대신 읽어 줍니다 */ }
  }
  return JSON.stringify({
    id: file.getId(), name: name, mime: mime, pub: pub, img: !!f.img, w: Number(f.w) || 0, h: Number(f.h) || 0
  });
}

function trashFile_(s) {
  const f = fileOut_(s);
  if (!f) return;
  try { DriveApp.getFileById(f.id).setTrashed(true); } catch (e) { /* 이미 없음 */ }
}

/* ───────── 시트 읽고 쓰기 ───────── */

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) fail_("'" + name + "' 시트가 없어요. 앱스 스크립트에서 setup을 먼저 실행해 주세요.");
  return sh;
}

function read_(name) {
  const rows = sheet_(name).getDataRange().getValues();
  const head = rows.shift();
  return rows.map(function (r, i) {
    const o = { _row: i + 2 };
    TABLES[name].forEach(function (h) {
      const c = head.indexOf(h);
      o[h] = c < 0 || r[c] == null ? '' : String(r[c]);
    });
    return o;
  });
}

function settings_() {
  const o = {};
  read_('설정').forEach(function (r) { o[r['항목']] = r['값'].trim(); });
  return o;
}

// 앞에 작은따옴표를 붙이면 '=...' 같은 글이 수식으로 바뀌지 않고 글자 그대로 저장됩니다.
function cells_(name, o) {
  return [TABLES[name].map(function (h) { return o[h] ? "'" + o[h] : ''; })];
}
function append_(name, o) {
  const sh = sheet_(name);
  const row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(row, 1, 1, TABLES[name].length).setValues(cells_(name, o));
}
function update_(name, o) {
  sheet_(name).getRange(o._row, 1, 1, TABLES[name].length).setValues(cells_(name, o));
}

// 여러 명이 동시에 저장해도 섞이지 않게 한 명씩 차례로 처리합니다.
function write_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) fail_('지금 저장하는 친구가 많아요. 잠시 뒤 다시 눌러 주세요.');
  try {
    const r = fn();
    SpreadsheetApp.flush();
    bump_();
    return r;
  } finally {
    lock.releaseLock();
  }
}

function version_() {
  return CacheService.getScriptCache().get('v') || bump_();
}
function bump_() {
  const v = Date.now() + '-' + Math.floor(Math.random() * 1e6);
  CacheService.getScriptCache().put('v', v, 21600);
  return v;
}

function id_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 12); }

function hash_(s) {
  if (!s) return 'none-' + Utilities.getUuid();
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .slice(0, 8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

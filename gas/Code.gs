/**
 * DSC 설비고장신고 — Apps Script 서버(API)
 * 데이터: 기존 구글 시트(고장이력·사용자·설비마스터·고장유형·조치유형)를 그대로 사용
 * 화면: https://sanghyup50.github.io/dsc-share/app/  (GitHub Pages)
 * 배포: 웹앱 · 실행 계정 = 나(소유자) · 액세스 = 모든 사용자
 */
const SHEET_ID = '1p3IaMzNtlNXGjyP6IAfLvi1hmGZ3l7ScvL6Vvon4tv4';
const TZ = 'Asia/Seoul';
const PHOTO_FOLDER = 'DSC설비고장_사진';
const TOKEN_DAYS = 60;
const H = ['신고ID', '신고일시', '설비코드', '고장유형', '라인정지', '고장현상', '사진1', '사진2', '사진3', '신고자', '상태',
  '수리시작일시', '수리담당', '완료일시', '원인', '조치내용', '교체부품', '조치후사진', '정지시간(분)', '수리시간(분)',
  '정지_시간', '정지_분', '수리_시간', '수리_분', '부품없음', '필요부품', '구매예정일', '점검포인트', '재발방지대책'];
const DT_COLS = ['신고일시', '수리시작일시', '완료일시'];

/* ---------- 진입점 ---------- */
function doGet(e) { return handle_(e && e.parameter ? e.parameter : {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: '요청 형식 오류' }); }
  return handle_(body);
}
function handle_(req) {
  try {
    const a = String(req.action || '');
    if (a === 'ping') return out_({ ok: true, time: fmt_(new Date()) });
    if (a === 'users') return out_({ ok: true, users: approvedUsers_().map(u => u.name) });
    if (a === 'login') return out_(login_(req));
    const me = verify_(req.token);
    if (!me) return out_({ ok: false, error: 'AUTH', message: '다시 로그인해 주세요.' });
    switch (a) {
      case 'meta': return out_(meta_(me));
      case 'list': return out_(list_(req));
      case 'get': return out_(getOne_(req.id));
      case 'create': return out_(create_(me, req));
      case 'update': return out_(update_(me, req));
      case 'photo': return out_(photo_(req.ref));
      case 'delete': return out_(delete_(me, req));
      case 'clog': audit_(me.name, '앱 오류', safe_(req.id, 20), safe_(req.msg, 300)); return out_({ ok: true });
      default: return out_({ ok: false, error: '알 수 없는 요청: ' + a });
    }
  } catch (err) {
    audit_('(서버)', '서버 오류', '', String(req && req.action || '') + ': ' + String(err && err.message || err));
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 공통 ---------- */
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function fmt_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd HH:mm'); }
function table_(name) {
  const sh = ss_().getSheetByName(name);
  const v = sh.getDataRange().getDisplayValues();
  const head = v[0].map(s => String(s).trim());
  return { sh, head, rows: v.slice(1).map((r, i) => ({ row: i + 2, r })) };
}
function obj_(head, r) { const o = {}; head.forEach((k, i) => { if (k) o[k] = r[i] == null ? '' : String(r[i]); }); return o; }
function parseDT_(s) {
  if (!s) return null;
  let m = String(s).match(/(\d{4})[-./]\s*(\d{1,2})[-./]\s*(\d{1,2})\D+(\d{1,2}):(\d{2})/);
  if (m) return new Date(+m[1], m[2] - 1, +m[3], +m[4], +m[5]);
  m = String(s).match(/(\d{1,2})\/(\d{1,2})\/(\d{4})\D+(\d{1,2}):(\d{2})/);
  if (m) return new Date(+m[3], m[1] - 1, +m[2], +m[4], +m[5]);
  return null;
}
// 웹 화면의 'yyyy-MM-ddTHH:mm'(한국시간)을 정확한 시각으로 변환
function localDT_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})/);
  if (!m) return null;
  return Utilities.parseDate(`${m[1]}-${m[2]}-${m[3]} ${m[4]}:${m[5]}`, TZ, 'yyyy-MM-dd HH:mm');
}
function minutes_(a, b) { return a && b ? Math.floor((b.getTime() - a.getTime()) / 60000) : 0; }
// 시트 수식 주입 차단: =, +, -, @ 로 시작하는 입력은 글자로 저장
function safe_(v, max) {
  let t = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  if (max && t.length > max) t = t.slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
const LIMIT = { '고장현상': 1000, '원인': 1000, '재발방지대책': 1000, '점검포인트': 300, '교체부품': 300, '필요부품': 300 };
// 변경 기록(감사 로그)
function audit_(user, action, id, note) {
  try {
    const ss = ss_();
    let sh = ss.getSheetByName('변경로그');
    if (!sh) { sh = ss.insertSheet('변경로그'); sh.appendRow(['일시', '사용자', '작업', '신고ID', '내용']); sh.setFrozenRows(1); }
    sh.appendRow([fmt_(new Date()), safe_(user, 50), action, safe_(id, 20), safe_(note, 300)]);
  } catch (e) {}
}
function num_(v) { const n = parseFloat(String(v || '').replace(/,/g, '')); return isFinite(n) ? n : 0; }

/* ---------- 사용자·로그인 ---------- */
function approvedUsers_() {
  const t = table_('사용자');
  const ix = k => t.head.indexOf(k);
  return t.rows.map(x => x.r).filter(r => String(r[ix('이름')] || '').trim() &&
    /^(TRUE|Y|YES|1)$/i.test(String(r[ix('승인')] || '').trim()))
    .map(r => ({ name: String(r[ix('이름')]).trim(), role: String(r[ix('역할')] || '신고자').trim(),
      lang: String(r[ix('언어')] || 'KO').trim(), pin: ix('PIN') >= 0 ? String(r[ix('PIN')] || '').trim() : '' }));
}
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', s); }
  return s;
}
function sign_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())); }
function login_(req) {
  const name = String(req.name || '').trim(), pin = String(req.pin || '').trim();
  const cache = CacheService.getScriptCache(), key = 'fail_' + Utilities.base64EncodeWebSafe(name);
  const fails = +(cache.get(key) || 0);
  if (fails >= 10) return { ok: false, error: 'PIN을 여러 번 틀려 6시간 동안 로그인할 수 없습니다. 관리자에게 문의하세요.' };
  if (fails >= 5 && cache.get(key + '_t')) return { ok: false, error: 'PIN을 5회 틀려 10분간 로그인할 수 없습니다.' };
  const u = approvedUsers_().find(x => x.name === name);
  if (!u || !u.pin || u.pin !== pin) {
    cache.put(key, String(fails + 1), 21600);
    if (fails + 1 >= 5) cache.put(key + '_t', '1', 600);
    audit_(name || '(빈 이름)', '로그인 실패', '', '누적 ' + (fails + 1) + '회');
    return { ok: false, error: '이름 또는 PIN이 맞지 않습니다.' };
  }
  cache.remove(key); cache.remove(key + '_t');
  const exp = Date.now() + TOKEN_DAYS * 864e5;
  const payload = Utilities.base64EncodeWebSafe(JSON.stringify({ n: u.name, r: u.role, e: exp }), Utilities.Charset.UTF_8);
  return { ok: true, token: payload + '.' + sign_(payload), name: u.name, role: u.role, lang: u.lang };
}
function verify_(token) {
  if (!token) return null;
  const [p, s] = String(token).split('.');
  if (!p || !s || sign_(p) !== s) return null;
  try {
    const o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p)).getDataAsString('UTF-8'));
    if (o.e < Date.now()) return null;
    // 승인이 취소된 사용자는 즉시 차단
    const u = approvedUsers_().find(x => x.name === o.n);
    if (!u) return null;
    return { name: u.name, role: u.role };   // 역할은 시트의 현재 값 기준
  } catch (e) { return null; }
}

/* ---------- 기준정보 ---------- */
function meta_(me) {
  const eq = table_('설비마스터'), ty = table_('고장유형'), ac = table_('조치유형');
  return {
    ok: true, me,
    equipment: eq.rows.map(x => obj_(eq.head, x.r)).filter(o => o['설비코드'])
      .map(o => ({ code: o['설비코드'], group: o['설비군'], name: o['설비명'], grade: o['관리등급'], use: o['사용여부'] })),
    types: ty.rows.map(x => x.r).filter(r => r[0]).map(r => ({ code: r[0], ko: r[1], en: r[2], my: r[3] })),
    actions: ac.rows.map(x => x.r).filter(r => r[0]).map(r => ({ code: r[0], ko: r[1], en: r[2], my: r[3] })),
    users: approvedUsers_().map(u => ({ name: u.name, role: u.role }))
  };
}

/* ---------- 고장이력 조회 ---------- */
function rows_() {
  const t = table_('고장이력');
  return { t, list: t.rows.filter(x => String(x.r[0] || '').trim()).map(x => Object.assign(obj_(t.head, x.r), { _row: x.row })) };
}
function list_(req) {
  const { list } = rows_();
  let L = list;
  if (req.scope === 'open') L = L.filter(o => o['상태'] !== '완료');
  L.sort((a, b) => {
    const da = parseDT_(a['신고일시']), db = parseDT_(b['신고일시']);
    return (db ? db.getTime() : 0) - (da ? da.getTime() : 0);
  });
  const lim = Math.min(+req.limit || 500, 2000);
  return { ok: true, total: L.length, rows: L.slice(0, lim).map(o => { delete o._row; return o; }) };
}
function getOne_(id) {
  const o = rows_().list.find(x => x['신고ID'] === String(id || ''));
  if (!o) return { ok: false, error: '신고 건을 찾을 수 없습니다: ' + id };
  delete o._row;
  return { ok: true, row: o };
}

/* ---------- 사진 ---------- */
function folder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}
function savePhoto_(dataUrl, id, label) {
  const m = String(dataUrl || '').match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
  if (!m) throw new Error('사진 형식이 올바르지 않습니다.');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 6 * 1024 * 1024) throw new Error('사진이 너무 큽니다(6MB 초과).');
  const ext = m[1] === 'image/png' ? 'png' : m[1] === 'image/webp' ? 'webp' : 'jpg';
  const f = folder_().createFile(Utilities.newBlob(bytes, m[1], `${id}.${label}.${Utilities.formatDate(new Date(), TZ, 'HHmmss')}.${ext}`));
  return 'drive:' + f.getId();
}
// 'drive:<id>' 또는 AppSheet 경로('고장이력_Images/xxx.jpg')를 파일로 찾아 base64로 돌려줌
function photo_(ref) {
  ref = String(ref || '').trim();
  if (!ref) return { ok: false, error: '사진 없음' };
  // 고장이력에 기록된 사진만 열람 허용 (드라이브의 다른 파일 접근 차단)
  const known = rows_().list.some(o => ['사진1', '사진2', '사진3', '조치후사진'].some(k => o[k] === ref));
  if (!known) return { ok: false, error: '허용되지 않은 사진입니다.' };
  let file = null;
  if (ref.indexOf('drive:') === 0) file = DriveApp.getFileById(ref.slice(6));
  else {
    const cache = CacheService.getScriptCache(), ck = 'ph_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, ref));
    const hit = cache.get(ck);
    if (hit) file = DriveApp.getFileById(hit);
    else {
      const name = ref.split('/').pop();
      const it = DriveApp.searchFiles('title = "' + name.replace(/"/g, '\\"') + '" and trashed = false');
      if (it.hasNext()) { file = it.next(); cache.put(ck, file.getId(), 21600); }
    }
  }
  if (!file) return { ok: false, error: '사진 파일을 찾지 못했습니다: ' + ref };
  const b = file.getBlob();
  return { ok: true, mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

/* ---------- 신고 등록 ---------- */
function create_(me, req) {
  const d = req.data || {};
  const code = String(d['설비코드'] || '').trim(), type = String(d['고장유형'] || '').trim();
  const sym = safe_(d['고장현상'], LIMIT['고장현상']), stop = d['라인정지'] === 'Y' ? 'Y' : 'N';
  const photos = (req.photos || []).filter(Boolean).slice(0, 3);
  const err = [];
  if (!/^[A-Za-z0-9_-]{1,20}$/.test(code)) err.push('설비');
  if (!/^[A-Za-z0-9_-]{1,20}$/.test(type)) err.push('고장유형');
  if (sym.length < 5) err.push('고장현상(5자 이상)');
  if (!photos.length) err.push('사진 1장');
  if (err.length) { audit_(me.name, '신고 실패', '', '필수 입력 누락: ' + err.join(', ') + ' / ' + code); return { ok: false, error: '필수 입력: ' + err.join(', ') }; }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { t, list } = rows_();
    let id;
    do { id = Utilities.getUuid().replace(/-/g, '').slice(0, 8); } while (list.some(o => o['신고ID'] === id));
    const refs = photos.map((p, i) => savePhoto_(p, id, '사진' + (i + 1)));
    const now = new Date();
    const rec = { '신고ID': id, '신고일시': now, '설비코드': code, '고장유형': type, '라인정지': stop, '고장현상': sym,
      '사진1': refs[0] || '', '사진2': refs[1] || '', '사진3': refs[2] || '', '신고자': me.name, '상태': '대기',
      '정지시간(분)': 0, '수리시간(분)': 0, '정지_시간': 0, '정지_분': 0, '수리_시간': 0, '수리_분': 0, '부품없음': 'FALSE' };
    const row = t.head.map(k => rec[k] === undefined ? '' : rec[k]);
    const r = t.sh.getLastRow() + 1;
    t.sh.getRange(r, 1, 1, row.length).setValues([row]);
    fmtRow_(t, r);
    SpreadsheetApp.flush();
    audit_(me.name, '신고 등록', id, code + ' / ' + type);
    return getOne_(id);
  } finally { lock.releaseLock(); }
}
function fmtRow_(t, r) {
  DT_COLS.forEach(k => { const c = t.head.indexOf(k); if (c >= 0) t.sh.getRange(r, c + 1).setNumberFormat('yyyy-mm-dd hh:mm'); });
}

/* ---------- 수리 시작·완료 ---------- */
const EDIT = ['상태', '수리시작일시', '수리담당', '완료일시', '원인', '조치내용', '교체부품', '정지_시간', '정지_분', '수리_시간', '수리_분',
  '부품없음', '필요부품', '구매예정일', '점검포인트', '재발방지대책', '라인정지'];
function update_(me, req) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { t, list } = rows_();
    const cur = list.find(o => o['신고ID'] === String(req.id || ''));
    if (!cur) return { ok: false, error: '신고 건을 찾을 수 없습니다.' };
    const d = req.data || {}, n = Object.assign({}, cur);
    EDIT.forEach(k => { if (d[k] !== undefined) n[k] = safe_(d[k], LIMIT[k] || 200); });
    if (!['Y', 'N'].includes(n['라인정지'])) n['라인정지'] = cur['라인정지'];
    if (!['대기', '수리중', '완료'].includes(n['상태'])) return { ok: false, error: '상태 값 오류' };
    const rep = parseDT_(cur['신고일시']);
    const st = d['수리시작일시'] !== undefined ? localDT_(d['수리시작일시']) || parseDT_(d['수리시작일시']) : parseDT_(cur['수리시작일시']);
    const en = d['완료일시'] !== undefined ? localDT_(d['완료일시']) || parseDT_(d['완료일시']) : parseDT_(cur['완료일시']);
    if (n['상태'] === '수리중' && !String(n['수리담당'] || '').trim()) n['수리담당'] = me.name;
    // 필수·검증 (AppSheet 규칙과 동일)
    const err = [];
    if (['수리중', '완료'].includes(n['상태']) && !String(n['수리담당'] || '').trim()) err.push('수리담당');
    if (n['상태'] === '완료') {
      if (!String(n['원인'] || '').trim()) err.push('원인');
      if (!en) err.push('완료일시');
      else {
        if (rep && en < rep) err.push('완료일시가 신고일시보다 빠름');
        if (st && en < st) err.push('완료일시가 수리시작보다 빠름');
        const manRep = num_(n['수리_시간']) * 60 + num_(n['수리_분']);
        const manStop = num_(n['정지_시간']) * 60 + num_(n['정지_분']);
        if (st && manRep > minutes_(st, en) + 5) err.push('입력한 수리시간이 실제 경과시간보다 김');
        if (n['라인정지'] === 'Y' && manStop > minutes_(rep, en) + 5) err.push('입력한 정지시간이 실제 경과시간보다 김');
      }
    }
    if (err.length) return { ok: false, error: '확인 필요: ' + err.join(', ') };
    // 자동 집계 (AppSheet 앱 수식과 동일)
    const manStop = num_(n['정지_시간']) * 60 + num_(n['정지_분']);
    const manRep = num_(n['수리_시간']) * 60 + num_(n['수리_분']);
    n['정지시간(분)'] = n['라인정지'] !== 'Y' ? 0 : manStop > 0 ? manStop : en ? Math.max(0, minutes_(rep, en)) : 0;
    n['수리시간(분)'] = manRep > 0 ? manRep : en ? Math.max(0, minutes_(st || rep, en)) : 0;
    // 조치후 사진
    if (req.afterPhoto) n['조치후사진'] = savePhoto_(req.afterPhoto, cur['신고ID'], '조치후');
    const vals = t.head.map(k => {
      if (k === '수리시작일시') return st || '';
      if (k === '완료일시') return en || '';
      if (k === '신고일시') return rep || cur[k];
      const v = n[k] === undefined ? '' : n[k];
      return typeof v === 'string' ? safe_(v) : v;
    });
    t.sh.getRange(cur._row, 1, 1, vals.length).setValues([vals]);
    fmtRow_(t, cur._row);
    SpreadsheetApp.flush();
    audit_(me.name, '상태 변경', cur['신고ID'], cur['상태'] + ' → ' + n['상태']);
    return getOne_(cur['신고ID']);
  } finally { lock.releaseLock(); }
}

/* ---------- 신고 삭제 ---------- */
// 관리자: 모든 건 / 그 외: 본인이 신고한 '대기' 건만. 행은 지우고 내용은 변경로그에 남김
function delete_(me, req) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { t, list } = rows_();
    const cur = list.find(o => o['신고ID'] === String(req.id || ''));
    if (!cur) return { ok: false, error: '신고 건을 찾을 수 없습니다.' };
    const admin = me.role === '관리자';
    if (!admin && !(cur['신고자'] === me.name && cur['상태'] === '대기'))
      return { ok: false, error: '삭제 권한이 없습니다. (관리자 또는 본인이 신고한 대기 건만 삭제 가능)' };
    t.sh.deleteRow(cur._row);
    SpreadsheetApp.flush();
    audit_(me.name, '신고 삭제', cur['신고ID'], [cur['신고일시'], cur['설비코드'], cur['고장유형'], cur['상태'], cur['신고자'], cur['고장현상']].join(' / ') + (req.reason ? ' / 사유: ' + req.reason : ''));
    return { ok: true, id: cur['신고ID'] };
  } finally { lock.releaseLock(); }
}

/* ---------- 관리자용: 편집기에서 직접 실행 ---------- */
// 1) 사용자 시트에 PIN 열이 없으면 만들고, 비어 있는 승인 사용자에게 6자리 PIN 부여
function 관리_PIN발급() {
  const t = table_('사용자');
  let c = t.head.indexOf('PIN');
  if (c < 0) { c = t.head.length; t.sh.getRange(1, c + 1).setValue('PIN'); }
  t.sh.getRange(2, c + 1, Math.max(1, t.sh.getLastRow() - 1), 1).setNumberFormat('@');
  const ni = t.head.indexOf('이름');
  t.rows.forEach(x => {
    if (String(x.r[ni] || '').trim() && !String(x.r[c] || '').trim())
      t.sh.getRange(x.row, c + 1).setValue(String(Math.floor(100000 + Math.random() * 900000)));
  });
}
// 2) 권한 확인용: 편집기에서 한 번 실행하면 시트·드라이브 접근 승인 창이 뜸
function 관리_연결확인() {
  Logger.log(ss_().getName() + ' / 사진 폴더: ' + folder_().getName());
}

(function () {
const P = window.PCrypto, CFG = window.CONFIG;
const SENS = { 인물: ['연락처', '이메일', '주소'], 경조사: ['금액', '메모'], 만남기록: [], 수신함: [], 필드사전: [], 앱설정: [], 이력: [], 모임: [], 사진: ['사진'] };
const PERSON_F = ['이름', '영어이름', '소속', '직함', '관계', '알게 된 경로', '연락처', '이메일', '생일', '주소', '가족관계', '관심사/특징', '태그', '친밀도', '마지막 만남', '메모', '미분류'];
const $ = (s) => document.querySelector(s);
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const S = { dk: null, dkRaw: null, meta: null, db: null, queue: [], view: 'home', arg: null, hist: [], q: '', lastSync: '', busy: false };

// ---------- IndexedDB ----------
const idb = () => new Promise((res, rej) => { const r = indexedDB.open('people', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function kvGet(k) { const d = await idb(); return new Promise((res) => { const q = d.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => res(undefined); }); }
async function kvSet(k, v) { const d = await idb(); return new Promise((res, rej) => { const t = d.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = res; t.onerror = () => rej(t.error); }); }
async function kvDel(k) { const d = await idb(); return new Promise((res) => { const t = d.transaction('kv', 'readwrite'); t.objectStore('kv').delete(k); t.oncomplete = res; }); }

// ---------- 유틸 ----------
const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const addDays = (n) => { const d = new Date(); d.setDate(d.getDate() + n); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const nd = (s) => { const m = String(s || '').match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/); return m ? m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0') : String(s || ''); };
const tbl = (n) => S.db[n] || { headers: [], rows: [] };
const person = (id) => tbl('인물').rows.find((r) => r.ID === id);
function nextId(prefix, sheet) { const mx = tbl(sheet).rows.reduce((m, r) => Math.max(m, parseInt((r.ID || '').slice(1)) || 0), 0); return prefix + String(mx + 1).padStart(3, '0'); }
function banner(msg) { const b = $('#banner'); b.textContent = msg || ''; b.style.display = msg ? 'block' : 'none'; }

// ---------- 데이터 로드/저장(암호화 캐시) ----------
async function decryptDb(raw) {
  const db = {};
  for (const n of Object.keys(raw)) {
    const t = raw[n]; db[n] = { headers: t.headers, rows: [] };
    for (const r of t.rows) { const o = { ...r }; for (const h of t.headers) if (o[h] && P.isEnc(o[h])) o[h] = await P.decField(S.dk, o[h]); db[n].rows.push(o); }
  }
  return db;
}
async function saveCache() {
  await kvSet('cache', await P.encJSON(S.dk, S.db));
  await kvSet('queue', await P.encJSON(S.dk, S.queue));
}
async function loadCache() {
  const c = await kvGet('cache'), q = await kvGet('queue');
  S.db = c ? await P.decJSON(S.dk, c) : { 인물: { headers: [], rows: [] }, 만남기록: { headers: [], rows: [] }, 경조사: { headers: [], rows: [] }, 수신함: { headers: [], rows: [] }, 필드사전: { headers: [], rows: [] }, 이력: { headers: [], rows: [] }, 모임: { headers: [], rows: [] }, 사진: { headers: [], rows: [] } };
  S.queue = q ? await P.decJSON(S.dk, q) : [];
}
async function rowValues(sheet, o) {
  const hs = tbl(sheet).headers; const out = [];
  for (const h of hs) out.push(SENS[sheet].includes(h) ? await P.encField(S.dk, o[h] || '') : (o[h] || ''));
  return out;
}
async function sync() {
  if (S.busy) { S.again = true; return; } S.busy = true;
  try {
    banner('동기화 중…');
    const raw = await Sheets.load();
    S.db = await decryptDb(raw); applySens();
    try { const pt = tbl('인물'), need = ['즐겨찾기', '아바타', '성별'].filter((h) => pt.headers.length && !pt.headers.includes(h)); if (need.length) { pt.headers.push(...need); await Sheets.updateRow('인물', 1, pt.headers); } } catch (e) {}
    // 대기열 반영 (최신 데이터 위에)
    const ops = S.queue.slice();
    for (const op of ops) {
      const t = tbl(op.sheet);
      if (op.op === 'raw') { const cur = t.rows.find((r) => r._row === op.row); if (cur) { cur['상태'] = op.state; if (op.memo) cur['처리메모'] = cur['처리메모'] ? cur['처리메모'] + ' · ' + op.memo : op.memo; await Sheets.updateRow(op.sheet, cur._row, await rowValues(op.sheet, cur)); } S.queue.shift(); continue; }
      if (op.op === 'update') {
        const cur = t.rows.find((r) => r.ID === op.id); if (!cur) { S.queue.shift(); continue; }
        Object.assign(cur, op.fields); await Sheets.updateRow(op.sheet, cur._row, await rowValues(op.sheet, cur));
      } else {
        const o = { ...op.fields };
        if (op.sheet === '사진') { const ex = t.rows.find((r) => r.ID === o.ID); if (ex) { ex['사진'] = o['사진']; await Sheets.updateRow('사진', ex._row, await rowValues('사진', ex)); S.queue.shift(); continue; } }
        else if (t.rows.some((r) => r.ID === o.ID)) o.ID = nextId(o.ID[0], op.sheet);
        await Sheets.appendRow(op.sheet, await rowValues(op.sheet, o)); o._row = t.rows.length + 2; t.rows.push(o);
      }
      S.queue.shift();
    }
    S.lastSync = new Date().toLocaleString('ko-KR'); await kvSet('lastSync', S.lastSync);
    await saveCache(); S.lastOk = true; banner(''); render();
  } catch (e) { S.lastOk = false; banner('오프라인/동기화 실패: ' + e.message.slice(0, 80) + (S.queue.length ? ' (대기 ' + S.queue.length + '건)' : '')); }
  finally { S.busy = false; if (S.again) { S.again = false; sync(); } }
}
async function commit(sheet, kind, fields, id) {
  const t = tbl(sheet);
  if (kind === 'update') { const cur = t.rows.find((r) => r.ID === id); Object.assign(cur, fields); }
  else { t.rows.push({ ...fields, _row: t.rows.length + 2 }); }
  S.queue.push({ op: kind, sheet, id, fields: kind === 'update' ? fields : { ...fields } });
  await saveCache(); render();
  if (navigator.onLine) sync();
}

// ---------- 잠금/설정 ----------
const lockScreen = (html) => {
  $('#app').innerHTML = '<div class="lock">' + html + '</div>';
  const pws = document.querySelectorAll('.lock input[type=password]');
  if (pws.length) { const l = document.createElement('label'); l.style.cssText = 'display:flex;gap:8px;align-items:center;margin:0'; l.innerHTML = '<input type="checkbox" style="width:auto;min-height:0"> 입력한 글자 보이기';
    l.querySelector('input').onchange = (e) => pws.forEach((p) => (p.type = e.target.checked ? 'text' : 'password')); pws[pws.length - 1].insertAdjacentElement('afterend', l); }
};
async function boot() {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  S.meta = await kvGet('meta');
  S.lastSync = (await kvGet('lastSync')) || '';
  showLock();
}
async function showLock(msg) {
  S.dk = S.dkRaw = null; Sheets.clear();
  if (!S.meta) {
    lockScreen(IMG('logo-hero', 'logo', 'PEOPLEs') + '<div class="sub" style="text-align:center">처음 사용입니다. Google 계정으로 로그인해 시트에 연결합니다.</div><button class="btn b" id="first">Google 로그인하고 시작</button><div class="err" id="err"></div>');
    $('#first').onclick = firstRun; return;
  }
  const bio = await kvGet('bio'), last = (await kvGet('lastPw')) || 0;
  const bioOk = bio && Date.now() - last < CFG.PASSWORD_DAYS * 86400000;
  lockScreen(IMG('logo-hero', 'logo', 'PEOPLEs') + '<input id="pw" type="password" placeholder="비밀번호" autocomplete="off" autocapitalize="off" autocorrect="off" spellcheck="false">' +
    '<button class="btn b" id="go">잠금 해제</button>' + (bioOk ? '<button class="btn s b" id="bio">Face ID / 지문으로 열기</button>' : '') +
    '<button class="btn s b" id="rec">비밀번호를 잊었어요 (복구키)</button><div class="err" id="err">' + esc(msg || (bio && !bioOk ? '보안을 위해 비밀번호를 다시 입력해 주세요.' : '')) + '</div>');
  $('#go').onclick = () => tryPw($('#pw').value);
  $('#pw').addEventListener('keydown', (e) => { if (e.key === 'Enter') tryPw($('#pw').value); });
  if (bioOk) $('#bio').onclick = tryBio;
  $('#rec').onclick = recScreen;
}
async function afterUnlock(u, viaPw) {
  S.dk = u.dk; S.dkRaw = u.dkRaw; if (viaPw) await kvSet('lastPw', Date.now());
  await Sheets.bind({ load: async () => { const v = await kvGet('tok'); return v ? P.decJSON(S.dk, v) : null; }, save: async (o) => kvSet('tok', await P.encJSON(S.dk, o)) });
  await loadCache(); S.view = 'home'; S.hist = []; render(); armLock();
  if (navigator.onLine) { if (await Sheets.hasToken()) sync(); else banner('오프라인 데이터입니다. 최신 내용으로 갱신하려면 오른쪽 위 ⟳ 를 눌러 주세요.'); }
}
async function tryPw(pw) {
  const u = await P.unlock(S.meta, pw); if (!u) { $('#err').textContent = '비밀번호가 맞지 않습니다.'; return; }
  await afterUnlock(u, true);
}
async function recScreen() {
  lockScreen('<div class="big">복구키로 열기</div><input id="rk" placeholder="XXXX-XXXX-XXXX-XXXX-XXXX"><input id="np" type="password" placeholder="새 비밀번호 (8자 이상)"><button class="btn b" id="go">복구하고 열기</button><button class="btn s b" id="bk">돌아가기</button><div class="err" id="err"></div>');
  $('#bk').onclick = () => showLock();
  $('#go').onclick = async () => {
    const np = $('#np').value; if (np.length < 8) { $('#err').textContent = '새 비밀번호는 8자 이상'; return; }
    const u = await P.unlockRecovery(S.meta, $('#rk').value); if (!u) { $('#err').textContent = '복구키가 맞지 않습니다.'; return; }
    S.meta = await P.rewrapPassword(S.meta, u.dkRaw, np); await kvSet('meta', S.meta); await kvDel('bio');
    try { await saveMeta(); } catch (e) {} await afterUnlock(u, true);
  };
}
async function saveMeta() {
  const t = S.settings || tbl('앱설정'); const row = t.rows.find((r) => r['키'] === 'crypto');
  const val = JSON.stringify(S.meta);
  if (row) await Sheets.updateRow('앱설정', row._row, ['crypto', val]); else await Sheets.appendRow('앱설정', ['crypto', val]);
}
async function firstRun() {
  try {
    const raw = await Sheets.load(); const row = (raw['앱설정'].rows || []).find((r) => r['키'] === 'crypto');
    S.settings = raw['앱설정'];
    if (row) { S.meta = JSON.parse(row['값']); await kvSet('meta', S.meta); return showLock(); }
    lockScreen(IMG('char-laptop', 'cl', '') + '<div class="big" style="text-align:center">비밀번호 만들기</div><div class="sub">연락처·생일·가족·경조금 등 민감 정보를 이 비밀번호로 암호화합니다. 잊으면 복구키 없이는 복구할 수 없습니다.</div><input id="p1" type="password" placeholder="비밀번호 (8자 이상)"><input id="p2" type="password" placeholder="비밀번호 확인"><button class="btn b" id="mk">만들기</button><div class="err" id="err"></div>');
    $('#mk').onclick = async () => {
      const a = $('#p1').value; if (a.length < 8) return ($('#err').textContent = '8자 이상 입력하세요');
      if (a !== $('#p2').value) return ($('#err').textContent = '비밀번호가 서로 다릅니다');
      const s = await P.setup(a); S.meta = s.meta; await saveMeta(); await kvSet('meta', S.meta);
      lockScreen('<div class="big">복구키를 보관하세요</div><div class="sub">비밀번호를 잊었을 때 유일한 방법입니다. 종이에 적거나 안전한 곳에 보관하세요. 이 화면 이후에는 다시 볼 수 없습니다(설정에서 재발급 가능).</div><div class="card mono">' + esc(s.recovery) + '</div><label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="ck" style="width:auto"> 안전하게 보관했습니다</label><button class="btn b" id="ok">시작하기</button>');
      $('#ok').onclick = async () => { if (!$('#ck').checked) return; await afterUnlock({ dk: s.dk, dkRaw: s.dkRaw }, true); };
    };
  } catch (e) { $('#err').textContent = '연결 실패: ' + e.message; }
}
// 생체인증: WebAuthn으로 본인확인 후, 기기 전용 키로 감싼 DK를 해제 (비밀번호 대체 아님)
async function bioRegister() {
  if (!window.PublicKeyCredential) return alert('이 기기/브라우저는 생체인증을 지원하지 않습니다.');
  try {
    const cred = await navigator.credentials.create({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)), rp: { name: 'PEOPLEs' },
      user: { id: crypto.getRandomValues(new Uint8Array(16)), name: 'me', displayName: 'me' }, pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
      authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } });
    const dev = await crypto.subtle.generateKey({ name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, dev, S.dkRaw);
    await kvSet('bio', { id: cred.rawId, dev, iv, ct }); alert('생체인증이 등록되었습니다.'); render();
  } catch (e) { alert('등록 실패: ' + e.message); }
}
async function tryBio() {
  try {
    const b = await kvGet('bio');
    await navigator.credentials.get({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)), allowCredentials: [{ type: 'public-key', id: b.id }], userVerification: 'required', timeout: 60000 } });
    const raw = new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b.iv }, b.dev, b.ct));
    await afterUnlock({ dk: await P.importDK(raw, true), dkRaw: raw }, false);
  } catch (e) { $('#err').textContent = '생체인증 실패 — 비밀번호를 입력해 주세요.'; }
}
let lockTimer = null;
function armLock() {
  document.addEventListener('visibilitychange', () => {
    if (!S.dk) return;
    if (document.hidden) { const sec = parseInt(localStorage.getItem('autoLock') || '600'); lockTimer = setTimeout(() => showLock(), sec * 1000); }
    else if (lockTimer) { clearTimeout(lockTimer); lockTimer = null; }
  });
  window.addEventListener('online', () => S.dk && sync());
}

// ---------- 화면 ----------
function go(v, arg) { S.hist.push([S.view, S.arg]); S.view = v; S.arg = arg; render(); window.scrollTo(0, 0); }
function back() { const h = S.hist.pop(); if (h) { S.view = h[0]; S.arg = h[1]; } else S.view = 'home'; render(); }
function tab(v) { if (v === 'search') { S.focusSearch = true; v = 'people'; } S.hist = []; S.view = v; S.arg = null; render(); }
const IMG = (n, c, a) => '<img class="' + (c || '') + '" src="img/' + n + '.png" alt="' + (a || '') + '">';
const SVG = (d) => '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + d + '</svg>';
const ICO = {
  home: '<path d="M3 11l9-8 9 8v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>',
  users: '<circle cx="9" cy="8" r="3.2"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6"/><circle cx="17" cy="9" r="2.4"/><path d="M17 14c2.6 0 4.5 1.9 4.5 4.5"/>',
  cal: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
  inbox: '<path d="M3 13l3-8h12l3 8v6H3z M3 13h5l1 3h6l1-3h5"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M12 2v3M12 19v3M2 12h3M19 12h3M5 5l2 2M17 17l2 2M19 5l-2 2M7 17l-2 2"/>',
  star: '<path d="M12 3l2.7 5.6 6.1.9-4.4 4.3 1 6.1L12 17l-5.4 2.9 1-6.1L3.2 9.5l6.1-.9z"/>',
  edit: '<path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/>',
  plus: '<path d="M12 5v14M5 12h14"/>', back: '<path d="M15 5l-7 7 7 7"/>',
  sync: '<path d="M20 11a8 8 0 0 0-14-4M4 5v4h4M4 13a8 8 0 0 0 14 4M20 19v-4h-4"/>',
  building: '<rect x="5" y="3" width="10" height="18" rx="1"/><path d="M15 9h4v12h-4M8 7h4M8 11h4M8 15h4"/>',
  case: '<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2M3 13h18"/>',
  share: '<circle cx="6" cy="12" r="2.5"/><circle cx="18" cy="6" r="2.5"/><circle cx="18" cy="18" r="2.5"/><path d="M8.2 10.8l7.6-3.6M8.2 13.2l7.6 3.6"/>',
  flag: '<path d="M5 21V4M5 4h11l-2 4 2 4H5"/>',
  phone: '<path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2z"/>',
  mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/>',
  pin: '<path d="M12 21s7-6.2 7-11a7 7 0 0 0-14 0c0 4.8 7 11 7 11z"/><circle cx="12" cy="10" r="2.5"/>',
  chat: '<path d="M4 5h16v11H9l-5 4z"/>', tag: '<path d="M3 12V4h8l10 10-8 8z"/><circle cx="7.5" cy="8.5" r="1.2"/>', dot: '<circle cx="12" cy="12" r="3.5"/>',
  gift: '<rect x="3" y="9" width="18" height="12" rx="1"/><path d="M12 9v12M3 13h18M12 9c-3 0-5-1-5-3s3-2.5 5 1c2-3.5 5-3 5-1s-2 3-5 3z"/>'
};
const FIELD_ICO = { 소속: 'building', 직함: 'case', 관계: 'share', '알게 된 경로': 'flag', 연락처: 'phone', 이메일: 'mail', 생일: 'gift', 주소: 'pin', 가족관계: 'users', '관심사/특징': 'tag', 태그: 'tag', '마지막 만남': 'cal', 친밀도: 'star', 메모: 'chat' };
const tagsOf = (p) => (p['태그'] || '').split(',').map((s) => s.trim()).filter(Boolean);
const isFav = (p) => !!String(p['즐겨찾기'] || '').trim();
const MALE = ['01', '03', '04', '07'], FEMALE = ['02', '05', '06', '08'], ALLAV = ['01', '02', '03', '04', '05', '06', '07', '08'];
const poolOf = (g) => (g === '남' ? MALE : g === '여' ? FEMALE : ALLAV);
function avatarNo(p) { const a = String(p['아바타'] || '').padStart(2, '0'); if (/^0[1-8]$/.test(a)) return a; const pool = poolOf(String(p['성별'] || '').trim()); let s = 0; for (const c of String(p.ID || p['이름'] || '')) s += c.charCodeAt(0); return pool[s % pool.length]; }
const pickerHtml = (g, cur) => poolOf(g).map((n) => '<button type="button" data-act="pickAv" data-v="' + n + '" class="' + (cur === n ? 'on' : '') + '"><div class="av">' + IMG('avatar-' + n) + '</div></button>').join('');
const photoOf = (p) => { if (!p || !p.ID) return ''; const r = tbl('사진').rows.find((x) => x.ID === p.ID); return r && /^data:image\//.test(r['사진'] || '') ? r['사진'] : ''; };
const avImg = (p) => { const ph = photoOf(p); return ph ? '<img class="ph" src="' + ph + '" alt="">' : IMG('avatar-' + avatarNo(p)); };
const avatar = (p, size) => '<div class="av ' + size + '">' + avImg(p) + '</div>';
async function setPhoto(pid, data) {
  const t = tbl('사진'); if (!t.headers.length) t.headers = ['ID', '사진'];
  const ex = t.rows.find((r) => r.ID === pid);
  if (ex) { if ((ex['사진'] || '') !== data) await commit('사진', 'update', { '사진': data }, pid); }
  else if (data) await commit('사진', 'append', { ID: pid, '사진': data }, pid);
}
function phPrev(a, cur) { const ph = a.photo !== undefined ? a.photo : photoOf(cur); return ph ? '<img class="ph" src="' + ph + '" alt="">' : IMG('avatar-' + avatarNo(cur)); }
function openCrop(file) {
  const url = URL.createObjectURL(file), img = new Image();
  img.onerror = () => { URL.revokeObjectURL(url); alert('이미지를 열 수 없습니다.'); };
  img.onload = () => {
    const V = 280, W = img.naturalWidth, H = img.naturalHeight, minSc = V / Math.min(W, H);
    let sc = minSc, ox = (V - W * sc) / 2, oy = (V - H * sc) / 2;
    const ov = document.createElement('div'); ov.className = 'crop';
    ov.innerHTML = '<div class="cbox"><div style="color:#fff;font-size:14px">끌어서 위치를, 막대로 크기를 맞추세요</div><div class="cv"><canvas id="cc" width="280" height="280"></canvas><div class="ring"></div></div><input type="range" id="cz" min="100" max="400" value="100"><div><button class="btn" id="cok">사용</button><button class="btn s" id="cno">취소</button></div></div>';
    document.body.appendChild(ov);
    const cv = ov.querySelector('#cc'), g = cv.getContext('2d');
    const clamp = () => { ox = Math.min(0, Math.max(V - W * sc, ox)); oy = Math.min(0, Math.max(V - H * sc, oy)); };
    const draw = () => { clamp(); g.fillStyle = '#fff'; g.fillRect(0, 0, V, V); g.drawImage(img, ox, oy, W * sc, H * sc); };
    draw(); let drag = null;
    cv.onpointerdown = (e) => { drag = { x: e.clientX, y: e.clientY, ox, oy }; try { cv.setPointerCapture(e.pointerId); } catch (x) {} };
    cv.onpointermove = (e) => { if (!drag) return; ox = drag.ox + (e.clientX - drag.x); oy = drag.oy + (e.clientY - drag.y); draw(); };
    cv.onpointerup = cv.onpointercancel = () => (drag = null);
    ov.querySelector('#cz').oninput = (e) => { const cx = (V / 2 - ox) / sc, cy = (V / 2 - oy) / sc; sc = minSc * e.target.value / 100; ox = V / 2 - cx * sc; oy = V / 2 - cy * sc; draw(); };
    const close = () => { ov.remove(); URL.revokeObjectURL(url); };
    ov.querySelector('#cno').onclick = close;
    ov.querySelector('#cok').onclick = () => {
      const out = document.createElement('canvas'); out.width = out.height = 240; const k = 240 / V;
      out.getContext('2d').drawImage(img, ox * k, oy * k, W * sc * k, H * sc * k);
      let q = 0.82, d = out.toDataURL('image/jpeg', q); while (d.length > 30000 && q > 0.3) { q -= 0.1; d = out.toDataURL('image/jpeg', q); }
      S.arg.photo = d; const pv = $('#phprev'); if (pv) pv.innerHTML = '<img class="ph" src="' + d + '" alt="">'; close();
    };
  };
  img.src = url;
}
const BADGE = (t) => (/골프/.test(t) ? 'badge-flag' : /파트너/.test(t) ? 'badge-heart' : /vip/i.test(t) ? 'badge-crown' : '');
const tagChip = (t) => '<span class="tag">' + (BADGE(t) ? IMG(BADGE(t)) : '') + esc(t) + '</span>';
function shell(title, body, canBack, o) {
  o = o || {};
  const pend = S.queue.length ? ' <span class="tag">대기 ' + S.queue.length + '</span>' : '';
  const nin = pendingIn().length;
  const on = (v) => S.view === v || (v === 'people' && S.view === 'person') || (v === 'meetings' && (S.view === 'meeting' || S.view === 'group')) || (v === 'inbox' && S.view === 'inboxProc');
  const nav = [['home', '홈', 'home'], ['people', '사람들', 'users'], ['meetings', '만남', 'cal'], ['inbox', '수신함', 'inbox'], ['settings', '설정', 'settings']]
    .map(([v, l, ic]) => '<button data-act="tab" data-v="' + v + '" class="' + (on(v) ? 'on' : '') + '">' + SVG(ICO[ic]) + l + (v === 'inbox' && nin ? '<span class="bd">' + nin + '</span>' : '') + '</button>').join('');
  $('#app').innerHTML = '<header>' + (canBack ? '<button data-act="back" aria-label="뒤로">' + SVG(ICO.back) + '</button>' : '') + '<h1>' + (o.icon ? IMG(o.icon) : '') + esc(title) + pend + '</h1>' + (o.right || '') +
    '<button data-act="sync" aria-label="동기화">' + SVG(ICO.sync) + '</button></header><main>' + body + '</main><nav>' + nav + '</nav>';
}
function render() {
  if (!S.dk) return;
  const v = S.view;
  if (v === 'home') home(); else if (v === 'people') people(); else if (v === 'person') personView(S.arg); else if (v === 'schedule') schedule(); else if (v === 'meetings') meetingsList(); else if (v === 'group') groupView(S.arg); else if (v === 'review') reviewView();
  else if (v === 'form') form(S.arg); else if (v === 'inbox') inbox(); else if (v === 'inboxProc') inboxProc(S.arg); else if (v === 'misc') misc(); else if (v === 'settings') settings();
  else if (v === 'meeting') meetingView(S.arg);
}
const plink = (id, name) => '<a class="tag" data-act="person" data-id="' + esc(id) + '" href="#">' + esc(name) + '</a>';
function meetingCard(m) {
  const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean), p0 = person(ids[0]);
  return '<div class="pl" data-act="meeting" data-id="' + esc(m.ID) + '">' + (p0 ? avatar(p0, 'm') : '<div class="av m"></div>') + '<div><div class="nm" style="font-size:15px">' + esc(m['제목']) + '</div><div class="sub">' + esc(nd(m['날짜'])) + ' · ' + esc([m['장소'], m['참석자명']].filter(Boolean).join(' · ')) + '</div></div></div>';
}
function briefCards(soon) {
  return soon.map((m) => {
    const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
    return '<div class="box"><div style="font-weight:700">' + esc(m.d) + ' ' + esc(m['제목']) + '</div><div class="sub">' + esc(m['장소']) + '</div>' +
      ids.map((i) => { const p = person(i); if (!p) return ''; const last = lastMeet(i, m.ID);
        return '<div style="margin-top:8px">' + plink(i, p['이름']) + ' <span class="sub">' + esc([p['소속'], p['직함']].filter(Boolean).join(' ')) + '</span>' +
          (last ? '<div class="sub pre">지난 만남 ' + esc(nd(last['날짜'])) + ' ' + esc(last['제목']) + '</div>' + (last['다음에 물어볼 것'] ? '<div class="call" style="margin:6px 0"><b>' + IMG('badge-flag') + '다음에 물어볼 것</b>' + esc(last['다음에 물어볼 것']) + '</div>' : '') : '') + '</div>'; }).join('') + '</div>';
  }).join('');
}
function home() {
  const ms = tbl('만남기록').rows.map((m) => ({ ...m, d: nd(m['날짜']) }));
  const t = today(), tm = addDays(1);
  const soon = ms.filter((m) => m.d === t || m.d === tm).sort((a, b) => a.d.localeCompare(b.d));
  const pend = pendingIn().length;
  let h = IMG('logo-hero', 'logo', 'PEOPLEs') + '<div class="grid">' + [['people', 'menu-people', '사람들'], ['meetings', 'menu-meeting', '만남'], ['schedule', 'menu-schedule', '일정'], ['search', 'menu-search', '검색'], ['inbox', 'menu-inbox', '수신함'], ['settings', 'menu-settings', '설정']]
    .map(([v, im, l]) => '<button class="mb" data-act="tab" data-v="' + v + '">' + (v === 'inbox' && pend ? '<span class="bd">' + pend + '</span>' : '') + IMG(im) + l + '</button>').join('') + '</div>';
  if (pend) h += '<div class="call" data-act="tab" data-v="inbox" style="cursor:pointer"><b>' + IMG('badge-flag') + '수신함 ' + pend + '건</b>정리하지 않은 메모가 있어요. 눌러서 처리하세요</div>';
  if (soon.length) h += '<div class="box"><h3>오늘·내일 만남</h3>' + briefCards(soon) + '</div>';
  const nowD = new Date(), mo = nowD.getMonth() + 1;
  if (mo >= 11 || mo <= 1) { const ry = mo <= 1 ? nowD.getFullYear() - 1 : nowD.getFullYear(); h += '<div class="call" data-act="review" data-v="' + ry + '" style="cursor:pointer"><b>' + IMG('badge-crown') + ry + ' 결산</b>올해 만남·경조사 요약 보기</div>'; }
  h += '<div class="sub" style="margin:8px 4px;text-align:center">마지막 동기화: ' + esc(S.lastSync || '없음') + '</div>';
  shell('', h);
}
function lastMeet(pid, excludeId) {
  return tbl('만남기록').rows.filter((m) => m.ID !== excludeId && (m['참석자ID'] || '').split(',').map((s) => s.trim()).includes(pid) && nd(m['날짜']) <= today())
    .sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜'])))[0];
}
function upcomingBirthdays() {
  const out = [], now = new Date(); now.setHours(0, 0, 0, 0);
  let lmap = null;
  const lunarOf = () => { if (lmap) return lmap; lmap = {}; const f = new Intl.DateTimeFormat('en-u-ca-chinese', { month: 'numeric', day: 'numeric' });
    for (let k = 0; k <= 30; k++) { const d = new Date(now); d.setDate(now.getDate() + k); d.setHours(12); const m = f.format(d).match(/^(\d+)\/(\d+)$/); if (m) lmap[+m[1] + '-' + +m[2]] = { d, k }; } return lmap; };
  for (const p of tbl('인물').rows) {
    const raw = String(p['생일'] || ''); const lunar = /음/.test(raw);
    const m = raw.replace(/음력|\(음\)|음/g, '').match(/(?:(\d{4})\D+)?(\d{1,2})\D+(\d{1,2})/); if (!m) continue;
    if (lunar) { let hit; try { hit = lunarOf()[+m[2] + '-' + +m[3]]; } catch (e) {} if (hit) out.push({ p, lunar: true, lm: m[2] + '/' + m[3], md: (hit.d.getMonth() + 1) + '/' + hit.d.getDate(), d: hit.k }); continue; }
    let d = new Date(now.getFullYear(), +m[2] - 1, +m[3]); if (d < now) d = new Date(now.getFullYear() + 1, +m[2] - 1, +m[3]);
    const diff = Math.round((d - now) / 86400000); if (diff <= 30) out.push({ p, md: m[2] + '/' + m[3], d: diff });
  }
  return out.sort((a, b) => a.d - b.d);
}
function people() {
  const q = S.q.trim().toLowerCase(), all = tbl('인물').rows, tf = S.tagf || '';
  const cnt = {}; all.forEach((p) => tagsOf(p).forEach((t) => (cnt[t] = (cnt[t] || 0) + 1)));
  const top = Object.entries(cnt).sort((a, b) => b[1] - a[1]).slice(0, 8), favN = all.filter(isFav).length;
  const rows = all.filter((p) => (!q || ['이름', '영어이름', '소속', '직함', '관계', '관심사/특징', '태그', '메모'].some((h) => String(p[h] || '').toLowerCase().includes(q))) &&
    (!tf || (tf === '★' ? isFav(p) : tagsOf(p).includes(tf)))).sort((a, b) => (isFav(b) ? 1 : 0) - (isFav(a) ? 1 : 0));
  const chip = (v, l) => '<button class="chip' + (tf === v ? ' on' : '') + '" data-act="tagf" data-v="' + esc(v) + '">' + esc(l) + '</button>';
  shell('사람들', '<input id="q" placeholder="이름, 소속, 특징, 태그…" value="' + esc(S.q) + '"><div class="chips">' + chip('', '전체 ' + all.length) + (favN ? chip('★', '★ 즐겨찾기 ' + favN) : '') + top.map(([t, n]) => chip(t, t + ' ' + n)).join('') + '</div><div>' +
    (rows.map((p) => '<div class="pl" data-act="person" data-id="' + esc(p.ID) + '">' + avatar(p, 's') + '<div><div class="nm">' + esc(p['이름']) + ' <span class="sub">' + esc(p['영어이름']) + '</span></div><div class="sub">' + esc([p['소속'], p['직함']].filter(Boolean).join(' · ') || p['관계'] || '') + '</div></div>' +
      (isFav(p) ? '<span class="st">' + SVG(ICO.star) + '</span>' : '') + '</div>').join('') || '<div class="sub" style="padding:14px 0">결과 없음</div>') + '</div>',
    false, { icon: 'menu-people', right: '<button data-act="newPerson" aria-label="새 인물">' + SVG(ICO.plus) + '</button>' });
  const i = $('#q'); i.oninput = () => { S.q = i.value; const pos = i.selectionStart; people(); const j = $('#q'); j.focus(); j.setSelectionRange(pos, pos); };
  if (S.focusSearch) { S.focusSearch = false; i.focus(); }
}
function schedule() {
  const tb = S.stab || 'soon', t = today(), tm = addDays(1), lim = addDays(30);
  const ms = tbl('만남기록').rows.map((m) => ({ ...m, d: nd(m['날짜']) }));
  let h = '<div class="seg" style="margin-top:6px">' + [['soon', '오늘·내일 만남'], ['bday', '다가오는 생일'], ['change', '최근 변화']].map(([k, l]) => '<button data-act="stab" data-v="' + k + '" class="' + (tb === k ? 'on' : '') + '">' + l + '</button>').join('') + '</div>';
  if (tb === 'soon') {
    const soon = ms.filter((m) => m.d === t || m.d === tm).sort((a, b) => a.d.localeCompare(b.d)), up = ms.filter((m) => m.d > tm && m.d <= lim).sort((a, b) => a.d.localeCompare(b.d));
    h += '<div style="margin-top:12px">' + (soon.length ? briefCards(soon) : '<div class="sub" style="padding:10px 0">오늘·내일 예정된 만남이 없습니다.</div>') + '</div><div class="box"><h3>앞으로 30일 약속</h3>' + (up.map(meetingCard).join('') || '<div class="sub">없음</div>') + '</div>';
  } else if (tb === 'change') {
    const lim90 = addDays(-90), chg = tbl('이력').rows.filter((r) => ['소속', '직함'].includes(r['항목']) && r['새 값'] && nd(r['기록일']) >= lim90).sort((x, y) => nd(y['기록일']).localeCompare(nd(x['기록일'])));
    h += '<div class="sub" style="padding:10px 0 4px">최근 90일 동안 소속·직함이 바뀐 사람입니다. 연락할 좋은 구실이 됩니다.</div>' + (chg.map((r) => { const p = tbl('인물').rows.find((x) => x.ID === r['ID'] || x['이름'] === r['이름']);
      return '<div class="pl"' + (p ? ' data-act="person" data-id="' + esc(p.ID) + '"' : '') + '>' + (p ? avatar(p, 's') : '<div class="av s"></div>') + '<div><div class="nm">' + esc(r['이름']) + '</div><div class="sub">' + esc(r['항목']) + ': ' + esc(r['이전 값'] || '-') + ' → <b style="color:var(--pri)">' + esc(r['새 값']) + '</b></div></div><span class="sub">' + esc(nd(r['기록일'])) + '</span></div>'; }).join('') || '<div class="sub" style="padding:14px 0">최근 90일 안에 변화 기록이 없습니다.</div>');
  } else {
    const bd = upcomingBirthdays();
    h += '<div class="dec" style="justify-content:space-between">' + IMG('deco-gift') + IMG('deco-birthday') + IMG('deco-gift') + '</div>' +
      (bd.map((b) => '<div class="pl" data-act="person" data-id="' + esc(b.p.ID) + '">' + avatar(b.p, 's') + '<div><div class="nm">' + esc(b.p['이름']) + '</div><div class="sub">' + (b.lunar ? '음력 ' + esc(b.lm) + ' → ' : '') + esc(b.md) + '</div></div><b style="color:var(--pri)">' + (b.d ? 'D-' + b.d : '오늘') + '</b></div>').join('') || '<div class="sub" style="padding:14px 0">30일 안에 생일이 없습니다.</div>');
  }
  shell('일정', h, false, { icon: 'menu-schedule' });
}
// ---------- 모임 · 경조사 · 변화 · 결산 ----------
const memIds = (g) => String(g['멤버ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
const groupMeetings = (id) => tbl('만남기록').rows.filter((m) => m['모임ID'] === id).sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜'])));
const won = (n) => Number(n || 0).toLocaleString() + '원';
const camt = (c) => parseInt(String(c['금액'] || '').replace(/\D/g, '')) || 0;
const ckind = (c) => (/받/.test(c['구분'] || '') ? 'in' : /보|지출/.test(c['구분'] || '') ? 'out' : '');
function cerStats(rows) { const r = { out: 0, inn: 0, no: 0, ni: 0 }; for (const c of rows) { const k = ckind(c), a = camt(c); if (k === 'out') { r.out += a; r.no++; } else if (k === 'in') { r.inn += a; r.ni++; } } return r; }
const cerBox = (s) => '<div class="box" style="display:flex;text-align:center;gap:6px"><div style="flex:1"><div class="sub">보낸 ' + s.no + '건</div><b>' + won(s.out) + '</b></div><div style="flex:1"><div class="sub">받은 ' + s.ni + '건</div><b>' + won(s.inn) + '</b></div><div style="flex:1"><div class="sub">차액(보냄−받음)</div><b style="color:' + (s.out - s.inn > 0 ? 'var(--warn)' : 'var(--pri)') + '">' + (s.out - s.inn > 0 ? '+' : '') + won(s.out - s.inn) + '</b></div></div>';
function groupsHtml() {
  const gs = tbl('모임').rows;
  return (gs.map((g) => {
    const ids = memIds(g), ms = groupMeetings(g.ID), last = ms.find((m) => nd(m['날짜']) <= today());
    return '<div class="box" data-act="group" data-id="' + esc(g.ID) + '" style="cursor:pointer"><div style="display:flex;gap:12px;align-items:center"><div class="stack">' + ids.slice(0, 5).map((i) => person(i) ? avatar(person(i), 'm') : '').join('') + '</div><div style="min-width:0"><div class="nm">' + esc(g['이름']) + '</div><div class="sub">멤버 ' + ids.length + '명 · ' + (last ? '마지막 ' + esc(nd(last['날짜'])) : '모임 기록 없음') + (g['다음 모임'] ? ' · 다음 ' + esc(g['다음 모임']) : '') + '</div></div></div></div>';
  }).join('') || '<div class="sub" style="padding:14px 0">모임이 없습니다. 위의 + 버튼으로 만드세요.</div>');
}
function cerHtml() {
  const all = tbl('경조사').rows, yr = String(new Date().getFullYear()), cur = all.filter((c) => nd(c['날짜']).startsWith(yr));
  const per = {}; for (const c of all) { const k = c['인물ID'] || c['인물명']; (per[k] = per[k] || { name: c['인물명'], id: c['인물ID'], rows: [] }).rows.push(c); }
  const list = Object.values(per).map((x) => ({ ...x, s: cerStats(x.rows) })).sort((a, b) => Math.abs(b.s.out - b.s.inn) - Math.abs(a.s.out - a.s.inn));
  const recent = all.slice().sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜']))).slice(0, 30);
  return '<div class="card"><h3>' + yr + '년</h3>' + cerBox(cerStats(cur)) + '</div><div class="card"><h3>전체</h3>' + cerBox(cerStats(all)) + '</div>' +
    '<div class="card"><h3>사람별 주고받기</h3>' + (list.map((x) => { const p = person(x.id); return '<div class="pl"' + (p ? ' data-act="person" data-id="' + esc(p.ID) + '"' : '') + '>' + (p ? avatar(p, 'm') : '<div class="av m"></div>') + '<div><div class="nm" style="font-size:15px">' + esc(x.name) + '</div><div class="sub">보냄 ' + won(x.s.out) + ' · 받음 ' + won(x.s.inn) + '</div></div><b style="color:' + (x.s.out - x.s.inn > 0 ? 'var(--warn)' : 'var(--pri)') + '">' + (x.s.out - x.s.inn > 0 ? '+' : '') + (x.s.out - x.s.inn).toLocaleString() + '</b></div>'; }).join('') || '<div class="sub">기록이 없습니다.</div>') + '</div>' +
    '<div class="card"><h3>최근 내역</h3>' + (recent.map((c) => '<div class="row"><span class="sub" style="width:84px">' + esc(nd(c['날짜'])) + '</span><span>' + esc(c['인물명']) + ' · ' + esc(c['내용']) + '<div class="sub">' + esc([c['구분'], camt(c) ? won(camt(c)) : '', c['참석 여부']].filter(Boolean).join(' · ')) + '</div></span></div>').join('') || '<div class="sub">없음</div>') + '</div>';
}
function meetingsList() {
  const tb = S.mtab || 'meet', t = today(), ms = tbl('만남기록').rows.map((m) => ({ ...m, d: nd(m['날짜']) }));
  let h = '<div class="seg" style="margin-top:6px">' + [['meet', '만남'], ['group', '모임'], ['cer', '경조사']].map(([k, l]) => '<button data-act="mtab" data-v="' + k + '" class="' + (tb === k ? 'on' : '') + '">' + l + '</button>').join('') + '</div>';
  if (tb === 'meet') {
    const up = ms.filter((m) => m.d > t).sort((a, b) => a.d.localeCompare(b.d)), past = ms.filter((m) => m.d <= t).sort((a, b) => b.d.localeCompare(a.d));
    h += (up.length ? '<div class="card"><h3>예정</h3>' + up.map(meetingCard).join('') + '</div>' : '') + '<div class="card"><h3>지난 만남</h3>' + (past.map(meetingCard).join('') || '<div class="sub">기록이 없습니다.</div>') + '</div>';
  } else if (tb === 'group') h += '<div style="margin-top:12px">' + groupsHtml() + '</div>';
  else h += cerHtml();
  shell('만남', h, false, { icon: 'menu-meeting', right: tb === 'meet' ? '<button data-act="newMeet" aria-label="새 만남">' + SVG(ICO.plus) + '</button>' : tb === 'group' ? '<button data-act="newGroup" aria-label="새 모임">' + SVG(ICO.plus) + '</button>' : '' });
}
function groupView(id) {
  const g = tbl('모임').rows.find((x) => x.ID === id); if (!g) return shell('모임', '없는 모임입니다', true);
  const ids = memIds(g), ms = groupMeetings(id), t = today(), last = ms.find((m) => nd(m['날짜']) <= t);
  let nxt = g['다음 모임'] || ''; const per = parseInt(g['정기 주기(개월)']) || 0;
  if (!nxt && per && last) { const d = new Date(nd(last['날짜']) + 'T12:00:00'); d.setMonth(d.getMonth() + per); nxt = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') + ' (추정)'; }
  const names = ids.map((i) => (person(i) || {})['이름']).filter(Boolean).join(', ');
  shell(g['이름'], (g['설명'] ? '<div class="sub" style="margin:10px 0">' + esc(g['설명']) + '</div>' : '') +
    '<div class="box" style="display:flex;text-align:center;gap:6px"><div style="flex:1"><div class="sub">멤버</div><b>' + ids.length + '명</b></div><div style="flex:1"><div class="sub">모임 기록</div><b>' + ms.length + '회</b></div><div style="flex:1"><div class="sub">마지막</div><b>' + (last ? esc(nd(last['날짜'])) : '-') + '</b></div></div>' +
    (nxt ? '<div class="call"><b>' + IMG('badge-flag') + '다음 모임</b>' + esc(nxt) + '</div>' : '') +
    '<div class="card"><h3>멤버</h3>' + ids.map((i) => person(i) ? '<div class="pl" data-act="person" data-id="' + esc(i) + '">' + avatar(person(i), 's') + '<div><div class="nm" style="font-size:15px">' + esc(person(i)['이름']) + '</div><div class="sub">' + esc([person(i)['소속'], person(i)['직함']].filter(Boolean).join(' · ')) + '</div></div></div>' : '').join('') + '</div>' +
    '<div class="card"><h3>모임 기록</h3>' + (ms.map(meetingCard).join('') || '<div class="sub">아직 없습니다.</div>') + '</div>' + (g['메모'] ? '<div class="box"><h3>메모</h3><div class="pre">' + esc(g['메모']) + '</div></div>' : '') +
    '<button class="btn" data-act="newGroupMeeting" data-id="' + esc(id) + '" data-names="' + esc(names) + '">+ 모임 기록</button><button class="btn s" data-act="edit" data-sheet="모임" data-id="' + esc(id) + '">편집</button>', true);
}
function reviewView() {
  const y = S.ry || new Date().getFullYear(), ys = String(y), t = today();
  const all = tbl('만남기록').rows.map((m) => ({ ...m, d: nd(m['날짜']) })).filter((m) => m.d <= t);
  const ms = all.filter((m) => m.d.startsWith(ys));
  const cnt = {}, month = Array(12).fill(0);
  for (const m of ms) { month[+m.d.slice(5, 7) - 1]++; for (const i of String(m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean)) cnt[i] = (cnt[i] || 0) + 1; }
  const ids = Object.keys(cnt), top = ids.sort((a, b) => cnt[b] - cnt[a]).slice(0, 5);
  const first = {}; for (const m of all) for (const i of String(m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean)) if (!first[i] || m.d < first[i]) first[i] = m.d;
  const fresh = ids.filter((i) => (first[i] || '').startsWith(ys) && person(i));
  const lastMet = {}; for (const m of all) for (const i of String(m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean)) if (!lastMet[i] || m.d > lastMet[i]) lastMet[i] = m.d;
  const missed = tbl('인물').rows.filter((p) => lastMet[p.ID] && lastMet[p.ID] < ys + '-01-01' && !cnt[p.ID] && !/가족/.test(p['관계'] || '')).sort((a, b) => (parseInt(b['친밀도']) || 0) - (parseInt(a['친밀도']) || 0) || lastMet[b.ID].localeCompare(lastMet[a.ID])).slice(0, 8);
  const cs = tbl('경조사').rows.filter((c) => nd(c['날짜']).startsWith(ys)), st = cerStats(cs);
  const chg = tbl('이력').rows.filter((r) => ['소속', '직함'].includes(r['항목']) && nd(r['기록일']).startsWith(ys) && r['새 값']).length;
  const gcount = tbl('모임').rows.map((g) => ({ g, n: groupMeetings(g.ID).filter((m) => nd(m['날짜']).startsWith(ys) && nd(m['날짜']) <= t).length })).filter((x) => x.n);
  const mx = Math.max(1, ...month), big = (n, l) => '<div class="box" style="flex:1;text-align:center;margin:6px 4px"><div style="font-size:26px;font-weight:800;color:var(--pri)">' + n + '</div><div class="sub">' + l + '</div></div>';
  const best = month.indexOf(Math.max(...month));
  shell(ys + ' 결산', '<div style="display:flex;align-items:center;justify-content:center;gap:16px;margin:8px 0"><button class="chip" data-act="ry" data-v="-1">‹</button><b style="font-size:18px">' + ys + '년</b><button class="chip" data-act="ry" data-v="1">›</button></div>' +
    '<div class="dec" style="justify-content:space-between">' + IMG('deco-gift') + '<div style="text-align:center"><div class="sub">올해 나는</div><div style="font-size:20px;font-weight:800">' + ids.length + '명을 ' + ms.length + '번 만났어요</div></div>' + IMG('deco-birthday') + '</div>' +
    '<div style="display:flex;margin:0 -4px">' + big(ms.length, '만남') + big(ids.length, '만난 사람') + big(fresh.length, '새로 만난 사람') + '</div>' +
    (ms.length ? '<div class="card"><h3>월별 만남 (가장 많은 달: ' + (best + 1) + '월)</h3><div class="bars">' + month.map((n) => '<div style="height:' + Math.round((n / mx) * 100) + '%"><b>' + (n || '') + '</b></div>').join('') + '</div><div class="bl">' + month.map((n, i) => '<span>' + (i + 1) + '</span>').join('') + '</div></div>' : '') +
    '<div class="card"><h3>가장 자주 만난 사람 TOP 5</h3>' + (top.map((i, k) => person(i) ? '<div class="pl" data-act="person" data-id="' + esc(i) + '"><b style="width:18px;color:var(--pri)">' + (k + 1) + '</b>' + avatar(person(i), 'm') + '<div><div class="nm" style="font-size:15px">' + esc(person(i)['이름']) + '</div><div style="background:var(--ac);border-radius:6px;height:8px;margin-top:4px"><div style="width:' + Math.round(cnt[i] / cnt[top[0]] * 100) + '%;background:var(--pri);height:8px;border-radius:6px"></div></div></div><b>' + cnt[i] + '회</b></div>' : '').join('') || '<div class="sub">기록이 없습니다.</div>') + '</div>' +
    (fresh.length ? '<div class="card"><h3>올해 새로 만난 사람</h3>' + fresh.map((i) => plink(i, person(i)['이름'])).join('') + '</div>' : '') +
    (missed.length ? '<div class="card"><h3>올해는 못 만난 사람 (예전엔 만났던)</h3>' + missed.map((p) => '<div class="pl" data-act="person" data-id="' + esc(p.ID) + '">' + avatar(p, 'm') + '<div><div class="nm" style="font-size:15px">' + esc(p['이름']) + '</div><div class="sub">마지막 만남 ' + esc(lastMet[p.ID]) + '</div></div></div>').join('') + '</div>' : '') +
    '<div class="card"><h3>경조사</h3>' + cerBox(st) + '</div>' +
    (gcount.length ? '<div class="card"><h3>모임</h3>' + gcount.map((x) => '<div class="row"><span style="flex:1">' + esc(x.g['이름']) + '</span><b>' + x.n + '회</b></div>').join('') + '</div>' : '') +
    '<div class="card"><h3>변화</h3><div class="box">소속·직함이 바뀐 사람 <b>' + chg + '</b>건</div></div>', true);
}
function field(label, val, pre) {
  if (!val) return '';
  let v = esc(val); if (label === '연락처') v = '<a href="tel:' + esc(String(val).replace(/[^\d+]/g, '')) + '">' + v + '</a>'; else if (label === '이메일') v = '<a href="mailto:' + esc(val) + '">' + v + '</a>';
  return '<div class="row"><svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">' + ICO[FIELD_ICO[label] || 'dot'] + '</svg><span class="sub">' + esc(label) + '</span><span' + (pre ? ' class="pre"' : '') + '>' + v + '</span></div>';
}
const BASE = { 인물: ['ID', ...PERSON_F, '즐겨찾기', '아바타', '성별'], 모임: ['ID', '이름', '설명', '멤버ID', '정기 주기(개월)', '다음 모임', '메모'], 만남기록: ['ID', '날짜', '제목', '장소', '유형', '참석자ID', '참석자명', '대화 요약', '다음에 물어볼 것', '미분류', '모임ID'], 경조사: ['ID', '날짜', '내용', '인물ID', '인물명', '구분', '행사', '금액', '참석 여부', '메모'] };
const extraFields = (sheet) => tbl(sheet).headers.filter((h) => !(BASE[sheet] || []).includes(h));
function personView(id) {
  const p = person(id); if (!p) return shell('인물', '없는 인물입니다', true);
  const ms = tbl('만남기록').rows.filter((m) => (m['참석자ID'] || '').split(',').map((s) => s.trim()).includes(id)).sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜'])));
  const cs = tbl('경조사').rows.filter((c) => c['인물ID'] === id);
  const hist = tbl('이력').rows.filter((r) => r['ID'] === id || (r['이름'] && r['이름'] === p['이름'])).sort((x, y) => String(y['기록일']).localeCompare(String(x['기록일'])));
  const tb = S.ptab || 'ov';
  let h = '<div class="hero"><div class="hills"></div><div class="av l">' + avImg(p) + '</div><div class="info"><div class="name">' + esc(p['이름']) + '</div><div class="sub" style="font-size:14px">' + esc([p['영어이름'], p['소속'], p['직함']].filter(Boolean).join(' · ')) + '</div></div></div>' +
    (tagsOf(p).length ? '<div style="margin-top:10px">' + tagsOf(p).map(tagChip).join('') + '</div>' : '') +
    '<div class="seg" style="margin-top:10px">' + [['ov', '개요'], ['meet', '만남 ' + ms.length], ['cer', '경조사 ' + cs.length], ['hist', '이전 기록 ' + hist.length]].map(([k, l]) => '<button data-act="ptab" data-v="' + k + '" class="' + (tb === k ? 'on' : '') + '">' + l + '</button>').join('') + '</div>';
  if (tb === 'ov') {
    const nxt = ms.find((m) => m['다음에 물어볼 것']);
    if (nxt) h += '<div class="call"><b>' + IMG('badge-flag') + '다음에 물어볼 것</b><span class="pre">' + esc(nxt['다음에 물어볼 것']) + '</span></div>';
    h += '<div>' + PERSON_F.slice(2).filter((f) => !['미분류', '태그'].includes(f)).concat(extraFields('인물')).map((f) => field(f, p[f], true)).join('') + '</div>';
    if (p['미분류']) h += '<div class="call"><b>미분류 메모</b><span class="pre">' + esc(p['미분류']) + '</span></div>';
  } else if (tb === 'meet') {
    h += '<div style="margin-top:14px">' + (ms.map((m, k) => {
      const sum = (m['대화 요약'] || '').split('\n').filter((l) => l.startsWith('[' + p['이름'] + ']')).join('\n') || m['대화 요약'] || '';
      return '<div class="tl" data-act="meeting" data-id="' + esc(m.ID) + '"><div class="d"><i></i>' + (k < ms.length - 1 ? '<u></u>' : '') + '</div><div><div style="font-weight:700">' + esc(m['제목']) + ' <span class="sub" style="font-weight:400">' + esc(nd(m['날짜'])) + '</span></div><div class="sub pre">' + esc(sum.slice(0, 160)) + '</div>' + (m['다음에 물어볼 것'] ? '<div class="sub">다음에: ' + esc(m['다음에 물어볼 것']) + '</div>' : '') + '</div></div>'; }).join('') || '<div class="sub">기록이 없습니다.</div>') + '</div>';
  } else if (tb === 'hist') {
    h += '<div style="margin-top:6px"><div class="sub" style="padding:8px 0">덮어쓰기 전의 값을 보관한 기록입니다.</div>' + (hist.map((r) => '<div class="box"><div class="sub">' + esc(nd(r['기록일'])) + (r['사유'] ? ' · ' + esc(r['사유']) : '') + (['소속', '직함'].includes(r['항목']) && r['새 값'] ? ' · <b style="color:var(--pri)">변화</b>' : '') + '</div><div><b>' + esc(r['항목'] || '') + '</b> <span class="sub">' + esc(r['대상 시트'] || '') + '</span></div><div class="pre">' + esc(r['이전 값'] || '') + '</div>' + (r['새 값'] ? '<div class="sub pre">→ ' + esc(r['새 값']) + '</div>' : '') + '</div>').join('') || '<div class="sub" style="padding:12px 0">이전 기록이 없습니다.</div>') + '</div>';
  } else {
    h += (cs.length ? cerBox(cerStats(cs)) : '') + '<div>' + (cs.map((c) => '<div class="row"><span class="sub" style="width:96px">' + esc(nd(c['날짜'])) + '</span><span>' + esc(c['내용']) + '<div class="sub">' + esc([c['구분'], c['금액'] ? Number(String(c['금액']).replace(/\D/g, '')).toLocaleString() + '원' : '', c['참석 여부']].filter(Boolean).join(' · ')) + '</div></span></div>').join('') || '<div class="sub" style="padding:12px 0">기록이 없습니다.</div>') + '</div>';
  }
  h += '<div style="margin-top:14px"><button class="btn" data-act="edit" data-sheet="인물" data-id="' + esc(id) + '">편집</button><button class="btn s" data-act="newMeeting" data-id="' + esc(id) + '">+ 만남</button><button class="btn s" data-act="newCeremony" data-id="' + esc(id) + '">+ 경조사</button></div>';
  shell(p['이름'], h, true, { right: '<button class="star' + (isFav(p) ? ' on' : '') + '" data-act="fav" data-id="' + esc(id) + '" aria-label="즐겨찾기">' + SVG(ICO.star) + '</button>' });
}
function meetingView(id) {
  const m = tbl('만남기록').rows.find((r) => r.ID === id); if (!m) return shell('만남', '없음', true);
  const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
  const d = nd(m['날짜']); let wd = ''; try { wd = ' (' + new Date(d + 'T12:00:00').toLocaleDateString('ko-KR', { weekday: 'short' }) + ')'; } catch (e) {}
  const ri = (ic, html) => '<div class="row"><svg class="ic" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">' + ICO[ic] + '</svg><span>' + html + '</span></div>';
  shell('만남', '<div class="dec">' + IMG('deco-meal') + '<div style="font-size:21px;font-weight:800;line-height:1.3">' + esc(m['제목']) + '</div></div>' +
    ri('cal', esc(d + wd) + (m['유형'] ? ' <span class="sub">· ' + esc(m['유형']) + '</span>' : '')) + (m['장소'] ? ri('pin', esc(m['장소'])) : '') +
    ri('users', ids.map((i) => plink(i, (person(i) || {})['이름'] || i)).join('')) +
    '<div class="box" style="margin-top:16px"><h3>대화 요약</h3><div class="pre">' + esc(m['대화 요약']) + '</div></div>' + (m['다음에 물어볼 것'] ? '<div class="call"><b>' + IMG('badge-flag') + '다음에 물어볼 것</b><span class="pre">' + esc(m['다음에 물어볼 것']) + '</span></div>' : '') +
    (m['미분류'] ? '<div class="box"><h3>미분류</h3><div class="pre">' + esc(m['미분류']) + '</div></div>' : '') +
    '<button class="btn" data-act="edit" data-sheet="만남기록" data-id="' + esc(id) + '">편집</button>', true,
    { right: '<button data-act="edit" data-sheet="만남기록" data-id="' + esc(id) + '" aria-label="편집">' + SVG(ICO.edit) + '</button>' });
}
function form(a) {
  const { sheet, id, init } = a; const t = tbl(sheet); const cur = id ? t.rows.find((r) => r.ID === id) : { ...(init || {}) };
  const skip = ['ID', '참석자ID', '인물ID', '참석자명', '인물명', '즐겨찾기', '아바타', '성별', '모임ID', '멤버ID'];
  const hs = t.headers.filter((h) => !skip.includes(h));
  const longs = ['대화 요약', '다음에 물어볼 것', '메모', '미분류', '관심사/특징', '가족관계', '주소'];
  let h = '<div class="box">';
  if (sheet === '인물') h += '<label>성별</label><select data-f="성별">' + [['', '선택 안 함'], ['남', '남'], ['여', '여']].map(([v, l]) => '<option value="' + v + '"' + ((cur['성별'] || '') === v ? ' selected' : '') + '>' + l + '</option>').join('') + '</select><label>프로필 그림 (선택하지 않으면 자동)</label><input type="hidden" data-f="아바타" value="' + esc(cur['아바타'] || '') + '"><div class="picker" id="picker">' + pickerHtml(cur['성별'] || '', cur['아바타'] || '') + '</div><label>얼굴 사진 (선택)</label><div class="phrow"><div class="av l" id="phprev">' + phPrev(a, cur) + '</div><div><button type="button" class="btn s" data-act="phPick">사진 등록 (촬영/앨범)</button><button type="button" class="btn s" data-act="phDel">사진 삭제</button></div></div><input type="file" id="phfile" accept="image/*" style="position:absolute;opacity:0;width:1px;height:1px;pointer-events:none">';
  if (sheet === '모임') h += '<label>멤버 (이름을 쉼표로 구분)</label><input id="f_mem" value="' + esc(memIds(cur).map((i) => (person(i) || {})['이름']).filter(Boolean).join(', ')) + '">';
  if (sheet === '만남기록') h += '<label>참석자 (이름을 쉼표로 구분)</label><input id="f_att" value="' + esc(cur['참석자명'] || '') + '">' + (tbl('모임').rows.length ? '<label>모임 (선택)</label><select data-f="모임ID"><option value="">해당 없음</option>' + tbl('모임').rows.map((g) => '<option value="' + esc(g.ID) + '"' + (cur['모임ID'] === g.ID ? ' selected' : '') + '>' + esc(g['이름']) + '</option>').join('') + '</select>' : '');
  if (sheet === '경조사') h += '<label>인물</label><input id="f_who" value="' + esc(cur['인물명'] || '') + '">';
  for (const f of hs) h += '<label>' + esc(f) + '</label>' + (longs.includes(f) ? '<textarea data-f="' + esc(f) + '">' + esc(cur[f] || '') + '</textarea>' : '<input data-f="' + esc(f) + '" value="' + esc(cur[f] || '') + '">');
  h += '</div><div class="err" id="err"></div><button class="btn" data-act="save">저장</button><button class="btn s" data-act="back">취소</button>';
  shell((id ? '편집' : '새로 만들기') + ' · ' + sheet, h, true);
  $('#app').dataset.form = JSON.stringify({ sheet, id });
}
async function saveForm() {
  const { sheet, id } = JSON.parse($('#app').dataset.form); const f = {};
  document.querySelectorAll('[data-f]').forEach((e) => (f[e.dataset.f] = e.value.trim()));
  const byName = (n) => tbl('인물').rows.find((p) => p['이름'] === n);
  if (sheet === '인물' && !f['이름']) return ($('#err').textContent = '이름을 입력하세요');
  if (sheet === '모임') {
    if (!f['이름']) return ($('#err').textContent = '모임 이름을 입력하세요');
    const names = $('#f_mem').value.split(/[,，]/).map((s) => s.trim()).filter(Boolean), ps = names.map(byName), miss = names.filter((n, i) => !ps[i]);
    if (miss.length) return ($('#err').textContent = '등록되지 않은 인물: ' + miss.join(', ') + ' (먼저 인물을 등록하세요)');
    f['멤버ID'] = ps.map((p) => p.ID).join(',');
    const gid = id || nextId('G', '모임'); await commit(sheet, id ? 'update' : 'append', id ? f : { ID: gid, ...f }, id || gid); return back();
  }
  if (sheet === '만남기록') {
    const names = $('#f_att').value.split(/[,，]/).map((s) => s.trim()).filter(Boolean), ps = names.map(byName);
    const miss = names.filter((n, i) => !ps[i]); if (miss.length) return ($('#err').textContent = '등록되지 않은 인물: ' + miss.join(', ') + ' (먼저 인물을 등록하세요)');
    f['참석자ID'] = ps.map((p) => p.ID).join(','); f['참석자명'] = names.join(', ');
    if (!f['날짜']) return ($('#err').textContent = '날짜를 입력하세요');
    const mid = id || nextId('M', '만남기록');
    await commit(sheet, id ? 'update' : 'append', id ? f : { ID: mid, ...f }, id || mid);
    for (const p of ps) if (nd(f['날짜']) <= today() && nd(f['날짜']) > nd(p['마지막 만남'])) await commit('인물', 'update', { '마지막 만남': nd(f['날짜']) }, p.ID);
    return back();
  }
  if (sheet === '경조사') { const p = byName($('#f_who').value.trim()); if (!p) return ($('#err').textContent = '등록되지 않은 인물입니다'); f['인물ID'] = p.ID; f['인물명'] = p['이름']; }
  const nid = id || nextId(sheet === '인물' ? 'P' : 'C', sheet);
  await commit(sheet, id ? 'update' : 'append', id ? f : { ID: nid, ...f }, id || nid);
  if (sheet === '인물' && S.arg && S.arg.photo !== undefined) await setPhoto(id || nid, S.arg.photo);
  if (sheet === '인물' && !id) { S.hist.pop(); S.view = 'person'; S.arg = nid; render(); } else back();
}
const DONE = ['처리됨', '처리완료', '삭제'];
const isDone = (r) => DONE.includes(String(r['상태'] || '').trim());
const pendingIn = () => tbl('수신함').rows.filter((r) => !isDone(r));
const MTYPES = ['식사/술자리', '모임/행사', '업무 미팅', '경조사', '기타'];
const IBKEYS = { '날짜': 'date', '제목': 'title', '유형': 'type', '참석자': 'att', '장소': 'place', '요약': 'sum', '대화 요약': 'sum', '대화요약': 'sum', '다음에': 'next', '다음에 물어볼 것': 'next' };
const findP = (n) => { n = String(n || '').trim(); if (!n) return null; const ps = tbl('인물').rows; return ps.find((p) => p['이름'] === n) || ps.find((p) => p['영어이름'] && p['영어이름'].toLowerCase() === n.toLowerCase()) || null; };
const ibTime = (r) => String(r['입력시각'] || '').replace('T', ' ').slice(0, 16);
function parseInbox(r) {
  const raw = String(r['원문'] || '').replace(/\r/g, ''), o = {}; let cur = null, found = 0;
  for (const line of raw.split('\n')) {
    const m = line.match(/^\s*([가-힣 ]{1,10}?)\s*[:：]\s*(.*)$/);
    if (m && IBKEYS[m[1].trim()]) { cur = IBKEYS[m[1].trim()]; o[cur] = (o[cur] != null ? o[cur] + '\n' : '') + m[2]; found++; }
    else if (cur) o[cur] += '\n' + line;
  }
  const base = nd(r['입력시각']);
  const res = { free: !found, date: '', title: '', type: '', place: '', att: [], sum: '', next: '' };
  if (found) {
    for (const k of Object.keys(o)) o[k] = o[k].trim();
    res.date = /^\d{4}-\d{2}-\d{2}$/.test(nd(o.date)) ? nd(o.date) : base;
    res.title = o.title || ''; res.place = o.place || ''; res.next = o.next || '';
    res.type = MTYPES.find((t) => t === o.type) || (o.type ? MTYPES.find((t) => o.type.includes(t.split('/')[0])) : '') || '기타';
    res.att = (o.att || '').split(/[,，、·]/).map((s) => s.trim()).filter(Boolean);
    res.sum = (o.sum || '').replace(/\s+\/\s+(?=\[)/g, '\n');
  } else {
    let d = base; const t = raw;
    const m1 = t.match(/(\d{4})\s*[-.\/년]\s*(\d{1,2})\s*[-.\/월]\s*(\d{1,2})/), m2 = t.match(/(\d{1,2})\s*월\s*(\d{1,2})\s*일/);
    const shift = (n) => { const x = new Date(base + 'T00:00:00'); x.setDate(x.getDate() + n); return x.getFullYear() + '-' + String(x.getMonth() + 1).padStart(2, '0') + '-' + String(x.getDate()).padStart(2, '0'); };
    if (m1) d = nd(m1[1] + '-' + m1[2] + '-' + m1[3]); else if (m2) d = base.slice(0, 4) + '-' + m2[1].padStart(2, '0') + '-' + m2[2].padStart(2, '0'); else if (/그저께|그제/.test(t)) d = shift(-2); else if (/어제/.test(t)) d = shift(-1);
    res.date = d; res.type = '기타'; res.sum = raw.trim();
    const names = []; for (const p of tbl('인물').rows) { const n = p['이름'], e = p['영어이름']; if ((n && n.length >= 2 && t.includes(n)) || (e && e.length >= 3 && t.toLowerCase().includes(e.toLowerCase()))) names.push(p['이름']); }
    res.att = [...new Set(names)].slice(0, 6);
  }
  res.att = [...new Set(res.att.map((n) => { const p = findP(n); return p ? p['이름'] : n; }))];
  if (!res.title) res.title = res.att.length ? res.att.slice(0, 3).join(', ') + ' 만남' : '만남';
  return res;
}
function inbox() {
  const rows = pendingIn();
  shell('수신함', '<div class="sub" style="margin:4px 0 8px">수신함 <b>' + rows.length + '건</b> · Nagatn Hub나 Claude에서 들어온 메모를 정리해 만남으로 등록합니다.</div>' +
    (rows.map((r) => '<div class="box"><div class="sub">' + esc(ibTime(r)) + (/^Nagatn/.test(r['처리메모'] || '') ? ' <span class="tag">Hub</span>' : '') + '</div><div class="pre">' + esc(r['원문']) + '</div>' + (r['처리메모'] ? '<div class="sub">' + esc(r['처리메모']) + '</div>' : '') +
      '<button class="btn" data-act="inboxOpen" data-id="' + r._row + '">정리하기</button><button class="btn s" data-act="inboxDone" data-id="' + r._row + '">이미 처리함</button><button class="btn s" data-act="inboxDiscard" data-id="' + r._row + '">버리기</button></div>').join('') || '<div class="box sub">대기 중인 항목이 없습니다.</div>'), false, { icon: 'menu-inbox' });
}
function inboxProc(row) {
  const r = tbl('수신함').rows.find((x) => x._row === row);
  if (!r) return shell('수신함', '<div class="box sub">항목을 찾을 수 없습니다.</div>', true);
  const d = S.draft && S.draft.row === row ? S.draft : { row, ...parseInbox(r) }; S.draft = d;
  const types = MTYPES.includes(d.type) ? MTYPES : [...MTYPES, d.type];
  const h = '<div class="box"><div class="sub">원문 · ' + esc(ibTime(r)) + '</div><div class="pre">' + esc(r['원문']) + '</div>' + (d.free ? '<div class="sub" style="margin-top:6px">줄 형식이 아닌 글이라 날짜·참석자만 추정해 채웠습니다. 확인해 주세요.</div>' : '') + '</div>' +
    '<div class="box" id="ibform"><label>날짜</label><input id="ib_date" type="date" value="' + esc(d.date) + '"><label>제목</label><input id="ib_title" value="' + esc(d.title) + '"><label>장소</label><input id="ib_place" value="' + esc(d.place) + '">' +
    '<label>유형</label><select id="ib_type">' + types.map((t) => '<option' + (t === d.type ? ' selected' : '') + '>' + esc(t) + '</option>').join('') + '</select>' +
    '<label>참석자 (이름을 쉼표로 구분)</label><input id="ib_att" value="' + esc(d.att.join(', ')) + '"><div id="ib_attst" class="sub">' + attStatus(d.att) + '</div>' +
    '<label>대화 요약</label><textarea id="ib_sum">' + esc(d.sum) + '</textarea><label>다음에 물어볼 것</label><textarea id="ib_next">' + esc(d.next) + '</textarea></div>' +
    '<div class="err" id="err"></div><button class="btn" data-act="inboxReg">만남으로 등록</button><button class="btn s" data-act="inboxDone">이미 처리함</button><button class="btn s" data-act="inboxDiscard">버리기</button>';
  shell('수신함 정리', h, true, { icon: 'menu-inbox' });
}
function attStatus(names) { return names.map((n) => findP(n) ? '<span class="tag">✓ ' + esc(findP(n)['이름']) + '</span>' : '<span class="tag" style="background:#FFF1E0">＋ 새 인물 등록: ' + esc(n) + '</span>').join('') || '<span class="sub">참석자를 입력하세요</span>'; }
function readDraft() {
  const v = (id) => ($('#' + id) ? $('#' + id).value.trim() : '');
  return { row: S.arg, free: false, date: v('ib_date'), title: v('ib_title'), place: v('ib_place'), type: v('ib_type'), att: v('ib_att').split(/[,，、]/).map((s) => s.trim()).filter(Boolean), sum: $('#ib_sum') ? $('#ib_sum').value.trim() : '', next: $('#ib_next') ? $('#ib_next').value.trim() : '' };
}
async function setInbox(row, state, memo) {
  const r = tbl('수신함').rows.find((x) => x._row === row); if (!r) return;
  r['상태'] = state; if (memo) r['처리메모'] = r['처리메모'] ? r['처리메모'] + ' · ' + memo : memo;
  S.queue.push({ op: 'raw', sheet: '수신함', row, state, memo: memo || '' }); await saveCache();
}
async function freshen() { const w = () => new Promise((r) => setTimeout(r, 100)); while (S.busy) await w(); await sync(); while (S.busy) await w(); }
async function registerInbox() {
  const row = S.arg, v = readDraft(), err = (m) => { const e = $('#err'); if (e) e.textContent = m; };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v.date)) return err('날짜를 입력하세요');
  if (!v.att.length) return err('참석자를 입력하세요');
  if (!v.title) v.title = v.att.slice(0, 3).join(', ') + ' 만남';
  if (!navigator.onLine) return err('온라인에서 등록해 주세요 (번호 중복을 막기 위해 최신 데이터를 확인합니다)');
  try { await Sheets.getToken(); } catch (x) { return err('로그인 실패: ' + x.message); }
  err('최신 데이터 확인 중…'); S.lastOk = false; await freshen();
  if (!S.lastOk) return err('동기화에 실패했습니다. 잠시 후 다시 시도해 주세요.');
  const r = tbl('수신함').rows.find((x) => x._row === row);
  if (!r || isDone(r)) { alert('이미 처리된 항목입니다.'); S.draft = null; return back(); }
  const ps = [];
  for (const n of v.att) {
    let p = findP(n);
    if (!p) { const pid = nextId('P', '인물'); await commit('인물', 'append', { ID: pid, '이름': n }, pid); p = person(pid); }
    if (!ps.includes(p)) ps.push(p);
  }
  const mid = nextId('M', '만남기록');
  await commit('만남기록', 'append', { ID: mid, '날짜': v.date, '제목': v.title, '장소': v.place, '유형': v.type, '참석자ID': ps.map((p) => p.ID).join(','), '참석자명': ps.map((p) => p['이름']).join(', '), '대화 요약': v.sum, '다음에 물어볼 것': v.next }, mid);
  for (const p of ps) if (v.date <= today() && v.date > nd(p['마지막 만남'])) await commit('인물', 'update', { '마지막 만남': v.date }, p.ID);
  await setInbox(row, '처리완료', mid); S.draft = null;
  alert(mid + ' 등록 완료'); back(); if (navigator.onLine) sync();
}
function misc() {
  const ps = tbl('인물').rows.filter((p) => p['미분류']), ms = tbl('만남기록').rows.filter((m) => m['미분류']), fd = tbl('필드사전').rows;
  shell('미분류', '<div class="box"><h3>필드사전 (칸 추가 후보)</h3>' + (fd.map((r) => '<div class="row"><span style="flex:1">' + esc(r['임시 필드명']) + ' <span class="sub">' + esc(r['대상 시트']) + ' · ' + esc(r['발견 횟수']) + '회</span><div class="sub">' + esc(r['예시']) + '</div></span>' +
    (r['승격 상태'] === '승격됨' ? '<span class="tag">승격됨</span>' : '<button class="btn s" style="margin:0" data-act="promote" data-id="' + r._row + '">칸 추가</button>') + '</div>').join('') || '<div class="sub" style="padding:10px 0">없음</div>') +
    '<button class="btn s" data-act="newCol">+ 새 칸 직접 추가</button></div>' +
    '<div class="box"><h3>인물 미분류 (' + ps.length + ')</h3>' + ps.map((p) => '<div class="item" data-act="person" data-id="' + p.ID + '"><b>' + esc(p['이름']) + '</b><div class="sub pre">' + esc(p['미분류']) + '</div></div>').join('') + '</div>' +
    '<div class="box"><h3>만남 미분류 (' + ms.length + ')</h3>' + ms.map((m) => '<div class="item" data-act="meeting" data-id="' + m.ID + '"><b>' + esc(m['제목']) + '</b><div class="sub pre">' + esc(m['미분류']) + '</div></div>').join('') + '</div>', true);
}
async function addColumn(sheet, name, sensitive) {
  if (!SENS[sheet] && !['인물', '만남기록', '경조사'].includes(sheet)) throw new Error('알 수 없는 시트: ' + sheet);
  const t = tbl(sheet); if (t.headers.includes(name)) throw new Error('이미 있는 칸입니다: ' + name);
  if (!navigator.onLine) throw new Error('온라인에서만 칸을 추가할 수 있습니다.');
  await Sheets.getToken();
  t.headers.push(name); await Sheets.updateRow(sheet, 1, t.headers);
  if (sensitive) { SENS[sheet].push(name); await saveSens(); }
  await saveCache();
}
async function saveSens() {
  const val = JSON.stringify({ 인물: SENS['인물'].slice(3), 경조사: SENS['경조사'].slice(2), 만남기록: SENS['만남기록'] });
  const row = tbl('앱설정').rows.find((r) => r['키'] === 'sens');
  if (row) { row['값'] = val; await Sheets.updateRow('앱설정', row._row, ['sens', val]); } else { await Sheets.appendRow('앱설정', ['sens', val]); tbl('앱설정').rows.push({ 키: 'sens', 값: val, _row: tbl('앱설정').rows.length + 2 }); }
}
function applySens() {
  const row = tbl('앱설정').rows.find((r) => r['키'] === 'sens'); if (!row) return;
  try { const o = JSON.parse(row['값']); for (const k of Object.keys(o)) for (const f of o[k]) if (SENS[k] && !SENS[k].includes(f)) SENS[k].push(f); } catch (e) {}
}
async function settings() {
  const bio = await kvGet('bio'), al = localStorage.getItem('autoLock') || '600';
  const plain = countPlain();
  shell('설정', '<div class="box"><h3>동기화</h3><div class="sub">마지막: ' + esc(S.lastSync || '없음') + ' · 대기 ' + S.queue.length + '건</div><button class="btn" data-act="sync">지금 동기화</button></div>' +
    '<div class="box"><h3>보안</h3><label>자동 잠금 (앱을 벗어난 뒤 경과 시간)</label><select id="al">' + [...new Set([0, 60, 300, 600, 1800, parseInt(al)])].sort((a, b) => a - b).map((n) => '<option value="' + n + '"' + (String(n) === al ? ' selected' : '') + '>' + (n === 0 ? '즉시' : n < 60 ? n + '초' : n / 60 + '분') + '</option>').join('') + '</select>' +
    '<button class="btn s" data-act="bioReg">' + (bio ? '생체인증 재등록' : 'Face ID / 지문 등록') + '</button><button class="btn s" data-act="chpw">비밀번호 변경</button><button class="btn s" data-act="newRec">복구키 재발급</button><button class="btn w" data-act="lock">지금 잠금</button></div>' +
    '<div class="box"><h3>민감 정보 암호화</h3><div class="sub">시트에 평문으로 남은 민감 셀: <b>' + plain + '</b>개</div><button class="btn" data-act="encAll">시트의 민감 정보 암호화 적용</button></div>' +
    '<div class="box"><h3>연말 결산</h3><div class="sub">올해(또는 지난해)의 만남, 경조사, 변화를 한눈에 봅니다.</div><button class="btn s" data-act="review" data-v="' + new Date().getFullYear() + '">결산 보기</button></div>' +
    '<div class="box"><h3>데이터 정리</h3><div class="sub">미분류 메모와 필드사전(칸 추가 후보)을 관리합니다.</div><button class="btn s" data-act="misc">미분류 · 필드사전 열기</button></div>', false, { icon: 'menu-settings' });
  $('#al').onchange = (e) => localStorage.setItem('autoLock', e.target.value);
}
function countPlain() { let n = 0; for (const s of Object.keys(SENS).filter((k) => k !== '사진')) for (const r of tbl(s).rows) for (const h of SENS[s]) if (r[h] && !String(r[h]).startsWith('⚠')) n++; return n; }
async function encryptAll() {
  if (!confirm('시트의 연락처/이메일/주소/경조금 금액·메모를 암호화합니다(생일·가족관계는 평문으로 정리). 이후 Claude는 이 칸을 읽지 못합니다. 진행할까요?')) return;
  try { banner('암호화 중…'); while (S.busy) await new Promise((r) => setTimeout(r, 100)); await sync();
    for (const s of ['인물', '경조사']) { const t = tbl(s); if (!t.rows.length) continue; const vals = []; for (const r of t.rows) vals.push(await rowValues(s, r)); await Sheets.writeAll(s, vals); }
    banner(''); alert('완료되었습니다.'); await sync();
  } catch (e) { banner('실패: ' + e.message); }
}
// 이벤트
document.addEventListener('click', async (e) => {
  const el = e.target.closest('[data-act]'); if (!el) return; e.preventDefault();
  const a = el.dataset.act, id = el.dataset.id;
  if (a === 'tab') tab(el.dataset.v); else if (a === 'back') back(); else if (a === 'sync') { try { await Sheets.getToken(); } catch (x) { banner('로그인 실패: ' + x.message); return; } sync(); }
  else if (a === 'ptab') { S.ptab = el.dataset.v; render(); } else if (a === 'person') { S.ptab = 'ov'; go('person', id); } else if (a === 'meeting') go('meeting', id);
  else if (a === 'edit') go('form', { sheet: el.dataset.sheet, id });
  else if (a === 'newPerson') go('form', { sheet: '인물' });
  else if (a === 'newMeeting') go('form', { sheet: '만남기록', init: { '참석자명': person(id)['이름'], '날짜': today() } });
  else if (a === 'newCeremony') go('form', { sheet: '경조사', init: { '인물명': person(id)['이름'], '날짜': today(), '구분': '보냄' } });
  else if (a === 'save') saveForm();
  else if (a === 'mtab') { S.mtab = el.dataset.v; render(); }
  else if (a === 'group') go('group', id);
  else if (a === 'newGroup') go('form', { sheet: '모임' });
  else if (a === 'newGroupMeeting') go('form', { sheet: '만남기록', init: { '모임ID': id, '참석자명': el.dataset.names || '', '날짜': today() } });
  else if (a === 'review') { S.ry = parseInt(el.dataset.v) || new Date().getFullYear(); go('review'); }
  else if (a === 'ry') { S.ry = (S.ry || new Date().getFullYear()) + parseInt(el.dataset.v); render(); }
  else if (a === 'tagf') { S.tagf = el.dataset.v; render(); }
  else if (a === 'stab') { S.stab = el.dataset.v; render(); }
  else if (a === 'misc') go('misc');
  else if (a === 'newMeet') go('form', { sheet: '만남기록', init: { '날짜': today() } });
  else if (a === 'fav') { const p = person(id); await commit('인물', 'update', { '즐겨찾기': isFav(p) ? '' : '★' }, id); }
  else if (a === 'pickAv') { const inp = document.querySelector('[data-f="아바타"]'), v = el.dataset.v, same = inp.value === v; inp.value = same ? '' : v; document.querySelectorAll('.picker button').forEach((b) => b.classList.toggle('on', !same && b.dataset.v === v)); }
  else if (a === 'inboxOpen') { S.draft = null; go('inboxProc', +id); }
  else if (a === 'inboxDone') { const row = id ? +id : S.arg; await setInbox(row, '처리완료'); S.draft = null; if (S.view === 'inboxProc') back(); else render(); if (navigator.onLine) sync(); }
  else if (a === 'inboxDiscard') { if (!confirm('이 메모를 버릴까요? (상태가 "삭제"로 바뀌고 목록에서 사라집니다)')) return; const row = id ? +id : S.arg; await setInbox(row, '삭제'); S.draft = null; if (S.view === 'inboxProc') back(); else render(); if (navigator.onLine) sync(); }
  else if (a === 'inboxReg') registerInbox();
  else if (a === 'phPick') { const f = $('#phfile'); if (f) { f.value = ''; f.click(); } }
  else if (a === 'phDel') { S.arg.photo = ''; const pv = $('#phprev'); if (pv) pv.innerHTML = phPrev(S.arg, S.arg.id ? person(S.arg.id) || {} : { '성별': ($('[data-f="성별"]') || {}).value, '아바타': ($('[data-f="아바타"]') || {}).value }); }
  else if (a === 'bioReg') bioRegister(); else if (a === 'lock') showLock();
  else if (a === 'encAll') encryptAll();
  else if (a === 'promote') { const r = tbl('필드사전').rows.find((x) => x._row === +id); const sensitive = confirm('"' + r['임시 필드명'] + '" 칸을 추가합니다.\n연락처처럼 민감한 정보라 암호화할까요?\n(확인=암호화, 취소=평문)');
    try { await addColumn(r['대상 시트'], r['임시 필드명'], sensitive); const hs = tbl('필드사전').headers; r['승격 상태'] = '승격됨'; await Sheets.updateRow('필드사전', r._row, hs.map((x) => r[x] || '')); await saveCache(); render(); alert('칸이 추가되었습니다. 인물 편집 화면에서 값을 입력하고, 미분류 메모에 있던 내용은 옮겨 주세요.'); } catch (x) { alert('실패: ' + x.message); } }
  else if (a === 'newCol') { const sh = prompt('대상 시트 (인물 / 만남기록 / 경조사)', '인물'); if (!sh) return; const nm = (prompt('새 칸 이름') || '').trim(); if (!nm) return; const sens = confirm('암호화할까요? (확인=암호화)');
    try { await addColumn(sh.trim(), nm, sens); render(); alert('추가되었습니다.'); } catch (x) { alert('실패: ' + x.message); } }
  else if (a === 'chpw') { const n = prompt('새 비밀번호 (8자 이상)'); if (n && n.length >= 8) { S.meta = await P.rewrapPassword(S.meta, S.dkRaw, n); await kvSet('meta', S.meta); await kvDel('bio'); try { await Sheets.getToken(); await saveMeta(); alert('변경되었습니다. 생체인증은 다시 등록해 주세요.'); } catch (x) { alert('시트 저장 실패 — 온라인에서 다시 시도: ' + x.message); } } }
  else if (a === 'newRec') { try { const r = await P.reissueRecovery(S.meta, S.dkRaw); await Sheets.getToken(); S.meta = r.meta; await saveMeta(); await kvSet('meta', S.meta); alert('새 복구키 (지금만 표시):\n\n' + r.recovery); } catch (x) { alert('실패: ' + x.message); } }
});
document.addEventListener('input', (e) => {
  if (!e.target.closest || !e.target.closest('#ibform')) return;
  S.draft = readDraft(); const st = $('#ib_attst'); if (st) st.innerHTML = attStatus(S.draft.att);
});
document.addEventListener('change', (e) => {
  const t = e.target;
  if (t.id === 'phfile' && t.files && t.files[0]) { openCrop(t.files[0]); return; }
  if (t.closest && t.closest('#ibform')) { S.draft = readDraft(); }
  if (t.matches && t.matches('select[data-f="성별"]')) { const inp = document.querySelector('[data-f="아바타"]'), pool = poolOf(t.value); if (inp && !pool.includes(inp.value)) inp.value = ''; const pk = $('#picker'); if (pk) pk.innerHTML = pickerHtml(t.value, inp ? inp.value : ''); }
  if (t.matches && t.matches('select[data-f="모임ID"]')) { const g = tbl('모임').rows.find((x) => x.ID === t.value), att = $('#f_att'); if (g && att && !att.value.trim()) att.value = memIds(g).map((i) => (person(i) || {})['이름']).filter(Boolean).join(', '); }
});
boot();
window.__S = S;
})();

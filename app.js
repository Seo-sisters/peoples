(function () {
const P = window.PCrypto, CFG = window.CONFIG;
const SENS = { 인물: ['연락처', '이메일', '생일', '가족관계', '주소'], 경조사: ['금액', '메모'], 만남기록: [], 수신함: [], 필드사전: [], 앱설정: [] };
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
    for (const r of t.rows) { const o = { ...r }; for (const h of SENS[n] || []) if (o[h]) o[h] = await P.decField(S.dk, o[h]); db[n].rows.push(o); }
  }
  return db;
}
async function saveCache() {
  await kvSet('cache', await P.encJSON(S.dk, S.db));
  await kvSet('queue', await P.encJSON(S.dk, S.queue));
}
async function loadCache() {
  const c = await kvGet('cache'), q = await kvGet('queue');
  S.db = c ? await P.decJSON(S.dk, c) : { 인물: { headers: [], rows: [] }, 만남기록: { headers: [], rows: [] }, 경조사: { headers: [], rows: [] }, 수신함: { headers: [], rows: [] }, 필드사전: { headers: [], rows: [] } };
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
    S.db = await decryptDb(raw);
    // 대기열 반영 (최신 데이터 위에)
    const ops = S.queue.slice();
    for (const op of ops) {
      const t = tbl(op.sheet);
      if (op.op === 'raw') { const cur = t.rows.find((r) => r._row === op.row); if (cur) { cur['상태'] = op.state; await Sheets.updateRow(op.sheet, cur._row, await rowValues(op.sheet, cur)); } S.queue.shift(); continue; }
      if (op.op === 'update') {
        const cur = t.rows.find((r) => r.ID === op.id); if (!cur) { S.queue.shift(); continue; }
        Object.assign(cur, op.fields); await Sheets.updateRow(op.sheet, cur._row, await rowValues(op.sheet, cur));
      } else {
        const o = { ...op.fields }; if (t.rows.some((r) => r.ID === o.ID)) o.ID = nextId(o.ID[0], op.sheet);
        await Sheets.appendRow(op.sheet, await rowValues(op.sheet, o)); o._row = t.rows.length + 2; t.rows.push(o);
      }
      S.queue.shift();
    }
    S.lastSync = new Date().toLocaleString('ko-KR'); await kvSet('lastSync', S.lastSync);
    await saveCache(); banner(''); render();
  } catch (e) { banner('오프라인/동기화 실패: ' + e.message.slice(0, 80) + (S.queue.length ? ' (대기 ' + S.queue.length + '건)' : '')); }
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
const lockScreen = (html) => { $('#app').innerHTML = '<div class="lock">' + html + '</div>'; };
async function boot() {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
  S.meta = await kvGet('meta');
  S.lastSync = (await kvGet('lastSync')) || '';
  showLock();
}
async function showLock(msg) {
  S.dk = S.dkRaw = null;
  if (!S.meta) {
    lockScreen('<div class="big">🔐 인맥관리</div><div class="sub">처음 사용입니다. Google 계정으로 로그인해 시트에 연결합니다.</div><button class="btn b" id="first">Google 로그인하고 시작</button><div class="err" id="err"></div>');
    $('#first').onclick = firstRun; return;
  }
  const bio = await kvGet('bio'), last = (await kvGet('lastPw')) || 0;
  const bioOk = bio && Date.now() - last < CFG.PASSWORD_DAYS * 86400000;
  lockScreen('<div class="big">🔐 인맥관리</div><input id="pw" type="password" placeholder="비밀번호" autocomplete="current-password">' +
    '<button class="btn b" id="go">잠금 해제</button>' + (bioOk ? '<button class="btn s b" id="bio">Face ID / 지문으로 열기</button>' : '') +
    '<button class="btn s b" id="rec">비밀번호를 잊었어요 (복구키)</button><div class="err" id="err">' + esc(msg || (bio && !bioOk ? '보안을 위해 비밀번호를 다시 입력해 주세요.' : '')) + '</div>');
  $('#go').onclick = () => tryPw($('#pw').value);
  $('#pw').onkeydown = (e) => e.key === 'Enter' && tryPw($('#pw').value);
  if (bioOk) $('#bio').onclick = tryBio;
  $('#rec').onclick = recScreen;
}
async function afterUnlock(u, viaPw) {
  S.dk = u.dk; S.dkRaw = u.dkRaw; if (viaPw) await kvSet('lastPw', Date.now());
  await loadCache(); S.view = 'home'; S.hist = []; render(); armLock();
  if (navigator.onLine) sync();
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
    lockScreen('<div class="big">비밀번호 만들기</div><div class="sub">연락처·생일·가족·경조금 등 민감 정보를 이 비밀번호로 암호화합니다. 잊으면 복구키 없이는 복구할 수 없습니다.</div><input id="p1" type="password" placeholder="비밀번호 (8자 이상)"><input id="p2" type="password" placeholder="비밀번호 확인"><button class="btn b" id="mk">만들기</button><div class="err" id="err"></div>');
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
    const cred = await navigator.credentials.create({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)), rp: { name: '인맥관리' },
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
    if (document.hidden) { const sec = parseInt(localStorage.getItem('autoLock') || '30'); lockTimer = setTimeout(() => showLock(), sec * 1000); }
    else if (lockTimer) { clearTimeout(lockTimer); lockTimer = null; }
  });
  window.addEventListener('online', () => S.dk && sync());
}

// ---------- 화면 ----------
function go(v, arg) { S.hist.push([S.view, S.arg]); S.view = v; S.arg = arg; render(); window.scrollTo(0, 0); }
function back() { const h = S.hist.pop(); if (h) { S.view = h[0]; S.arg = h[1]; } else S.view = 'home'; render(); }
function tab(v) { S.hist = []; S.view = v; S.arg = null; render(); }
function shell(title, body, canBack) {
  const pend = S.queue.length ? ' <span class="tag">대기 ' + S.queue.length + '</span>' : '';
  const nav = [['home', '🏠', '홈'], ['search', '🔍', '검색'], ['inbox', '📥', '수신함'], ['misc', '🗂', '미분류'], ['settings', '⚙️', '설정']]
    .map(([v, i, l]) => '<button data-act="tab" data-v="' + v + '" class="' + (S.view === v ? 'on' : '') + '"><b>' + i + '</b>' + l + '</button>').join('');
  $('#app').innerHTML = '<header>' + (canBack ? '<button data-act="back">‹ 뒤로</button>' : '') + '<h1>' + esc(title) + pend + '</h1><button data-act="sync">⟳</button></header><main>' + body + '</main><nav>' + nav + '</nav>';
}
function render() {
  if (!S.dk) return;
  const v = S.view;
  if (v === 'home') home(); else if (v === 'search') search(); else if (v === 'person') personView(S.arg);
  else if (v === 'form') form(S.arg); else if (v === 'inbox') inbox(); else if (v === 'misc') misc(); else if (v === 'settings') settings();
  else if (v === 'meeting') meetingView(S.arg);
}
const plink = (id, name) => '<a class="tag" data-act="person" data-id="' + esc(id) + '" href="#">' + esc(name) + '</a>';
function meetingCard(m) {
  const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
  return '<div class="item" data-act="meeting" data-id="' + esc(m.ID) + '"><b>' + esc(nd(m['날짜'])) + ' ' + esc(m['제목']) + '</b><div class="sub">' + esc(m['장소']) + ' · ' + esc(m['참석자명']) + '</div></div>';
}
function home() {
  const ms = tbl('만남기록').rows.map((m) => ({ ...m, d: nd(m['날짜']) }));
  const t = today(), tm = addDays(1);
  const soon = ms.filter((m) => m.d === t || m.d === tm).sort((a, b) => a.d.localeCompare(b.d));
  let h = '<div class="card"><h3>오늘·내일 만남</h3>' + (soon.length ? soon.map((m) => {
    const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
    return '<div class="item"><b>' + esc(m.d) + ' ' + esc(m['제목']) + '</b><div class="sub">' + esc(m['장소']) + '</div>' +
      ids.map((i) => { const p = person(i); if (!p) return ''; const last = lastMeet(i, m.ID);
        return '<div style="margin-top:6px">' + plink(i, p['이름']) + ' <span class="sub">' + esc([p['소속'], p['직함']].filter(Boolean).join(' ')) + '</span>' +
          (last ? '<div class="sub pre">지난 만남 ' + esc(nd(last['날짜'])) + ' ' + esc(last['제목']) + (last['다음에 물어볼 것'] ? '\n❓ ' + esc(last['다음에 물어볼 것']) : '') + '</div>' : '') + '</div>'; }).join('') + '</div>';
  }).join('') : '<div class="sub">예정된 만남이 없습니다.</div>') + '</div>';
  const recent = ms.filter((m) => m.d <= t).sort((a, b) => b.d.localeCompare(a.d)).slice(0, 5);
  h += '<div class="card"><h3>최근 만남</h3>' + recent.map(meetingCard).join('') + '</div>';
  const bd = upcomingBirthdays(); if (bd.length) h += '<div class="card"><h3>다가오는 생일 (30일, 양력)</h3>' + bd.map((b) => '<div class="row"><span>' + plink(b.p.ID, b.p['이름']) + '</span><span class="sub">' + esc(b.md) + ' (D-' + b.d + ')</span></div>').join('') + '</div>';
  const pend = tbl('수신함').rows.filter((r) => r['상태'] !== '처리됨').length;
  if (pend) h += '<div class="card" data-act="tab" data-v="inbox" style="cursor:pointer">📥 수신함에 처리 대기 <b>' + pend + '</b>건</div>';
  h += '<div class="sub" style="margin:8px 4px">마지막 동기화: ' + esc(S.lastSync || '없음') + '</div>';
  shell('인맥관리', h);
}
function lastMeet(pid, excludeId) {
  return tbl('만남기록').rows.filter((m) => m.ID !== excludeId && (m['참석자ID'] || '').split(',').map((s) => s.trim()).includes(pid) && nd(m['날짜']) <= today())
    .sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜'])))[0];
}
function upcomingBirthdays() {
  const out = [], now = new Date(); now.setHours(0, 0, 0, 0);
  for (const p of tbl('인물').rows) {
    const m = String(p['생일'] || '').match(/(?:(\d{4})\D+)?(\d{1,2})\D+(\d{1,2})/); if (!m) continue;
    let d = new Date(now.getFullYear(), +m[2] - 1, +m[3]); if (d < now) d = new Date(now.getFullYear() + 1, +m[2] - 1, +m[3]);
    const diff = Math.round((d - now) / 86400000); if (diff <= 30) out.push({ p, md: m[2] + '/' + m[3], d: diff });
  }
  return out.sort((a, b) => a.d - b.d);
}
function search() {
  const q = S.q.trim().toLowerCase();
  const rows = tbl('인물').rows.filter((p) => !q || ['이름', '영어이름', '소속', '직함', '관계', '관심사/특징', '태그', '메모'].some((h) => String(p[h] || '').toLowerCase().includes(q)));
  shell('검색', '<input id="q" placeholder="이름, 소속, 특징, 태그…" value="' + esc(S.q) + '" autofocus><div class="card">' +
    (rows.map((p) => '<div class="item" data-act="person" data-id="' + esc(p.ID) + '"><b>' + esc(p['이름']) + '</b> <span class="sub">' + esc(p['영어이름']) + '</span><div class="sub">' + esc([p['소속'], p['직함'], p['관계']].filter(Boolean).join(' · ')) + '</div></div>').join('') || '<div class="sub">결과 없음</div>') +
    '</div><button class="btn b" data-act="newPerson">+ 새 인물</button>');
  const i = $('#q'); i.oninput = () => { S.q = i.value; const pos = i.selectionStart; search(); const j = $('#q'); j.focus(); j.setSelectionRange(pos, pos); };
}
function field(label, val, pre) { return val ? '<div class="row"><span class="sub">' + esc(label) + '</span><span' + (pre ? ' class="pre"' : '') + ' style="text-align:right;max-width:70%">' + esc(val) + '</span></div>' : ''; }
function personView(id) {
  const p = person(id); if (!p) return shell('인물', '없는 인물입니다', true);
  const ms = tbl('만남기록').rows.filter((m) => (m['참석자ID'] || '').split(',').map((s) => s.trim()).includes(id)).sort((a, b) => nd(b['날짜']).localeCompare(nd(a['날짜'])));
  const cs = tbl('경조사').rows.filter((c) => c['인물ID'] === id);
  let h = '<div class="card"><div class="big">' + esc(p['이름']) + ' <span class="sub">' + esc(p['영어이름']) + '</span></div>' +
    PERSON_F.slice(2).filter((f) => f !== '미분류' && f !== '태그').map((f) => field(f, p[f], f === '관심사/특징' || f === '메모' || f === '가족관계')).join('') +
    (p['태그'] ? '<div style="margin-top:6px">' + p['태그'].split(',').map((t) => '<span class="tag">' + esc(t.trim()) + '</span>').join('') + '</div>' : '') + '</div>';
  if (p['미분류']) h += '<div class="card"><h3>미분류 메모</h3><div class="pre">' + esc(p['미분류']) + '</div></div>';
  h += '<div class="card"><h3>만남 (' + ms.length + ')</h3>' + ms.map((m) => {
    const sum = (m['대화 요약'] || '').split('\n').filter((l) => l.startsWith('[' + p['이름'] + ']')).join('\n') || m['대화 요약'] || '';
    return '<div class="item" data-act="meeting" data-id="' + esc(m.ID) + '"><b>' + esc(nd(m['날짜'])) + ' ' + esc(m['제목']) + '</b><div class="sub pre">' + esc(sum.slice(0, 160)) + '</div>' +
      (m['다음에 물어볼 것'] ? '<div class="sub">❓ ' + esc(m['다음에 물어볼 것']) + '</div>' : '') + '</div>'; }).join('') + '</div>';
  h += '<div class="card"><h3>경조사 (' + cs.length + ')</h3>' + cs.map((c) => '<div class="row"><span>' + esc(nd(c['날짜'])) + ' ' + esc(c['내용']) + '</span><span class="sub">' + esc([c['구분'], c['금액'] ? Number(String(c['금액']).replace(/\D/g, '')).toLocaleString() + '원' : '', c['참석 여부']].filter(Boolean).join(' · ')) + '</span></div>').join('') + '</div>';
  h += '<button class="btn" data-act="edit" data-sheet="인물" data-id="' + esc(id) + '">편집</button><button class="btn s" data-act="newMeeting" data-id="' + esc(id) + '">+ 만남</button><button class="btn s" data-act="newCeremony" data-id="' + esc(id) + '">+ 경조사</button>';
  shell(p['이름'], h, true);
}
function meetingView(id) {
  const m = tbl('만남기록').rows.find((r) => r.ID === id); if (!m) return shell('만남', '없음', true);
  const ids = (m['참석자ID'] || '').split(',').map((s) => s.trim()).filter(Boolean);
  shell(m['제목'], '<div class="card">' + field('날짜', nd(m['날짜'])) + field('장소', m['장소']) + field('유형', m['유형']) +
    '<div class="row"><span class="sub">참석자</span><span>' + ids.map((i) => plink(i, (person(i) || {})['이름'] || i)).join('') + '</span></div></div>' +
    '<div class="card"><h3>대화 요약</h3><div class="pre">' + esc(m['대화 요약']) + '</div></div>' + (m['다음에 물어볼 것'] ? '<div class="card"><h3>다음에 물어볼 것</h3><div class="pre">' + esc(m['다음에 물어볼 것']) + '</div></div>' : '') +
    (m['미분류'] ? '<div class="card"><h3>미분류</h3><div class="pre">' + esc(m['미분류']) + '</div></div>' : '') +
    '<button class="btn" data-act="edit" data-sheet="만남기록" data-id="' + esc(id) + '">편집</button>', true);
}
function form(a) {
  const { sheet, id, init } = a; const t = tbl(sheet); const cur = id ? t.rows.find((r) => r.ID === id) : { ...(init || {}) };
  const skip = ['ID', '참석자ID', '인물ID', '참석자명', '인물명'];
  const hs = t.headers.filter((h) => !skip.includes(h));
  const longs = ['대화 요약', '다음에 물어볼 것', '메모', '미분류', '관심사/특징', '가족관계', '주소'];
  let h = '<div class="card">';
  if (sheet === '만남기록') h += '<label>참석자 (이름을 쉼표로 구분)</label><input id="f_att" value="' + esc(cur['참석자명'] || '') + '">';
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
  if (sheet === '인물' && !id) { S.hist.pop(); S.view = 'person'; S.arg = nid; render(); } else back();
}
function inbox() {
  const rows = tbl('수신함').rows.filter((r) => r['상태'] !== '처리됨');
  shell('수신함', '<div class="sub" style="margin:4px">Claude에게 말한 내용 중 칸이 없거나 미처리인 것들입니다.</div>' + (rows.map((r) => '<div class="card"><div class="sub">' + esc(r['입력시각']) + '</div><div class="pre">' + esc(r['원문']) + '</div>' + (r['처리메모'] ? '<div class="sub">' + esc(r['처리메모']) + '</div>' : '') +
    '<button class="btn s" data-act="inboxDone" data-id="' + r._row + '">처리 완료</button></div>').join('') || '<div class="card sub">대기 중인 항목이 없습니다.</div>'));
}
function misc() {
  const ps = tbl('인물').rows.filter((p) => p['미분류']), ms = tbl('만남기록').rows.filter((m) => m['미분류']), fd = tbl('필드사전').rows;
  shell('미분류', '<div class="card"><h3>인물 (' + ps.length + ')</h3>' + ps.map((p) => '<div class="item" data-act="person" data-id="' + p.ID + '"><b>' + esc(p['이름']) + '</b><div class="sub pre">' + esc(p['미분류']) + '</div></div>').join('') + '</div>' +
    '<div class="card"><h3>만남 (' + ms.length + ')</h3>' + ms.map((m) => '<div class="item" data-act="meeting" data-id="' + m.ID + '"><b>' + esc(m['제목']) + '</b><div class="sub pre">' + esc(m['미분류']) + '</div></div>').join('') + '</div>' +
    '<div class="card"><h3>필드사전 (칸 추가 후보)</h3>' + (fd.map((r) => '<div class="row"><span>' + esc(r['임시 필드명']) + ' <span class="sub">' + esc(r['대상 시트']) + '</span></span><span class="sub">' + esc(r['발견 횟수']) + '회 · ' + esc(r['승격 상태']) + '</span></div>').join('') || '<div class="sub">없음</div>') + '</div>');
}
async function settings() {
  const bio = await kvGet('bio'), al = localStorage.getItem('autoLock') || '30';
  const plain = countPlain();
  shell('설정', '<div class="card"><h3>동기화</h3><div class="sub">마지막: ' + esc(S.lastSync || '없음') + ' · 대기 ' + S.queue.length + '건</div><button class="btn" data-act="sync">지금 동기화</button></div>' +
    '<div class="card"><h3>보안</h3><label>자동 잠금 (백그라운드 후 초)</label><select id="al">' + [0, 30, 60, 300].map((n) => '<option value="' + n + '"' + (String(n) === al ? ' selected' : '') + '>' + (n ? n + '초' : '즉시') + '</option>').join('') + '</select>' +
    '<button class="btn s" data-act="bioReg">' + (bio ? '생체인증 재등록' : 'Face ID / 지문 등록') + '</button><button class="btn s" data-act="chpw">비밀번호 변경</button><button class="btn s" data-act="newRec">복구키 재발급</button><button class="btn w" data-act="lock">지금 잠금</button></div>' +
    '<div class="card"><h3>민감 정보 암호화</h3><div class="sub">시트에 평문으로 남은 민감 셀: <b>' + plain + '</b>개</div><button class="btn" data-act="encAll">시트의 민감 정보 암호화 적용</button></div>');
  $('#al').onchange = (e) => localStorage.setItem('autoLock', e.target.value);
}
function countPlain() { let n = 0; for (const s of Object.keys(SENS)) for (const r of tbl(s).rows) for (const h of SENS[s]) if (r[h] && !String(r[h]).startsWith('⚠')) n++; return n; }
async function encryptAll() {
  if (!confirm('시트의 연락처/이메일/생일/가족관계/주소/경조금 금액·메모를 암호화합니다. 이후 Claude는 이 칸을 읽지 못합니다. 진행할까요?')) return;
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
  else if (a === 'person') go('person', id); else if (a === 'meeting') go('meeting', id);
  else if (a === 'edit') go('form', { sheet: el.dataset.sheet, id });
  else if (a === 'newPerson') go('form', { sheet: '인물' });
  else if (a === 'newMeeting') go('form', { sheet: '만남기록', init: { '참석자명': person(id)['이름'], '날짜': today() } });
  else if (a === 'newCeremony') go('form', { sheet: '경조사', init: { '인물명': person(id)['이름'], '날짜': today(), '구분': '보냄' } });
  else if (a === 'save') saveForm();
  else if (a === 'inboxDone') { const row = +id; const r = tbl('수신함').rows.find((x) => x._row === row); r['상태'] = '처리됨'; S.queue.push({ op: 'raw', sheet: '수신함', row, state: '처리됨' }); await saveCache(); render(); if (navigator.onLine) sync(); }
  else if (a === 'bioReg') bioRegister(); else if (a === 'lock') showLock();
  else if (a === 'encAll') encryptAll();
  else if (a === 'chpw') { const n = prompt('새 비밀번호 (8자 이상)'); if (n && n.length >= 8) { S.meta = await P.rewrapPassword(S.meta, S.dkRaw, n); await kvSet('meta', S.meta); await kvDel('bio'); try { await Sheets.getToken(); await saveMeta(); alert('변경되었습니다. 생체인증은 다시 등록해 주세요.'); } catch (x) { alert('시트 저장 실패 — 온라인에서 다시 시도: ' + x.message); } } }
  else if (a === 'newRec') { try { const r = await P.reissueRecovery(S.meta, S.dkRaw); await Sheets.getToken(); S.meta = r.meta; await saveMeta(); await kvSet('meta', S.meta); alert('새 복구키 (지금만 표시):\n\n' + r.recovery); } catch (x) { alert('실패: ' + x.message); } }
});
boot();
window.__S = S;
})();

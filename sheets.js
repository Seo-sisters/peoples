// Google Sheets 연동 (OAuth 토큰: Google Identity Services)
(function () {
  const C = () => window.CONFIG, BASE = 'https://sheets.googleapis.com/v4/spreadsheets/';
  const NAMES = ['인물', '만남기록', '경조사', '수신함', '필드사전', '앱설정', '이력', '모임', '사진'], REQ = 6;
  let token = null, exp = 0;
  function loadGsi() {
    return new Promise((res, rej) => {
      if (window.google && google.accounts && google.accounts.oauth2) return res();
      const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client';
      s.onload = res; s.onerror = () => rej(new Error('Google 로그인 스크립트를 불러오지 못했습니다(오프라인?)')); document.head.appendChild(s);
    });
  }
  // 토큰을 기기 안에 암호화해 보관(앱이 열려 있는 동안 unlock 후 bind). 1시간 안에는 다시 로그인하지 않음
  let store = null;
  async function restore() {
    if (token && Date.now() < exp - 60000) return true;
    if (!store) return false;
    try { const o = await store.load(); if (o && o.token && Date.now() < o.exp - 60000) { token = o.token; exp = o.exp; return true; } } catch (e) {}
    return false;
  }
  async function bind(s) { store = s; if (s && token && Date.now() < exp - 60000) { try { await s.save({ token, exp }); } catch (e) {} } }
  function clear() { token = null; exp = 0; store = null; }
  async function getToken(force) {
    if (!force && (await restore())) return token;
    await loadGsi();
    const ask = (prompt) => new Promise((res, rej) => {
      const client = google.accounts.oauth2.initTokenClient({
        client_id: C().CLIENT_ID, scope: C().SCOPE, hint: C().LOGIN_HINT || 'twobok.ai@gmail.com',
        callback: (r) => { if (r.error) return rej(Object.assign(new Error(r.error), { code: r.error })); res(r); },
        error_callback: (e) => rej(Object.assign(new Error(e.type || 'auth_error'), { code: e.type }))
      });
      client.requestAccessToken({ prompt });
    });
    let r;
    try { r = await ask(''); } catch (e) { if (/interaction_required|consent_required|login_required|immediate_failed/.test(e.code || e.message)) r = await ask('select_account'); else throw e; }
    token = r.access_token; exp = Date.now() + (r.expires_in || 3600) * 1000;
    if (store) { try { await store.save({ token, exp }); } catch (e) {} }
    return token;
  }
  async function call(path, opt) {
    const t = await getToken();
    const ac = new AbortController(), to = setTimeout(() => ac.abort(), 20000);
    const r = await fetch(BASE + C().SHEET_ID + path, { ...opt, signal: ac.signal, headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' } });
    clearTimeout(to);
    if (!r.ok) throw new Error('Sheets ' + r.status + ' ' + (await r.text()).slice(0, 200));
    return r.json();
  }
  const q = encodeURIComponent;
  async function load() {
    let names = NAMES, j;
    try { j = await call('/values:batchGet?' + names.map((n) => 'ranges=' + q(n)).join('&') + '&valueRenderOption=FORMATTED_VALUE'); }
    catch (e) {
      if (!/Unable to parse range|400/.test(e.message)) throw e;
      // 없는 선택 시트(이력/모임/사진)가 있으면 실제 있는 시트만 읽는다
      let have = null;
      try { const m = await call('?fields=sheets.properties.title'); have = m.sheets.map((s) => s.properties.title); } catch (x) {}
      names = have ? NAMES.filter((n, i) => i < REQ || have.includes(n)) : NAMES.slice(0, REQ);
      j = await call('/values:batchGet?' + names.map((n) => 'ranges=' + q(n)).join('&') + '&valueRenderOption=FORMATTED_VALUE');
    }
    const out = {};
    NAMES.forEach((n) => (out[n] = { headers: [], rows: [] }));
    j.valueRanges.forEach((vr, i) => {
      const v = vr.values || []; const headers = (v[0] || []).slice();
      const rows = v.slice(1).map((r, k) => { const o = { _row: k + 2 }; headers.forEach((h, c) => (o[h] = r[c] == null ? '' : String(r[c]))); return o; })
        .filter((o) => headers.some((h) => o[h] !== ''));
      out[names[i]] = { headers, rows };
    });
    return out;
  }
  const colL = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const updateRow = (sheet, row, vals) => call('/values/' + q(sheet + '!A' + row + ':' + colL(vals.length) + row) + '?valueInputOption=RAW',
    { method: 'PUT', body: JSON.stringify({ values: [vals] }) });
  const appendRow = (sheet, vals) => call('/values/' + q(sheet + '!A1') + ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS',
    { method: 'POST', body: JSON.stringify({ values: [vals] }) });
  const writeAll = (sheet, rows) => call('/values/' + q(sheet + '!A2:' + colL(rows[0].length) + (rows.length + 1)) + '?valueInputOption=RAW',
    { method: 'PUT', body: JSON.stringify({ values: rows }) });
  window.Sheets = { getToken, load, updateRow, appendRow, writeAll, NAMES, bind, clear, hasToken: restore };
})();

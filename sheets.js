// Google Sheets 연동 (OAuth 토큰: Google Identity Services)
(function () {
  const C = () => window.CONFIG, BASE = 'https://sheets.googleapis.com/v4/spreadsheets/';
  const NAMES = ['인물', '만남기록', '경조사', '수신함', '필드사전', '앱설정', '이력'];
  let token = null, exp = 0, client = null;
  function loadGsi() {
    return new Promise((res, rej) => {
      if (window.google && google.accounts && google.accounts.oauth2) return res();
      const s = document.createElement('script'); s.src = 'https://accounts.google.com/gsi/client';
      s.onload = res; s.onerror = () => rej(new Error('Google 로그인 스크립트를 불러오지 못했습니다(오프라인?)')); document.head.appendChild(s);
    });
  }
  async function getToken(force) {
    if (token && Date.now() < exp - 60000 && !force) return token;
    await loadGsi();
    return new Promise((res, rej) => {
      client = google.accounts.oauth2.initTokenClient({
        client_id: C().CLIENT_ID, scope: C().SCOPE,
        callback: (r) => { if (r.error) return rej(new Error(r.error)); token = r.access_token; exp = Date.now() + (r.expires_in || 3600) * 1000; res(token); },
        error_callback: (e) => rej(new Error(e.type || 'auth_error'))
      });
      client.requestAccessToken({ prompt: token ? '' : 'select_account' });
    });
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
    const qs = NAMES.map((n) => 'ranges=' + q(n)).join('&');
    const j = await call('/values:batchGet?' + qs + '&valueRenderOption=FORMATTED_VALUE');
    const out = {};
    j.valueRanges.forEach((vr, i) => {
      const v = vr.values || []; const headers = (v[0] || []).slice();
      const rows = v.slice(1).map((r, k) => { const o = { _row: k + 2 }; headers.forEach((h, c) => (o[h] = r[c] == null ? '' : String(r[c]))); return o; })
        .filter((o) => headers.some((h) => o[h] !== ''));
      out[NAMES[i]] = { headers, rows };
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
  window.Sheets = { getToken, load, updateRow, appendRow, writeAll, NAMES };
})();

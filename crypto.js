// 암호화 모듈: 데이터키(DK, AES-256-GCM)를 비밀번호/복구키로 각각 감싸서 시트(앱설정)에 저장
(function (root) {
  const subtle = (root.crypto || require('crypto').webcrypto).subtle;
  const rnd = (n) => (root.crypto || require('crypto').webcrypto).getRandomValues(new Uint8Array(n));
  const enc = new TextEncoder(), dec = new TextDecoder();
  const ITER = 310000;
  const b64 = (u8) => { let s = ''; u8 = new Uint8Array(u8); for (let i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]); return btoa(s); };
  const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
  const PREFIX = 'enc:v1:';

  async function kdf(secret, salt, iter) {
    const base = await subtle.importKey('raw', enc.encode(secret), 'PBKDF2', false, ['deriveKey']);
    return subtle.deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' }, base,
      { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
  }
  async function aesEnc(key, bytes) {
    const iv = rnd(12);
    const ct = new Uint8Array(await subtle.encrypt({ name: 'AES-GCM', iv }, key, bytes));
    const out = new Uint8Array(12 + ct.length); out.set(iv); out.set(ct, 12); return out;
  }
  async function aesDec(key, bytes) {
    return new Uint8Array(await subtle.decrypt({ name: 'AES-GCM', iv: bytes.slice(0, 12) }, key, bytes.slice(12)));
  }
  const normRec = (r) => r.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
  function newRecoveryKey() {
    const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; const b = rnd(20); let s = '';
    for (let i = 0; i < 20; i++) s += A[b[i] % 32];
    return s.match(/.{4}/g).join('-');
  }
  // 최초 설정: 시트 앱설정에 저장할 객체와 복구키, 사용 가능한 DK 반환
  async function setup(password) {
    const dkRaw = rnd(32), recovery = newRecoveryKey();
    const saltP = rnd(16), saltR = rnd(16);
    const kp = await kdf(password, saltP, ITER), kr = await kdf(normRec(recovery), saltR, ITER);
    const meta = { v: 1, iter: ITER, saltP: b64(saltP), saltR: b64(saltR),
      wrapP: b64(await aesEnc(kp, dkRaw)), wrapR: b64(await aesEnc(kr, dkRaw)) };
    return { meta, recovery, dk: await importDK(dkRaw, true), dkRaw };
  }
  const importDK = (raw, extractable) => subtle.importKey('raw', raw, 'AES-GCM', !!extractable, ['encrypt', 'decrypt']);
  async function unlock(meta, password) {
    try { const raw = await aesDec(await kdf(password, unb64(meta.saltP), meta.iter), unb64(meta.wrapP));
      return { dk: await importDK(raw, true), dkRaw: raw }; } catch (e) { return null; }
  }
  async function unlockRecovery(meta, recovery) {
    try { const raw = await aesDec(await kdf(normRec(recovery), unb64(meta.saltR), meta.iter), unb64(meta.wrapR));
      return { dk: await importDK(raw, true), dkRaw: raw }; } catch (e) { return null; }
  }
  // 비밀번호 변경: 같은 DK를 새 비밀번호로 다시 감쌈 (데이터 재암호화 불필요)
  async function rewrapPassword(meta, dkRaw, newPassword) {
    const salt = rnd(16); const k = await kdf(newPassword, salt, meta.iter);
    return { ...meta, saltP: b64(salt), wrapP: b64(await aesEnc(k, dkRaw)) };
  }
  // 복구키 재발급: 새 복구키로 DK를 다시 감쌈
  async function reissueRecovery(meta, dkRaw) {
    const recovery = newRecoveryKey(), salt = rnd(16); const k = await kdf(normRec(recovery), salt, meta.iter);
    return { meta: { ...meta, saltR: b64(salt), wrapR: b64(await aesEnc(k, dkRaw)) }, recovery };
  }
  const isEnc = (v) => typeof v === 'string' && v.startsWith(PREFIX);
  async function encField(dk, text) {
    if (text === '' || text == null || isEnc(text)) return text;
    return PREFIX + b64(await aesEnc(dk, enc.encode(String(text))));
  }
  async function decField(dk, v) {
    if (!isEnc(v)) return v;
    try { return dec.decode(await aesDec(dk, unb64(v.slice(PREFIX.length)))); } catch (e) { return '⚠복호화 실패'; }
  }
  const encJSON = async (dk, obj) => b64(await aesEnc(dk, enc.encode(JSON.stringify(obj))));
  const decJSON = async (dk, s) => JSON.parse(dec.decode(await aesDec(dk, unb64(s))));
  const api = { setup, unlock, unlockRecovery, rewrapPassword, reissueRecovery, isEnc, encField, decField, encJSON, decJSON, importDK, b64, unb64, newRecoveryKey, PREFIX };
  if (typeof module !== 'undefined') module.exports = api; else root.PCrypto = api;
})(typeof self !== 'undefined' ? self : globalThis);

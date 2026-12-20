// Jembatan google.script.run -> POST ke Web App Apps Script. Dipakai hanya di luar Apps Script (PWA/APK).
(function () {
  if (window.google && google.script && google.script.run) return;

  const TIMEOUT_MS = 120000;
  const MSG_TIMEOUT = 'Server terlalu lama merespons. Muat ulang data untuk memastikan perubahan sudah tersimpan sebelum mengulang.';
  const isAbort = e => e && e.name === 'AbortError';

  async function rpc(fn, args) {
    const url = (window.SABS_CONFIG || {}).API_URL || '';
    if (!url || url.startsWith('PASTE_')) throw new Error('API_URL belum diisi di config.js');
    const ctl = new AbortController();
    const timer = setTimeout(() => ctl.abort(), TIMEOUT_MS);
    try {
      let res;
      try {
        res = await fetch(url, {
          method: 'POST', redirect: 'follow',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // text/plain: tanpa preflight CORS
          body: JSON.stringify({ fn, args: args || [] }), signal: ctl.signal
        });
      } catch (e) {
        throw new Error(isAbort(e) ? MSG_TIMEOUT : 'Tidak ada koneksi ke server. Periksa internet Anda.');
      }
      let j;
      try { j = await res.json(); } catch (e) {
        throw new Error(isAbort(e) ? MSG_TIMEOUT : 'Respons server tidak valid. Periksa deployment Apps Script (akses: Anyone).');
      }
      if (!j || !j.ok) throw new Error((j && j.error) || 'Terjadi kesalahan');
      return j.result;
    } finally { clearTimeout(timer); }
  }

  function make(ok, no) {
    return new Proxy({}, {
      get(_, name) {
        if (typeof name === 'symbol' || name === 'then') return undefined;   // jangan dianggap Promise
        if (name === 'withSuccessHandler') return f => make(f, no);
        if (name === 'withFailureHandler') return f => make(ok, f);
        if (name === 'withUserObject') return () => make(ok, no);
        return (...args) => {
          rpc(String(name), args).then(r => { if (ok) ok(r); }, e => { if (no) no(e); else console.error(e); });
        };
      }
    });
  }
  window.google = { script: { run: make(null, null) } };
})();

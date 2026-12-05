/* Pengganti google.script.run agar index.html yang sama bisa jalan di luar Apps Script (GitHub Pages / APK). */
(function () {
  if (window.google && google.script && google.script.run) return; // di dalam Apps Script: tidak dipakai
  var URL_ = (window.SABS_CONFIG || {}).API_URL || '';
  async function rpc(fn, args) {
    if (!URL_ || URL_.indexOf('PASTE_') === 0) throw new Error('API_URL belum diisi di config.js');
    var res;
    try {
      res = await fetch(URL_, { method: 'POST', redirect: 'follow',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' }, // text/plain: tanpa preflight CORS
        body: JSON.stringify({ fn: fn, args: args }) });
    } catch (e) { throw new Error('Tidak ada koneksi ke server. Periksa internet Anda.'); }
    var j;
    try { j = await res.json(); } catch (e) { throw new Error('Respons server tidak valid. Periksa deployment Apps Script (akses: Anyone).'); }
    if (!j.ok) throw new Error(j.error || 'Terjadi kesalahan');
    return j.result;
  }
  function make(ok, no) {
    return new Proxy({}, { get: function (_, name) {
      if (name === 'withSuccessHandler') return function (f) { return make(f, no); };
      if (name === 'withFailureHandler') return function (f) { return make(ok, f); };
      if (name === 'withUserObject') return function () { return make(ok, no); };
      return function () {
        var args = Array.prototype.slice.call(arguments);
        rpc(String(name), args).then(function (r) { if (ok) ok(r); }, function (e) { if (no) no(e); else console.error(e); });
      };
    } });
  }
  window.google = { script: { run: make(null, null) } };
})();

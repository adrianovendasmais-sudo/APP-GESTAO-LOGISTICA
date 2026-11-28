// Faz o app (PWA no Cloudflare/GitHub) falar com o Apps Script,
// imitando google.script.run. Assim todos os aparelhos usam a mesma planilha.
(function () {
  var URL_API = window.PB_API_URL || '';
  if (!/^https:\/\/script\.google(usercontent)?\.com\/.+/.test(URL_API)) {
    console.warn('config.js sem URL válida do Apps Script — modo local.');
    return; // sem URL: o aviso vermelho continua aparecendo
  }
  function chamar(fn, args, ok, erro) {
    fetch(URL_API, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' }, // evita preflight CORS
      body: JSON.stringify({ fn: fn, args: args }),
      redirect: 'follow'
    })
      .then(function (r) { return r.json(); })
      .then(function (j) {
        if (j && j.ok) ok && ok(j.result);
        else erro && erro(new Error((j && j.error) || 'Erro no servidor'));
      })
      .catch(function (e) { erro && erro(e); });
  }
  function criar(ok, erro) {
    return new Proxy({}, {
      get: function (_, nome) {
        if (nome === 'withSuccessHandler') return function (f) { return criar(f, erro); };
        if (nome === 'withFailureHandler') return function (f) { return criar(ok, f); };
        if (nome === 'withUserObject') return function () { return criar(ok, erro); };
        if (nome === 'appUrl') return function () { ok && ok(location.href.split('#')[0]); };
        return function () { chamar(String(nome), Array.prototype.slice.call(arguments), ok, erro); };
      }
    });
  }
  window.google = window.google || {};
  window.google.script = { run: criar(null, null), host: { close: function () {} } };
})();

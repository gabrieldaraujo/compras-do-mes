// Ponte: faz o código do app (feito para o Apps Script) funcionar no GitHub Pages.
// Cada google.script.run.withSuccessHandler(ok).withFailureHandler(falha).appX(args) vira um pedido à API,
// com a sessão do login do Google. Sem login, os pedidos esperam numa fila até a pessoa entrar.
(function () {
  window.google = window.google || {};
  var fila = [], pedindoLogin = false, botaoFeito = false;

  function sessao() { return localStorage.getItem('sessao') || ''; }

  function enviar(p) {
    if (!sessao()) { fila.push(p); pedeLogin(); return; }
    fetch(CONFIG.API_URL, {
      method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ acao: 'chamar', fn: p.fn, args: p.args, sessao: sessao() })
    }).then(function (r) { return r.json(); }).then(function (j) {
      if (j.erro === 'sessao') { localStorage.removeItem('sessao'); fila.push(p); pedeLogin(); return; }
      if (j.erro) { erro(p, j.msg || j.erro); return; }
      if (p.ok) p.ok(j.dados, p.user);
    }).catch(function () { erro(p, 'Sem conexão com o servidor. Confira a internet e tente de novo.'); });
  }
  function erro(p, msg) { if (p.falha) p.falha({ message: msg, toString: function () { return msg; } }, p.user); else console.error(msg); }

  function runner(ok, falha, user) {
    return new Proxy({}, {
      get: function (_, k) {
        if (k === 'withSuccessHandler') return function (f) { return runner(f, falha, user); };
        if (k === 'withFailureHandler') return function (f) { return runner(ok, f, user); };
        if (k === 'withUserObject') return function (u) { return runner(ok, falha, u); };
        return function () { enviar({ fn: String(k), args: Array.prototype.slice.call(arguments), ok: ok, falha: falha, user: user }); };
      }
    });
  }
  function instala() {
    window.google = window.google || {};
    if (!google.script || !google.script.__ponte) {
      google.script = {};
      Object.defineProperty(google.script, 'run', { get: function () { return runner(null, null, null); } });
      google.script.__ponte = true;
    }
  }
  instala();

  // ----- login -----
  function el(id) { return document.getElementById(id); }
  function pedeLogin() {
    if (pedindoLogin) return; pedindoLogin = true;
    var mostra = function () {
      el('loginTela').classList.add('on');
      if (window.google && google.accounts && google.accounts.id && !botaoFeito) {
        google.accounts.id.renderButton(el('loginBotao'), { theme: 'filled_black', size: 'large', shape: 'pill', text: 'signin_with', locale: 'pt-BR' });
        botaoFeito = true;
      }
      if (window.google && google.accounts && google.accounts.id) google.accounts.id.prompt();
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mostra); else mostra();
  }
  window.ponteGoogleCarregou = function () {
    instala();
    google.accounts.id.initialize({ client_id: CONFIG.CLIENT_ID, callback: aoEntrar, auto_select: true, cancel_on_tap_outside: false });
    if (pedindoLogin) { pedindoLogin = false; pedeLogin(); }
  };
  function aoEntrar(resp) {
    el('loginErro').textContent = 'Entrando…';
    fetch(CONFIG.API_URL, {
      method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ acao: 'login', idToken: resp.credential })
    }).then(function (r) { return r.json(); }).then(function (j) {
      if (j.erro) { el('loginErro').textContent = j.msg || j.erro; return; }
      localStorage.setItem('sessao', j.sessao);
      el('loginErro').textContent = '';
      el('loginTela').classList.remove('on'); pedindoLogin = false;
      var f = fila; fila = []; f.forEach(enviar);
    }).catch(function () { el('loginErro').textContent = 'Sem conexão com o servidor.'; });
  }
  window.sairDaConta = function () {
    localStorage.removeItem('sessao');
    if (window.google && google.accounts && google.accounts.id) google.accounts.id.disableAutoSelect();
    location.reload();
  };

  // app instalável / abre sem internet (só a tela; os dados vêm da planilha)
  if ('serviceWorker' in navigator) window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
})();

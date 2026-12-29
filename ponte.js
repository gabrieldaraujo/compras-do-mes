// Ponte: faz o código do app (feito para o Apps Script) funcionar no GitHub Pages.
// Cada google.script.run.withSuccessHandler(ok).withFailureHandler(falha).appX(args) roda a função do app aqui mesmo
// (servidor.js), e só a leitura/gravação da planilha e a leitura de fotos vão ao servidor do Google, com o login.
(function () {
  window.google = window.google || {};
  var pedindoLogin = false, botaoFeito = false;

  function sessao() { return localStorage.getItem('sessao') || ''; }

  // pedido ao servidor do Google (API Financeiro), com a sessão do login. Sem sessão, espera o login.
  var esperando = [];
  function api(acao, dados) {
    return new Promise(function (ok, falha) {
      function tenta() {
        if (!sessao()) { esperando.push(tenta); pedeLogin(); return; }
        fetch(CONFIG.API_URL, {
          method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ acao: acao, dados: dados, sessao: sessao() })
        }).then(function (r) { return r.json(); }).then(function (j) {
          if (j.erro === 'sessao') { localStorage.removeItem('sessao'); esperando.push(tenta); pedeLogin(); return; }
          if (j.erro) falha(new Error(j.msg || j.erro)); else ok(j.dados);
        }).catch(function () { falha(new Error('Sem conexão com o servidor. Confira a internet e tente de novo.')); });
      }
      tenta();
    });
  }
  window.apiFinanceiro = api;
  if (sessao() && window.Servidor) Servidor.preparar(api); // já busca a planilha enquanto a tela monta

  function enviar(p) {
    var mostrada = null; // a prévia (cópia guardada) aparece na hora; a resposta nova só redesenha se mudou algo
    Servidor.chamar(p.fn, p.args, api, function (pv) { mostrada = JSON.stringify(pv); if (p.ok) p.ok(pv, p.user); })
      .then(function (d) { if (p.ok && JSON.stringify(d) !== mostrada) p.ok(d, p.user); })
      .catch(function (e) { erro(p, String(e && e.message || e)); });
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
      var f = esperando; esperando = []; f.forEach(function (t) { t(); });
    }).catch(function () { el('loginErro').textContent = 'Sem conexão com o servidor.'; });
  }
  window.sairDaConta = function () {
    localStorage.removeItem('sessao');
    if (window.Servidor) Servidor.esquecerTudo();
    if (window.google && google.accounts && google.accounts.id) google.accounts.id.disableAutoSelect();
    location.reload();
  };

  // app instalável / abre sem internet (só a tela; os dados vêm da planilha)
  if ('serviceWorker' in navigator) window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
})();

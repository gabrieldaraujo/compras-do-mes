// Gerado por build.js a partir das Partes do app. Não edite aqui.
// Servidor do app rodando no próprio celular/computador.
// As funções do app (as mesmas das Partes) rodam aqui, sobre uma cópia das abas da planilha.
// O servidor do Google (API Financeiro) só entrega as abas, grava as mudanças e lê fotos/PDFs.
// Assim, mudanças na lógica do app não precisam mais de "Nova versão" no Apps Script.
var Servidor = (function () {
  var SO_TAMANHO = ['Importações (texto)']; // abas grandes: só se grava no fim, nunca se lê
  var foto = {};        // nome da aba -> { existe, n, c, v, versao } como veio do servidor
  var info = { tz: 'America/Campo_Grande', nome: '' };
  var textos = {};      // leituras de fotos/PDFs já feitas (chave -> texto)
  var run = null;       // estado da execução atual

  function Precisa(o) { this.o = o; this.message = 'carregando'; }
  function precisa(o) { if (!run.pend) run.pend = o; throw new Precisa(o); }

  // ---------- datas e valores ----------
  function revive(v) { return v && typeof v === 'object' && '$d' in v ? new Date(v.$d) : v; }
  function cod(v) { return v instanceof Date ? { $d: v.getTime() } : v; }
  function codArgs(a) {
    return a.map(function (x) { return Array.isArray(x) ? x.map(function (y) { return Array.isArray(y) ? y.map(cod) : cod(y); }) : cod(x); });
  }
  function copia(v) { return v instanceof Date ? new Date(v.getTime()) : v; }

  // ---------- planilha local ----------
  // Como a planilha: número numa célula com formato de data vira data (dias desde 30/12/1899, no fuso da planilha).
  function serialParaData(n) {
    var utc = Math.round((n - 25569) * 864e5), p = {};
    new Intl.DateTimeFormat('en-US', { timeZone: info.tz, year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric', second: 'numeric', hourCycle: 'h23' })
      .formatToParts(new Date(utc)).forEach(function (x) { p[x.type] = Number(x.value); });
    var off = Date.UTC(p.year, p.month - 1, p.day, p.hour % 24, p.minute, p.second) - utc;
    return new Date(utc - off);
  }
  function ehFormatoData(f) { var t = String(f).replace(/"[^"]*"|\\./g, ''); return !/[#0]/.test(t) && /[dmyh]/i.test(t); }
  function cheia(x) { return x !== '' && x !== null && x !== undefined; }
  function Aba(nome, f) {
    this.nome = nome; this.so = !!f.so;
    this.g = (f.v || []).map(function (r) { return r.map(revive); });
    this.nTam = f.n || 0; this.cTam = f.c || 0;
  }
  Aba.prototype.getName = function () { return this.nome; };
  Aba.prototype.getParent = function () { return planilha; };
  Aba.prototype.getLastRow = function () {
    if (this.so) return this.nTam;
    for (var i = this.g.length - 1; i >= this.nTam; i--) if (this.g[i] && this.g[i].some(cheia)) return i + 1;
    return this.nTam; // fórmulas que mostram "" também contam, como na planilha
  };
  Aba.prototype.getLastColumn = function () {
    if (this.so) return this.cTam;
    var c = this.cTam; this.g.forEach(function (r) { for (var j = r.length - 1; j >= c; j--) if (cheia(r[j])) { c = j + 1; break; } });
    return c;
  };
  Aba.prototype.getMaxRows = function () { return Math.max(this.getLastRow(), 1000); };
  Aba.prototype.getMaxColumns = function () { return Math.max(this.getLastColumn(), 26); };
  Aba.prototype.getRange = function (r, c, nr, nc) {
    if (typeof r === 'string') throw new Error('getRange("A1") não é suportado no app novo.');
    return new Faixa(this, r, c, nr || 1, nc || 1);
  };
  Aba.prototype.getDataRange = function () { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); };
  Aba.prototype.op = function (m, args) { run.ops.push({ aba: this.nome, m: m, a: codArgs(args) }); run.tocadas[this.nome] = 1; return this; };
  Aba.prototype.deleteRow = function (r) { this.g.splice(r - 1, 1); if (r <= this.nTam) this.nTam--; return this.op('deleteRow', [r]); };
  Aba.prototype.deleteRows = function (r, n) { this.g.splice(r - 1, n); if (r <= this.nTam) this.nTam = Math.max(r - 1, this.nTam - n); return this.op('deleteRows', [r, n]); };
  Aba.prototype.insertRowsAfter = function (r, n) {
    var novas = []; for (var i = 0; i < n; i++) novas.push([]);
    Array.prototype.splice.apply(this.g, [r, 0].concat(novas)); if (r < this.nTam) this.nTam += n; return this.op('insertRowsAfter', [r, n]);
  };
  Aba.prototype.appendRow = function (vals) {
    var r = this.getLastRow() + 1; this.poe(r, 1, [vals.slice()]); return this.op('appendRow', [vals]);
  };
  ['setFrozenRows', 'setFrozenColumns', 'setColumnWidth', 'setColumnWidths', 'setRowHeight', 'hideSheet', 'showSheet',
   'hideColumns', 'showColumns', 'hideRows', 'showRows'].forEach(function (m) {
    Aba.prototype[m] = function () { return this.op(m, Array.prototype.slice.call(arguments)); };
  });
  Aba.prototype.poe = function (r, c, vals) {
    if (this.so) { this.nTam = Math.max(this.nTam, r + vals.length - 1); this.cTam = Math.max(this.cTam, c + vals[0].length - 1); return; }
    for (var i = 0; i < vals.length; i++) {
      var lin = this.g[r - 1 + i] || (this.g[r - 1 + i] = []);
      for (var k = lin.length; k < c - 1; k++) lin[k] = '';
      for (var j = 0; j < vals[i].length; j++) {
        var novo = copia(vals[i][j]);
        if (typeof novo === 'number' && lin[c - 1 + j] instanceof Date) novo = serialParaData(novo); // a célula já era data
        lin[c - 1 + j] = novo;
      }
    }
    for (var q = 0; q < r - 1; q++) if (!this.g[q]) this.g[q] = [];
  };

  function Faixa(aba, r, c, nr, nc) { this.aba = aba; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
  Faixa.prototype.getRow = function () { return this.r; };
  Faixa.prototype.getColumn = function () { return this.c; };
  Faixa.prototype.getNumRows = function () { return this.nr; };
  Faixa.prototype.getNumColumns = function () { return this.nc; };
  Faixa.prototype.getLastRow = function () { return this.r + this.nr - 1; };
  Faixa.prototype.getLastColumn = function () { return this.c + this.nc - 1; };
  Faixa.prototype.getSheet = function () { return this.aba; };
  Faixa.prototype.getValues = function () {
    if (this.aba.so) throw new Error('A aba "' + this.aba.nome + '" não é lida pelo app.');
    var out = [];
    for (var i = 0; i < this.nr; i++) {
      var lin = this.aba.g[this.r - 1 + i] || [], o = [];
      for (var j = 0; j < this.nc; j++) { var v = lin[this.c - 1 + j]; o.push(v === undefined || v === null ? '' : copia(v)); }
      out.push(o);
    }
    return out;
  };
  Faixa.prototype.getValue = function () { return this.getValues()[0][0]; };
  Faixa.prototype.getDisplayValues = function () { return this.getValues().map(function (r) { return r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, info.tz, 'dd/MM/yyyy') : String(v); }); }); };
  Faixa.prototype.op = function (m, args) {
    run.ops.push({ aba: this.aba.nome, r: this.r, c: this.c, nr: this.nr, nc: this.nc, m: m, a: codArgs(args) });
    run.tocadas[this.aba.nome] = 1; return this;
  };
  Faixa.prototype.setValues = function (v) {
    if (v.length !== this.nr || v.some(function (l) { return l.length !== this.nc; }, this))
      throw new Error('O tamanho dos dados não confere com a faixa (' + v.length + 'x' + (v[0] || []).length + ' em ' + this.nr + 'x' + this.nc + ').');
    this.aba.poe(this.r, this.c, v); return this.op('setValues', [v]);
  };
  Faixa.prototype.encher = function (x) {
    var v = []; for (var i = 0; i < this.nr; i++) { var l = []; for (var j = 0; j < this.nc; j++) l.push(x); v.push(l); }
    this.aba.poe(this.r, this.c, v);
  };
  Faixa.prototype.setValue = function (x) { this.encher(x); return this.op('setValue', [x]); };
  Faixa.prototype.clearContent = function () { this.encher(''); return this.op('clearContent', []); };
  Faixa.prototype.clear = function () { this.encher(''); return this.op('clear', []); };
  Faixa.prototype.setFormula = function (f) { this.encher(f); return this.op('setFormula', [f]); };
  Faixa.prototype.setFormulas = function (f) { this.aba.poe(this.r, this.c, f); return this.op('setFormulas', [f]); };
  Faixa.prototype.setNumberFormat = function (f) {
    if (ehFormatoData(f) && !this.aba.so) for (var i = 0; i < this.nr; i++) { var lin = this.aba.g[this.r - 1 + i]; if (lin) for (var j = 0; j < this.nc; j++) if (typeof lin[this.c - 1 + j] === 'number') lin[this.c - 1 + j] = serialParaData(lin[this.c - 1 + j]); }
    return this.op('setNumberFormat', [f]);
  };
  ['setNumberFormats', 'setFontWeight', 'setFontWeights', 'setFontColor', 'setFontColors', 'setBackground',
   'setBackgrounds', 'setFontSize', 'setFontFamily', 'setFontStyle', 'setHorizontalAlignment', 'setVerticalAlignment', 'setWrap',
   'clearFormat', 'setNote', 'insertCheckboxes', 'removeCheckboxes', 'merge', 'breakApart'].forEach(function (m) {
    Faixa.prototype[m] = function () { return this.op(m, Array.prototype.slice.call(arguments)); };
  });

  var planilha = {
    getName: function () { return info.nome; },
    getId: function () { return ''; },
    getSpreadsheetTimeZone: function () { return info.tz; },
    getSheetByName: function (nome) {
      if (run.abas[nome] !== undefined) return run.abas[nome];
      var f = foto[nome];
      if (!f) precisa({ aba: nome });
      run.usadas[nome] = 1;
      return (run.abas[nome] = f.existe ? new Aba(nome, f) : null);
    },
    insertSheet: function (nome) {
      if (this.getSheetByName(nome)) throw new Error('A aba "' + nome + '" já existe.');
      run.ops.push({ aba: nome, m: 'insertSheet', a: [] }); run.novas[nome] = 1;
      return (run.abas[nome] = new Aba(nome, { so: SO_TAMANHO.indexOf(nome) >= 0 }));
    },
    getRangeByName: function () { throw new Error('Faixas nomeadas não são suportadas no app novo.'); }
  };

  // ---------- serviços do Google, versão local ----------
  var SpreadsheetApp = { openById: function () { return planilha; }, getActive: function () { return planilha; }, getActiveSpreadsheet: function () { return planilha; }, flush: function () {} };
  var LockService = (function () { var l = { waitLock: function () {}, tryLock: function () { return true; }, releaseLock: function () {}, hasLock: function () { return true; } };
    return { getScriptLock: function () { return l; }, getDocumentLock: function () { return l; }, getUserLock: function () { return l; } }; })();
  var Session = { getScriptTimeZone: function () { return info.tz; }, getActiveUser: function () { return { getEmail: function () { return ''; } }; } };
  var ScriptApp = { requireScopes: function () {}, AuthMode: { FULL: 'FULL' } };
  var Logger = { log: function () { if (window.console) console.log.apply(console, arguments); } };
  var HtmlService = { createHtmlOutput: function () { throw new Error('Não disponível no app novo.'); } };
  function novoUuid() { return Utilities.__uuid(); }
  var MESES = ['jan', 'fev', 'mar', 'abr', 'mai', 'jun', 'jul', 'ago', 'set', 'out', 'nov', 'dez'];
  var Utilities = {
    DigestAlgorithm: { MD5: 'MD5' },
    formatDate: function (d, tz, f) {
      var p = {};
      new Intl.DateTimeFormat('en-US', { timeZone: tz || info.tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' })
        .formatToParts(d).forEach(function (x) { p[x.type] = x.value; });
      if (p.hour === '24') p.hour = '00';
      return String(f).replace(/'([^']*)'|yyyy|yy|MMM|MM|M|dd|d|HH|H|hh|mm|ss/g, function (t, lit) {
        if (lit !== undefined) return lit;
        var h = Number(p.hour);
        return { yyyy: p.year, yy: p.year.slice(-2), MMM: MESES[Number(p.month) - 1], MM: p.month, M: String(Number(p.month)), dd: p.day, d: String(Number(p.day)),
          HH: p.hour, H: String(h), hh: ('0' + (h % 12 || 12)).slice(-2), mm: p.minute, ss: p.second }[t];
      });
    },
    getUuid: function () { // o mesmo ID em cada nova tentativa da mesma chamada
      if (run.u < run.uuids.length) return run.uuids[run.u++];
      run.uuids.push(novoUuid()); return run.uuids[run.u++];
    },
    __uuid: function () {
      if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
      return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) { var r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); });
    },
    base64Decode: function (b64) {
      var s = atob(String(b64).replace(/-/g, '+').replace(/_/g, '/')), out = [];
      for (var i = 0; i < s.length; i++) { var b = s.charCodeAt(i); out.push(b > 127 ? b - 256 : b); }
      out.__b64 = String(b64); return out;
    },
    base64Encode: function (v) {
      var bytes = typeof v === 'string' ? new TextEncoder().encode(v) : v.map(function (b) { return b & 255; }), s = '';
      for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
      return btoa(s);
    },
    newBlob: function (dados, mime, nome) {
      var bytes = typeof dados === 'string' ? Array.prototype.slice.call(new TextEncoder().encode(dados)) : dados;
      return {
        __bytes: bytes, __mime: mime || '', __nome: nome || '',
        getDataAsString: function (cs) {
          var u = new Uint8Array(bytes.map(function (b) { return b & 255; }));
          return new TextDecoder(/8859|latin/i.test(cs || '') ? 'iso-8859-1' : 'utf-8').decode(u);
        },
        getBytes: function () { return bytes; }, getContentType: function () { return mime; }, getName: function () { return nome; }
      };
    },
    computeDigest: function (alg, v) {
      var bytes = typeof v === 'string' ? new TextEncoder().encode(v) : new Uint8Array(v.map(function (b) { return b & 255; }));
      return md5(bytes).map(function (b) { return b > 127 ? b - 256 : b; });
    },
    sleep: function () {}
  };

  // Drive (leitura de fotos e PDFs): o texto é lido pelo servidor do Google e guardado aqui.
  function chaveDe(blob) { var b = blob.__bytes.__b64 || Utilities.base64Encode(blob.__bytes); return b.length + ':' + b.slice(0, 64) + b.slice(-64); }
  function criaDoc(meta, blob) {
    var k = chaveDe(blob);
    if (textos[k] === undefined) precisa({ ler: { k: k, b64: blob.__bytes.__b64 || Utilities.base64Encode(blob.__bytes), mime: blob.__mime, nome: blob.__nome } });
    return { id: 'texto:' + k };
  }
  var Drive = { Files: { create: criaDoc, insert: criaDoc, remove: function () {} } };
  var DriveApp = { getFileById: function () { return { setTrashed: function () {} }; } };
  var DocumentApp = {
    openById: function (id) { var t = textos[String(id).replace(/^texto:/, '')] || ''; return { getBody: function () { return { getText: function () { return t; } }; } }; },
    getActiveDocument: function () { return null; }
  };

  function md5(bytes) {
    var K = [], S = [7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 7, 12, 17, 22, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20, 5, 9, 14, 20,
      4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 4, 11, 16, 23, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21, 6, 10, 15, 21];
    for (var i = 0; i < 64; i++) K[i] = Math.floor(Math.abs(Math.sin(i + 1)) * 4294967296) | 0;
    var n = bytes.length, tot = ((n + 8) >> 6) + 1, w = new Array(tot * 16).fill(0);
    for (i = 0; i < n; i++) w[i >> 2] |= bytes[i] << ((i % 4) * 8);
    w[n >> 2] |= 0x80 << ((n % 4) * 8);
    w[tot * 16 - 2] = (n * 8) | 0; w[tot * 16 - 1] = Math.floor(n / 536870912);
    var a0 = 0x67452301, b0 = 0xefcdab89 | 0, c0 = 0x98badcfe | 0, d0 = 0x10325476;
    for (var o = 0; o < w.length; o += 16) {
      var A = a0, B = b0, C = c0, D = d0;
      for (i = 0; i < 64; i++) {
        var F, g;
        if (i < 16) { F = (B & C) | (~B & D); g = i; }
        else if (i < 32) { F = (D & B) | (~D & C); g = (5 * i + 1) % 16; }
        else if (i < 48) { F = B ^ C ^ D; g = (3 * i + 5) % 16; }
        else { F = C ^ (B | ~D); g = (7 * i) % 16; }
        var t = D; D = C; C = B;
        var x = (A + F + K[i] + w[o + g]) | 0;
        B = (B + ((x << S[i]) | (x >>> (32 - S[i])))) | 0; A = t;
      }
      a0 = (a0 + A) | 0; b0 = (b0 + B) | 0; c0 = (c0 + C) | 0; d0 = (d0 + D) | 0;
    }
    var out = [];
    [a0, b0, c0, d0].forEach(function (v) { for (var j = 0; j < 4; j++) out.push((v >>> (j * 8)) & 255); });
    return out;
  }

  // =================== funções do app (geradas a partir das Partes) ===================
var menuRegistrar = function menuRegistrar() { executar_(SpreadsheetApp.getActive(), 'registrar'); };
var menuNovoMes = function menuNovoMes() { executar_(SpreadsheetApp.getActive(), 'novo'); };
var prepararCaixinhas = function prepararCaixinhas(ss) {
  ss = (ss && ss.getRangeByName) ? ss : SpreadsheetApp.getActive();
  ['LM_BtnReg', 'LM_BtnOk', 'LM_BtnNovo'].forEach(function (n) {
    var r = faixa_(ss, n);
    var dv = r.getDataValidation();
    var ehCaixa = dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.CHECKBOX;
    if (!ehCaixa) {
      r.insertCheckboxes();
      r.setValue(false);
    }
  });
};
var executar_ = function executar_(ss, acao) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) {
    status_(ss, '⏳ Outra ação ainda está em andamento. Tente de novo em alguns segundos.');
    return;
  }
  try {
    status_(ss, '⏳ Processando...');
    SpreadsheetApp.flush();
    if (acao === 'registrar') registrar_(ss);
    else if (acao === 'novo') novoMes_(ss);
  } catch (err) {
    status_(ss, '❌ Erro: ' + (err && err.message ? err.message : err));
  } finally {
    lock.releaseLock();
  }
};
var registrar_ = function registrar_(ss) {
  var f = ss.getSheetByName(ABA_FORM);
  var tz = ss.getSpreadsheetTimeZone();
  var ym = anoMes_(faixa_(ss, 'LM_Mes').getValue(), tz);
  if (!ym) {
    status_(ss, '⚠ Preencha o mês em C3 (ex.: 01/01/2027) e marque "Registrar mês" de novo.');
    return;
  }
  var rotulo = rotulo_(ym);
  var confirmado = faixa_(ss, 'LM_BtnOk').getValue() === true;
  var v = f.getDataRange().getValues();
  var cel = function (r, c) { var lin = v[r - 1]; return lin && c - 1 < lin.length ? lin[c - 1] : ''; };

  // alertas de divisão
  var alertas = 0;
  ['LM_Fix', 'LM_Var', 'LM_Cred'].forEach(function (n) {
    linhas_(ss, n).forEach(function (r) { if (txt_(cel(r, C.ALR)) !== '') alertas++; });
  });
  if (alertas > 0 && !confirmado) {
    status_(ss, '⚠ ' + alertas + ' item(ns) sem divisão (Divisão em vermelho). Corrija, ou marque "Confirmar" e depois "Registrar mês" para gravar assim mesmo.');
    return;
  }

  var sL = ss.getSheetByName(ABA_LANC), sP = ss.getSheetByName(ABA_PATR);
  var sI = ss.getSheetByName(ABA_IND), sM = ss.getSheetByName(ABA_MESES);
  var existe = mesExiste_(sM, ym, tz) || mesExiste_(sL, ym, tz);
  if (existe && !confirmado) {
    status_(ss, '⚠ ' + rotulo + ' já está registrado. Para substituir pelos dados do quadro, marque "Confirmar" e depois "Registrar mês".');
    return;
  }

  var serial = serial_(ym.y, ym.m, 1);
  var saldoG = num_(faixa_(ss, 'LM_SaldoG').getValue());
  var saldoM = num_(faixa_(ss, 'LM_SaldoM').getValue());
  var acerto = num_(faixa_(ss, 'LM_Acerto').getValue());
  var transf = num_(faixa_(ss, 'LM_Transf').getValue());
  var falta = num_(faixa_(ss, 'LM_Falta').getValue());

  // ---- monta as linhas ----
  var lanc = [];
  var addLanc = function (tipo, cat, desc, pes, valor, pg, pm, obs, pag) {
    lanc.push({ tipo: tipo, cat: cat, desc: desc, pes: pes, valor: valor, pg: pg, pm: pm, obs: obs, pag: pag });
  };
  var secao = function (nome, tipo, sinal, ehReceita) {
    linhas_(ss, nome).forEach(function (r) {
      var val = num_(cel(r, C.VAL));
      if (val === 0) return;
      var cat = txt_(cel(r, C.CAT)), desc = txt_(cel(r, C.DESC)), pes = '';
      if (ehReceita) {
        if (cat === '') cat = 'Salário e rendimentos';
        pes = txt_(cel(r, C.PES));
      } else if (cat === '') {
        cat = 'Outros (revisar)';
      }
      if (desc === '') desc = cat;
      var pag = ehReceita ? '' : (txt_(cel(r, C.PAG)) || 'Gabriel');
      addLanc(tipo, cat, desc, pes, sinal * val, num_(cel(r, C.EG)), num_(cel(r, C.EM)), txt_(cel(r, C.OBS)), pag);
    });
  };
  secao('LM_Rec', 'Receita', 1, true);
  secao('LM_Fix', 'Despesa', 1, false);
  secao('LM_Var', 'Despesa', 1, false);
  secao('LM_Cred', 'Crédito', -1, false);
  var bal = [];
  linhas_(ss, 'LM_Bal').forEach(function (r) {
    var g = num_(cel(r, C.PG)), m = num_(cel(r, C.PM));
    if (g !== 0 || m !== 0) bal.push({ desc: txt_(cel(r, C.DESC)), g: g, m: m, pag: txt_(cel(r, C.PAG)) });
  });
  var patr = [];
  linhas_(ss, 'LM_Pat').forEach(function (r) {
    var val = num_(cel(r, C.VAL)), item = txt_(cel(r, C.DESC));
    if (val === 0 || item === '') return;
    patr.push({ grupo: txt_(cel(r, C.CAT)), tit: txt_(cel(r, C.PES)), item: item, val: val, entra: txt_(cel(r, C.DIV)) === 'Sim' ? 1 : 0 });
  });
  var inds = [];
  linhas_(ss, 'LM_Ind').forEach(function (r) {
    var val = num_(cel(r, C.VAL));
    if (val !== 0) inds.push({ ind: txt_(cel(r, C.CAT)), desc: txt_(cel(r, C.DESC)), val: val });
  });

  // ---- apaga o mês (se existir) e grava ----
  [sL, sP, sI, sM].forEach(function (s) { apagarMes_(s, ym, tz); });

  var r0 = sL.getLastRow() + 1, rows = [];
  lanc.forEach(function (x, k) {
    var r = r0 + k;
    rows.push([serial, x.tipo, x.cat, x.desc, x.pes, x.valor, x.pg, x.pm, '=F' + r + '*G' + r, '=F' + r + '*H' + r, x.obs, ORIGEM, '', x.pag]);
  });
  bal.forEach(function (x) {
    rows.push([serial, 'Balanceamento', 'Balanceamento', x.desc, '', '', '', '', x.g || '', x.m || '', '', ORIGEM, '', x.pag]);
  });
  gravar_(sL, rows, { 1: 'mmm/yyyy', 6: FMT_NUM, 7: '0%', 8: '0%', 9: FMT_NUM, 10: FMT_NUM });

  r0 = sP.getLastRow() + 1;
  gravar_(sP, patr.map(function (x, k) {
    var r = r0 + k;
    return [serial, x.grupo, x.tit, x.item, x.val, x.entra, '=E' + r + '*F' + r, '', '', ORIGEM];
  }), { 1: 'mmm/yyyy', 5: FMT_NUM, 6: '0;-0;"-"', 7: FMT_NUM });

  gravar_(sI, inds.map(function (x) {
    return [serial, x.ind, x.desc, x.val, '', ORIGEM];
  }), { 1: 'mmm/yyyy', 4: FMT_NUM });

  var fech = faixa_(ss, 'LM_Fech').getValue();
  var dPag = faixa_(ss, 'LM_DataPag').getValue();
  gravar_(sM, [[serial, 'Lançado pelo formulário', '', (fech instanceof Date) ? fech : '', 'Sim', txt_(faixa_(ss, 'LM_Obs').getValue()), '', acerto, transf, (dPag instanceof Date) ? dPag : '']],
    { 1: 'mmm/yyyy', 4: 'dd/mm/yyyy', 8: FMT_NUM, 9: FMT_NUM, 10: 'dd/mm/yyyy' });

  faixa_(ss, 'LM_BtnOk').setValue(false);
  SpreadsheetApp.flush();
  status_(ss, '✅ ' + rotulo + (existe ? ' substituído' : ' registrado') + ': ' + (lanc.length + bal.length) + ' lançamentos, ' +
    patr.length + ' itens de patrimônio, ' + inds.length + ' indicadores. Saldo Gabriel ' + moeda_(saldoG) +
    ' | Saldo Martha ' + moeda_(saldoM) + '. ' +
    (falta >= 0 ? 'Falta a Martha transferir ' + moeda_(falta) : 'Falta o Gabriel transferir ' + moeda_(-falta)) +
    ' (acumulado). Para começar o próximo mês, marque "Novo mês".');
};
var ABA_FORM = "Lançar mês";
var ABA_LANC = "Lançamentos";
var ABA_PATR = "Patrimônio";
var ABA_IND = "Indicadores";
var ABA_MESES = "Meses";
var FMT_NUM = "#,##0.00;[Red]-#,##0.00;\"-\"";
var ORIGEM = "Lançar mês";
var C = {"DESC":2,"VAL":3,"DIV":4,"PAG":5,"PG":6,"PM":7,"ANT":8,"CAT":9,"PES":10,"PCG":11,"PCM":12,"OBS":13,"ALR":14,"KIND":16,"EG":17,"EM":18};
var LAYOUT = {"LM_Mes":"C3","LM_Fech":"C4","LM_Obs":"C5","LM_BtnReg":"C8","LM_BtnOk":"C9","LM_BtnNovo":"C10","LM_Status":"B11","LM_SaldoG":"C16","LM_SaldoM":"D16","LM_Acerto":"C22","LM_Transf":"C24","LM_Falta":"C25","LM_DataPag":"C26","LM_Rec":"B30:R35","LM_Fix":"B39:R56","LM_Var":"B60:R74","LM_Cred":"B78:R80","LM_Bal":"B84:R86","LM_Ajuste":"F86","LM_CalcA1":"B91:C100","LM_CalcA2":"B102:C106","LM_CalcB1":"B111:C120","LM_CalcB2":"B122:C126","LM_Pat":"B131:R147","LM_Ind":"B151:R153"};
var novoMes_ = function novoMes_(ss) {
  var f = ss.getSheetByName(ABA_FORM);
  var tz = ss.getSpreadsheetTimeZone();
  var ym = anoMes_(faixa_(ss, 'LM_Mes').getValue(), tz);
  var confirmado = faixa_(ss, 'LM_BtnOk').getValue() === true;
  if (ym && !mesExiste_(ss.getSheetByName(ABA_MESES), ym, tz) && !confirmado) {
    status_(ss, '⚠ ' + rotulo_(ym) + ' ainda não foi registrado. Marque "Registrar mês" antes, ou marque "Confirmar" e depois "Novo mês" para limpar assim mesmo.');
    return;
  }
  var v = f.getDataRange().getValues();
  var cel = function (r, c) { var lin = v[r - 1]; return lin && c - 1 < lin.length ? lin[c - 1] : ''; };
  var limpar = function (r, c1, c2) { f.getRange(r, c1, 1, (c2 || c1) - c1 + 1).clearContent(); };

  ['LM_Rec', 'LM_Fix', 'LM_Var', 'LM_Cred', 'LM_Pat', 'LM_Ind'].forEach(function (n) {
    linhas_(ss, n).forEach(function (r) {
      var k = txt_(cel(r, C.KIND));
      if (k === 'carry') f.getRange(r, C.VAL).setFormula('=N(H' + r + ')');
      else if (k !== 'usd' && k !== 'gain' && k !== 'mb') limpar(r, C.VAL);
      if (n === 'LM_Var') { limpar(r, C.DESC); limpar(r, C.DIV, C.PAG); limpar(r, C.CAT); limpar(r, C.PCG, C.PCM); limpar(r, C.OBS); }
      if (n === 'LM_Cred') { limpar(r, C.DESC); limpar(r, C.DIV, C.PAG); limpar(r, C.PCG, C.PCM); limpar(r, C.OBS); }
      if (n === 'LM_Rec' || n === 'LM_Fix') limpar(r, C.OBS);
    });
  });
  ['LM_CalcA1', 'LM_CalcA2', 'LM_CalcB1', 'LM_CalcB2', 'LM_Ajuste', 'LM_Transf', 'LM_DataPag', 'LM_Fech', 'LM_Obs'].forEach(function (n) {
    faixa_(ss, n).clearContent();
  });
  var msg = '🧹 Quadro limpo.';
  if (ym) {
    var prox = ym.m === 12 ? { y: ym.y + 1, m: 1 } : { y: ym.y, m: ym.m + 1 };
    faixa_(ss, 'LM_Mes').setValue(serial_(prox.y, prox.m, 1)).setNumberFormat('mmm/yyyy');
    msg += ' Agora é ' + rotulo_(prox) + ': preencha as células amarelas e marque "Registrar mês".';
  }
  faixa_(ss, 'LM_BtnOk').setValue(false);
  status_(ss, msg);
};
var faixa_ = function faixa_(ss, nome) {
  var r = ss.getRangeByName(nome);
  if (r) return r;
  if (!LAYOUT[nome]) throw new Error('intervalo "' + nome + '" não encontrado');
  return ss.getSheetByName(ABA_FORM).getRange(LAYOUT[nome]);
};
var linhas_ = function linhas_(ss, nome) {
  var r = faixa_(ss, nome), out = [];
  for (var i = 0; i < r.getNumRows(); i++) out.push(r.getRow() + i);
  return out;
};
var status_ = function status_(ss, msg) {
  var hora = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd/MM HH:mm');
  faixa_(ss, 'LM_Status').setValue(msg + '  (' + hora + ')');
  try { ss.toast(msg, 'Controle financeiro', 8); } catch (e) { }
};
var num_ = function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  if (v === true || v === false || v === null || v === undefined || v instanceof Date) return 0;
  var s = String(v).trim();
  if (s === '') return 0;
  s = s.replace(/[R$\s]/g, '');
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  var n = Number(s);
  return isFinite(n) ? n : 0;
};
var txt_ = function txt_(v) {
  if (v === null || v === undefined) return '';
  return String(v).trim();
};
var anoMes_ = function anoMes_(v, tz) {
  if (v instanceof Date) {
    var s = Utilities.formatDate(v, tz, 'yyyy-MM');
    return { y: Number(s.slice(0, 4)), m: Number(s.slice(5, 7)) };
  }
  if (typeof v === 'number' && v > 20000) {
    var d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1 };
  }
  return null;
};
var serial_ = function serial_(y, m, d) {
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
};
var rotulo_ = function rotulo_(ym) {
  return (ym.m < 10 ? '0' : '') + ym.m + '/' + ym.y;
};
var moeda_ = function moeda_(x) {
  var s = Math.abs(x).toFixed(2).split('.');
  s[0] = s[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (x < 0 ? '-' : '') + 'R$ ' + s[0] + ',' + s[1];
};
var colunaMes_ = function colunaMes_(s) {
  var n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, 1).getValues();
};
var mesmo_ = function mesmo_(v, ym, tz) {
  var x = anoMes_(v, tz);
  return !!x && x.y === ym.y && x.m === ym.m;
};
var mesExiste_ = function mesExiste_(s, ym, tz) {
  var col = colunaMes_(s);
  for (var i = 0; i < col.length; i++) if (mesmo_(col[i][0], ym, tz)) return true;
  return false;
};
var apagarMes_ = function apagarMes_(s, ym, tz) {
  var col = colunaMes_(s), blocos = [], ini = -1;
  for (var i = 0; i <= col.length; i++) {
    var ok = i < col.length && mesmo_(col[i][0], ym, tz);
    if (ok && ini < 0) ini = i;
    if (!ok && ini >= 0) { blocos.push([ini + 2, i - ini]); ini = -1; }
  }
  for (var b = blocos.length - 1; b >= 0; b--) s.deleteRows(blocos[b][0], blocos[b][1]);
  return blocos.length;
};
var gravar_ = function gravar_(s, rows, formatos) {
  if (!rows.length) return;
  var r0 = s.getLastRow() + 1, nc = rows[0].length;
  if (s.getMaxRows() < r0 + rows.length - 1) s.insertRowsAfter(s.getMaxRows(), r0 + rows.length - 1 - s.getMaxRows());
  var rg = s.getRange(r0, 1, rows.length, nc);
  rg.setValues(rows);
  rg.setFontFamily('Arial').setFontSize(10).setFontWeight('normal').setBackground(null);
  Object.keys(formatos).forEach(function (c) {
    s.getRange(r0, Number(c), rows.length, 1).setNumberFormat(formatos[c]);
  });
};
var planilhaApp_ = function planilhaApp_() {
  return SpreadsheetApp.openById(APP_PLANILHA_ID);
};
var abaCompras_ = function abaCompras_(ss) {
  var s = ss.getSheetByName(ABA_COMPRAS);
  if (!s) {
    s = ss.insertSheet(ABA_COMPRAS);
    s.getRange(1, 1, 1, CAB_COMPRAS.length).setValues([CAB_COMPRAS]);
    s.setFrozenRows(1);
  }
  return s;
};
var categoriasApp_ = function categoriasApp_(ss) {
  var s = ss.getSheetByName('Listas');
  var n = s.getLastRow();
  var v = s.getRange(2, 10, Math.max(n - 1, 1), 1).getValues();
  var out = [];
  v.forEach(function (r) { var t = txt_(r[0]); if (t) out.push(t); });
  // em ordem alfabética (sem diferenciar acentos); "Outros (revisar)" fica por último
  return out.sort(function (a, b) {
    var oa = /^outros/i.test(a), ob = /^outros/i.test(b);
    return oa !== ob ? (oa ? 1 : -1) : a.localeCompare(b, 'pt-BR', { sensitivity: 'base' });
  });
};
var normApp_ = function normApp_(t) {
  return txt_(t).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();
};
var parLimpa_ = function parLimpa_(cat, tipo, quem) {
  if (txt_(cat) !== 'Parentes') return ['', ''];
  tipo = txt_(tipo); quem = txt_(quem);
  return [PAR_TIPOS.indexOf(tipo) >= 0 ? tipo : '', PAR_QUEM.indexOf(quem) >= 0 ? quem : ''];
};
var parCabecalho_ = function parCabecalho_(s, col) {
  if (!txt_(s.getRange(1, col).getValue())) s.getRange(1, col, 1, 2).setValues([['Parente – tipo', 'Parente – quem']]).setFontWeight('bold');
};
var histApp_ = function histApp_(mapa, y, m) {
  var fim = y * 12 + m - 1, out = [];
  for (var k = fim - 11; k <= fim; k++) out.push([k, Math.round((mapa[k] || 0) * 100) / 100]);
  return out;
};
var histCatApp_ = function histCatApp_(mapa, y, m) {
  var out = {};
  Object.keys(mapa).forEach(function (c) { var h = histApp_(mapa[c], y, m); if (h.some(function (x) { return Math.abs(x[1]) > 0.004; })) out[c] = h; });
  return out;
};
var appDados = function appDados(mesIso) {
  var ss = planilhaApp_();
  var tz = ss.getSpreadsheetTimeZone();
  var hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var mes = mesIso || hoje.slice(0, 7);
  var y = Number(mes.slice(0, 4)), m = Number(mes.slice(5, 7));
  var s = abaCompras_(ss);
  var n = s.getLastRow();
  var linhas = n < 2 ? [] : s.getRange(2, 1, n - 1, 13).getValues();
  var total = 0, porCat = {}, porPag = {}, porQuem = { Gabriel: 0, Martha: 0 }, lista = [], memoria = {}, invest = 0, histM = {}, histC = {};
  linhas.forEach(function (r) {
    r = r.slice(); r[6] = pagReal_(r[6], r[3]);
    var dn = normApp_(r[3]); if (dn && r[4]) memoria[dn] = txt_(r[4]);
    var ym = anoMes_(r[1], tz) || anoMes_(r[0], tz);
    if (ym && !/^investiment/i.test(txt_(r[4]))) { var hk = ym.y * 12 + ym.m - 1; histM[hk] = (histM[hk] || 0) + num_(r[5]); var hc = histC[txt_(r[4]) || 'Sem categoria'] || (histC[txt_(r[4]) || 'Sem categoria'] = {}); hc[hk] = (hc[hk] || 0) + num_(r[5]); }
    if (!ym || ym.y !== y || ym.m !== m) return;
    var v = num_(r[5]);
    if (/^investiment/i.test(txt_(r[4]))) {
      invest += v; // investimento não é gasto: fica fora do total
    } else {
      total += v;
      porCat[r[4] || 'Sem categoria'] = (porCat[r[4] || 'Sem categoria'] || 0) + v;
      if (porQuem[r[2]] !== undefined) porQuem[r[2]] += v;
      porPag[r[6] || 'Outro'] = (porPag[r[6] || 'Outro'] || 0) + v;
    }
    lista.push({
      id: txt_(r[9]),
      data: (r[0] instanceof Date) ? Utilities.formatDate(r[0], tz, 'dd/MM') : '',
      iso: (r[0] instanceof Date) ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : '',
      desc: txt_(r[3]), cat: txt_(r[4]), valor: v, pag: txt_(r[6]), quem: txt_(r[2]), para: txt_(r[7]), ptipo: txt_(r[11]), pquem: txt_(r[12])
    });
  });
  var cats = Object.keys(porCat).map(function (k) { return [k, porCat[k]]; })
    .sort(function (a, b) { return b[1] - a[1]; });
  return {
    categorias: categoriasApp_(ss), memoria: memoria, hoje: hoje, mes: mes, total: total, invest: invest, hist: histApp_(histM, y, m), histCat: histCatApp_(histC, y, m),
    porCat: cats, porQuem: porQuem,
    porPag: Object.keys(porPag).map(function (k) { return [k, porPag[k]]; }).sort(function (a, b) { return b[1] - a[1]; }), ultimas: lista.reverse().sort(function (a, b) { return a.iso < b.iso ? 1 : a.iso > b.iso ? -1 : 0; }).slice(0, 400)
  };
};
var appSalvar = function appSalvar(c) {
  var valor = num_(c.valor);
  if (!(valor > 0)) throw new Error('Informe um valor maior que zero.');
  var desc = txt_(c.desc);
  if (!desc) throw new Error('Informe uma descrição.');
  var d = String(c.data || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!d) throw new Error('Data inválida.');
  var y = Number(d[1]), m = Number(d[2]), dia = Number(d[3]);
  if (/^ticket/i.test(txt_(c.pag))) c.para = 'Casal'; // ticket alimentação é sempre compra do casal
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = planilhaApp_();
    var s = abaCompras_(ss);
    if (c.id) { // edição de um lançamento existente (mantém quem lançou e o ID)
      var n = s.getLastRow(), ids = n < 2 ? [] : s.getRange(2, 10, n - 1, 1).getValues(), achou = 0;
      for (var i = 0; i < ids.length; i++) if (txt_(ids[i][0]) === c.id) { achou = i + 2; break; }
      if (!achou) throw new Error('Lançamento não encontrado (pode ter sido excluído).');
      s.getRange(achou, 1, 1, 2).setValues([[serial_(y, m, dia), serial_(y, m, 1)]]);
      s.getRange(achou, 4, 1, 5).setValues([[desc, txt_(c.cat), valor, txt_(c.pag), txt_(c.para)]]);
      parCabecalho_(s, 12); s.getRange(achou, 12, 1, 2).setValues([parLimpa_(c.cat, c.ptipo, c.pquem)]);
      return appDados(d[1] + '-' + d[2]);
    }
    var chave = txt_(c.chave).replace(/[^a-z0-9]/gi, '').slice(0, 16);
    if (chave) { // compra que veio da fila sem internet: não grava duas vezes
      var nn = s.getLastRow(), jaIds = nn < 2 ? [] : s.getRange(2, 10, nn - 1, 1).getValues();
      for (var k = 0; k < jaIds.length; k++) if (txt_(jaIds[k][0]) === chave) return appDados(d[1] + '-' + d[2]);
    }
    var r = s.getLastRow() + 1;
    var id = chave || Utilities.getUuid().slice(0, 8);
    s.getRange(r, 1, 1, 10).setValues([[serial_(y, m, dia), serial_(y, m, 1), txt_(c.quem), desc, txt_(c.cat),
      valor, txt_(c.pag), txt_(c.para), new Date(), id]]);
    parCabecalho_(s, 12); s.getRange(r, 12, 1, 2).setValues([parLimpa_(c.cat, c.ptipo, c.pquem)]);
    s.getRange(r, 1).setNumberFormat('dd/mm/yyyy');
    s.getRange(r, 2).setNumberFormat('mmm/yyyy');
    s.getRange(r, 6).setNumberFormat('#,##0.00');
    s.getRange(r, 9).setNumberFormat('dd/mm/yyyy hh:mm');
  } finally {
    lock.releaseLock();
  }
  return appDados(d[1] + '-' + d[2]);
};
var appExcluir = function appExcluir(id, mesIso) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = abaCompras_(planilhaApp_());
    var n = s.getLastRow();
    if (n >= 2) {
      var ids = s.getRange(2, 10, n - 1, 1).getValues();
      for (var i = ids.length - 1; i >= 0; i--) {
        if (txt_(ids[i][0]) === id) { s.deleteRow(i + 2); break; }
      }
    }
  } finally {
    lock.releaseLock();
  }
  return appDados(mesIso);
};
var pagReal_ = function pagReal_(pag, desc) {
  pag = txt_(pag);
  if (/^cart[aã]o de d[eé]bito$/i.test(pag) && /d[eé]bito (autom[aá]tico|em conta)/i.test(txt_(desc))) return 'Débito automático';
  return pag;
};
var APP_PLANILHA_ID = "";
var ABA_COMPRAS = "Compras";
var CAB_COMPRAS = ["Data","Mês","Lançado por","Descrição","Categoria","Valor","Pagamento","Para quem","Registrado em","ID"];
var ICONE_ID = "";
var PAR_TIPOS = ["Auxílio financeiro","Auxílio médico","Auxílio veículo","Presente","Manutenção da casa","Outros"];
var PAR_QUEM = ["Paulo","Rose","Rogério","Rafael","Outro (Martha)","Outro (Gabriel)"];
var appCategorias = function appCategorias(mesIso) {
  var ss = planilhaApp_(), tz = ss.getSpreadsheetTimeZone();
  var mes = mesIso || Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  var y = Number(mes.slice(0, 4)), m = Number(mes.slice(5, 7));
  var ya = m === 1 ? y - 1 : y, ma = m === 1 ? 12 : m - 1;
  var cats = {}, tot = { total: 0, ant: 0, invest: 0, investAnt: 0, fatG: 0, fatM: 0, outros: 0 }, histM = {}, histC = {}, par = { tot: 0, tipo: {}, quem: {} };
  function parSoma(tipo, quem, v) { par.tot += v; tipo = txt_(tipo) || 'Sem classificação'; quem = txt_(quem) || 'Sem classificação'; par.tipo[tipo] = (par.tipo[tipo] || 0) + v; par.quem[quem] = (par.quem[quem] || 0) + v; }
  function cat(nome) { nome = nome || 'Outros (revisar)'; return cats[nome] || (cats[nome] = { nome: nome, v: 0, ant: 0, itens: [] }); }
  function soma(ym, nome, v, item) {
    if (!ym) return;
    var inv = /^investiment/i.test(nome);
    if (!inv) { var hk = ym.y * 12 + ym.m - 1; histM[hk] = (histM[hk] || 0) + v; var hc = histC[nome || 'Outros (revisar)'] || (histC[nome || 'Outros (revisar)'] = {}); hc[hk] = (hc[hk] || 0) + v; }
    if (ym.y === y && ym.m === m) {
      var c = cat(nome); c.v += v; c.itens.push(item); tot.total += v; if (inv) tot.invest += v;
      return true;
    }
    if (ym.y === ya && ym.m === ma) { cat(nome).ant += v; tot.ant += v; if (inv) tot.investAnt += v; }
  }
  function dia(d) { return (d instanceof Date) ? Utilities.formatDate(d, tz, 'dd/MM') : ''; }
  // por forma de pagamento, com a origem (quem pagou / qual cartão); investimentos ficam à parte
  var formas = {}, invest = { nome: 'Investimentos', v: 0, partes: {} };
  function forma(nome, origem, v, inv, it) {
    var f = inv ? invest : (formas[nome] || (formas[nome] = { nome: nome, v: 0, partes: {} }));
    var o = inv ? nome + (origem ? ' · ' + origem : '') : (origem || 'Outro');
    var pt = f.partes[o] || (f.partes[o] = { v: 0, itens: [] });
    f.v += v; pt.v += v; pt.itens.push(it);
  }

  var sc = ss.getSheetByName('Cartões'), n = sc.getLastRow();
  if (n > 1) sc.getRange(2, 1, n - 1, Math.max(9, Math.min(12, sc.getLastColumn()))).getValues().forEach(function (r) {
    var v = num_(r[5]); if (!v) return;
    var obs = txt_(r[8]); if (/^(nubank|ita[uú]( gold)?|#\w+!?)$/i.test(obs)) obs = ''; // nome do banco não é comentário
    var it = { d: dia(r[2]), desc: txt_(r[3]), v: v, o: txt_(r[1]) + (txt_(r[6]) ? ' · ' + txt_(r[6]) : ''), obs: obs };
    var ok = soma(anoMes_(r[0], tz), txt_(r[4]), v, it);
    if (ok && txt_(r[4]) === 'Parentes') parSoma(r[10], r[11], v);
    if (ok) { if (txt_(r[1]) === 'Cartão Martha') tot.fatM += v; else tot.fatG += v;
      forma('Cartão de crédito', txt_(r[1]) === 'Cartão Martha' ? 'Martha' : 'Gabriel', v, /^investiment/i.test(txt_(r[4])), { d: it.d, desc: it.desc, v: v, c: txt_(r[4]), obs: obs }); }
  });

  var sp = abaCompras_(ss); n = sp.getLastRow();
  if (n > 1) sp.getRange(2, 1, n - 1, 13).getValues().forEach(function (r) {
    if (txt_(r[6]) === 'Cartão de crédito') return;
    var v = num_(r[5]); if (!v) return;
    var ok = soma(anoMes_(r[1], tz) || anoMes_(r[0], tz), txt_(r[4]), v, { d: dia(r[0]), desc: txt_(r[3]), v: v, o: /^ticket/i.test(txt_(r[6])) ? 'Ticket alimentação (Martha)' : pagReal_(r[6], r[3]) + ' · ' + txt_(r[2]) });
    if (ok && txt_(r[4]) === 'Parentes') parSoma(r[11], r[12], v);
    if (ok) { tot.outros += v; var pg = pagReal_(r[6], r[3]) || 'Outro';
      forma(pg, /^ticket/i.test(pg) ? 'Martha' : txt_(r[2]), v, /^investiment/i.test(txt_(r[4])), { d: dia(r[0]), desc: txt_(r[3]), v: v, c: txt_(r[4]) }); }
  });

  var lista = Object.keys(cats).map(function (k) { return cats[k]; })
    .filter(function (c) { return Math.abs(c.v) > 0.004 || Math.abs(c.ant) > 0.004; });
  lista.forEach(function (c) { c.itens.sort(function (a, b) { return b.v - a.v; }); });
  function inv(c) { return /^investiment/i.test(c.nome) ? 1 : 0; } // investimentos por último
  lista.sort(function (a, b) { return inv(a) - inv(b) || b.v - a.v || b.ant - a.ant; });
  function lista_(f) { return { nome: f.nome, v: f.v, partes: Object.keys(f.partes).map(function (k) { return [k, f.partes[k].v, f.partes[k].itens.sort(function (a, b) { return b.v - a.v; })]; }).sort(function (a, b) { return b[1] - a[1]; }) }; }
  var fs = Object.keys(formas).map(function (k) { return lista_(formas[k]); }).filter(function (f) { return Math.abs(f.v) > 0.004; })
    .sort(function (a, b) { return b.v - a.v; });
  return { mes: mes, tot: tot, cats: lista, formas: fs, investForma: lista_(invest), hist: histApp_(histM, y, m), histCat: histCatApp_(histC, y, m),
    par: { tot: par.tot, tipo: Object.keys(par.tipo).map(function (k) { return [k, par.tipo[k]]; }).sort(function (a, b) { return b[1] - a[1]; }), quem: Object.keys(par.quem).map(function (k) { return [k, par.quem[k]]; }).sort(function (a, b) { return b[1] - a[1]; }) } };
};
var autorizarCupom = function autorizarCupom() { // rode 1x no editor
  DocumentApp.getActiveDocument();
  Logger.log(typeof Drive === 'undefined' ? 'Falta ativar o serviço Drive API.' : 'Pronto: leitura de fotos autorizada.');
};
var appLerCupom = function appLerCupom(b64, tipo) {
  if (typeof Drive === 'undefined') throw new Error('Para ler fotos, ative o serviço "Drive API" no editor do Apps Script (Serviços → + → Drive API) e publique uma nova versão.');
  try { ScriptApp.requireScopes(ScriptApp.AuthMode.FULL, ['https://www.googleapis.com/auth/documents', 'https://www.googleapis.com/auth/drive']); } catch (e) { if (!/not a function/.test(e)) throw e; }
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'cupom.jpg'), id = '', texto = '';
  try {
    var doc = 'application/vnd.google-apps.document';
    id = Drive.Files.create ? Drive.Files.create({ name: 'cupom-temporario', mimeType: doc }, blob, { ocrLanguage: 'pt' }).id
                            : Drive.Files.insert({ title: 'cupom-temporario', mimeType: doc }, blob, { ocr: true, ocrLanguage: 'pt' }).id;
    texto = DocumentApp.openById(id).getBody().getText();
  } finally {
    if (id) { try { Drive.Files.remove(id); } catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) {} } }
  }
  return lerImagem_(texto, tipo); // Parte16: cupom, comprovante ou print de notificações
};
var lerCupomTexto_ = function lerCupomTexto_(texto) {
  var linhas = String(texto || '').split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
  var DIN = /(\d{1,3}(?:\.\d{3})*,\d{2})(?!\d)/g;
  function valores(l) { return (l.match(DIN) || []).map(function (v) { return Number(v.replace(/\./g, '').replace(',', '.')); }); }
  var prioridades = [/valor\s*(a|à)\s*pagar|total\s*a\s*pagar/i, /valor\s*total/i, /\btotal\b/i], total = 0;
  for (var p = 0; p < prioridades.length && !total; p++) {
    for (var i = 0; i < linhas.length && !total; i++) {
      if (!prioridades[p].test(linhas[i]) || /desconto|tribut|imposto|aprox|itens|qtd|quantidade|lei\s*12/i.test(linhas[i])) continue;
      var v = valores(linhas[i]); if (!v.length && linhas[i + 1]) v = valores(linhas[i + 1]);
      if (v.length) total = v[v.length - 1];
    }
  }
  if (!total) linhas.forEach(function (l) { valores(l).forEach(function (v) { if (v > total && v < 100000) total = v; }); });
  var data = '', m = String(texto).match(/(\d{2})[\/.-](\d{2})[\/.-](\d{4}|\d{2})(?!\d)/);
  if (m) { var a = Number(m[3]); if (a < 100) a += 2000; if (a >= 2020 && a <= 2035 && Number(m[2]) <= 12 && Number(m[1]) <= 31) data = a + '-' + m[2] + '-' + m[1]; }
  var loja = '';
  for (var j = 0; j < Math.min(linhas.length, 8) && !loja; j++) {
    var l = linhas[j], letras = (l.match(/[a-zà-ú]/gi) || []).length;
    if (letras >= 4 && letras >= l.length * 0.5 && !/cnpj|cpf|\bie\b|inscri|\brua\b|\bav\b|avenida|cep|tel|fone|document|cupom|nfc|danfe|extrato|\bsat\b|consumidor|eletr|fiscal/i.test(l)) loja = l;
  }
  loja = loja.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); }).slice(0, 60);
  var n = String(texto).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''), pag = '';
  if (/\bpix\b/.test(n)) pag = 'Pix';
  else if (/voucher|ticket|vale ?alimenta|vale ?refei|alelo|sodexo|pluxee|\bvr\b/.test(n)) pag = 'Ticket alimentação';
  else if (/debito/.test(n)) pag = 'Cartão de débito';
  else if (/credito/.test(n)) pag = 'Cartão de crédito';
  return { total: total, data: data, loja: loja, pag: pag, leu: linhas.length > 0 };
};
var colResposta_ = function colResposta_(s, nCols) {
  var cab = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), nCols)).getValues()[0];
  for (var i = 0; i < cab.length; i++) if (/^resposta/i.test(txt_(cab[i]))) return i + 1;
  var c = Math.max(s.getLastColumn(), nCols) + 1;
  s.getRange(1, c).setValue('Resposta (pendências)').setFontWeight('bold');
  return c;
};
var appPendencias = function appPendencias() {
  var ss = planilhaApp_(), tz = ss.getSpreadsheetTimeZone(), out = [];
  function dia(d) { return (d instanceof Date) ? Utilities.formatDate(d, tz, 'dd/MM/yy') : ''; }
  function iso(d) { return (d instanceof Date) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : ''; }
  function fat(d) { return (d instanceof Date) ? Utilities.formatDate(d, tz, 'MM/yy') : ''; }

  var sc = ss.getSheetByName('Cartões'), cr = colResposta_(sc, 9), n = sc.getLastRow();
  if (n > 1) sc.getRange(2, 1, n - 1, cr).getValues().forEach(function (r, i) {
    var cat = txt_(r[4]), obs = txt_(r[8]), resp = txt_(r[cr - 1]), motivo = '';
    if (/^outros/i.test(cat)) motivo = 'Não identificada';
    else if (/confirmar|conferir/i.test(obs)) motivo = obs;
    if (!motivo || num_(r[5]) === 0) return;
    if (resp && !/^outros/i.test(cat)) return; // já respondida e com categoria: resolvida, sai da lista
    var banco = /ita[uú]/i.test(obs) ? 'Itaú' : 'Nubank';
    out.push({ fonte: 'cartoes', ref: i + 2, pessoa: txt_(r[1]) === 'Cartão Martha' ? 'Martha' : 'Gabriel',
      data: dia(r[2]), iso: iso(r[2]), desc: txt_(r[3]), valor: num_(r[5]), cat: cat, motivo: motivo, resposta: resp, tipo: 'Cartão de crédito',
      origem: 'Fatura ' + banco + ' ' + fat(r[0]) + (txt_(r[6]) ? ' · parcela ' + txt_(r[6]) : '') });
  });

  var sp = abaCompras_(ss), cp = colResposta_(sp, 10); n = sp.getLastRow();
  if (n > 1) sp.getRange(2, 1, n - 1, cp).getValues().forEach(function (r) {
    if (!/^outros/i.test(txt_(r[4]))) return;
    out.push({ fonte: 'compras', ref: txt_(r[9]), pessoa: txt_(r[2]) === 'Martha' ? 'Martha' : 'Gabriel',
      data: dia(r[0]), iso: iso(r[0]), desc: txt_(r[3]), valor: num_(r[5]), cat: txt_(r[4]), motivo: 'Não identificada',
      resposta: txt_(r[cp - 1]), origem: 'Extrato · ' + (txt_(r[6]) || 'Pix'), tipo: txt_(r[6]) || 'Pix' });
  });
  out.sort(function (a, b) { return a.iso < b.iso ? 1 : a.iso > b.iso ? -1 : 0; });
  return { itens: out, categorias: categoriasApp_(ss) };
};
var appResponder = function appResponder(p) {
  var texto = txt_(p.texto), cat = txt_(p.cat), para = txt_(p.para);
  if (para && ['Casal', 'Gabriel', 'Martha'].indexOf(para) < 0) para = '';
  if (!texto && !cat && !para) throw new Error('Escreva o que foi a compra (ou escolha a categoria).');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = planilhaApp_(), quem = txt_(p.quem), carimbo = (texto || (cat ? 'Categoria: ' + cat : '')) + (para ? (texto || cat ? ' · ' : '') + 'De: ' + para : '') + (quem ? ' — ' + quem : '');
    if (p.fonte === 'cartoes') {
      var s = ss.getSheetByName('Cartões'), c = colResposta_(s, 9), row = Number(p.ref);
      var r = s.getRange(row, 1, 1, 6).getValues()[0];
      if (txt_(r[3]) !== txt_(p.desc) || Math.abs(num_(r[5]) - num_(p.valor)) > 0.005) throw new Error('A planilha mudou; abra as pendências de novo.');
      s.getRange(row, c).setValue(carimbo);
      if (cat) s.getRange(row, 5).setValue(cat);
      if (cat === 'Parentes') { parCabecalho_(s, 11); s.getRange(row, 11, 1, 2).setValues([parLimpa_(cat, p.ptipo, p.pquem)]); }
    } else {
      var sp = abaCompras_(ss), cp = colResposta_(sp, 10), n = sp.getLastRow();
      var ids = sp.getRange(2, 10, n - 1, 1).getValues(), achou = 0;
      for (var i = 0; i < ids.length; i++) if (txt_(ids[i][0]) === txt_(p.ref)) { achou = i + 2; break; }
      if (!achou) throw new Error('Lançamento não encontrado.');
      sp.getRange(achou, cp).setValue(carimbo);
      if (cat) sp.getRange(achou, 5).setValue(cat);
      if (cat === 'Parentes') { parCabecalho_(sp, 12); sp.getRange(achou, 12, 1, 2).setValues([parLimpa_(cat, p.ptipo, p.pquem)]); }
      if (para) sp.getRange(achou, 8).setValue(para); // coluna Para quem
    }
  } finally { lock.releaseLock(); }
  return appPendencias();
};
var abaImp_ = function abaImp_(ss) {
  var s = ss.getSheetByName('Importações');
  if (!s) {
    s = ss.insertSheet('Importações');
    s.getRange(1, 1, 1, IMP_CAB.length).setValues([IMP_CAB]).setFontWeight('bold');
    s.setFrozenRows(1); s.setColumnWidth(4, 260); s.setColumnWidth(8, 260);
  }
  return s;
};
var abaImpTexto_ = function abaImpTexto_(ss) {
  var s = ss.getSheetByName('Importações (texto)');
  if (!s) {
    s = ss.insertSheet('Importações (texto)');
    s.getRange(1, 1, 1, 3).setValues([['ID', 'Parte', 'Texto']]).setFontWeight('bold');
    s.setFrozenRows(1); s.hideSheet();
  }
  return s;
};
var impTextoArquivo_ = function impTextoArquivo_(b64, nome, mime) {
  var bytes = Utilities.base64Decode(b64), ext = String(nome).toLowerCase().split('.').pop();
  if (ext !== 'pdf' && !/pdf/i.test(mime)) { // CSV, OFX, TXT: já é texto
    var t = Utilities.newBlob(bytes).getDataAsString('UTF-8');
    if (t.indexOf('\uFFFD') >= 0) t = Utilities.newBlob(bytes).getDataAsString('ISO-8859-1');
    return t;
  }
  if (typeof Drive === 'undefined') throw new Error('Ative o serviço "Drive API" no editor (Serviços → + → Drive API) e publique uma nova versão.');
  var blob = Utilities.newBlob(bytes, 'application/pdf', nome), id = '';
  try {
    var doc = 'application/vnd.google-apps.document';
    id = Drive.Files.create ? Drive.Files.create({ name: 'importacao-temporaria', mimeType: doc }, blob, { ocrLanguage: 'pt' }).id
                            : Drive.Files.insert({ title: 'importacao-temporaria', mimeType: doc }, blob, { ocr: true, ocrLanguage: 'pt' }).id;
    return DocumentApp.openById(id).getBody().getText();
  } finally { // a cópia temporária é apagada logo depois da leitura
    if (id) { try { Drive.Files.remove(id); } catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) {} } }
  }
};
var impTipo_ = function impTipo_(t, nome) {
  var n = (String(t).slice(0, 20000) + ' ' + nome).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  var nu = /nubank|nu pagamentos|nu financeira/.test(n), itau = /\bitau\b/.test(n);
  if (/<ofx>|ofxheader/.test(n)) return 'Extrato (OFX)' + (nu ? ' Nubank' : itau ? ' Itaú' : '');
  if (/fatura/.test(n) && /vencimento/.test(n)) return 'Fatura ' + (nu ? 'Nubank' : itau ? 'Itaú' : 'cartão');
  if (nu) return 'Extrato Nubank';
  if (itau) return 'Extrato Itaú';
  return /fatura/.test(n) ? 'Fatura' : 'Extrato';
};
var appImportar = function appImportar(a) {
  if (!a || !a.b64 || !a.nome) throw new Error('Arquivo não recebido.');
  var ss = planilhaApp_(), tz = ss.getSpreadsheetTimeZone(), texto = '', erro = '';
  try { texto = impTextoArquivo_(a.b64, a.nome, a.mime || ''); } catch (e) { erro = String(e.message || e); }
  texto = String(texto || '').replace(/\r/g, '');
  var legivel = texto.replace(/\s/g, '').length >= 40;
  var hash = legivel ? Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, texto).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('') : '';
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var s = abaImp_(ss), n = s.getLastRow();
    if (hash && n > 1) {
      var ant = s.getRange(2, 1, n - 1, 9).getValues();
      for (var i = 0; i < ant.length; i++) if (txt_(ant[i][8]) === hash) {
        var q = ant[i][1] instanceof Date ? Utilities.formatDate(ant[i][1], tz, 'dd/MM') : '';
        return { repetido: true, aviso: 'Esse arquivo já foi enviado' + (q ? ' em ' + q : '') + (txt_(ant[i][2]) ? ' por ' + txt_(ant[i][2]) : '') + '.', lista: appImportacoes() };
      }
    }
    var id = 'imp' + Utilities.getUuid().slice(0, 8), tipo = legivel ? impTipo_(texto, a.nome) : '—';
    var sit = legivel ? 'Aguardando lançamento' : 'Não consegui ler';
    var obs = legivel ? '' : (erro ? 'Erro ao abrir (PDF com senha?): ' + erro.slice(0, 150) : 'O arquivo não tem texto legível (PDF com senha ou só imagem?).');
    s.getRange(n + 1, 1, 1, 9).setValues([[id, new Date(), txt_(a.quem), a.nome, tipo, sit, '', obs, hash]]);
    s.getRange(n + 1, 2).setNumberFormat('dd/mm/yyyy hh:mm');
    if (legivel) {
      var st = abaImpTexto_(ss), linhas = [];
      for (var p = 0, k = 1; p < texto.length; p += 40000, k++) linhas.push([id, k, texto.slice(p, p + 40000)]);
      st.getRange(st.getLastRow() + 1, 1, linhas.length, 3).setValues(linhas);
    }
  } finally { lock.releaseLock(); }
  return { ok: legivel, aviso: legivel ? 'Recebido! ' + tipo + ' — aguardando lançamento.' : obs, lista: appImportacoes() };
};
var appImportacoes = function appImportacoes() {
  var ss = planilhaApp_(), tz = ss.getSpreadsheetTimeZone(), s = ss.getSheetByName('Importações');
  if (!s || s.getLastRow() < 2) return [];
  var n = s.getLastRow(), ini = Math.max(2, n - 7);
  return s.getRange(ini, 1, n - ini + 1, 8).getValues().reverse().map(function (r) {
    return { id: txt_(r[0]), quando: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'dd/MM HH:mm') : '', quem: txt_(r[2]),
             arquivo: txt_(r[3]), tipo: txt_(r[4]), situacao: txt_(r[5]), itens: txt_(r[6]), obs: txt_(r[7]) };
  });
};
var IMP_CAB = ["ID","Enviado em","Quem","Arquivo","Tipo","Situação","Itens lançados","Observação","Hash"];
var lerNotificacao_ = function lerNotificacao_(app, titulo, texto) {
  var t = (titulo + '. ' + texto).replace(/\s+/g, ' ');
  var n = (app + ' ' + t).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  var re = /R\$\s?(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}|\d+(?:\.\d{2})?)(?!\d)/g, m, valor = 0;
  while (!valor && (m = re.exec(t))) { // pula valores de limite e saldo
    if (/(limite|saldo)[^.]{0,25}$/i.test(t.slice(Math.max(0, m.index - 40), m.index))) continue;
    valor = Number(m[1].indexOf(',') >= 0 ? m[1].replace(/\./g, '').replace(',', '.') : m[1]);
  }
  if (!valor) return { ignorar: 'sem valor' };
  if (/estorn/.test(n)) { // estorno: o app avisa e oferece apagar o lançamento da compra
    var le = (titulo + '. ' + texto).match(/compra (?:em|no|na)\s+(.+?)(?:\s+(?:no valor|no cart|com o cart|de r\$|foi)|[.,;]|$)/i);
    return { ignorar: 'não é compra', estorno: true, valor: valor, loja: le ? le[1].trim().slice(0, 60) : '' };
  }
  if (/recebe(u|mos)|recebid|deposit|estorn|reembols|devolu|cashback|rendimento|resgat|credito em conta|pagamento (da|de) fatura|fatura (foi )?paga|boleto (foi )?gerado|vence (hoje|amanha)|lembrete|aplicacao|aplicado|investimento realizado|resgate/.test(n))
    return { ignorar: 'não é compra' };
  if (/agendad/.test(n) && !/realizad|enviad|efetuad|concluid|pago\b|feito/.test(n)) return { ignorar: 'só agendamento' };
  // só o que tem cara de compra (ignora cripto, propaganda, limite...)
  var ehCompra = /compra|aprovad|pagamento (realizado|efetuado|aprovado|feito)|voce pagou|(pix|transferencia)\b.*(enviad|realizad|feit|efetuad|concluid)|voce enviou|debito (aprovado|realizado)/.test(n);
  if (!/carteira|wallet|google pay|gpay/i.test(app) && (!ehCompra || /\b(btc|bitcoin|cripto|ethereum|eth|dolar)\b|subiu|caiu|valendo|cotacao|oferta|promoc|desconto|cupom|ganhe|aproveite|convite|aumentamos|fatura (fechou|fechada|disponivel)/.test(n)))
    return { ignorar: 'não parece compra' };
  var pag = '', catSug = '', carteira = /carteira|wallet|google pay|gpay/i.test(app);
  var TICKET = /ifood benef|alelo|pluxee|sodexo|\bvr\b|ticket|flash|caju|swile|ben visa/;
  if (carteira) { // Carteira do Google: título = estabelecimento; texto = "R$ 77,00 com Nubank Mastercard..."
    var tn = texto.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    pag = TICKET.test(tn) ? 'Ticket alimentação' : /debito/.test(tn) ? 'Cartão de débito' : 'Cartão de crédito';
    var lj = titulo.replace(/\s+/g, ' ').trim().slice(0, 60);
    if (lj && lj === lj.toUpperCase()) lj = lj.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); });
    return { valor: valor, loja: lj, pag: pag, catSug: '', carteira: true };
  }
  if (TICKET.test(n)) pag = 'Ticket alimentação';
  else if (/\bpix\b|transfer/.test(n)) pag = 'Pix';
  else if (/debito automatico|debito em conta/.test(n)) pag = 'Débito automático';
  else if (/debito/.test(n)) pag = 'Cartão de débito';
  else if (/boleto/.test(n)) pag = 'Boleto';
  else if (/credito|cartao|compra aprovada|compra de r\$/.test(n)) pag = 'Cartão de crédito';
  var loja = '', r, tx = texto.replace(/\s+/g, ' ') + ' | ' + titulo; // procura primeiro no texto, depois no título
  if (pag === 'Pix' && (r = tx.match(/\bpara\s+(?!o cart|seu cart)([^.,;]+?)(?:\s+(?:foi|com|às|as \d|no valor)|[.,;|]|$)/i))) loja = r[1];
  if (!loja && (r = tx.match(/\b(?:em|no|na)\s+(?!seu |sua |cart|conta|r\$|\d|d[eé]bito|cr[eé]dito|pix|valor)([A-Za-z0-9*][^.,;]*?)(?:\s+(?:para o|para seu|no cart|com o cart|com cart|foi|às|as \d|no dia)|[.,;|]|$)/i))) loja = r[1];
  loja = loja.replace(/\s+/g, ' ').trim().slice(0, 60);
  if (loja && loja === loja.toUpperCase()) loja = loja.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); });
  if (/\bbtg\b/.test(n) && pag === 'Pix') catSug = 'Investimentos';
  return { valor: valor, loja: loja, pag: pag, catSug: catSug };
};
var lojaChave_ = function lojaChave_(l) { return txt_(l).toLowerCase().normalize('NFD').replace(/[^a-z0-9]/g, ''); };
var appDetectadas = function appDetectadas() {
  var ss = planilhaApp_(), tz = ss.getSpreadsheetTimeZone(), s = ss.getSheetByName('Detectadas');
  if (!s || s.getLastRow() < 2) return { itens: [] };
  var n = s.getLastRow(), rows = s.getRange(2, 1, n - 1, 7).getValues(), itens = [];
  // lançamentos recentes, para avisar "parece já lançada"
  var ja = [];
  function junta(aba, cData, cDesc, cVal) {
    if (!aba || aba.getLastRow() < 2) return;
    var k = aba.getLastRow(), ini = Math.max(2, k - 400);
    aba.getRange(ini, 1, k - ini + 1, Math.max(cData, cDesc, cVal)).getValues().forEach(function (x) {
      if (x[cData - 1] instanceof Date) ja.push({ d: x[cData - 1].getTime(), v: num_(x[cVal - 1]), desc: txt_(x[cDesc - 1]) });
    });
  }
  junta(abaCompras_(ss), 1, 4, 6); junta(ss.getSheetByName('Cartões'), 3, 4, 6);
  var estornos = [], feitas = []; // já registradas/descartadas: a 2ª notificação da mesma compra (Carteira + banco) é agrupada sozinha
  rows.forEach(function (r) {
    if (!/^(Registrada|Descartada)/.test(txt_(r[6])) || !(r[1] instanceof Date)) return;
    var L = lerNotificacao_(txt_(r[3]), txt_(r[4]), txt_(r[5]));
    if (L.valor) feitas.push({ quem: txt_(r[2]), app: txt_(r[3]), c: !!L.carteira, v: L.valor, t: r[1].getTime(), l: lojaChave_(L.loja) });
  });
  // lojas diferentes (ex.: JAE TRANSPOR*818115 e *818133) são compras diferentes, mesmo com o mesmo valor
  function mesma(a, b) { return a.quem === b.quem && a.c !== b.c && Math.abs(a.v - b.v) < 0.005 && Math.abs(a.t - b.t) <= 15 * 60000 &&
    (!a.l || !b.l || a.l.indexOf(b.l) >= 0 || b.l.indexOf(a.l) >= 0); }
  rows.forEach(function (r, i) {
    if (txt_(r[6]) !== 'Nova') return;
    var L = lerNotificacao_(txt_(r[3]), txt_(r[4]), txt_(r[5]));
    if (L.estorno) { estornos.push({ r: r, L: L }); return; }
    if (L.ignorar) { s.getRange(i + 2, 7).setValue('Ignorada (' + L.ignorar + ')'); return; }
    var quando = r[1] instanceof Date ? r[1] : new Date(), dup = '', eu = { quem: txt_(r[2]), app: txt_(r[3]), c: !!L.carteira, v: L.valor, t: quando.getTime(), l: lojaChave_(L.loja) };
    if (feitas.some(function (f) { return mesma(f, eu); })) { s.getRange(i + 2, 7).setValue('Agrupada (mesma compra)'); return; }
    var par = null;
    for (var q = 0; q < itens.length && !par; q++) if (mesma(itens[q].k, eu) && itens[q].ids.length === 1) par = itens[q];
    if (par) { // junta com a outra notificação da mesma compra; o banco sabe melhor a forma de pagamento
      par.ids.push(txt_(r[0])); par.app += ' + ' + eu.app; par.texto += ' / ' + (txt_(r[4]) + ' — ' + txt_(r[5])).replace(/^ — /, '');
      var banco = L.carteira ? par : L, cart = L.carteira ? L : par;
      if (!(L.carteira && par.carteira)) {
        par.pag = cart.pag === 'Ticket alimentação' ? cart.pag : (banco.pag || cart.pag);
        par.loja = banco.loja || cart.loja; par.catSug = banco.catSug || par.catSug; par.carteira = false;
      }
      return;
    }
    for (var j = 0; j < ja.length && !dup; j++)
      if (Math.abs(ja[j].v - L.valor) < 0.005 && Math.abs(ja[j].d - quando.getTime()) < 2 * 86400000) dup = ja[j].desc;
    itens.push({ id: txt_(r[0]), ids: [txt_(r[0])], k: eu, carteira: !!L.carteira, quem: txt_(r[2]), app: txt_(r[3]), texto: (txt_(r[4]) + ' — ' + txt_(r[5])).replace(/^ — /, ''),
                 quando: Utilities.formatDate(quando, tz, 'dd/MM HH:mm'), data: Utilities.formatDate(quando, tz, 'yyyy-MM-dd'),
                 valor: L.valor, loja: L.loja, pag: L.pag, catSug: L.catSug, dup: dup });
  });
  // estornos: procura o lançamento da compra no app (mesmo valor, até 60 dias antes; prefere a mesma loja)
  if (estornos.length) {
    var sc = abaCompras_(ss), nc = sc.getLastRow(), comp = [];
    if (nc > 1) { var ic = Math.max(2, nc - 500); sc.getRange(ic, 1, nc - ic + 1, 10).getValues().forEach(function (x) {
      if (x[0] instanceof Date && txt_(x[9])) comp.push({ id: txt_(x[9]), d: x[0].getTime(), data: Utilities.formatDate(x[0], tz, 'dd/MM'), desc: txt_(x[3]), v: num_(x[5]), mes: Utilities.formatDate(x[0], tz, 'yyyy-MM') });
    }); }
    estornos.forEach(function (e) {
      var r = e.r, L = e.L, quando = r[1] instanceof Date ? r[1] : new Date(), lk = lojaChave_(L.loja), alvo = null;
      comp.forEach(function (x) {
        if (Math.abs(x.v - L.valor) >= 0.005 || x.d > quando.getTime() + 86400000 || x.d < quando.getTime() - 60 * 86400000) return;
        var dk = lojaChave_(x.desc), bate = lk && dk && (dk.indexOf(lk) >= 0 || lk.indexOf(dk) >= 0);
        if (!alvo || (bate && !alvo.bate) || (bate === alvo.bate && x.d > alvo.d)) alvo = { id: x.id, data: x.data, desc: x.desc, v: x.v, mes: x.mes, d: x.d, bate: bate };
      });
      if (alvo) { delete alvo.d; }
      itens.push({ tipo: 'estorno', id: txt_(r[0]), ids: [txt_(r[0])], quem: txt_(r[2]), app: txt_(r[3]), texto: (txt_(r[4]) + ' — ' + txt_(r[5])).replace(/^ — /, ''),
                   quando: Utilities.formatDate(quando, tz, 'dd/MM HH:mm'), valor: L.valor, loja: L.loja, alvo: alvo });
    });
  }
  itens.forEach(function (x) { delete x.k; });
  itens.reverse();
  return { itens: itens };
};
var marcaDet_ = function marcaDet_(id, situacao, ref) {
  var s = planilhaApp_().getSheetByName('Detectadas'), n = s.getLastRow();
  var ids = s.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (txt_(ids[i][0]) === id) { s.getRange(i + 2, 7, 1, 2).setValues([[situacao, ref || '']]); return true; }
  throw new Error('Notificação não encontrada (talvez já confirmada no outro celular).');
};
var appConfirmarDet = function appConfirmarDet(c) {
  var ids = [].concat(c.ids || c.id), chave = String(ids[0]).replace(/[^a-z0-9]/gi, '').slice(0, 16);
  var dados = appSalvar({ valor: c.valor, desc: c.desc, data: c.data, cat: c.cat, pag: c.pag, para: c.para, quem: c.quem, chave: chave, ptipo: c.ptipo, pquem: c.pquem });
  ids.forEach(function (id) { marcaDet_(id, 'Registrada', chave); });
  return { det: appDetectadas(), dados: dados };
};
var appEstornoDet = function appEstornoDet(c) {
  var dados = null;
  if (c.apagar && c.alvoId) { dados = appExcluir(c.alvoId, c.mes || null); marcaDet_(c.id, 'Estorno (resolvido)', c.alvoId); }
  else marcaDet_(c.id, 'Estorno (ignorado)', '');
  return { det: appDetectadas(), dados: dados };
};
var appDescartarDet = function appDescartarDet(ids) { [].concat(ids).forEach(function (id) { marcaDet_(id, 'Descartada', ''); }); return { det: appDetectadas() }; };
var lerComprovanteTexto_ = function lerComprovanteTexto_(texto) {
  var linhas = String(texto || '').split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
  var n = String(texto).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  var DIN = /R\$\s?(\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2})(?!\d)/, total = 0, i, m;
  for (i = 0; i < linhas.length && !total; i++) { // primeiro a linha "Valor", depois o primeiro R$ que não seja tarifa/saldo
    if (!/^valor\b/i.test(linhas[i]) || /tarifa|saldo/i.test(linhas[i])) continue;
    m = (linhas[i] + ' ' + (linhas[i + 1] || '')).match(DIN); if (m) total = Number(m[1].replace(/\./g, '').replace(',', '.'));
  }
  for (i = 0; i < linhas.length && !total; i++) {
    if (/tarifa|saldo|limite/i.test(linhas[i])) continue;
    m = linhas[i].match(DIN); if (m) total = Number(m[1].replace(/\./g, '').replace(',', '.'));
  }
  var data = '', MES = {jan:1,fev:2,mar:3,abr:4,mai:5,jun:6,jul:7,ago:8,set:9,out:10,nov:11,dez:12};
  if ((m = String(texto).match(/(\d{2})[\/.-](\d{2})[\/.-](\d{4})/))) data = m[3] + '-' + m[2] + '-' + m[1];
  else if ((m = n.match(/(\d{1,2})\s*(?:de\s*)?(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)[a-z]*\.?\s*(?:de\s*)?(\d{4})/)))
    data = m[3] + '-' + ('0' + MES[m[2]]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  var ROT = /^(destino|para|recebedor|favorecido|beneficiario|quem recebeu|dados do recebedor|dados do favorecido|pago para)\b/i;
  var SEC = /^(origem|de|pagador|quem pagou|dados do pagador|cpf|cnpj|instituicao|banco|agencia|conta|chave|tipo|id da|autentica|data|valor|nome|ag[eê]ncia)\b/i;
  var nome = '', sem = function (l) { return l.normalize('NFD').replace(/[\u0300-\u036f]/g, ''); };
  for (i = 0; i < linhas.length && !nome; i++) {
    var l = sem(linhas[i]);
    if (!ROT.test(l)) continue;
    var resto = linhas[i].replace(/^[^ ]+( do recebedor| do favorecido| recebeu| para)?\s*:?\s*/i, '');
    if (resto && /[a-z]{3}/i.test(resto) && !/^(nome|r\$)/i.test(resto)) { nome = resto; break; }
    for (var j = i + 1; j < Math.min(linhas.length, i + 6) && !nome; j++) {
      var lj = sem(linhas[j]);
      if (/^nome\b/i.test(lj)) { var r2 = linhas[j].replace(/^nome\s*:?\s*/i, ''); nome = r2 || linhas[j + 1] || ''; }
      else if (!SEC.test(lj) && /[a-z]{3}/i.test(lj) && !/\d{3}/.test(lj)) nome = linhas[j];
    }
  }
  nome = nome.replace(/\s*(\*{3}|CPF|CNPJ).*$/i, '').trim().slice(0, 60);
  if (nome && nome === nome.toUpperCase()) nome = nome.toLowerCase().replace(/(^|\s)\S/g, function (c) { return c.toUpperCase(); });
  var pag = /debito automatico|debito em conta/.test(n) ? 'Débito automático' : /boleto|codigo de barras|linha digitavel/.test(n) ? 'Boleto' : 'Pix';
  return { total: total, data: data, loja: nome, pag: pag, cat: /\bbtg\b/.test(n) && pag === 'Pix' ? 'Investimentos' : '', leu: linhas.length > 0, comprovante: true };
};
var lerImagem_ = function lerImagem_(texto, tipo) {
  if (!tipo && ehPedido_(texto)) return lerPedido_(texto); // Parte17: print de pedido da Shopee / Mercado Livre
  var t = String(texto || '').replace(/\s+/g, ' ');
  var tn = t.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  var lista = [];
  var ant = '';
  if (!tipo) t.split(/(?=compra (?:no (?:d[eé]bito|cr[eé]dito) )?de R\$)/i).forEach(function (p) {
    var idade = ant.slice(-80).match(/(\d{1,2}) ?(min|h|d)\b(?![\s\S]*\d ?(?:min|h|d)\b)/), data = ''; ant = p; // "9h" = há 9 horas
    if (!/^compra (?:no (?:d[eé]bito|cr[eé]dito) )?de R\$/i.test(p)) return;
    if (idade) data = Utilities.formatDate(new Date(Date.now() - idade[1] * { min: 6e4, h: 36e5, d: 864e5 }[idade[2]]), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var L = lerNotificacao_('print', '', p);
    if (L.valor) lista.push({ total: L.valor, loja: L.loja, pag: L.pag || 'Cartão de crédito', cat: L.catSug, data: data, leu: true, nota: true });
  });
  if (lista.length > 1) return { lista: lista, leu: true };
  if (!tipo) {
    var pts = (tn.match(/comprovante|\bpix\b|transferencia|favorecido|recebedor|destino|beneficiario|chave pix|id da transacao/g) || []).length;
    var cup = (tn.match(/cupom|nfc-?e|danfe|qtd|quant|\bitem\b|troco|consumidor|\bsat\b|subtotal|cnpj/g) || []).length;
    if (lista.length && !pts && !cup) return lista[0];
    tipo = pts > cup ? 'pix' : 'cupom';
  }
  return tipo === 'pix' ? lerComprovanteTexto_(texto) : lerCupomTexto_(texto);
};
var semAcento_ = function semAcento_(t) { return String(t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); };
var ehPedido_ = function ehPedido_(texto) {
  return /id do pedido|pedido total|detalhes do pedido|detalhe da compra|compra #\s?\d{6}|informacoes do pedido|numero de referencia|aliexpress/.test(semAcento_(texto));
};
var lerPedido_ = function lerPedido_(texto) {
  var linhas = String(texto || '').split(/\r?\n/).map(function (l) { return l.replace(/\s+/g, ' ').trim(); }).filter(String);
  var n = semAcento_(texto), m, i;
  var ali = /aliexpress|numero de referencia|informacoes do pedido/.test(n) && !/id do pedido/.test(n);
  var ml = !ali && !/id do pedido|shopee/.test(n) && /detalhe da compra|compra garantida|compra #\s?\d|mercado ?livre|\d+\s?x\s?r\$/.test(n);
  var plat = ali ? 'AliExpress' : ml ? 'Mercado Livre' : 'Shopee';
  var num = function (s) { return Number(s.replace(/\./g, '').replace(',', '.')); };
  var DIN = /R\$\s?(\d{1,3}(?:\.\d{3})+(?:,\d{2})?|\d+(?:,\d{2})?)/i;

  // valor: Shopee "Pedido total: R$ 47,28"; Mercado Livre "1x R$ 371,41"; AliExpress "Total R$ 173,37" (já sem o bônus)
  var total = 0;
  if (ml && (m = String(texto).match(/(\d{1,2})\s?x\s?R\$\s?(\d{1,3}(?:\.\d{3})+(?:,\d{2})?|\d+(?:,\d{2})?)/i)))
    total = Math.round(Number(m[1]) * num(m[2]) * 100) / 100;
  for (i = 0; i < linhas.length && !total; i++) {
    if (!/pedido total|total do pedido|^total\b/i.test(linhas[i]) || /subtotal/i.test(linhas[i])) continue;
    m = (linhas[i] + ' ' + (linhas[i + 1] || '')).match(DIN); if (m) total = num(m[1]);
  }

  // data e hora do pagamento
  var data = '', hora = '', ds = [], DT = /(\d{2})[-\/](\d{2})[-\/](\d{4})(?:\s+(\d{2}):(\d{2}))?/g;
  while ((m = DT.exec(n))) ds.push(m);
  var ip = n.indexOf('data do pagamento'), d = null;
  for (i = 0; i < ds.length && !d; i++) if (ip >= 0 && ds[i].index > ip) d = ds[i];
  d = d || ds[0];
  if (d) { data = d[3] + '-' + d[2] + '-' + d[1]; if (d[4]) hora = d[4] + ':' + d[5]; }
  var MES = { jan: 1, fev: 2, mar: 3, abr: 4, mai: 5, jun: 6, jul: 7, ago: 8, set: 9, out: 10, nov: 11, dez: 12 };
  if (!data && (m = n.match(/(?:pago em|pedido feito em)\s+(\d{1,2})\s+(?:de\s+)?(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)[a-z]*\.?,?\s+(?:de\s+)?(\d{4}),?\s*(?:(\d{2}):(\d{2}))?/))) {
    data = m[3] + '-' + ('0' + MES[m[2]]).slice(-2) + '-' + ('0' + m[1]).slice(-2); if (m[4]) hora = m[4] + ':' + m[5]; // AliExpress
  }
  if (!data && (m = n.match(/(?:mastercard|visa|\belo\b|cartao|pix|boleto)[^\n]{0,40}?(\d{1,2})\s+de\s+(jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)[a-z]*(?:\s+de\s+(\d{4}))?/))) {
    var hoje = new Date(), mes = MES[m[2]], ano = m[3] ? Number(m[3]) : hoje.getFullYear();
    if (!m[3] && mes > hoje.getMonth() + 1) ano--;
    data = ano + '-' + ('0' + mes).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  }

  // forma de pagamento
  var pag = /\bpix\b/.test(n) && !/nu pagamentos|mastercard|visa|parcelamento/.test(n) ? 'Pix'
    : /boleto/.test(n) ? 'Boleto'
    : /nu pagamentos|mastercard|visa|\belo\b|cartao|parcelamento|\d\s?x\s?r\$/.test(n) ? 'Cartão de crédito' : '';

  // produto: a linha do título (a Shopee corta com "…"); no Mercado Livre, a linha antes de "1 un."
  var LIXO = /detalhes? d[ao] (pedido|compra)|ajuda com|order actions|reportar|falar com|central de ajuda|pedido total|id do pedido|pago por|copiar|indicado|moedas|coins|\blive\b|assista|pessoas estao|\brua\b|avenida|\+55|comprar novamente|avaliar|avaliacao|rastrear|confirmar entrega|fechar|reembols|precisa de ajuda|baixar nf|opinar|trocar|devolver|garantia|cobertura|nf-e|entregue|como ja se passaram|voce pode|pedido realizado|data do|postado|concluido|sob encomenda|lives e|carrinho|^inicio|^meli|^mais$|mastercard|parcelamento|recebido por|cupons|offici|loja oficial|contato com vendedor|baixar comprovante|adicionar ao carrinho|compromisso|entrega rapida|devolucoes|cupom|imposto|bonus|subtotal|enviando|frete|use o app|consiga|informacoes do pedido|numero de referencia|pedido feito|pago em|envio concluido|forma de pagamento|registro de|hide order|mais para amar|anuncio|r\$|^\d+\s?(un\b|un\.|unidades?\b)/;
  var cand = linhas.filter(function (l) { return (l.match(/[a-zà-ú]/gi) || []).length >= 8 && !LIXO.test(semAcento_(l)); });
  var prod = '';
  if (ali) for (i = 1; i < linhas.length && !prod; i++) if (/mainland|china|brasil|brazil|ships from|^cor:|\d+\s?mp\b/i.test(linhas[i]) && cand.indexOf(linhas[i - 1]) >= 0) prod = linhas[i - 1];
  if (ml) for (i = 1; i < linhas.length && !prod; i++) if (/^\d+\s?(un\b|un\.|unidades?\b)/i.test(linhas[i]) && cand.indexOf(linhas[i - 1]) >= 0) prod = linhas[i - 1];
  for (i = 0; i < cand.length && !prod; i++) if (/(…|\.\.\.)$/.test(cand[i])) {
    prod = cand[i]; var ant = linhas[linhas.indexOf(cand[i]) - 1]; // no Mercado Livre o título quebra em 2 linhas
    if (ml && ant && cand.indexOf(ant) >= 0) prod = ant + ' ' + prod;
  }
  if (!prod && cand.length) prod = cand[ml ? 0 : Math.min(1, cand.length - 1)]; // na Shopee a 1ª costuma ser a loja
  prod = prod.replace(/\s*(…|\.\.\.)$/, '').replace(/\s*[\(\[]?\d+\s?(pcs?|p[cç]s|unidades?)[\)\]]?\s*$/i, '');
  if (prod.length > 48) prod = prod.slice(0, 48).replace(/\s+\S*$/, '');
  if (/reembolsado|reembolso (avancado )?concluido/.test(n)) prod += ' (reembolsado)';

  return { leu: linhas.length > 0, pedido: true, plataforma: plat, produto: prod, loja: plat + (prod ? ' - ' + prod : ''),
           total: total, data: data, hora: hora, pag: pag, cat: '' };
};
var PERMITIDAS = ["appDados","appSalvar","appExcluir","appCategorias","appLerCupom","appPendencias","appResponder","appImportar","appImportacoes","appDetectadas","appConfirmarDet","appDescartarDet","appEstornoDet"];
var FUNCOES = {appDados: appDados, appSalvar: appSalvar, appExcluir: appExcluir, appCategorias: appCategorias, appLerCupom: appLerCupom, appPendencias: appPendencias, appResponder: appResponder, appImportar: appImportar, appImportacoes: appImportacoes, appDetectadas: appDetectadas, appConfirmarDet: appConfirmarDet, appDescartarDet: appDescartarDet, appEstornoDet: appEstornoDet};
  // =================== fim das funções do app ===================

  // Abas que o app usa: as conhecidas + as que alguma função já pediu. Lidas todas num pedido só.
  var PADRAO = ['Compras', 'Listas', 'Cartões', 'Detectadas', 'Importações'];
  function conhecidas() {
    var l = PADRAO.slice();
    try { JSON.parse(localStorage.getItem('abas:todas') || '[]').forEach(function (n) { if (l.indexOf(n) < 0) l.push(n); }); } catch (e) {}
    return l;
  }
  function anota(nomes) {
    var l = conhecidas(), mudou = false;
    nomes.forEach(function (n) { if (l.indexOf(n) < 0 && SO_TAMANHO.indexOf(n) < 0) { l.push(n); mudou = true; } });
    if (mudou) try { localStorage.setItem('abas:todas', JSON.stringify(l.filter(function (n) { return PADRAO.indexOf(n) < 0; }))); } catch (e) {}
  }

  // api(acao, dados) é o pedido ao servidor do Google (com login), feito pela ponte.
  // Leituras pedidas ao mesmo tempo (ex.: as 3 telas ao abrir) viram um pedido só, e cada aba lida
  // é reaproveitada por alguns segundos. Gravar continua seguro: o servidor confere a versão de cada aba.
  var VALIDADE = 60000, lote = null, lidoEm = {}, lendo = {};
  // Última cópia da planilha guardada no aparelho: ao abrir, a tela aparece na hora com ela
  // e é atualizada assim que o Google responder.
  // Fica no IndexedDB do navegador (o armazenamento pequeno é dividido com o app do carro, no mesmo endereço).
  var GUARDA_DIAS = 7;
  try { localStorage.removeItem('copiaPlanilha'); } catch (e) {}
  function banco() {
    return new Promise(function (ok, falha) {
      var r = indexedDB.open('financeiro', 1);
      r.onupgradeneeded = function () { r.result.createObjectStore('copia'); };
      r.onsuccess = function () { ok(r.result); }; r.onerror = function () { falha(r.error); };
    });
  }
  var copiaPronta = (window.indexedDB ? banco().then(function (db) {
    return new Promise(function (ok) {
      var q = db.transaction('copia').objectStore('copia').get('planilha');
      q.onsuccess = function () {
        var g = q.result;
        if (g && Date.now() - g.em < GUARDA_DIAS * 864e5 && !Object.keys(foto).length) { foto = g.foto || {}; if (g.tz) info.tz = g.tz; if (g.nome) info.nome = g.nome; }
        ok();
      };
      q.onerror = function () { ok(); };
    });
  }) : Promise.resolve()).catch(function () {});
  var guardaTimer = null;
  function guarda() {
    clearTimeout(guardaTimer);
    guardaTimer = setTimeout(function () {
      if (!window.indexedDB) return;
      var g = { em: Date.now(), tz: info.tz, nome: info.nome, foto: foto };
      banco().then(function (db) { db.transaction('copia', 'readwrite').objectStore('copia').put(g, 'planilha'); }).catch(function () {});
    }, 300);
  }
  function pede(api, nomes) {
    if (!lote) {
      lote = { nomes: [], p: null };
      var este = lote;
      este.p = new Promise(function (ok, falha) {
        setTimeout(function () {
          lote = null;
          api('ler', { abas: este.nomes, soTamanho: SO_TAMANHO }).then(function (r) {
            info.tz = r.tz || info.tz; info.nome = r.nome || info.nome;
            var agora = Date.now();
            este.nomes.forEach(function (n) { var f = r.abas[n] || { existe: false, versao: 'x' }; f.so = SO_TAMANHO.indexOf(n) >= 0; foto[n] = f; lidoEm[n] = agora; });
            guarda(); ok();
          }, falha);
        }, 15);
      });
    }
    nomes.forEach(function (n) { if (lote.nomes.indexOf(n) < 0) lote.nomes.push(n); });
    return lote.p;
  }
  async function carrega(api, nomes, forca) {
    var agora = Date.now(), espera = [], falta = [];
    nomes.forEach(function (n) {
      if (lendo[n]) espera.push(lendo[n]);
      else if (forca || !foto[n] || agora - (lidoEm[n] || 0) > VALIDADE) falta.push(n);
    });
    if (falta.length) {
      var p = pede(api, falta);
      falta.forEach(function (n) { lendo[n] = p; });
      p.then(limpa, limpa);
      function limpa() { falta.forEach(function (n) { if (lendo[n] === p) delete lendo[n]; }); }
      espera.push(p);
    }
    await Promise.all(espera);
  }
  function esquece(nomes) { nomes.forEach(function (n) { delete foto[n]; delete lidoEm[n]; }); }
  // Depois de gravar, a cópia local já é a planilha nova: guarda com a versão calculada aqui, do mesmo jeito
  // que o servidor calcula. Se não bater (ex.: fórmula que mudou), a próxima gravação refaz com dados novos.
  function atualizaDepoisDeGravar(nomes) {
    nomes.forEach(function (n) {
      var a = run.abas[n];
      if (!a || a.so) { esquece([n]); return; }
      var nr = a.getLastRow(), nc = a.getLastColumn();
      var v = (nr && nc) ? a.getRange(1, 1, nr, nc).getValues().map(function (r) { return r.map(cod); }) : [];
      var h = md5(new TextEncoder().encode(JSON.stringify(v))).map(function (b) { return ('0' + b.toString(16)).slice(-2); }).join('');
      foto[n] = { existe: true, n: nr, c: nc, v: v, versao: nr + ':' + nc + ':' + h, so: false };
      lidoEm[n] = Date.now();
    });
    guarda();
  }

  var SO_LEITURA = ['appDados', 'appCategorias', 'appPendencias', 'appDetectadas', 'appImportacoes'];
  // Roda a função sobre a cópia guardada, sem gravar nada (só para mostrar algo enquanto o Google responde).
  function previa(fn, args) {
    var faltando = conhecidas().some(function (n) { return !foto[n]; });
    if (faltando || SO_LEITURA.indexOf(fn) < 0) return undefined;
    var velhas = conhecidas().some(function (n) { return Date.now() - (lidoEm[n] || 0) > VALIDADE; });
    if (!velhas) return undefined; // dados frescos: a resposta normal já vem na hora
    run = { abas: {}, usadas: {}, tocadas: {}, novas: {}, ops: [], pend: null, uuids: [], u: 0 };
    try { var r = FUNCOES[fn].apply(null, JSON.parse(JSON.stringify(args || []))); return run.pend ? undefined : JSON.parse(JSON.stringify(r === undefined ? null : r)); }
    catch (e) { return undefined; }
  }

  async function chamar(fn, args, api, aoTerPrevia) {
    if (!FUNCOES[fn]) throw new Error('Função não permitida: ' + fn);
    await copiaPronta;
    if (aoTerPrevia) { var pv = previa(fn, args); if (pv !== undefined) { try { aoTerPrevia(pv); } catch (e) { console.error(e); } } }
    await carrega(api, conhecidas());
    var uuids = [];
    for (var tentativa = 0; tentativa < 12; tentativa++) {
      run = { abas: {}, usadas: {}, tocadas: {}, novas: {}, ops: [], pend: null, uuids: uuids, u: 0 };
      var res, erro = null;
      try { res = FUNCOES[fn].apply(null, JSON.parse(JSON.stringify(args || []))); } catch (e) { erro = e; }
      var pend = run.pend;
      if (pend && pend.aba) { await carrega(api, [pend.aba]); continue; }
      if (pend && pend.ler) {
        var t = await api('texto', { b64: pend.ler.b64, mime: pend.ler.mime, nome: pend.ler.nome });
        textos[pend.ler.k] = t.texto || ''; continue;
      }
      if (erro) throw erro;
      var usadas = Object.keys(run.usadas);
      if (run.ops.length) {
        var versoes = {};
        Object.keys(run.tocadas).forEach(function (n) { if (!run.novas[n] || foto[n]) versoes[n] = foto[n] ? foto[n].versao : 'x'; });
        var g = await api('gravar', { versoes: versoes, ops: run.ops });
        if (g && g.mudou) { await carrega(api, usadas, true); continue; } // a planilha mudou no meio: refaz com os dados novos
        atualizaDepoisDeGravar(Object.keys(run.tocadas));
      }
      anota(usadas);
      return res === undefined ? null : JSON.parse(JSON.stringify(res));
    }
    throw new Error('A planilha está mudando muito agora. Tente de novo em instantes.');
  }

  // chamado ao abrir o app: já busca tudo enquanto a tela monta
  function esquecerTudo() { foto = {}; lidoEm = {}; if (window.indexedDB) banco().then(function (db) { db.transaction('copia', 'readwrite').objectStore('copia').delete('planilha'); }).catch(function () {}); }
  function preparar(api) { return carrega(api, conhecidas()).catch(function () {}); }

  return { chamar: chamar, preparar: preparar, esquecerTudo: esquecerTudo, funcoes: PERMITIDAS.slice() };
})();

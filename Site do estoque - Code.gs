/**
 * Gestão de Estoque · Dínamus São Paulo — servidor do site (Google Apps Script).
 *
 * Este arquivo fica DENTRO da planilha "Estoque DNSP - Base"
 * (Extensões > Apps Script). Ele lê e grava nas abas Itens,
 * Movimentações e Patrimônio, e mantém a aba Acessos (lista de pessoas, sem códigos).
 *
 * Cada pessoa tem um usuário (ex.: @tayna), nome completo, perfil e um código de 4 a 8 números:
 *   - Criador: faz tudo, vê o patrimônio e cadastra Administradores e Lançadores.
 *   - Administrador: itens, estoque mínimo, apagar lançamentos; cadastra Lançadores.
 *   O patrimônio (com os valores dos bens) só aparece para o Criador.
 *   - Lançador: lança entradas, retiradas e contagens, e edita lançamentos.
 * O Criador é cadastrado no primeiro acesso ao site. Os códigos ficam guardados
 * (embaralhados) nas propriedades do script, nunca na planilha.
 */

var ABA = { items: 'Itens', moves: 'Movimentações', assets: 'Patrimônio' };
var TIPO = { in: 'Entrada', out: 'Retirada', adj: 'Contagem' };
var TIPO_INV = { 'Entrada': 'in', 'Retirada': 'out', 'Contagem': 'adj' };
var TZ = 'America/Sao_Paulo';

// Colunas de cada aba (a ordem precisa bater com o cabeçalho da planilha).
var COL_ITEM = ['id', 'name', 'cat', 'unit', 'min', 'place', 'brands', 'notes', 'active']; // J = Saldo, K = Status (fórmulas)
var COL_MOVE = ['id', 'date', 'item', 'itemName', 'type', 'qty', 'eff', 'count', 'dest', 'brand', 'who', 'note', 'at', 'edited'];
var COL_ASSET = ['id', 'code', 'tag', 'name', 'cat', 'brand', 'serial', 'value', 'date', 'supplier', 'doc', 'state', 'place', 'resp', 'checked', 'notes'];

/* ---------------- página ---------------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Gestão de Estoque · Dínamus São Paulo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Permite abrir o site dentro do app (página no GitHub Pages).
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- ponto de entrada único ---------------- */
function api(req) {
  req = req || {};
  var a = req.a, p = req.p || {};
  if (a === 'status') return { configured: configured_() };
  if (a === 'setup') return setup_(p);
  var me = auth_(req.user, req.pin);
  var lock = null;
  if (a !== 'load' && a !== 'login') { lock = LockService.getScriptLock(); lock.waitLock(20000); }
  try {
    switch (a) {
      case 'login': case 'load': break;
      case 'addMove': addMove_(p, me); break;
      case 'editMove': editMove_(p, me); break;
      case 'delMove': admin_(me); delRow_(ABA.moves, p.id); break;
      case 'saveItem': admin_(me); saveItem_(p, me); break;
      case 'archiveItem': admin_(me); archiveItem_(p.id); break;
      case 'saveAsset': owner_(me); saveAsset_(p); break;
      case 'delAsset': owner_(me); delRow_(ABA.assets, p.id); break;
      case 'saveUser': saveUser_(me, p); break;
      case 'myPin': myPin_(me, p); break;
      default: throw new Error('Ação desconhecida.');
    }
    if (lock) SpreadsheetApp.flush();
    return load_(userOf_(me.login) || userOf_(login_(p.newLogin)) || me);
  } finally {
    if (lock) lock.releaseLock();
  }
}

/* ---------------- pessoas e códigos ---------------- */
var ROLE_N = { owner: 'Criador', admin: 'Administrador', team: 'Lançador' };
function props_() { return PropertiesService.getScriptProperties(); }
function configured_() { return !!props_().getProperty('OWNER'); }
function hash_(login, pin) {
  var salt = props_().getProperty('SALT');
  if (!salt) { salt = Utilities.getUuid(); props_().setProperty('SALT', salt); }
  var raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + login + '|' + String(pin));
  return Utilities.base64Encode(raw);
}
function validPin_(pin) { return /^\d{4,8}$/.test(String(pin || '')); }
function login_(v) {
  return String(v || '').trim().replace(/^@+/, '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}
function validLogin_(l) { return /^[a-z0-9][a-z0-9._]{2,23}$/.test(l); }
function userOf_(login) {
  var raw = props_().getProperty('U_' + login);
  return raw ? JSON.parse(raw) : null;
}
function putUser_(u) { props_().setProperty('U_' + u.login, JSON.stringify(u)); }
function allUsers_() {
  var all = props_().getProperties(), out = [];
  Object.keys(all).forEach(function (k) { if (k.indexOf('U_') === 0) out.push(JSON.parse(all[k])); });
  var ord = { owner: 0, admin: 1, team: 2 };
  return out.sort(function (a, b) { return (ord[a.role] - ord[b.role]) || String(a.name).localeCompare(String(b.name)); });
}
function pub_(u) { return { login: u.login, name: u.name, role: u.role, phone: u.phone || '', active: u.active !== false }; }
function auth_(user, pin) {
  if (!configured_()) throw new Error('O site ainda não foi configurado.');
  var login = login_(user);
  if (!login || !pin) throw new Error('Informe seu usuário e código.');
  var cache = CacheService.getScriptCache(), key = 'tries_' + login, tries = Number(cache.get(key) || 0);
  if (tries >= 8) throw new Error('Muitas tentativas erradas com esse usuário. Aguarde 10 minutos e tente de novo.');
  var u = userOf_(login);
  if (!u || u.hash !== hash_(login, pin)) {
    cache.put(key, String(tries + 1), 600);
    throw new Error('Usuário ou código incorreto.');
  }
  if (u.active === false) throw new Error('Esse acesso foi desativado. Fale com a secretaria.');
  return u;
}
function setup_(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (configured_()) throw new Error('O Criador já foi cadastrado.');
    var u = newUser_(p, 'owner', null);
    props_().setProperty('OWNER', u.login);
    syncUsers_();
    return { configured: true };
  } finally { lock.releaseLock(); }
}
function newUser_(p, role, by) {
  var login = login_(p.login), name = String(p.name || '').trim();
  if (name.split(/\s+/).length < 2) throw new Error('Informe o nome completo (nome e sobrenome).');
  if (!validLogin_(login)) throw new Error('O usuário precisa ter de 3 a 24 caracteres: letras, números, ponto ou _ (sem espaço).');
  if (userOf_(login)) throw new Error('O usuário @' + login + ' já existe. Escolha outro.');
  if (!validPin_(p.pin)) throw new Error('O código precisa ter de 4 a 8 números.');
  var u = { login: login, name: text_(name, 120), role: role, phone: text_(p.phone, 40), active: true,
    hash: hash_(login, p.pin), by: by ? by.login : '', at: new Date().toISOString() };
  putUser_(u);
  return u;
}
// Quem pode mexer em quem: o Criador mexe em todos; o Administrador só em Lançadores.
function canManage_(me, role) { return me.role === 'owner' ? role !== 'owner' : (me.role === 'admin' && role === 'team'); }
// p: { login, name, phone, role, pin, active, isNew }
function saveUser_(me, p) {
  var role = p.role;
  if (p.isNew) {
    if (!ROLE_N[role] || role === 'owner') throw new Error('Escolha o perfil.');
    if (!canManage_(me, role)) throw new Error('Você só pode cadastrar Lançadores.');
    newUser_(p, role, me);
  } else {
    var u = userOf_(login_(p.login));
    if (!u) throw new Error('Pessoa não encontrada.');
    var self = u.login === me.login;
    if (!self && !canManage_(me, u.role)) throw new Error('Você não pode alterar esse acesso.');
    if (p.name != null) {
      var name = String(p.name).trim();
      if (name.split(/\s+/).length < 2) throw new Error('Informe o nome completo (nome e sobrenome).');
      u.name = text_(name, 120);
    }
    if (p.phone != null) u.phone = text_(p.phone, 40);
    if (role && role !== u.role) {
      if (self || !ROLE_N[role] || role === 'owner' || !canManage_(me, role)) throw new Error('Você não pode dar esse perfil.');
      u.role = role;
    }
    if (p.active != null) {
      if (self) throw new Error('Você não pode desativar o seu próprio acesso.');
      u.active = !!p.active;
    }
    var newLogin = p.newLogin ? login_(p.newLogin) : u.login, oldLogin = u.login;
    if (newLogin !== oldLogin) {
      if (!validLogin_(newLogin)) throw new Error('O usuário precisa ter de 3 a 24 caracteres: letras, números, ponto ou _ (sem espaço).');
      if (userOf_(newLogin)) throw new Error('O usuário @' + newLogin + ' já existe. Escolha outro.');
      if (!p.pin) throw new Error('Para mudar o usuário, digite também o código (pode ser o mesmo de antes).');
      u.login = newLogin;
    }
    if (p.pin) {
      if (!validPin_(p.pin)) throw new Error('O código precisa ter de 4 a 8 números.');
      u.hash = hash_(u.login, p.pin);
    }
    putUser_(u);
    if (newLogin !== oldLogin) {
      props_().deleteProperty('U_' + oldLogin);
      if (props_().getProperty('OWNER') === oldLogin) props_().setProperty('OWNER', newLogin);
    }
  }
  syncUsers_();
}
function myPin_(me, p) {
  if (!validPin_(p.pin)) throw new Error('O código precisa ter de 4 a 8 números.');
  var u = userOf_(me.login); u.hash = hash_(u.login, p.pin); putUser_(u);
}
function owner_(me) { if (me.role !== 'owner') throw new Error('Só o Criador tem acesso ao patrimônio.'); }
function admin_(me) { if (me.role !== 'admin' && me.role !== 'owner') throw new Error('Só o Administrador ou o Criador pode fazer isso.'); }
// Aba "Acessos": lista de pessoas para consulta (sem códigos). É reescrita a cada alteração.
function syncUsers_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Acessos') || ss.insertSheet('Acessos');
  var rows = [['Usuário', 'Nome completo', 'Perfil', 'Telefone', 'Situação', 'Cadastrado por', 'Cadastrado em']];
  allUsers_().forEach(function (u) {
    rows.push(['@' + u.login, u.name, ROLE_N[u.role], u.phone || '', u.active === false ? 'Desativado' : 'Ativo', u.by ? '@' + u.by : '', u.at ? new Date(u.at) : '']);
  });
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
}

/* ---------------- leitura ---------------- */
function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('A aba "' + name + '" não foi encontrada na planilha.');
  return sh;
}
function ymd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}
function rows_(name, cols) {
  var sh = sheet_(name), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var vals = sh.getRange(2, 1, n, cols.length).getValues(), out = [];
  for (var i = 0; i < vals.length; i++) {
    if (!vals[i][0]) continue;
    var o = { _row: i + 2 };
    for (var j = 0; j < cols.length; j++) o[cols[j]] = vals[i][j];
    out.push(o);
  }
  return out;
}
function load_(me) {
  var items = rows_(ABA.items, COL_ITEM).map(function (r) {
    return { id: String(r.id), name: String(r.name), cat: String(r.cat || ''), unit: String(r.unit || 'Unidade'),
      min: r.min === '' || r.min == null ? '' : Number(r.min), place: String(r.place || ''),
      brands: String(r.brands || '').split(',').map(function (b) { return b.trim(); }).filter(String),
      notes: String(r.notes || ''), archived: String(r.active).toLowerCase() === 'não' };
  });
  var moves = rows_(ABA.moves, COL_MOVE).map(function (r) {
    return { id: String(r.id), date: ymd_(r.date), item: String(r.item), itemName: String(r.itemName || ''),
      type: TIPO_INV[r.type] || 'in', qty: Number(r.qty) || 0, eff: Number(r.eff) || 0,
      count: r.count === '' || r.count == null ? null : Number(r.count), dest: String(r.dest || ''),
      brand: String(r.brand || ''), who: String(r.who || ''), note: String(r.note || ''),
      at: r.at instanceof Date ? r.at.toISOString() : String(r.at || ''), edited: String(r.edited || '') };
  });
  // Patrimônio (e os valores dos bens) só vão para o Criador.
  var assets = me.role !== 'owner' ? [] : rows_(ABA.assets, COL_ASSET).map(function (r) {
    var o = {};
    COL_ASSET.forEach(function (c) { o[c] = (c === 'date' || c === 'checked') ? ymd_(r[c]) : (c === 'value' ? (r[c] === '' ? '' : Number(r[c])) : String(r[c] == null ? '' : r[c])); });
    return o;
  });
  var users = me.role === 'team' ? null : allUsers_().map(pub_);
  return { me: pub_(me), users: users, items: items, moves: moves, assets: assets, at: new Date().toISOString() };
}

/* ---------------- gravação ---------------- */
function newId_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function findRow_(name, id) {
  var sh = sheet_(name), n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}
function delRow_(name, id) {
  var r = findRow_(name, id);
  if (!r) throw new Error('Registro não encontrado. Recarregue a página.');
  sheet_(name).deleteRow(r);
}
function text_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max || 300); }
function num_(v) { var n = Number(String(v).replace(',', '.')); if (!isFinite(n)) throw new Error('Quantidade inválida.'); return Math.round(n * 100) / 100; }
function date_(s) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  if (!m) return new Date(Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'12:00:00"));
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
}
function balance_(itemId, skipMoveId) {
  var s = 0;
  rows_(ABA.moves, COL_MOVE).forEach(function (m) { if (String(m.item) === String(itemId) && String(m.id) !== String(skipMoveId || '')) s += Number(m.eff) || 0; });
  return Math.round(s * 100) / 100;
}
function itemOf_(id) {
  var it = rows_(ABA.items, COL_ITEM).filter(function (r) { return String(r.id) === String(id); })[0];
  if (!it) throw new Error('Item não encontrado. Recarregue a página.');
  return it;
}
function moveRow_(p, id, at, edited, who) {
  var it = itemOf_(p.item), type = p.type;
  if (!TIPO[type]) throw new Error('Tipo de lançamento inválido.');
  var q = num_(p.qty), eff, count = '';
  if (type === 'adj') { if (q < 0) throw new Error('A contagem não pode ser negativa.'); count = q; eff = Math.round((q - balance_(it.id, id)) * 100) / 100; q = Math.abs(eff); }
  else { if (!(q > 0)) throw new Error('Informe uma quantidade maior que zero.'); eff = type === 'out' ? -q : q; }
  if (type === 'out' && !String(p.dest || '').trim()) throw new Error('Escolha para onde vai a retirada.');
  return [id, date_(p.date), it.id, it.name, TIPO[type], q, eff, count, text_(p.dest, 80), text_(p.brand, 80), text_(who, 120), text_(p.note, 300), at, edited || ''];
}
function addMove_(p, me) {
  var id = newId_('m'), row = moveRow_(p, id, new Date(), '', me.name);
  if (row[4] === 'Contagem' && row[6] === 0) throw new Error('A contagem bate com o saldo. Nada a ajustar.');
  sheet_(ABA.moves).appendRow(row);
}
function editMove_(p, me) {
  var r = findRow_(ABA.moves, p.id);
  if (!r) throw new Error('Lançamento não encontrado. Recarregue a página.');
  var sh = sheet_(ABA.moves), old = sh.getRange(r, 1, 1, COL_MOVE.length).getValues()[0];
  var log = String(old[13] || ''), stamp = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm');
  log = (log ? log + ' | ' : '') + 'Editado por ' + me.name + ' em ' + stamp;
  var row = moveRow_(p, p.id, old[12], log, old[10]);
  sh.getRange(r, 1, 1, row.length).setValues([row]);
}
function saveItem_(p, me) {
  var name = String(p.name || '').trim();
  if (!name) throw new Error('Informe o nome do item.');
  var sh = sheet_(ABA.items), all = rows_(ABA.items, COL_ITEM);
  var dup = all.filter(function (r) { return String(r.name).toLowerCase() === name.toLowerCase() && String(r.id) !== String(p.id || ''); })[0];
  if (dup) throw new Error('Já existe um item com esse nome.');
  var min = p.min === '' || p.min == null ? '' : num_(p.min);
  var vals = [text_(name, 120), text_(p.cat, 80), text_(p.unit || 'Unidade', 30), min, text_(p.place, 80), text_((p.brands || []).join(', '), 200), text_(p.notes, 300), 'Sim'];
  if (p.id) {
    var r = findRow_(ABA.items, p.id);
    if (!r) throw new Error('Item não encontrado.');
    sh.getRange(r, 2, 1, vals.length).setValues([vals]);
    return;
  }
  var id = newId_('i'), row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 9).setValues([[id].concat(vals)]);
  sh.getRange(row, 10, 1, 2).setFormulas([[saldoF_(row), statusF_(row)]]);
  var start = p.start === '' || p.start == null ? 0 : num_(p.start);
  if (start > 0) {
    sheet_(ABA.moves).appendRow([newId_('m'), date_(''), id, name, 'Contagem', start, start, start, '', '', text_(me.name, 120), 'Quantidade inicial no cadastro', new Date(), '']);
  }
}
function saldoF_(r) { return "=SUMIFS('Movimentações'!$G:$G,'Movimentações'!$C:$C,$A" + r + ')'; }
function statusF_(r) { return '=IF($E' + r + '="","Sem mínimo",IF($J' + r + '<=$E' + r + ',"REPOR","OK"))'; }
function archiveItem_(id) {
  var r = findRow_(ABA.items, id);
  if (!r) throw new Error('Item não encontrado.');
  sheet_(ABA.items).getRange(r, 9).setValue('Não');
}
function saveAsset_(p) {
  if (!String(p.name || '').trim()) throw new Error('Informe o bem.');
  var sh = sheet_(ABA.assets), id = p.id || newId_('p');
  var row = COL_ASSET.map(function (c) {
    if (c === 'id') return id;
    if (c === 'value') return p.value === '' || p.value == null ? '' : num_(p.value);
    if (c === 'date' || c === 'checked') return p[c] ? date_(p[c]) : '';
    return text_(p[c], 300);
  });
  if (p.id) {
    var r = findRow_(ABA.assets, p.id);
    if (!r) throw new Error('Bem não encontrado.');
    sh.getRange(r, 1, 1, row.length).setValues([row]);
  } else sh.appendRow(row);
}

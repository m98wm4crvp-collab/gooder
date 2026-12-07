/**
 * Gooder 冷凍披薩訂單 — Google 試算表後台
 * 店家管理密碼：第一次打開 App 時設定，之後可在 App「設定」頁更換。
 * 忘記密碼：Apps Script 左邊齒輪「專案設定」→「指令碼屬性」→ 刪掉 ADMIN_PIN，再打開 App 重新設定。
 * 部署成「網頁應用程式」，執行身分：我；存取權：所有人
 */

const SHEETS = { orders: '訂單', customers: '客戶', products: '口味', settings: '設定', groups: '開團', entries: '團購登記' };
const STATUS = { pay: '待匯款', paid: '已收款', shipped: '已出貨', done: '已完成', cancel: '已取消' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.g) {
    const t = HtmlService.createTemplateFromFile('group');
    t.boot = JSON.stringify({ token: safeTok_(p.g), key: safeTok_(p.k) });
    return t.evaluate().setTitle('Gooder 團購')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Gooder 訂單')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** 給 GitHub 版網頁呼叫用（網頁畫面放在 GitHub，資料還是在這份試算表） */
function doPost(e) {
  const FN = { setupPin: setupPin, changePin: changePin, load: load, write: write, ocrImage: ocrImage,
    pubLoad: pubLoad, pubSave: pubSave, pubDelete: pubDelete, pubPaid: pubPaid, pubImport: pubImport, pubClose: pubClose,
    pubReport: pubReport, pubReportName: pubReportName, pubSetPay: pubSetPay,
    adminCloseGroup: adminCloseGroup, adminCancelGroup: adminCancelGroup, adminDeleteGroup: adminDeleteGroup };
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const f = FN[b.fn]; if (!f) throw new Error('NO_FN');
    out = { ok: true, data: f.apply(null, b.args || []) };
  } catch (err) { out = { ok: false, err: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getPin_() { return PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || ''; }
function check_(pin) {
  const real = getPin_();
  if (!real) throw new Error('NO_PIN_SET');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinfail') || 0);
  if (fails >= 20) throw new Error('LOCKED');
  if (String(pin) !== real) { cache.put('pinfail', String(fails + 1), 600); throw new Error('BAD_PIN'); }
}
function validPin_(p) { if (!/^\d{4}$/.test(String(p))) throw new Error('PIN_FORMAT'); return String(p); }
/** 第一次設定店家密碼（只有還沒設定過時可以用） */
function setupPin(newPin) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try { if (getPin_()) throw new Error('PIN_EXISTS'); PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', validPin_(newPin)); return 'ok'; }
  finally { lock.releaseLock(); }
}
/** 更換店家密碼 */
function changePin(oldPin, newPin) {
  check_(oldPin);
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', validPin_(newPin));
  return 'ok';
}

function header_(col) {
  const base = ['id', '資料（請勿修改）'];
  if (col === 'orders') return base.concat(['編號', '建立時間', '狀態', '客戶／團主', '電話', '地址', '口味明細', '顆數', '價格', '商品小計', '運費', '應付總額', '團購分訂購人', '備註']);
  if (col === 'customers') return base.concat(['姓名', '電話', '地址']);
  if (col === 'products') return base.concat(['口味', '零售價', '團購價']);
  if (col === 'groups') return base.concat(['團名', '團主', '電話', '地址', '收單截止', '狀態']);
  if (col === 'entries') return base.concat(['開團', '名字', '口味', '顆數', '已付款', '來源']);
  return base.concat(['內容']);
}

function sheet_(col) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEETS[col]);
  if (!sh) {
    sh = ss.insertSheet(SHEETS[col]);
    sh.appendRow(header_(col));
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, header_(col).length).setFontWeight('bold');
    sh.hideColumns(1, 2);
  }
  return sh;
}

function txt_(v) { return v === undefined || v === null || v === '' ? '' : "'" + v; }

function readable_(col, d) {
  if (col === 'orders') {
    const items = (d.items || []).map(function (i) { return i.name + '×' + i.qty; }).join('、');
    const members = (d.members || []).map(function (m) {
      return m.name + '：' + (m.items || []).map(function (i) { return i.name + '×' + i.qty; }).join('、') + (m.packed ? '（已分裝）' : '');
    }).join('\n');
    return [txt_(d.no), d.createdAt ? new Date(d.createdAt) : '', STATUS[d.status] || d.status || '', d.customerName || '', txt_(d.phone), d.address || '',
      items, d.qty || 0, d.priceType === 'group' ? '團購價' : '零售價', d.subtotal || 0, d.shippingFee || 0, d.total || 0, members, d.note || ''];
  }
  if (col === 'customers') return [d.name || '', txt_(d.phone), d.address || ''];
  if (col === 'products') return [d.name || '', d.retail || 0, d.group || 0];
  if (col === 'groups') return [d.title || '', d.leader || '', txt_(d.phone), d.address || '', d.deadline || '', d.status === 'open' ? '收單中' : d.status === 'cancel' ? '已取消' : '已結單'];
  if (col === 'entries') {
    const names = {}; readAll_('products').forEach(function (p) { names[p.id] = p.name; });
    const q = d.q || {}; let n = 0;
    const txt = Object.keys(q).filter(function (k) { return q[k] > 0; }).map(function (k) { n += q[k]; return (names[k] || k) + '×' + q[k]; }).join('、');
    return [d.groupTitle || d.groupId || '', d.name || '', txt, n, d.paid ? '是' : '', d.source || '連結'];
  }
  return [JSON.stringify(d)];
}

function readAll_(col) {
  const sh = sheet_(col);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 2).getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
    let o = {};
    try { o = JSON.parse(r[1]); } catch (e) {}
    o.id = String(r[0]);
    return o;
  });
}

function seed_() {
  if (!readAll_('products').length) {
    [['p1', '莓醋煙鴨', 225, 180], ['p2', '瑪格麗特', 180, 120], ['p3', '辣味培根', 220, 175], ['p4', '原味起司', 160, 100]]
      .forEach(function (p, i) { put_('products', p[0], { name: p[1], retail: p[2], group: p[3], order: i + 1 }); });
  }
  if (!readAll_('settings').some(function (x) { return x.id === 'main'; })) {
    put_('settings', 'main', { groupMin: 50, shipFee: 0, bank: '' });
  }
}

function put_(col, id, obj) {
  const sh = sheet_(col);
  const n = sh.getLastRow();
  const ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const idx = ids.indexOf(String(id));
  delete obj.id;
  const row = [String(id), JSON.stringify(obj)].concat(readable_(col, obj));
  if (idx >= 0) sh.getRange(idx + 2, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function load(pin) {
  check_(pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { seed_(); } finally { lock.releaseLock(); }
  const settings = readAll_('settings').filter(function (x) { return x.id === 'main'; })[0] || {};
  return JSON.stringify({ orders: readAll_('orders'), customers: readAll_('customers'), products: readAll_('products'), settings: settings,
    groups: readAll_('groups'), entries: readAll_('entries'), baseUrl: ScriptApp.getService().getUrl() });
}

function write(pin, op, col, id, data) {
  check_(pin);
  if (!SHEETS[col]) throw new Error('BAD_COL');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(col);
    const n = sh.getLastRow();
    const ids = n > 1 ? sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const idx = ids.indexOf(String(id));
    if (op === 'delete') { if (idx >= 0) sh.deleteRow(idx + 2); return 'ok'; }
    let obj = JSON.parse(data || '{}');
    if (op === 'update' && idx >= 0) {
      let cur = {};
      try { cur = JSON.parse(sh.getRange(idx + 2, 2).getValue()); } catch (e) {}
      obj = Object.assign(cur, obj);
    }
    put_(col, id, obj);
    return 'ok';
  } finally {
    lock.releaseLock();
  }
}

/** 截圖文字辨識：把 LINE 截圖轉成文字（需要在「服務」加入 Drive API） */
function ocrImage(pin, b64, mime) {
  check_(pin);
  if (typeof Drive === 'undefined') throw new Error('NO_DRIVE');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg', 'gooder-line.jpg');
  let id, lastErr;
  const langs = ['zh', ''];
  for (let k = 0; k < langs.length && !id; k++) {
    const opt = langs[k] ? { ocrLanguage: langs[k] } : {};
    try {
      if (Drive.Files.create) {
        id = Drive.Files.create({ name: 'gooder-ocr-temp', mimeType: 'application/vnd.google-apps.document' }, blob, opt).id;
      } else {
        opt.ocr = true;
        id = Drive.Files.insert({ title: 'gooder-ocr-temp', mimeType: 'application/vnd.google-apps.document' }, blob, opt).id;
      }
    } catch (e) { lastErr = e; }
  }
  if (!id) throw lastErr || new Error('OCR_FAILED');
  try {
    return DocumentApp.openById(id).getBody().getText();
  } finally {
    try { Drive.Files.remove(id); } catch (e) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e2) {} }
  }
}

/** 第一次加完截圖功能後，在上方選這個函式按「執行」，完成授權 */
function authorize() {
  DocumentApp.getActiveDocument;
  DriveApp.getRootFolder();
  return '授權完成';
}


/* ================= 開團（團主／購買者頁面） ================= */
function safeTok_(v) { return String(v || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 40); }
function rid_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function del_(col, id) {
  const sh = sheet_(col); const n = sh.getLastRow();
  if (n < 2) return;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const idx = ids.indexOf(String(id)); if (idx >= 0) sh.deleteRow(idx + 2);
}
function findGroup_(token) {
  const g = readAll_('groups').filter(function (x) { return x.token && x.token === token; })[0];
  if (!g) throw new Error('NO_GROUP');
  return g;
}
function prices_(includeHidden) {
  const ps = readAll_('products').filter(function (p) { return includeHidden || p.active !== false; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); });
  const st = readAll_('settings').filter(function (x) { return x.id === 'main'; })[0] || {};
  return { products: ps.map(function (p) { return { id: p.id, name: p.name, retail: Number(p.retail) || 0, group: Number(p.group) || 0, short: p.short || '', tagline: p.tagline || '' }; }),
    groupMin: Number(st.groupMin) > 0 ? Number(st.groupMin) : 50,
    sizeText: st.sizeText || '橢圓造型・約 4 吋・1 人份', shipNote: st.shipNote || '運費由訂購方負擔，依數量對應的箱子尺寸而不同。' };
}
function isLeader_(g, key) { return !!key && key === g.key; }
function cleanQ_(q, products) {
  const out = {}; const ok = {}; products.forEach(function (p) { ok[p.id] = 1; });
  Object.keys(q || {}).forEach(function (k) { const n = Math.floor(Number(q[k]) || 0); if (ok[k] && n > 0) out[k] = Math.min(n, 999); });
  return out;
}
function pubLoad(token, key) {
  token = safeTok_(token); key = safeTok_(key);
  const g = findGroup_(token); const leader = isLeader_(g, key); const pr = prices_();
  const es = readAll_('entries').filter(function (e) { return e.groupId === g.id; })
    .sort(function (a, b) { return String(a.createdAt || '').localeCompare(String(b.createdAt || '')); });
  return JSON.stringify({
    group: { title: g.title || '', leader: g.leader || '', deadline: g.deadline || '', status: g.status || 'open', payInfo: g.payInfo || '' },
    isLeader: leader, products: pr.products, groupMin: pr.groupMin,
    direct: g.priceMode === 'direct', shipMin: Math.max(0, Math.floor(Number(g.shipMin) || 0)), sizeText: pr.sizeText, shipNote: pr.shipNote, url: ScriptApp.getService().getUrl(),
    // 一般購買者只拿得到數量，看不到其他人的名字和付款狀態
    // 匯款回報只給團主看末五碼；一般購買者只知道每筆有沒有回報／確認，看不到是誰
    entries: es.map(function (e) { return leader ? { id: e.id, name: e.name, q: e.q || {}, source: e.source || '連結', paid: !!e.paid, report: e.report || null } : { id: e.id, q: e.q || {}, paid: !!e.paid, reported: !!e.report }; })
  });
}
function pubSave(token, key, entryJson) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (g.status !== 'open') throw new Error('CLOSED');
    const leader = isLeader_(g, key); const pr = prices_();
    const en = JSON.parse(entryJson || '{}');
    const name = String(en.name || '').trim().slice(0, 40); if (!name) throw new Error('NO_NAME');
    const q = cleanQ_(en.q, pr.products); if (!Object.keys(q).length) throw new Error('NO_QTY');
    const now = new Date().toISOString();
    if (en.id) {
      const cur = readAll_('entries').filter(function (e) { return e.id === String(en.id) && e.groupId === g.id; })[0];
      if (!cur) throw new Error('NOT_FOUND');
      if (!leader && !(en.editKey && en.editKey === cur.editKey)) throw new Error('NO_PERM');
      cur.name = name; cur.q = q; cur.updatedAt = now;
      const id = cur.id; put_('entries', id, cur);
      return JSON.stringify({ id: id, editKey: en.editKey || '' });
    }
    const id = rid_(); const editKey = rid_();
    put_('entries', id, { groupId: g.id, groupTitle: g.title || '', name: name, q: q, paid: false, editKey: editKey,
      source: leader ? '團主' : '連結', createdAt: now, updatedAt: now });
    return JSON.stringify({ id: id, editKey: editKey });
  } finally { lock.releaseLock(); }
}
function pubDelete(token, key, id, editKey) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (g.status !== 'open') throw new Error('CLOSED');
    const cur = readAll_('entries').filter(function (e) { return e.id === String(id) && e.groupId === g.id; })[0];
    if (!cur) return 'ok';
    if (!isLeader_(g, key) && !(editKey && editKey === cur.editKey)) throw new Error('NO_PERM');
    del_('entries', cur.id); return 'ok';
  } finally { lock.releaseLock(); }
}
function pubPaid(token, key, id, paid) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (!isLeader_(g, key)) throw new Error('NO_PERM');
    const cur = readAll_('entries').filter(function (e) { return e.id === String(id) && e.groupId === g.id; })[0];
    if (!cur) throw new Error('NOT_FOUND');
    cur.paid = !!paid; const cid = cur.id; put_('entries', cid, cur);
    if (g.orderId) {   // 已結單：同步到訂單的分裝表
      const o = readAll_('orders').filter(function (x) { return x.id === g.orderId; })[0];
      if (o && o.members) { o.members.forEach(function (m) { if (m.entryId === cid) m.paid = !!paid; }); const oid = o.id; put_('orders', oid, o); }
    }
    return 'ok';
  } finally { lock.releaseLock(); }
}
/** 購買者回報已匯款（結單前後都可以，取消的團不行） */
function pubReport(token, id, editKey, last5, when) {
  token = safeTok_(token);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (g.status === 'cancel') throw new Error('CANCELLED');
    const cur = readAll_('entries').filter(function (e) { return e.id === String(id) && e.groupId === g.id; })[0];
    if (!cur) throw new Error('NOT_FOUND');
    if (!(editKey && editKey === cur.editKey)) throw new Error('NO_PERM');
    const d5 = String(last5 || '').replace(/\D/g, '').slice(-5); if (d5.length !== 5) throw new Error('LAST5');
    const rep = { last5: d5, when: String(when || '').trim().slice(0, 30), at: new Date().toISOString() };
    cur.report = rep; const cid = cur.id; put_('entries', cid, cur);
    if (g.orderId) {
      const o = readAll_('orders').filter(function (x) { return x.id === g.orderId; })[0];
      if (o && o.members) { o.members.forEach(function (m) { if (m.entryId === cid) m.report = rep; }); const oid = o.id; put_('orders', oid, o); }
    }
    return 'ok';
  } finally { lock.releaseLock(); }
}
/** 用名字回報匯款（換手機、接龍登記、別人幫忙登記的人用） */
function pubReportName(token, name, last5, when) {
  token = safeTok_(token);
  const nm = String(name || '').replace(/\s+/g, '').toLowerCase(); if (!nm) throw new Error('NO_NAME');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (g.status === 'cancel') throw new Error('CANCELLED');
    const d5 = String(last5 || '').replace(/\D/g, '').slice(-5); if (d5.length !== 5) throw new Error('LAST5');
    const hits = readAll_('entries').filter(function (e) { return e.groupId === g.id && String(e.name || '').replace(/\s+/g, '').toLowerCase() === nm; });
    if (!hits.length) throw new Error('NAME_NOT_FOUND');
    const rep = { last5: d5, when: String(when || '').trim().slice(0, 30), at: new Date().toISOString(), byName: true };
    const ids = {};
    hits.forEach(function (e) { if (!e.paid) { e.report = rep; ids[e.id] = 1; const eid = e.id; put_('entries', eid, e); } });
    if (g.orderId) {
      const o = readAll_('orders').filter(function (x) { return x.id === g.orderId; })[0];
      if (o && o.members) { o.members.forEach(function (m) { if (ids[m.entryId]) m.report = rep; }); const oid = o.id; put_('orders', oid, o); }
    }
    return String(Object.keys(ids).length);
  } finally { lock.releaseLock(); }
}
/** 團主自己修改收款資訊 */
function pubSetPay(token, key, text) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (!isLeader_(g, key)) throw new Error('NO_PERM');
    g.payInfo = String(text || '').trim().slice(0, 300); const gid = g.id; put_('groups', gid, g);
    return 'ok';
  } finally { lock.releaseLock(); }
}
function pubImport(token, key, membersJson) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = findGroup_(token); if (!isLeader_(g, key)) throw new Error('NO_PERM'); if (g.status !== 'open') throw new Error('CLOSED');
    const pr = prices_(); const ms = JSON.parse(membersJson || '[]'); const now = new Date().toISOString();
    const es = readAll_('entries').filter(function (e) { return e.groupId === g.id; });
    let added = 0;
    ms.forEach(function (m) {
      const name = String(m.name || '').trim().slice(0, 40); const q = cleanQ_(m.q, pr.products);
      if (!name || !Object.keys(q).length) return;
      const ex = es.filter(function (e) { return e.name === name; })[0];
      if (ex) { Object.keys(q).forEach(function (k) { ex.q[k] = (ex.q[k] || 0) + q[k]; }); ex.updatedAt = now; const xid = ex.id; put_('entries', xid, ex); }
      else { const id = rid_(); const ne = { groupId: g.id, groupTitle: g.title || '', name: name, q: q, paid: false, editKey: rid_(), source: '接龍', createdAt: now, updatedAt: now };
        put_('entries', id, ne); ne.id = id; es.push(ne); }
      added++;
    });
    return added;
  } finally { lock.releaseLock(); }
}
function pubClose(token, key) {
  token = safeTok_(token); key = safeTok_(key);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const g = findGroup_(token); if (!isLeader_(g, key)) throw new Error('NO_PERM'); return closeGroup_(g); }
  finally { lock.releaseLock(); }
}
function adminCloseGroup(pin, groupId) {
  check_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = readAll_('groups').filter(function (x) { return x.id === String(groupId); })[0];
    if (!g) throw new Error('NO_GROUP');
    return closeGroup_(g);
  } finally { lock.releaseLock(); }
}
function closeGroup_(g) {
  if (g.status === 'cancel') throw new Error('CANCELLED');
  if (g.status !== 'open' && g.orderId) return g.orderId;
  const pr = prices_(true);
  const es = readAll_('entries').filter(function (e) { return e.groupId === g.id; })
    .sort(function (a, b) { return String(a.createdAt || '').localeCompare(String(b.createdAt || '')); });
  if (!es.length) throw new Error('EMPTY');
  const tot = {}; let qty = 0;
  es.forEach(function (e) { Object.keys(e.q || {}).forEach(function (k) { tot[k] = (tot[k] || 0) + e.q[k]; qty += e.q[k]; }); });
  // 專屬團（直接團購價）：不論數量都用團購價
  const isGroup = g.priceMode === 'direct' || qty >= pr.groupMin;
  const items = pr.products.filter(function (p) { return tot[p.id] > 0; })
    .map(function (p) { return { productId: p.id, name: p.name, qty: tot[p.id], unit: isGroup ? p.group : p.retail }; });
  const subtotal = items.reduce(function (a, i) { return a + i.unit * i.qty; }, 0);
  const members = es.map(function (e) {
    const its = pr.products.filter(function (p) { return (e.q || {})[p.id] > 0; }).map(function (p) { return { productId: p.id, name: p.name, qty: e.q[p.id] }; });
    return { name: e.name, phone: '', address: '', qty: its.reduce(function (a, i) { return a + i.qty; }, 0), packed: false, paid: !!e.paid, report: e.report || null, entryId: e.id, items: its };
  });
  const now = new Date();
  const no = Utilities.formatDate(now, 'Asia/Taipei', 'MMdd') + '-' + rid_().slice(0, 4).toUpperCase();
  const oid = rid_();
  const digits = String(g.phone || '').replace(/\D/g, '');
  put_('orders', oid, { no: no, customerId: digits ? 'c' + digits : 'g' + g.id, customerName: g.leader || g.title || '團主', phone: g.phone || '', address: g.address || '',
    note: '開團：' + (g.title || ''), items: items, qty: qty, priceType: isGroup ? 'group' : 'retail', subtotal: subtotal, shippingFee: 0, total: subtotal,
    status: 'pay', createdAt: now.toISOString(), updatedAt: now.toISOString(), createdBy: '', kind: 'group', members: members, groupId: g.id });
  g.status = 'closed'; g.orderId = oid; g.closedAt = now.toISOString();
  const gid = g.id; put_('groups', gid, g);
  return oid;
}

/** 店家取消開團：連結會顯示「已取消」，不能再下單 */
function adminCancelGroup(pin, groupId) {
  check_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = readAll_('groups').filter(function (x) { return x.id === String(groupId); })[0];
    if (!g) throw new Error('NO_GROUP');
    if (g.status !== 'open') throw new Error('NOT_OPEN');
    g.status = 'cancel'; g.cancelledAt = new Date().toISOString();
    const gid = g.id; put_('groups', gid, g); return 'ok';
  } finally { lock.releaseLock(); }
}
/** 店家刪除開團紀錄（含登記名單）；已建立的訂單不受影響 */
function adminDeleteGroup(pin, groupId) {
  check_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const g = readAll_('groups').filter(function (x) { return x.id === String(groupId); })[0];
    if (!g) return 'ok';
    if (g.status === 'open') throw new Error('STILL_OPEN');
    const sh = sheet_('entries'); const n = sh.getLastRow();
    if (n > 1) {
      const vals = sh.getRange(2, 1, n - 1, 2).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        let o = {}; try { o = JSON.parse(vals[i][1]); } catch (e) {}
        if (o.groupId === g.id) sh.deleteRow(i + 2);
      }
    }
    del_('groups', g.id); return 'ok';
  } finally { lock.releaseLock(); }
}

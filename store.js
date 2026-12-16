/* Almacenamiento local + sincronización con Google Sheets (Apps Script).
   Guarda todo en el celular y, si hay conexión configurada, lo envía a la hoja de cálculo.
   Expone window.TiendaStore con una interfaz mínima parecida a una base de datos. */
(function () {
  'use strict';
  var K_DATA = 'tienda.data.v1', K_QUEUE = 'tienda.queue.v1', K_CONN = 'tienda.conn.v1';
  var COLS = ['sales', 'expenses', 'brands'];
  var data = { sales: {}, expenses: {}, brands: {} };
  var queue = [];
  var conn = { url: '', pin: '' };
  var listeners = [];
  var statusCb = null;
  var syncing = false, lastError = '', lastSync = 0, timer = null;

  function read(key, def) {
    try { var v = localStorage.getItem(key); return v ? JSON.parse(v) : def; } catch (e) { return def; }
  }
  function persist() {
    try {
      localStorage.setItem(K_DATA, JSON.stringify(data));
      localStorage.setItem(K_QUEUE, JSON.stringify(queue));
    } catch (e) { /* almacenamiento lleno o bloqueado */ }
  }
  var d0 = read(K_DATA, null);
  if (d0) COLS.forEach(function (c) { data[c] = d0[c] || {}; });
  queue = read(K_QUEUE, []);
  conn = read(K_CONN, conn);

  function newId() { return 'v' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }

  function snap(col) {
    var ids = Object.keys(data[col]);
    var docs = ids.map(function (id) { var o = data[col][id]; return { id: id, exists: true, data: function () { return o; } }; });
    if (col !== 'brands') docs.sort(function (a, b) { return (b.data().ts || 0) - (a.data().ts || 0); });
    return { docs: docs, size: docs.length, empty: !docs.length, metadata: { fromCache: false, hasPendingWrites: queue.length > 0 } };
  }
  function notify() { listeners.forEach(function (l) { try { l.cb(snap(l.col)); } catch (e) { console.error(e); } }); }

  function apply(op) {
    var c = data[op.col]; if (!c) return;
    if (op.op === 'delete') delete c[op.id];
    else if (op.op === 'add') { if (!(op.id in c)) c[op.id] = op.data; }
    else c[op.id] = op.data;
  }
  function push(op) {
    queue.push(op); apply(op); persist(); notify(); emit(); schedule(800);
  }

  function index(list) {
    var o = {};
    (list || []).forEach(function (x) { var id = x.id; var c = Object.assign({}, x); delete c.id; o[id] = c; });
    return o;
  }

  /* ---------- estado ---------- */
  function getStatus() {
    return {
      connected: !!conn.url, syncing: syncing, pending: queue.length,
      online: navigator.onLine !== false, error: lastError, lastSync: lastSync
    };
  }
  function emit() { if (statusCb) statusCb(getStatus()); }

  /* ---------- sincronización ---------- */
  function post(body) {
    return fetch(conn.url, {
      method: 'POST', redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(body)
    }).then(function (r) { return r.json(); });
  }
  function sync() {
    if (!conn.url || syncing) { emit(); return Promise.resolve(); }
    if (navigator.onLine === false) { emit(); return Promise.resolve(); }
    syncing = true; emit();
    var sent = queue.slice();
    return post({ pin: conn.pin, ops: sent }).then(function (res) {
      if (!res || !res.ok) throw new Error((res && res.error) || 'respuesta');
      queue = queue.slice(sent.length);
      COLS.forEach(function (c) { data[c] = index(res.data && res.data[c]); });
      queue.forEach(apply);
      lastSync = Date.now(); lastError = '';
      persist(); notify();
    }).catch(function (e) {
      lastError = (e && e.message === 'pin') ? 'pin' : 'red';
    }).then(function () {
      syncing = false; emit();
      if (!lastError && queue.length) schedule(500);
    });
  }
  function schedule(ms) {
    clearTimeout(timer);
    timer = setTimeout(function () { sync(); }, ms);
  }

  /* ---------- conexión ---------- */
  function connect(url, pin) {
    url = String(url || '').trim(); pin = String(pin || '').trim();
    if (!/^https:\/\/script\.google\.com\//.test(url)) return Promise.reject(new Error('url'));
    var prev = conn;
    conn = { url: url, pin: pin };
    return post({ pin: pin, ops: [] }).then(function (res) {
      if (!res) throw new Error('respuesta');
      if (!res.ok) throw new Error(res.error === 'pin' ? 'pin' : 'respuesta');
      try { localStorage.setItem(K_CONN, JSON.stringify(conn)); } catch (e) {}
      // subir lo que ya había en este celular (el servidor ignora lo que ya tiene)
      COLS.forEach(function (c) {
        Object.keys(data[c]).forEach(function (id) { queue.push({ op: 'add', col: c, id: id, data: data[c][id] }); });
      });
      persist(); lastError = '';
      return sync();
    }).catch(function (e) {
      conn = prev;
      throw (e && (e.message === 'pin' || e.message === 'respuesta')) ? e : new Error('red');
    });
  }
  function disconnect() {
    conn = { url: '', pin: '' }; lastError = '';
    try { localStorage.removeItem(K_CONN); } catch (e) {}
    emit();
  }

  /* ---------- interfaz tipo base de datos ---------- */
  function collection(name) {
    var q = {
      orderBy: function () { return q; },
      limit: function () { return q; },
      add: function (d) {
        var id = newId(); push({ op: 'add', col: name, id: id, data: d });
        return Promise.resolve({ id: id });
      },
      onSnapshot: function (cb) {
        var l = { col: name, cb: cb }; listeners.push(l);
        setTimeout(function () { cb(snap(name)); }, 0);
        return function () { listeners = listeners.filter(function (x) { return x !== l; }); };
      }
    };
    return q;
  }
  function doc(path) {
    var p = String(path).split('/'), col = p[0], id = p[1];
    return {
      set: function (d) { push({ op: 'set', col: col, id: id, data: d }); return Promise.resolve(); },
      delete: function () { push({ op: 'delete', col: col, id: id }); return Promise.resolve(); }
    };
  }

  /* sincronización automática */
  window.addEventListener('online', function () { emit(); schedule(300); });
  window.addEventListener('offline', emit);
  document.addEventListener('visibilitychange', function () { if (!document.hidden) schedule(300); });
  setInterval(function () { if (!document.hidden && conn.url) sync(); }, 90000);

  window.TiendaStore = {
    db: { collection: collection, doc: doc },
    connect: connect, disconnect: disconnect, sync: sync,
    getConn: function () { return { url: conn.url, pin: conn.pin }; },
    getStatus: getStatus,
    onStatus: function (cb) { statusCb = cb; emit(); },
    start: function () { if (conn.url) schedule(200); }
  };
})();

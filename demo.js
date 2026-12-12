(function () {
  var RealDate = Date;
  var FIXED = new RealDate(2026, 11, 13, 10, 0, 0).getTime();
  function DemoDate() {
    if (arguments.length === 0) return new RealDate(FIXED);
    var args = Array.prototype.slice.call(arguments);
    return new (Function.prototype.bind.apply(RealDate, [null].concat(args)))();
  }
  DemoDate.now = function () { return FIXED; };
  DemoDate.parse = RealDate.parse;
  DemoDate.UTC = RealDate.UTC;
  DemoDate.prototype = RealDate.prototype;
  window.Date = DemoDate;

  try {
    localStorage.setItem('office_token', 'demo');
    localStorage.setItem('office_role', 'admin');
    localStorage.setItem('office_user', 'أحمد السيد');
    localStorage.removeItem('office_server_url');
  } catch (e) {}

  var DATA = window.DEMO_DATA || {};
  var createdClients = [];
  var seq = 9000;

  function clone(v) { return v == null ? v : JSON.parse(JSON.stringify(v)); }
  function jsonResponse(data, status) {
    return new Response(JSON.stringify(data == null ? {} : data), {
      status: status || 200,
      headers: { 'Content-Type': 'application/json' }
    });
  }
  function clientsList() {
    var base = clone(DATA['/api/clients'] || []);
    return base.concat(clone(createdClients));
  }
  function journalRows() {
    var j = DATA['/api/journal'] || {};
    return clone(j.rows || j.entries || []);
  }
  function searchAll(q) {
    q = String(q || '').trim();
    if (!q) return { clients: [], entries: [], services: [] };
    var clients = clientsList().filter(function (c) {
      return !c.is_internal && ((c.name || '').indexOf(q) >= 0 || (c.code || '').toLowerCase() === q.toLowerCase());
    }).map(function (c) { return { id: c.id, name: c.name, code: c.code, balance: c.balance }; });
    var entries = journalRows().filter(function (e) {
      return (e.description || '').indexOf(q) >= 0 || (e.client_name || '').indexOf(q) >= 0;
    }).slice(0, 10).map(function (e) {
      return { id: e.id, description: e.description, client_name: e.client_name, date: e.date, amount: e.amount };
    });
    var services = clone(DATA['/api/services'] || []).filter(function (s) {
      return (s.name || '').indexOf(q) >= 0;
    }).map(function (s) { return { id: s.id, name: s.name, price: s.price }; });
    return { clients: clients, entries: entries, services: services };
  }
  function clientSearch(q) {
    q = String(q || '').trim();
    var rows = clientsList().filter(function (c) {
      if (c.is_internal) return false;
      if (!q) return true;
      if (/^[A-Za-z]+-\d+$/.test(q)) return (c.code || '').toLowerCase() === q.toLowerCase();
      return (c.name || '').indexOf(q) >= 0;
    });
    return rows;
  }

  function handleGet(path, params) {
    var full = params.toString() ? path + '?' + params.toString() : path;
    if (Object.prototype.hasOwnProperty.call(DATA, full)) {
      if (path === '/api/clients') return jsonResponse(clientsList());
      return jsonResponse(clone(DATA[full]));
    }
    if (path === '/api/clients') return jsonResponse(clientsList());
    if (path === '/api/journal') {
      var rows = journalRows();
      var from = params.get('from'), to = params.get('to'), status = params.get('status');
      if (from) rows = rows.filter(function (r) { return r.date >= from; });
      if (to) rows = rows.filter(function (r) { return r.date <= to; });
      if (status && status !== 'all') rows = rows.filter(function (r) { return (r.status || 'posted') === status; });
      var base = clone(DATA['/api/journal'] || {});
      base.rows = rows;
      if (base.entries) base.entries = rows;
      return jsonResponse(base);
    }
    if (path === '/api/dashboard') {
      var f = params.get('from') || '';
      var key = f.indexOf('2026-11') === 0 ? '/api/dashboard?from=2026-11-01&to=2026-11-30'
        : f.indexOf('2026-12-13') === 0 ? '/api/dashboard?from=2026-12-13&to=2026-12-13'
        : f.indexOf('2026-12') === 0 ? '/api/dashboard?from=2026-12-01&to=2026-12-31'
        : '/api/dashboard?from=2026-01-01&to=2026-12-13';
      return jsonResponse(clone(DATA[key] || DATA['/api/dashboard'] || {}));
    }
    var m;
    if ((m = path.match(/^\/api\/clients\/(\d+)\/statement$/))) {
      return jsonResponse(clone(DATA['/api/clients/' + m[1] + '/statement'] || {}));
    }
    if ((m = path.match(/^\/api\/clients\/(\d+)\/delete-preview$/))) {
      return jsonResponse(clone(DATA[path] || { entries: 0, balance: 0 }));
    }
    if ((m = path.match(/^\/api\/clients\/(\d+)$/))) {
      var created = createdClients.find(function (c) { return String(c.id) === m[1]; });
      if (created) {
        return jsonResponse(Object.assign(clone(created), {
          ledger: [], totals: { charged: 0, paid: 0, discounts: 0 }, balance: 0,
          aging: [0, 0, 0, 0], status: 'مسدد', canSeeCosts: true,
          office_expenses_total: 0, office_expenses: []
        }));
      }
      return jsonResponse(clone(DATA[path] || {}));
    }
    if ((m = path.match(/^\/api\/ledger\/(\d+)\/attachments$/))) return jsonResponse({ data: [] });
    if ((m = path.match(/^\/api\/ledger\/(\d+)$/))) return jsonResponse(clone(DATA[path] || {}));
    if ((m = path.match(/^\/api\/gl\/account\/(.+)$/))) {
      return jsonResponse(clone(DATA['/api/gl/account/' + m[1] + '?as_of=2026-12-13'] || {}));
    }
    if (path === '/api/gl/chart') return jsonResponse(clone(DATA['/api/gl/chart?as_of=2026-12-13'] || {}));
    if (path === '/api/gl/trial-balance') {
      var tf = params.get('from') || '';
      var tkey = tf.indexOf('2026-12') === 0 ? '/api/gl/trial-balance?from=2026-12-01&to=2026-12-31'
        : tf.indexOf('2026-11') === 0 ? '/api/gl/trial-balance?from=2026-11-01&to=2026-11-30'
        : params.get('as_of') ? '/api/gl/trial-balance?as_of=2026-12-13'
        : '/api/gl/trial-balance?from=2026-01-01&to=2026-12-13';
      return jsonResponse(clone(DATA[tkey] || {}));
    }
    if (path === '/api/gl/statements') {
      var sf = params.get('from') || '';
      var skey = sf.indexOf('2026-12') === 0 ? '/api/gl/statements?from=2026-12-01&to=2026-12-31&as_of=2026-12-13'
        : sf.indexOf('2026-11') === 0 ? '/api/gl/statements?from=2026-11-01&to=2026-11-30&as_of=2026-12-13'
        : '/api/gl/statements?from=2026-01-01&to=2026-12-13&as_of=2026-12-13';
      return jsonResponse(clone(DATA[skey] || {}));
    }
    if (path === '/api/search') return jsonResponse(searchAll(params.get('q')));
    if (path === '/api/clients/search') return jsonResponse(clientSearch(params.get('q')));
    if (path === '/api/services') return jsonResponse(clone(DATA['/api/services'] || []));
    if (path === '/api/chart-accounts/next-code') return jsonResponse({ code: 9999 });
    if (path === '/api/health') return jsonResponse({ ok: true, date: '2026-12-13', date_display: '13/12/2026' });
    if (Object.prototype.hasOwnProperty.call(DATA, path)) return jsonResponse(clone(DATA[path]));
    return jsonResponse({});
  }

  function handleWrite(method, path, body) {
    var b = {};
    try { b = body ? JSON.parse(body) : {}; } catch (e) { b = {}; }
    if (path === '/api/auth/login' || path === '/api/auth/setup-admin') {
      return jsonResponse({ ok: true, token: 'demo', user: { id: 1, username: 'أحمد السيد', role: 'admin' } });
    }
    if (path === '/api/journal/preview') {
      return jsonResponse({ error: 'preview' }, 400);
    }
    if (path === '/api/clients' && method === 'POST') {
      var id = ++seq;
      var c = {
        id: id, name: b.name || '', code: b.code || '', contact_person: b.contact_person || '',
        phone: b.phone || '', email: '', address: '', tax_number: '', commercial_register: '',
        opening_balance: 0, notes: '', terms_days: 30, activity: '', is_internal: 0,
        monthly_fee: 0, annual_fee: 0, balance: 0, total_charged: 0, total_paid: 0,
        total_discounts: 0, aging: [0, 0, 0, 0], status: 'مسدد', created_at: '2026-12-13'
      };
      createdClients.push(c);
      return jsonResponse(Object.assign({ ok: true }, clone(c)));
    }
    if (path === '/api/documents/issue') {
      return jsonResponse({ ok: true, number: (b.kind === 'receipt' ? 'REC-' : 'INV-') + (++seq) });
    }
    if (/^\/api\/clients\/\d+\/statements\/issue$/.test(path)) {
      return jsonResponse({ ok: true, number: 'STMT-' + (++seq) });
    }
    if (path === '/api/clients/import/preview') {
      return jsonResponse({ rows: [], total: 0, okCount: 0, errorCount: 0 });
    }
    if (path === '/api/clients/import/confirm') {
      return jsonResponse({ ok: true, imported: (b.rows || []).length, openingEntries: 0, skipped: 0 });
    }
    if (path === '/api/backup/now') return jsonResponse({ ok: true, name: 'office-backup-2026-12-13.db' });
    if (path === '/api/admin/reset-data') {
      return jsonResponse({ ok: true, deleted: { clients: 10, ledger: 235, services: 17 } });
    }
    if (path === '/api/journal' && method === 'POST') {
      return jsonResponse({ ok: true, id: ++seq, cheque_id: null, warning: null, item_saved: false });
    }
    return jsonResponse({ ok: true, id: ++seq });
  }

  var realFetch = window.fetch.bind(window);
  window.fetch = function (input, opts) {
    opts = opts || {};
    var url = typeof input === 'string' ? input : (input && input.url) || '';
    var apiAt = url.indexOf('/api/');
    if (apiAt < 0) return realFetch(input, opts);
    var rest = url.slice(apiAt);
    var qAt = rest.indexOf('?');
    var path = qAt >= 0 ? rest.slice(0, qAt) : rest;
    var params = new URLSearchParams(qAt >= 0 ? rest.slice(qAt + 1) : '');
    var method = String(opts.method || (input && input.method) || 'GET').toUpperCase();
    return new Promise(function (resolve) {
      setTimeout(function () {
        try {
          if (path === '/api/export/xlsx' || path === '/api/backup/download') {
            resolve(new Response('AF PILLARS', { status: 200, headers: { 'Content-Type': 'application/octet-stream' } }));
          } else if (method === 'GET') {
            resolve(handleGet(path, params));
          } else {
            resolve(handleWrite(method, path, opts.body));
          }
        } catch (e) {
          resolve(jsonResponse({}));
        }
      }, 30);
    });
  };

  function hideCardOf(id) {
    var el = document.getElementById(id);
    if (!el) return;
    var card = el.closest ? el.closest('.card') : null;
    if (card) card.style.display = 'none';
  }
  ['backup-now-btn', 'reset-data-btn', 'setup-reset-btn', 'server-form', 'password-form', 'export-btn']
    .forEach(hideCardOf);
})();

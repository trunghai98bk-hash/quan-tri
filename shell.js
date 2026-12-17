/* Đăng nhập Microsoft, tải trang từ SharePoint, nối hồ sơ với danh sách SharePoint. */
(() => {
  'use strict';
  const C = window.CONFIG || {};
  const GRAPH = C.graphUrl || 'https://graph.microsoft.com/v1.0';
  const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
  const SETUP_SCOPES = ['Sites.Manage.All'];
  const POLL_MS = 20000;
  const el = id => document.getElementById(id);
  let pca, account, siteId;

  function screen(title, msg, btn, onClick, detail) {
    el('title').textContent = title; el('msg').textContent = msg || '';
    el('detail').textContent = detail || '';
    const b = el('btn'); b.hidden = !btn; b.textContent = btn || ''; b.disabled = false;
    b.onclick = onClick ? () => { b.disabled = true; onClick(); } : null;
  }
  const err = (code, message, status) => Object.assign(new Error(message || code), { code, status });

  /* ---------- đăng nhập ---------- */
  async function token(scopes = SCOPES) {
    try { return (await pca.acquireTokenSilent({ scopes, account })).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({ scopes, account }); return new Promise(() => {}); }
      throw err('unavailable', e.message);
    }
  }
  async function graph(path, { method = 'GET', body, etag, scopes } = {}) {
    const url = path.startsWith('https://') || path.startsWith(GRAPH) ? path : GRAPH + path;
    if (!url.startsWith(GRAPH + '/')) throw err('unavailable', 'Địa chỉ không hợp lệ');
    for (let i = 0; ; i++) {
      const h = { Authorization: 'Bearer ' + await token(scopes) };
      if (body) h['Content-Type'] = 'application/json';
      if (etag) h['If-Match'] = etag;
      let r;
      try { r = await fetch(url, { method, headers: h, body: body ? JSON.stringify(body) : undefined, cache: 'no-store' }); }
      catch (e) { throw err('unavailable', 'Không kết nối được SharePoint'); }
      if ((r.status === 429 || r.status === 503) && i < 3) { await new Promise(s => setTimeout(s, 1000 * Math.min(30, +r.headers.get('Retry-After') || 2 ** (i + 1)))); continue; }
      if (r.status === 204) return null;
      const j = await r.json().catch(() => null);
      if (r.ok) return j;
      const m = (j && j.error && j.error.message) || ('HTTP ' + r.status);
      throw err({ 401: 'unavailable', 403: 'forbidden', 404: 'not_found', 409: 'conflict', 412: 'conflict' }[r.status] || 'unavailable', m, r.status);
    }
  }

  /* ---------- danh sách hồ sơ ---------- */
  const listPath = () => `/sites/${siteId}/lists/${encodeURIComponent(C.listName)}`;
  const COLS = [['MaHS'], ['LuuDo'], ['DuAn'], ['GiaTri'], ['BoPhan'], ['HanBuoc'], ['TrangThai'], ['DuLieu', true]];
  async function createList() {
    screen('Đang tạo danh sách…', 'Việc này chỉ làm một lần.');
    sessionStorage.setItem('setup', '1');
    try {
      await graph(`/sites/${siteId}/lists`, { method: 'POST', scopes: SETUP_SCOPES, body: {
        displayName: C.listName, list: { template: 'genericList' },
        columns: COLS.map(([name, long]) => ({ name, text: long ? { allowMultipleLines: true, appendChangesToExistingText: false, linesForEditing: 6, textType: 'plain' } : {} })) } });
      sessionStorage.removeItem('setup'); await openApp();
    } catch (e) { sessionStorage.removeItem('setup'); fail(e, 'Chưa tạo được danh sách'); }
  }

  const items = new Map();                       // mã hồ sơ -> { itemId, etag, data }
  const subs = new Set(); let lastJson = null, busy = 0;
  function parse(it) {
    try { const data = JSON.parse(it.fields.DuLieu); return { id: String(it.fields.MaHS || ''), itemId: it.id, etag: it.eTag || it['@odata.etag'], data }; }
    catch (e) { return null; }
  }
  function notify(force) {
    const docs = [...items].sort((a, b) => a[0] < b[0] ? -1 : 1);
    const j = JSON.stringify(docs.map(([id, x]) => [id, x.data]));
    if (!force && j === lastJson) return;
    lastJson = j;
    const snap = { docs: docs.map(([id, x]) => ({ id, data: () => x.data })), metadata: { fromCache: false } };
    subs.forEach(s => s.next(snap));
  }
  async function loadAll() {
    const got = new Map();
    let url = `${listPath()}/items?$expand=fields($select=MaHS,DuLieu)&$top=200`;
    while (url) { const r = await graph(url); r.value.forEach(i => { const p = parse(i); if (p && p.id) got.set(p.id, p); }); url = r['@odata.nextLink']; }
    return got;
  }
  const typing = () => { const a = document.activeElement; return !!a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && !!a.closest('#detail-wrap'); };
  async function refresh(force) {
    if (busy || (!force && (typing() || document.hidden))) return;
    const got = await loadAll();
    if (busy || (!force && typing())) return;    // có thao tác xen vào: bỏ lượt này
    items.clear(); got.forEach((v, k) => items.set(k, v)); notify(force);
  }
  function fieldsOf(id, d) {
    const f = { Title: String(d.title || id).slice(0, 255), MaHS: id, LuuDo: '', DuAn: String(d.proj || '').slice(0, 255), GiaTri: String(d.val || '').slice(0, 255),
      BoPhan: '', HanBuoc: '', TrangThai: { open: 'Đang xử lý', done: 'Hoàn thành', stopped: 'Đã dừng' }[d.status] || '', DuLieu: JSON.stringify(d) };
    try { Object.assign(f, window.tomTatHoSo(d)); } catch (e) { /* cột tóm tắt chỉ để xem trong SharePoint */ }
    return f;
  }
  const mapWrite = e => e.code === 'forbidden' ? err('invalid_argument', e.message) : e;
  const db = {
    collection: () => ({
      onSnapshot(next, error) { const s = { next, error }; subs.add(s); refresh(true).catch(e => error && error(e)); return () => subs.delete(s); },
      doc: id => ({
        async set(data) {
          const cur = items.get(id); busy++;
          try {
            const fields = fieldsOf(id, data); let itemId;
            if (cur) { await graph(`${listPath()}/items/${cur.itemId}/fields`, { method: 'PATCH', etag: cur.etag, body: fields }); itemId = cur.itemId; }
            else itemId = (await graph(`${listPath()}/items`, { method: 'POST', body: { fields } })).id;
            const p = parse(await graph(`${listPath()}/items/${itemId}?$expand=fields($select=MaHS,DuLieu)`));
            if (p) items.set(id, p);
          } catch (e) { setTimeout(() => refresh(true).catch(() => {}), 0); throw mapWrite(e); }
          finally { busy--; }
          notify();
        },
        async delete() {
          const cur = items.get(id); if (!cur) return; busy++;
          try { await graph(`${listPath()}/items/${cur.itemId}`, { method: 'DELETE', etag: cur.etag }); items.delete(id); }
          catch (e) { if (e.code !== 'not_found') { setTimeout(() => refresh(true).catch(() => {}), 0); throw mapWrite(e); } items.delete(id); }
          finally { busy--; }
          notify();
        }
      })
    })
  };
  const user = {
    id: async () => account.name || account.username,
    can: async () => null,                       // SharePoint quyết định khi ghi
    profiles: async ids => Object.fromEntries(ids.map(i => [i, { name: i }]))
  };

  /* ---------- mở trang ---------- */
  async function openApp() {
    screen('Đang mở trang…', 'Đang tải từ SharePoint.');
    try { await graph(listPath() + '?$select=id'); }
    catch (e) {
      if (e.code !== 'not_found') throw e;
      screen('Chưa có danh sách hồ sơ', `Site chưa có danh sách "${C.listName}". Người quản trị site bấm nút dưới đây để tạo, chỉ làm một lần.`, 'Tạo danh sách', createList); return;
    }
    let file;
    try { file = await graph(`/sites/${siteId}/drive/root:/${C.appPath.split('/').map(encodeURIComponent).join('/')}`); }
    catch (e) { if (e.code === 'not_found') { screen('Chưa có file trang', `Hãy tải app.html lên thư viện Documents của site, đúng vị trí: ${C.appPath}`, 'Thử lại', start); return; } throw e; }
    const r = await fetch(file['@microsoft.graph.downloadUrl'], { cache: 'no-store' });
    if (!r.ok) throw err('unavailable', 'Không tải được app.html');
    const doc = new DOMParser().parseFromString(await r.text(), 'text/html');

    window.claude = { use: async n => ({ db, user }[n] || null) };
    el('shell-css').remove();
    document.title = doc.title;
    doc.querySelectorAll('head link[rel], head style').forEach(n => document.head.append(document.importNode(n, true)));
    const scripts = [...doc.querySelectorAll('script')].map(s => { s.remove(); return s.textContent; });
    document.body.replaceChildren(...[...doc.body.childNodes].map(n => document.importNode(n, true)));
    const top = document.querySelector('header.top');
    if (top) {
      const p = document.createElement('p'); p.className = 'src';
      const b = document.createElement('button'); b.type = 'button'; b.className = 'btn sm'; b.textContent = 'Đăng xuất'; b.onclick = () => pca.logoutRedirect({ account });
      p.append('Đang đăng nhập: ' + (account.name || account.username) + '  ', b); top.append(p);
    }
    scripts.forEach(t => { const s = document.createElement('script'); s.textContent = t; document.body.append(s); });
    let misses = 0;
    const tick = () => refresh().then(() => { if (misses > 2) notify(true); misses = 0; }, () => { if (++misses === 3 && window.setSync) window.setSync('slow'); });
    setInterval(tick, POLL_MS);
    document.addEventListener('visibilitychange', () => { if (!document.hidden) tick(); });
  }
  function fail(e, title) {
    const m = { forbidden: 'Tài khoản của bạn chưa có quyền vào site SharePoint này, hoặc ứng dụng chưa được quản trị viên chấp thuận.', not_found: 'Không tìm thấy site SharePoint. Kiểm tra siteUrl trong config.js.' }[e.code] || 'Có lỗi khi kết nối. Hãy thử lại; nếu vẫn lỗi, gửi dòng chữ nhỏ bên dưới cho người quản trị.';
    screen(title || 'Chưa mở được trang', m, 'Thử lại', start, e.message);
  }
  async function start() {
    try {
      if (!C.tenantId || /^DIEN/.test(C.tenantId) || /^DIEN/.test(C.clientId)) { screen('Chưa cấu hình', 'Hãy điền tenantId, clientId và siteUrl trong file config.js.'); return; }
      if (!pca) {
        pca = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/' + C.tenantId, redirectUri: location.origin + location.pathname, postLogoutRedirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
        await pca.initialize();
        const res = await pca.handleRedirectPromise();
        account = (res && res.account) || pca.getAllAccounts()[0] || null;
      }
      if (!account) { screen('Đăng nhập', 'Dùng tài khoản Office 365 của công ty để mở trang.', 'Đăng nhập bằng Microsoft', () => pca.loginRedirect({ scopes: SCOPES }).catch(e => fail(e, 'Chưa đăng nhập được'))); return; }
      const u = new URL(C.siteUrl);
      siteId = (await graph(`/sites/${u.hostname}:${u.pathname.replace(/\/+$/, '')}?$select=id`)).id;
      if (sessionStorage.getItem('setup')) { await createList(); return; }
      await openApp();
    } catch (e) { fail(e); }
  }
  start();
})();

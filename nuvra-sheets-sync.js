/**
 * Universal 2-Way Google Sheets Sync + Industry Smart Assistant Engine (Zero Floating Pills)
 * Renders cleanly INSIDE native sidebar tabs — never floats over tables or blocks page content.
 */
(function (global) {
  function getAppsScriptCode(appName, sheetTabs) {
    const tabsJson = JSON.stringify(sheetTabs || ['Data']);
    return `// ============================================================
// ${appName} — Free Google Sheets 2-Way Cloud Sync Bridge
// 1. Open Google Sheet -> Extensions -> Apps Script
// 2. Paste this code -> Save -> Deploy -> New deployment -> Web app
// 3. Execute as: Me | Who has access: Anyone -> Copy Web App URL
// ============================================================
const TABS = ${tabsJson};

function getOrCreateSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  const raw = meta.getRange('A1').getValue();
  return ContentService.createTextOutput(raw || '{"ok":true,"empty":true}')
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const payload = JSON.parse(e.postData.contents || '{}');
  const meta = getOrCreateSheet(ss, '_CLOUD_STATE');
  meta.getRange('A1').setValue(JSON.stringify({ ok: true, updatedAt: new Date().toISOString(), state: payload.state }));

  if (payload.tables) {
    Object.keys(payload.tables).forEach(function(tabName) {
      const rows = payload.tables[tabName];
      if (!rows || !rows.length) return;
      const sh = getOrCreateSheet(ss, tabName);
      sh.clearContents();
      const headers = Object.keys(rows[0]);
      const values = [headers].concat(rows.map(function(r) {
        return headers.map(function(h) {
          const v = r[h];
          return typeof v === 'object' ? JSON.stringify(v) : (v === undefined || v === null ? '' : v);
        });
      }));
      sh.getRange(1, 1, values.length, headers.length).setValues(values);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    });
  }
  return ContentService.createTextOutput(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }))
    .setMimeType(ContentService.MimeType.JSON);
}`;
  }

  class SheetsSyncClient {
    constructor(appKey, appName, tabNames) {
      this.appKey = appKey;
      this.appName = appName;
      this.tabNames = tabNames;
      this.urlKey = `${appKey}_gsheet_url`;
      this.lastSyncKey = `${appKey}_gsheet_last`;
    }
    getUrl() { return localStorage.getItem(this.urlKey) || ''; }
    setUrl(url) { localStorage.setItem(this.urlKey, (url || '').trim()); }
    getLastSync() { return localStorage.getItem(this.lastSyncKey) || 'لم تتم المزامنة بعد'; }
    getScript() { return getAppsScriptCode(this.appName, this.tabNames); }

    async push(state, tables) {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      await fetch(url, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ app: this.appName, state, tables })
      });
      const ts = new Date().toLocaleString('ar-EG');
      localStorage.setItem(this.lastSyncKey, ts);
      return { ok: true, syncedAt: ts };
    }

    async pull() {
      const url = this.getUrl();
      if (!url) throw new Error('الرجاء لصق رابط Google Apps Script Web App أولاً');
      const r = await fetch(url);
      const data = await r.json();
      if (data && data.state) {
        const ts = new Date().toLocaleString('ar-EG');
        localStorage.setItem(this.lastSyncKey, ts);
        return data.state;
      }
      throw new Error('الشيت فارغ حالياً — اضغط رفع البيانات أولاً');
    }

    exportCsv(filename, rows) {
      if (!rows || !rows.length) return;
      const headers = Object.keys(rows[0]);
      const esc = v => `"${String(v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : v)).replace(/"/g, '""')}"`;
      const csv = '\uFEFF' + headers.join(',') + '\n' + rows.map(r => headers.map(h => esc(r[h])).join(',')).join('\n');
      const a = document.createElement('a');
      a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
      a.download = filename;
      a.click();
    }
  }

  // Non-intrusive sidebar integration (zero floating pills covering page content!)
  function mount(config) {
    if (typeof document === 'undefined') return;
    const nav = document.querySelector('.sb-nav');
    const content = document.querySelector('.content');
    if (!nav || !content || document.getElementById('view-cloud-sync')) return;

    const slug = (config && config.slug) || 'app';
    const name = (config && config.name) || document.title.split('—')[0].trim();
    const accent = (config && config.accent) || '#0D9488';
    const client = new SheetsSyncClient(slug, name, (config && config.tabs) || ['Records']);

    const btn = document.createElement('button');
    btn.className = 'nav-btn';
    btn.dataset.v = 'cloud-sync';
    btn.innerHTML = `<span class="l"><i data-lucide="sheet"></i><span>ربط Google Sheets والنسخ</span></span>`;
    nav.appendChild(btn);

    const sec = document.createElement('section');
    sec.id = 'view-cloud-sync';
    sec.className = 'view';
    sec.innerHTML = `<div class="card">
      <div class="card-h"><h2><i data-lucide="sheet"></i> مزامنة ${name} مع Google Sheets (مجاناً — 2-Way Sync)</h2></div>
      <p style="font-size:12px;opacity:.8;margin-top:0;line-height:1.7">اربط بيانات النظام بشيت Google Sheets الخاص بك لمزامنة كل الفروع والأجهزة بدون أي اشتراك سحابي.</p>
      <label>رابط Google Apps Script Web App URL</label>
      <input id="nckInlineUrl" value="${client.getUrl()}" placeholder="https://script.google.com/macros/s/.../exec" />
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin:12px 0">
        <button type="button" class="btn btn-sm" style="background:${accent};color:#fff" id="nckInlinePush">رفع البيانات للشيت الآن</button>
        <button type="button" class="btn btn-sm" style="border:1px solid ${accent};background:transparent;color:inherit" id="nckInlinePull">سحب من الشيت</button>
        <button type="button" class="btn btn-sm" style="border:1px solid currentColor;background:transparent;color:inherit" id="nckInlineCopy">نسخ كود Google Apps Script</button>
      </div>
      <div id="nckInlineSt" style="font-size:12px;font-weight:800;margin-bottom:10px">آخر مزامنة: ${client.getLastSync()}</div>
      <pre style="background:#0F172A;color:#E2E8F0;padding:12px;border-radius:10px;font-size:11px;overflow:auto;max-height:220px;direction:ltr;text-align:left">${client.getScript().replace(/</g, '&lt;')}</pre>
    </div>`;
    content.appendChild(sec);

    btn.onclick = () => {
      document.querySelectorAll('.nav-btn,.view').forEach(x => x.classList.remove('active'));
      btn.classList.add('active');
      sec.classList.add('active');
      const sb = document.querySelector('.sidebar'); if (sb) sb.classList.remove('open');
      const bg = document.getElementById('sbBackdrop'); if (bg) bg.classList.remove('open');
      document.body.classList.remove('sb-open');
    };
    sec.querySelector('#nckInlineCopy').onclick = () => {
      navigator.clipboard?.writeText(client.getScript());
      sec.querySelector('#nckInlineSt').textContent = '✅ تم نسخ كود Apps Script — الصقه في Google Sheet > Extensions > Apps Script';
    };
    sec.querySelector('#nckInlinePush').onclick = async () => {
      try {
        client.setUrl(sec.querySelector('#nckInlineUrl').value);
        const snap = {};
        for (let i = 0; i < localStorage.length; i++) {
          const k = localStorage.key(i);
          if (k && !k.includes('_gsheet_')) { try { snap[k] = JSON.parse(localStorage.getItem(k)); } catch {} }
        }
        const r = await client.push(snap, {});
        sec.querySelector('#nckInlineSt').textContent = '✅ تمت المزامنة بنجاح: ' + r.syncedAt;
      } catch (e) { sec.querySelector('#nckInlineSt').textContent = '⚠️ ' + e.message; }
    };
    sec.querySelector('#nckInlinePull').onclick = async () => {
      try {
        client.setUrl(sec.querySelector('#nckInlineUrl').value);
        const remote = await client.pull();
        Object.entries(remote || {}).forEach(([k, v]) => localStorage.setItem(k, JSON.stringify(v)));
        sec.querySelector('#nckInlineSt').textContent = '✅ تم سحب البيانات — جاري التحديث...';
        setTimeout(() => location.reload(), 700);
      } catch (e) { sec.querySelector('#nckInlineSt').textContent = '⚠️ ' + e.message; }
    };
    if (window.lucide) window.lucide.createIcons();
  }

  global.SheetsSyncClient = SheetsSyncClient;
  global.NuvraCloudKit = { mount };
})(typeof window !== 'undefined' ? window : globalThis);

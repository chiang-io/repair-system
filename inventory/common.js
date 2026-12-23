'use strict';
// 庫存查詢共用：讀報表（PDF／Excel）與資料檔加密。上傳頁（upload.html）與查詢頁（index.html）都會用到。
const PDFJS = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js';
const PDFJS_WORKER = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
const XLSX_URL = 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js';
const DATA_FILE = 'inventory-data.json';   // 放在 inventory/ 資料夾，手機從這裡同步
// 只保留這幾個倉；報表裡的其他倉自動略過（要加新的倉，使用者會另外交代）
const KEEP_WH = ['01', '02', '03', '04', '06'];

function loadScript(src) {
  return new Promise((ok, fail) => {
    if (document.querySelector(`script[src="${src}"]`)) return ok();
    const s = document.createElement('script'); s.src = src; s.onload = ok;
    s.onerror = () => fail(new Error('載入失敗：' + src)); document.head.appendChild(s);
  });
}
/* ---------- 解析：PDF（存貨異動統計表-分倉） ---------- */
// 一頁的文字依 y 座標分行，每行依 x 排序。
// 每行第一段是產品編號；右邊的數字依位置分成「結存數量」與「單重」；其餘是品名規格。
function parseReportPages(pages) {
  const rows = [], whNames = {}; let wh = null, date = null, cols = null, skipped = 0;
  for (const items of pages) {
    const lines = [];
    for (const it of items) {
      if (!it.str.trim()) continue;
      let L = lines.find(l => Math.abs(l.y - it.y) <= 2);
      if (!L) { L = { y: it.y, items: [] }; lines.push(L); }
      L.items.push(it);
    }
    lines.sort((a, b) => b.y - a.y); lines.forEach(l => l.items.sort((a, b) => a.x - b.x));
    let inBody = false;
    for (const l of lines) {
      const text = l.items.map(i => i.str).join(' ').replace(/\s+/g, ' ');
      let m;
      if ((m = text.match(/列印日期\s*[:：]\s*(\d{4})\/(\d{1,2})\/(\d{1,2})/)))
        date = `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
      if ((m = text.match(/倉庫名稱\s*[:：]\s*(.+?)\s*[(（]\s*([0-9A-Za-z]+)\s*[)）]/))) {
        wh = m[2]; whNames[wh] = m[1].trim(); continue;
      }
      if (/產品編號/.test(text) && /品名/.test(text)) {
        const f = re => l.items.find(i => re.test(i.str));
        const q = f(/結存|數量/), w = f(/單重/);
        cols = { qtyX: q ? q.x : 430, wtX: w ? w.x : 510 }; inBody = true; continue;
      }
      if (!inBody || !cols || /合\s*計|總\s*計/.test(text)) continue;
      const first = l.items[0];
      if (!/^[A-Za-z0-9]/.test(first.str.trim())) { skipped++; continue; }
      let qty = null, wt = null, name = '', prevEnd = null;
      for (const it of l.items.slice(1)) {
        const s = it.str.trim(), right = it.x + it.w;
        if (/^-?[\d,]+(\.\d+)?$/.test(s) && right > cols.qtyX) {
          const v = parseFloat(s.replace(/,/g, ''));
          if (right > cols.wtX) wt = v; else qty = v;
        } else {
          // 兩段字之間有明顯空隙才補空白（pdf.js 會把中英文切成好幾段）
          name += (prevEnd != null && it.x - prevEnd > 3 ? ' ' : '') + s;
          prevEnd = right;
        }
      }
      if (qty === null) { skipped++; continue; }
      rows.push([wh || '?', first.str.trim(), name.replace(/\s+/g, ' ').trim(), qty, wt]);
    }
  }
  return { rows, whNames, date, skipped };
}
async function readPdf(buf) {
  await loadScript(PDFJS);
  pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
  const doc = await pdfjsLib.getDocument({ data: buf }).promise;
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const tc = await (await doc.getPage(p)).getTextContent();
    pages.push(tc.items.map(i => ({ str: i.str, x: i.transform[4], y: i.transform[5], w: i.width })));
  }
  return parseReportPages(pages);
}

/* ---------- 解析：Excel／CSV ---------- */
// 找標題列（有「編號」和「品名」的那一列）決定欄位；
// 支援報表式（「倉庫名稱:新品倉 (02)」分段）與表格式（有「倉別」欄）。
function parseSheetRows(allRows) {
  const rows = [], whNames = {}; let wh = null, date = null, col = null, skipped = 0;
  const find = (cells, re) => cells.findIndex(c => re.test(String(c).replace(/\s+/g, '')));
  for (const raw of allRows) {
    const cells = raw.map(c => c == null ? '' : String(c).trim());
    const text = cells.join(' ');
    if (!text.trim()) continue;
    let m;
    if ((m = text.match(/列印日期\s*[:：]?\s*(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})/)))
      date = `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
    if ((m = text.match(/倉庫名稱\s*[:：]?\s*(.+?)\s*[(（]\s*([0-9A-Za-z]+)\s*[)）]/))) {
      wh = m[2]; whNames[wh] = m[1].trim(); continue;
    }
    // ERP 匯出的 Excel：「倉庫名稱:」和「新品倉(02)」在不同格（甚至不同列）
    const whCell = cells.map(c => c.match(/^(\S{1,12}?倉)\s*[(（]\s*([0-9A-Za-z]+)\s*[)）]$/)).find(Boolean);
    if (whCell) { wh = whCell[2]; whNames[wh] = whCell[1]; continue; }
    const iCode = find(cells, /^(產品編號|產品代號|料號|品號|編號)$/), iName = find(cells, /品名/);
    if (iCode >= 0 && iName >= 0) {
      col = {
        code: iCode, name: iName,
        spec: find(cells, /^規格$/),
        qty: find(cells, /結存|庫存數|現有|數量/),
        wt: find(cells, /單重/),
        wh: find(cells, /^(倉別|倉庫|倉庫代號|倉庫名稱)$/),
      };
      continue;
    }
    if (!col || /合\s*計|總\s*計/.test(text)) continue;
    const code = cells[col.code];
    if (!code) continue;                                   // 頁首、空白列
    if (!/^[A-Za-z0-9]/.test(code)) { skipped++; continue; }
    const num = v => { const n = parseFloat(String(v).replace(/,/g, '')); return isNaN(n) ? null : n; };
    const qty = col.qty >= 0 ? num(cells[col.qty]) : null;
    if (qty === null) { skipped++; continue; }
    let w = wh;
    if (col.wh >= 0 && cells[col.wh]) {
      const v = cells[col.wh], mm = v.match(/\d+/);
      w = mm ? mm[0].padStart(2, '0') : v;
      const nm = v.replace(/[(（]?\s*\d+\s*[)）]?/, '').trim();
      if (nm && !whNames[w]) whNames[w] = nm;
    }
    // 規格（熱浸、鍍鋅…）有時在沒有標題的欄位：品名和數量之間有字的格子都接起來
    const specs = col.spec >= 0 ? [cells[col.spec]]
      : cells.slice(col.name + 1, col.qty >= 0 ? col.qty : undefined).filter(c => c && c !== cells[col.code]);
    const name = [cells[col.name], ...specs].filter(Boolean).join(' ');
    rows.push([w || '?', code, name, qty, col.wt >= 0 ? num(cells[col.wt]) : null]);
  }
  return { rows, whNames, date, skipped };
}
async function readSheet(buf) {
  await loadScript(XLSX_URL);
  const wb = XLSX.read(buf, { type: 'array' });
  let all = [];
  for (const n of wb.SheetNames) all = all.concat(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' }));
  return parseSheetRows(all);
}

/* ---------- 讀檔：自動判斷 PDF 或 Excel ---------- */
async function readReportFile(f) {
  const buf = new Uint8Array(await f.arrayBuffer());
  const isPdf = /\.pdf$/i.test(f.name) || f.type === 'application/pdf';
  const r = isPdf ? await readPdf(buf) : await readSheet(buf);
  const d = new Date(f.lastModified || Date.now());
  const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  const ignored = {};
  const rows = r.rows.filter(x => KEEP_WH.includes(x[0]) || (ignored[x[0]] = (ignored[x[0]] || 0) + 1, false));
  const wh = {}; KEEP_WH.forEach(w => { if (r.whNames[w]) wh[w] = r.whNames[w]; });
  const ignoredList = Object.keys(ignored).sort().map(w => ({ wh: w, name: r.whNames[w] || '', n: ignored[w] }));
  return { date: r.date || iso, dateSource: r.date ? '列印日期' : '檔案日期', file: f.name, wh, rows, skipped: r.skipped, ignored: ignoredList };
}

/* ---------- 加密：倉庫是公開的，資料檔一定要加密 ---------- */
// PBKDF2（SHA-256）把密碼變成金鑰，再用 AES-GCM 加密。檔案裡只有日期和筆數是明碼。
const toB64 = buf => { const a = new Uint8Array(buf); let s = ''; for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); };
const fromB64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
async function deriveKey(pass, salt, iter) {
  const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(pass), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({ name: 'PBKDF2', salt, iterations: iter, hash: 'SHA-256' }, base,
    { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
}
async function encryptData(obj, pass) {
  const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12)), iter = 200000;
  const key = await deriveKey(pass, salt, iter);
  const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, new TextEncoder().encode(JSON.stringify(obj)));
  return { format: 'inventory-data', v: 1, kdf: 'PBKDF2-SHA256', iter, cipher: 'AES-256-GCM',
    salt: toB64(salt), iv: toB64(iv), date: obj.date, count: obj.rows.length, uploadedAt: obj.uploadedAt, data: toB64(ct) };
}
async function decryptData(file, pass) {
  if (!file || file.format !== 'inventory-data') throw new Error('資料檔格式不對');
  const key = await deriveKey(pass, fromB64(file.salt), file.iter);
  let pt;
  try { pt = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: fromB64(file.iv) }, key, fromB64(file.data)); }
  catch (e) { const err = new Error('密碼不對'); err.badPassword = true; throw err; }
  return JSON.parse(new TextDecoder().decode(pt));
}

/* ---------- 資料檔放在哪 ---------- */
// 先找 Google 試算表（電腦上傳頁按「上傳」存的），沒有才用 GitHub 上的 inventory-data.json（舊方法）。
// 回傳 { file, from }；兩邊都沒有 → file 為 null；完全連不上 → 丟出錯誤。
async function fetchDataFile() {
  let apiOk = false;
  if (typeof REPORT_API !== 'undefined' && REPORT_API) {
    try {
      const r = await fetch(REPORT_API, { method: 'POST', body: JSON.stringify({ action: 'dataGet' }) });
      const j = await r.json();
      apiOk = true;
      if (j.ok && j.file) return { file: j.file, from: 'google' };
    } catch (e) { /* 連不上 Google，改試 GitHub */ }
  }
  try {
    const r = await fetch(`${DATA_FILE}?t=${Date.now()}`, { cache: 'no-store' });
    if (r.ok) return { file: await r.json(), from: 'github' };
    if (r.status === 404) return { file: null };
    throw new Error(r.status);
  } catch (e) {
    if (apiOk) return { file: null };
    throw e;
  }
}
// 電腦上傳頁按「上傳」：存到 Google 試算表（要公司密碼）
async function putDataFile(file, pass) {
  const r = await fetch(REPORT_API, { method: 'POST', body: JSON.stringify({ action: 'dataPut', pass, file }) });
  const j = await r.json();
  if (!j.ok) {
    const e = new Error(j.error === 'badpass' ? '密碼和 Google 試算表裡的不一樣，沒有上傳' : j.error === 'nopass' ? 'Google 試算表「設定」工作表的 B1 還沒填公司密碼，沒有上傳' : (j.error || '上傳失敗'));
    e.code = j.error; throw e;
  }
  if (!j.saved) throw new Error('Google 那邊沒有存起來，請再試一次');
  return j;
}

/* ---------- 受訂未出（客戶受訂未出表）---------- */
// 報表沒有產品編號、也沒有倉別，所以用「品名」去對庫存的品名規格。
// 客戶名稱只存在 Google 試算表「表_受訂」（用公司密碼存取），不會放進 GitHub。
function parseOrderPdf(pages) {
  const orders = []; let cur = null, started = false, printDate = '';
  for (const items of pages) {
    const rows = [];
    items.filter(i => i.str.trim()).sort((a, b) => b.y - a.y || a.x - b.x)
      .forEach(i => { const r = rows.find(r => Math.abs(r.y - i.y) <= 3); if (r) r.items.push(i); else rows.push({ y: i.y, items: [i] }); });
    rows.sort((a, b) => b.y - a.y);
    for (const r of rows) {
      const its = r.items.sort((a, b) => a.x - b.x), txt = its.map(i => i.str.trim()).join(' ');
      const pd = txt.match(/列印日期\s*:?\s*(\d{4})\/(\d{1,2})\/(\d{1,2})/);
      if (pd) printDate = `${pd[1]}-${pd[2].padStart(2, '0')}-${pd[3].padStart(2, '0')}`;
      if (/出貨日/.test(txt) && /品名/.test(txt)) { started = true; continue; }
      if (!started) continue;
      let date = null, no = '', cust = '', name = [], qty = null, rem = '', prevEnd = null;
      for (const i of its) {
        const s = i.str.trim();
        if (i.x < 60 && /^\d{4}\/\d{1,2}\/\d{1,2}$/.test(s)) { const [y, m, d] = s.split('/'); date = `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`; }
        else if (i.x >= 60 && i.x < 140) no += s;
        else if (i.x >= 140 && i.x < 215) cust += s;
        else if (i.x >= 215 && i.x < 420) { name.push((prevEnd != null && i.x - prevEnd > 2 ? ' ' : '') + s); prevEnd = i.x + i.w; }
        else if (i.x >= 420 && i.x < 480 && /^-?[\d,]+(\.\d+)?$/.test(s)) qty = +s.replace(/,/g, '');
        else if (i.x >= 590) rem += s;
      }
      // 同一張訂單裡不同出貨日的品項：那一行沒有單號、客戶，沿用上一行的客戶
      if (date) { const same = !no && !cust.trim() && cur; cur = { date, cust: same ? cur.cust : cust.trim(), type: same ? cur.type : '', lines: [] }; orders.push(cur); }
      if (!cur) continue;
      if (rem && !cur.type) cur.type = /租/.test(rem) ? '租賃' : /買賣/.test(rem) ? '買賣' : '';
      const nm = name.join('').replace(/\s+/g, ' ').trim();
      if (nm && qty != null) cur.lines.push({ name: nm, qty });
    }
  }
  return { orders, date: printDate };
}
async function readOrderPdf(buf) {
  await loadScript(PDFJS);
  pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;
  const doc = await pdfjsLib.getDocument({ data: buf }).promise;
  const pages = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const tc = await (await doc.getPage(p)).getTextContent();
    pages.push(tc.items.map(i => ({ str: i.str, x: i.transform[4], y: i.transform[5], w: i.width })));
  }
  return parseOrderPdf(pages);
}
// Excel 版：欄位用標題那一列「出貨日、訂單單號、客戶、品名、數量、備註」的位置來找。
// ERP 匯出的 Excel 換頁後，品名和數量常常不在同一列（數量晚一兩列），所以先記住品名，等下一個數量再配對；
// 同一列有出貨日的，先開新的出貨日再配數量（跟 PDF 一樣，數量算在新的那天）。
function parseOrderRows(rows) {
  const orders = []; let cur = null, col = null, printDate = '', pend = null;
  const txt = v => String(v ?? '').trim();
  for (const r of rows) {
    const cells = r.map(txt);
    const li = cells.findIndex(c => /列印日期/.test(c));
    if (li >= 0) { const d = cells.slice(li).join(' ').match(/(\d{4})\/(\d{1,2})\/(\d{1,2})/); if (d) printDate = `${d[1]}-${d[2].padStart(2, '0')}-${d[3].padStart(2, '0')}`; }
    const f = re => cells.findIndex(c => re.test(c.replace(/\s+/g, '')));
    if (f(/^出貨日/) >= 0 && f(/^品名/) >= 0) {   // 標題列（每頁都有一次）
      if (!col) col = { date: f(/^出貨日/), no: f(/單號/), cust: f(/^客戶/), name: f(/^品名/), qty: f(/^數量/), rem: f(/^備註/) };
      continue;
    }
    if (!col) continue;
    const at = k => col[k] >= 0 ? cells[col[k]] || '' : '';
    const ds = at('date'), no = at('no'), cust = at('cust'), nm = at('name').replace(/\s+/g, ' ').trim(), qs = at('qty').replace(/,/g, ''), rem = at('rem');
    if (/^\d{4}\/\d{1,2}\/\d{1,2}$/.test(ds)) {
      const [y, m, d] = ds.split('/'), date = `${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`;
      const same = !no && !cust && cur;   // 同一張訂單不同出貨日：沿用上一行的客戶
      cur = { date, cust: same ? cur.cust : cust, type: same ? cur.type : '', lines: [] }; orders.push(cur);
    }
    if (!cur) continue;
    if (rem && !cur.type) cur.type = /租/.test(rem) ? '租賃' : /買賣/.test(rem) ? '買賣' : '';
    if (nm) pend = nm;
    if (/^-?\d+(\.\d+)?$/.test(qs)) { if (pend) cur.lines.push({ name: pend, qty: +qs }); pend = null; }   // 沒有品名的數量（ERP 漏印）就不算
  }
  return { orders: orders.filter(o => o.lines.length), date: printDate };
}
async function readOrderXls(buf) {
  await loadScript(XLSX_URL);
  const wb = XLSX.read(buf, { type: 'array' });
  let all = [];
  for (const n of wb.SheetNames) all = all.concat(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' }));
  return parseOrderRows(all);
}
// 品名 → 可能的產品編號（完全一樣優先；否則一邊是另一邊的開頭，例如庫存多了「熱浸」）
const normName = s => String(s).normalize('NFKC').replace(/\s+/g, '').toLowerCase();
function matchOrderNames(names, rows) {
  const byName = new Map();
  rows.forEach(r => { const k = normName(r[2]); if (!byName.has(k)) byName.set(k, new Set()); byName.get(k).add(r[1]); });
  const out = new Map();
  names.forEach(n => {
    const k = normName(n);
    if (byName.has(k)) { out.set(n, [...byName.get(k)]); return; }
    const c = new Set();
    if (k.length >= 6) for (const [kk, codes] of byName) if (kk.length >= 6 && (kk.startsWith(k) || k.startsWith(kk))) codes.forEach(x => c.add(x));
    out.set(n, [...c]);
  });
  return out;
}
// 存到試算表時切成小段（每格最多 200 字）
const ORDER_CELLS = 26, ORDER_CHUNK = 190;
function packOrders(rep) {
  const s = JSON.stringify({ d: rep.date, o: rep.orders.map(o => [o.date, o.cust, o.type, o.lines.map(l => [l.name, l.qty])]) });
  const parts = [];
  for (let i = 0; i < s.length;) {
    let j = Math.min(i + ORDER_CHUNK, s.length);
    if (j < s.length && /[\uD800-\uDBFF]/.test(s[j - 1])) j--;   // 不要把一個字切成兩半
    parts.push(s.slice(i, j)); i = j;
  }
  const rows = [];
  for (let i = 0; i < parts.length; i += ORDER_CELLS) rows.push(parts.slice(i, i + ORDER_CELLS));
  return rows;
}
// 從「表_受訂」的列組回來：用最新、而且每一段都在的那一批
function unpackOrders(rows) {
  const by = {};
  rows.forEach(r => { const b = String(r['批'] || ''); if (b) (by[b] = by[b] || []).push(r); });
  const ok = Object.keys(by).filter(b => by[b].length === Number(by[b][0]['共'])).sort();
  if (!ok.length) return null;
  const list = by[ok[ok.length - 1]].sort((a, b) => Number(a['序']) - Number(b['序']));
  try {
    const j = JSON.parse(list.map(r => Array.from({ length: ORDER_CELLS }, (_, i) => r['c' + i] == null ? '' : String(r['c' + i])).join('')).join(''));
    return { date: j.d, batch: ok[ok.length - 1], orders: j.o.map(([date, cust, type, lines]) => ({ date, cust, type, lines: lines.map(([name, qty]) => ({ name, qty })) })) };
  } catch (e) { return null; }
}

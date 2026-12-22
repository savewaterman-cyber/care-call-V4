/* 核心邏輯：讀取/更新歷史總表(xlsx)、解析今日名單、產生當天紀錄表(docx)、整理報讀文字
   所有處理都在手機本機完成，不會連線上傳任何資料。 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('jszip'), require('@xmldom/xmldom'));
  } else {
    root.CareCore = factory(root.JSZip, null);
  }
})(typeof self !== 'undefined' ? self : this, function (JSZip, xmldom) {
  'use strict';

  const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const parseXml = (s) => new (xmldom ? xmldom.DOMParser : DOMParser)().parseFromString(s, 'application/xml');
  const serializeXml = (d) => new (xmldom ? xmldom.XMLSerializer : XMLSerializer)().serializeToString(d);

  /* ---------- 欄位字母 ---------- */
  function colToIdx(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }
  function idxToCol(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function splitRef(ref) {
    const m = /^([A-Z]+)(\d+)$/.exec(ref);
    return { col: colToIdx(m[1]), row: parseInt(m[2], 10) };
  }

  /* ---------- 讀取 xlsx ---------- */
  function kids(el, name) {
    const out = [];
    for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && n.nodeName === name) out.push(n);
    return out;
  }
  function textOfT(el) {
    // 取出 <si> 或 <is> 內所有 <t> 文字（略過注音 rPh）
    let s = '';
    const ts = el.getElementsByTagName('t');
    for (let i = 0; i < ts.length; i++) {
      const p = ts[i].parentNode;
      if (p && p.nodeName === 'rPh') continue;
      s += ts[i].textContent;
    }
    return s;
  }

  async function loadWorkbookXml(buf) {
    const zip = await JSZip.loadAsync(buf);
    const wbFile = zip.file('xl/workbook.xml');
    if (!wbFile) throw new Error('這個檔案看起來不是 Excel 檔（.xlsx）');
    const wb = parseXml(await wbFile.async('string'));
    const sheets = wb.getElementsByTagName('sheet');
    let sheetPath = 'xl/worksheets/sheet1.xml';
    if (sheets.length) {
      const rid = sheets[0].getAttribute('r:id');
      const relsFile = zip.file('xl/_rels/workbook.xml.rels');
      if (relsFile && rid) {
        const rels = parseXml(await relsFile.async('string')).getElementsByTagName('Relationship');
        for (let i = 0; i < rels.length; i++) {
          if (rels[i].getAttribute('Id') === rid) {
            const t = rels[i].getAttribute('Target');
            sheetPath = t.charAt(0) === '/' ? t.slice(1) : 'xl/' + t;
          }
        }
      }
    }
    const sst = [];
    const sstFile = zip.file('xl/sharedStrings.xml');
    if (sstFile) {
      const d = parseXml(await sstFile.async('string'));
      const sis = d.getElementsByTagName('si');
      for (let i = 0; i < sis.length; i++) sst.push(textOfT(sis[i]));
    }
    const sf = zip.file(sheetPath);
    if (!sf) throw new Error('找不到工作表');
    const doc = parseXml(await sf.async('string'));
    return { zip, sheetPath, doc, sst };
  }

  function cellText(c, sst) {
    if (!c) return '';
    const t = c.getAttribute('t');
    if (t === 'inlineStr') {
      const is = c.getElementsByTagName('is')[0];
      return is ? textOfT(is) : '';
    }
    const v = c.getElementsByTagName('v')[0];
    if (!v) return '';
    if (t === 's') return sst[parseInt(v.textContent, 10)] || '';
    return v.textContent;
  }

  /* 把工作表整理成 Map(row -> Map(col -> element)) */
  function indexSheet(doc) {
    const sheetData = doc.getElementsByTagName('sheetData')[0];
    const rows = new Map();
    for (const r of kids(sheetData, 'row')) {
      const rn = parseInt(r.getAttribute('r'), 10);
      const m = new Map();
      for (const c of kids(r, 'c')) m.set(splitRef(c.getAttribute('r')).col, c);
      rows.set(rn, { el: r, cells: m });
    }
    return { sheetData, rows };
  }

  const DATE_RE = /^(?:(\d{2,3})\.)?(\d{1,2})\.(\d{1,2})(?:[ \u3000]+([\s\S]*))?$/;

  async function readHistory(buf) {
    const wbx = await loadWorkbookXml(buf);
    const { doc, sst } = wbx;
    const idx = indexSheet(doc);
    const txt = (r, c) => {
      const row = idx.rows.get(r);
      return row ? cellText(row.cells.get(c), sst).trim() : '';
    };
    // 找「序號」表頭列
    let headerRow = 0;
    const rowNums = [...idx.rows.keys()].sort((a, b) => a - b);
    for (const r of rowNums) { if (txt(r, 1) === '序號') { headerRow = r; break; } }
    if (!headerRow) throw new Error('找不到「序號」表頭，這份檔案可能不是歷史總表');
    const firstLine = (t) => String(t || '').split('\n')[0].trim();
    const isLabel = (t) => /^(?:\d{2,3}\.)?\d{1,2}\.\d{1,2}$/.test(t) || /^預留/.test(t);
    const labelCount = (r) => {
      const row = idx.rows.get(r); let n = 0;
      if (row) for (const c of row.cells.keys()) if (c > 4 && isLabel(firstLine(txt(r, c)))) n++;
      return n;
    };
    const anyContent = (r) => {
      const row = idx.rows.get(r);
      if (row) for (const c of row.cells.keys()) if (c > 4 && txt(r, c)) return true;
      return false;
    };
    let dateRow;
    const c0 = labelCount(headerRow), c1 = labelCount(headerRow + 1);
    if (c0 || c1) dateRow = c1 > c0 ? headerRow + 1 : headerRow;
    else dateRow = anyContent(headerRow + 1) ? headerRow + 1 : headerRow;
    // 日期下方若還有一列（不是個案資料列），就是「本次電話聯繫重點」列
    let focusRow = 0;
    if (dateRow === headerRow) {
      const a = txt(headerRow + 1, 1);
      if (idx.rows.has(headerRow + 1) && !/^\d+$/.test(a)) focusRow = headerRow + 1;
    }
    const topRow = Math.max(dateRow, focusRow);
    let lastCol = 4, lastUsed = 4;
    for (const [rn, row] of idx.rows) {
      if (rn < dateRow) continue;
      for (const c of row.cells.keys()) {
        if (c > lastCol) lastCol = c;
        if (c > lastUsed && ((rn === dateRow && txt(rn, c)) || (rn > topRow && txt(rn, c)))) lastUsed = c;
      }
    }

    const cases = new Map();
    let lastDataRow = topRow;
    for (const r of rowNums) {
      if (r <= topRow) continue;
      const a = txt(r, 1);
      if (!/^\d+$/.test(a)) continue;
      const id = parseInt(a, 10);
      const rec = [];
      for (let c = 5; c <= lastCol; c++) {
        const t = txt(r, c);
        if (t) rec.push({ col: c, header: firstLine(txt(dateRow, c)), text: t });
      }
      cases.set(id, { id, row: r, name: txt(r, 2), phone: txt(r, 3), relation: txt(r, 4), records: rec });
      lastDataRow = r;
    }
    return Object.assign(wbx, { idx, headerRow, dateRow, focusRow, topRow, lastCol, lastUsed, lastDataRow, cases });
  }

  /* ---------- 寫入 xlsx（保留原本格式，只動需要的儲存格） ---------- */
  function newEl(doc, name) { return doc.createElementNS(NS_MAIN, name); }

  function ensureRow(P, rn) {
    let row = P.idx.rows.get(rn);
    if (row) return row;
    const el = newEl(P.doc, 'row');
    el.setAttribute('r', String(rn));
    // 依列號順序插入
    let before = null;
    for (const r of kids(P.idx.sheetData, 'row')) {
      if (parseInt(r.getAttribute('r'), 10) > rn) { before = r; break; }
    }
    P.idx.sheetData.insertBefore(el, before);
    row = { el, cells: new Map() };
    P.idx.rows.set(rn, row);
    return row;
  }

  function leftStyle(row, col) {
    for (let c = col - 1; c >= 1; c--) {
      const e = row.cells.get(c);
      if (e && e.getAttribute('s')) return e.getAttribute('s');
    }
    return null;
  }

  function setCell(P, rn, col, value, opts) {
    opts = opts || {};
    const row = ensureRow(P, rn);
    let c = row.cells.get(col);
    if (!c) {
      c = newEl(P.doc, 'c');
      c.setAttribute('r', idxToCol(col) + rn);
      const s = opts.style || leftStyle(row, col);
      if (s) c.setAttribute('s', s);
      let before = null;
      for (const [cc, el] of [...row.cells.entries()].sort((a, b) => a[0] - b[0])) {
        if (cc > col) { before = el; break; }
      }
      row.el.insertBefore(c, before);
      row.cells.set(col, c);
    }
    while (c.firstChild) c.removeChild(c.firstChild);
    if (typeof value === 'number') {
      c.setAttribute('t', 'n');
      const v = newEl(P.doc, 'v'); v.appendChild(P.doc.createTextNode(String(value)));
      c.appendChild(v);
    } else {
      c.setAttribute('t', 'inlineStr');
      const is = newEl(P.doc, 'is'); const t = newEl(P.doc, 't');
      t.setAttribute('xml:space', 'preserve');
      t.appendChild(P.doc.createTextNode(value));
      is.appendChild(t); c.appendChild(is);
    }
    return c;
  }

  function ensureColWidth(P, col, width) {
    const cols = P.doc.getElementsByTagName('cols')[0];
    if (!cols) return;
    const list = kids(cols, 'col');
    for (const e of list) {
      const mn = +e.getAttribute('min'), mx = +e.getAttribute('max');
      if (col < mn || col > mx) continue;
      if (parseFloat(e.getAttribute('width') || '0') >= 20 && e.getAttribute('hidden') !== '1') return;
      // 把包含這一欄的範圍拆成 前 / 這一欄 / 後 三段
      const mk = (a, b) => { const c = e.cloneNode(true); c.setAttribute('min', String(a)); c.setAttribute('max', String(b)); return c; };
      if (col > mn) cols.insertBefore(mk(mn, col - 1), e);
      const mid = mk(col, col); mid.setAttribute('width', String(width)); mid.setAttribute('customWidth', '1'); mid.removeAttribute('hidden');
      cols.insertBefore(mid, e);
      if (col < mx) cols.insertBefore(mk(col + 1, mx), e);
      cols.removeChild(e);
      return;
    }
    const e = newEl(P.doc, 'col');
    e.setAttribute('min', String(col)); e.setAttribute('max', String(col));
    e.setAttribute('width', String(width)); e.setAttribute('customWidth', '1');
    let before = null;
    for (const x of list) if (+x.getAttribute('min') > col) { before = x; break; }
    cols.insertBefore(e, before);
  }

  function extendMerge(P, targetCol) {
    const mcs = P.doc.getElementsByTagName('mergeCell');
    for (let i = 0; i < mcs.length; i++) {
      const ref = mcs[i].getAttribute('ref');
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ref);
      if (!m) continue;
      const c1 = colToIdx(m[1]), r1 = +m[2], c2 = colToIdx(m[3]), r2 = +m[4];
      const isBanner = r1 === r2 && ((r1 === P.headerRow && c1 === 5) || (r1 < P.headerRow && c1 === 1));
      if (isBanner && c2 === targetCol - 1) {
        mcs[i].setAttribute('ref', m[1] + m[2] + ':' + idxToCol(targetCol) + m[4]);
        const row = ensureRow(P, r1);
        if (!row.cells.has(targetCol)) {
          setCell(P, r1, targetCol, '');
          const el = row.cells.get(targetCol);
          while (el.firstChild) el.removeChild(el.firstChild);
          el.removeAttribute('t');
        }
      }
    }
  }

  const firstLineOf = (t) => String(t || '').split('\n')[0].trim();
  /* 找出要寫入的欄：同日期欄 > 第一個「預留」欄 > 最後一個有內容的欄的右邊 */
  function pickTargetCol(P, label) {
    const hr = P.idx.rows.get(P.dateRow) || { cells: new Map() };
    const head = (c) => firstLineOf(cellText(hr.cells.get(c), P.sst));
    for (let c = 5; c <= P.lastCol; c++) if (head(c) === label) return c;
    for (let c = 5; c <= P.lastCol; c++) if (/^預留/.test(head(c))) return c;
    return P.lastUsed + 1;
  }

  /* 複製一個儲存格樣式並加上「自動換行」，回傳新的樣式編號 */
  function wrapStyle(P, sIdx) {
    const f = P.zip.file('xl/styles.xml');
    if (!f || !P.stylesXml) return sIdx;
    const doc = P.stylesXml;
    const xfs = doc.getElementsByTagName('cellXfs')[0];
    const list = kids(xfs, 'xf');
    const base = list[+sIdx || 0];
    if (!base) return sIdx;
    const al = base.getElementsByTagName('alignment')[0];
    if (al && al.getAttribute('wrapText') === '1') return sIdx;
    const nx = base.cloneNode(true);
    let a = nx.getElementsByTagName('alignment')[0];
    if (!a) { a = doc.createElementNS(doc.documentElement.namespaceURI, 'alignment'); nx.appendChild(a); }
    a.setAttribute('wrapText', '1');
    nx.setAttribute('applyAlignment', '1');
    xfs.appendChild(nx);
    xfs.setAttribute('count', String(list.length + 1));
    P.stylesDirty = true;
    return String(list.length);
  }

  /* records: [{id, name?, phone?, relation?, text}]；回傳 {bytes, col, label} */
  async function writeRecords(P, label, records, opts) {
    const focus = ((opts && opts.focus) || '').trim();
    const col = pickTargetCol(P, label);
    ensureColWidth(P, col, 30);
    const hRow = ensureRow(P, P.dateRow);
    if (P.focusRow) {
      if (firstLineOf(cellText(hRow.cells.get(col), P.sst)) !== label) setCell(P, P.dateRow, col, label);
      if (focus) { ensureRow(P, P.focusRow); setCell(P, P.focusRow, col, focus); }
    } else if (focus || firstLineOf(cellText(hRow.cells.get(col), P.sst)) !== label) {
      // 舊版表格日期下方沒有「重點」列：把重點寫在日期儲存格的第二行
      const old = hRow.cells.get(col);
      const sty = (old && old.getAttribute('s')) || leftStyle(hRow, col);
      if (focus && !P.stylesXml) { const sf = P.zip.file('xl/styles.xml'); if (sf) P.stylesXml = parseXml(await sf.async('string')); }
      const c = setCell(P, P.dateRow, col, focus ? label + '\n' + focus : label, sty ? { style: sty } : {});
      if (focus && sty != null) c.setAttribute('s', wrapStyle(P, sty));
      if (focus && hRow.el.getAttribute('ht')) hRow.el.setAttribute('ht', String(Math.max(+hRow.el.getAttribute('ht'), 22 + 18 * focus.split('\n').length)));
    }
    if (col > P.lastCol) { P.lastCol = col; }
    extendMerge(P, col);
    for (const r of records) {
      let c = P.cases.get(r.id);
      if (!c) {
        // 新個案：接在最後一列後面，樣式沿用上一列
        const rn = P.lastDataRow + 1;
        const prev = P.idx.rows.get(P.lastDataRow);
        for (let cc = 1; cc <= P.lastCol; cc++) {
          const pe = prev && prev.cells.get(cc);
          const s = pe && pe.getAttribute('s');
          setCell(P, rn, cc, '', s ? { style: s } : {});
        }
        setCell(P, rn, 1, r.id);
        setCell(P, rn, 2, r.name || '');
        setCell(P, rn, 3, r.phone || '');
        setCell(P, rn, 4, r.relation || '');
        c = { id: r.id, row: rn, name: r.name || '', phone: '', relation: '', records: [] };
        P.cases.set(r.id, c);
        P.lastDataRow = rn;
      }
      setCell(P, c.row, col, r.text);
    }
    // 範圍
    let maxR = 1, maxC = 1;
    for (const [rn, row] of P.idx.rows) { maxR = Math.max(maxR, rn); for (const cc of row.cells.keys()) maxC = Math.max(maxC, cc); }
    const dim = P.doc.getElementsByTagName('dimension')[0];
    if (dim) dim.setAttribute('ref', 'A1:' + idxToCol(maxC) + maxR);
    const af = P.doc.getElementsByTagName('autoFilter')[0];
    if (af) {
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(af.getAttribute('ref') || '');
      if (m) {
        const endC = idxToCol(Math.max(colToIdx(m[3]), col)), endR = Math.max(+m[4], P.lastDataRow);
        af.setAttribute('ref', m[1] + m[2] + ':' + endC + endR);
        const wf = P.zip.file('xl/workbook.xml');
        if (wf) {
          let wx = await wf.async('string');
          wx = wx.replace(/(<definedName[^>]*name="_xlnm\._FilterDatabase"[^>]*>)([^<]*)(<\/definedName>)/, (all, a, ref, z) =>
            a + ref.replace(/\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)/, (x, c1, r1, c2, r2) => '$' + c1 + '$' + r1 + ':$' + idxToCol(Math.max(colToIdx(c2), col)) + '$' + Math.max(+r2, P.lastDataRow)) + z);
          P.zip.file('xl/workbook.xml', wx);
        }
      }
    }
    if (P.stylesDirty) P.zip.file('xl/styles.xml', serializeXml(P.stylesXml));
    P.zip.file(P.sheetPath, serializeXml(P.doc));
    const bytes = await P.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return { bytes, col, label };
  }

  /* ---------- 整理口述文字 ---------- */
  function formatSummary(raw) {
    if (!raw) return '';
    let s = String(raw).replace(/\r/g, '');
    const parts = [];
    for (const line of s.split('\n')) {
      // 先拿掉既有的 1. 2. 編號
      const l = line.replace(/^\s*[（(]?\d{1,2}[.、．)）]\s*/, '');
      // 再依句號、驚嘆號、問號、分號切開
      for (const seg of l.split(/[。！？!?；;]+/)) {
        const t = seg.replace(/^[\s,，、]+|[\s,，、]+$/g, '');
        if (t) parts.push(t);
      }
    }
    if (parts.length === 0) return '';
    if (parts.length === 1) return parts[0];
    return parts.map((p, i) => (i + 1) + '.' + p).join('\n');
  }

  /* ---------- 報讀文字 ---------- */
  const SENSITIVE = /自殺|想死|輕生|臨終|離世|過世|病危|末期|癌末|往生|憂鬱|不想活/;

  function parseRecordText(rec) {
    let text = rec.text.replace(/\r/g, '');
    const lines = text.split('\n');
    let month = null, day = null, rest = lines.slice();
    const m = DATE_RE.exec(lines[0].trim());
    if (m) {
      month = +m[2]; day = +m[3];
      rest = lines.slice(1);
      if (m[4]) rest.unshift(m[4]);
    } else {
      const h = DATE_RE.exec((rec.header || '').trim());
      if (h) { month = +h[2]; day = +h[3]; }
    }
    rest = rest.map((x) => x.trim()).filter(Boolean);
    return { month, day, lines: rest };
  }

  function recordSpeech(rec) {
    const p = parseRecordText(rec);
    const when = p.month ? p.month + '月' + p.day + '日' : '日期不明';
    if (!p.lines.length) return when + '，沒有記錄內容。';
    const body = p.lines.map((l) => l.replace(/^(\d{1,2})[.、．]\s*/, (_, n) => '第' + n + '點，').replace(/[。.．，,、\s]+$/, '')).join('。');
    return when + '，' + body + '。';
  }

  function isSensitive(c) {
    return c.records.some((r) => SENSITIVE.test(r.text));
  }

  /* 依日期由新到舊排序 */
  function sortedRecords(c) {
    const arr = c.records.map((r) => {
      const p = parseRecordText(r);
      return { r, key: p.month ? p.month * 100 + p.day : r.col };
    });
    arr.sort((a, b) => b.key - a.key);
    return arr.map((x) => x.r);
  }

  function buildSpeech(c) {
    const recs = sortedRecords(c);
    const parts = [];
    parts.push('編號' + c.id + '，' + (c.name || '姓名未登錄') + (c.relation ? '，關係' + c.relation : '') + '。');
    if (isSensitive(c)) parts.push('提醒：這位個案過去的紀錄有比較沉重的內容，請溫和關心。');
    if (!recs.length) {
      parts.push('過去沒有電話關懷紀錄，這是第一次聯絡。');
    } else {
      parts.push('過去共有' + recs.length + '筆紀錄，由新到舊。');
      recs.forEach((r, i) => parts.push('第' + (i + 1) + '筆，' + recordSpeech(r)));
      parts.push('報讀完畢。');
    }
    return parts;
  }


  /* ---------- 報讀「本次通話紀錄」（讓使用者儲存前確認口述內容） ---------- */
  function timeSpeech(t) {
    const m = /^(\d{1,2}):(\d{2})/.exec(t || '');
    if (!m) return '未填寫';
    const hh = +m[1], mm = +m[2];
    const ap = hh < 12 ? '上午' : '下午';
    const h12 = hh % 12 === 0 ? 12 : hh % 12;
    return ap + h12 + '點' + (mm === 0 ? '整' : mm + '分');
  }
  function callSpeech(r, name, id) {
    const parts = ['編號' + (id || r.id) + '，' + (name || '姓名未填') + '，本次通話紀錄。'];
    parts.push('通話時間：' + timeSpeech(r.time) + '。');
    parts.push(r.connected === true ? '電話已接通。' : r.connected === false ? '電話未接。' : '還沒有選擇是否接通。');
    const sel = PURPOSES.filter((_, i) => r.purposes && r.purposes[i]);
    if (r.other && r.other.trim()) sel.push('其他：' + r.other.trim());
    parts.push(sel.length ? '聯繫目的：' + sel.join('、') + '。' : '沒有勾選聯繫目的。');
    const sum = formatSummary(r.summary || '');
    if (sum) {
      const lines = sum.split('\n').map((l) => l.replace(/^(\d{1,2})\.(?=\S)/, (_, n) => '第' + n + '點，').replace(/[。.．，,、\s]+$/, ''));
      parts.push('服務摘要：' + lines.join('。') + '。');
    } else parts.push('服務摘要還沒有內容。');
    if (r.note && r.note.trim()) parts.push('備註：' + r.note.trim().replace(/\n+/g, '。') + '。');
    parts.push('報讀完畢。');
    return parts;
  }

  /* ---------- 解析今日名單（xlsx / csv / txt / docx） ---------- */
  function extractFromRows(rows) {
    const out = [];
    const seen = new Set();
    for (const cells of rows) {
      const cs = cells.map((x) => String(x == null ? '' : x).trim()).filter(Boolean);
      if (!cs.length) continue;
      let id = null, name = '';
      for (const c of cs) {
        if (id == null && /^\d{1,3}$/.test(c)) { id = parseInt(c, 10); continue; }
        if (!name && /^[\u3400-\u9fff·．.]{2,6}$/.test(c) && !/^(序號|編號|姓名|電話|關係|備註)$/.test(c)) name = c;
      }
      if (id == null) {
        // 例如「12 王小明」或「12.王小明」放在同一格
        const m = /^(\d{1,3})[\s.、．:：-]*([\u3400-\u9fff]{2,6})/.exec(cs[0]);
        if (m) { id = +m[1]; name = m[2]; }
      }
      if (id != null && !seen.has(id)) { seen.add(id); out.push({ id, name }); }
    }
    return out;
  }

  async function parseList(file, buf) {
    const nm = (file.name || '').toLowerCase();
    if (/\.xlsx?$/.test(nm)) {
      const zip = await JSZip.loadAsync(buf);
      const wbx = await loadWorkbookXml(buf);
      void zip;
      const idx = indexSheet(wbx.doc);
      const rows = [];
      for (const rn of [...idx.rows.keys()].sort((a, b) => a - b)) {
        const row = idx.rows.get(rn);
        rows.push([...row.cells.entries()].sort((a, b) => a[0] - b[0]).map(([, c]) => cellText(c, wbx.sst)));
      }
      return extractFromRows(rows);
    }
    if (/\.docx$/.test(nm)) {
      const zip = await JSZip.loadAsync(buf);
      const f = zip.file('word/document.xml');
      if (!f) throw new Error('無法讀取這個 Word 檔');
      const d = parseXml(await f.async('string'));
      const rows = [];
      const trs = d.getElementsByTagName('w:tr');
      for (let i = 0; i < trs.length; i++) {
        const tcs = trs[i].getElementsByTagName('w:tc');
        const row = [];
        for (let j = 0; j < tcs.length; j++) {
          const ts = tcs[j].getElementsByTagName('w:t');
          let s = ''; for (let k = 0; k < ts.length; k++) s += ts[k].textContent;
          row.push(s);
        }
        rows.push(row);
      }
      if (!rows.length) {
        const ps = d.getElementsByTagName('w:p');
        for (let i = 0; i < ps.length; i++) {
          const ts = ps[i].getElementsByTagName('w:t');
          let s = ''; for (let k = 0; k < ts.length; k++) s += ts[k].textContent;
          rows.push([s]);
        }
      }
      return extractFromRows(rows);
    }
    if (/\.(csv|txt|tsv)$/.test(nm) || !nm.includes('.')) {
      const text = new TextDecoder('utf-8').decode(new Uint8Array(buf));
      return extractFromRows(text.split(/\r?\n/).map((l) => l.split(/[,\t]/)));
    }
    throw new Error('目前只能讀 Excel（.xlsx）、Word（.docx）、CSV 或文字檔。也可以改用「手動輸入編號」。');
  }

  /* ---------- 產生當天合併的紀錄表 docx ---------- */
  const PURPOSES = ['關心照顧者身心狀況', '情緒支持與陪伴', '邀請參加據點活動', '提供據點服務資訊', '了解照顧需求', '提醒或確認服務事項', '資源需求確認'];

  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const FONT = '<w:rFonts w:ascii="標楷體" w:eastAsia="標楷體" w:hAnsi="標楷體" w:cs="新細明體"/>';
  const SYM = '<w:rFonts w:ascii="新細明體" w:eastAsia="新細明體" w:hAnsi="新細明體" w:cs="新細明體" w:hint="eastAsia"/>';

  function run(text, o) {
    o = o || {};
    return '<w:r><w:rPr>' + (o.sym ? SYM : FONT) + (o.b ? '<w:b/><w:bCs/>' : '') + '<w:color w:val="000000"/><w:sz w:val="' + (o.sz || 22) + '"/><w:szCs w:val="' + (o.sz || 22) + '"/></w:rPr><w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
  }
  function para(runs, o) {
    o = o || {};
    return '<w:p><w:pPr><w:widowControl/>' + (o.jc ? '<w:jc w:val="' + o.jc + '"/>' : '') + '</w:pPr>' + (runs || '') + '</w:p>';
  }
  const B = (v) => '<w:' + v + ' w:val="single" w:sz="4" w:space="0" w:color="auto"/>';
  const NB = (v) => '<w:' + v + ' w:val="nil"/>';
  function cell(w, content, o) {
    o = o || {};
    const bd = o.border ? '<w:tcBorders>' + B('top') + B('left') + B('bottom') + B('right') + '</w:tcBorders>'
      : '<w:tcBorders>' + NB('top') + NB('left') + NB('bottom') + NB('right') + '</w:tcBorders>';
    return '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (o.span ? '<w:gridSpan w:val="' + o.span + '"/>' : '') + bd + '<w:vAlign w:val="' + (o.valign || 'center') + '"/></w:tcPr>' + (content || para('')) + '</w:tc>';
  }
  function row(h, cells) {
    return '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="' + h + '" w:hRule="atLeast"/></w:trPr>' + cells + '</w:tr>';
  }
  const W = [1130, 900, 1180, 2780, 1701, 1450, 1349];
  const TOTAL = 10490;
  const BOX = (on) => (on ? '■' : '□');

  function caseTable(r, dateMinguo, volunteer) {
    const title = (t, h) => row(h, cell(TOTAL, para(run(t, { b: true, sz: 24 }), { jc: 'center' }), { span: 7 }));
    let x = '<w:tbl><w:tblPr><w:tblW w:w="' + TOTAL + '" w:type="dxa"/><w:tblInd w:w="28" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' + W.map((w) => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>';
    x += title('社團中華民國紅心字會', 500) + title('臺北市文山區家庭照顧者支持共融據點', 500) + title('電話訪視/關懷紀錄表', 500);
    x += row(560,
      cell(W[0] + W[1], para(run('序號：' + r.id, { b: true })) + para(run('個案姓名：' + (r.name || ''), { b: true })), { span: 2 }) +
      cell(W[2] + W[3] + W[4] + W[5] + W[6], para(''), { span: 5 }));
    const head = ['日期', '時間', '是否接通', '本次電話聯繫目的', '服務摘要', '備註', '服務志工'];
    x += row(680, head.map((h, i) => cell(W[i], para(run(h), { jc: 'center' }), { border: true })).join(''));
    const lines = (t) => String(t || '').split('\n').filter((s) => s !== '');
    const multi = (t) => (lines(t).length ? lines(t).map((l) => para(run(l))).join('') : para(''));
    const conn = para(run(BOX(r.connected), { sym: true }) + run('接通')) + para(run(BOX(!r.connected), { sym: true }) + run('未接'));
    const purp = PURPOSES.map((p, i) => para(run(BOX(r.purposes && r.purposes[i]), { sym: true }) + run(' ' + p))).join('') +
      para(run(BOX(!!(r.other && r.other.trim())), { sym: true }) + run(' 其他：' + (r.other && r.other.trim() ? r.other.trim() : '____________')));
    x += row(3006,
      cell(W[0], para(run(dateMinguo), { jc: 'center' }), { border: true }) +
      cell(W[1], para(run(r.time || ''), { jc: 'center' }), { border: true }) +
      cell(W[2], conn, { border: true }) +
      cell(W[3], purp, { border: true }) +
      cell(W[4], multi(r.summary), { border: true, valign: 'top' }) +
      cell(W[5], multi(r.note), { border: true, valign: 'top' }) +
      cell(W[6], para(run(volunteer || ''), { jc: 'center' }), { border: true }));
    return x + '</w:tbl>';
  }

  async function buildDocx(records, dateMinguo, volunteer) {
    let body = '';
    records.forEach((r, i) => {
      body += caseTable(r, dateMinguo, volunteer);
      if (i % 2 === 1 && i !== records.length - 1) body += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      else body += para('', {});
    });
    const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>';
    const styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="標楷體" w:eastAsia="標楷體" w:hAnsi="標楷體" w:cs="新細明體"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-TW"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>';
    const z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('word/document.xml', doc);
    z.file('word/styles.xml', styles);
    return z.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  /* ---------- 日期工具 ---------- */
  const pad = (n) => String(n).padStart(2, '0');
  function dateInfo(d) { // d: Date
    const y = d.getFullYear() - 1911, m = pad(d.getMonth() + 1), dd = pad(d.getDate());
    return { minguo: y + '.' + m + '.' + dd, short: m + '.' + dd, file: y + '_' + m + '_' + dd };
  }

  /* 歷史總表要寫入的文字 */
  function historyText(label, r) {
    let body;
    if (!r.connected) body = r.summary && r.summary.trim() && r.summary.trim() !== '未接' ? '未接\n' + r.summary.trim() : '未接';
    else body = r.summary ? r.summary.trim() : '';
    if (r.note && r.note.trim()) body += (body ? '\n' : '') + '備註：' + r.note.trim().replace(/\n+/g, '；');
    return label + (body ? '\n' + body : '');
  }

  return { callSpeech, timeSpeech, readHistory, writeRecords, formatSummary, buildSpeech, recordSpeech, isSensitive, sortedRecords, parseList, buildDocx, dateInfo, historyText, PURPOSES, parseRecordText, colToIdx, idxToCol };
});

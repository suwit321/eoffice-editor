// ตรวจรับงานอัปเกรด Phase 1–3 (เสถียรภาพ / บันทึกอัตโนมัติ / ความถูกต้องของการคัดลอก-วาง / UI)
// ทดสอบทั้งแบบ static (Node) และในเบราว์เซอร์จริง (Edge Headless) กับ dist/eoffice-editor-single.html
import { test, describe, before, after } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { spawn } from 'node:child_process';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import http from 'node:http';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, '..');
const read = f => readFileSync(join(root, f), 'utf8');

const edgePath = [
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
].find(p => existsSync(p));

// ---------------------------------------------------------------------------
// ส่วนที่ 1: ตรวจโค้ดและไฟล์ build (Node)
// ---------------------------------------------------------------------------
describe('Audit Upgrades — static checks (build, CSP, source)', () => {
  test('dist มีไฟล์ครบ และ dist/index.html มี CSP ที่แฮชตรงกับสคริปต์ inline ทั้ง 5 ก้อน', () => {
    for (const f of ['dist/index.html', 'dist/eoffice-editor-single.html', 'dist/_headers', 'dist/robots.txt']) {
      assert.ok(existsSync(join(root, f)), `${f} ต้องมีอยู่`);
    }
    const html = read('dist/index.html');
    const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)];
    assert.equal(scripts.length, 5, 'ต้องมีสคริปต์ inline 5 ก้อน');
    const cspMeta = /<meta http-equiv="Content-Security-Policy" content="([^"]+)"/.exec(html);
    assert.ok(cspMeta, 'ต้องมี meta CSP');
    for (const m of scripts) {
      const h = `'sha256-${createHash('sha256').update(m[1], 'utf8').digest('base64')}'`;
      assert.ok(cspMeta[1].includes(h), `CSP ต้องมีแฮช ${h}`);
    }
    const headers = read('dist/_headers');
    for (const m of scripts) {
      const h = `'sha256-${createHash('sha256').update(m[1], 'utf8').digest('base64')}'`;
      assert.ok(headers.includes(h), `_headers CSP ต้องมีแฮช ${h}`);
    }
    assert.ok(read('dist/robots.txt').includes('Disallow: /'));
  });

  test('ไม่มี inline onclick= ใน eoffice-tools.js และ dist/index.html (ผ่าน CSP)', () => {
    assert.equal((read('eoffice-tools.js').match(/onclick\s*=/gi) || []).length, 0, 'eoffice-tools.js ต้องไม่มี onclick=');
    assert.equal((read('dist/index.html').match(/\sonclick\s*=\s*["']/gi) || []).length, 0, 'dist/index.html ต้องไม่มี onclick="..."');
    assert.ok(read('eoffice-tools.js').includes("e.target.closest('a')"), 'cloudDocList ต้องปล่อยลิงก์ Drive ผ่านโดยไม่โหลดเอกสาร');
  });

  test('ซอร์สเอดิเตอร์แก้บั๊ก Phase 1 แล้ว (lsAiOut, textWidth 16, applyZoom, focus-visible, 8 chips)', () => {
    const ed = read('eoffice-editor.html');
    assert.ok(!ed.includes('lsAiOut'), 'ต้องไม่อ้างถึง #lsAiOut ที่ถูกลบไปแล้ว');
    assert.ok(!/saved\.textWidth\s*===\s*16\b/.test(ed), 'ต้องไม่บังคับ textWidth 16 กลับเป็น 16.25');
    assert.ok(/function applyZoom\(\)/.test(ed), 'ต้องมี applyZoom() แยกจาก setupZoom()');
    const stw = ed.slice(ed.indexOf('function setTextWidth('), ed.indexOf('function resetPaperWidth('));
    assert.ok(stw.includes('applyZoom()') && !stw.includes('setupZoom()'), 'setTextWidth ต้องเรียก applyZoom ไม่ใช่ setupZoom (กัน listener รั่ว)');
    assert.ok(ed.includes('#editor .ql-editor:focus-visible{outline:none}'), 'ต้องปิดกรอบโฟกัสสีฟ้ารอบกระดาษ');
    const presets = /<div class="chips ls-presets">([\s\S]*?)<\/div>/.exec(ed);
    assert.ok(presets, 'ต้องมี .ls-presets');
    const vals = [...presets[1].matchAll(/data-ls-set="([^"]+)"/g)].map(m => m[1]);
    assert.deepEqual(vals, ['-0.05', '-0.03', '-0.015', '0', '0.015', '0.03', '0.05', '0.1'], 'ต้องมี 8 preset ตามลำดับ');
  });

  test('eoffice-pastetest.js profileOf คืน safeFontFallback เมื่อ T13 ไม่ผ่าน', () => {
    const w = {};
    new Function('window', read('eoffice-pastetest.js'))(w);
    const pt = w.eofficePasteTest;
    assert.equal(pt.profileOf([{ id: 'T13', state: 'lost' }, { id: 'T15', state: 'ok' }, { id: 'T17', state: 'ok' }]).safeFontFallback, true);
    assert.equal(pt.profileOf([{ id: 'T13', state: 'ok' }, { id: 'T15', state: 'ok' }, { id: 'T17', state: 'ok' }]).safeFontFallback, false);
  });
});

// ---------------------------------------------------------------------------
// ส่วนที่ 2: ทดสอบในเบราว์เซอร์จริง (Edge Headless) — ใช้เซสชันเดียวต่อเนื่องกัน
// ---------------------------------------------------------------------------
describe('Audit Upgrades — Edge Headless (dist/eoffice-editor-single.html)', { skip: !edgePath && 'ไม่พบ msedge.exe' }, () => {
  let edge, ws, msgId = 1;
  const exceptions = [];
  const consoleErrors = [];
  const pending = new Map();
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  const send = (method, params = {}) => new Promise((resolve, reject) => {
    const id = msgId++;
    pending.set(id, { resolve, reject });
    ws.send(JSON.stringify({ id, method, params }));
  });
  // ประเมินโค้ดในหน้า (รองรับ Promise) คืนค่า JSON-serializable
  async function ev(expression) {
    const res = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (res.exceptionDetails) {
      throw new Error('Page exception: ' + (res.exceptionDetails.exception?.description || res.exceptionDetails.text));
    }
    return res.result?.value;
  }
  const errorsSince = n => exceptions.slice(n).map(e => e.exceptionDetails?.exception?.description || e.exceptionDetails?.text);
  async function waitReady() {
    const t0 = Date.now();
    while (Date.now() - t0 < 10000) {
      try {
        if (await ev('!!(window.eofficeEditor && window.eofficeTools && window.eofficeCloud && document.readyState === "complete")')) return;
      } catch { /* กำลังโหลด */ }
      await sleep(100);
    }
    throw new Error('หน้าเอดิเตอร์ไม่พร้อมภายใน 10 วินาที');
  }

  before(async () => {
    const port = 9400 + Math.floor(Math.random() * 90);
    const userData = join(tmpdir(), 'edge-audit-' + Date.now() + '-' + Math.random().toString(36).slice(2));
    edge = spawn(edgePath, [
      '--headless=new', '--no-first-run', '--no-default-browser-check',
      '--window-size=1600,1000',
      `--user-data-dir=${userData}`,
      `--remote-debugging-port=${port}`,
      `file:///${join(root, 'dist/eoffice-editor-single.html').replace(/\\/g, '/')}`,
    ]);
    let page;
    const t0 = Date.now();
    while (!page && Date.now() - t0 < 10000) {
      try {
        const tabs = await new Promise((resolve, reject) => {
          const req = http.get(`http://127.0.0.1:${port}/json`, res => {
            let d = ''; res.on('data', c => d += c);
            res.on('end', () => { try { resolve(JSON.parse(d)); } catch { resolve([]); } });
          });
          req.on('error', reject);
          req.setTimeout(800, () => req.destroy());
        });
        page = tabs.find(t => t.type === 'page' && t.url.includes('eoffice-editor-single.html'));
      } catch { /* ยังไม่พร้อม */ }
      if (!page) await sleep(100);
    }
    assert.ok(page, 'ต้องพบหน้า eoffice-editor ใน DevTools');
    ws = new WebSocket(page.webSocketDebuggerUrl);
    await new Promise((r, j) => { ws.onopen = r; ws.onerror = j; });
    ws.addEventListener('message', m => {
      const msg = JSON.parse(m.data);
      if (msg.id && pending.has(msg.id)) {
        const p = pending.get(msg.id); pending.delete(msg.id);
        if (msg.error) p.reject(new Error(JSON.stringify(msg.error))); else p.resolve(msg.result);
      } else if (msg.method === 'Runtime.exceptionThrown') {
        exceptions.push(msg.params);
      } else if (msg.method === 'Runtime.consoleAPICalled' && msg.params.type === 'error') {
        consoleErrors.push(msg.params.args.map(a => a.value ?? a.description).join(' '));
      }
    });
    await send('Runtime.enable');
    await send('Page.enable');
    await waitReady();
    await sleep(500);
  });

  after(() => {
    try { ws?.close(); } catch {}
    try { edge?.kill('SIGKILL'); } catch {}
  });

  test('หน้าโหลดสะอาด ไม่มี runtime exception ตอนบูต', () => {
    assert.deepEqual(errorsSince(0), [], 'ต้องไม่มี exception ตอนบูต');
  });

  test('lsRetarget(): แผงช่องไฟแบบล็อกซ้าย เปลี่ยนช่วงที่เลือกได้โดยไม่มี error และ preset ใช้กับช่วงใหม่', async () => {
    const n = exceptions.length;
    const r = await ev(`(() => {
      const ed = window.eofficeEditor, q = ed.quill;
      q.setText('ย่อหน้าแรกสำหรับทดสอบช่องไฟ\\nย่อหน้าที่สองสำหรับทดสอบการย้ายเป้าหมาย\\n');
      q.setSelection(0, 4, 'user');
      document.querySelector('[data-menu="m-charspace"]').click();
      const panel = document.getElementById('m-charspace');
      const opened = !panel.hidden;
      const docked = document.body.classList.contains('ls-docked');
      let err = null;
      try {
        q.setSelection(30, 6, 'user');          // เลือกช่วงใหม่ขณะแผงล็อกอยู่ -> lsRetarget()
        q.setSelection(12, 5, 'user');
      } catch (e) { err = String(e && e.stack || e); }
      document.querySelector('#m-charspace [data-ls-set="-0.015"]').click();
      const fmt = q.getFormat(12, 5);
      const before = q.getFormat(0, 4);
      return { opened, docked, err, ls: fmt.letterspacing || null, lsFirst: before.letterspacing || null };
    })()`);
    await sleep(200);
    assert.ok(r.opened, 'แผง #m-charspace ต้องเปิด');
    assert.ok(r.docked, 'แผงต้องล็อกซ้าย (body.ls-docked)');
    assert.equal(r.err, null, 'setSelection ขณะแผงล็อกต้องไม่ throw');
    assert.equal(r.ls, '-0.015em', 'preset ต้องใช้กับช่วงที่เลือกใหม่ (หลัง lsRetarget)');
    assert.notEqual(r.lsFirst, '-0.015em', 'ช่วงเดิมต้องไม่ถูกเปลี่ยน');
    assert.deepEqual(errorsSince(n), [], 'ต้องไม่มี runtime exception (เช่น #lsAiOut is null)');
  });

  test('#m-charspace มี 8 preset chips จัดเป็น 2 แถว แถวละ 4 ไม่มีข้อความล้น', async () => {
    const r = await ev(`(() => {
      const chips = [...document.querySelectorAll('#m-charspace .ls-presets .chip')];
      const tops = [...new Set(chips.map(c => Math.round(c.getBoundingClientRect().top)))];
      const perRow = tops.map(t => chips.filter(c => Math.round(c.getBoundingClientRect().top) === t).length);
      const clipped = chips.filter(c => c.scrollWidth > c.clientWidth + 1).map(c => c.textContent);
      const panel = document.getElementById('m-charspace').getBoundingClientRect();
      const outside = chips.filter(c => { const b = c.getBoundingClientRect(); return b.left < panel.left - 0.5 || b.right > panel.right + 0.5; }).length;
      return { count: chips.length, rows: tops.length, perRow, clipped, outside };
    })()`);
    assert.equal(r.count, 8, 'ต้องมี 8 chips');
    assert.equal(r.rows, 2, 'ต้องเรียงเป็น 2 แถว (ไม่มีแถวที่ 3 กำพร้า)');
    assert.deepEqual(r.perRow, [4, 4], 'แถวละ 4 chips');
    assert.deepEqual(r.clipped, [], 'ข้อความใน chip ต้องไม่ถูกตัด');
    assert.equal(r.outside, 0, 'chip ต้องอยู่ภายในแผง');
    await ev(`(() => { const b = document.querySelector('[data-menu="m-charspace"]'); if (document.body.classList.contains('ls-docked')) b.click(); })()`);
  });

  // เอกสารตัวอย่าง: 2 ตาราง + 2 รูปภาพ ใช้ซ้ำในหลายเทสต์
  const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
  const buildDoc = `(() => {
    const ed = window.eofficeEditor, q = ed.quill;
    const T = id => ({ attributes: { table: id } });
    q.setContents([
      { insert: 'ตารางที่หนึ่ง\\n' },
      { insert: 'A1' }, { insert: '\\n', ...T('row-a1') }, { insert: 'B1' }, { insert: '\\n', ...T('row-a1') },
      { insert: 'A2' }, { insert: '\\n', ...T('row-a2') }, { insert: 'B2' }, { insert: '\\n', ...T('row-a2') },
      { insert: 'ข้อความคั่นกลาง\\n' },
      { insert: 'C1' }, { insert: '\\n', ...T('row-b1') }, { insert: 'D1' }, { insert: '\\n', ...T('row-b1') },
      { insert: 'C2' }, { insert: '\\n', ...T('row-b2') }, { insert: 'D2' }, { insert: '\\n', ...T('row-b2') },
      { insert: 'รูปที่หนึ่ง\\n' },
      { insert: { image: '${PNG}' } }, { insert: '\\n' },
      { insert: { image: '${PNG}' } }, { insert: '\\nจบเอกสาร\\n' },
    ], 'user');
    const [t1, t2] = q.root.querySelectorAll('table');
    ed.setTableBorder('none', t1);
    ed.selectEntireTable(t1);
    ed.setTableCellBg('#e6f2ff');
    t1.querySelectorAll('tr').forEach(tr => { tr.children[0].style.width = '30%'; tr.children[1].style.width = '70%'; });
    t1.style.width = '80%';
    ed.selectEntireTable(t2);
    ed.setTableCellBg('#fff2cc');
    const [i1, i2] = q.root.querySelectorAll('img');
    ed.selectImage(i1); ed.setImageAlign('center'); ed.setImageSizePreset('50');
    ed.selectImage(i2); ed.setImageWrap('right'); ed.setImageSizePreset('25');
    ed.hideImageOverlay();
    q.setSelection(0, 0, 'silent');
    return true;
  })()`;
  // อ่านสถานะรูปแบบตาราง/รูปภาพจาก DOM ของหน้าที่เปิดอยู่
  const readState = `(() => {
    const q = window.eofficeEditor.quill;
    const tbls = [...q.root.querySelectorAll('table')];
    const imgs = [...q.root.querySelectorAll('img')];
    const norm = c => c ? getComputedStyle(Object.assign(document.createElement('i'), { style: 'color:' + c })).color : '';
    return {
      page: window.eofficeEditor.currentPage(),
      pageCount: window.eofficeEditor.pages().length,
      tables: tbls.map(t => ({
        border: t.dataset.border || '',
        width: t.style.width,
        bgs: [...t.querySelectorAll('td')].map(td => td.style.backgroundColor),
        widths: [...t.querySelectorAll('tr:first-child td')].map(td => td.style.width),
        tdInlineBorder: t.querySelector('td').style.borderTopStyle,
        tdBorder: getComputedStyle(t.querySelector('td')).borderTopStyle,
      })),
      imgs: imgs.map(i => ({ align: i.dataset.align || '', wrap: i.dataset.wrap || '', w: i.style.width, attrW: i.getAttribute('width') || '' })),
    };
  })()`;
  const E6 = 'rgb(230, 242, 255)', FF = 'rgb(255, 242, 204)';
  function assertDocState(s, label) {
    assert.equal(s.tables.length, 2, `${label}: ต้องมี 2 ตาราง`);
    assert.equal(s.tables[0].border, 'none', `${label}: ตาราง 1 ต้องคง data-border="none"`);
    assert.equal(s.tables[0].tdInlineBorder, 'none', `${label}: ตาราง 1 inline style เซลล์ต้องเป็น border: none`);
    assert.equal(s.tables[0].tdBorder, 'dashed', `${label}: ตาราง 1 บนจอต้องแสดงเส้นประช่วยจัดหน้า (CSS data-border="none")`);
    assert.deepEqual(s.tables[0].bgs, [E6, E6, E6, E6], `${label}: ตาราง 1 ต้องคงสีพื้น #e6f2ff`);
    assert.deepEqual(s.tables[0].widths, ['30%', '70%'], `${label}: ตาราง 1 ต้องคงความกว้างคอลัมน์`);
    assert.equal(s.tables[0].width, '80%', `${label}: ตาราง 1 ต้องคงความกว้างตาราง`);
    assert.deepEqual(s.tables[1].bgs, [FF, FF, FF, FF], `${label}: ตาราง 2 ต้องคงสีพื้น #fff2cc`);
    assert.equal(s.imgs.length, 2, `${label}: ต้องมี 2 รูป`);
    assert.equal(s.imgs[0].align, 'center', `${label}: รูป 1 ต้องคงจัดกึ่งกลาง`);
    assert.ok(/px$/.test(s.imgs[0].w), `${label}: รูป 1 ต้องคงความกว้าง (${s.imgs[0].w})`);
    assert.equal(s.imgs[1].wrap, 'right', `${label}: รูป 2 ต้องคงการล้อมรอบ`);
    assert.ok(/px$/.test(s.imgs[1].w), `${label}: รูป 2 ต้องคงความกว้าง (${s.imgs[1].w})`);
  }
  let original;

  test('ตาราง (เส้นขอบ none, สี #e6f2ff, ความกว้างคอลัมน์) และรูป (align/wrap/width) อยู่รอดหลังสลับหน้า addPage → หน้า 1', async () => {
    const n = exceptions.length;
    await ev(buildDoc);
    original = await ev(readState);
    assertDocState(original, 'ก่อนสลับหน้า');
    await ev(`(() => { window.eofficeEditor.addPage(); window.eofficeEditor.quill.setText('หน้าที่สอง\\n'); })()`);
    assert.equal(await ev('window.eofficeEditor.currentPage()'), 1, 'ต้องอยู่หน้า 2');
    await ev(`document.querySelector('#pagebar [data-page="0"]').click()`);
    const s = await ev(readState);
    assert.equal(s.page, 0, 'ต้องกลับมาหน้า 1');
    assertDocState(s, 'หลังสลับหน้า');
    assert.deepEqual(s.imgs.map(i => i.w), original.imgs.map(i => i.w), 'ความกว้างรูปต้องเท่าเดิม');
    assert.deepEqual(errorsSince(n), []);
  });

  test('textWidth: 16 ยังคงเป็น 16 และรูปแบบตาราง/รูปภาพอยู่รอดหลังรีโหลด (IndexedDB/localStorage)', async () => {
    await ev(`window.eofficeEditor.applySettings({ textWidth: 16 })`);
    assert.equal(await ev('window.eofficeEditor.settings().textWidth'), 16);
    await sleep(1800);                                    // รอ debounce บันทึกร่าง (800ms) + เขียน IndexedDB
    const draft = await ev(`(async () => {
      const ls = JSON.parse(localStorage.getItem('eoffice-editor:draft') || 'null');
      return { v: ls && ls.v, pages: ls && ls.pages.length, meta: !!(ls && ls.pages[0].meta && ls.pages[0].meta.tables) };
    })()`);
    assert.equal(draft.v, 3, 'ร่างใน localStorage ต้องเป็น v3');
    assert.ok(draft.meta, 'ร่างต้องเก็บ meta ของตาราง');
    const idbOk = await ev(`new Promise(res => {
      const r = indexedDB.open('eoffice-editor', 1);
      r.onsuccess = () => { const g = r.result.transaction('kv').objectStore('kv').get('draft_v3'); g.onsuccess = () => res(!!(g.result && g.result.v === 3 && g.result.pages[0].meta)); g.onerror = () => res(false); };
      r.onerror = () => res(false);
    })`);
    assert.ok(idbOk, 'IndexedDB draft_v3 ต้องมี meta');

    const n = exceptions.length;
    await send('Page.reload', { ignoreCache: true });
    await sleep(300);
    await waitReady();
    await sleep(1200);                                    // รอการกู้คืนจาก IndexedDB แบบ async
    assert.deepEqual(errorsSince(n), [], 'บูตหลังรีโหลดต้องไม่มี exception');
    const tw = await ev(`({ tw: window.eofficeEditor.settings().textWidth, css: getComputedStyle(document.documentElement).getPropertyValue('--text-w').trim() })`);
    assert.equal(tw.tw, 16, 'textWidth ต้องคงเป็น 16 (ไม่ถูกบังคับกลับเป็น 16.25)');
    assert.equal(tw.css, '16cm', '--text-w ต้องเป็น 16cm');
    const s = await ev(readState);
    assert.equal(s.pageCount, 2, 'ต้องกู้คืนครบ 2 หน้า');
    assert.equal(s.page, 0, 'ต้องเปิดหน้า 1');
    assertDocState(s, 'หลังรีโหลด');
  });

  test('eofficeCloud.serializeDoc → deserializeDoc (ผ่าน ed.loadPages) คงข้อมูลและ pageMeta โดยไม่มี error', async () => {
    const n = exceptions.length;
    const r = await ev(`(() => {
      const ed = window.eofficeEditor, c = window.eofficeCloud;
      const json = c.serializeDoc();
      const data = JSON.parse(json);
      ed.loadPages([[{ insert: 'เอกสารชั่วคราว\\n' }]], 0);
      const cleared = ed.quill.root.querySelectorAll('table').length;
      const ok = c.deserializeDoc(data);
      return {
        v: data.v, pages: data.pages.length, hasPageMeta: Array.isArray(data.pageMeta),
        meta0Border: data.pageMeta && data.pageMeta[0] && data.pageMeta[0].tables[0].border,
        cleared, ok: ok !== false, pageCount: ed.pages().length,
        metaKept: !!(ed.pages()[0].meta && ed.pages()[0].meta.tables),
      };
    })()`);
    assert.equal(r.v, 2);
    assert.equal(r.pages, 2);
    assert.ok(r.hasPageMeta, 'serializeDoc ต้องมี pageMeta');
    assert.equal(r.meta0Border, 'none', 'pageMeta ต้องมี border ของตาราง');
    assert.equal(r.cleared, 0, 'ก่อน deserialize ต้องเคลียร์เอกสารแล้ว');
    assert.ok(r.ok, 'deserializeDoc ต้องสำเร็จ');
    assert.equal(r.pageCount, 2, 'ต้องได้ 2 หน้ากลับมา');
    assert.ok(r.metaKept, 'pages()[0].meta ต้องถูกเก็บไว้');
    const s = await ev(readState);
    assertDocState(s, 'หลัง deserializeDoc');
    assert.deepEqual(errorsSince(n), [], 'ต้องไม่มี runtime exception');
  });

  test('คัดลอกบางส่วน getEofficeExport("sel") บนหน้าที่มี 2 ตาราง คงเส้นขอบและสีของตารางที่เลือก (ตารางที่ 2)', async () => {
    const r = await ev(`(() => {
      const ed = window.eofficeEditor, q = ed.quill;
      const t2 = q.root.querySelectorAll('table')[1];
      const tds = t2.querySelectorAll('td');
      const start = q.getIndex(Quill.find(tds[0]));
      const lastB = Quill.find(tds[tds.length - 1]);
      const end = q.getIndex(lastB) + lastB.length();
      q.setSelection(start, end - start, 'user');
      const exp = ed.getEofficeExport('sel');
      const div = document.createElement('div'); div.innerHTML = exp.html;
      const tbls = div.querySelectorAll('table');
      const t = tbls[0];
      // เลือกเฉพาะตาราง 1 ด้วย
      const t1 = q.root.querySelectorAll('table')[0];
      const t1tds = t1.querySelectorAll('td');
      const s1 = q.getIndex(Quill.find(t1tds[0]));
      const l1 = Quill.find(t1tds[t1tds.length - 1]);
      q.setSelection(s1, q.getIndex(l1) + l1.length() - s1, 'user');
      const exp1 = ed.getEofficeExport('sel');
      const d1 = document.createElement('div'); d1.innerHTML = exp1.html;
      const u = d1.querySelector('table');
      q.setSelection(0, 0, 'silent');
      return {
        useSel: exp.useSel, count: tbls.length,
        border: t && t.getAttribute('border'), tdBorder: t && t.querySelector('td').style.borderTopStyle,
        bgs: t ? [...t.querySelectorAll('td')].map(td => td.style.backgroundColor) : [],
        text: t && t.textContent.replace(/\\s/g, ''),
        b1: u && u.getAttribute('border'), td1Border: u && u.querySelector('td').style.borderTopStyle,
        bgs1: u ? [...u.querySelectorAll('td')].map(td => td.style.backgroundColor) : [],
        w1: u ? [...u.querySelectorAll('tr:first-child td')].map(td => td.style.width) : [],
      };
    })()`);
    assert.ok(r.useSel, 'ต้องคัดลอกเฉพาะส่วนที่เลือก');
    assert.equal(r.count, 1, 'ผลลัพธ์ต้องมีตารางเดียว');
    assert.equal(r.text, 'C1D1C2D2', 'ต้องเป็นตารางที่ 2');
    assert.equal(r.border, '1', 'ตารางที่ 2 (เส้นขอบทั้งหมด) ต้องได้ border="1"');
    assert.equal(r.tdBorder, 'solid', 'เซลล์ตารางที่ 2 ต้องมีเส้นขอบ');
    assert.deepEqual(r.bgs, [FF, FF, FF, FF], 'ต้องได้สีพื้นของตารางที่ 2 (#fff2cc) ไม่ใช่ของตารางที่ 1');
    assert.equal(r.b1, '0', 'ตารางที่ 1 (ไม่มีเส้นขอบ) ต้องได้ border="0"');
    assert.equal(r.td1Border, 'none', 'เซลล์ตารางที่ 1 ต้องไม่มีเส้นขอบ');
    assert.deepEqual(r.bgs1, [E6, E6, E6, E6], 'ตารางที่ 1 ต้องคงสี #e6f2ff');
    assert.deepEqual(r.w1, ['30%', '70%'], 'ตารางที่ 1 ต้องคงความกว้างคอลัมน์');
  });

  test('updateTableOverlay / updateImageOverlay วางตรงกับตาราง/รูปเมื่อซูม 150%', async () => {
    const n = exceptions.length;
    const r = await ev(`(async () => {
      const ed = window.eofficeEditor, q = ed.quill;
      const sel = document.getElementById('zoomSel');
      sel.value = '150'; sel.dispatchEvent(new Event('change'));
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
      const box = document.querySelector('.editor-box');
      const z = box.getBoundingClientRect().width / box.offsetWidth;
      const t = q.root.querySelectorAll('table')[1];
      ed.selectEntireTable(t);
      const to = document.getElementById('tblOverlay').getBoundingClientRect(), tr = t.getBoundingClientRect();
      const img = q.root.querySelectorAll('img')[0];
      ed.selectImage(img);
      const io = document.getElementById('imgOverlay').getBoundingClientRect(), ir = img.getBoundingClientRect();
      const d = (a, b) => Math.max(Math.abs(a.left - b.left), Math.abs(a.top - b.top), Math.abs(a.width - b.width), Math.abs(a.height - b.height));
      const out = { z, tbl: d(to, tr), img: d(io, ir), tblHidden: document.getElementById('tblOverlay').hidden, imgHidden: document.getElementById('imgOverlay').hidden };
      ed.hideImageOverlay();
      q.setSelection(0, 0, 'silent');
      sel.value = '100'; sel.dispatchEvent(new Event('change'));
      return out;
    })()`);
    assert.ok(r.z > 1.4 && r.z < 1.6, `ซูมจริงต้องประมาณ 1.5 (ได้ ${r.z})`);
    assert.equal(r.tblHidden, false, 'overlay ตารางต้องแสดง');
    assert.equal(r.imgHidden, false, 'overlay รูปต้องแสดง');
    assert.ok(r.tbl <= 2, `overlay ตารางต้องตรงกับตาราง (คลาดเคลื่อน ${r.tbl.toFixed(2)}px)`);
    assert.ok(r.img <= 2, `overlay รูปต้องตรงกับรูป (คลาดเคลื่อน ${r.img.toFixed(2)}px)`);
    assert.deepEqual(errorsSince(n), []);
  });

  test('Auto-Snapshots: create / list / restore ทำงาน และแสดงใน #snapList (แท็บไฟล์)', async () => {
    const n = exceptions.length;
    const r = await ev(`(async () => {
      const ed = window.eofficeEditor, q = ed.quill;
      await ed.snapshots.clear();
      const marker = 'จุดกู้คืนทดสอบ ' + Date.now();
      ed.loadPages([[{ insert: marker + '\\n' }]], 0);
      await new Promise(r => setTimeout(r, 50));
      await ed.snapshots.clear();
      await ed.snapshots.create('ทดสอบระบบ');
      const list1 = await ed.snapshots.list();
      q.setText('เนื้อหาที่ถูกแก้ทับ\\n', 'user');
      window.eofficeTools.setOpen(true);
      window.eofficeTools.showTab('file');
      await new Promise(r => setTimeout(r, 300));
      const lis = [...document.querySelectorAll('#snapList li')];
      const ok = await ed.snapshots.restore(list1[0].id);
      const restoredText = q.getText();
      const list2 = await ed.snapshots.list();
      await new Promise(r => setTimeout(r, 300));
      return {
        len1: list1.length, first: list1[0] && { reason: list1[0].reason, pageCount: list1[0].pageCount, chars: list1[0].chars, hasId: !!list1[0].id },
        liCount: lis.length, liText: lis[0] ? lis[0].textContent.replace(/\\s+/g, ' ') : '',
        hasRestoreBtn: !!document.querySelector('#snapList [data-snap-idx]'),
        ok, restored: restoredText.includes(marker), len2: list2.length,
        liCount2: document.querySelectorAll('#snapList li').length,
      };
    })()`);
    assert.equal(r.len1, 1, 'create ต้องเพิ่ม 1 จุดกู้คืน');
    assert.ok(r.first.hasId && r.first.pageCount === 1 && r.first.chars > 0, 'snapshot ต้องมี id, pageCount, chars');
    assert.equal(r.first.reason, 'ทดสอบระบบ');
    assert.ok(r.liCount >= 1, '#snapList ต้องแสดงรายการ');
    assert.ok(r.liText.includes('ทดสอบระบบ'), '#snapList ต้องแสดงเหตุผลของจุดกู้คืน');
    assert.ok(r.hasRestoreBtn, 'ต้องมีปุ่ม กู้คืน');
    assert.ok(r.ok, 'restore ต้องคืนค่า true');
    assert.ok(r.restored, 'เนื้อหาต้องกลับมาเป็นของจุดกู้คืน');
    assert.ok(r.len2 >= 2, 'restore ต้องสร้างจุดกู้คืน "ก่อนกู้คืน" เพิ่ม');
    assert.equal(r.liCount2, r.len2, '#snapList ต้องอัปเดตตาม eoffice:snapshots-updated');
    assert.deepEqual(errorsSince(n), []);
    await ev('window.eofficeTools.setOpen(false)');
  });

  test('ตัวทำความสะอาดข้อความที่วาง: ลบ \\u200B/\\uFEFF, แก้ เเ→แ และ ํา→ำ, ยุบวรรณยุกต์ซ้ำ, คง \\u2060', async () => {
    const r = await ev(`(async () => {
      const q = window.eofficeEditor.quill;
      const dirty = 'ก\\u200Bข\\uFEFFค \\u0E40\\u0E40ก้ไข ท\\u0E4D\\u0E32งาน น\\u0E49\\u0E49\\u0E33 ลง\\u2060วันที่';
      const conv = q.clipboard.convert({ html: '<p>' + dirty + '</p>' });
      const convText = conv.ops.map(o => typeof o.insert === 'string' ? o.insert : '').join('');
      q.setText('\\n', 'silent');
      q.focus();
      q.setSelection(0, 0, 'user');
      const dt = new DataTransfer();
      dt.setData('text/html', '<p>' + dirty + '</p>');
      dt.setData('text/plain', dirty);
      q.root.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      await new Promise(r => setTimeout(r, 100));
      return { convText, pasted: q.getText() };
    })()`);
    const expected = 'กขค แก้ไข ทำงาน น้ำ ลง\u2060วันที่';
    for (const [label, txt] of [['clipboard.convert', r.convText], ['paste event', r.pasted]]) {
      assert.ok(txt.includes(expected), `${label}: ต้องได้ "${expected}" (ได้ ${JSON.stringify(txt)})`);
      assert.ok(!/[\u200B\uFEFF]/.test(txt), `${label}: ต้องไม่มี \\u200B/\\uFEFF`);
      assert.ok(!txt.includes('\u0E40\u0E40'), `${label}: ต้องไม่มี เเ`);
      assert.ok(!txt.includes('\u0E4D\u0E32'), `${label}: ต้องไม่มี ํา`);
    }
  });

  test('safeFontFallback: ช่องไฟ -0.02em → font-size 15.85pt ตอนคัดลอก (ไม่ใช่ตอนบันทึกร่าง) และตารางได้ border="1"', async () => {
    const r = await ev(`(() => {
      const ed = window.eofficeEditor, q = ed.quill;
      q.setContents([
        { insert: 'ข้อความทดสอบช่องไฟแคบสำหรับระบบอีออฟฟิศ', attributes: { letterspacing: '-0.02em' } }, { insert: '\\n' },
        { insert: 'X1' }, { insert: '\\n', attributes: { table: 'row-x1' } }, { insert: 'Y1' }, { insert: '\\n', attributes: { table: 'row-x1' } },
        { insert: 'ท้าย\\n' },
      ], 'user');
      ed.setExportProfile({ safeFontFallback: true });
      const html = ed.exportHtml();
      const draft = ed.exportHtml(q, null, { forDraft: true });
      ed.setExportProfile({ safeFontFallback: false });
      const off = ed.exportHtml();
      const d = document.createElement('div'); d.innerHTML = html;
      const p = d.querySelector('p');
      const lsEl = d.querySelector('[style*="letter-spacing"]');
      const t = d.querySelector('table');
      // ตารางที่ตั้ง data-border="all" ชัดเจน
      ed.setTableBorder('all', q.root.querySelector('table'));
      const d2 = document.createElement('div'); d2.innerHTML = ed.exportHtml();
      const t2 = d2.querySelector('table');
      return {
        pFs: p.style.fontSize, spanFs: lsEl && lsEl.style.fontSize, ls: lsEl && lsEl.style.letterSpacing,
        mso: html.includes('mso-letter-spacing'),
        draftHas: draft.includes('15.85pt'), offHas: off.includes('15.85pt'),
        tBorder: t && t.getAttribute('border'), tSpacing: t && t.getAttribute('cellspacing'), tPad: t && t.getAttribute('cellpadding'),
        t2Border: t2 && t2.getAttribute('border'), t2Data: q.root.querySelector('table').dataset.border,
      };
    })()`);
    assert.equal(r.pFs, '15.85pt', '<p> ต้องได้ font-size 15.85pt');
    assert.equal(r.spanFs, '15.85pt', 'องค์ประกอบที่มี letter-spacing ต้องได้ font-size 15.85pt');
    assert.equal(r.ls, '-0.02em', 'ต้องคง letter-spacing ไว้ด้วย');
    assert.ok(r.mso, 'ต้องมี mso-letter-spacing');
    assert.equal(r.draftHas, false, 'ไฟล์ร่าง (forDraft) ต้องไม่แปลงเป็น 15.85pt');
    assert.equal(r.offHas, false, 'ปิด safeFontFallback แล้วต้องไม่แปลง');
    assert.equal(r.tBorder, '1', 'ตารางปกติต้องได้ border="1"');
    assert.equal(r.tSpacing, '0');
    assert.equal(r.tPad, '4');
    assert.equal(r.t2Data, 'all');
    assert.equal(r.t2Border, '1', 'ตาราง data-border="all" ต้องได้ border="1"');
  });

  test('draftDocument() ไม่ฝัง \\u2060 ลงไฟล์ร่าง แต่การคัดลอกไป e-Office ฝัง', async () => {
    const r = await ev(`(() => {
      const ed = window.eofficeEditor, q = ed.quill;
      ed.setExportProfile({});
      q.setText('เอกสารนี้ลงวันที่ ๗ กุมภาพันธ์ เพื่อตอบข้อหารือของหน่วยรับตรวจ\\n', 'user');
      q.setSelection(0, 0, 'silent');
      const draft = ed.draftDocument();
      const clip = ed.getEofficeExport('page').html;
      return { draftWJ: draft.includes('\\u2060'), clipWJ: clip.includes('\\u2060'), draftHasText: draft.includes('ลงวันที่') };
    })()`);
    assert.ok(r.draftHasText, 'ไฟล์ร่างต้องมีข้อความ');
    assert.equal(r.draftWJ, false, 'ไฟล์ร่างต้องไม่มี \\u2060');
    assert.equal(r.clipWJ, true, 'การคัดลอกไป e-Office ต้องมี \\u2060');
  });

  test('Night Mode: ตั้งค่า --panel/--ink/--ruler โทนมืด, body.theme-night, และกรอบโฟกัสกระดาษ outline-style: none', async () => {
    const r = await ev(`(() => {
      const lum = c => { const m = c.match(/\\d+(\\.\\d+)?/g); if (!m) return -1; const [r, g, b] = m.map(Number); return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255; };
      const toRgb = v => { const i = document.createElement('i'); i.style.color = v; document.body.append(i); const c = getComputedStyle(i).color; i.remove(); return c; };
      const vars = () => { const cs = getComputedStyle(document.documentElement); return Object.fromEntries(['--panel', '--ink', '--ruler', '--line', '--page', '--paper'].map(k => [k, cs.getPropertyValue(k).trim()])); };
      window.eofficeTools.applyTheme('night', 0);
      const nv = vars();
      const night = {
        cls: document.body.classList.contains('theme-night'),
        scheme: getComputedStyle(document.documentElement).colorScheme,
        panel: lum(toRgb(nv['--panel'])), ink: lum(toRgb(nv['--ink'])), ruler: lum(toRgb(nv['--ruler'])), paper: lum(toRgb(nv['--paper'])),
        topbar: lum(getComputedStyle(document.querySelector('.topbar')).backgroundColor),
        toolbar: lum(getComputedStyle(document.querySelector('.toolbar') || document.querySelector('.topbar')).backgroundColor),
      };
      window.eofficeTools.applyTheme('white', 0);
      const lv = vars();
      const light = { cls: document.body.classList.contains('theme-night'), panel: lum(toRgb(lv['--panel'])), ink: lum(toRgb(lv['--ink'])) };
      let focusRule = null;
      for (const sh of document.styleSheets) {
        let rules; try { rules = sh.cssRules; } catch { continue; }
        for (const rule of rules) if (rule.selectorText === '#editor .ql-editor:focus-visible') focusRule = rule.style.outlineStyle;
      }
      return { night, light, focusRule };
    })()`);
    assert.ok(r.night.cls, 'body ต้องมี theme-night');
    assert.equal(r.night.scheme, 'dark', 'color-scheme ต้องเป็น dark');
    assert.ok(r.night.panel >= 0 && r.night.panel < 0.2, `--panel ต้องมืด (lum ${r.night.panel})`);
    assert.ok(r.night.ruler >= 0 && r.night.ruler < 0.25, `--ruler ต้องมืด (lum ${r.night.ruler})`);
    assert.ok(r.night.ink > 0.7, `--ink ต้องสว่าง (lum ${r.night.ink})`);
    assert.ok(r.night.paper < 0.25, `--paper ต้องมืด (lum ${r.night.paper})`);
    assert.ok(r.night.topbar < 0.25, `topbar ต้องเป็นสีมืด (lum ${r.night.topbar})`);
    assert.equal(r.light.cls, false, 'สลับกลับธีมขาวแล้วต้องเอา theme-night ออก');
    assert.ok(r.light.panel > 0.9 && r.light.ink < 0.3, 'ธีมขาวต้องคืนค่าสีโทนสว่าง');
    assert.equal(r.focusRule, 'none', '#editor .ql-editor:focus-visible ต้อง outline-style: none');
  });

  test('ตลอดการทดสอบในเบราว์เซอร์ไม่มี runtime exception', () => {
    assert.deepEqual(errorsSince(0), [], 'ต้องไม่มี exception ใด ๆ');
  });
});

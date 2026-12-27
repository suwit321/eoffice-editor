// แผงเครื่องมือเสริมของ eoffice-editor.html — แยกจากส่วนเอดิเตอร์ (Quill)
// ใช้งานเอดิเตอร์ผ่าน window.eofficeEditor ที่ไฟล์หลักเปิดไว้ และเริ่มทำงานเมื่อได้รับเหตุการณ์ eoffice:ready
(() => {
  'use strict';

  const start = () => { if (window.eofficeEditor && !start.done) { start.done = true; initTools(window.eofficeEditor); } };
  document.addEventListener('eoffice:ready', start);
  start();

  function initTools(ed) {
    const { quill, Delta, say } = ed;
    const $ = (s, root = document) => root.querySelector(s);
    const $$ = (s, root = document) => [...root.querySelectorAll(s)];
    const store = {
      get(k) { try { return localStorage.getItem(k); } catch { return null; } },
      set(k, v) { try { localStorage.setItem(k, v); } catch { /* ไม่มี storage */ } },
      del(k) { try { localStorage.removeItem(k); } catch { /* ไม่มี storage */ } },
    };
    const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
    const KEY = {
      theme: 'eoffice-editor:theme', warmth: 'eoffice-editor:warmth', panel: 'eoffice-editor:tools', apiKey: 'eoffice-editor:apikey',
      aiCfg: 'eoffice-editor:ai', presets: 'eoffice-editor:presets', phrases: 'eoffice-editor:phrases', tab: 'eoffice-editor:tools-tab',
    };

    // ================= ข้อความของเอกสาร =================
    // ข้อความของ delta โดยแทนรูป/ตารางฝังด้วย U+FFFC เพื่อให้ตำแหน่งตรงกับ index ของ Quill
    const OBJ = '￼';
    const docText = delta => delta.ops.map(op => (typeof op.insert === 'string' ? op.insert : OBJ)).join('');
    const attrsAt = (delta, i) => delta.slice(i, i + 1).ops[0]?.attributes;

    // หาข้อความที่ตรง regex แล้วแทนที่ในหน้าที่เลือก (scope: 'selection' | 'page' | 'all')
    // คืนจำนวนจุดที่แทน — หน้าปัจจุบันแก้ผ่าน Quill (กดย้อนกลับได้) หน้าอื่นแก้ที่ delta โดยตรง
    function replaceInDoc(scope, regex, replacer) {
      let total = 0;
      const edit = (delta, from, to) => {
        const text = docText(delta);
        const hits = [];
        regex.lastIndex = 0;
        for (let m = regex.exec(text); m; m = regex.exec(text)) {
          if (!m[0].length) { regex.lastIndex++; continue; }
          if (m.index < from || m.index + m[0].length > to || m[0].includes(OBJ)) continue;
          const rep = typeof replacer === 'function' ? replacer(...m) : replacer;
          if (rep !== m[0]) hits.push({ index: m.index, length: m[0].length, rep });
        }
        let change = new Delta(), pos = 0;
        for (const h of hits) {
          change = change.retain(h.index - pos).delete(h.length);
          if (h.rep) change = change.insert(h.rep, attrsAt(delta, h.index));
          pos = h.index + h.length;
        }
        total += hits.length;
        return hits.length ? change : null;
      };
      const r = ed.range();
      if (scope === 'selection' && !r.length) scope = 'page';
      const cur = quill.getContents();
      const change = scope === 'selection' ? edit(cur, r.index, r.index + r.length) : edit(cur, 0, cur.length());
      if (change) quill.updateContents(change, 'user');
      if (scope === 'all') {
        ed.pages().forEach((p, i) => {
          if (i === ed.currentPage()) return;
          const c = edit(p.delta, 0, p.delta.length());
          if (c) ed.setPageDelta(i, p.delta.compose(c));
        });
      }
      return total;
    }
    const scopeLabel = s => ({ selection: 'ส่วนที่เลือก', page: 'หน้านี้', all: 'ทุกหน้า' }[s]);

    // ================= ตัวเลข / เงิน / วันที่ =================
    const ARABIC = '0123456789', THAI = '๐๑๒๓๔๕๖๗๘๙';
    const toThai = s => s.replace(/[0-9]/g, d => THAI[d]);
    const toArabic = s => s.replace(/[๐-๙]/g, d => ARABIC[THAI.indexOf(d)]);

    const DIGIT = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
    const PLACE = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
    function readUnderMillion(n, hasHigher) {
      const s = String(n);
      let out = '';
      for (let i = 0; i < s.length; i++) {
        const d = +s[i], p = s.length - 1 - i;
        if (!d) continue;
        if (p === 1 && d === 1) out += 'สิบ';
        else if (p === 1 && d === 2) out += 'ยี่สิบ';
        else if (p === 0 && d === 1 && (s.length > 1 || hasHigher)) out += 'เอ็ด';
        else out += DIGIT[d] + PLACE[p];
      }
      return out;
    }
    function readInt(n) {
      if (n === 0) return 'ศูนย์';
      const high = Math.floor(n / 1e6), low = n % 1e6;
      return (high ? readInt(high) + 'ล้าน' : '') + (low ? readUnderMillion(low, high > 0) : '');
    }
    // จำนวนเงินเป็นตัวอักษร เช่น 1,250.50 → หนึ่งพันสองร้อยห้าสิบบาทห้าสิบสตางค์
    function bahtText(input) {
      const raw = toArabic(String(input)).replace(/[,\s฿]|บาท/g, '');
      if (!/^-?\d+(\.\d+)?$/.test(raw)) return null;
      const n = Number(raw);
      if (Math.abs(n) >= 1e15) return null;
      const total = Math.round(Math.abs(n) * 100);
      const baht = Math.floor(total / 100), satang = total % 100;
      let s = baht ? readInt(baht) + 'บาท' : '';
      s += satang ? readUnderMillion(satang, false) + 'สตางค์' : (baht ? 'ถ้วน' : 'ศูนย์บาทถ้วน');
      return (n < 0 ? 'ลบ' : '') + s;
    }
    function thaiDate(d, thaiDigits) {
      return new Intl.DateTimeFormat(thaiDigits ? 'th-TH-u-nu-thai' : 'th-TH', { day: 'numeric', month: 'long', year: 'numeric' }).format(d);
    }
    function insertAtCursor(text) {
      const r = ed.useRange(ed.range());
      quill.updateContents(new Delta().retain(r.index).delete(r.length).insert(text, quill.getFormat(r.index, 0)), 'user');
      quill.setSelection(r.index + text.length, 0, 'user');
    }

    // ================= ตรวจคำ (ออฟไลน์) =================
    // คำที่มักเขียนผิด → คำที่ถูก (อ้างอิงพจนานุกรมฉบับราชบัณฑิตยสถาน และคำทับศัพท์ตามหลักเกณฑ์ราชบัณฑิตยสภา)
    // ใส่เป็นคำเต็ม เพื่อไม่ให้ไปจับส่วนหนึ่งของคำที่ถูก (เช่น "กฏ" อยู่ใน "ปรากฏ")
    const MISSPELL = {
      'อนุญาติ': 'อนุญาต', 'กฏหมาย': 'กฎหมาย', 'กฏเกณฑ์': 'กฎเกณฑ์', 'กฏระเบียบ': 'กฎระเบียบ', 'กฏกระทรวง': 'กฎกระทรวง',
      'ปรากฎ': 'ปรากฏ', 'ปฎิ': 'ปฏิ', 'โอกาศ': 'โอกาส', 'ประสพการณ์': 'ประสบการณ์', 'ผลลัพท์': 'ผลลัพธ์', 'สังเกตุ': 'สังเกต',
      'เกณท์': 'เกณฑ์', 'คำนวน': 'คำนวณ', 'จำนวณ': 'จำนวน', 'ประมาน': 'ประมาณ', 'ทรมาร': 'ทรมาน', 'รสชาด': 'รสชาติ',
      'จราจล': 'จลาจล', 'ศรีษะ': 'ศีรษะ', 'ผลัดวันประกันพรุ่ง': 'ผัดวันประกันพรุ่ง', 'ลายเซ็นต์': 'ลายเซ็น', 'เซ็นต์ชื่อ': 'เซ็นชื่อ',
      'เซ็นต์สัญญา': 'เซ็นสัญญา', 'อาไหล่': 'อะไหล่', 'ทะแยง': 'ทแยง', 'เครื่องสำอางค์': 'เครื่องสำอาง', 'อานิสงค์': 'อานิสงส์',
      'ผาสุข': 'ผาสุก', 'โล่ห์': 'โล่', 'กิติมศักดิ์': 'กิตติมศักดิ์', 'ประณีประนอม': 'ประนีประนอม', 'ประนีต': 'ประณีต',
      'ทะเลสาป': 'ทะเลสาบ', 'บิณฑบาตร': 'บิณฑบาต', 'ปิกนิค': 'ปิกนิก', 'กงศุล': 'กงสุล', 'ภาพยนต์': 'ภาพยนตร์', 'รถยนตร์': 'รถยนต์',
      'อัธยาศรัย': 'อัธยาศัย', 'อนุเสาวรีย์': 'อนุสาวรีย์', 'ผูกพันธ์': 'ผูกพัน', 'ประสิทธิ์ภาพ': 'ประสิทธิภาพ', 'ไวยกรณ์': 'ไวยากรณ์',
      'ยานพาหะนะ': 'ยานพาหนะ', 'งบประมาน': 'งบประมาณ', 'ขมักเขม้น': 'ขะมักเขม้น', 'ลำใย': 'ลำไย', 'เลือกสรรค์': 'เลือกสรร',
      'มัคคุเทศน์': 'มัคคุเทศก์', 'สังสรรณ์': 'สังสรรค์', 'อุปสรรค์': 'อุปสรรค', 'ทรัพยากรณ์': 'ทรัพยากร', 'ลดหลั่ง': 'ลดหลั่น',
      'สมดุลย์': 'สมดุล', 'งบดุลย์': 'งบดุล', 'กระทันหัน': 'กะทันหัน', 'ประกาศนียบัติ': 'ประกาศนียบัตร', 'เกียรติ์': 'เกียรติ',
      'ผลประโยชณ์': 'ผลประโยชน์', 'จัดสรรค์': 'จัดสรร', 'อิสสระ': 'อิสระ', 'ลักษนะ': 'ลักษณะ', 'เกล็ดความรู้': 'เกร็ดความรู้',
      'กระเพรา': 'กะเพรา', 'ไอศครีม': 'ไอศกรีม', 'คลีนิก': 'คลินิก', 'คลินิค': 'คลินิก', 'คริสตมาส': 'คริสต์มาส', 'โควต้า': 'โควตา',
      'ซีรี่ย์': 'ซีรีส์', 'ซีรี่ส์': 'ซีรีส์', 'อีเมล์': 'อีเมล', 'เว็ปไซต์': 'เว็บไซต์', 'เว็บไซท์': 'เว็บไซต์', 'เวปไซต์': 'เว็บไซต์',
      'ลิ้งค์': 'ลิงก์', 'ลิงค์': 'ลิงก์', 'คอมเม้นท์': 'คอมเมนต์', 'คอมเมนท์': 'คอมเมนต์', 'ออฟฟิส': 'ออฟฟิศ', 'กราฟฟิก': 'กราฟิก',
      'เบรค': 'เบรก', 'โน๊ตบุ๊ค': 'โน้ตบุ๊ก', 'โน๊ต': 'โน้ต', 'แอพพลิเคชั่น': 'แอปพลิเคชัน', 'แอปพลิเคชั่น': 'แอปพลิเคชัน',
      'ดาวโหลด': 'ดาวน์โหลด', 'อัพเดท': 'อัปเดต', 'อัพเดต': 'อัปเดต', 'อัปเดท': 'อัปเดต', 'อัพโหลด': 'อัปโหลด', 'เซิฟเวอร์': 'เซิร์ฟเวอร์',
      'ซอฟท์แวร์': 'ซอฟต์แวร์', 'โพสท์': 'โพสต์', 'สเปรดชีท': 'สเปรดชีต', 'พรีเซนท์': 'พรีเซนต์', 'เปอร์เซนต์': 'เปอร์เซ็นต์',
      'อิเลคทรอนิกส์': 'อิเล็กทรอนิกส์', 'อิเล็คทรอนิกส์': 'อิเล็กทรอนิกส์', 'อิเลกทรอนิกส์': 'อิเล็กทรอนิกส์', 'ช็อคโกแลต': 'ช็อกโกแลต',
      'นะค่ะ': 'นะคะ', 'ไหมค่ะ': 'ไหมคะ', 'หรือเปล่าค่ะ': 'หรือเปล่าคะ', 'บรรยากาศ์': 'บรรยากาศ', 'สัมนา': 'สัมมนา', 'ผู้บริหาญ': 'ผู้บริหาร',
    };
    const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const MISSPELL_RE = new RegExp(Object.keys(MISSPELL).sort((a, b) => b.length - a.length).map(reEsc).join('|'), 'g');
    // กฎการเขียน: [ชื่อ, regex, ฟังก์ชันคำแนะนำ, คำอธิบาย]
    const RULES = [
      ['ไม้ยมก', /([^\s\n])ๆ/g, (m, a) => `${a} ๆ`, 'เว้นวรรคหน้าไม้ยมก (ๆ) ตามหลักราชบัณฑิตยสถาน'],
      ['ไม้ยมก', /ๆ([^\s\n.,)”"'])/g, (m, a) => `ๆ ${a}`, 'เว้นวรรคหลังไม้ยมก (ๆ)'],
      ['ฯลฯ', /([^\s\n])ฯลฯ/g, (m, a) => `${a} ฯลฯ`, 'เว้นวรรคหน้า ฯลฯ'],
      ['สระแอ', /เเ/g, () => 'แ', 'พิมพ์ "เ" สองตัวแทนสระ "แ" — ค้นหาและจัดเรียงข้อความจะผิด'],
      ['สระอำ', /ํา/g, () => 'ำ', 'นิคหิต + สระอา (มักมาจากการคัดลอก PDF) แทนสระอำ'],
      ['วรรณยุกต์ซ้ำ', /([่-๋])\1+/g, (m, a) => a, 'วรรณยุกต์ซ้ำกัน'],
      ['สระซ้ำ', /([ัิ-ฺ็])\1+/g, (m, a) => a, 'สระบน/ล่างซ้ำกัน'],
      ['เว้นวรรคซ้อน', / {2,}/g, () => ' ', 'เว้นวรรคติดกันหลายตัว'],
      ['ช่องว่างท้ายบรรทัด', / +(?=\n)/g, () => '', 'มีช่องว่างเกินที่ท้ายย่อหน้า'],
      ['ช่องว่างหน้าเครื่องหมาย', / +([,)\]])/g, (m, a) => a, 'ไม่ต้องเว้นวรรคหน้าเครื่องหมายนี้'],
      ['ห้ามตัดบรรทัด', /([0-9๐-๙]) (บาท|สตางค์|คน|ราย|วัน|เดือน|ปี|ชั่วโมง|นาที|แห่ง|ฉบับ|หน้า|ครั้ง|ชุด|เครื่อง|หลัง|กิโลเมตร|เมตร|ล้าน|เปอร์เซ็นต์|ข้อ|อัตรา|โครงการ)/g,
        (m, a, b) => `${a}\u00A0${b}`, 'ตัวเลขกับหน่วยอาจถูกตัดแยกคนละบรรทัด — ใช้เว้นวรรคห้ามตัดบรรทัด'],
    ];

    // ---------- ตรวจรูปแบบหนังสือราชการ ----------
    const MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
    const MONTHS_ABBR = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
    const MONTH_RE = MONTHS.join('|');
    const ABBR_RE = MONTHS_ABBR.map(reEsc).join('|');
    // เขียนตัวเลขตามแบบที่ใช้ในข้อความต้นฉบับ (เลขไทยหรืออารบิก)
    const sameDigits = (sample, n) => (/[๐-๙]/.test(sample) ? toThai(String(n)) : String(n));
    function thaiDateText(d, m, y, sample) {
      let year = +toArabic(String(y));
      if (year < 100) year += 2500;                       // ปี 2 หลักถือเป็น พ.ศ. เช่น 69 → 2569
      else if (year < 2400) year += 543;                  // ค.ศ. → พ.ศ.
      return `${sameDigits(sample, +toArabic(String(d)))} ${MONTHS[m - 1]} ${sameDigits(sample, year)}`;
    }
    const DATE_RULES = [
      [/(?<![0-9๐-๙/])([0-9๐-๙]{1,2})\/([0-9๐-๙]{1,2})\/([0-9๐-๙]{2,4})(?![0-9๐-๙/])/g, (m, d, mo, y) => {
        const mm = +toArabic(mo);
        return mm >= 1 && mm <= 12 && +toArabic(d) >= 1 && +toArabic(d) <= 31 ? thaiDateText(d, mm, y, m) : null;
      }, 'หนังสือราชการใช้วันที่แบบ “วัน เดือนเต็ม ปี พ.ศ.” เช่น ๒๙ กันยายน ๒๕๖๙'],
      [new RegExp(`(?<![0-9๐-๙])([0๐])([1-9๑-๙]) (${MONTH_RE})`, 'g'), (m, z, d, mo) => `${d} ${mo}`, 'วันที่ไม่ต้องมีเลขศูนย์นำหน้า'],
      [new RegExp(`(${MONTH_RE}) ((?:19|20|๑๙|๒๐)[0-9๐-๙]{2})(?![0-9๐-๙])`, 'g'), (m, mo, y) => `${mo} ${sameDigits(y, +toArabic(y) + 543)}`, 'ปีเป็น ค.ศ. — หนังสือราชการใช้ พ.ศ.'],
      [new RegExp(`([0-9๐-๙]{1,2}) (${ABBR_RE}) ?([0-9๐-๙]{2,4})`, 'g'), (m, d, ab, y) => thaiDateText(d, MONTHS_ABBR.indexOf(ab) + 1, y, m), 'ในหนังสือราชการควรเขียนชื่อเดือนเต็ม'],
    ];
    const mode = map => [...map.entries()].sort((a, b) => b[1].n - a[1].n)[0]?.[0];
    function scanFormat(text) {
      const found = [];
      const D = ed.settings().defaults;
      // วันที่
      for (const [re, fix, note] of DATE_RULES) {
        re.lastIndex = 0;
        for (let m = re.exec(text); m; m = re.exec(text)) {
          const suggest = fix(...m);
          if (suggest && suggest !== m[0]) found.push({ index: m.index, wrong: m[0], suggest, kind: 'วันที่', note });
        }
      }
      // ย่อหน้าเนื้อความ: ย่อหน้าบรรทัดแรกและระยะบรรทัดควรเท่ากันทั้งฉบับ
      const indents = new Map(), heights = new Map();
      const add = (map, key, line) => { const e = map.get(key) || { n: 0, lines: [] }; e.n++; e.lines.push(line); map.set(key, e); };
      for (const line of quill.getLines()) {
        if (line.statics.blotName !== 'block') continue;
        const len = line.length() - 1;
        if (len < 40) continue;                           // ข้ามบรรทัดสั้น เช่น หัวข้อ เรื่อง เรียน ลงชื่อ
        const f = line.formats();
        if ((f.align || D.align) === 'center' || f.marginleft) continue;
        const ind = f.textindent ?? D.indent;
        if (parseFloat(ind) > 0) add(indents, ind, line);
        add(heights, f.lineheight ?? D.lineHeight, line);
      }
      const uneven = (map, kind, attr, label) => {
        if (map.size < 2) return;
        const major = mode(map);
        for (const [val, e] of map) {
          if (val === major) continue;
          for (const line of e.lines) {
            const index = quill.getIndex(line);
            found.push({
              index, kind, select: { index, length: line.length() - 1 },
              note: `${label} ${val} ต่างจากย่อหน้าส่วนใหญ่ (${major}) — “${quill.getText(index, 24).trim()}…”`,
              apply: () => quill.formatLine(quill.getIndex(line), 1, attr, major, 'user'),
            });
          }
        }
      };
      uneven(indents, 'ย่อหน้าไม่เท่ากัน', 'textindent', 'ย่อหน้าบรรทัดแรก');
      uneven(heights, 'ระยะบรรทัดไม่เท่ากัน', 'lineheight', 'ระยะบรรทัด');
      // ขนาดและแบบอักษรของเนื้อความ (ไม่นับตัวหนาซึ่งมักเป็นหัวข้อ)
      let pos = 0;
      const odd = [];
      for (const op of quill.getContents().ops) {
        const len = typeof op.insert === 'string' ? op.insert.length : 1;
        const a = op.attributes || {};
        if (typeof op.insert === 'string' && op.insert.trim() && !a.bold && !a.table) {
          if (a.size && a.size !== D.size) odd.push({ index: pos, length: len, kind: 'ขนาดอักษร', note: `ขนาด ${a.size} ต่างจากเนื้อความ ${D.size}`, fmt: { size: false } });
          if (a.font && a.font !== D.font) odd.push({ index: pos, length: len, kind: 'แบบอักษร', note: `แบบอักษร ${a.font} ปนกับ ${D.font}`, fmt: { font: false } });
        }
        pos += len;
      }
      for (const o of odd) {
        found.push({
          index: o.index, kind: o.kind, select: { index: o.index, length: o.length },
          note: `${o.note} — “${quill.getText(o.index, Math.min(o.length, 24)).trim()}”`,
          apply: () => quill.formatText(o.index, o.length, o.fmt, 'user'),
        });
      }
      // คำขึ้นต้น–คำลงท้าย
      const open = /^(กราบเรียน|เรียน)[ \u00A0]/m.exec(text), close = /^\s*(ขอแสดงความนับถืออย่างยิ่ง|ขอแสดงความนับถือ)\s*$/m.exec(text);
      if (open && close) {
        const want = open[1] === 'กราบเรียน' ? 'ขอแสดงความนับถืออย่างยิ่ง' : 'ขอแสดงความนับถือ';
        if (close[1] !== want) {
          const at = close.index + close[0].indexOf(close[1]);
          found.push({ index: at, wrong: close[1], suggest: want, kind: 'คำขึ้นต้น–ลงท้าย', note: `ขึ้นต้นด้วย “${open[1]}” ควรลงท้ายด้วย “${want}”` });
        }
      }
      return found;
    }

    function scanOffline() {
      const text = docText(quill.getContents());
      const found = [];
      for (let m = (MISSPELL_RE.lastIndex = 0, MISSPELL_RE.exec(text)); m; m = MISSPELL_RE.exec(text)) {
        found.push({ index: m.index, wrong: m[0], suggest: MISSPELL[m[0]], kind: 'สะกด', note: `ที่ถูกต้องคือ “${MISSPELL[m[0]]}”` });
      }
      const allowBig = $('#allowBigSpace')?.checked;
      for (const [kind, re, fix, note] of RULES) {
        re.lastIndex = 0;
        for (let m = re.exec(text); m; m = re.exec(text)) {
          if (kind === 'เว้นวรรคซ้อน' && allowBig && m[0].length === 2) continue;
          found.push({ index: m.index, wrong: m[0], suggest: fix(...m), kind, note });
        }
      }
      found.push(...scanFormat(text));
      const thai = (text.match(/[๐-๙]/g) || []).length, arabic = (text.match(/[0-9]/g) || []).length;
      found.sort((a, b) => a.index - b.index);
      return { found, mixedDigits: thai && arabic ? { thai, arabic } : null };
    }
    // หาตำแหน่งปัจจุบันของรายการอีกครั้ง (ข้อความอาจถูกแก้ไปแล้ว) โดยเลือกตำแหน่งที่ใกล้ของเดิมที่สุด
    function locate(item) {
      const text = docText(quill.getContents());
      let best = -1;
      for (let i = text.indexOf(item.wrong); i !== -1; i = text.indexOf(item.wrong, i + 1)) {
        if (best === -1 || Math.abs(i - item.index) < Math.abs(best - item.index)) best = i;
      }
      return best;
    }
    function applyFix(item) {
      if (item.apply) { item.apply(); return true; }          // รายการที่แก้รูปแบบ (ไม่ได้แก้ข้อความ)
      const i = locate(item);
      if (i < 0) return false;
      const contents = quill.getContents();
      let change = new Delta().retain(i).delete(item.wrong.length);
      if (item.suggest) change = change.insert(item.suggest, attrsAt(contents, i));
      quill.updateContents(change, 'user');
      return true;
    }
    function selectItem(item) {
      if (item.select) { ed.useRange(item.select); return; }
      const i = locate(item);
      if (i < 0) { say('ไม่พบข้อความนี้แล้ว (อาจถูกแก้ไปแล้ว)'); return; }
      ed.useRange({ index: i, length: item.wrong.length });
      quill.scrollSelectionIntoView?.();
    }

    // ================= ผู้ช่วย AI (Claude) =================
    const AI_MODEL = 'claude-opus-5-5';
    const AI_MAX_CHARS = 30000;
    let apiKey = store.get(KEY.apiKey) || '';
    let Anthropic = null;
    // SDK ของ Anthropic: ใช้ไฟล์ที่ล็อกเวอร์ชันไว้ในโปรเจกต์ (vendor/) ไม่โหลดจาก CDN เพราะโค้ดที่โหลดมาจะรันในหน้าที่มีคีย์ AI ของผู้ใช้
    // ชื่อไฟล์มีเลขเวอร์ชัน (เปลี่ยนเวอร์ชันต้องแก้ที่นี่ และให้ build-single.mjs ตรวจว่าไฟล์ตรงกัน)
    const SDK_FILE = './vendor/anthropic-sdk-0.131.0.mjs';
    async function loadSdk() {
      if (Anthropic) return Anthropic;
      // ไฟล์เดี่ยวสำหรับส่งทางอีเมล: SDK ฝังมาในหน้า (เปิดแบบ file:// import ไฟล์ข้างเคียงไม่ได้) → โหลดผ่าน Blob
      const embedded = document.getElementById('sdk-embedded')?.textContent;
      if (embedded) {
        const url = URL.createObjectURL(new Blob([embedded], { type: 'text/javascript' }));
        // ถ้าหน้านี้ถูกเสิร์ฟจากเว็บที่มี CSP (ห้าม blob:) การโหลดจะล้มเหลว → ใช้ไฟล์ vendor/ ข้างเคียงแทน
        try { Anthropic = (await import(/* @vite-ignore */ url)).default; } catch { /* ลองไฟล์ข้างเคียงด้านล่าง */ } finally { URL.revokeObjectURL(url); }
      }
      if (!Anthropic) Anthropic = (await import(/* @vite-ignore */ SDK_FILE)).default;
      return Anthropic;
    }
    const SYSTEM = 'คุณเป็นผู้เชี่ยวชาญภาษาไทยและงานสารบรรณของหน่วยงานราชการไทย ยึดการสะกดตามพจนานุกรมฉบับราชบัณฑิตยสถาน '
      + 'หลักการเขียนคำทับศัพท์ และระเบียบสำนักนายกรัฐมนตรีว่าด้วยงานสารบรรณ ตอบเป็นภาษาไทย กระชับ และไม่เปลี่ยนสาระของต้นฉบับ';
    const TASKS = {
      check: {
        label: 'ตรวจคำผิด ไวยากรณ์ และการเว้นวรรค',
        prompt: 'ตรวจข้อความต่อไปนี้ แล้วระบุเฉพาะจุดที่ผิดจริง ได้แก่ คำสะกดผิด การใช้คำผิดความหมาย ไวยากรณ์ การเว้นวรรค และคำที่ไม่เหมาะกับหนังสือราชการ '
          + 'ในช่อง wrong ให้คัดลอกข้อความผิดจากต้นฉบับตรงทุกตัวอักษร (สั้นที่สุดที่ยังระบุตำแหน่งได้) และ suggest คือข้อความที่ใช้แทน ถ้าไม่มีจุดผิดให้ส่ง items ว่าง',
        schema: {
          type: 'object', additionalProperties: false, required: ['items'],
          properties: {
            items: {
              type: 'array',
              items: {
                type: 'object', additionalProperties: false, required: ['wrong', 'suggest', 'kind', 'reason'],
                properties: {
                  wrong: { type: 'string' },
                  suggest: { type: 'string' },
                  kind: { type: 'string', enum: ['สะกด', 'ใช้คำ', 'ไวยากรณ์', 'เว้นวรรค', 'ภาษาราชการ'] },
                  reason: { type: 'string' },
                },
              },
            },
          },
        },
      },
      formal: {
        label: 'เรียบเรียงเป็นภาษาราชการ',
        prompt: 'เรียบเรียงข้อความต่อไปนี้ใหม่เป็นภาษาหนังสือราชการที่สุภาพ กระชับ ถูกต้อง คงสาระ ตัวเลข ชื่อเฉพาะ และการแบ่งย่อหน้าเดิม (คั่นย่อหน้าด้วยบรรทัดใหม่) และอธิบายสั้น ๆ ว่าปรับอะไรบ้าง',
        schema: {
          type: 'object', additionalProperties: false, required: ['rewritten', 'notes'],
          properties: { rewritten: { type: 'string' }, notes: { type: 'string' } },
        },
      },
      layout: {
        label: 'วางแผนจัดหน้าให้สอดคล้องกัน',
        prompt: 'ต่อไปนี้คือรายการย่อหน้าของหนังสือราชการในรูป JSON ที่วัดจากหน้าจอจริง '
          + '(page = หน้า, n = ลำดับย่อหน้า, role = บทบาทที่ระบบเดา, text = ต้นข้อความ, formats = ค่าที่ตั้งไว้ ถ้าไม่มีใช้ standard, ls = ช่องไฟ em ปัจจุบัน). '
          + 'metrics: lines = จำนวนบรรทัด, stretch = ระยะที่ตัวอักษรถูกยืดเพิ่มต่อตัว (em) ในบรรทัดที่ยืดมากที่สุด จากการจัดเสมอหน้าหลังแบบกระจายระหว่างตัวอักษร (เกิน 0.08 = ห่างผิดสังเกต), '
          + 'stretchLine = บรรทัดที่ยืดมากที่สุด, stretchFix = ช่องไฟ (em) ที่ระบบทดลองแล้วว่าลดการยืดได้โดยไม่เพิ่มบรรทัด, '
          + 'lastFill = ความยาวบรรทัดสุดท้ายเทียบความกว้าง (ต่ำกว่า 0.2 = มีคำโดด), orphanFix = ช่องไฟ (em) ที่ระบบทดลองแล้วว่าดึงคำโดดขึ้นบรรทัดบนได้, '
          + 'badBreaks = จุดตัดบรรทัดที่ผิดหลัก (at = ท้ายบรรทัด|ต้นบรรทัดถัดไป, phrase = วลีที่ผูกด้วยเว้นวรรคห้ามตัดได้, join = คำที่ถูกตัดกลางคำ). '
          + 'nobreakDictionary = คำห้ามตัดที่ผู้ใช้กำหนด (ระบบผูกด้วย Word Joiner ให้ได้).\n'
          + 'ให้วิเคราะห์โดยให้น้ำหนักมากที่สุดตามลำดับนี้:\n'
          + '1) การตัดคำภาษาไทยท้ายบรรทัด: ห้ามขึ้นบรรทัดใหม่ด้วย ๆ ฯ สระหรือวรรณยุกต์ ห้ามแยกตัวเลขกับหน่วย คำนำหน้ากับชื่อ ชื่อกับนามสกุล เลขที่หนังสือ วันเดือนปี '
          + 'และห้ามตัดกลางคำประสม ชื่อหน่วยงาน ชื่อคน (เช่น ผู้อำนวย⏎การ) — แก้ด้วย bind (วลีที่มีเว้นวรรค ผูกด้วยเว้นวรรคห้ามตัด) '
          + 'หรือ nobreak (คำไม่มีเว้นวรรคที่ต้องอยู่บรรทัดเดียวกัน ระบบจะผูกด้วย Word Joiner) ทั้งสองอย่างต้องปรากฏในข้อความตรงทุกตัวอักษร.\n'
          + '2) การกระจายตัวอักษรภาษาไทยให้สวยงาม: การจัดเสมอหน้าหลังกระจายช่องว่างระหว่างตัวอักษร (text-justify: inter-character) ย่อหน้าที่ stretch สูงหรือมีคำโดดบรรทัดสุดท้าย '
          + 'ให้ปรับ letterspacing เล็กน้อย (ระหว่าง -0.03em ถึง +0.03em ใช้ stretchFix/orphanFix เป็นหลักถ้ามี) หรือพิจารณา distribute/justify/left ให้เหมาะกับบทบาท '
          + 'และให้ย่อหน้าเนื้อความใช้ช่องไฟใกล้เคียงกันทั้งฉบับ.\n'
          + '3) ระยะบรรทัด: เนื้อความทุกย่อหน้าใช้ระยะบรรทัดเดียวกันตาม standard ส่วนหัว รายการ และลงชื่อใช้ค่าที่สอดคล้องกัน และใช้ spacebefore/spaceafter แยกส่วนแทนบรรทัดว่างเมื่อเหมาะสม.\n'
          + 'เรื่องอื่น (ย่อหน้าบรรทัดแรก กั้นซ้าย การจัดแนวตามบทบาท) ปรับให้ถูกระเบียบงานสารบรรณเป็นลำดับรอง. '
          + 'เขียน plan สั้น ๆ เป็นข้อ ๆ ตามสามหัวข้อนี้ และใส่ใน items เฉพาะย่อหน้าที่ควรเปลี่ยน ใช้ null กับค่าที่ไม่เปลี่ยน. '
          + 'ความยาวใช้ cm หรือ pt (เช่น "2.5cm", "6pt"), ระยะบรรทัดใช้ % (เช่น "100%"), letterspacing ใช้ em (เช่น "-0.01em" หรือ "0em" = ปกติ), '
          + 'align เลือกจาก left center right justify distribute. ใน reason ให้บอกว่าแก้ปัญหาข้อไหน (ตัดคำ/กระจายตัวอักษร/ระยะบรรทัด). ห้ามแก้ถ้อยคำ',
        schema: {
          type: 'object', additionalProperties: false, required: ['plan', 'items'],
          properties: {
            plan: { type: 'string' },
            items: {
              type: 'array',
              items: {
                type: 'object', additionalProperties: false,
                required: ['page', 'n', 'role', 'align', 'textindent', 'marginleft', 'lineheight', 'spacebefore', 'spaceafter', 'letterspacing', 'bind', 'nobreak', 'reason'],
                properties: {
                  page: { type: 'integer' }, n: { type: 'integer' }, role: { type: 'string' },
                  align: { anyOf: [{ type: 'string', enum: ['left', 'center', 'right', 'justify', 'distribute'] }, { type: 'null' }] },
                  textindent: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  marginleft: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  lineheight: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  spacebefore: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  spaceafter: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  letterspacing: { anyOf: [{ type: 'string' }, { type: 'null' }] },
                  bind: { type: 'array', items: { type: 'string' } },
                  nobreak: { type: 'array', items: { type: 'string' } },
                  reason: { type: 'string' },
                },
              },
            },
          },
        },
      },
      rewrite: {
        label: 'เรียบเรียงภาษาราชการรายย่อหน้า',
        prompt: 'ต่อไปนี้คือย่อหน้าของหนังสือราชการในรูป JSON (n = ลำดับย่อหน้า, text = ข้อความทั้งย่อหน้า). '
          + 'เรียบเรียงเฉพาะย่อหน้าที่ถ้อยคำไม่เหมาะสมหรือไม่เป็นภาษาหนังสือราชการ ให้เป็นภาษาราชการที่สุภาพ กระชับ ถูกต้องตามหลักภาษา '
          + 'โดยต้องคงสาระ ข้อเท็จจริง วันที่ จำนวนเงิน ชื่อบุคคล ชื่อหน่วยงาน และ**ตัวเลขทุกตัว**ไว้เหมือนเดิมทุกตัวอักษร ห้ามเพิ่มข้อมูลใหม่ ห้ามรวมหรือแยกย่อหน้า. '
          + 'ย่อหน้าที่ดีอยู่แล้วไม่ต้องใส่ใน items. text ที่ส่งกลับต้องเป็นย่อหน้าเดียว ไม่มีการขึ้นบรรทัดใหม่ และ reason อธิบายสั้น ๆ ว่าปรับอะไร',
        schema: {
          type: 'object', additionalProperties: false, required: ['items'],
          properties: {
            items: {
              type: 'array',
              items: {
                type: 'object', additionalProperties: false, required: ['n', 'text', 'reason'],
                properties: { n: { type: 'integer' }, text: { type: 'string' }, reason: { type: 'string' } },
              },
            },
          },
        },
      },
      audit: {
        label: 'ตรวจโครงสร้างและความสอดคล้อง',
        prompt: 'ตรวจหนังสือราชการต่อไปนี้ (แต่ละหน้าคั่นด้วยบรรทัด ===== หน้า N =====) เพื่อหาข้อบกพร่องที่ผู้ตรวจต้องรู้ ได้แก่ '
          + '1) ความสอดคล้องของข้อมูล เช่น วันที่ในส่วนหัวกับเนื้อความไม่ตรงกัน จำนวนเงินตัวเลขกับตัวอักษรไม่ตรงกัน ชื่อตำแหน่งหรือชื่อหน่วยงานสะกดไม่เหมือนกันในฉบับ ตัวเลขข้อไม่ต่อเนื่อง '
          + '2) โครงสร้างหนังสือราชการ เช่น ขาดเรื่อง เรียน อ้างถึง ลงชื่อ คำขึ้นต้นกับคำลงท้ายไม่เข้าคู่ '
          + '3) ถ้อยคำที่ไม่เหมาะกับหนังสือราชการ. รายงานเฉพาะที่พบจริง ไม่ต้องแก้ไขข้อความ ถ้าไม่พบให้ notes ว่าง. summary คือสรุปคุณภาพโดยรวม 1–2 ประโยค. where ระบุหน้าและตำแหน่งโดยย่อ',
        schema: {
          type: 'object', additionalProperties: false, required: ['summary', 'notes'],
          properties: {
            summary: { type: 'string' },
            notes: {
              type: 'array',
              items: {
                type: 'object', additionalProperties: false, required: ['severity', 'where', 'issue', 'suggestion'],
                properties: { severity: { type: 'string', enum: ['สูง', 'กลาง', 'ต่ำ'] }, where: { type: 'string' }, issue: { type: 'string' }, suggestion: { type: 'string' } },
              },
            },
          },
        },
      },
      summary: {
        label: 'สรุปใจความสำคัญ',
        prompt: 'สรุปใจความสำคัญของข้อความต่อไปนี้เป็นข้อ ๆ ไม่เกิน 5 ข้อ แต่ละข้อสั้น กระชับ',
        schema: {
          type: 'object', additionalProperties: false, required: ['points'],
          properties: { points: { type: 'array', items: { type: 'string' } } },
        },
      },
      spacing: {
        label: 'วิเคราะห์ช่องไฟตัวอักษร',
        prompt: 'ต่อไปนี้คือข้อมูลย่อหน้าของหนังสือราชการภาษาไทยในรูป JSON ที่วัดจากหน้าจอจริง (n = ลำดับย่อหน้า, ls = ช่องไฟปัจจุบันเป็น em หรือ null ถ้าปนกัน, '
          + 'metrics.stretch = ระยะที่ตัวอักษรถูกยืดเพิ่มต่อตัวเมื่อจัดเสมอหน้าหลังในบรรทัดที่ยืดมากที่สุด, stretchFix = ช่องไฟที่ระบบทดลองแล้วว่าลดการยืดได้โดยไม่เพิ่มจำนวนบรรทัด, '
          + 'lastFill = ความยาวบรรทัดสุดท้ายเทียบความกว้าง, orphanFix = ช่องไฟที่ทดลองแล้วว่าดึงคำโดดกลับขึ้นบรรทัดบน) และ focus = รายการ n ที่ผู้ใช้ต้องการให้วิเคราะห์ '
          + '(ถ้า focus ว่าง = ทุกย่อหน้า). ให้วิเคราะห์ช่องไฟตัวอักษรเฉพาะย่อหน้าใน focus ให้สวยงามตามหลักการจัดหน้าภาษาไทย: ลดช่องว่างที่ถูกยืดจนตัวอักษรห่างผิดปกติ, '
          + 'ไม่ให้สระ/วรรณยุกต์ที่ซ้อนกันชิดหรือห่างเกินไป, ให้ย่อหน้าเนื้อความที่ใช้ฟอนต์เดียวกันมีช่องไฟใกล้เคียงกัน, และไม่ให้เกิดคำโดดท้ายย่อหน้า '
          + 'ค่าที่เสนอต้องอยู่ระหว่าง -0.03em ถึง +0.05em (ใช้ stretchFix/orphanFix เป็นหลักถ้ามี) และ "0em" = ปกติ ใส่เฉพาะย่อหน้าที่ควรเปลี่ยนจริง '
          + 'summary = สรุปการวิเคราะห์สั้น ๆ 1-3 ประโยคเป็นภาษาไทย reason = เหตุผลสั้น ๆ ต่อย่อหน้า',
        schema: {
          type: 'object', additionalProperties: false, required: ['summary', 'items'],
          properties: {
            summary: { type: 'string' },
            items: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['n', 'letterspacing', 'reason'], properties: { n: { type: 'integer' }, letterspacing: { type: 'string' }, reason: { type: 'string' } } } },
          },
        },
      },
    };
    // ผู้ให้บริการ AI: Claude ใช้ SDK ทางการของ Anthropic ส่วนเจ้าอื่นเรียก REST API ของแต่ละเจ้า
    // ชื่อรุ่นของ OpenAI/Gemini/เซิร์ฟเวอร์อื่นแก้ได้ในแผง เพราะแต่ละเจ้าเปลี่ยนรุ่นบ่อย
    const PROVIDERS = {
      claude: { label: 'Claude (Anthropic)', keyHint: 'Anthropic API key (sk-ant-…)', model: AI_MODEL, fixedModel: true },
      openai: { label: 'ChatGPT (OpenAI)', keyHint: 'OpenAI API key (sk-…)', model: 'gpt-4.1-mini' },
      gemini: { label: 'Gemini (Google)', keyHint: 'Google AI Studio API key', model: 'gemini-2.5-flash' },
      custom: { label: 'เซิร์ฟเวอร์แบบ OpenAI-compatible (Ollama, Typhoon ฯลฯ)', keyHint: 'API key (ถ้ามี)', model: 'llama3.1', baseUrl: 'http://localhost:11434/v1', keyOptional: true },
    };
    const aiCfg = (() => { try { return JSON.parse(store.get(KEY.aiCfg) || '{}') || {}; } catch { return {}; } })();
    aiCfg.models ||= {};
    let provider = PROVIDERS[aiCfg.provider] ? aiCfg.provider : 'claude';
    const modelOf = p => (PROVIDERS[p].fixedModel ? PROVIDERS[p].model : aiCfg.models?.[p] || PROVIDERS[p].model);
    const baseUrlOf = () => (aiCfg.baseUrl || PROVIDERS.custom.baseUrl).replace(/\/+$/, '');
    const keyStoreKey = p => `${KEY.apiKey}:${p}`;
    const keys = {};
    for (const p of Object.keys(PROVIDERS)) keys[p] = store.get(keyStoreKey(p)) || '';
    if (!keys.claude && apiKey) keys.claude = apiKey;           // ย้ายคีย์ Claude ที่เคยจำไว้แบบเก่า
    const isLocalUrl = u => { try { return ['localhost', '127.0.0.1', '[::1]'].includes(new URL(u).hostname); } catch { return false; } };
    const staysLocal = () => provider === 'custom' && isLocalUrl(baseUrlOf());

    class HttpError extends Error {
      constructor(status, body) { super(`HTTP ${status}`); this.status = status; this.body = body; }
    }
    // อ่าน JSON จากคำตอบแบบผ่อนปรน (บางรุ่นใส่ ```json หรือข้อความนำหน้ามา)
    function parseJsonLoose(text) {
      const t = String(text || '').replace(/```(?:json)?/gi, '').trim();
      try { return JSON.parse(t); } catch { /* ลองตัดเฉพาะวัตถุ JSON */ }
      const a = t.indexOf('{'), b = t.lastIndexOf('}');
      if (a >= 0 && b > a) return JSON.parse(t.slice(a, b + 1));
      throw new SyntaxError('no json');
    }
    const jsonInstruction = schema => `\n\nตอบเป็น JSON อย่างเดียว ตามโครงสร้าง JSON Schema นี้:\n${JSON.stringify(schema)}`;
    async function postJson(url, headers, body) {
      const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json', ...headers }, body: JSON.stringify(body) });
      if (!res.ok) throw new HttpError(res.status, await res.text().catch(() => ''));
      return res.json();
    }
    async function askOpenAiLike(url, key, model, task, userText, jsonMode) {
      const data = await postJson(url, key ? { Authorization: `Bearer ${key}` } : {}, {
        model,
        messages: [
          { role: 'system', content: SYSTEM + jsonInstruction(task.schema) },
          { role: 'user', content: userText },
        ],
        ...(jsonMode ? { response_format: { type: 'json_object' } } : {}),
      });
      if (data.choices?.[0]?.finish_reason === 'length') throw new Error('ข้อความยาวเกินกว่าที่ AI ตอบได้ครบ — ลองเลือกทีละส่วน');
      return parseJsonLoose(data.choices?.[0]?.message?.content);
    }
    async function askGemini(key, model, task, userText) {
      const data = await postJson(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:generateContent`, { 'x-goog-api-key': key }, {
        systemInstruction: { parts: [{ text: SYSTEM + jsonInstruction(task.schema) }] },
        contents: [{ role: 'user', parts: [{ text: userText }] }],
        generationConfig: { responseMimeType: 'application/json' },
      });
      const cand = data.candidates?.[0];
      if (!cand) throw new Error('Gemini ไม่ตอบกลับ' + (data.promptFeedback?.blockReason ? ` (ถูกบล็อก: ${data.promptFeedback.blockReason})` : ''));
      if (cand.finishReason === 'MAX_TOKENS') throw new Error('ข้อความยาวเกินกว่าที่ AI ตอบได้ครบ — ลองเลือกทีละส่วน');
      return parseJsonLoose((cand.content?.parts || []).map(p => p.text || '').join(''));
    }
    async function askAi(taskKey, text) {
      const task = TASKS[taskKey];
      const userText = `${task.prompt}\n\n<ข้อความ>\n${text}\n</ข้อความ>`;
      if (provider === 'openai') return askOpenAiLike('https://api.openai.com/v1/chat/completions', keys.openai, modelOf('openai'), task, userText, true);
      if (provider === 'gemini') return askGemini(keys.gemini, modelOf('gemini'), task, userText);
      if (provider === 'custom') return askOpenAiLike(`${baseUrlOf()}/chat/completions`, keys.custom, modelOf('custom'), task, userText, false);
      return askClaude(task, text);
    }
    async function askClaude(task, text) {
      const Sdk = await loadSdk();
      const client = new Sdk({ apiKey: keys.claude, dangerouslyAllowBrowser: true });
      const response = await client.beta.messages.create({
        model: AI_MODEL,
        max_tokens: 16000,
        betas: ['server-side-fallback-2026-07-01'],
        fallbacks: 'default',
        system: SYSTEM,
        output_config: { effort: 'medium', format: { type: 'json_schema', schema: task.schema } },
        messages: [{ role: 'user', content: `${task.prompt}\n\n<ข้อความ>\n${text}\n</ข้อความ>` }],
      });
      if (response.stop_reason === 'refusal') throw new Error('AI ปฏิเสธคำขอนี้' + (response.stop_details?.explanation ? `: ${response.stop_details.explanation}` : ''));
      if (response.stop_reason === 'max_tokens') throw new Error('ข้อความยาวเกินกว่าที่ AI ตอบได้ครบ — ลองเลือกทีละส่วน');
      const out = response.content.filter(b => b.type === 'text').map(b => b.text).join('');
      return JSON.parse(out);
    }
    function aiErrorText(err) {
      const A = Anthropic;
      if (A && err instanceof A.AuthenticationError) return 'API key ไม่ถูกต้อง';
      if (A && err instanceof A.PermissionDeniedError) return 'API key นี้ไม่มีสิทธิ์ใช้โมเดลนี้';
      if (A && err instanceof A.RateLimitError) return 'ใช้งานถี่เกินไป — รอสักครู่แล้วลองใหม่';
      if (A && err instanceof A.APIConnectionError) return 'เชื่อมต่อ Anthropic ไม่ได้ — ตรวจอินเทอร์เน็ต';
      if (A && err instanceof A.APIError) return `ระบบ AI ตอบกลับผิดพลาด (${err.status ?? '-'}) ${err.message}`;
      if (err instanceof HttpError) {
        if (err.status === 401 || err.status === 403) return `API key ไม่ถูกต้องหรือไม่มีสิทธิ์ (${err.status})`;
        if (err.status === 404) return `ไม่พบรุ่น “${modelOf(provider)}” หรือที่อยู่เซิร์ฟเวอร์ไม่ถูกต้อง — ตรวจชื่อรุ่น`;
        if (err.status === 429) return 'ใช้งานถี่เกินไปหรือโควตาหมด — รอสักครู่แล้วลองใหม่';
        return `ระบบ AI ตอบกลับผิดพลาด (${err.status}) ${String(err.body).slice(0, 200)}`;
      }
      if (err instanceof SyntaxError) return 'อ่านคำตอบของ AI ไม่ได้ — ลองใหม่ หรือเปลี่ยนรุ่นที่ตอบเป็น JSON ได้';
      if (err instanceof TypeError && provider === 'custom') return 'เชื่อมต่อเซิร์ฟเวอร์ไม่ได้ — ตรวจว่าเปิดเซิร์ฟเวอร์อยู่ และอนุญาต CORS แล้ว (Ollama: ตั้งค่า OLLAMA_ORIGINS=*)';
      if (err instanceof TypeError) return 'เชื่อมต่อไม่ได้ — ตรวจอินเทอร์เน็ต';
      return err?.message || String(err);
    }

    // ================= ธีม =================
    const THEMES = {
      white: { label: 'ขาว (ค่าเริ่มต้น)', paper: '#ffffff', ink: '#000000', page: '#eef0f3' },
      cream: { label: 'ครีมถนอมสายตา', paper: '#fbf4e2', ink: '#2b2620', page: '#e8e0cc' },
      green: { label: 'เขียวใบชา', paper: '#edf5e8', ink: '#1e2a1c', page: '#dbe6d4' },
      blue: { label: 'ฟ้านุ่ม', paper: '#eef3f9', ink: '#1b2430', page: '#dce4ee' },
      gray: { label: 'เทาลดแสง', paper: '#eceae6', ink: '#222222', page: '#d7d5d0' },
      night: { label: 'กลางคืน', paper: '#23272e', ink: '#e3e3e3', page: '#16191d' },
    };
    const CHROME_LIGHT = {
      panel: '#ffffff', line: '#dcdfe4', 'line-strong': '#b9bec6',
      ink: '#1f2328', muted: '#5f6b7a', icon: '#454545',
      hover: '#e9edf2', press: '#dfe6ef', 'press-line': '#aeb8c5',
      ruler: '#d6d6d6', 'ruler-scale': '#f1f1f1', 'ruler-ink': '#5a5a5a',
    };
    const CHROME_NIGHT = {
      panel: '#1c2026', line: '#2e3440', 'line-strong': '#434c5e',
      ink: '#e6edf3', muted: '#94a3b8', icon: '#cbd5e1',
      hover: '#272d37', press: '#2f394a', 'press-line': '#52627a',
      ruler: '#252a33', 'ruler-scale': '#1c2026', 'ruler-ink': '#94a3b8',
    };
    function applyTheme(key, warmth) {
      const t = THEMES[key] || THEMES.white;
      const isNight = key === 'night';
      const chrome = isNight ? CHROME_NIGHT : CHROME_LIGHT;
      const root = document.documentElement.style;
      root.setProperty('color-scheme', isNight ? 'dark' : 'light');
      for (const [k, v] of Object.entries(chrome)) root.setProperty(`--${k}`, v);
      root.setProperty('--paper', t.paper);
      root.setProperty('--paper-ink', t.ink);
      root.setProperty('--page', t.page);
      document.body.classList.toggle('theme-night', isNight);
      const edBox = $('.editor-box');
      if (edBox) edBox.style.filter = warmth > 0 ? `sepia(${warmth}%)` : '';
      for (const b of $$('.tt-theme')) b.setAttribute('aria-checked', String(b.dataset.theme === key));
    }

    // ================= แผงเครื่องมือ =================
    const css = document.createElement('style');
    css.textContent = `
.tools{position:fixed;top:0;right:0;bottom:0;z-index:30;width:360px;max-width:100vw;display:flex;flex-direction:column;background:var(--panel);color:var(--ink);border-left:1px solid var(--line);box-shadow:-4px 0 18px rgba(20,30,50,.12);font-size:13px;transition:background .18s,color .18s,border-color .18s}
.tools[hidden]{display:none}
body.tools-open .topbar,body.tools-open .desk,body.tools-open .statusbar{margin-right:360px}
@media (max-width:1100px){body.tools-open .topbar,body.tools-open .desk,body.tools-open .statusbar{margin-right:0}}
.tools-head{display:flex;flex-wrap:wrap;gap:6px;align-items:center;justify-content:space-between;padding:10px 12px;border-bottom:1px solid var(--line)}
.tools-head h2{margin:0;font-size:15px}
.tools-x{border:0;background:none;font-size:20px;line-height:1;cursor:pointer;color:var(--muted);padding:2px 6px;border-radius:5px;transition:background .12s,color .12s}
.tools-x:hover{background:var(--hover);color:var(--ink)}
.tools-nav{display:flex;flex-direction:column;background:#f8fafc;border-bottom:1px solid var(--line)}
.tools-groups{display:grid;grid-template-columns:repeat(4,1fr);gap:4px;padding:6px 8px;background:#edf2f7;border-bottom:1px solid var(--line)}
.tgroup-btn{display:inline-flex;align-items:center;justify-content:center;gap:4px;padding:6px 2px;border:1px solid #d1d5db;border-radius:6px;background:#fff;color:#4b5563;font:inherit;font-size:12px;font-weight:500;cursor:pointer;transition:all .12s}
.tgroup-btn:hover{background:#f1f5f9;color:var(--ink);border-color:#9ca3af}
.tgroup-btn[aria-selected="true"]{background:var(--accent);color:#fff;border-color:var(--accent);font-weight:600;box-shadow:0 1px 3px rgba(30,79,138,.28)}
.tgroup-btn .grp-icon{font-size:12.5px;line-height:1}
.tools-subtabs{display:flex;flex-wrap:wrap;gap:3px;padding:6px 8px 0;background:#fff;border-bottom:1px solid var(--line)}
.tools-tabs button,.tsub-btn{display:inline-flex;align-items:center;gap:6px;padding:6px 11px;border:1px solid transparent;border-bottom:2px solid transparent;border-radius:6px 6px 0 0;background:none;color:#4b5563;cursor:pointer;font:inherit;font-size:12px;transition:all .15s;white-space:nowrap}
.tsub-btn .tab-dot{width:7px;height:7px;border-radius:50%;background:var(--tab-color,#2563eb);opacity:.7;flex:none;transition:transform .12s,opacity .12s}
.tools-tabs button:hover,.tsub-btn:hover{background:rgba(0,0,0,.03);color:var(--tab-color,var(--ink))}
.tsub-btn:hover .tab-dot{opacity:1;transform:scale(1.25)}
.tools-tabs button[aria-selected="true"],.tsub-btn[aria-selected="true"]{background:var(--tab-bg,#fff);border-color:var(--tab-bd,var(--line));border-bottom-color:var(--tab-color,var(--accent));border-bottom-width:2px;color:var(--tab-color,var(--ink));font-weight:600;margin-bottom:-1px}
.tsub-btn[aria-selected="true"] .tab-dot{opacity:1;box-shadow:0 0 0 2px rgba(255,255,255,.9)}

.tools-nav[data-active-group="text"] .tsub-btn:not([data-group="text"]),
.tools-nav[data-active-group="format"] .tsub-btn:not([data-group="format"]),
.tools-nav[data-active-group="audit"] .tsub-btn:not([data-group="audit"]),
.tools-nav[data-active-group="file"] .tsub-btn:not([data-group="file"]){display:none!important}

/* Distinct color palette for each sub-tab (แท็บย่อยใช้คนละสี) */
.tsub-btn[data-tab="num"]{--tab-color:#1d4ed8;--tab-bg:#eff6ff;--tab-bd:#bfdbfe}
.tsub-btn[data-tab="find"]{--tab-color:#0891b2;--tab-bg:#ecfeff;--tab-bd:#a5f3fc}
.tsub-btn[data-tab="phrase"]{--tab-color:#d97706;--tab-bg:#fffbeb;--tab-bd:#fde68a}
.tsub-btn[data-tab="nobreak"]{--tab-color:#7c3aed;--tab-bg:#f5f3ff;--tab-bd:#ddd6fe}

.tsub-btn[data-tab="layout"]{--tab-color:#059669;--tab-bg:#ecfdf5;--tab-bd:#a7f3d0}
.tsub-btn[data-tab="style"]{--tab-color:#4f46e5;--tab-bg:#eef2ff;--tab-bd:#c7d2fe}
.tsub-btn[data-tab="theme"]{--tab-color:#e11d48;--tab-bg:#fff1f2;--tab-bd:#fecdd3}

.tsub-btn[data-tab="auto"]{--tab-color:#ea580c;--tab-bg:#fff7ed;--tab-bd:#fed7aa}
.tsub-btn[data-tab="check"]{--tab-color:#dc2626;--tab-bg:#fef2f2;--tab-bd:#fca5a5}
.tsub-btn[data-tab="ai"]{--tab-color:#9333ea;--tab-bg:#faf5ff;--tab-bd:#e9d5ff}

.tsub-btn[data-tab="file"]{--tab-color:#475569;--tab-bg:#f8fafc;--tab-bd:#cbd5e1}
.tsub-btn[data-tab="paste"]{--tab-color:#0d9488;--tab-bg:#f0fdfa;--tab-bd:#99f6e4}
.tsub-btn[data-tab="cloud"]{--tab-color:#2563eb;--tab-bg:#eff6ff;--tab-bd:#bfdbfe}

/* Cloud panel styles */
.cloud-user[hidden],#cloudFolderBox[hidden],#cloudLoginPrompt[hidden]{display:none!important}
.cloud-user{display:flex;align-items:center;gap:10px;padding:10px 12px;border:1px solid var(--line);border-radius:8px;background:#f8fafc;margin-bottom:10px}
.cloud-user img{width:36px;height:36px;border-radius:50%;border:2px solid #e2e8f0;flex:none}
.cloud-user .cloud-name{flex:1;min-width:0;overflow:hidden}
.cloud-user .cloud-name strong{display:block;font-size:13px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cloud-user .cloud-name small{display:block;font-size:11px;color:var(--muted);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cloud-folder-box{background:#f0fdf4;border:1px solid #bbf7d0;color:#14532d;border-radius:8px;padding:8px 10px;margin:8px 0;font-size:12px;display:flex;align-items:center;justify-content:space-between;gap:8px}
.cloud-folder-box a{color:#0369a1;font-weight:600;text-decoration:none}
.cloud-folder-box a:hover{text-decoration:underline}
.cloud-guide-box{margin-top:8px;padding:8px 10px;background:#f8fafc;border:1px solid #e2e8f0;border-radius:7px;font-size:11.5px;line-height:1.55;color:#334155}
.cloud-guide-box strong{color:#0f172a}
.cloud-guide-box a{color:#2563eb}
.cloud-guide-box code{background:#e2e8f0;padding:2px 6px;border-radius:4px;font-weight:600;display:inline-block;margin-top:2px}
.cloud-login-btn{width:100%;height:38px;display:flex;align-items:center;justify-content:center;gap:8px;border:1px solid #dadce0;border-radius:8px;background:#fff;cursor:pointer;font:500 13px/1 inherit;color:#3c4043;transition:all .15s}
.cloud-login-btn:hover{background:#f7f8f8;box-shadow:0 1px 3px rgba(0,0,0,.1)}
.cloud-login-btn svg{width:18px;height:18px;flex:none}
.cloud-status{display:flex;flex-wrap:wrap;align-items:center;gap:6px 8px;padding:7px 10px;border-radius:7px;font-size:12px;margin:6px 0}
.cloud-status.saving{background:#fef3c7;color:#92400e}
.cloud-status.saved{background:#d1fae5;color:#065f46}
.cloud-status.error{background:#fee2e2;color:#991b1b}
.cloud-status.synced{background:#dbeafe;color:#1e40af}
.cloud-status .tbtn{height:26px;padding:0 8px;font-size:11.5px}
.cloud-doc-list{list-style:none;margin:8px 0 0;padding:0}
.cloud-doc-list li{display:flex;align-items:center;gap:8px;padding:8px 10px;border:1px solid var(--line);border-radius:8px;margin-bottom:6px;font-size:12.5px;cursor:pointer;transition:background .15s,border-color .15s,box-shadow .15s}
.cloud-doc-list li:hover{background:var(--hover);border-color:var(--line-strong);box-shadow:0 1px 4px rgba(15,23,42,.06)}
.cloud-doc-list li.current{border-color:var(--accent);background:#eff6ff}
.cloud-doc-list .doc-name{flex:1;min-width:0;font-weight:500;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.cloud-doc-list .doc-time{color:var(--muted);font-size:11px;flex:none;white-space:nowrap}
.cloud-doc-list .doc-acts{display:flex;gap:3px;flex:none}
.cloud-doc-list .doc-acts button{width:24px;height:24px;border:1px solid var(--line);border-radius:5px;background:#fff;cursor:pointer;font-size:13px;display:flex;align-items:center;justify-content:center;transition:all .12s}
.cloud-doc-list .doc-acts button:hover{background:var(--hover);border-color:var(--line-strong)}
.cloud-doc-list .doc-shared{font-size:10px;padding:1px 6px;border-radius:4px;background:#dbeafe;color:#1e40af;font-weight:600;flex:none}

/* Collapsible folds styling (ย่อส่วนที่ไม่จำเป็นลงเพื่อประหยัดพื้นที่) */
.tools-fold{margin:10px 0;border:1px solid var(--line);border-radius:8px;background:#fafbfc;overflow:hidden;transition:border-color .15s,box-shadow .15s,background .15s}
.tools-fold:hover{border-color:var(--line-strong)}
.tools-fold[open]{background:#fff;border-color:var(--line-strong);box-shadow:0 1px 4px rgba(0,0,0,.05)}
.tools-fold summary{display:flex;align-items:center;gap:6px;padding:8px 10px;font-size:12.5px;font-weight:600;color:#374151;cursor:pointer;user-select:none;background:#f3f4f6;border-radius:7px;transition:background .12s,color .12s}
.tools-fold[open] summary{background:#f8fafc;border-bottom:1px solid var(--line);border-radius:7px 7px 0 0}
.tools-fold summary:hover{background:#e5e7eb}
.tools-fold .fold-body{padding:10px}
.tools-fold summary::-webkit-details-marker{display:none}
.tools-fold summary::after{content:"▾";margin-left:auto;font-size:12px;color:var(--muted);transition:transform .2s ease}
.tools-fold[open] summary::after{transform:rotate(180deg)}
.fold-icon{font-size:13px;line-height:1}
.tools-body{flex:1;overflow:auto;padding:12px}
.tools-body section[hidden]{display:none}
.tools h3{margin:14px 0 6px;font-size:13px}
.tools h3:first-child{margin-top:0}
.tools p.hint{margin:4px 0 8px;color:var(--muted);font-size:12px;line-height:1.5}
.tools .row{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:6px 0}
.tools .tbtn{display:inline-flex;align-items:center;justify-content:center;gap:4px;height:30px;padding:0 10px;border:1px solid var(--line-strong);border-radius:6px;background:#fff;color:var(--ink);cursor:pointer;font:inherit;transition:background .12s,border-color .12s,box-shadow .12s,color .12s}
.tools .tbtn:hover:not(:disabled){background:var(--hover);border-color:var(--press-line)}
.tools .tbtn.primary{background:var(--accent);border-color:var(--accent);color:#fff}
.tools .tbtn.primary:hover:not(:disabled){background:var(--accent-hover);border-color:var(--accent-hover)}
.tools .tbtn:disabled{opacity:.5;cursor:default}
.tools input[type=text],.tools input[type=password],.tools input[type=search],.tools select{height:30px;border:1px solid var(--line-strong);border-radius:6px;padding:0 8px;font:inherit;background:#fff;color:var(--ink);min-width:0;transition:border-color .15s,box-shadow .15s}
.tools input[type=text]:focus,.tools input[type=password]:focus,.tools input[type=search]:focus,.tools select:focus{border-color:var(--accent);box-shadow:0 0 0 2px rgba(27,95,180,.15);outline:none}
.tools input.grow{flex:1}
.tools label.inline{display:inline-flex;align-items:center;gap:5px}
.tools .out{margin-top:6px;padding:8px 10px;border:1px solid var(--line);border-radius:7px;background:#f8f9fb;line-height:1.6;white-space:pre-wrap;word-break:break-word}
.tt-theme{display:flex;align-items:center;gap:8px;width:100%;padding:6px 8px;margin:3px 0;border:1px solid var(--line);border-radius:7px;background:#fff;cursor:pointer;font:inherit;text-align:left;transition:background .12s,border-color .12s}
.tt-theme:hover{background:var(--hover);border-color:var(--line-strong)}
.tt-theme[aria-checked="true"]{border-color:var(--accent);box-shadow:0 0 0 1px var(--accent)}
.tt-theme i{width:34px;height:22px;border-radius:4px;border:1px solid rgba(0,0,0,.15);flex:none}
.find-list{list-style:none;margin:8px 0 0;padding:0}
.find-list li{padding:7px 8px;border:1px solid var(--line);border-radius:7px;margin-bottom:6px;transition:border-color .12s,background .12s}
.find-list .k{display:inline-block;font-size:11px;padding:0 6px;border-radius:9px;background:#eef2f7;color:#34506f;margin-right:4px}
.find-list .w{color:#b42318;text-decoration:line-through;white-space:pre}
.find-list .s{color:#1e6b2d;font-weight:600;white-space:pre}
.find-list .n{display:block;color:var(--muted);font-size:12px;margin-top:2px}
.find-list .acts{display:flex;gap:6px;margin-top:5px}
.find-list .acts button{height:24px;padding:0 8px;border:1px solid var(--line-strong);border-radius:5px;background:#fff;cursor:pointer;font:inherit;font-size:12px;transition:background .12s,border-color .12s}
.find-list .acts button:hover{background:var(--hover);border-color:var(--press-line)}
.warnbox{padding:8px 10px;border:1px solid #ead18e;border-radius:7px;background:#fff7df;color:#5f4a12;font-size:12px;line-height:1.55}
.symbols{display:grid;grid-template-columns:repeat(8,1fr);gap:4px}
.symbols button{height:32px;border:1px solid var(--line);border-radius:5px;background:#fff;cursor:pointer;font:16px "TH SarabunPSK","TH Sarabun New",Tahoma,sans-serif;transition:background .12s,border-color .12s}
.symbols button:hover{background:var(--hover);border-color:var(--line-strong)}
.au-opts{display:grid;gap:5px;margin:6px 0 10px}
.au-opts label{display:block;line-height:1.45;font-size:12.5px;cursor:pointer}
.au-opts label.sub{margin-left:22px;color:var(--muted);font-size:12px}
.au-opts input{margin-right:4px}
#auShield{position:fixed;inset:0;z-index:80;display:flex;align-items:flex-end;justify-content:center;padding-bottom:64px;background:rgba(15,23,42,.18);cursor:progress}
#auShield[hidden]{display:none}
.au-shield-card{display:flex;align-items:center;gap:12px;max-width:min(560px,90vw);padding:10px 14px;border-radius:10px;background:#fff;box-shadow:0 8px 28px rgba(15,23,42,.3);font-size:13px}
.au-shield-card .tbtn{height:30px;padding:0 12px;border:1px solid var(--line-strong);border-radius:6px;background:#fff;cursor:pointer;font:inherit}
.au-tag{margin-left:6px;padding:1px 8px;border-radius:9px;background:#fff7ed;color:#c2410c;font-size:11px;font-weight:600}
.au-step{display:flex;gap:6px;align-items:baseline}
.au-cnt{flex:none;min-width:28px;padding:0 7px;border-radius:9px;background:#ecfdf5;color:#047857;font-weight:700;text-align:center}
.au-cnt.zero{background:#f1f5f9;color:#94a3b8}
.au-ex{display:block;margin:2px 0 0 34px;color:var(--muted);font-size:11.5px;line-height:1.5;white-space:pre-wrap;word-break:break-word}
.steps{margin:4px 0 8px;padding-left:20px;color:var(--muted);font-size:12px;line-height:1.7}
.paste-box{min-height:44px;margin:6px 0;padding:8px 10px;border:2px dashed var(--line-strong);border-radius:8px;background:#fafbfc;color:var(--ink);overflow:hidden;max-height:60px;outline:none;font-size:12px;transition:border-color .15s,background .15s}
.paste-box:empty::before{content:attr(data-placeholder);color:#9aa3ad}
.paste-box:focus{border-color:var(--accent);background:#fff}
.paste-frame{display:block;width:100%;height:320px;margin-top:8px;border:1px solid var(--line-strong);border-radius:6px;background:#fff}
.pt-sum{display:flex;flex-wrap:wrap;gap:6px;margin:6px 0}
.pt-pill{padding:2px 10px;border-radius:10px;font-weight:600;font-size:12px}
.pt-ok{background:#ecfdf5;color:#047857}.pt-changed{background:#fffbeb;color:#b45309}.pt-lost{background:#fef2f2;color:#b91c1c}.pt-missing{background:#f1f5f9;color:#64748b}
.pt-row{display:grid;grid-template-columns:22px 1fr;gap:2px 6px}
.pt-icon{font-weight:700}
.pt-row .n{grid-column:2}
.garuda-prev{height:34px;width:auto;border:1px solid var(--line);border-radius:4px;padding:2px;background:#fff}
.head-acts{display:flex;align-items:center;gap:4px}
.head-acts .tbtn{height:28px;padding:0 8px;font-size:12px}
.preset-list,.phrase-list{list-style:none;margin:0;padding:0}
.preset-list li,.phrase-list li{display:flex;gap:4px;margin-bottom:5px}
.preset,.phrase{flex:1;min-width:0;padding:6px 9px;border:1px solid var(--line);border-radius:6px;background:#fff;text-align:left;cursor:pointer;font:inherit;transition:background .12s,border-color .12s}
.preset:hover,.phrase:hover{background:var(--hover);border-color:var(--line-strong)}
.preset strong{display:block;font-size:13px}
.preset small{display:block;color:var(--muted);font-size:11.5px;margin-top:1px}
.phrase{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.preset-list .del,.phrase-list .del{width:28px;flex:none;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--muted);cursor:pointer;font-size:15px;transition:color .12s,border-color .12s,background .12s}
.preset-list .del:hover,.phrase-list .del:hover{color:#b42318;border-color:#e3b1ab}
.calc{position:fixed;top:90px;right:380px;z-index:40;width:250px;padding:0 10px 10px;background:#fff;border:1px solid #c5cad3;border-radius:10px;box-shadow:0 10px 28px rgba(20,30,50,.22);font-size:13px}
.calc[hidden]{display:none}
.calc-head{display:flex;align-items:center;justify-content:space-between;margin:0 -10px 8px;padding:6px 6px 6px 10px;border-bottom:1px solid var(--line);cursor:move;user-select:none;font-weight:600;touch-action:none}
.calc-in{width:100%;height:34px;border:1px solid var(--line-strong);border-radius:6px;padding:0 8px;font:16px/1 Consolas,"Segoe UI",monospace;text-align:right}
.calc-out{min-height:24px;margin:4px 2px 8px;text-align:right;font:600 18px/1.3 Consolas,"Segoe UI",monospace;color:#1e4f8a;word-break:break-all}
.calc-out.err{font:12px/1.4 inherit;color:#b42318}
.calc-keys{display:grid;grid-template-columns:repeat(4,1fr);gap:5px}
.calc-keys button{height:34px;border:1px solid var(--line);border-radius:6px;background:#f7f8fa;cursor:pointer;font:15px "Segoe UI",sans-serif}
.calc-keys button:hover{background:var(--hover)}
.calc-keys .op{background:#eef3fb;color:#1e4f8a}
.calc-keys .fn{background:#fdf1ef;color:#9b2c1f}
.calc-keys .eq{grid-column:1/-1;background:var(--accent);border-color:var(--accent);color:#fff;font-weight:600}
.calc .row{margin-top:8px}
.calc .tbtn{height:28px;padding:0 8px;border:1px solid var(--line-strong);border-radius:6px;background:#fff;cursor:pointer;font:inherit;font-size:12px}
.calc .inline{display:inline-flex;align-items:center;gap:4px;font-size:12px}
.calc-hist{list-style:none;margin:6px 0 0;padding:0;max-height:110px;overflow:auto;font:12px Consolas,monospace;color:var(--muted)}
.calc-hist li{padding:3px 4px;border-radius:4px;cursor:pointer}
.calc-hist li:hover{background:var(--hover);color:var(--ink)}
.scratch{position:fixed;top:0;left:0;bottom:0;z-index:30;width:300px;max-width:100vw;display:flex;flex-direction:column;background:#fffdf5;border-right:1px solid var(--line);box-shadow:4px 0 18px rgba(20,30,50,.12);font-size:13px}
.scratch[hidden]{display:none}
.scratch .tools-head{background:#fff8dc}
.scratch h2{margin:0;font-size:15px}
.scratch .hint.pad{margin:6px 12px;color:var(--muted);font-size:12px}
.scratch .tbtn{height:28px;padding:0 8px;border:1px solid var(--line-strong);border-radius:6px;background:#fff;cursor:pointer;font:inherit;font-size:12px}
.scratch-body{flex:1;overflow:auto;padding:0 12px 12px}
.note{margin-bottom:10px;border:1px solid #ecdca7;border-radius:6px;background:#fff;transition:border-color .15s,box-shadow .15s}
.note.drag-over{border:2px dashed var(--accent)!important;background:#eff6ff!important}
.note-head{display:flex;align-items:center;justify-content:space-between;padding:4px 6px 4px 8px;border-bottom:1px solid #f2e7c3;font-size:12px;color:#7a6320}
.note-acts{display:flex;align-items:center;gap:3px}
.note-head button{margin-left:2px;height:22px;padding:0 6px;border:1px solid #e6d59f;border-radius:4px;background:#fff;cursor:pointer;font:inherit;font-size:11.5px;transition:background .12s,border-color .12s}
.note-head button:hover{background:#fdf6d8;border-color:#c8b26a;color:#5a4714}
.note-head button.btn-note-del:hover{background:#fee2e2;border-color:#fca5a5;color:#b91c1c}
.note textarea{display:block;width:100%;min-height:120px;padding:8px;border:0;border-radius:0 0 6px 6px;resize:vertical;background:repeating-linear-gradient(#fff 0 23px,#f1ead2 23px 24px);font:15px/24px "TH SarabunPSK","TH Sarabun New",Tahoma,sans-serif;outline:none}
.note-images{display:flex;flex-wrap:wrap;gap:6px;padding:6px 8px 8px;border-top:1px dashed #ecdca7;background:#fffdf5;border-radius:0 0 6px 6px}
.note-img-wrap{position:relative;width:72px;height:72px;border:1px solid #d9c892;border-radius:5px;overflow:hidden;background:#fff;display:flex;align-items:center;justify-content:center;box-shadow:0 1px 3px rgba(0,0,0,.08);transition:transform .12s,box-shadow .12s}
.note-img-wrap:hover{transform:scale(1.03);box-shadow:0 2px 6px rgba(0,0,0,.15);border-color:var(--accent)}
.note-img-wrap img{width:100%;height:100%;object-fit:cover;cursor:pointer}
.note-img-actions{position:absolute;inset:0;background:rgba(15,23,42,.65);display:flex;align-items:center;justify-content:center;gap:4px;opacity:0;transition:opacity .15s}
.note-img-wrap:hover .note-img-actions{opacity:1}
.note-img-actions button{height:20px;padding:0 5px;border:0;border-radius:3px;font-size:11px;cursor:pointer;font-weight:600}
.btn-img-ins{background:var(--accent);color:#fff}
.btn-img-ins:hover{background:var(--accent-hover)}
.btn-img-del{background:#dc2626;color:#fff}
.btn-img-del:hover{background:#b91c1c}
body.scratch-open .topbar,body.scratch-open .desk,body.scratch-open .statusbar{margin-left:300px}
@media (max-width:1100px){body.scratch-open .topbar,body.scratch-open .desk,body.scratch-open .statusbar{margin-left:0}}

/* Full Night Mode (กลางคืน) for Tools, Calc, Scratchpad */
body.theme-night .tools{background:var(--panel);color:var(--ink);border-left-color:var(--line);box-shadow:-4px 0 22px rgba(0,0,0,.45)}
body.theme-night .tools-nav{background:#171a20;border-bottom-color:var(--line)}
body.theme-night .tools-groups{background:#14171c;border-bottom-color:var(--line)}
body.theme-night .tgroup-btn{background:#222730;border-color:var(--line-strong);color:#cbd5e1}
body.theme-night .tgroup-btn:hover{background:#2b323e;color:#f8fafc;border-color:#5b677c}
body.theme-night .tgroup-btn[aria-selected="true"]{background:var(--accent);color:#fff;border-color:var(--accent);box-shadow:0 1px 4px rgba(0,0,0,.4)}
body.theme-night .tools-subtabs{background:var(--panel);border-bottom-color:var(--line)}
body.theme-night .tools-tabs button,body.theme-night .tsub-btn{color:#94a3b8}
body.theme-night .tools-tabs button:hover,body.theme-night .tsub-btn:hover{background:rgba(255,255,255,.06);color:var(--tab-color,#f1f5f9)}
body.theme-night .tsub-btn[aria-selected="true"] .tab-dot{box-shadow:0 0 0 2px rgba(28,32,38,.9)}
body.theme-night .tsub-btn[data-tab="num"]{--tab-color:#60a5fa;--tab-bg:#172554;--tab-bd:#1e40af}
body.theme-night .tsub-btn[data-tab="find"]{--tab-color:#22d3ee;--tab-bg:#083344;--tab-bd:#155e75}
body.theme-night .tsub-btn[data-tab="phrase"]{--tab-color:#fbbf24;--tab-bg:#451a03;--tab-bd:#92400e}
body.theme-night .tsub-btn[data-tab="nobreak"]{--tab-color:#a78bfa;--tab-bg:#2e1065;--tab-bd:#5b21b6}
body.theme-night .tsub-btn[data-tab="layout"]{--tab-color:#34d399;--tab-bg:#064e3b;--tab-bd:#065f46}
body.theme-night .tsub-btn[data-tab="style"]{--tab-color:#818cf8;--tab-bg:#1e1b4b;--tab-bd:#3730a3}
body.theme-night .tsub-btn[data-tab="theme"]{--tab-color:#fb7185;--tab-bg:#4c0519;--tab-bd:#881337}
body.theme-night .tsub-btn[data-tab="auto"]{--tab-color:#fb923c;--tab-bg:#431407;--tab-bd:#9a3412}
body.theme-night .tsub-btn[data-tab="check"]{--tab-color:#f87171;--tab-bg:#450a0a;--tab-bd:#991b1b}
body.theme-night .tsub-btn[data-tab="ai"]{--tab-color:#c084fc;--tab-bg:#3b0764;--tab-bd:#6b21a8}
body.theme-night .tsub-btn[data-tab="file"]{--tab-color:#cbd5e1;--tab-bg:#1e293b;--tab-bd:#475569}
body.theme-night .tsub-btn[data-tab="paste"]{--tab-color:#2dd4bf;--tab-bg:#042f2e;--tab-bd:#115e59}
body.theme-night .tsub-btn[data-tab="cloud"]{--tab-color:#60a5fa;--tab-bg:#172554;--tab-bd:#1e40af}
body.theme-night .tools-fold{background:#171b22;border-color:var(--line)}
body.theme-night .tools-fold[open]{background:var(--panel);border-color:var(--line-strong);box-shadow:0 2px 8px rgba(0,0,0,.28)}
body.theme-night .tools-fold summary{background:#232832;color:#e2e8f0}
body.theme-night .tools-fold[open] summary{background:#232832;border-bottom-color:var(--line)}
body.theme-night .tools-fold summary:hover{background:#2b323e}
body.theme-night .tools .tbtn,body.theme-night .calc .tbtn,body.theme-night .scratch .tbtn,body.theme-night .au-shield-card .tbtn{background:#252b36;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .tools .tbtn:hover:not(:disabled),body.theme-night .calc .tbtn:hover:not(:disabled),body.theme-night .scratch .tbtn:hover:not(:disabled){background:#2f3746;border-color:#5b677c}
body.theme-night .tools .tbtn.primary{background:var(--accent);border-color:var(--accent);color:#fff}
body.theme-night .tools .tbtn.primary:hover:not(:disabled){background:var(--accent-hover);border-color:var(--accent-hover)}
body.theme-night .tools input[type=text],body.theme-night .tools input[type=password],body.theme-night .tools input[type=search],body.theme-night .tools select,body.theme-night .calc-in{background:#14171c;color:var(--ink);border-color:var(--line-strong)}
body.theme-night .tools .out{background:#161a20;border-color:var(--line);color:var(--ink)}
body.theme-night .find-list li{background:#212630;border-color:var(--line);color:var(--ink)}
body.theme-night .find-list .k{background:#2d3748;color:#93c5fd}
body.theme-night .find-list .w{color:#fca5a5}
body.theme-night .find-list .s{color:#86efac}
body.theme-night .find-list .acts button{background:#28303d;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .find-list .acts button:hover{background:#333d4e;border-color:#64748b}
body.theme-night .preset,body.theme-night .phrase{background:#212630;border-color:var(--line);color:var(--ink)}
body.theme-night .preset:hover,body.theme-night .phrase:hover{background:#2a313e;border-color:var(--line-strong)}
body.theme-night .preset-list .del,body.theme-night .phrase-list .del{background:#212630;border-color:var(--line);color:var(--muted)}
body.theme-night .preset-list .del:hover,body.theme-night .phrase-list .del:hover{color:#fca5a5;border-color:#991b1b;background:#3b181c}
body.theme-night .tt-theme{background:#212630;border-color:var(--line);color:var(--ink)}
body.theme-night .tt-theme:hover{background:#2a313e;border-color:var(--line-strong)}
body.theme-night .tt-theme i{border-color:rgba(255,255,255,.2)}
body.theme-night .symbols button{background:#212630;border-color:var(--line);color:var(--ink)}
body.theme-night .symbols button:hover{background:#2d3544;border-color:var(--line-strong)}
body.theme-night .tools .chip{background:#212630;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .tools .chip[aria-checked="true"]{background:var(--accent);border-color:var(--accent);color:#fff}
body.theme-night .calc{background:var(--panel);border-color:var(--line-strong);color:var(--ink);box-shadow:0 12px 32px rgba(0,0,0,.5)}
body.theme-night .calc-out{color:#60a5fa}
body.theme-night .calc-out.err{color:#fca5a5}
body.theme-night .calc-keys button{background:#252b36;border-color:var(--line);color:var(--ink)}
body.theme-night .calc-keys button:hover{background:#303847}
body.theme-night .calc-keys .op{background:#1e2d47;color:#93c5fd}
body.theme-night .calc-keys .fn{background:#3a1d20;color:#fca5a5}
body.theme-night .scratch{background:#1a1e24;border-right-color:var(--line);color:var(--ink);box-shadow:4px 0 22px rgba(0,0,0,.45)}
body.theme-night .scratch .tools-head{background:#232832;border-bottom-color:var(--line)}
body.theme-night .note{background:#212630;border-color:#3a4252}
body.theme-night .note.drag-over{background:#172554!important}
body.theme-night .note-head{border-bottom-color:#303746;color:#cbd5e1}
body.theme-night .note-head button{background:#2a313f;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .note-head button:hover{background:#364052;border-color:#64748b;color:#fff}
body.theme-night .note-head button.btn-note-del:hover{background:#450a0a;border-color:#991b1b;color:#fca5a5}
body.theme-night .note textarea{background:repeating-linear-gradient(#212630 0 23px,#2c3340 23px 24px);color:var(--ink)}
body.theme-night .note-images{border-top-color:#3a4252;background:#1a1e26}
body.theme-night .note-img-wrap{border-color:#475569;background:#14171c}
body.theme-night .cloud-user{background:#212630;border-color:var(--line)}
body.theme-night .cloud-user img{border-color:#475569}
body.theme-night .cloud-folder-box{background:#052e16;border-color:#166534;color:#bbf7d0}
body.theme-night .cloud-folder-box a{color:#38bdf8}
body.theme-night .cloud-guide-box{background:#161a20;border-color:var(--line);color:#cbd5e1}
body.theme-night .cloud-guide-box strong{color:#f1f5f9}
body.theme-night .cloud-guide-box a{color:#60a5fa}
body.theme-night .cloud-guide-box code{background:#252b36;color:#e2e8f0}
body.theme-night .cloud-login-btn{background:#252b36;border-color:var(--line-strong);color:#e2e8f0}
body.theme-night .cloud-login-btn:hover{background:#2f3746}
body.theme-night .cloud-status.saving{background:#422006;color:#fcd34d}
body.theme-night .cloud-status.saved{background:#064e3b;color:#6ee7b7}
body.theme-night .cloud-status.error{background:#450a0a;color:#fca5a5}
body.theme-night .cloud-status.synced{background:#172554;color:#93c5fd}
body.theme-night .cloud-doc-list li{background:#212630;border-color:var(--line)}
body.theme-night .cloud-doc-list li:hover{background:#2a313e;border-color:var(--line-strong);box-shadow:0 2px 6px rgba(0,0,0,.3)}
body.theme-night .cloud-doc-list li.current{background:#172554;border-color:#3b82f6}
body.theme-night .cloud-doc-list .doc-acts button{background:#28303d;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .cloud-doc-list .doc-acts button:hover{background:#364052}
body.theme-night .cloud-doc-list .doc-shared{background:#1e3a8a;color:#bfdbfe}
body.theme-night .paste-box{background:#14171c;border-color:var(--line-strong);color:var(--ink)}
body.theme-night .paste-box:focus{background:#191d24;border-color:var(--accent)}
body.theme-night .paste-box:empty::before{color:#64748b}
body.theme-night .pt-ok{background:#064e3b;color:#6ee7b7}
body.theme-night .pt-changed{background:#451a03;color:#fcd34d}
body.theme-night .pt-lost{background:#450a0a;color:#fca5a5}
body.theme-night .pt-missing{background:#1e293b;color:#94a3b8}
body.theme-night .warnbox{background:#35290d;border-color:#7c5c1a;color:#fde68a}
body.theme-night .au-shield-card{background:var(--panel);color:var(--ink);border:1px solid var(--line-strong)}
body.theme-night .au-cnt{background:#064e3b;color:#6ee7b7}
body.theme-night .au-cnt.zero{background:#1e293b;color:#64748b}
body.theme-night .au-tag{background:#431407;color:#fdba74}
@media print{.tools,.calc,.scratch{display:none!important}}
`;
    document.head.append(css);

    const panel = document.createElement('aside');
    panel.className = 'tools';
    panel.id = 'toolsPanel';
    panel.hidden = true;
    panel.setAttribute('aria-label', 'เครื่องมือเสริม');
    panel.innerHTML = `
<div class="tools-head"><h2>เครื่องมือเสริม</h2>
  <span class="head-acts"><button type="button" class="tbtn" id="btnCalc" title="เครื่องคิดเลข">🧮 เครื่องคิดเลข</button><button type="button" class="tbtn" id="btnScratch" title="กระดาษทดด้านซ้าย (หายเมื่อปิดหน้า)">📝 กระดาษทด</button><button type="button" class="tools-x" id="toolsClose" aria-label="ปิดแผงเครื่องมือ" title="ปิด">×</button></span></div>
<div class="tools-nav" data-active-group="text">
  <div class="tools-groups" role="tablist" aria-label="หมวดหมู่เครื่องมือ">
    <button type="button" class="tgroup-btn" data-group="text" aria-selected="true"><span class="grp-icon">✍️</span> ข้อความ</button>
    <button type="button" class="tgroup-btn" data-group="format" aria-selected="false"><span class="grp-icon">📄</span> จัดหน้า</button>
    <button type="button" class="tgroup-btn" data-group="audit" aria-selected="false"><span class="grp-icon">🤖</span> ตรวจ & AI</button>
    <button type="button" class="tgroup-btn" data-group="file" aria-selected="false"><span class="grp-icon">📁</span> ไฟล์ & เสริม</button>
  </div>
  <div class="tools-subtabs tools-tabs" role="tablist" aria-label="แท็บเครื่องมือย่อย">
    <!-- กลุ่ม 1: ข้อความและตัวเลข -->
    <button type="button" role="tab" class="tsub-btn" data-tab="num" data-group="text" aria-selected="true"><span class="tab-dot"></span>ตัวเลข</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="find" data-group="text" aria-selected="false"><span class="tab-dot"></span>ค้นหา</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="phrase" data-group="text" aria-selected="false"><span class="tab-dot"></span>คำบ่อย</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="nobreak" data-group="text" aria-selected="false"><span class="tab-dot"></span>คำห้ามตัด</button>

    <!-- กลุ่ม 2: รูปแบบและจัดหน้า -->
    <button type="button" role="tab" class="tsub-btn" data-tab="layout" data-group="format" aria-selected="false"><span class="tab-dot"></span>จัดหน้า</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="style" data-group="format" aria-selected="false"><span class="tab-dot"></span>สไตล์</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="theme" data-group="format" aria-selected="false"><span class="tab-dot"></span>มุมมอง</button>

    <!-- กลุ่ม 3: ตรวจสอบและ AI -->
    <button type="button" role="tab" class="tsub-btn" data-tab="auto" data-group="audit" aria-selected="false"><span class="tab-dot"></span>จัดอัตโนมัติ</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="check" data-group="audit" aria-selected="false"><span class="tab-dot"></span>ตรวจคำ</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="ai" data-group="audit" aria-selected="false"><span class="tab-dot"></span>ผู้ช่วย AI</button>

    <!-- กลุ่ม 4: ไฟล์และระบบ -->
    <button type="button" role="tab" class="tsub-btn" data-tab="cloud" data-group="file" aria-selected="false"><span class="tab-dot"></span>Google Drive 📁</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="file" data-group="file" aria-selected="false"><span class="tab-dot"></span>ไฟล์</button>
    <button type="button" role="tab" class="tsub-btn" data-tab="paste" data-group="file" aria-selected="false"><span class="tab-dot"></span>ทดสอบวาง</button>
  </div>
</div>
<div class="tools-body">
  <section data-panel="style" hidden>
    <h3>มาตรฐานเอกสาร</h3>
    <div class="row"><select id="setProfile" class="grow" aria-label="มาตรฐานเอกสาร"></select></div>
    <p class="hint">ค่าเริ่มต้นของย่อหน้าที่ไม่ได้ตั้งค่าเอง ใช้ทั้งบนจอ ตอนพิมพ์ และตอนคัดลอกไป e-Office</p>
    <div class="row"><label class="inline">เลขรายการลำดับ <select id="setListDigits"><option value="arabic">1. 2. 3.</option><option value="thai">๑. ๒. ๓.</option></select></label></div>
    <div class="row"><label class="inline"><input type="checkbox" id="setPageNum"> พิมพ์เลขหน้า “- ๒ -” กลางด้านบน (เริ่มหน้า 2)</label><select id="setPageDigits" aria-label="ตัวเลขของเลขหน้า"><option value="thai">เลขไทย</option><option value="arabic">อารบิก</option></select></div>
    <h3>จุดแท็บของย่อหน้า</h3>
    <div class="chips" id="tabChips">
      <button type="button" class="chip" data-tabsize="">ปกติ</button><button type="button" class="chip" data-tabsize="2.5cm">2.5 ซม.</button><button type="button" class="chip" data-tabsize="5cm">5 ซม.</button><button type="button" class="chip" data-tabsize="8cm">8 ซม.</button><button type="button" class="chip" data-tabsize="10cm">10 ซม.</button>
    </div>
    <p class="hint">กด Tab ในย่อหน้าแล้วข้อความถัดไปจะเริ่มที่ระยะนี้ เช่น 8 ซม. สำหรับวันที่</p>
    <h3>แม่แบบเอกสาร</h3>
    <div class="row"><button type="button" class="tbtn primary" data-act="tplMemo">บันทึกข้อความ</button><button type="button" class="tbtn primary" data-act="tplLetter">หนังสือภายนอก</button></div>
    <p class="hint">วางโครงตามระเบียบสารบรรณ แล้วพิมพ์ทับข้อความในวงเล็บได้ทันที</p>
    
    <details class="tools-fold">
      <summary><span class="fold-icon">🦅</span> ตราครุฑสำหรับแม่แบบ</summary>
      <div class="fold-body">
        <div class="row"><img id="garudaPrev" class="garuda-prev" alt="รูปครุฑที่เลือกไว้" hidden><button type="button" class="tbtn" data-act="garudaPick">เลือกรูปครุฑ…</button><button type="button" class="tbtn" data-act="garudaClear" id="garudaClear">ลบรูป</button></div>
        <p class="hint">รูปครุฑใช้กับแม่แบบ (บันทึกข้อความ สูง 1.5 ซม. / หนังสือภายนอก สูง 3 ซม.)</p>
        <input type="file" id="garudaFile" accept="image/png,image/jpeg,image/gif,image/webp" hidden>
      </div>
    </details>

    <h3>สไตล์ย่อหน้าสำเร็จรูป (Presets)</h3>
    <ul class="preset-list" id="presetList"></ul>

    <details class="tools-fold">
      <summary><span class="fold-icon">💾</span> บันทึกสไตล์ย่อหน้าของฉัน</summary>
      <div class="fold-body">
        <p class="hint">จัดย่อหน้าให้เรียบร้อย แล้วตั้งชื่อเพื่อบันทึกรูปแบบเก็บไว้ใช้ซ้ำ</p>
        <div class="row"><input type="text" id="presetName" class="grow" placeholder="ชื่อสไตล์ เช่น ย่อหน้ารายงาน" maxlength="40"><button type="button" class="tbtn primary" data-act="presetSave">บันทึก</button></div>
      </div>
    </details>
  </section>

  <section data-panel="phrase" hidden>
    <h3>คำ/สำนวนที่ใช้บ่อย</h3>
    <p class="hint">คลิกเพื่อแทรกคำลงที่เคอร์เซอร์ในเอกสาร</p>
    <ul class="phrase-list" id="phraseList"></ul>
    <div class="row"><input type="text" id="phraseIn" class="grow" placeholder="พิมพ์คำหรือสำนวนใหม่" maxlength="300"><button type="button" class="tbtn primary" data-act="phraseAdd">เพิ่ม</button></div>
    <div class="row"><button type="button" class="tbtn" data-act="phraseFromSel">เพิ่มจากข้อความที่เลือก</button><button type="button" class="tbtn" data-act="phraseReset">คืนค่ารายการตัวอย่าง</button></div>
  </section>

  <section data-panel="cloud" hidden>
    <h3>📁 Google Drive (เก็บไฟล์ลงโฟลเดอร์เฉพาะ)</h3>
    <div id="cloudUserArea">
      <div class="cloud-user" id="cloudUserInfo" hidden>
        <img id="cloudUserPhoto" src="" alt="User Avatar">
        <div class="cloud-name">
          <strong id="cloudUserName">-</strong>
          <small id="cloudUserEmail">-</small>
        </div>
        <button type="button" class="tbtn" id="btnCloudSignOut" title="ออกจากระบบ">ออก</button>
      </div>
      <div id="cloudLoginPrompt">
        <button type="button" class="cloud-login-btn" id="btnCloudSignIn">
          <svg viewBox="0 0 48 48"><path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"/><path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"/><path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"/><path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"/></svg>
          <span>เข้าสู่ระบบด้วย Google (Google Drive)</span>
        </button>
        <p class="hint" style="margin-top:6px">เข้าสู่ระบบเพื่อบันทึกและเปิดเอกสารจากโฟลเดอร์ <b>"E-Office Documents"</b> ใน Google Drive ของคุณ</p>
      </div>
    </div>

    <!-- แถบแสดงโฟลเดอร์เฉพาะใน Google Drive -->
    <div id="cloudFolderBox" class="cloud-folder-box" hidden>
      <span>📁 โฟลเดอร์: <b id="cloudFolderName">E-Office Documents</b></span>
      <a id="cloudFolderLink" href="https://drive.google.com" target="_blank" rel="noopener">เปิดใน Drive ↗</a>
    </div>

    <div id="cloudStatusMsg" class="cloud-status synced" hidden></div>

    <h3>สถานะเอกสารปัจจุบัน</h3>
    <div class="row">
      <span id="cloudDocBadge" class="hint">ยังไม่ได้เชื่อมต่อ Google Drive</span>
    </div>
    <div class="row">
      <label class="inline"><input type="checkbox" id="cloudAutoSave"> บันทึกอัตโนมัติไปยัง Google Drive (Auto-save)</label>
    </div>
    <div class="row">
      <button type="button" class="tbtn primary" id="btnCloudSaveDoc">📁 บันทึกลง Drive</button>
      <button type="button" class="tbtn" id="btnCloudNewDoc" title="เริ่มเอกสารใหม่ใน Google Drive">เอกสารใหม่</button>
      <button type="button" class="tbtn" id="btnCloudShareDoc" title="เปิดดูไฟล์ใน Google Drive หรือคัดลอกลิงก์">🔗 เปิดใน Drive</button>
    </div>

    <h3>เอกสารในโฟลเดอร์ E-Office Documents</h3>
    <div class="row">
      <button type="button" class="tbtn" id="btnCloudRefresh">🔄 โหลดรายการใหม่</button>
      <span class="hint" id="cloudDocCount"></span>
    </div>
    <ul class="cloud-doc-list" id="cloudDocList"></ul>

    <details class="tools-fold" id="cloudConfigFold">
      <summary><span class="fold-icon">⚙️</span> ตั้งค่า Google Client ID (Google Drive)</summary>
      <div class="fold-body">
        <p class="hint">ใส่ <b>OAuth 2.0 Client ID</b> จาก Google Cloud Console:</p>
        <div class="row">
          <input type="text" id="gdriveClientIdIn" class="grow" placeholder="xxxx.apps.googleusercontent.com" style="font:11.5px Consolas,monospace;height:32px;padding:0 8px;border:1px solid var(--line-strong);border-radius:6px">
        </div>
        <div class="row">
          <button type="button" class="tbtn primary" id="btnSaveGdriveClient">บันทึก Client ID</button>
          <button type="button" class="tbtn" id="btnClearGdriveClient">ล้างค่า</button>
        </div>
        <p class="hint" id="cloudCfgStatus"></p>
        <div class="cloud-guide-box">
          <strong>วิธีรับ Client ID ฟรี (ใช้โปรเจกต์เดิมได้ทันที ไม่ติด Limit):</strong>
          <ol style="margin:4px 0 0;padding-left:18px">
            <li>เปิด <a href="https://console.cloud.google.com/apis/credentials" target="_blank" rel="noopener">Google Cloud Console &gt; Credentials</a> (เลือกโปรเจกต์เดิมที่มีอยู่)</li>
            <li>ไปที่ <a href="https://console.cloud.google.com/apis/library/drive.googleapis.com" target="_blank" rel="noopener">Enabled APIs</a> ค้นหา <b>Google Drive API</b> แล้วกด <b>Enable</b></li>
            <li>คลิก <b>Create Credentials &gt; OAuth client ID</b></li>
            <li>เลือก Application type เป็น <b>Web application</b></li>
            <li>ในช่อง <b>Authorized JavaScript origins</b> ให้ใส่ Origin นี้ของคุณ:<br><code id="currentOriginBadge"></code></li>
            <li>กด Create แล้วคัดลอก Client ID มาวางในช่องด้านบน</li>
          </ol>
        </div>
      </div>
    </details>
  </section>

  <section data-panel="file" hidden>
    <h3>ชื่อเอกสาร</h3>
    <div class="row"><input type="text" id="fileName" class="grow" maxlength="80" placeholder="ว่าง = ใช้วันเวลาที่บันทึกครั้งแรก"></div>
    <p class="hint">ชื่อนี้ใช้เป็นชื่อไฟล์ตอนบันทึก (ค่าเริ่มต้นเป็น ร่าง-วันเวลา)</p>
    <div class="row"><button type="button" class="tbtn primary" data-act="fileDownload">บันทึกเป็นไฟล์ (ดาวน์โหลด)</button><button type="button" class="tbtn" data-act="fileLink" id="fileLinkBtn">บันทึกลงไฟล์อัตโนมัติ</button></div>
    <div class="row"><button type="button" class="tbtn" data-act="fileOpen">เปิดไฟล์…</button></div>

    <details class="tools-fold" id="snapFold" open>
      <summary><span class="fold-icon">🕒</span> จุดกู้คืนอัตโนมัติ (Version History)</summary>
      <div class="fold-body">
        <p class="hint">บันทึกจุดกู้คืนอัตโนมัติในเบราว์เซอร์ (IndexedDB) ใช้ย้อนกลับเอกสารก่อนหน้าได้ทันที</p>
        <div class="row">
          <button type="button" class="tbtn primary" data-act="snapCreate">💾 บันทึกจุดกู้คืนตอนนี้</button>
          <button type="button" class="tbtn" data-act="snapClear" id="snapClearBtn">ล้างประวัติ</button>
        </div>
        <ul class="find-list" id="snapList"></ul>
        <p class="hint" id="snapHint"></p>
      </div>
    </details>

    <h3>ไฟล์ที่เคยบันทึก/เปิด</h3>
    <ul class="find-list" id="recentList"></ul>
    <p class="hint" id="recentHint"></p>
  </section>

  <section data-panel="num">
    <h3>แปลงตัวเลข</h3>
    <div class="row"><label class="inline">ขอบเขต <select id="numScope"><option value="selection">ส่วนที่เลือก (ถ้าไม่เลือก = หน้านี้)</option><option value="page">ทั้งหน้านี้</option><option value="all">ทุกหน้า</option></select></label></div>
    <div class="row"><button type="button" class="tbtn" data-act="toThai">123 → ๑๒๓ (เลขไทย)</button><button type="button" class="tbtn" data-act="toArabic">๑๒๓ → 123 (เลขอารบิก)</button></div>
    <h3>จำนวนเงินเป็นตัวอักษร</h3>
    <div class="row"><input type="text" id="bahtIn" class="grow" inputmode="decimal" placeholder="พิมพ์ตัวเลข เช่น 12,500.50"><button type="button" class="tbtn" data-act="bahtFromSel" title="ใช้ตัวเลขที่เลือกไว้ในเอกสาร">จากที่เลือก</button></div>
    <div class="out" id="bahtOut">—</div>
    <div class="row"><button type="button" class="tbtn" data-act="bahtInsert">แทรก (คำอ่าน)</button><button type="button" class="tbtn" data-act="bahtInsertBoth">แทรก ตัวเลข + (คำอ่าน)</button></div>
    <h3>วันที่ & เว้นวรรค</h3>
    <div class="row"><button type="button" class="tbtn" data-act="dateToday" id="dateBtn">แทรกวันที่วันนี้</button><label class="inline"><input type="checkbox" id="dateThaiDigits"> เลขไทย</label></div>
    <div class="row"><button type="button" class="tbtn" data-act="nbsp" title="Ctrl+Shift+Space">แทรกเว้นวรรคห้ามตัด</button><span class="hint">Ctrl+Shift+Space</span></div>

    <details class="tools-fold">
      <summary><span class="fold-icon">🔣</span> สัญลักษณ์พิเศษ (ฯ, ฿, ๏, ฯลฯ)</summary>
      <div class="fold-body">
        <div class="symbols" id="symbols"></div>
      </div>
    </details>
  </section>

  <section data-panel="check" hidden>
    <h3>ตรวจคำและรูปแบบหนังสือราชการ (ออฟไลน์)</h3>
    <p class="hint">ตรวจคำสะกดผิด เว้นวรรค ไม้ยมก/ฯลฯ รูปแบบวันที่ และย่อหน้าตามระเบียบสารบรรณ</p>
    <div class="row"><button type="button" class="tbtn primary" data-act="scan">🔍 ตรวจหน้านี้</button><button type="button" class="tbtn" data-act="fixAll" id="fixAllBtn" disabled>แก้ทั้งหมด</button><label class="inline" style="margin-left:auto"><input type="checkbox" id="allowBigSpace"> ยอมรับเว้นวรรค 2 เคาะ</label></div>
    <div id="scanSummary" class="hint"></div>
    <ul class="find-list" id="scanList"></ul>
  </section>

  <section data-panel="ai" hidden>
    <h3>ผู้ช่วยภาษาไทยด้วย AI</h3>
    <div class="row" style="margin-bottom:8px">
      <button type="button" class="tbtn primary" data-act="ai" data-task="check">ตรวจคำผิด/ไวยากรณ์</button>
      <button type="button" class="tbtn" data-act="ai" data-task="formal">เรียบเรียงภาษาราชการ</button>
      <button type="button" class="tbtn" data-act="ai" data-task="summary">สรุปใจความ</button>
    </div>
    <div id="aiStatus" class="hint"></div>
    <div id="aiResult"></div>

    <details class="tools-fold" id="aiConfigFold">
      <summary><span class="fold-icon">⚙️</span> ตั้งค่าเชื่อมต่อ AI (API Key / รุ่นโมเดล)</summary>
      <div class="fold-body">
        <div class="row"><label class="inline grow">ผู้ให้บริการ <select id="aiProvider" class="grow"></select></label></div>
        <div class="row" id="aiModelRow"><label class="inline grow">รุ่น <input type="text" id="aiModel" class="grow" spellcheck="false"></label></div>
        <div class="row" id="aiUrlRow"><label class="inline grow">Base URL <input type="text" id="aiUrl" class="grow" spellcheck="false" placeholder="http://localhost:11434/v1"></label></div>
        <div class="warnbox" id="aiWarn"></div>
        <div class="row"><input type="password" id="aiKey" class="grow" autocomplete="off" placeholder="วาง API Key ที่นี่"></div>
        <div class="row"><label class="inline"><input type="checkbox" id="aiRemember"> จำคีย์ไว้ในเบราว์เซอร์นี้</label></div>
        <div class="row"><label class="inline"><input type="checkbox" id="aiConsent"> ยืนยันว่าข้อความนี้ส่งออกนอกเครื่องได้</label></div>
      </div>
    </details>
  </section>

  <section data-panel="find" hidden>
    <h3>ค้นหาและแทนที่</h3>
    <div class="row"><input type="text" id="findText" class="grow" placeholder="ค้นหา"></div>
    <div class="row"><input type="text" id="replText" class="grow" placeholder="แทนที่ด้วย (ว่าง = ลบ)"></div>
    <div class="row"><label class="inline">ขอบเขต <select id="findScope"><option value="page">หน้านี้</option><option value="selection">ส่วนที่เลือก</option><option value="all">ทุกหน้า</option></select></label><label class="inline"><input type="checkbox" id="findCase"> ตรงตัวพิมพ์ใหญ่-เล็ก</label></div>
    <div class="row"><button type="button" class="tbtn" data-act="findNext">ค้นหาถัดไป</button><button type="button" class="tbtn primary" data-act="replaceAll">แทนที่ทั้งหมด</button></div>
    <div id="findOut" class="hint"></div>
  </section>

  <section data-panel="auto" hidden>
    <h3>จัดรูปแบบอัตโนมัติ (ทีเดียวจบ)</h3>
    <p class="hint">ล้างข้อความ จัดย่อหน้า ตัดคำ และเลขหน้าให้สอดคล้องกันตามระเบียบสารบรรณ</p>
    <div class="row"><label class="inline">ขอบเขต <select id="auScope"><option value="page">หน้านี้</option><option value="all">ทุกหน้า</option></select></label>
      <label class="inline">ตัวเลข <select id="auDigits"><option value="keep">ไม่เปลี่ยน</option><option value="thai">เป็นเลขไทย</option><option value="arabic">เป็นเลขอารบิก</option></select></label></div>
    <div class="row"><button type="button" class="tbtn" data-act="auPreview">ดูตัวอย่าง</button><button type="button" class="tbtn primary" data-act="auApply">จัดทั้งหมด</button><button type="button" class="tbtn" data-act="auUndo" id="auUndoBtn" disabled>ย้อนกลับ</button></div>
    <div class="au-opts">
      <label><input type="checkbox" data-au="clean"> <b>ล้างข้อความ</b> เว้นวรรคซ้อน/ท้ายย่อหน้า สระอำ วรรณยุกต์ซ้ำ</label>
      <label class="sub"><input type="checkbox" data-au="bigspace"> คงเว้นวรรคใหญ่ (2 เคาะ) ไว้</label>
      <label><input type="checkbox" data-au="blank"> <b>ลบบรรทัดว่างซ้อนกัน</b> เหลือบรรทัดเดียว</label>
      <label><input type="checkbox" data-au="misspell"> <b>แก้คำสะกดที่ผิดบ่อย</b> อัตโนมัติ</label>
      <label><input type="checkbox" data-au="dates"> <b>วันที่แบบราชการ</b> เดือนเต็ม ปี พ.ศ.</label>
      <label><input type="checkbox" data-au="layout"> <b>จัดย่อหน้าให้สอดคล้อง</b> ย่อหน้าบรรทัดแรก ระยะบรรทัด จัดแนว</label>
      <label><input type="checkbox" data-au="bind"> <b>ตัดคำ</b> ผูกตัวเลขกับหน่วย และคำห้ามตัด</label>
      <label><input type="checkbox" data-au="spread"> <b>กระจายตัวอักษร</b> ปรับช่องไฟลดการยืด</label>
      <label><input type="checkbox" data-au="pagenum"> <b>เลขหน้า</b> “- ๒ -” กลางด้านบน</label>
    </div>

    <details class="tools-fold">
      <summary><span class="fold-icon">🤖</span> ตัวเลือกเสริม: ให้ AI ช่วยจัดและเกลา</summary>
      <div class="fold-body">
        <div class="au-opts">
          <label><input type="checkbox" data-au="aiLayout"> <b>AI วางแผนจัดหน้า</b> ตัดคำไทย กระจายตัวอักษร ระยะบรรทัด</label>
          <label><input type="checkbox" data-au="aiCheck"> <b>AI ตรวจคำผิด/ไวยากรณ์</b> แล้วแก้ให้</label>
          <label><input type="checkbox" data-au="aiRewrite"> <b>AI เรียบเรียงภาษาราชการ</b> แก้ถ้อยคำทั้งย่อหน้า</label>
          <label><input type="checkbox" data-au="aiAudit"> <b>AI ตรวจโครงสร้างและความสอดคล้อง</b> วันที่/ตำแหน่ง (รายงาน)</label>
        </div>
        <div id="auAiInfo" class="hint"></div>
      </div>
    </details>

    <div id="auStatus" class="hint"></div>
    <ul class="find-list" id="auLog"></ul>
    <div id="auCompare" hidden>
      <div class="row"><button type="button" class="tbtn" data-act="auShow" data-which="before">ก่อน</button><button type="button" class="tbtn" data-act="auShow" data-which="after">หลัง</button><span class="hint" id="auShowing"></span></div>
      <iframe id="auFrame" class="paste-frame" sandbox="" title="ตัวอย่างก่อน-หลังการจัดอัตโนมัติ"></iframe>
    </div>
  </section>

  <section data-panel="paste" hidden>
    <h3>ทดสอบการวางใน e-Office</h3>
    <p class="hint">ทดสอบความเข้ากันได้ของรูปแบบเมื่อคัดลอกไปวางในระบบ e-Office จริง</p>
    <div class="row"><button type="button" class="tbtn primary" data-act="pasteCopy">1) คัดลอกชุดทดสอบ</button><button type="button" class="tbtn" data-act="pasteRead">4) อ่านจากคลิปบอร์ด</button></div>
    <div id="pasteBox" class="paste-box" contenteditable="true" role="textbox" aria-label="วางผลที่คัดลอกกลับมาจาก e-Office" data-placeholder="หรือคลิกที่นี่แล้วกด Ctrl+V…"></div>
    <div class="row"><label class="inline"><input type="checkbox" id="pasteSafeFontAuto"> แปลงช่องไฟแคบเป็นบีบฟอนต์อัตโนมัติตอนคัดลอก (กัน e-Office ลบ)</label></div>
    <div id="pasteStatus" class="hint"></div>
    <div id="pasteSummary"></div>
    <ul class="find-list" id="pasteList"></ul>

    <details class="tools-fold">
      <summary><span class="fold-icon">👁️</span> ดูตัวอย่าง HTML ที่จะคัดลอกไป e-Office</summary>
      <div class="fold-body">
        <div class="row"><button type="button" class="tbtn" data-act="pastePreview">ดูตัวอย่างหน้านี้</button><label class="inline"><input type="checkbox" id="pasteSim"> จำลองตามผลทดสอบ</label><button type="button" class="tbtn" data-act="pasteClear">ลบผลทดสอบ</button></div>
        <iframe id="pasteFrame" class="paste-frame" sandbox="" title="ตัวอย่าง HTML ที่จะคัดลอกไป e-Office" hidden></iframe>
      </div>
    </details>
  </section>

  <section data-panel="nobreak" hidden>
    <h3>คำห้ามตัด (ไม่ให้ตัดกลางคำตอนขึ้นบรรทัดใหม่)</h3>
    <p class="hint">ผูกคำประสม ชื่อหน่วยงาน และชื่อคน ไม่ให้ถูกตัดแยกบรรทัด</p>
    <div class="row"><input type="text" id="nbIn" class="grow" placeholder="เพิ่มคำห้ามตัด เช่น ชื่อตำแหน่ง ชื่อคน" maxlength="400"><select id="nbGroup" class="sel" aria-label="หมวดของคำที่เพิ่ม" style="width:90px"></select><button type="button" class="tbtn primary" data-act="nbAdd">เพิ่ม</button></div>
    <div class="row"><label class="inline">ขอบเขต <select id="nbScope"><option value="page">หน้านี้</option><option value="all">ทุกหน้า</option></select></label>
      <button type="button" class="tbtn primary" data-act="nbApply">ผูกคำในเอกสาร</button><button type="button" class="tbtn" data-act="nbRemove">ถอดตัวผูก</button></div>
    
    <div class="row"><input type="search" id="nbFind" class="grow" placeholder="ค้นหาคำในรายการ" aria-label="ค้นหาในรายการคำห้ามตัด"><select id="nbFilter" class="sel" aria-label="กรองตามหมวด" style="width:90px"></select><select id="nbSort" class="sel" aria-label="เรียงลำดับ" style="width:95px"><option value="g">ตามหมวด</option><option value="a">ก–ฮ</option><option value="len">ยาว→สั้น</option><option value="new">ใหม่สุด</option></select></div>
    <div id="nbCount" class="hint"></div>
    <div id="nbStatus" class="hint"></div>
    <ul class="phrase-list" id="nbList"></ul>

    <details class="tools-fold">
      <summary><span class="fold-icon">📁</span> นำเข้า / ส่งออก / จัดการรายการ</summary>
      <div class="fold-body">
        <div class="row"><button type="button" class="tbtn" data-act="nbFromSel">เพิ่มจากข้อความที่เลือก</button><button type="button" class="tbtn" data-act="nbReset">คืนค่ารายการตั้งต้น</button></div>
        <div class="row"><button type="button" class="tbtn" data-act="nbOnAll">เปิดที่แสดงทั้งหมด</button><button type="button" class="tbtn" data-act="nbOffAll">ปิดที่แสดงทั้งหมด</button><button type="button" class="tbtn" data-act="nbDelShown">ลบที่แสดง</button></div>
        <div class="row"><button type="button" class="tbtn primary" data-act="nbExport">💾 บันทึกเป็นไฟล์</button><button type="button" class="tbtn" data-act="nbImport">📂 โหลดจากไฟล์</button><button type="button" class="tbtn" data-act="nbCopy">คัดลอกรายการ</button><input type="file" id="nbFile" accept=".json,.txt,.csv,application/json,text/plain" hidden></div>
      </div>
    </details>
  </section>

  <section data-panel="layout" hidden>
    <h3>ปรับให้สอดคล้องกันตามหนังสือราชการ</h3>
    <p class="hint">วิเคราะห์ทุกย่อหน้า แล้วเสนอการปรับทีละย่อหน้าให้สอดคล้องตามระเบียบสารบรรณ</p>
    <div class="row"><label class="inline">ขอบเขต <select id="lyScope"><option value="page">หน้านี้</option><option value="all">ทุกหน้า</option></select></label></div>
    <div class="row"><button type="button" class="tbtn primary" data-act="lyLocal">วิเคราะห์ (ในเครื่อง)</button><button type="button" class="tbtn" data-act="lyAi" id="lyAiBtn">ให้ AI วางแผนและวิเคราะห์</button></div>
    <div id="lyStatus" class="hint"></div>
    <div id="lyPlan"></div>
    <div class="row"><button type="button" class="tbtn" data-act="lyApplyAll" id="lyApplyAll" disabled>ใช้ทุกข้อที่เหลือ</button></div>
    <ul class="find-list" id="lyList"></ul>
  </section>

  <section data-panel="theme" hidden>
    <h3>หน้ากระดาษ & ระยะขอบ</h3>
    <div class="row"><label class="inline"><input type="checkbox" id="vwPaper"> แสดงเป็นกระดาษ A4 แนวตั้ง</label></div>
    <div class="row">
      <label class="inline grow">ระยะขอบกระดาษ <select id="vwMarginPreset" class="grow">
        <option value="standard">มาตรฐาน A4 (ซ้าย 3 ซม. ขวา 2 ซม.)</option>
        <option value="moderate">ปานกลาง (ซ้าย 2 ซม. ขวา 1.5 ซม.)</option>
        <option value="narrow">ขอบแคบ (ซ้าย 1.25 ซม. ขวา 1.25 ซม.)</option>
        <option value="compact">ชิดขอบ (ซ้าย 0.5 ซม. ขวา 0.5 ซม.)</option>
      </select></label>
    </div>
    <div class="row">
      <label class="inline grow">ความกว้างพิมพ์ <select id="vwPaperWidth" class="grow">
        <option value="16.25">16.25 ซม. (ค่าเริ่มต้นมาตรฐาน)</option>
        <option value="16">16 ซม. (A4 แนวตั้ง — มาตรฐานราชการ)</option>
        <option value="18">18 ซม. (กว้างปานกลาง)</option>
        <option value="20">20 ซม. (กว้างพิเศษ)</option>
        <option value="24.7">24.7 ซม. (A4 แนวนอน)</option>
        <option value="custom" id="vwCustomOpt">กำหนดเอง (ลากกั้นขวา)</option>
      </select></label>
      <button type="button" class="tbtn" id="btnResetWidth" title="คืนค่า 16.25 ซม. (ค่าเริ่มต้น)">คืนค่า 16.25 ซม.</button>
    </div>
    <p class="hint">ลากตัวเลื่อนกั้นขวา (mk-right) ไปทางขวาเพื่อขยายความกว้างกระดาษได้อิสระ (ดับเบิลคลิกที่กั้นขวาเพื่อคืนค่า 16.25 ซม.)</p>

    <details class="tools-fold">
      <summary><span class="fold-icon">📏</span> เส้นช่วยจัดและเครื่องหมายซ่อน (¶, เส้นบรรทัด, ตาราง)</summary>
      <div class="fold-body">
        <div class="row"><label class="inline"><input type="checkbox" id="vwBreaks"> เส้นแบ่งหน้าโดยประมาณ</label></div>
        <div class="row"><label class="inline"><input type="checkbox" id="vwGrid"> กระดาษกราฟ ตาราง 1 ซม.</label></div>
        <div class="row"><label class="inline"><input type="checkbox" id="vwLines"> แสดงเส้นประใต้ทุกบรรทัด</label></div>
        <div class="row" id="vwLineColors"></div>
        <div class="row"><label class="inline"><input type="checkbox" id="vwParaNum"> เลขที่ย่อหน้า</label> <label class="inline"><input type="checkbox" id="vwLineNum"> เลขที่บรรทัด</label></div>
        <div class="row"><label class="inline"><input type="checkbox" id="vwMarks"> แสดงเครื่องหมายซ่อน (¶) (Ctrl+Shift+8)</label></div>
        <div id="vwMarkList"></div>
      </div>
    </details>

    <details class="tools-fold">
      <summary><span class="fold-icon">🎨</span> โทนสีกระดาษและถนอมสายตา</summary>
      <div class="fold-body">
        <div id="themeList"></div>
        <div class="row" style="margin-top:8px"><span style="font-size:12px">แสงอุ่น:</span> <input type="range" id="warmth" min="0" max="60" step="5" class="grow" aria-label="ความอุ่นของสี"><span id="warmthVal"></span></div>
      </div>
    </details>
  </section>
</div>`;
    document.body.append(panel);

    // ปุ่มเปิดแผงในแถบด้านบน
    const openBtn = document.createElement('button');
    openBtn.type = 'button';
    openBtn.className = 'btn';
    openBtn.id = 'btnTools';
    openBtn.innerHTML = '<span class="sym">🛠️</span> <span class="txt">เครื่องมือ</span>';
    openBtn.title = 'เครื่องมือเสริม (ตรวจคำผิด, สถิติ, ปรับหน้ากระดาษ, ตั้งค่า)';
    openBtn.setAttribute('aria-controls', 'toolsPanel');
    $('.cpy').before(openBtn);
    function setOpen(open) {
      panel.hidden = !open;
      document.body.classList.toggle('tools-open', open);
      openBtn.setAttribute('aria-expanded', String(open));
      store.set(KEY.panel, open ? '1' : '0');
      window.dispatchEvent(new Event('resize'));          // ให้ซูมอัตโนมัติคำนวณพื้นที่ใหม่
    }
    openBtn.addEventListener('click', () => setOpen(panel.hidden));
    $('#toolsClose').addEventListener('click', () => setOpen(false));

    const onTab = {};
    const GROUP_OF = {
      num: 'text', find: 'text', phrase: 'text', nobreak: 'text',
      layout: 'format', style: 'format', theme: 'format',
      auto: 'audit', check: 'audit', ai: 'audit',
      file: 'file', paste: 'file', cloud: 'file'
    };
    const lastTabOfGroup = { text: 'num', format: 'layout', audit: 'auto', file: 'cloud' };

    function showTab(name) {
      if (!$(`section[data-panel="${name}"]`, panel)) name = 'num';
      const grp = GROUP_OF[name] || 'text';
      lastTabOfGroup[grp] = name;
      const nav = $('.tools-nav', panel);
      if (nav) nav.dataset.activeGroup = grp;
      for (const gb of $$('.tgroup-btn', panel)) gb.setAttribute('aria-selected', String(gb.dataset.group === grp));
      for (const b of $$('.tools-tabs button[data-tab], .tsub-btn', panel)) b.setAttribute('aria-selected', String(b.dataset.tab === name));
      for (const s of $$('section[data-panel]', panel)) s.hidden = s.dataset.panel !== name;
      store.set(KEY.tab, name);
      onTab[name]?.();
    }

    $('.tools-nav', panel)?.addEventListener('click', e => {
      const gb = e.target.closest('.tgroup-btn');
      if (gb) {
        const grp = gb.dataset.group;
        const targetTab = lastTabOfGroup[grp] || panel.querySelector(`.tsub-btn[data-group="${grp}"]`)?.dataset.tab;
        if (targetTab) showTab(targetTab);
        return;
      }
      const b = e.target.closest('button[data-tab]');
      if (b) showTab(b.dataset.tab);
    });
    $('.tools-tabs', panel)?.addEventListener('click', e => { const b = e.target.closest('button[data-tab]'); if (b) showTab(b.dataset.tab); });

    // ปุ่มในแผงไม่ดึงโฟกัสจากกล่องพิมพ์ ส่วนที่เลือกไว้จึงยังอยู่
    panel.addEventListener('mousedown', e => { if (e.target.closest('.tbtn, .find-list button, .symbols button, .tt-theme')) e.preventDefault(); });

    // ----- ตัวเลข -----
    const bahtIn = $('#bahtIn'), bahtOut = $('#bahtOut');
    const updateBaht = () => {
      const t = bahtText(bahtIn.value);
      bahtOut.textContent = bahtIn.value.trim() ? (t ? `(${t})` : 'ตัวเลขไม่ถูกต้อง') : '—';
      return t;
    };
    bahtIn.addEventListener('input', updateBaht);
    const fmtMoney = v => {
      const n = Number(toArabic(v).replace(/[,\s฿]|บาท/g, ''));
      return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    };
    $('#symbols').innerHTML = ['ฯ', 'ๆ', 'ฯลฯ', '฿', '๏', '๚', '๛', '•', '–', '—', '“', '”', '‘', '’', '…', '✓', '✗', '☐', '☑', '№', '§', '¶', '©', '→']
      .map(s => `<button type="button" data-sym="${esc(s)}" title="แทรก ${esc(s)}">${esc(s)}</button>`).join('');
    $('#symbols').addEventListener('click', e => { const b = e.target.closest('[data-sym]'); if (b) insertAtCursor(b.dataset.sym); });
    const refreshDateBtn = () => { $('#dateBtn').textContent = `แทรก “${thaiDate(new Date(), $('#dateThaiDigits').checked)}”`; };
    $('#dateThaiDigits').addEventListener('change', refreshDateBtn);
    refreshDateBtn();

    // ----- ตรวจคำ -----
    let scanItems = [];
    function renderScan() {
      const { found, mixedDigits } = scanOffline();
      scanItems = found;
      $('#fixAllBtn').disabled = !found.length;
      $('#scanSummary').textContent = (found.length ? `พบ ${found.length} จุดในหน้า ${ed.currentPage() + 1}` : `ไม่พบจุดผิดจากรายการที่ตรวจในหน้า ${ed.currentPage() + 1}`)
        + (mixedDigits ? ` · มีเลขไทย ${mixedDigits.thai} ตัว ปนกับเลขอารบิก ${mixedDigits.arabic} ตัว (แปลงให้เป็นแบบเดียวกันได้ในแท็บตัวเลข)` : '');
      $('#scanList').innerHTML = found.map((f, i) => `<li>
        <span class="k">${esc(f.kind)}</span>${f.wrong != null ? `<span class="w">${esc(show(f.wrong))}</span> → <span class="s">${esc(show(f.suggest)) || '(ลบ)'}</span>` : ''}
        <span class="n">${esc(f.note)}</span>
        <span class="acts"><button type="button" data-i="${i}" data-do="show">ดูในเอกสาร</button><button type="button" data-i="${i}" data-do="fix">แก้</button></span></li>`).join('');
    }
    // แสดงช่องว่างให้เห็น: ␣ = เว้นวรรคปกติ, ⍽ = เว้นวรรคห้ามตัดบรรทัด
    const show = s => s.replace(/ /g, '␣').replace(/\u00A0/g, '⍽');
    $('#scanList').addEventListener('click', e => {
      const b = e.target.closest('button[data-do]');
      if (!b) return;
      const item = scanItems[+b.dataset.i];
      if (b.dataset.do === 'show') selectItem(item);
      else { if (!applyFix(item)) say('ไม่พบข้อความนี้แล้ว'); renderScan(); }
    });

    // ----- AI -----
    const aiKey = $('#aiKey'), aiRemember = $('#aiRemember'), aiConsent = $('#aiConsent');
    const aiProvider = $('#aiProvider'), aiModel = $('#aiModel'), aiUrl = $('#aiUrl');
    aiProvider.innerHTML = Object.entries(PROVIDERS).map(([k, p]) => `<option value="${k}">${esc(p.label)}</option>`).join('');
    store.del(KEY.apiKey);                                         // คีย์แบบเก่าถูกย้ายไปเก็บแยกตามผู้ให้บริการแล้ว
    if (keys.claude && apiKey) store.set(keyStoreKey('claude'), keys.claude);
    const saveAiCfg = () => store.set(KEY.aiCfg, JSON.stringify({ ...aiCfg, provider }));
    function renderAiProvider() {
      const p = PROVIDERS[provider];
      aiProvider.value = provider;
      aiModel.value = modelOf(provider);
      aiModel.disabled = !!p.fixedModel;
      aiModel.title = p.fixedModel ? 'Claude ใช้รุ่นล่าสุดที่แนะนำ (Claude Opus 5.5)' : 'ชื่อรุ่นตามที่ผู้ให้บริการกำหนด แก้ได้';
      $('#aiUrlRow').hidden = provider !== 'custom';
      aiUrl.value = baseUrlOf();
      aiKey.placeholder = p.keyHint;
      aiKey.value = keys[provider];
      aiRemember.checked = !!store.get(keyStoreKey(provider));
      const dest = { claude: 'Anthropic', openai: 'OpenAI', gemini: 'Google' }[provider];
      $('#aiWarn').innerHTML = staysLocal()
        ? `เซิร์ฟเวอร์อยู่ในเครื่องนี้ (${esc(new URL(baseUrlOf()).host)}) ข้อความ<strong>ไม่ออกนอกเครื่อง</strong> — ต้องเปิดเซิร์ฟเวอร์และอนุญาต CORS ก่อน (Ollama: ตั้ง OLLAMA_ORIGINS=*)`
        : `ข้อความที่เลือก (หรือทั้งหน้าถ้าไม่ได้เลือก) จะถูก<strong>ส่งออกนอกเครื่องไปยัง ${esc(dest || new URL(baseUrlOf(), location.href).host)}</strong> ห้ามใช้กับเอกสารลับหรือข้อมูลส่วนบุคคล และมีค่าใช้จ่ายตาม API key ของคุณ`;
      aiConsent.closest('.row').hidden = staysLocal();
    }
    aiProvider.addEventListener('change', () => { provider = aiProvider.value; saveAiCfg(); renderAiProvider(); });
    aiModel.addEventListener('change', () => { aiCfg.models[provider] = aiModel.value.trim() || PROVIDERS[provider].model; saveAiCfg(); renderAiProvider(); });
    aiUrl.addEventListener('change', () => {
      const v = aiUrl.value.trim();
      if (v && !/^https?:\/\//i.test(v)) { $('#aiStatus').textContent = 'Base URL ต้องขึ้นต้นด้วย http:// หรือ https://'; return; }
      aiCfg.baseUrl = v || PROVIDERS.custom.baseUrl;
      saveAiCfg();
      renderAiProvider();
    });
    aiKey.addEventListener('input', () => { keys[provider] = aiKey.value.trim(); if (aiRemember.checked) store.set(keyStoreKey(provider), keys[provider]); });
    aiRemember.addEventListener('change', () => { if (aiRemember.checked && keys[provider]) store.set(keyStoreKey(provider), keys[provider]); else store.del(keyStoreKey(provider)); });
    renderAiProvider();
    const aiFold = $('#aiConfigFold', panel);
    if (aiFold) aiFold.open = !keys[provider] && !PROVIDERS[provider].keyOptional;
    let aiItems = [], aiBusy = false, aiRange = null;
    async function runAi(taskKey) {
      if (aiBusy) return;
      if (!keys[provider] && !PROVIDERS[provider].keyOptional) { $('#aiStatus').textContent = 'กรอก API key ก่อน'; aiKey.focus(); return; }
      if (!staysLocal() && !aiConsent.checked) { $('#aiStatus').textContent = 'ติ๊กยืนยันก่อนว่าข้อความนี้ส่งออกนอกเครื่องได้'; return; }
      const r = ed.range();
      aiRange = r.length ? { ...r } : null;
      const text = (r.length ? quill.getText(r.index, r.length) : quill.getText()).trim();
      if (!text) { $('#aiStatus').textContent = 'ยังไม่มีข้อความ'; return; }
      if (text.length > AI_MAX_CHARS) { $('#aiStatus').textContent = `ข้อความยาว ${text.length.toLocaleString()} ตัวอักษร เกิน ${AI_MAX_CHARS.toLocaleString()} — เลือกทีละส่วนแล้วลองใหม่`; return; }
      aiBusy = true;
      $$('[data-act=ai]', panel).forEach(b => { b.disabled = true; });
      $('#aiStatus').textContent = `กำลังส่ง${aiRange ? 'ส่วนที่เลือก' : `หน้า ${ed.currentPage() + 1}`} (${text.length.toLocaleString()} ตัวอักษร) ให้ ${PROVIDERS[provider].label} (${modelOf(provider)})… อาจใช้เวลาสักครู่`;
      $('#aiResult').innerHTML = '';
      try {
        const data = await askAi(taskKey, text);
        renderAi(taskKey, data);
        $('#aiStatus').textContent = `${TASKS[taskKey].label} — เสร็จแล้ว (ควรตรวจทานคำแนะนำของ AI ก่อนใช้)`;
      } catch (err) {
        $('#aiStatus').textContent = 'ไม่สำเร็จ: ' + aiErrorText(err);
      } finally {
        aiBusy = false;
        $$('[data-act=ai]', panel).forEach(b => { b.disabled = false; });
      }
    }
    function renderAi(taskKey, data) {
      const box = $('#aiResult');
      if (taskKey === 'check') {
        aiItems = (data.items || []).filter(it => it.wrong && it.wrong !== it.suggest).map(it => ({ ...it, index: aiRange?.index ?? 0, note: it.reason }));
        box.innerHTML = aiItems.length
          ? `<ul class="find-list">${aiItems.map((f, i) => `<li><span class="k">${esc(f.kind)}</span><span class="w">${esc(f.wrong)}</span> → <span class="s">${esc(f.suggest) || '(ลบ)'}</span><span class="n">${esc(f.reason)}</span><span class="acts"><button type="button" data-ai="${i}" data-do="show">ดูในเอกสาร</button><button type="button" data-ai="${i}" data-do="fix">แก้</button></span></li>`).join('')}</ul>`
          : '<div class="out">ไม่พบจุดที่ต้องแก้</div>';
      } else if (taskKey === 'formal') {
        box.innerHTML = `<div class="out" id="aiRewrite">${esc(data.rewritten)}</div><p class="hint">${esc(data.notes)}</p>
          <div class="row"><button type="button" class="tbtn primary" data-act="aiReplace">${aiRange ? 'แทนที่ส่วนที่เลือก' : 'แทนที่ทั้งหน้า'}</button><button type="button" class="tbtn" data-act="aiInsert">แทรกที่เคอร์เซอร์</button></div>`;
        box.dataset.text = data.rewritten;
      } else {
        box.innerHTML = `<div class="out">${(data.points || []).map(p => '• ' + esc(p)).join('\n')}</div>
          <div class="row"><button type="button" class="tbtn" data-act="aiInsertSummary">แทรกที่เคอร์เซอร์</button></div>`;
        box.dataset.text = (data.points || []).map(p => '• ' + p).join('\n');
      }
    }
    $('#aiResult').addEventListener('click', e => {
      const b = e.target.closest('button[data-ai]');
      if (!b) return;
      const item = aiItems[+b.dataset.ai];
      if (b.dataset.do === 'show') selectItem(item);
      else if (applyFix(item)) { b.closest('li').style.opacity = '.45'; b.disabled = true; }
      else say('ไม่พบข้อความนี้ในเอกสาร (อาจถูกแก้ไปแล้ว)');
    });
    function replaceRangeWithText(r, text) {
      // แทนที่ทั้งช่วง โดยคงรูปแบบตัวอักษรของตัวแรก (ย่อหน้าใหม่ใช้รูปแบบย่อหน้าเดิม)
      const attrs = attrsAt(quill.getContents(), r.index);
      quill.updateContents(new Delta().retain(r.index).delete(r.length).insert(text, attrs), 'user');
      quill.setSelection(r.index + text.length, 0, 'user');
    }

    // ----- ค้นหา -----
    const findRegex = flags => {
      const q = $('#findText').value;
      if (!q) return null;
      return new RegExp(reEsc(q), ($('#findCase').checked ? '' : 'i') + flags);
    };
    function findNext() {
      const re = findRegex('g');
      if (!re) { $('#findOut').textContent = 'พิมพ์คำที่ต้องการค้นหา'; return; }
      const text = docText(quill.getContents());
      const r = ed.range();
      re.lastIndex = r.index + r.length;
      let m = re.exec(text);
      if (!m) { re.lastIndex = 0; m = re.exec(text); }
      if (!m) { $('#findOut').textContent = `ไม่พบในหน้า ${ed.currentPage() + 1}`; return; }
      ed.useRange({ index: m.index, length: m[0].length });
      const count = (text.match(findRegex('g')) || []).length;
      $('#findOut').textContent = `พบ ${count} แห่งในหน้านี้`;
    }

    // ----- ธีม -----
    $('#themeList').innerHTML = Object.entries(THEMES).map(([k, t]) => `<button type="button" class="tt-theme" role="radio" data-theme="${k}" aria-checked="false"><i style="background:${t.paper};box-shadow:inset 0 0 0 5px ${t.page}"></i>${esc(t.label)}</button>`).join('');
    let themeKey = store.get(KEY.theme) || 'white';
    let warmth = +(store.get(KEY.warmth) || 0);
    const warmthIn = $('#warmth');
    warmthIn.value = warmth;
    $('#warmthVal').textContent = `${warmth}%`;
    applyTheme(themeKey, warmth);
    $('#themeList').addEventListener('click', e => {
      const b = e.target.closest('[data-theme]');
      if (!b) return;
      themeKey = b.dataset.theme;
      store.set(KEY.theme, themeKey);
      applyTheme(themeKey, warmth);
    });
    warmthIn.addEventListener('input', () => {
      warmth = +warmthIn.value;
      $('#warmthVal').textContent = `${warmth}%`;
      store.set(KEY.warmth, String(warmth));
      applyTheme(themeKey, warmth);
    });

    // ----- ปุ่มทั้งหมดในแผง -----
    const actions = {
      toThai() {
        const scope = $('#numScope').value;
        const label = scopeLabel(scope === 'selection' && !ed.range().length ? 'page' : scope);
        const n = replaceInDoc(scope, /[0-9]+/g, toThai);
        say(n ? `แปลงเป็นเลขไทยแล้ว ${n} จุด (${label})` : `ไม่พบเลขอารบิกใน${label}`);
      },
      toArabic() {
        const scope = $('#numScope').value;
        const label = scopeLabel(scope === 'selection' && !ed.range().length ? 'page' : scope);
        const n = replaceInDoc(scope, /[๐-๙]+/g, toArabic);
        say(n ? `แปลงเป็นเลขอารบิกแล้ว ${n} จุด (${label})` : `ไม่พบเลขไทยใน${label}`);
      },
      bahtFromSel() {
        const r = ed.range();
        if (!r.length) { say('เลือกตัวเลขจำนวนเงินในเอกสารก่อน'); return; }
        bahtIn.value = quill.getText(r.index, r.length).trim();
        updateBaht();
      },
      bahtInsert() {
        const t = updateBaht();
        if (t) insertAtCursor(`(${t})`); else say('กรอกจำนวนเงินให้ถูกต้องก่อน');
      },
      bahtInsertBoth() {
        const t = updateBaht();
        if (t) insertAtCursor(`${fmtMoney(bahtIn.value)} บาท (${t})`); else say('กรอกจำนวนเงินให้ถูกต้องก่อน');
      },
      dateToday() { insertAtCursor(thaiDate(new Date(), $('#dateThaiDigits').checked)); },
      scan() { renderScan(); },
      fixAll() {
        // แก้จากท้ายไปต้น ตำแหน่งของจุดที่เหลือจะได้ไม่เลื่อน
        let n = 0;
        for (const item of [...scanItems].sort((a, b) => b.index - a.index)) if (applyFix(item)) n++;
        say(`แก้แล้ว ${n} จุด (กดย้อนกลับได้)`);
        renderScan();
      },
      ai(btn) { runAi(btn.dataset.task); },
      aiReplace() {
        const text = $('#aiResult').dataset.text;
        if (!text) return;
        const r = aiRange || { index: 0, length: Math.max(0, quill.getLength() - 1) };
        if (!aiRange && !confirm('แทนที่ข้อความทั้งหน้าด้วยฉบับที่ AI เรียบเรียง? (กดย้อนกลับได้ รูปแบบพิเศษในหน้าอาจหาย)')) return;
        replaceRangeWithText(r, text);
        say('แทนที่ด้วยข้อความที่เรียบเรียงแล้ว (กดย้อนกลับได้)');
      },
      aiInsert() { const t = $('#aiResult').dataset.text; if (t) insertAtCursor(t); },
      aiInsertSummary() { const t = $('#aiResult').dataset.text; if (t) insertAtCursor(t); },
      findNext,
      replaceAll() {
        const re = findRegex('g');
        if (!re) { $('#findOut').textContent = 'พิมพ์คำที่ต้องการค้นหา'; return; }
        const scope = $('#findScope').value;
        if (scope === 'all' && !confirm('แทนที่ในทุกหน้า? หน้าที่ไม่ได้เปิดอยู่จะกดย้อนกลับไม่ได้')) return;
        const n = replaceInDoc(scope, re, $('#replText').value);
        $('#findOut').textContent = n ? `แทนที่แล้ว ${n} แห่ง` : 'ไม่พบคำที่ค้นหา';
      },
    };
    panel.addEventListener('click', e => {
      const b = e.target.closest('[data-act]');
      if (b && !b.disabled && actions[b.dataset.act]) actions[b.dataset.act](b);
    });
    $('#findText').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); findNext(); } });

    // ================= สไตล์ (preset) =================
    const BLOCK_KEYS = ['align', 'textalignlast', 'textindent', 'marginleft', 'marginright', 'lineheight', 'spacebefore', 'spaceafter'];
    const INLINE_KEYS = ['font', 'size', 'bold', 'italic', 'underline', 'letterspacing'];
    const fullBlock = o => Object.fromEntries(BLOCK_KEYS.map(k => [k, o[k] ?? false]));
    const SAMPLE_PRESETS = [
      { name: 'เนื้อความหนังสือราชการ', block: fullBlock({ align: 'justify', textindent: '2.5cm', lineheight: '100%' }), inline: { font: false, size: false, bold: false } },
      { name: 'เนื้อความ (ค่าเริ่มต้นเดิม)', block: fullBlock({ align: 'justify', textindent: '45px', lineheight: '150%' }), inline: { font: false, size: false, bold: false } },
      { name: 'ชื่อหนังสือ “บันทึกข้อความ”', block: fullBlock({ align: 'center', textindent: '0cm', lineheight: '100%' }), inline: { size: '29pt', bold: true } },
      { name: 'หัวข้อ (ตัวหนา ชิดซ้าย)', block: fullBlock({ align: 'left', textindent: '0cm', lineheight: '100%', spacebefore: '6pt' }), inline: { size: false, bold: true } },
      { name: 'เรื่อง / เรียน / อ้างถึง', block: fullBlock({ align: 'left', textindent: '0cm', lineheight: '100%' }), inline: { bold: false } },
      { name: 'ข้อย่อยแบบแขวน', block: fullBlock({ align: 'justify', marginleft: '3.25cm', textindent: '-0.75cm', lineheight: '100%' }), inline: {} },
      { name: 'คำลงท้าย / ลงชื่อ', block: fullBlock({ align: 'center', marginleft: '7cm', textindent: '0cm', lineheight: '100%' }), inline: { bold: false } },
    ];
    const ALIGN_TH = { left: 'ชิดซ้าย', center: 'กึ่งกลาง', right: 'ชิดขวา', justify: 'เสมอหน้าหลัง' };
    function describePreset(p) {
      const b = p.block, i = p.inline, bits = [];
      if (b.align) bits.push(b.textalignlast ? 'กระจายแบบไทย' : ALIGN_TH[b.align]);
      if (b.marginleft) bits.push(`กั้นซ้าย ${b.marginleft}`);
      if (b.textindent) bits.push(`ย่อหน้า ${b.textindent}`);
      if (b.marginright) bits.push(`กั้นขวา ${b.marginright}`);
      if (b.lineheight) bits.push(`บรรทัด ${b.lineheight}`);
      if (b.spacebefore) bits.push(`เว้นก่อน ${b.spacebefore}`);
      if (b.spaceafter) bits.push(`เว้นหลัง ${b.spaceafter}`);
      if (i.font) bits.push(i.font);
      if (i.size) bits.push(i.size);
      if (i.bold) bits.push('ตัวหนา');
      if (i.italic) bits.push('ตัวเอียง');
      if (i.underline) bits.push('ขีดเส้นใต้');
      if (i.letterspacing) bits.push(`ช่องไฟ ${i.letterspacing}`);
      return bits.join(' · ') || 'ค่าเริ่มต้น';
    }
    let myPresets = (() => { try { return JSON.parse(store.get(KEY.presets) || '[]'); } catch { return []; } })();
    const allPresets = () => [...SAMPLE_PRESETS, ...myPresets.map(p => ({ ...p, custom: true }))];
    function renderPresets() {
      $('#presetList').innerHTML = allPresets().map((p, i) => `<li><button type="button" class="preset" data-preset="${i}"><strong>${esc(p.name)}</strong><small>${esc(describePreset(p))}</small></button>${p.custom ? `<button type="button" class="del" data-preset-del="${i - SAMPLE_PRESETS.length}" title="ลบสไตล์นี้" aria-label="ลบสไตล์ ${esc(p.name)}">×</button>` : ''}</li>`).join('');
    }
    function applyPreset(p) {
      const r = ed.useRange(ed.range());
      quill.formatLine(r.index, r.length, p.block, 'user');
      if (Object.keys(p.inline).length) {
        const lines = r.length ? quill.getLines(r.index, r.length) : [quill.getLine(r.index)[0]];
        for (const line of lines.filter(Boolean)) {
          const len = line.length() - 1;
          if (len > 0) quill.formatText(quill.getIndex(line), len, p.inline, 'user');
        }
      }
      ed.useRange(r);
      say(`ใช้สไตล์ “${p.name}” แล้ว (กดย้อนกลับได้)`);
    }
    function capturePreset(name) {
      const [line] = quill.getLine(ed.range().index);
      if (!line) return null;
      const block = fullBlock(line.formats());
      const fi = quill.getFormat(quill.getIndex(line), Math.max(1, line.length() - 1));
      const inline = {};
      for (const k of INLINE_KEYS) if (!Array.isArray(fi[k])) inline[k] = fi[k] ?? false;
      return { name, block, inline };
    }
    $('#presetList').addEventListener('click', e => {
      const del = e.target.closest('[data-preset-del]');
      if (del) {
        const i = +del.dataset.presetDel;
        if (!confirm(`ลบสไตล์ “${myPresets[i].name}”?`)) return;
        myPresets.splice(i, 1);
        store.set(KEY.presets, JSON.stringify(myPresets));
        renderPresets();
        return;
      }
      const b = e.target.closest('[data-preset]');
      if (b) applyPreset(allPresets()[+b.dataset.preset]);
    });
    renderPresets();

    // ================= คำที่ใช้บ่อย =================
    const SAMPLE_PHRASES = [
      'ส่วนราชการ', 'ที่', 'วันที่', 'เรื่อง', 'เรียน', 'อ้างถึง', 'สิ่งที่ส่งมาด้วย', 'ตามที่', 'ด้วย', 'ในการนี้', 'ทั้งนี้',
      'ทั้งนี้ ตั้งแต่บัดนี้เป็นต้นไป', 'จึงเรียนมาเพื่อโปรดทราบ', 'จึงเรียนมาเพื่อโปรดพิจารณา',
      'จึงเรียนมาเพื่อโปรดพิจารณา หากเห็นชอบโปรดลงนามในหนังสือที่แนบมาพร้อมนี้', 'จึงเรียนมาเพื่อโปรดทราบและพิจารณาดำเนินการต่อไป',
      'จึงเรียนมาเพื่อโปรดทราบ และแจ้งผู้เกี่ยวข้องทราบต่อไปด้วย', 'ขอแสดงความนับถือ', 'ขอแสดงความนับถืออย่างยิ่ง',
      '(ลงชื่อ) ....................................................',
    ];
    let phrases = (() => { try { return JSON.parse(store.get(KEY.phrases) || 'null') || [...SAMPLE_PHRASES]; } catch { return [...SAMPLE_PHRASES]; } })();
    const savePhrases = () => store.set(KEY.phrases, JSON.stringify(phrases));
    function renderPhrases() {
      $('#phraseList').innerHTML = phrases.map((p, i) => `<li><button type="button" class="phrase" data-phrase="${i}" title="แทรก: ${esc(p)}">${esc(p)}</button><button type="button" class="del" data-phrase-del="${i}" title="ลบ" aria-label="ลบ ${esc(p)}">×</button></li>`).join('')
        || '<li class="hint">ยังไม่มีรายการ</li>';
    }
    function addPhrase(text) {
      const t = String(text || '').replace(/\s*\n\s*/g, ' ').trim();
      if (!t) { say('ยังไม่มีข้อความให้เพิ่ม'); return; }
      if (phrases.includes(t)) { say('มีคำนี้อยู่แล้ว'); return; }
      phrases.unshift(t);
      savePhrases();
      renderPhrases();
      say('เพิ่มคำที่ใช้บ่อยแล้ว');
    }
    $('#phraseList').addEventListener('click', e => {
      const del = e.target.closest('[data-phrase-del]');
      if (del) { phrases.splice(+del.dataset.phraseDel, 1); savePhrases(); renderPhrases(); return; }
      const b = e.target.closest('[data-phrase]');
      if (b) insertAtCursor(phrases[+b.dataset.phrase]);
    });
    $('#phraseIn').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); addPhrase(e.target.value); e.target.value = ''; } });
    renderPhrases();

    // ================= ไฟล์ =================
    let recent = [];
    let snapItems = [];
    const SNAP_REASON_TH = {
      auto: 'อัตโนมัติ',
      manual: 'บันทึกเอง',
      'before-restore': 'ก่อนกู้คืน',
      'before-new': 'ก่อนสร้างเอกสารใหม่',
      'before-open': 'ก่อนเปิดไฟล์ใหม่',
      'before-clear': 'ก่อนล้างเอกสาร',
      cloud: 'ก่อนโหลดจาก Cloud',
    };
    async function renderSnapshots() {
      const listEl = $('#snapList'), hintEl = $('#snapHint'), clearBtn = $('#snapClearBtn');
      if (!listEl) return;
      if (!ed.snapshots?.list) {
        listEl.innerHTML = '';
        if (hintEl) hintEl.textContent = 'เบราว์เซอร์นี้ไม่รองรับจุดกู้คืนอัตโนมัติ';
        if (clearBtn) clearBtn.disabled = true;
        return;
      }
      try {
        const items = await ed.snapshots.list();
        snapItems = Array.isArray(items) ? items : [];
      } catch {
        snapItems = [];
      }
      if (clearBtn) clearBtn.disabled = !snapItems.length;
      if (!snapItems.length) {
        listEl.innerHTML = '';
        if (hintEl) hintEl.textContent = 'ยังไม่มีจุดกู้คืน — ระบบจะบันทึกให้อัตโนมัติระหว่างพิมพ์ หรือกด “💾 บันทึกจุดกู้คืนตอนนี้”';
        return;
      }
      listEl.innerHTML = snapItems.map((s, i) => {
        const tsStr = s.ts ? new Date(s.ts).toLocaleString('th-TH', { dateStyle: 'short', timeStyle: 'medium' }) : '-';
        const reasonLabel = SNAP_REASON_TH[s.reason] || s.reason || 'อัตโนมัติ';
        const pages = s.pageCount ?? 1;
        const chars = typeof s.chars === 'number' ? s.chars.toLocaleString('th-TH') : '0';
        return `<li>
          <span class="k">${esc(reasonLabel)}</span><strong>${esc(s.name || 'เอกสารไม่มีชื่อ')}</strong>
          <span class="n">🕒 ${esc(tsStr)} · ${esc(String(pages))} หน้า · ${esc(chars)} ตัวอักษร</span>
          <span class="acts"><button type="button" data-snap-idx="${i}">กู้คืน</button></span>
        </li>`;
      }).join('');
      if (hintEl) hintEl.textContent = `มีทั้งหมด ${snapItems.length} จุดกู้คืน (เก็บในเครื่องนี้)`;
    }
    async function renderRecent() {
      $('#fileName').value = ed.docName();
      $('#fileLinkBtn').hidden = !ed.canUseFiles;
      if (!ed.canUseFiles) {
        $('#recentList').innerHTML = '';
        $('#recentHint').textContent = 'เบราว์เซอร์นี้จำไฟล์ล่าสุดไม่ได้ — ใช้ Chrome หรือ Edge หรือกด “เปิดไฟล์…” แล้วเลือกไฟล์ที่ดาวน์โหลดไว้';
        return;
      }
      recent = await ed.recentFiles();
      $('#recentList').innerHTML = recent.map((r, i) => `<li><strong>${esc(r.name)}</strong><span class="n">ใช้ล่าสุด ${esc(new Date(r.time).toLocaleString('th-TH'))}</span>
        <span class="acts"><button type="button" data-recent="${i}" data-do="open">เปิด</button><button type="button" data-recent="${i}" data-do="del">ลบจากรายการ</button></span></li>`).join('');
      $('#recentHint').textContent = recent.length
        ? 'เปิดไฟล์ร่างของแอปนี้แล้ว การแก้ไขจะบันทึกทับไฟล์นั้นอัตโนมัติ (เบราว์เซอร์อาจถามสิทธิ์ก่อน)'
        : 'ยังไม่มี — ไฟล์ที่ผูกด้วย “บันทึกลงไฟล์อัตโนมัติ” หรือเปิดด้วย “เปิดไฟล์…” จะแสดงที่นี่ (ไฟล์ที่ดาวน์โหลดให้เปิดด้วย “เปิดไฟล์…”)';
    }
    onTab.file = () => { renderRecent(); renderSnapshots(); };
    document.addEventListener('eoffice:recent', () => { if (!$('section[data-panel="file"]', panel).hidden) renderRecent(); });
    document.addEventListener('eoffice:snapshots-updated', () => { renderSnapshots(); });
    $('#snapList')?.addEventListener('click', async e => {
      const b = e.target.closest('[data-snap-idx]');
      if (!b || !ed.snapshots?.restore) return;
      const item = snapItems[+b.dataset.snapIdx];
      if (!item) return;
      const tsStr = item.ts ? new Date(item.ts).toLocaleString('th-TH') : '';
      if (!confirm(`กู้คืนเอกสาร “${item.name || 'เอกสารไม่มีชื่อ'}” จากเวลา ${tsStr} ใช่หรือไม่?`)) return;
      const ok = await ed.snapshots.restore(item.id);
      if (ok) {
        $('#fileName').value = ed.docName();
        say('กู้คืนจุดบันทึกเรียบร้อยแล้ว');
        await renderSnapshots();
      } else {
        say('ไม่พบจุดกู้คืนนี้แล้ว');
      }
    });
    renderSnapshots();
    $('#recentList').addEventListener('click', async e => {
      const b = e.target.closest('[data-recent]');
      if (!b) return;
      const r = recent[+b.dataset.recent];
      if (b.dataset.do === 'open') { if (await ed.openHandle(r.handle)) renderRecent(); }
      else { await ed.removeRecent(+b.dataset.recent); renderRecent(); }
    });
    $('#fileName').addEventListener('change', e => ed.setDocName(e.target.value));
    $('#docName').addEventListener('change', () => { $('#fileName').value = ed.docName(); });

    // ================= Cloud (Google Drive / Firebase) =================
    const cloudUserInfo = $('#cloudUserInfo', panel);
    const cloudUserPhoto = $('#cloudUserPhoto', panel);
    const cloudUserName = $('#cloudUserName', panel);
    const cloudUserEmail = $('#cloudUserEmail', panel);
    const cloudLoginPrompt = $('#cloudLoginPrompt', panel);
    const cloudFolderBox = $('#cloudFolderBox', panel);
    const cloudFolderName = $('#cloudFolderName', panel);
    const cloudFolderLink = $('#cloudFolderLink', panel);
    const cloudStatusMsg = $('#cloudStatusMsg', panel);
    const cloudDocBadge = $('#cloudDocBadge', panel);
    const cloudAutoSave = $('#cloudAutoSave', panel);
    const btnCloudSignIn = $('#btnCloudSignIn', panel);
    const btnCloudSignOut = $('#btnCloudSignOut', panel);
    const btnCloudSaveDoc = $('#btnCloudSaveDoc', panel);
    const btnCloudNewDoc = $('#btnCloudNewDoc', panel);
    const btnCloudShareDoc = $('#btnCloudShareDoc', panel);
    const btnCloudRefresh = $('#btnCloudRefresh', panel);
    const cloudDocList = $('#cloudDocList', panel);
    const cloudDocCount = $('#cloudDocCount', panel);
    const cloudConfigFold = $('#cloudConfigFold', panel);
    const gdriveClientIdIn = $('#gdriveClientIdIn', panel);
    const btnSaveGdriveClient = $('#btnSaveGdriveClient', panel);
    const btnClearGdriveClient = $('#btnClearGdriveClient', panel);
    const cloudCfgStatus = $('#cloudCfgStatus', panel);
    const currentOriginBadge = $('#currentOriginBadge', panel);

    let cloudStatusTimer = null;
    let cloudTokenExpiredAt = 0;
    function showCloudStatus(msg, type = 'synced', timeout = 4000) {
      if (!cloudStatusMsg) return;
      clearTimeout(cloudStatusTimer);
      cloudStatusMsg.textContent = msg;
      cloudStatusMsg.className = `cloud-status ${type}`;
      cloudStatusMsg.hidden = false;
      if (timeout) {
        cloudStatusTimer = setTimeout(() => { cloudStatusMsg.hidden = true; }, timeout);
      }
    }
    function showCloudTokenExpired(msg) {
      if (!cloudStatusMsg) return;
      clearTimeout(cloudStatusTimer);
      cloudTokenExpiredAt = Date.now();
      cloudStatusMsg.className = 'cloud-status error';
      cloudStatusMsg.hidden = false;
      cloudStatusMsg.innerHTML = `<span>⚠️ ${esc(msg || 'สิทธิ์การเชื่อมต่อ Google Drive หมดอายุแล้ว กรุณาต่ออายุสิทธิ์เพื่อบันทึกต่อ')}</span>`
        + `<button type="button" class="tbtn" id="btnCloudRenewToken">🔄 ต่ออายุสิทธิ์ Google Drive</button>`;
    }
    cloudStatusMsg?.addEventListener('click', async e => {
      const btn = e.target.closest('#btnCloudRenewToken');
      if (!btn) return;
      const c = window.eofficeCloud;
      if (!c) return;
      btn.disabled = true;
      btn.textContent = 'กำลังต่ออายุสิทธิ์…';
      try {
        if (typeof c.refreshToken === 'function') await c.refreshToken();
        else if (typeof c.signIn === 'function') await c.signIn();
        cloudTokenExpiredAt = 0;
        showCloudStatus('ต่ออายุสิทธิ์ Google Drive สำเร็จแล้ว', 'saved');
      } catch (err) {
        showCloudTokenExpired('ต่ออายุสิทธิ์ไม่สำเร็จ: ' + (err?.message || err));
      }
    });

    function renderCloudUser(u) {
      if (!cloudUserInfo) return;
      const c = window.eofficeCloud;
      if (u && u.uid) {
        cloudUserInfo.hidden = false;
        if (cloudLoginPrompt) cloudLoginPrompt.hidden = true;
        cloudUserName.textContent = u.name || 'ผู้ใช้งาน Google';
        cloudUserEmail.textContent = u.email || '';
        if (u.photo) {
          cloudUserPhoto.src = u.photo;
          cloudUserPhoto.hidden = false;
        } else {
          cloudUserPhoto.hidden = true;
        }
        if (cloudFolderBox) {
          const finfo = c?.getFolderInfo();
          if (cloudFolderLink && finfo?.link) cloudFolderLink.href = finfo.link;
          cloudFolderBox.hidden = false;
        }
      } else {
        cloudUserInfo.hidden = true;
        if (cloudLoginPrompt) cloudLoginPrompt.hidden = false;
        if (cloudFolderBox) cloudFolderBox.hidden = true;
      }
      updateCloudDocBadge();
    }

    function updateCloudDocBadge() {
      if (!cloudDocBadge) return;
      const c = window.eofficeCloud;
      if (!c) {
        cloudDocBadge.textContent = 'โมดูล Cloud กำลังโหลด…';
        return;
      }
      const u = c.getUser();
      const docId = c.getCloudDocId();
      if (!u) {
        cloudDocBadge.textContent = 'ยังไม่ได้เชื่อมต่อ Google Drive';
      } else if (docId) {
        cloudDocBadge.innerHTML = `📁 เชื่อมโยงใน Drive แล้ว <small style="color:var(--muted)">(${esc(docId.slice(0, 10))}…)</small>`;
      } else {
        cloudDocBadge.textContent = '📄 เอกสารใหม่ (ยังไม่ได้บันทึกลง Google Drive)';
      }
      if (cloudAutoSave) cloudAutoSave.checked = c.getAutoSave();
    }

    async function renderCloudDocList() {
      if (!cloudDocList) return;
      const c = window.eofficeCloud;
      if (!c || !c.getUser()) {
        cloudDocList.innerHTML = '<li style="color:var(--muted);justify-content:center;cursor:default">กรุณาล็อกอินด้วย Google เพื่อดูเอกสารในโฟลเดอร์</li>';
        if (cloudDocCount) cloudDocCount.textContent = '';
        return;
      }
      cloudDocList.innerHTML = '<li style="color:var(--muted);justify-content:center;cursor:default">กำลังโหลดรายการ…</li>';
      const docs = await c.listMyDocs();
      if (cloudDocCount) cloudDocCount.textContent = `(${docs.length} รายการ)`;
      if (!docs.length) {
        cloudDocList.innerHTML = '<li style="color:var(--muted);justify-content:center;cursor:default">ยังไม่มีเอกสารในโฟลเดอร์ — กดปุ่ม “📁 บันทึกลง Drive” เพื่อบันทึกไฟล์แรก</li>';
        return;
      }
      const curId = c.getCloudDocId();
      cloudDocList.innerHTML = docs.map(d => {
        const isCurrent = d.id === curId;
        const timeStr = d.updatedAt ? new Date(d.updatedAt).toLocaleDateString('th-TH', { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : '-';
        const sizeStr = d.size ? `${(d.size / 1024).toFixed(1)} KB` : '';
        return `<li class="${isCurrent ? 'current' : ''}" data-doc-id="${esc(d.id)}">
          <span class="doc-name" title="${esc(d.name)}">${isCurrent ? '📌 ' : '📄 '}${esc(d.name || 'เอกสารไม่มีชื่อ')}</span>
          ${sizeStr ? `<span style="font-size:11px;color:var(--muted)">${sizeStr}</span>` : ''}
          <span class="doc-time">${timeStr}</span>
          <span class="doc-acts">
            ${d.webViewLink ? `<a href="${esc(d.webViewLink)}" target="_blank" rel="noopener" class="tbtn" style="text-decoration:none;display:inline-flex;align-items:center;padding:2px 6px;font-size:11px" title="เปิดดูใน Google Drive">Drive ↗</a>` : ''}
            <button type="button" data-cloud-act="del" data-doc-id="${esc(d.id)}" data-doc-name="${esc(d.name)}" title="ลบไฟล์นี้">🗑️</button>
          </span>
        </li>`;
      }).join('');
    }

    function renderCloudConfig() {
      const c = window.eofficeCloud;
      if (!c) return;
      const cid = c.getGdriveClientId?.() || '';
      if (gdriveClientIdIn) gdriveClientIdIn.value = cid;
      if (!cid && cloudConfigFold) cloudConfigFold.open = true;

      if (currentOriginBadge) {
        const origin = window.location.origin;
        if (origin && origin !== 'null' && !origin.startsWith('file:')) {
          currentOriginBadge.textContent = origin;
        } else {
          currentOriginBadge.innerHTML = '<code>http://localhost:8080</code> (แนะนำเปิดผ่าน localhost)';
        }
      }
    }

    // Bind Cloud Events
    document.addEventListener('eoffice:cloud:ready', e => {
      cloudTokenExpiredAt = 0;
      renderCloudUser(e.detail?.user || window.eofficeCloud?.getUser());
      renderCloudDocList();
    });
    document.addEventListener('eoffice:cloud:saving', () => showCloudStatus('กำลังบันทึกไปยัง Google Drive…', 'saving', 0));
    document.addEventListener('eoffice:cloud:saved', e => {
      cloudTokenExpiredAt = 0;
      showCloudStatus(`บันทึกเรียบร้อย (${e.detail.name})`, 'saved');
      updateCloudDocBadge();
      renderCloudDocList();
    });
    document.addEventListener('eoffice:cloud:loading', () => showCloudStatus('กำลังโหลดเอกสารจาก Google Drive…', 'saving', 0));
    document.addEventListener('eoffice:cloud:loaded', e => {
      cloudTokenExpiredAt = 0;
      showCloudStatus(`โหลดสำเร็จ: ${e.detail.name}`, 'saved');
      updateCloudDocBadge();
      renderCloudDocList();
    });
    document.addEventListener('eoffice:cloud:token-expired', e => {
      showCloudTokenExpired(e.detail?.message);
    });
    document.addEventListener('eoffice:cloud:error', e => {
      if (cloudTokenExpiredAt && Date.now() - cloudTokenExpiredAt < 1000) return;
      showCloudStatus(e.detail.message, 'error', 6000);
    });
    document.addEventListener('eoffice:cloud:deleted', () => {
      updateCloudDocBadge();
      renderCloudDocList();
    });
    document.addEventListener('eoffice:cloud:new', () => updateCloudDocBadge());
    document.addEventListener('eoffice:cloud:signout', () => {
      cloudTokenExpiredAt = 0;
      renderCloudUser(null);
      renderCloudDocList();
    });
    document.addEventListener('eoffice:cloud:need-config', () => {
      if (cloudConfigFold) cloudConfigFold.open = true;
      if (cloudCfgStatus) {
        cloudCfgStatus.style.color = '#991b1b';
        cloudCfgStatus.textContent = 'กรุณาใส่ Google Client ID ด้านล่างก่อนเข้าสู่ระบบ';
      }
    });

    // UI Click Handlers
    btnCloudSignIn?.addEventListener('click', async () => {
      const c = window.eofficeCloud;
      if (!c) return;

      if (window.location.protocol === 'file:') {
        showCloudStatus('⚠️ Google ไม่อนุญาตให้ล็อกอินจาก file:// กรุณาเปิดผ่านเซิร์ฟเวอร์ในเครื่อง เช่น http://localhost:8080 (ดับเบิลคลิก start-server.bat)', 'error', 9000);
        if (cloudConfigFold) {
          cloudConfigFold.open = true;
          cloudConfigFold.scrollIntoView({ behavior: 'smooth' });
        }
        return;
      }

      if (!c.isConfigured()) {
        cloudConfigFold.open = true;
        cloudCfgStatus.style.color = '#991b1b';
        cloudCfgStatus.textContent = 'กรุณาใส่ Google Client ID ด้านล่างก่อนเข้าสู่ระบบ';
        showCloudStatus('กรุณาใส่ Google Client ID ด้านล่างก่อนเข้าสู่ระบบ', 'error', 6000);
        cloudConfigFold.scrollIntoView({ behavior: 'smooth' });
        gdriveClientIdIn?.focus();
        return;
      }
      try {
        showCloudStatus('กำลังเปิดหน้าต่างเข้าสู่ระบบ Google…', 'saving', 4000);
        await c.signIn();
      } catch (err) {
        showCloudStatus('เข้าสู่ระบบไม่สำเร็จ: ' + err.message, 'error', 8000);
      }
    });

    btnCloudSignOut?.addEventListener('click', async () => {
      if (confirm('ต้องการออกจากระบบ Google หรือไม่?')) {
        await window.eofficeCloud?.signOut();
      }
    });

    btnCloudSaveDoc?.addEventListener('click', async () => {
      const c = window.eofficeCloud;
      if (!c) return;
      if (!c.getUser()) {
        showCloudStatus('กรุณากดปุ่ม "เข้าสู่ระบบด้วย Google" ด้านบนก่อนบันทึก', 'error', 5000);
        btnCloudSignIn?.scrollIntoView({ behavior: 'smooth' });
        return;
      }
      await c.saveToCloud();
    });

    btnCloudNewDoc?.addEventListener('click', () => {
      window.eofficeCloud?.newCloudDoc();
      showCloudStatus('ตั้งเป็นเอกสารใหม่แล้ว เมื่อบันทึกจะสร้างไฟล์ใหม่ใน Google Drive', 'synced');
    });

    btnCloudShareDoc?.addEventListener('click', async () => {
      const c = window.eofficeCloud;
      if (!c) return;
      const link = c.getShareLink();
      if (link) {
        window.open(link, '_blank');
      } else {
        showCloudStatus('ต้องบันทึกเอกสารลง Google Drive ก่อนเปิดดูใน Drive', 'error');
      }
    });

    btnCloudRefresh?.addEventListener('click', () => renderCloudDocList());

    cloudAutoSave?.addEventListener('change', e => {
      window.eofficeCloud?.setAutoSave(e.target.checked);
      if (e.target.checked && !window.eofficeCloud?.getCloudDocId()) {
        showCloudStatus('เปิดบันทึกอัตโนมัติแล้ว — จะเริ่มทำงานเมื่อบันทึกเอกสารครั้งแรก', 'synced');
      }
    });

    cloudDocList?.addEventListener('click', async e => {
      if (e.target.closest('a')) return;
      const c = window.eofficeCloud;
      if (!c) return;
      const actBtn = e.target.closest('[data-cloud-act]');
      if (actBtn) {
        const act = actBtn.dataset.cloudAct;
        const docId = actBtn.dataset.docId;
        if (act === 'del') {
          const name = actBtn.dataset.docName || 'เอกสารนี้';
          if (confirm(`ต้องการลบ "${name}" ออกจาก Google Drive ใช่หรือไม่?`)) {
            await c.deleteDoc(docId);
          }
        }
        return;
      }

      const li = e.target.closest('li[data-doc-id]');
      if (li) {
        const docId = li.dataset.docId;
        if (confirm('ต้องการเปิดเอกสารนี้จาก Google Drive ใช่หรือไม่? (หากมีข้อความที่ยังไม่บันทึกอาจสูญหาย)')) {
          await c.loadFromCloud(docId);
        }
      }
    });

    btnSaveGdriveClient?.addEventListener('click', () => {
      try {
        const val = (gdriveClientIdIn?.value || '').trim();
        if (!val) throw new Error('กรุณาใส่ Google Client ID');
        if (!val.includes('.apps.googleusercontent.com') && !val.includes('.')) {
          throw new Error('รูปแบบ Client ID ต้องลงท้ายด้วย .apps.googleusercontent.com');
        }
        window.eofficeCloud?.setGdriveClientId(val);
        cloudCfgStatus.style.color = '#065f46';
        cloudCfgStatus.textContent = 'บันทึก Client ID สำเร็จ! กดปุ่มเข้าสู่ระบบด้านบนได้เลย';
        window.eofficeCloud?.init();
      } catch (err) {
        cloudCfgStatus.style.color = '#991b1b';
        cloudCfgStatus.textContent = err.message;
      }
    });

    btnClearGdriveClient?.addEventListener('click', () => {
      if (confirm('ต้องการล้างค่า Google Client ID หรือไม่?')) {
        window.eofficeCloud?.setGdriveClientId('');
        if (gdriveClientIdIn) gdriveClientIdIn.value = '';
        cloudCfgStatus.textContent = 'ล้างค่าแล้ว';
      }
    });

    onTab.cloud = () => {
      renderCloudUser(window.eofficeCloud?.getUser());
      renderCloudDocList();
      renderCloudConfig();
    };

    // ================= แม่แบบบันทึกข้อความ =================
    // ตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยงานสารบรรณ: หัว "บันทึกข้อความ" 29 pt ตัวหนา, หัวข้อ ส่วนราชการ/ที่/วันที่/เรื่อง 20 pt ตัวหนา,
    // เนื้อความ 16 pt ย่อหน้า 2.5 ซม. บรรทัดเดี่ยว, ลงชื่อกึ่งกลางครึ่งขวาของหน้า
    const GARUDA_KEY = 'eoffice-editor:garuda';
    const CM_PX = 96 / 2.54;
    // ใช้ตัวเลขแบบเดียวกับเลขรายการที่ตั้งไว้ (เลขไทย/อารบิก)
    const today = () => thaiDate(new Date(), ed.settings().listDigits === 'thai');
    const garudaEmbed = heightCm => {
      const src = store.get(GARUDA_KEY);
      return src ? [{ insert: { image: src }, attributes: { height: String(Math.round(heightCm * CM_PX)) } }] : [{ insert: '(ครุฑ)' }];
    };
    function memoTemplate() {
      const head = { align: 'left', textindent: '0cm', lineheight: '100%' };
      const body = { align: 'justify', textindent: '2.5cm', lineheight: '100%' };
      const sign = { align: 'center', marginleft: '7cm', textindent: '0cm', lineheight: '100%' };
      const label = { bold: true, size: '20pt' };
      // ครุฑ 1.5 ซม. ชิดซ้าย แล้วใช้จุดแท็บ 5.9 ซม. ให้ “บันทึกข้อความ” (29 pt กว้างราว 4.1 ซม.) อยู่กึ่งกลางบรรทัด 16 ซม.
      return new Delta([...garudaEmbed(1.5), { insert: '\t' }])
        .insert('บันทึกข้อความ', { bold: true, size: '29pt' }).insert('\n', { ...head, tabsize: '5.9cm' })
        .insert('ส่วนราชการ', label).insert('  (ชื่อส่วนราชการเจ้าของเรื่อง โทร. ...)').insert('\n', head)
        .insert('ที่', label).insert('  (รหัส)/\t').insert('วันที่', label).insert(`  ${today()}`).insert('\n', { ...head, tabsize: '8cm' })
        .insert('เรื่อง', label).insert('  (สรุปเรื่องสั้น ๆ ที่สุด)').insert('\n', head)
        .insert('\n', head)
        .insert('เรียน  (ตำแหน่งของผู้รับ)').insert('\n', head)
        .insert('\n', head)
        .insert('(ส่วนเหตุ) ตามที่/ด้วย ...').insert('\n', body)
        .insert('(ส่วนรายละเอียด) ...').insert('\n', body)
        .insert('(ส่วนความประสงค์) จึงเรียนมาเพื่อโปรดพิจารณา').insert('\n', body)
        .insert('\n', head)
        .insert('\n', head)
        .insert('(....................................................)').insert('\n', sign)
        .insert('(ตำแหน่ง)').insert('\n', sign);
    }
    // หนังสือภายนอก: ครุฑ 3 ซม. กึ่งกลาง, ที่ ชิดซ้าย + ส่วนราชการผู้ส่งเริ่มที่ 10 ซม., วันที่เริ่มกลางหน้า,
    // ขอแสดงความนับถือ/ลงชื่อ/ตำแหน่ง ที่ครึ่งขวา, ท้ายหนังสือเป็นส่วนราชการเจ้าของเรื่องและช่องทางติดต่อ
    function letterTemplate() {
      const head = { align: 'left', textindent: '0cm', lineheight: '100%' };
      const addr = { ...head, marginleft: '10cm' };
      const body = { align: 'justify', textindent: '2.5cm', lineheight: '100%' };
      const sign = { align: 'center', marginleft: '7cm', textindent: '0cm', lineheight: '100%' };
      return new Delta(garudaEmbed(3)).insert('\n', { ...head, align: 'center' })
        .insert('ที่ (รหัส)/\t(ส่วนราชการเจ้าของหนังสือ)').insert('\n', { ...head, tabsize: '10cm' })
        .insert('(ที่ตั้ง)').insert('\n', addr)
        .insert('(รหัสไปรษณีย์)').insert('\n', addr)
        .insert('\n', head)
        .insert(today()).insert('\n', { ...head, marginleft: '8cm' })
        .insert('\n', head)
        .insert('เรื่อง  (สรุปเรื่องสั้น ๆ ที่สุด)').insert('\n', head)
        .insert('\n', head)
        .insert('เรียน  (คำขึ้นต้นและตำแหน่งผู้รับ)').insert('\n', head)
        .insert('\n', head)
        .insert('อ้างถึง  (ถ้ามี)').insert('\n', head)
        .insert('\n', head)
        .insert('สิ่งที่ส่งมาด้วย  (ถ้ามี)').insert('\n', head)
        .insert('\n', head)
        .insert('(ส่วนเหตุ) ตามที่/ด้วย ...').insert('\n', body)
        .insert('(ส่วนรายละเอียด) ...').insert('\n', body)
        .insert('(ส่วนความประสงค์) จึงเรียนมาเพื่อโปรดพิจารณา').insert('\n', body)
        .insert('\n', head)
        .insert('ขอแสดงความนับถือ').insert('\n', sign)
        .insert('\n', head)
        .insert('\n', head)
        .insert('\n', head)
        .insert('(ชื่อเต็มผู้ลงนาม)').insert('\n', sign)
        .insert('(ตำแหน่ง)').insert('\n', sign)
        .insert('\n', head)
        .insert('\n', head)
        .insert('(ส่วนราชการเจ้าของเรื่อง)').insert('\n', head)
        .insert('โทร. ...').insert('\n', head)
        .insert('ไปรษณีย์อิเล็กทรอนิกส์ ...').insert('\n', head);
    }
    function insertTemplate(delta, name, firstPlaceholder) {
      if (quill.getLength() > 1) {
        if (!confirm(`หน้านี้มีข้อความอยู่แล้ว — สร้าง${name}ในหน้าใหม่ต่อจากหน้านี้หรือไม่?`)) return;
        ed.addPage();
      }
      quill.setContents(delta, 'user');
      // เลือกข้อความในวงเล็บแรกไว้ให้พิมพ์ทับได้ทันที
      const text = docText(quill.getContents()), i = text.indexOf(firstPlaceholder);
      if (i >= 0) quill.setSelection(i, text.indexOf(')', i) - i + 1, 'user');
      say(`สร้างแม่แบบ${name}แล้ว — พิมพ์ทับข้อความในวงเล็บได้เลย`);
    }

    // ----- การตั้งค่าเอกสาร / จุดแท็บ / รูปครุฑ -----
    const setProfile = $('#setProfile');
    setProfile.innerHTML = Object.entries(ed.profiles).map(([k, p]) => `<option value="${k}">${esc(p.label)}</option>`).join('');
    function renderSettings() {
      const s = ed.settings();
      setProfile.value = s.profile;
      $('#setListDigits').value = s.listDigits;
      $('#setPageNum').checked = s.pageNumbers;
      $('#setPageDigits').value = s.pageDigits;
      $('#setPageDigits').disabled = !s.pageNumbers;
      const g = store.get(GARUDA_KEY);
      $('#garudaPrev').hidden = !g;
      if (g) $('#garudaPrev').src = g;
      $('#garudaClear').disabled = !g;
    }
    setProfile.addEventListener('change', () => { ed.setSetting('profile', setProfile.value); say(`มาตรฐานเอกสาร: ${ed.profiles[setProfile.value].label}`); });
    $('#setListDigits').addEventListener('change', e => ed.setSetting('listDigits', e.target.value));
    $('#setPageNum').addEventListener('change', e => { ed.setSetting('pageNumbers', e.target.checked); renderSettings(); });
    $('#setPageDigits').addEventListener('change', e => ed.setSetting('pageDigits', e.target.value));
    $('#tabChips').addEventListener('mousedown', e => e.preventDefault());
    $('#tabChips').addEventListener('click', e => {
      const b = e.target.closest('[data-tabsize]');
      if (!b) return;
      const r = ed.useRange(ed.range());
      quill.formatLine(r.index, r.length, 'tabsize', b.dataset.tabsize || false, 'user');
      say(b.dataset.tabsize ? `ตั้งจุดแท็บ ${b.textContent} ให้ย่อหน้านี้แล้ว` : 'ใช้จุดแท็บปกติ');
      markTabChip();
    });
    function markTabChip() {
      const [line] = quill.getLine(ed.range().index);
      const cur = line?.formats().tabsize || '';
      for (const c of $$('#tabChips [data-tabsize]')) c.setAttribute('aria-checked', String(c.dataset.tabsize === cur));
    }
    quill.on('selection-change', r => { if (r && !$('section[data-panel="style"]', panel).hidden) markTabChip(); });
    onTab.style = () => { renderSettings(); markTabChip(); };
    $('#garudaFile').addEventListener('change', e => {
      const f = e.target.files[0];
      e.target.value = '';
      if (!f) return;
      if (f.size > 400 * 1024) { say('รูปครุฑใหญ่เกิน 400 KB — ลดขนาดรูปก่อน'); return; }
      const rd = new FileReader();
      rd.onload = () => {
        store.set(GARUDA_KEY, rd.result);
        if (store.get(GARUDA_KEY) !== rd.result) { say('บันทึกรูปครุฑในเบราว์เซอร์ไม่ได้ (พื้นที่เต็ม)'); return; }
        renderSettings();
        say('บันทึกรูปครุฑแล้ว — ใช้กับแม่แบบครั้งถัดไป');
      };
      rd.readAsDataURL(f);
    });

    Object.assign(actions, {
      tplMemo: () => insertTemplate(memoTemplate(), 'บันทึกข้อความ', '(ชื่อส่วนราชการ'),
      tplLetter: () => insertTemplate(letterTemplate(), 'หนังสือภายนอก', '(รหัส)'),
      garudaPick: () => $('#garudaFile').click(),
      garudaClear() { store.del(GARUDA_KEY); renderSettings(); say('ลบรูปครุฑแล้ว'); },
      nbsp: () => insertAtCursor('\u00A0'),
      presetSave() {
        const name = $('#presetName').value.trim();
        if (!name) { say('ตั้งชื่อสไตล์ก่อน'); $('#presetName').focus(); return; }
        const p = capturePreset(name);
        if (!p) return;
        const i = myPresets.findIndex(x => x.name === name);
        if (i >= 0) { if (!confirm(`มีสไตล์ชื่อ “${name}” แล้ว บันทึกทับหรือไม่?`)) return; myPresets[i] = p; }
        else myPresets.push(p);
        store.set(KEY.presets, JSON.stringify(myPresets));
        $('#presetName').value = '';
        renderPresets();
        say(`บันทึกสไตล์ “${name}” แล้ว — ${describePreset(p)}`);
      },
      phraseAdd() { addPhrase($('#phraseIn').value); $('#phraseIn').value = ''; },
      phraseFromSel() {
        const r = ed.range();
        if (!r.length) { say('เลือกข้อความในเอกสารก่อน'); return; }
        addPhrase(quill.getText(r.index, r.length));
      },
      phraseReset() {
        if (!confirm('คืนค่ารายการคำที่ใช้บ่อยเป็นชุดตัวอย่าง? คำที่เพิ่มเองจะหายไป')) return;
        phrases = [...SAMPLE_PHRASES];
        savePhrases();
        renderPhrases();
      },
      fileDownload() {
        if ($('#fileName').value.trim() !== ed.docName()) ed.setDocName($('#fileName').value);
        ed.saveDraft();
        $('#fileName').value = ed.docName();
      },
      fileLink() {
        if ($('#fileName').value.trim() !== ed.docName()) ed.setDocName($('#fileName').value);
        ed.fileAutosave();
      },
      fileOpen() { ed.openPicker(); },
      async snapCreate() {
        if (!ed.snapshots?.create) { say('ระบบจุดกู้คืนยังไม่พร้อม'); return; }
        await ed.snapshots.create('manual');
        await renderSnapshots();
        say('บันทึกจุดกู้คืนเรียบร้อยแล้ว');
      },
      async snapClear() {
        if (!ed.snapshots?.clear) return;
        if (!confirm('ล้างประวัติจุดกู้คืนทั้งหมดในเครื่องนี้ใช่หรือไม่?')) return;
        await ed.snapshots.clear();
        await renderSnapshots();
        say('ล้างประวัติจุดกู้คืนแล้ว');
      },
    });

    // ================= เครื่องคิดเลข =================
    // ตัวแยกนิพจน์เอง (ไม่ใช้ eval): + − × ÷ วงเล็บ ทศนิยม และ % (หาร 100) รับเลขไทยและเครื่องหมายคั่นหลักพันได้
    function calculate(input) {
      const s = toArabic(String(input)).replace(/[,\s]/g, '').replace(/×|x|X/g, '*').replace(/÷/g, '/').replace(/−|–/g, '-');
      if (!s) return null;
      let i = 0;
      const fail = msg => { throw new Error(msg); };
      const number = () => {
        const m = /^(\d+\.?\d*|\.\d+)/.exec(s.slice(i));
        if (!m) fail('รูปแบบไม่ถูกต้อง');
        i += m[0].length;
        return parseFloat(m[0]);
      };
      const factor = () => {
        if (s[i] === '+') { i++; return factor(); }
        if (s[i] === '-') { i++; return -factor(); }
        let v;
        if (s[i] === '(') { i++; v = sum(); if (s[i++] !== ')') fail('วงเล็บไม่ครบ'); }
        else v = number();
        while (s[i] === '%') { i++; v /= 100; }
        return v;
      };
      const product = () => {
        let v = factor();
        while (s[i] === '*' || s[i] === '/') {
          const op = s[i++], r = factor();
          if (op === '/' && r === 0) fail('หารด้วยศูนย์ไม่ได้');
          v = op === '*' ? v * r : v / r;
        }
        return v;
      };
      const sum = () => {
        let v = product();
        while (s[i] === '+' || s[i] === '-') { const op = s[i++], r = product(); v = op === '+' ? v + r : v - r; }
        return v;
      };
      const v = sum();
      if (i < s.length) fail('รูปแบบไม่ถูกต้อง');
      if (!Number.isFinite(v)) fail('ผลลัพธ์ใหญ่เกินไป');
      return +v.toFixed(10);
    }
    const calcBox = document.createElement('div');
    calcBox.className = 'calc';
    calcBox.id = 'calc';
    calcBox.hidden = true;
    calcBox.setAttribute('role', 'dialog');
    calcBox.setAttribute('aria-label', 'เครื่องคิดเลข');
    const KEYS = ['C', '(', ')', '⌫', '7', '8', '9', '÷', '4', '5', '6', '×', '1', '2', '3', '−', '0', '.', '%', '+'];
    calcBox.innerHTML = `
<div class="calc-head" id="calcHead"><span>🧮 เครื่องคิดเลข</span><button type="button" class="tools-x" id="calcClose" aria-label="ปิดเครื่องคิดเลข">×</button></div>
<input type="text" id="calcIn" class="calc-in" inputmode="decimal" autocomplete="off" spellcheck="false" placeholder="เช่น 1,250×12+7%" aria-label="นิพจน์">
<div class="calc-out" id="calcOut" aria-live="polite">0</div>
<div class="calc-keys">${KEYS.map(k => `<button type="button" data-key="${k}"${/[÷×−+%()]/.test(k) ? ' class="op"' : k === 'C' || k === '⌫' ? ' class="fn"' : ''}>${k}</button>`).join('')}<button type="button" data-key="=" class="eq">=</button></div>
<div class="row"><button type="button" class="tbtn" data-calc="insert">แทรกผลลัพธ์</button><button type="button" class="tbtn" data-calc="copy">คัดลอก</button><label class="inline"><input type="checkbox" id="calcComma" checked> คั่นหลักพัน</label></div>
<ul class="calc-hist" id="calcHist"></ul>`;
    document.body.append(calcBox);
    const calcIn = $('#calcIn'), calcOut = $('#calcOut');
    let calcResult = null;
    const fmtNum = v => ($('#calcComma').checked ? v.toLocaleString('en-US', { maximumFractionDigits: 10 }) : String(v));
    function calcPreview() {
      try {
        calcResult = calculate(calcIn.value);
        calcOut.textContent = calcResult === null ? '0' : `= ${fmtNum(calcResult)}`;
        calcOut.classList.remove('err');
      } catch (err) {
        calcResult = null;
        calcOut.textContent = err.message;
        calcOut.classList.add('err');
      }
    }
    function calcEquals() {
      calcPreview();
      if (calcResult === null) return;
      const li = document.createElement('li');
      li.textContent = `${calcIn.value} = ${fmtNum(calcResult)}`;
      li.dataset.value = String(calcResult);
      $('#calcHist').prepend(li);
      while ($('#calcHist').children.length > 6) $('#calcHist').lastChild.remove();
      calcIn.value = String(calcResult);
    }
    calcIn.addEventListener('input', calcPreview);
    calcIn.addEventListener('keydown', e => {
      if (e.key === 'Enter') { e.preventDefault(); calcEquals(); }
      if (e.key === 'Escape') calcBox.hidden = true;
    });
    $('#calcComma').addEventListener('change', calcPreview);
    calcBox.addEventListener('mousedown', e => { if (e.target.closest('.calc-keys button, [data-calc], .calc-hist li')) e.preventDefault(); });
    calcBox.addEventListener('click', e => {
      const k = e.target.closest('[data-key]')?.dataset.key;
      if (k) {
        if (k === 'C') calcIn.value = '';
        else if (k === '⌫') calcIn.value = calcIn.value.slice(0, -1);
        else if (k === '=') { calcEquals(); return; }
        else calcIn.value += k;
        calcPreview();
        return;
      }
      const act = e.target.closest('[data-calc]')?.dataset.calc;
      if (act && calcResult !== null) {
        const text = fmtNum(calcResult);
        if (act === 'insert') insertAtCursor(text);
        else navigator.clipboard?.writeText(text).then(() => say(`คัดลอก ${text} แล้ว`), () => say('คัดลอกไม่ได้'));
      }
      const h = e.target.closest('.calc-hist li');
      if (h) { calcIn.value = h.dataset.value; calcPreview(); }
    });
    $('#calcClose').addEventListener('click', () => { calcBox.hidden = true; });
    $('#btnCalc').addEventListener('click', () => {
      calcBox.hidden = !calcBox.hidden;
      if (!calcBox.hidden) calcIn.focus();
    });
    // ลากย้ายหน้าต่างเครื่องคิดเลขด้วยแถบหัว
    $('#calcHead').addEventListener('pointerdown', e => {
      if (e.target.closest('button')) return;
      const rect = calcBox.getBoundingClientRect(), dx = e.clientX - rect.left, dy = e.clientY - rect.top;
      const move = ev => {
        calcBox.style.left = `${Math.min(Math.max(0, ev.clientX - dx), innerWidth - rect.width)}px`;
        calcBox.style.top = `${Math.min(Math.max(0, ev.clientY - dy), innerHeight - 40)}px`;
        calcBox.style.right = 'auto';
      };
      const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); };
      addEventListener('pointermove', move);
      addEventListener('pointerup', up);
    });

    // ================= กระดาษทด (ด้านซ้าย) =================
    // เก็บใน sessionStorage: รีเฟรชหน้าแล้วยังอยู่ แต่หายเมื่อปิดแท็บ/หน้าต่าง (ไม่เก็บถาวร)
    const scratch = document.createElement('aside');
    scratch.className = 'scratch';
    scratch.id = 'scratch';
    scratch.hidden = true;
    scratch.setAttribute('aria-label', 'กระดาษทด');
    scratch.innerHTML = `
<div class="tools-head"><h2>📝 กระดาษทด</h2><span class="head-acts"><button type="button" class="tbtn" id="scratchAdd">＋ เพิ่มแผ่น</button><button type="button" class="tools-x" id="scratchClose" aria-label="ปิดกระดาษทด" title="ปิด">×</button></span></div>
<p class="hint pad">จดชั่วคราว — แทรกข้อความ/รูปภาพได้ กด Ctrl+V หรือลากภาพมาวาง</p>
<input type="file" id="scratchFileInput" accept="image/png,image/jpeg,image/gif,image/webp" style="display:none" multiple>
<div class="scratch-body" id="scratchBody"></div>`;
    document.body.append(scratch);
    const SCRATCH_KEY = 'eoffice-editor:scratch';
    const session = {
      get() { try { return JSON.parse(sessionStorage.getItem(SCRATCH_KEY) || 'null'); } catch { return null; } },
      set(v) { try { sessionStorage.setItem(SCRATCH_KEY, JSON.stringify(v)); } catch { /* ไม่มี storage */ } },
    };

    const normalizeNote = n => {
      if (typeof n === 'string') return { text: n, images: [] };
      if (n && typeof n === 'object') {
        return {
          text: typeof n.text === 'string' ? n.text : '',
          images: Array.isArray(n.images) ? n.images.filter(x => typeof x === 'string' && x.startsWith('data:image/')) : []
        };
      }
      return { text: '', images: [] };
    };

    const savedScratch = session.get();
    const notes = Array.isArray(savedScratch?.notes)
      ? savedScratch.notes.map(normalizeNote)
      : [];
    const saveNotes = () => {
      try {
        session.set({ open: !scratch.hidden, notes });
      } catch {
        say('พื้นที่บันทึกชั่วคราวเต็ม แนะนำให้ลบรูปภาพบางส่วน');
      }
    };

    function readAndOptimizeImage(file) {
      return new Promise((resolve, reject) => {
        if (!file || !/^image\//i.test(file.type)) return reject(new Error('ไม่ใช่ไฟล์ภาพ'));
        const reader = new FileReader();
        reader.onload = () => {
          const img = new Image();
          img.onload = () => {
            let { width, height } = img;
            const maxDim = 1200;
            if (width > maxDim || height > maxDim) {
              if (width > height) {
                height = Math.round((height * maxDim) / width);
                width = maxDim;
              } else {
                width = Math.round((width * maxDim) / height);
                height = maxDim;
              }
            }
            const canvas = document.createElement('canvas');
            canvas.width = width;
            canvas.height = height;
            const ctx = canvas.getContext('2d');
            ctx.drawImage(img, 0, 0, width, height);
            const isPng = file.type === 'image/png';
            resolve(canvas.toDataURL(isPng ? 'image/png' : 'image/jpeg', 0.85));
          };
          img.onerror = () => reject(new Error('โหลดภาพไม่สำเร็จ'));
          img.src = reader.result;
        };
        reader.onerror = () => reject(new Error('อ่านไฟล์ไม่สำเร็จ'));
        reader.readAsDataURL(file);
      });
    }

    function renderNotes(focusIndex) {
      $('#scratchBody').innerHTML = notes.map((n, i) => `
        <div class="note" data-note-index="${i}">
          <div class="note-head">
            <span>แผ่นที่ ${i + 1}</span>
            <span class="note-acts">
              <button type="button" data-note-img="${i}" title="แทรกรูปภาพจากไฟล์ลงในแผ่นนี้">🖼️ รูป</button>
              <button type="button" data-note-ins="${i}" title="แทรกข้อความและรูปภาพทั้งหมดลงในเอกสารที่เคอร์เซอร์">แทรกในเอกสาร</button>
              <button type="button" class="btn-note-del" data-note-del="${i}" title="ลบแผ่นนี้" aria-label="ลบแผ่นที่ ${i + 1}">×</button>
            </span>
          </div>
          <textarea data-note="${i}" aria-label="กระดาษทดแผ่นที่ ${i + 1}" placeholder="จดข้อความ หรือกด Ctrl+V / ลากรูปภาพมาวางที่นี่…">${esc(n.text)}</textarea>
          ${n.images && n.images.length ? `
          <div class="note-images" data-note-imgs="${i}">
            ${n.images.map((img, imgIdx) => `
              <div class="note-img-wrap" title="คลิกรูปหรือปุ่มแทรกเพื่อใส่ลงในเอกสาร">
                <img src="${img}" alt="รูปที่ ${imgIdx + 1}" data-ins-img="${i}:${imgIdx}" />
                <div class="note-img-actions">
                  <button type="button" class="btn-img-ins" data-ins-img="${i}:${imgIdx}" title="แทรกรูปนี้ลงในเอกสาร">แทรก</button>
                  <button type="button" class="btn-img-del" data-del-img="${i}:${imgIdx}" title="ลบรูปนี้">×</button>
                </div>
              </div>
            `).join('')}
          </div>` : ''}
        </div>
      `).join('');
      if (focusIndex != null) $(`[data-note="${focusIndex}"]`)?.focus();
    }

    function addNote() {
      notes.push({ text: '', images: [] });
      renderNotes(notes.length - 1);
      saveNotes();
    }

    function insertNoteAtCursor(note) {
      const t = (note.text || '').trim();
      const imgs = Array.isArray(note.images) ? note.images : [];
      if (!t && !imgs.length) {
        say('แผ่นนี้ยังว่าง');
        return;
      }
      const r = ed.useRange(ed.range());
      let curIndex = r.index;
      if (r.length > 0) {
        quill.deleteText(curIndex, r.length, 'user');
      }
      if (t) {
        quill.insertText(curIndex, t, quill.getFormat(curIndex, 0), 'user');
        curIndex += t.length;
      }
      if (imgs.length) {
        if (t) {
          quill.insertText(curIndex, '\n', 'user');
          curIndex += 1;
        }
        for (let i = 0; i < imgs.length; i++) {
          quill.insertEmbed(curIndex, 'image', imgs[i], 'user');
          curIndex += 1;
          quill.insertText(curIndex, '\n', 'user');
          curIndex += 1;
        }
      }
      quill.setSelection(curIndex, 0, 'user');
      say(`แทรกกระดาษทดลงในเอกสารแล้ว${imgs.length ? ` (รวมรูป ${imgs.length} รูป)` : ''}`);
    }

    function insertSingleImageAtCursor(imgUrl) {
      const r = ed.useRange(ed.range());
      let curIndex = r.index;
      if (r.length > 0) {
        quill.deleteText(curIndex, r.length, 'user');
      }
      quill.insertEmbed(curIndex, 'image', imgUrl, 'user');
      curIndex += 1;
      quill.insertText(curIndex, '\n', 'user');
      curIndex += 1;
      quill.setSelection(curIndex, 0, 'user');
      say('แทรกรูปภาพจากกระดาษทดลงในเอกสารแล้ว');
    }

    let currentNoteImgIdx = 0;
    const imgInput = $('#scratchFileInput');
    if (imgInput) {
      imgInput.addEventListener('change', async e => {
        const files = [...(e.target.files || [])].filter(f => f.type.startsWith('image/'));
        e.target.value = '';
        if (!files.length) return;
        for (const f of files) {
          try {
            const dataUrl = await readAndOptimizeImage(f);
            if (notes[currentNoteImgIdx]) {
              notes[currentNoteImgIdx].images.push(dataUrl);
            }
          } catch {
            say('ไม่สามารถอ่านไฟล์ภาพได้');
          }
        }
        renderNotes(currentNoteImgIdx);
        saveNotes();
        say(`เพิ่มรูปภาพในกระดาษทดแผ่นที่ ${currentNoteImgIdx + 1} แล้ว`);
      });
    }

    // รองรับการวางรูปภาพ (Ctrl+V) ลงในกระดาษทดโดยตรง
    scratch.addEventListener('paste', async e => {
      const noteEl = e.target.closest('.note');
      if (!noteEl) return;
      const noteIdx = +noteEl.dataset.noteIndex;
      const items = e.clipboardData?.items;
      if (!items) return;
      const imageFiles = [];
      for (const it of items) {
        if (it.type.startsWith('image/')) {
          const file = it.getAsFile();
          if (file) imageFiles.push(file);
        }
      }
      if (!imageFiles.length) return;
      e.preventDefault();
      for (const file of imageFiles) {
        try {
          const dataUrl = await readAndOptimizeImage(file);
          if (notes[noteIdx]) notes[noteIdx].images.push(dataUrl);
        } catch {}
      }
      renderNotes(noteIdx);
      saveNotes();
      say(`วางรูปภาพในกระดาษทดแผ่นที่ ${noteIdx + 1} แล้ว`);
    });

    // รองรับการลากไฟล์ภาพมาวาง (Drag & Drop) ลงในกระดาษทด
    scratch.addEventListener('dragover', e => {
      const noteEl = e.target.closest('.note');
      if (noteEl && e.dataTransfer?.types?.includes('Files')) {
        e.preventDefault();
        e.dataTransfer.dropEffect = 'copy';
        noteEl.classList.add('drag-over');
      }
    });
    scratch.addEventListener('dragleave', e => {
      const noteEl = e.target.closest('.note');
      if (noteEl && !noteEl.contains(e.relatedTarget)) {
        noteEl.classList.remove('drag-over');
      }
    });
    scratch.addEventListener('drop', async e => {
      const noteEl = e.target.closest('.note');
      if (!noteEl) return;
      noteEl.classList.remove('drag-over');
      const files = [...(e.dataTransfer?.files || [])].filter(f => f.type.startsWith('image/'));
      if (!files.length) return;
      e.preventDefault();
      const noteIdx = +noteEl.dataset.noteIndex;
      for (const file of files) {
        try {
          const dataUrl = await readAndOptimizeImage(file);
          if (notes[noteIdx]) notes[noteIdx].images.push(dataUrl);
        } catch {}
      }
      renderNotes(noteIdx);
      saveNotes();
      say(`เพิ่มรูปภาพในกระดาษทดแผ่นที่ ${noteIdx + 1} แล้ว`);
    });

    scratch.addEventListener('input', e => {
      const t = e.target.closest('[data-note]');
      if (t) {
        const idx = +t.dataset.note;
        if (notes[idx]) {
          notes[idx].text = t.value;
          saveNotes();
        }
      }
    });
    scratch.addEventListener('mousedown', e => {
      if (e.target.closest('[data-note-ins], [data-ins-img]')) e.preventDefault();
    });
    scratch.addEventListener('click', e => {
      const btnImg = e.target.closest('[data-note-img]');
      if (btnImg) {
        currentNoteImgIdx = +btnImg.dataset.noteImg;
        if (imgInput) imgInput.click();
        return;
      }
      const insImg = e.target.closest('[data-ins-img]');
      if (insImg) {
        const [nIdx, imgIdx] = insImg.dataset.insImg.split(':').map(Number);
        const url = notes[nIdx]?.images?.[imgIdx];
        if (url) insertSingleImageAtCursor(url);
        return;
      }
      const delImg = e.target.closest('[data-del-img]');
      if (delImg) {
        const [nIdx, imgIdx] = delImg.dataset.delImg.split(':').map(Number);
        if (notes[nIdx]?.images) {
          notes[nIdx].images.splice(imgIdx, 1);
          renderNotes(nIdx);
          saveNotes();
          say('ลบรูปภาพจากกระดาษทดแล้ว');
        }
        return;
      }
      const ins = e.target.closest('[data-note-ins]');
      if (ins) {
        const n = notes[+ins.dataset.noteIns];
        if (n) insertNoteAtCursor(n);
        return;
      }
      const del = e.target.closest('[data-note-del]');
      if (del) {
        const i = +del.dataset.noteDel;
        const n = notes[i];
        const hasContent = (n?.text || '').trim() || (n?.images && n.images.length);
        if (hasContent && !confirm(`ลบกระดาษทดแผ่นที่ ${i + 1}?`)) return;
        notes.splice(i, 1);
        if (!notes.length) notes.push({ text: '', images: [] });
        renderNotes();
        saveNotes();
      }
    });

    $('#scratchAdd').addEventListener('click', addNote);
    function setScratch(open) {
      scratch.hidden = !open;
      saveNotes();
      document.body.classList.toggle('scratch-open', open);
      if (open && !notes.length) addNote();
      window.dispatchEvent(new Event('resize'));
    }
    $('#btnScratch').addEventListener('click', () => setScratch(scratch.hidden));
    $('#scratchClose').addEventListener('click', () => setScratch(false));
    renderNotes();
    if (savedScratch?.open) setScratch(true);

    ed.scratch = {
      open: () => setScratch(true),
      close: () => setScratch(false),
      toggle: () => setScratch(scratch.hidden),
      notes: () => notes,
      addNote: (text = '', images = []) => {
        if (notes.length === 1 && !notes[0].text && (!notes[0].images || !notes[0].images.length)) {
          notes[0] = { text, images };
        } else {
          notes.push({ text, images });
        }
        renderNotes(notes.length - 1);
        saveNotes();
      },
      clear: () => { notes.length = 0; notes.push({ text: '', images: [] }); renderNotes(); saveNotes(); }
    };

    // ================= มุมมอง: หน้ากระดาษ / เส้นบรรทัด / เครื่องหมายซ่อน =================
    const MARK_TYPES = [
      ['space', 'เว้นวรรค', '·'], ['nbsp', 'เว้นวรรคห้ามตัดบรรทัด', '°'], ['tab', 'แท็บ', '→'], ['para', 'ท้ายย่อหน้า', '¶'],
      ['dup', 'ระบายเว้นวรรคซ้อน / ท้ายย่อหน้า', '▭'], ['wj', 'ตัวผูกคำห้ามตัด (Word Joiner)', '⁀'], ['zw', 'อักขระล่องหน (zero-width)', '⌀'],
    ];
    function renderView() {
      const s = ed.settings();
      $('#vwPaper').checked = s.paper === 'a4';
      $('#vwBreaks').checked = s.pageBreaks;
      $('#vwBreaks').disabled = s.paper !== 'a4';
      $('#vwGrid').checked = s.grid;
      $('#vwLines').checked = s.lineGuides;
      $('#vwMarks').checked = s.showMarks;
      $('#vwParaNum').checked = s.paraNumbers;
      $('#vwLineNum').checked = s.lineNumbers;
      if ($('#vwMarginPreset')) $('#vwMarginPreset').value = ed.getMarginPreset?.() || 'standard';
      const wVal = ed.textWidth?.() || 16.25;
      const wSel = $('#vwPaperWidth'), wOpt = $('#vwCustomOpt');
      if (wSel) {
        if (['16.25', '16', '18', '20', '24.7'].includes(String(wVal))) {
          wSel.value = String(wVal);
          if (wOpt) wOpt.textContent = 'กำหนดเอง (ลากกั้นขวา)';
        } else {
          if (wOpt) wOpt.textContent = `กำหนดเอง (${wVal} ซม.)`;
          wSel.value = 'custom';
        }
      }
      $('#vwLineColors').innerHTML = s.lineColors.map((c, i) => `<label class="inline">สี ${i + 1} <input type="color" data-linecolor="${i}" value="${c}"></label>`).join('');
      $('#vwMarkList').innerHTML = MARK_TYPES.map(([k, label, sym]) => `<div class="row"><label class="inline grow"><input type="checkbox" data-mark="${k}"${s.marks[k] ? ' checked' : ''}> <b class="mk-sym" style="color:${s.markColors[k]}">${sym}</b> ${label}</label><input type="color" data-markcolor="${k}" value="${s.markColors[k]}" aria-label="สี${label}"></div>`).join('');
    }
    onTab.theme = renderView;
    $('#vwMarginPreset')?.addEventListener('change', e => {
      ed.setMarginPreset?.(e.target.value);
    });
    document.addEventListener('eoffice:paperwidth', e => {
      const sel = $('#vwPaperWidth');
      if (!sel) return;
      const w = e.detail?.width || ed.textWidth?.() || 16.25;
      const opt = $('#vwCustomOpt');
      if (['16.25', '16', '18', '20', '24.7'].includes(String(w))) {
        sel.value = String(w);
        if (opt) opt.textContent = 'กำหนดเอง (ลากกั้นขวา)';
      } else {
        if (opt) opt.textContent = `กำหนดเอง (${w} ซม.)`;
        sel.value = 'custom';
      }
    });
    $('#vwPaperWidth')?.addEventListener('change', e => {
      if (e.target.value !== 'custom' && ed.setTextWidth) {
        ed.setTextWidth(+e.target.value);
      }
    });
    $('#btnResetWidth')?.addEventListener('click', () => {
      if (ed.resetTextWidth) ed.resetTextWidth();
      else if (ed.setTextWidth) ed.setTextWidth(16.25);
      const sel = $('#vwPaperWidth');
      if (sel) sel.value = '16.25';
    });
    $('#vwPaper').addEventListener('change', e => { ed.setSetting('paper', e.target.checked ? 'a4' : 'compact'); renderView(); });
    $('#vwBreaks').addEventListener('change', e => ed.setSetting('pageBreaks', e.target.checked));
    $('#vwGrid').addEventListener('change', e => ed.setSetting('grid', e.target.checked));
    $('#vwLines').addEventListener('change', e => ed.setSetting('lineGuides', e.target.checked));
    $('#vwMarks').addEventListener('change', e => ed.setSetting('showMarks', e.target.checked));
    $('#vwParaNum').addEventListener('change', e => ed.setSetting('paraNumbers', e.target.checked));
    $('#vwLineNum').addEventListener('change', e => ed.setSetting('lineNumbers', e.target.checked));
    $('#vwLineColors').addEventListener('input', e => {
      const i = e.target.dataset.linecolor;
      if (i == null) return;
      const colors = [...ed.settings().lineColors];
      colors[+i] = e.target.value;
      ed.setSetting('lineColors', colors);
    });
    $('#vwMarkList').addEventListener('change', e => {
      const k = e.target.dataset.mark;
      if (k) ed.setSetting('marks', { ...ed.settings().marks, [k]: e.target.checked });
    });
    $('#vwMarkList').addEventListener('input', e => {
      const k = e.target.dataset.markcolor;
      if (!k) return;
      ed.setSetting('markColors', { ...ed.settings().markColors, [k]: e.target.value });
      const sym = e.target.closest('.row').querySelector('.mk-sym');
      if (sym) sym.style.color = e.target.value;
    });

    // ================= คำห้ามตัด =================
    const NOBREAK_KEY = 'eoffice-editor:nobreak';
    const NOBREAK_DEFAULT = [
      'ลงวันที่', 'ข้อหารือ', 'คำปรึกษา', 'หน่วยรับตรวจ', 'ข้อสอบถาม',
      'ผู้อำนวยการ', 'รองผู้อำนวยการ', 'ผู้ว่าราชการจังหวัด', 'รองผู้ว่าราชการจังหวัด', 'ผู้ว่าการ', 'ปลัดกระทรวง', 'รองปลัดกระทรวง', 'ปลัดจังหวัด',
      'คณะกรรมการ', 'คณะอนุกรรมการ', 'คณะทำงาน', 'คณะรัฐมนตรี', 'นายกรัฐมนตรี', 'รัฐมนตรีว่าการกระทรวง', 'ผู้บังคับบัญชา', 'ผู้ตรวจราชการ',
      'ผู้รับผิดชอบ', 'ผู้เกี่ยวข้อง', 'ผู้ประสานงาน', 'ส่วนราชการ', 'หน่วยงาน', 'สำนักงาน', 'องค์กรปกครองส่วนท้องถิ่น', 'องค์การบริหารส่วนจังหวัด',
      'องค์การบริหารส่วนตำบล', 'เทศบาลนคร', 'เทศบาลเมือง', 'เทศบาลตำบล', 'ปีงบประมาณ', 'งบประมาณ', 'พระราชบัญญัติ', 'พระราชกฤษฎีกา',
      'ระเบียบสำนักนายกรัฐมนตรี', 'ข้าราชการ', 'พนักงานราชการ', 'ลูกจ้างประจำ', 'ประชาสัมพันธ์', 'แผนปฏิบัติราชการ', 'ยุทธศาสตร์',
      'จัดซื้อจัดจ้าง', 'ประสิทธิภาพ', 'ประสิทธิผล', 'ท้องถิ่น', 'ส่งเสริม', 'ราชอาณาจักร', 'พุทธศักราช', 'การเลือกตั้ง',
      'เจ้าหน้าที่', 'การมอบหมาย', 'มอบหมาย', 'ปฏิบัติงาน', 'อิเล็กทรอนิกส์', 'ฐานข้อมูล', 'นวัตกรรม', 'สำนักวิชาการ', 'หนังสือราชการ',
      'ตอบข้อสอบถาม', 'ตอบข้อหารือ'
    ];
    const NB_GROUPS = [['ตำแหน่ง', '#2563eb'], ['หน่วยงาน', '#16a34a'], ['ชื่อบุคคล', '#c026d3'], ['ศัพท์ราชการ', '#ea580c'], ['ทั่วไป', '#64748b']];
    const NB_COLOR = Object.fromEntries(NB_GROUPS);
    const guessGroup = w => (/^(ผู้|รอง|ปลัด|นายก|อธิบดี|รัฐมนตรี|หัวหน้า|เลขานุการ|ประธาน|กรรมการ|นาย|ข้าราชการ|พนักงาน|ลูกจ้าง|เจ้าหน้าที่)/.test(w) ? 'ตำแหน่ง'
      : /(สำนัก|องค์|เทศบาล|กรม|กระทรวง|จังหวัด|อำเภอ|หน่วยงาน|คณะ|ส่วนราชการ|ศูนย์|โรงพยาบาล|มหาวิทยาลัย|โรงเรียน|สภา)/.test(w) ? 'หน่วยงาน' : 'ศัพท์ราชการ');
    const cleanWord = w => String(w ?? '').replace(/[\s⁠]/g, '');
    const toItem = (w, g, on = true, t = 0) => ({ w, g: NB_COLOR[g] ? g : guessGroup(w), on: on !== false, t });
    const defaultItems = () => NOBREAK_DEFAULT.map(w => toItem(w));
    let nbItems = (() => {
      try {
        const v = JSON.parse(store.get(NOBREAK_KEY) || 'null');
        if (Array.isArray(v)) {
          const loaded = v.map(w => toItem(cleanWord(w))).filter(i => i.w.length > 1);
          const existing = new Set(loaded.map(i => i.w));
          for (const def of NOBREAK_DEFAULT) if (!existing.has(def)) loaded.push(toItem(def));
          return loaded;
        }
        if (v?.items) {
          const loaded = v.items.map(i => toItem(cleanWord(i.w), i.g, i.on, i.t)).filter(i => i.w.length > 1);
          const existing = new Set(loaded.map(i => i.w));
          for (const def of NOBREAK_DEFAULT) if (!existing.has(def)) loaded.push(toItem(def));
          return loaded;
        }
      } catch { /* ใช้ชุดตั้งต้น */ }
      return defaultItems();
    })();
    let noBreak = [];                    // เฉพาะคำที่เปิดใช้ — ส่วนอื่นของแอปอ่านจากตัวแปรนี้
    const syncNoBreak = () => {
      noBreak = nbItems.filter(i => i.on).map(i => i.w);
      store.set(NOBREAK_KEY, JSON.stringify({ v: 2, items: nbItems }));
      ed.setNoBreakWords(noBreak);
      renderNoBreak();
    };
    const groupOptions = sel => NB_GROUPS.map(([g]) => `<option value="${g}"${g === sel ? ' selected' : ''}>${g}</option>`).join('');
    const visibleNb = () => {
      const q = cleanWord($('#nbFind').value), f = $('#nbFilter').value, srt = $('#nbSort').value;
      const list = nbItems.map((it, i) => ({ it, i })).filter(({ it }) => (!f || it.g === f) && (!q || it.w.includes(q)));
      if (srt === 'a') list.sort((a, b) => a.it.w.localeCompare(b.it.w, 'th'));
      else if (srt === 'len') list.sort((a, b) => b.it.w.length - a.it.w.length || a.it.w.localeCompare(b.it.w, 'th'));
      else if (srt === 'new') list.sort((a, b) => b.it.t - a.it.t);
      else list.sort((a, b) => NB_GROUPS.findIndex(x => x[0] === a.it.g) - NB_GROUPS.findIndex(x => x[0] === b.it.g) || a.it.w.localeCompare(b.it.w, 'th'));
      return list;
    };
    function renderNoBreak() {
      const list = visibleNb();
      $('#nbList').innerHTML = list.map(({ it, i }) => {
        const parts = ed.segmentWords(it.w);
        return `<li style="border-left:4px solid ${NB_COLOR[it.g]};padding-left:4px;opacity:${it.on ? 1 : .5}"><input type="checkbox" data-nb-on="${i}" ${it.on ? 'checked' : ''} title="เปิด/ปิดการใช้คำนี้" aria-label="ใช้คำ ${esc(it.w)}"><span class="phrase" title="${parts.length > 1 ? 'เบราว์เซอร์อาจตัดตรง |' : 'Segmenter มองเป็นคำเดียวอยู่แล้ว'}">${esc(it.w)} <small style="color:${parts.length > 1 ? '#b91c1c' : 'var(--muted)'}">${esc(parts.join('|'))}</small></span><select class="sel" data-nb-g="${i}" style="width:84px;flex:none" aria-label="หมวดของ ${esc(it.w)}">${groupOptions(it.g)}</select><button type="button" class="del" data-nb-edit="${i}" title="แก้ไขคำ" aria-label="แก้ไข ${esc(it.w)}">✎</button><button type="button" class="del" data-nb-del="${i}" title="ลบ" aria-label="ลบ ${esc(it.w)}">×</button></li>`;
      }).join('') || '<li class="hint">ไม่มีรายการที่ตรงกับตัวกรอง</li>';
      $('#nbCount').textContent = `เปิดใช้ ${noBreak.length} จาก ${nbItems.length} คำ` + (list.length !== nbItems.length ? ` · แสดง ${list.length} คำตามตัวกรอง` : '');
    }
    // เพิ่มคำ (ตัดเว้นวรรคออก — วลีที่มีเว้นวรรคให้ใช้ “เว้นวรรคห้ามตัดบรรทัด” แทน)
    function addNoBreak(words, quiet, group) {
      const have = new Set(nbItems.map(i => i.w));
      const add = [...new Set(words.flatMap(w => String(w).split(/[,\n]/)).map(cleanWord).filter(w => w.length > 1 && w.length <= 60 && !have.has(w)))];
      if (!add.length) { if (!quiet) say('ไม่มีคำใหม่ให้เพิ่ม (คำต้องยาวอย่างน้อย 2 ตัวอักษรและยังไม่อยู่ในรายการ)'); return 0; }
      const t = Date.now();
      nbItems = [...add.map((w, k) => toItem(w, group, true, t + add.length - k)), ...nbItems];
      syncNoBreak();
      if (!quiet) say(`เพิ่มคำห้ามตัด ${add.length} คำ — กด “ผูกคำในเอกสาร” เพื่อใช้กับข้อความที่มีอยู่`);
      return add.length;
    }
    // ชื่อคนหลังคำนำหน้า ที่ Segmenter แยกเป็นหลายชิ้นและยังไม่อยู่ในรายการ
    const TITLE_RE = /(?:นางสาว|นาย|นาง|ดร\.|ผศ\.|รศ\.|ศ\.)([ก-๙\u2060]{2,})(?:[ \u00A0]+([ก-๙\u2060]{2,}))?/g;
    function nameCandidates(text) {
      const out = new Set();
      for (const m of text.matchAll(TITLE_RE)) {
        for (const w of [m[1], m[2]]) {
          if (!w || w.includes('\u2060') || w.length > 20) continue;      // too long = other words attached, not a name
          if (!noBreak.includes(w) && ed.segmentWords(w).length > 1) out.add(w);
        }
      }
      return [...out];
    }
    $('#nbList').addEventListener('click', e => {
      const del = e.target.closest('[data-nb-del]'), edit = e.target.closest('[data-nb-edit]');
      if (del) { nbItems.splice(+del.dataset.nbDel, 1); syncNoBreak(); return; }
      if (edit) {
        const it = nbItems[+edit.dataset.nbEdit];
        const w = cleanWord(prompt('แก้ไขคำห้ามตัด', it.w));
        if (!w || w === it.w) return;
        if (w.length < 2 || w.length > 60) { say('คำต้องยาว 2–60 ตัวอักษร'); return; }
        if (nbItems.some(x => x.w === w)) { say('มีคำนี้ในรายการแล้ว'); return; }
        it.w = w; syncNoBreak();
      }
    });
    $('#nbList').addEventListener('change', e => {
      const on = e.target.closest('[data-nb-on]'), g = e.target.closest('[data-nb-g]');
      if (on) { nbItems[+on.dataset.nbOn].on = on.checked; syncNoBreak(); }
      else if (g) { nbItems[+g.dataset.nbG].g = g.value; syncNoBreak(); }
    });
    for (const id of ['nbFind', 'nbFilter', 'nbSort']) $('#' + id).addEventListener(id === 'nbFind' ? 'input' : 'change', renderNoBreak);
    $('#nbGroup').innerHTML = `<option value="">หมวด: อัตโนมัติ</option>` + groupOptions('');
    $('#nbFilter').innerHTML = `<option value="">ทุกหมวด</option>` + groupOptions('');
    // ---- บันทึก/โหลดรายการ (ย้ายเครื่อง) ----
    const exportNb = () => JSON.stringify({ app: 'eoffice-editor', type: 'nobreak-dictionary', version: 2, exported: new Date().toISOString(), items: nbItems.map(({ w, g, on }) => ({ w, g, on })) }, null, 1);
    function parseNbFile(text) {
      const t = text.replace(/^﻿/, '').trim();
      let rows;
      if (t.startsWith('{') || t.startsWith('[')) {
        const v = JSON.parse(t);
        rows = (Array.isArray(v) ? v : v.items || []).map(x => (typeof x === 'string' ? { w: x } : x));
      } else rows = t.split(/[,;\n\r\t]+/).map(w => ({ w }));
      const seen = new Set(), out = [];
      for (const r of rows.slice(0, 5000)) {
        const w = cleanWord(r?.w);
        if (w.length < 2 || w.length > 60 || seen.has(w)) continue;
        seen.add(w); out.push(toItem(w, r.g, r.on, Date.now()));
      }
      return out;
    }
    Object.assign(actions, {
      nbExport() {
        const d = new Date(), pad = n => String(n).padStart(2, '0');
        const name = `คำห้ามตัด-${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}.json`;
        const a = document.createElement('a');
        a.href = URL.createObjectURL(new Blob([exportNb()], { type: 'application/json' }));
        a.download = name;
        document.body.append(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(a.href), 4000);
        $('#nbStatus').textContent = `บันทึกไฟล์ “${name}” แล้ว (${nbItems.length} คำ) — นำไปโหลดในเครื่องอื่นด้วยปุ่ม “โหลดจากไฟล์”`;
      },
      nbImport() { $('#nbFile').click(); },
      async nbCopy() {
        const text = nbItems.filter(i => i.on).map(i => i.w).join('\n');
        try { await navigator.clipboard.writeText(text); $('#nbStatus').textContent = `คัดลอกคำที่เปิดใช้ ${noBreak.length} คำ (คำละบรรทัด) แล้ว — วางในช่องเพิ่มคำของเครื่องอื่นได้`; }
        catch { $('#nbStatus').textContent = 'คัดลอกอัตโนมัติไม่ได้ — ใช้ปุ่มบันทึกเป็นไฟล์แทน'; }
      },
      nbOnAll() { const v = visibleNb(); v.forEach(({ it }) => { it.on = true; }); syncNoBreak(); $('#nbStatus').textContent = `เปิดใช้ ${v.length} คำที่แสดงอยู่`; },
      nbOffAll() { const v = visibleNb(); v.forEach(({ it }) => { it.on = false; }); syncNoBreak(); $('#nbStatus').textContent = `ปิดใช้ ${v.length} คำที่แสดงอยู่ (ยังเก็บไว้ในรายการ)`; },
      nbDelShown() {
        const v = visibleNb();
        if (!v.length || !confirm(`ลบ ${v.length} คำที่แสดงอยู่ออกจากรายการ?`)) return;
        const drop = new Set(v.map(x => x.it));
        nbItems = nbItems.filter(i => !drop.has(i));
        syncNoBreak();
      },
    });
    $('#nbFile').addEventListener('change', async e => {
      const f = e.target.files[0];
      e.target.value = '';
      if (!f) return;
      if (f.size > 1024 * 1024) { $('#nbStatus').textContent = 'ไฟล์ใหญ่เกิน 1 MB'; return; }
      let items;
      try { items = parseNbFile(await f.text()); } catch { $('#nbStatus').textContent = 'อ่านไฟล์ไม่ได้ — ต้องเป็นไฟล์ .json ที่บันทึกจากแอปนี้ หรือ .txt ที่มีคำละบรรทัด'; return; }
      if (!items.length) { $('#nbStatus').textContent = 'ไม่พบคำที่ใช้ได้ในไฟล์'; return; }
      if (confirm(`พบ ${items.length} คำในไฟล์ “${f.name}”\n\nตกลง = ผสานกับรายการปัจจุบัน (คำซ้ำจะข้าม)\nยกเลิก = ตัวเลือกแทนที่ทั้งหมด`)) {
        const have = new Set(nbItems.map(i => i.w)), add = items.filter(i => !have.has(i.w));
        nbItems = [...add, ...nbItems];
        syncNoBreak();
        $('#nbStatus').textContent = `ผสานเพิ่ม ${add.length} คำ (ข้ามคำซ้ำ ${items.length - add.length} คำ)`;
      } else if (confirm(`แทนที่รายการเดิมทั้งหมด (${nbItems.length} คำ) ด้วย ${items.length} คำจากไฟล์?`)) {
        nbItems = items;
        syncNoBreak();
        $('#nbStatus').textContent = `แทนที่รายการด้วย ${items.length} คำจากไฟล์แล้ว`;
      }
    });
    $('#nbIn').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); addNoBreak([e.target.value], false, $('#nbGroup').value); e.target.value = ''; } });
    Object.assign(actions, {
      nbAdd() { addNoBreak([$('#nbIn').value], false, $('#nbGroup').value); $('#nbIn').value = ''; },
      nbFromSel() {
        const r = ed.range();
        if (!r.length) { say('เลือกคำในเอกสารก่อน'); return; }
        addNoBreak([quill.getText(r.index, r.length)], false, $('#nbGroup').value);
      },
      nbReset() {
        if (!confirm('คืนค่ารายการคำห้ามตัดเป็นชุดตั้งต้น? คำที่เพิ่มเองจะหายไป')) return;
        nbItems = defaultItems();
        syncNoBreak();
      },
      nbApply() {
        const scope = $('#nbScope').value;
        if (scope === 'all' && !confirm('ผูกคำในทุกหน้า? หน้าที่ไม่ได้เปิดอยู่จะกดย้อนกลับไม่ได้')) return;
        const n = ed.bindWords(scope, noBreak);
        $('#nbStatus').textContent = n ? `ใส่ตัวผูกคำ ${n} จุดแล้ว — กดปุ่ม ¶ เพื่อดูตำแหน่ง (⁀)` : 'ไม่มีจุดที่ต้องผูกเพิ่ม';
      },
      nbRemove() {
        const scope = $('#nbScope').value;
        if (scope === 'all' && !confirm('ถอดตัวผูกคำในทุกหน้า? หน้าที่ไม่ได้เปิดอยู่จะกดย้อนกลับไม่ได้')) return;
        const n = replaceInDoc(scope, /\u2060/g, '');
        $('#nbStatus').textContent = n ? `ถอดตัวผูกคำ ${n} จุดแล้ว` : 'ไม่มีตัวผูกคำในเอกสาร';
      },
    });
    syncNoBreak();

    // ================= จัดหน้า: ปรับให้สอดคล้องกันทีละย่อหน้า =================
    const ROLE_TH = { title: 'หัวหนังสือ', head: 'ส่วนหัว', body: 'เนื้อความ', list: 'รายการ', sign: 'ลงชื่อ', foot: 'ท้ายหนังสือ', blank: 'บรรทัดว่าง', table: 'ตาราง', other: 'อื่น ๆ' };
    const LEN_RE = /^-?\d+(\.\d+)?(cm|mm|pt|px)$/, LH_RE = /^\d+(\.\d+)?%$/;
    const cmOf = v => { const m = /^(-?\d*\.?\d+)(cm|mm|pt|px)?$/.exec(String(v ?? '').trim()); if (!m) return 0; const n = +m[1]; return { cm: n, mm: n / 10, pt: n * 2.54 / 72 }[m[2]] ?? n / CM_PX; };
    const FMT_TH = { align: 'จัดแนว', textalignlast: 'บรรทัดสุดท้าย', textindent: 'ย่อหน้า', marginleft: 'กั้นซ้าย', lineheight: 'บรรทัด', spacebefore: 'เว้นก่อน', spaceafter: 'เว้นหลัง', letterspacing: 'ช่องไฟ' };
    // หมวดของข้อเสนอ เรียงตามความสำคัญที่เน้น: ตัดคำ > กระจายตัวอักษร > ระยะบรรทัด > รูปแบบอื่น
    const CATS = [
      { key: 'break', label: 'ตัดคำ', test: it => it.bind.length > 0 || (it.join || []).length > 0, color: '#b91c1c', bg: '#fef2f2' },
      { key: 'spread', label: 'กระจายตัวอักษร', test: it => ['letterspacing', 'textalignlast', 'align'].some(k => k in it.changes), color: '#6d28d9', bg: '#f5f3ff' },
      { key: 'line', label: 'ระยะบรรทัด', test: it => ['lineheight', 'spacebefore', 'spaceafter'].some(k => k in it.changes), color: '#047857', bg: '#ecfdf5' },
      { key: 'form', label: 'รูปแบบ', test: it => ['textindent', 'marginleft'].some(k => k in it.changes), color: '#475569', bg: '#f1f5f9' },
    ];
    const catsOf = it => CATS.filter(c => c.test(it));
    const priority = it => CATS.reduce((sum, c, i) => sum + (c.test(it) ? 2 ** (CATS.length - i) : 0), 0);
    const signedEm = v => `${v > 0 ? '+' : v < 0 ? '−' : ''}${Math.abs(v).toFixed(3)} em`;
    const ALIGN_TXT = { left: 'ชิดซ้าย', center: 'กึ่งกลาง', right: 'ชิดขวา', justify: 'เสมอหน้าหลัง' };
    const UNIT_RE = /[0-9๐-๙][0-9๐-๙,.]* (?:บาท|สตางค์|คน|ราย|วัน|เดือน|ปี|ชั่วโมง|นาที|แห่ง|ฉบับ|หน้า|ครั้ง|ชุด|เครื่อง|หลัง|กิโลเมตร|เมตร|ล้าน|เปอร์เซ็นต์|ข้อ|อัตรา|โครงการ)/g;
    function guessRole(p) {
      const t = p.text.replace(/\u00A0/g, ' ').trim();
      if (p.kind === 'table') return 'table';
      if (!t) return 'blank';
      if (p.kind === 'list') return 'list';
      if (/^บันทึกข้อความ$/.test(t) || (p.formats.align === 'center' && p.bold && t.length < 40 && !p.formats.marginleft)) return 'title';
      // ส่วนหัวเป็นบรรทัดสั้น (ที่ใหญ่สุดคือบรรทัดส่วนราชการ/เรื่อง) — ถ้ายาวกว่านี้ถือเป็นเนื้อความที่ขึ้นต้นด้วยคำเดียวกัน
      if (t.length <= 90 && /^(ส่วนราชการ|ที่|วันที่|เรื่อง|เรียน|กราบเรียน|อ้างถึง|สิ่งที่ส่งมาด้วย)(\s|$)/.test(t)) return 'head';
      if (/^(โทร\.|โทรสาร|ไปรษณีย์อิเล็กทรอนิกส์)/.test(t)) return 'foot';
      if (/^ขอแสดงความนับถือ/.test(t) || cmOf(p.formats.marginleft) >= 4 || /^\(.*\)$/.test(t)) return 'sign';
      return t.length >= 40 ? 'body' : 'other';
    }
    // ค่าที่ใช้จริงของย่อหน้า (ถ้าไม่ได้ตั้ง = ค่าเริ่มต้นของมาตรฐานเอกสาร; รายการ/ตารางไม่มีย่อหน้าบรรทัดแรกเริ่มต้น)
    function effective(p, k, D) {
      if (p.formats[k] != null) return p.formats[k];
      if (k === 'align') return p.kind === 'block' ? D.align : 'left';
      if (k === 'textindent') return p.kind === 'block' ? D.indent : '0cm';
      if (k === 'lineheight') return D.lineHeight;
      if (k === 'marginleft') return '0cm';
      if (k === 'letterspacing') return p.ls;              // ตัวเลข em หรือ null = หลายค่าปนกัน
      return null;
    }
    const sameVal = (k, a, b) => (['textindent', 'marginleft', 'spacebefore', 'spaceafter'].includes(k) ? Math.abs(cmOf(a) - cmOf(b)) < 0.01 : String(a ?? '') === String(b ?? ''));
    // คืนเฉพาะค่าที่ต่างจากปัจจุบัน; ถ้าค่าเป้าหมายเท่ากับค่าเริ่มต้น จะลบค่าที่ตั้งไว้แทน (false) เพื่อให้ HTML สะอาด
    function diffChanges(p, target, D) {
      const out = {};
      for (const [k, v] of Object.entries(target)) {
        if (k === 'textalignlast') { if ((p.formats.textalignlast || null) !== (v || null)) out[k] = v || false; continue; }
        if (k === 'letterspacing') { if (p.ls == null || Math.abs(p.ls - v) >= 0.0005) out[k] = v; continue; }
        if (sameVal(k, effective(p, k, D), v)) continue;
        const def = effective({ ...p, formats: {} }, k, D);
        out[k] = def != null && sameVal(k, def, v) ? false : v;
      }
      return out;
    }
    function localPlan(paras) {
      const D = ed.settings().defaults;
      // ระยะกั้นซ้ายของส่วนลงชื่อ: ใช้ค่าที่พบมากที่สุด ให้ทุกบรรทัดลงชื่อตรงแนวเดียวกัน
      const signLefts = new Map();
      for (const p of paras) if (guessRole(p) === 'sign' && p.formats.marginleft) signLefts.set(p.formats.marginleft, (signLefts.get(p.formats.marginleft) || 0) + 1);
      const signLeft = [...signLefts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
      const items = [];
      for (const p of paras) {
        const role = guessRole(p);
        let target = {};
        const notes = [];
        if (role === 'body') {
          target = { textindent: D.indent, marginleft: '0cm', lineheight: D.lineHeight };
          if (!['justify'].includes(effective(p, 'align', D))) target.align = 'justify';
        } else if (role === 'head' || role === 'foot') target = { align: 'left', textindent: '0cm', lineheight: D.lineHeight };
        else if (role === 'title' || role === 'list' || role === 'blank' || role === 'other') target = { lineheight: D.lineHeight };
        else if (role === 'sign') target = { lineheight: D.lineHeight, ...(signLeft ? { marginleft: signLeft } : {}) };
        else continue;
        const m = p.metrics || {};
        // 1) ตัดคำ: จุดตัดบรรทัดที่ผิดหลักซึ่งผูกได้ + ตัวเลขกับหน่วยทุกจุด
        const bind = new Set(role === 'body' || role === 'list' ? (p.text.match(UNIT_RE) || []) : []);
        const join = new Set();
        for (const b of m.badBreaks || []) {
          if (b.join) { join.add(b.join); notes.push(`ตัดคำ: ${b.reason} (“${b.at.replace('|', '⏎')}”) — ผูกคำด้วย Word Joiner`); }
          else if (b.phrase) { bind.add(b.phrase); notes.push(`ตัดคำ: ${b.reason} (“${b.at.replace('|', '⏎')}”)`); }
          else notes.push(`ตัดคำ: ${b.reason} (“${b.at.replace('|', '⏎')}”) — ไม่มีเว้นวรรคให้ผูก ลองปรับช่องไฟหรือเรียบเรียงใหม่`);
        }
        // ชื่อคนหลังคำนำหน้าที่ Segmenter แยกเป็นหลายชิ้น (ไม่อยู่ในพจนานุกรม) เสี่ยงถูกตัดกลางชื่อ → เสนอเป็นคำห้ามตัด
        for (const name of nameCandidates(p.text)) { join.add(name); notes.push(`ตัดคำ: ชื่อ “${name}” อาจถูกตัดกลางชื่อ (${ed.segmentWords(name).join('|')}) — เพิ่มเป็นคำห้ามตัด`); }
        // 2) กระจายตัวอักษร: คำโดดบรรทัดสุดท้าย (ใช้ค่าที่ทดลองกับสำเนาแล้วว่าได้ผล) และช่องว่างที่ถูกยืดมาก
        if (m.orphanFix != null && role === 'body') {
          target.letterspacing = m.orphanFix;
          notes.push(`กระจายตัวอักษร: บรรทัดสุดท้ายมีคำโดด (ยาว ${Math.round(m.lastFill * 100)}%) — ช่องไฟ ${signedEm(m.orphanFix)} ดึงขึ้นไปรวมบรรทัดบนได้ (ทดลองแล้ว)`);
        } else if (m.lastFill != null && m.lastFill < 0.2 && m.lines > 1 && role === 'body') {
          notes.push(`กระจายตัวอักษร: บรรทัดสุดท้ายมีคำโดด (ยาว ${Math.round(m.lastFill * 100)}%) แต่ช่องไฟถึง −0.03 em ยังดึงขึ้นไม่ได้ — พิจารณาเรียบเรียงใหม่`);
        }
        if (m.stretch > 0.08 && m.lines > 1) {
          if (m.stretchFix != null && role === 'body' && target.letterspacing == null) {
            target.letterspacing = m.stretchFix;
            notes.push(`กระจายตัวอักษร: บรรทัด ${m.stretchLine} ตัวอักษรถูกยืดห่าง +${m.stretch.toFixed(3)} em/ตัว — ช่องไฟ ${signedEm(m.stretchFix)} ลดการยืดได้โดยไม่เพิ่มบรรทัด (ทดลองแล้ว)`);
          } else notes.push(`กระจายตัวอักษร: บรรทัด ${m.stretchLine} ตัวอักษรถูกยืดห่าง +${m.stretch.toFixed(3)} em/ตัว — มักเกิดจากคำยาวที่ขึ้นบรรทัดใหม่ ลองเรียบเรียงใหม่หรือเลิกผูกคำนั้น`);
        }
        if (/ {2,}/.test(p.text) && role === 'body') notes.push('มีเว้นวรรคซ้อน (ตรวจได้ในแท็บตรวจคำ)');
        const changes = diffChanges(p, target, D);
        // 3) ระยะบรรทัด (อยู่ใน target ของทุกบทบาทแล้ว)
        if ('lineheight' in changes) notes.push(`ระยะบรรทัด: ให้${ROLE_TH[role]}ใช้ ${D.lineHeight} เท่ากันทั้งฉบับ`);
        if (!Object.keys(changes).length && !bind.size && !join.size) continue;
        if (!notes.length) notes.push(`ให้${ROLE_TH[role]}ใช้ค่าเดียวกันทั้งฉบับตามมาตรฐานที่เลือก`);
        items.push({ page: p.page, n: p.n, role, text: p.text, changes, bind: [...bind], join: [...join], reason: notes.join(' · '), p });
      }
      return items.sort((a, b) => priority(b) - priority(a) || a.page - b.page || a.n - b.n);
    }
    const ALLOWED_AI_ROLES = new Set(Object.keys(ROLE_TH));
    function fromAi(data, paras) {
      const D = ed.settings().defaults;
      const byKey = new Map(paras.map(p => [`${p.page}:${p.n}`, p]));
      const items = [];
      for (const it of data.items || []) {
        const p = byKey.get(`${it.page}:${it.n}`);
        if (!p) continue;
        const target = {};
        if (it.align) Object.assign(target, it.align === 'distribute' ? { align: 'justify', textalignlast: 'justify' } : { align: it.align, textalignlast: false });
        for (const k of ['textindent', 'marginleft', 'spacebefore', 'spaceafter']) if (typeof it[k] === 'string' && LEN_RE.test(it[k].trim())) target[k] = it[k].trim();
        if (typeof it.lineheight === 'string' && LH_RE.test(it.lineheight.trim())) target.lineheight = it.lineheight.trim();
        const lsm = /^(-?\d*\.?\d+)\s*(em)?$/.exec(String(it.letterspacing ?? '').trim());
        if (lsm && Math.abs(+lsm[1]) <= 0.1) target.letterspacing = +lsm[1];        // ช่องไฟจาก AI จำกัดไว้ไม่เกิน ±0.1 em
        const changes = diffChanges(p, target, D);
        const text = p.text.replace(/\u00A0/g, ' ');
        const bind = (it.bind || []).filter(b => typeof b === 'string' && b.includes(' ') && text.includes(b));
        const join = (it.nobreak || []).filter(w => typeof w === 'string' && w.length > 1 && !/\s/.test(w) && text.includes(w) && ed.segmentWords(w).length > 1);
        if (!Object.keys(changes).length && !bind.length && !join.length) continue;
        const roleKey = Object.keys(ROLE_TH).find(k => ROLE_TH[k] === it.role) || (ALLOWED_AI_ROLES.has(it.role) ? it.role : null);
        items.push({ page: p.page, n: p.n, role: roleKey || 'other', roleText: roleKey ? null : it.role, text: p.text, changes, bind, join, reason: it.reason || '', p });
      }
      return items.sort((a, b) => priority(b) - priority(a) || a.page - b.page || a.n - b.n);
    }
    let lyItems = [];
    const fmtVal = (k, v) => (k === 'letterspacing' ? (v == null ? 'หลายค่า' : signedEm(+v)) : v === false || v == null ? 'ค่าเริ่มต้น' : k === 'align' ? ALIGN_TXT[v] || v : k === 'textalignlast' ? 'กระจาย' : v);
    function describeChanges(it) {
      const D = ed.settings().defaults;
      const parts = Object.entries(it.changes).filter(([k]) => k !== 'textalignlast' || it.changes.textalignlast).map(([k, v]) => {
        const before = effective(it.p, k, D);
        return `${FMT_TH[k] || k} ${fmtVal(k, before)} → ${fmtVal(k, v === false ? effective({ ...it.p, formats: {} }, k, D) : v)}`;
      });
      if (it.bind.length) parts.push(`ห้ามตัดบรรทัด: ${it.bind.map(b => `“${b}”`).join(', ')}`);
      if ((it.join || []).length) parts.push(`ห้ามตัดกลางคำ: ${it.join.map(w => `“${w}”`).join(', ')}`);
      return parts.join(' · ');
    }
    function renderLayout() {
      const left = lyItems.filter(x => !x.status).length;
      $('#lyApplyAll').disabled = !left;
      $('#lyList').innerHTML = lyItems.map((it, i) => `<li${it.status ? ' style="opacity:.5"' : ''}>
        <span class="k">หน้า ${it.page + 1} · ย่อหน้า ${it.n + 1} · ${esc(it.roleText || ROLE_TH[it.role])}</span>${catsOf(it).map(c => `<span class="k" style="color:${c.color};background:${c.bg}">${c.label}</span>`).join('')}
        <span class="n">“${esc(it.text.replace(/\u00A0/g, ' ').trim().slice(0, 50)) || '(บรรทัดว่าง)'}${it.text.length > 50 ? '…' : ''}”</span>
        <span class="s" style="white-space:normal;display:block;margin-top:3px">${esc(describeChanges(it))}</span>
        <span class="n">${esc(it.reason)}</span>
        <span class="acts"><button type="button" data-ly="${i}" data-do="show">ดู</button>${it.status ? `<span class="n" style="margin:0">${it.status === 'done' ? 'ใช้แล้ว' : 'ข้ามแล้ว'}</span>` : `<button type="button" data-ly="${i}" data-do="apply">ใช้</button><button type="button" data-ly="${i}" data-do="skip">ข้าม</button>`}</span></li>`).join('');
    }
    function applyLy(it) {
      if (it.status) return;
      const { letterspacing, ...block } = it.changes;
      // คำที่ผูกจะถูกเพิ่มเข้าพจนานุกรมคำห้ามตัดด้วย เพื่อใช้กับย่อหน้าอื่นและการตรวจครั้งต่อไป
      if ((it.join || []).length) addNoBreak(it.join, true);
      it.status = ed.applyParagraph(it.page, it.n, block, it.bind, letterspacing != null ? { letterspacing } : {}, it.join || []) ? 'done' : 'skip';
    }
    $('#lyList').addEventListener('click', e => {
      const b = e.target.closest('button[data-ly]');
      if (!b) return;
      const it = lyItems[+b.dataset.ly];
      if (b.dataset.do === 'show') { ed.gotoLine(it.page, it.n); return; }
      if (b.dataset.do === 'apply') { applyLy(it); say(`ปรับหน้า ${it.page + 1} ย่อหน้า ${it.n + 1} แล้ว`); }
      else it.status = 'skip';
      renderLayout();
    });
    function showLayoutResult(items, plan) {
      lyItems = items;
      $('#lyPlan').innerHTML = plan ? `<div class="out">${esc(plan)}</div>` : '';
      $('#lyStatus').textContent = items.length ? `เสนอการปรับ ${items.length} ย่อหน้า — ตรวจทีละข้อแล้วกด “ใช้” หรือ “ข้าม”` : 'ทุกย่อหน้าสอดคล้องกันแล้ว ไม่มีข้อเสนอ';
      renderLayout();
    }
    // ข้อมูลที่ส่งให้ AI วางแผนจัดหน้า (ใช้ทั้งแท็บจัดหน้าและตัวจัดอัตโนมัติ)
    function layoutPayload(paras) {
      const D = ed.settings().defaults;
      return {
        nobreakDictionary: noBreak.slice(0, 200),
        standard: { font: D.font, size: D.size, align: D.align, indent: D.indent, lineHeight: D.lineHeight, page: 'A4 ขอบ บน 2.5 ซ้าย 3 ขวา 2 ล่าง 2 ซม. พื้นที่ข้อความกว้าง 16 ซม.' },
        paragraphs: paras.map(p => ({ page: p.page, n: p.n, role: ROLE_TH[guessRole(p)], text: p.text.replace(/\u00A0/g, ' ').slice(0, 160), formats: p.formats, ls: p.ls, ...(p.metrics ? { metrics: p.metrics } : {}) })),
      };
    }
    // ตรวจความพร้อมของ AI ก่อนส่ง (ใช้ค่าจากแท็บผู้ช่วย AI)
    function aiPrecheck() {
      if (!keys[provider] && !PROVIDERS[provider].keyOptional) return 'กรอก API key ในแท็บผู้ช่วย AI ก่อน';
      if (!staysLocal() && !aiConsent.checked) return 'ติ๊กยืนยันในแท็บผู้ช่วย AI ก่อนว่าข้อความส่งออกนอกเครื่องได้';
      return null;
    }
    // ผู้ช่วย AI วิเคราะห์ช่องไฟ: เรียกจากแผงช่องไฟตัวอักษร (scope = sel | para | page, r = ช่วงที่เลือก)
    ed.aiSpacing = async (scope, r) => {
      const err = aiPrecheck();
      if (err) return { error: err };
      const paras = ed.paragraphs('page').filter(p => p.text.trim());
      if (!paras.length) return { error: 'ยังไม่มีข้อความในหน้านี้' };
      if (paras.length > 150) return { error: `มี ${paras.length} ย่อหน้า มากเกินไปสำหรับ AI ครั้งเดียว` };
      const all = quill.getLines();
      let focus = [];
      if (scope !== 'page' && r) {
        const ls = r.length ? quill.getLines(r.index, r.length) : [quill.getLine(r.index)[0]].filter(Boolean);
        focus = ls.map(l => all.indexOf(l)).filter(n => n >= 0);
      }
      const payload = layoutPayload(paras);
      payload.focus = focus;
      delete payload.nobreakDictionary;
      try {
        const data = await askAiCached('spacing', JSON.stringify(payload));
        const okN = new Set(paras.map(p => p.n));
        const items = (Array.isArray(data.items) ? data.items : []).map(it => {
          const v = parseFloat(String(it.letterspacing).replace('\u2212', '-'));
          return { n: it.n, ls: Number.isFinite(v) ? Math.max(-0.03, Math.min(0.05, Math.round(v * 1000) / 1000)) : null, reason: String(it.reason || '') };
        }).filter(it => it.ls != null && okN.has(it.n) && (!focus.length || focus.includes(it.n)));
        return { summary: String(data.summary || ''), items, page: ed.currentPage(), model: PROVIDERS[provider].label };
      } catch (e) { return { error: aiErrorText(e) }; }
    };
    Object.assign(actions, {
      lyLocal() {
        const paras = ed.paragraphs($('#lyScope').value);
        $('#lyPlan').innerHTML = '';
        showLayoutResult(localPlan(paras), '');
      },
      async lyAi() {
        const err = aiPrecheck();
        if (err) { $('#lyStatus').textContent = err; return; }
        const paras = ed.paragraphs($('#lyScope').value);
        if (paras.length > 400) { $('#lyStatus').textContent = `มี ${paras.length} ย่อหน้า มากเกินไปสำหรับ AI ครั้งเดียว — เลือกขอบเขต “หน้านี้”`; return; }
        const payload = layoutPayload(paras);
        const btn = $('#lyAiBtn');
        btn.disabled = true;
        $('#lyStatus').textContent = `กำลังให้ ${PROVIDERS[provider].label} วางแผนจัดหน้า ${paras.length} ย่อหน้า… อาจใช้เวลาสักครู่`;
        try {
          const data = await askAi('layout', JSON.stringify(payload));
          showLayoutResult(fromAi(data, paras), data.plan || '');
        } catch (e) {
          $('#lyStatus').textContent = 'ไม่สำเร็จ: ' + aiErrorText(e);
        } finally { btn.disabled = false; }
      },
      lyApplyAll() {
        let n = 0;
        for (const it of lyItems) if (!it.status) { applyLy(it); if (it.status === 'done') n++; }
        renderLayout();
        say(`ปรับแล้ว ${n} ย่อหน้า (หน้าที่เปิดอยู่กดย้อนกลับได้)`);
      },
    });

    // ================= ทดสอบการวางใน e-Office =================
    // ผลทดสอบเก็บในเบราว์เซอร์นี้ และใช้ปรับการส่งออก (ถอด Word Joiner / ใช้ช่องว่างแทนแท็บ / แปลงช่องไฟแคบเป็นบีบฟอนต์) กับเตือนตอนคัดลอก
    const PT = window.eofficePasteTest;
    const PASTE_KEY = 'eoffice-editor:pastetest';
    const SAFE_FONT_KEY = 'eoffice-editor:safe-font-auto';
    const pasteSafeFontAuto = $('#pasteSafeFontAuto');
    let pasteSaved = (() => { try { return JSON.parse(store.get(PASTE_KEY) || 'null'); } catch { return null; } })();
    const ICON = { ok: ['✓', 'pt-ok', 'รอด'], changed: ['≈', 'pt-changed', 'เปลี่ยน'], lost: ['✗', 'pt-lost', 'หาย'], missing: ['?', 'pt-missing', 'ไม่พบ'] };
    function effectivePasteProfile() {
      const results = pasteSaved?.results;
      const base = results ? PT.profileOf(results) : { stripWJ: false, tabsAsSpaces: false, safeFontFallback: false };
      const savedPref = store.get(SAFE_FONT_KEY);
      const safeFontFallback = savedPref === '1' ? true : savedPref === '0' ? false : !!base.safeFontFallback;
      return { ...base, safeFontFallback };
    }
    function applyPasteProfile() {
      const results = pasteSaved?.results;
      const prof = effectivePasteProfile();
      if (pasteSafeFontAuto) pasteSafeFontAuto.checked = !!prof.safeFontFallback;
      ed.setExportProfile(prof);
      ed.setCopyAdvisor(results ? html => PT.adviceFor(results, html, prof) : null);
    }
    function renderPasteResults() {
      const sum = $('#pasteSummary'), list = $('#pasteList');
      const profile = effectivePasteProfile();
      if (!pasteSaved) {
        sum.innerHTML = profile.safeFontFallback
          ? '<div class="hint">ปรับการส่งออกอัตโนมัติ: แปลงช่องไฟแคบเป็นบีบฟอนต์ 15.8–15.9 pt อัตโนมัติเมื่อคัดลอก</div>'
          : '';
        list.innerHTML = '';
        return;
      }
      const rs = pasteSaved.results, count = s => rs.filter(r => r.state === s).length;
      sum.innerHTML = `<div class="hint">ผลทดสอบเมื่อ ${esc(new Date(pasteSaved.at).toLocaleString('th-TH'))} (เก็บในเบราว์เซอร์นี้)</div>
        <div class="pt-sum">${['ok', 'changed', 'lost', 'missing'].filter(s => count(s)).map(s => `<span class="pt-pill ${ICON[s][1]}">${ICON[s][0]} ${ICON[s][2]} ${count(s)}</span>`).join('')}<span class="pt-pill pt-missing">จาก ${rs.length} ข้อ</span></div>`;
      const notes = [];
      if (profile.stripWJ) notes.push('การส่งออกจะถอด Word Joiner ออก');
      if (profile.tabsAsSpaces) notes.push('การส่งออกจะใช้ช่องว่างห้ามตัด 8 ตัวแทนแท็บ');
      if (profile.safeFontFallback) notes.push('แปลงช่องไฟแคบเป็นบีบฟอนต์ 15.8–15.9 pt อัตโนมัติเมื่อคัดลอก');
      if (notes.length) sum.innerHTML += `<div class="hint">ปรับการส่งออกอัตโนมัติ: ${notes.join(' · ')}</div>`;
      // ข้อที่ไม่ผ่านขึ้นก่อน เรียงตามความรุนแรง
      const order = { lost: 0, changed: 1, missing: 2, ok: 3 };
      list.innerHTML = [...rs].sort((a, b) => order[a.state] - order[b.state]).map(r => {
        const [ic, cls] = ICON[r.state];
        return `<li><div class="pt-row"><span class="pt-icon ${cls}" style="background:none">${ic}</span><span><b>${esc(r.id)}</b> ${esc(r.label)} <span class="n" style="display:inline">— ${esc(r.detail || '')}</span></span>${r.state !== 'ok' ? `<span class="n">ผลกระทบ: ${esc(r.impact || '')}</span>` : ''}</div></li>`;
      }).join('');
    }
    pasteSafeFontAuto?.addEventListener('change', () => {
      store.set(SAFE_FONT_KEY, pasteSafeFontAuto.checked ? '1' : '0');
      applyPasteProfile();
      renderPasteResults();
      say(pasteSafeFontAuto.checked
        ? 'เปิดการแปลงช่องไฟแคบเป็นบีบฟอนต์ 15.8–15.9 pt อัตโนมัติเมื่อคัดลอกแล้ว'
        : 'ปิดการแปลงช่องไฟแคบเป็นบีบฟอนต์อัตโนมัติแล้ว');
    });
    function showPasteAnalysis(html) {
      const a = PT.analyze(html);
      if (a.found === 0) { $('#pasteStatus').textContent = 'ไม่พบรหัสทดสอบ [Txx] ในสิ่งที่วาง — ตรวจว่าคัดลอกจากหน้า e-Office ที่วางชุดทดสอบไว้'; return; }
      pasteSaved = { at: Date.now(), results: a.results };
      store.set(PASTE_KEY, JSON.stringify(pasteSaved));
      applyPasteProfile();
      renderPasteResults();
      $('#pasteStatus').textContent = a.found < a.total ? `พบรหัสทดสอบ ${a.found} จาก ${a.total} ข้อ — ข้อที่ไม่พบอาจวางไม่ครบ` : `วิเคราะห์ครบ ${a.total} ข้อแล้ว`;
      say('บันทึกผลทดสอบการวางแล้ว — การส่งออกจะปรับตามผลนี้');
    }
    $('#pasteBox').addEventListener('paste', e => {
      e.preventDefault();
      const html = e.clipboardData.getData('text/html'), text = e.clipboardData.getData('text/plain');
      if (!html) { $('#pasteStatus').textContent = 'คลิปบอร์ดมีแต่ข้อความธรรมดา (ไม่มี HTML) จึงวิเคราะห์รูปแบบไม่ได้ — คัดลอกจากหน้า e-Office ที่แสดงผลเอกสาร ไม่ใช่จากช่องแก้ไขข้อความดิบ'; return; }
      showPasteAnalysis(html);
      $('#pasteBox').textContent = `วางแล้ว (${html.length.toLocaleString()} ตัวอักษร HTML, ${text.length.toLocaleString()} ตัวอักษรข้อความ)`;
    });
    Object.assign(actions, {
      async pasteCopy() {
        const ok = await ed.writeClipboard(PT.buildHtml(), PT.buildText());
        $('#pasteStatus').textContent = ok ? 'คัดลอกชุดทดสอบแล้ว — วางใน e-Office (ขั้นที่ 2)' : 'คัดลอกอัตโนมัติไม่ได้ — เบราว์เซอร์ไม่อนุญาต';
        say($('#pasteStatus').textContent);
      },
      async pasteRead() {
        try {
          const items = await navigator.clipboard.read();
          for (const it of items) {
            if (it.types.includes('text/html')) { showPasteAnalysis(await (await it.getType('text/html')).text()); return; }
          }
          $('#pasteStatus').textContent = 'คลิปบอร์ดไม่มี HTML — คัดลอกจาก e-Office แล้วลองใหม่ หรือวางในกล่องด้านบน';
        } catch (err) {
          $('#pasteStatus').textContent = 'อ่านคลิปบอร์ดไม่ได้ (' + (err.name === 'NotAllowedError' ? 'ยังไม่ได้อนุญาต' : err.message) + ') — วางในกล่องด้านบนด้วย Ctrl+V แทน';
        }
      },
      pastePreview() {
        let html = ed.exportHtml();
        if ($('#pasteSim').checked) {
          if (!pasteSaved) { $('#pasteStatus').textContent = 'ยังไม่มีผลทดสอบให้จำลอง — ทำขั้นตอนทดสอบก่อน'; return; }
          html = PT.simulate(html, pasteSaved.results);
        }
        const f = $('#pasteFrame');
        f.hidden = false;
        f.srcdoc = `<!doctype html><meta charset="utf-8"><body style="margin:12px;font-family:Tahoma,sans-serif">${html}</body>`;
      },
      pasteClear() {
        if (!confirm('ลบผลทดสอบการวาง? การส่งออกจะกลับไปใช้ค่าปกติ')) return;
        pasteSaved = null;
        store.del(PASTE_KEY);
        applyPasteProfile();
        renderPasteResults();
        $('#pasteStatus').textContent = 'ลบผลทดสอบแล้ว';
      },
    });
    applyPasteProfile();
    renderPasteResults();

    // ================= จัดรูปแบบอัตโนมัติ (ทีเดียวจบ) =================
    // รันขั้นตอนที่เลือกต่อกัน: ถ่ายภาพทั้งเอกสารไว้ก่อน → ทำทีละขั้นพร้อมนับจุดที่เปลี่ยน → (ตัวอย่าง) คืนภาพเดิม / (จัดจริง) เก็บภาพไว้ให้ย้อนกลับทุกหน้า
    const AU_KEY = 'eoffice-editor:auto';
    const AU_DEFAULT = { scope: 'page', digits: 'keep', clean: true, bigspace: true, blank: true, misspell: false, dates: false, layout: true, bind: true, spread: true, pagenum: true, aiLayout: false, aiCheck: false, aiRewrite: false, aiAudit: false };
    const auOpts = (() => { try { return { ...AU_DEFAULT, ...JSON.parse(store.get(AU_KEY) || '{}') }; } catch { return { ...AU_DEFAULT }; } })();
    const CLEAN_KINDS = new Set(['ไม้ยมก', 'ฯลฯ', 'สระแอ', 'สระอำ', 'วรรณยุกต์ซ้ำ', 'สระซ้ำ', 'เว้นวรรคซ้อน', 'ช่องว่างท้ายบรรทัด', 'ช่องว่างหน้าเครื่องหมาย']);
    let auUndo = null, auFrames = null;
    const auVis = s => String(s).replace(/ /g, '␣').replace(/ /g, '⍽').replace(/⁠/g, '⁀').replace(/\t/g, '→').replace(/[​‌‍﻿]/g, '⌀').replace(/\n/g, '⏎');
    const isBlankLine = l => l.statics.blotName === 'block' && l.length() === 1;

    // ----- ขั้นตอน AI: เรียกผ่านผู้ให้บริการ/คีย์/ยินยอมที่ตั้งไว้ในแท็บผู้ช่วย AI -----
    const AI_FUNCS = ['aiLayout', 'aiCheck', 'aiRewrite', 'aiAudit'];
    const aiCache = new Map();         // เก็บคำตอบของ AI ตามข้อมูลที่ส่ง: ดูตัวอย่างแล้วจัดจริงทันทีจะไม่เรียก AI (และไม่เสียค่าใช้จ่าย) ซ้ำ
    const hashStr = s => { let h = 5381; for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0; return h; };
    async function askAiCached(taskKey, payloadText) {
      const key = `${provider}|${modelOf(provider)}|${taskKey}|${payloadText.length}|${hashStr(payloadText)}`;
      if (aiCache.has(key)) return aiCache.get(key);
      const data = await askAi(taskKey, payloadText);
      aiCache.set(key, data);
      if (aiCache.size > 60) aiCache.delete(aiCache.keys().next().value);
      return data;
    }
    const digitsOf = s => toArabic(String(s)).replace(/[^0-9]/g, '').split('').sort().join('');
    const pageTextOf = p => (p === ed.currentPage() ? quill.getText() : docText(ed.pages()[p].delta).replaceAll(OBJ, ''));
    // แก้ข้อความตามรายการ {wrong, suggest} ของ AI: แทนที่เฉพาะตำแหน่งแรกที่พบ และข้ามรายการที่ผิดปกติ
    function applyTextEdits(q, items, samples, page) {
      let n = 0;
      for (const it of items) {
        const wrong = String(it.wrong ?? ''), suggest = String(it.suggest ?? '');
        if (!wrong || wrong === suggest || wrong.length > 120 || suggest.length > 200 || /\n/.test(wrong + suggest)) continue;
        const delta = q.getContents(), i = docText(delta).indexOf(wrong);
        if (i < 0 || wrong.includes(OBJ)) continue;
        q.updateContents(new Delta().retain(i).delete(wrong.length).insert(suggest, attrsAt(delta, i)), 'user');
        n++;
        if (samples.length < 12) samples.push(`หน้า ${page + 1}: “${auVis(wrong)}” → “${auVis(suggest)}”${it.reason ? ` (${it.reason})` : ''}`);
      }
      return n;
    }
    // เขียนย่อหน้าใหม่ตามที่ AI เรียบเรียง พร้อมเกราะป้องกัน: ความยาวไม่เปลี่ยนมาก ตัวเลขทุกตัวต้องตรง ข้อความต้องไม่ถูกแก้ระหว่างทาง
    function applyRewrites(q, items, chunk, samples, page) {
      let n = 0;
      for (const it of items) {
        const orig = chunk.find(c => c.n === it.n);
        if (!orig) continue;
        const text = String(it.text ?? '').replace(/\s*\n+\s*/g, ' ').trim();
        if (!text || text === orig.text) continue;
        const skip = why => { if (samples.length < 12) samples.push(`ข้ามย่อหน้า ${it.n + 1} (หน้า ${page + 1}): ${why}`); };
        const ratio = text.length / orig.text.length;
        if (ratio < 0.5 || ratio > 1.8) { skip('ความยาวเปลี่ยนมากเกินไป'); continue; }
        if (digitsOf(text) !== digitsOf(orig.text)) { skip('ตัวเลขไม่ตรงกับต้นฉบับ'); continue; }
        const line = q.getLines()[it.n];
        if (!line) continue;
        const at = q.getIndex(line), len = line.length() - 1;
        const ops = q.getContents(at, len).ops;
        if (!ops.every(op => typeof op.insert === 'string')) { skip('มีรูปหรือวัตถุฝังอยู่'); continue; }
        if (ops.map(op => op.insert).join('').replace(/\u00A0/g, ' ').replace(/\u2060/g, '') !== orig.text) { skip('ข้อความถูกแก้ไประหว่างทาง'); continue; }
        q.updateContents(new Delta().retain(at).delete(len).insert(text, ops[0]?.attributes), 'user');
        n++;
        if (samples.length < 12) samples.push(`หน้า ${page + 1} ย่อหน้า ${it.n + 1}: “${orig.text.slice(0, 40)}…” → “${text.slice(0, 40)}…”${it.reason ? ` (${it.reason})` : ''}`);
      }
      return n;
    }
    let auBusy = false;

    async function auRun(opts, { restore }) {
      const scope = opts.scope, log = [];
      const snap = ed.snapshotAll();
      const s0 = ed.settings();
      const settings0 = { pageNumbers: s0.pageNumbers, pageDigits: s0.pageDigits, listDigits: s0.listDigits };
      const undoInfo = { snap, settings0 };
      const before = ed.exportHtml();
      const prof = pasteSaved?.results ? PT.profileOf(pasteSaved.results) : {};
      const progress = msg => { $('#auStatus').textContent = msg; $('#auShieldMsg').textContent = msg; if (auCancel) throw new Error('ยกเลิกโดยผู้ใช้'); };
      const chk = () => { if (auCancel) throw new Error('ยกเลิกโดยผู้ใช้'); };
      const step = (key, label, fn) => {
        const samples = [];
        const count = fn(samples) || 0;
        log.push({ key, label, count, samples: samples.slice(0, 3) });
      };
      // แทนที่ตาม regex ทั้งขอบเขต พร้อมเก็บตัวอย่างก่อน→หลัง
      const rep = (re, f, samples) => replaceInDoc(scope, re, (...m) => {
        const r = f(...m);
        if (r !== m[0] && samples.length < 12) samples.push(`“${auVis(m[0])}” → “${auVis(r)}”`);
        return r;
      });
      const pageList = () => (scope === 'all' ? ed.pages().map((_, i) => i) : [ed.currentPage()]);
      // ขั้นตอน AI: ล้มเหลวแล้วข้ามขั้นนั้นพร้อมแจ้งเหตุผล ขั้นอื่นทำต่อ
      const aiStep = async (key, label, fn, { max = 3, report = false } = {}) => {
        const samples = [];
        let count = 0;
        try { count = (await fn(samples)) || 0; chk(); } catch (err) { if (auCancel) throw err; samples.unshift('ไม่สำเร็จ: ' + aiErrorText(err)); }
        log.push({ key, label, count, report, samples: samples.slice(0, max) });
      };

      try {
        if (opts.blank) step('blank', 'ลบบรรทัดว่างซ้อนกัน', samples => {
          let n = 0;
          for (const p of pageList()) ed.withPage(p, q => {
            const lines = q.getLines();
            let i = lines.length - 1;
            while (i > 0) {
              if (!isBlankLine(lines[i])) { i--; continue; }
              let j = i - 1;
              while (j >= 0 && isBlankLine(lines[j])) { q.deleteText(q.getIndex(lines[j]), 1, 'user'); n++; j--; }
              if (i - j > 1 && samples.length < 3) samples.push(`หน้า ${p + 1}: ลบ ${i - j - 1} บรรทัดว่างที่ซ้อนกัน`);
              i = j;
            }
          });
          return n;
        });
        if (opts.clean) step('clean', 'ล้างข้อความ', samples => {
          let n = rep(/[\u200B\u200C\u200D\uFEFF]/g, () => '', samples);
          for (const [kind, re, fix] of RULES) {
            if (!CLEAN_KINDS.has(kind)) continue;
            n += kind === 'เว้นวรรคซ้อน' ? rep(/ {2,}/g, m => (opts.bigspace ? (m.length > 2 ? '  ' : m) : ' '), samples) : rep(re, fix, samples);
          }
          return n;
        });
        if (opts.misspell) step('misspell', 'แก้คำสะกดที่ผิดบ่อย', samples => rep(MISSPELL_RE, m => MISSPELL[m] || m, samples));
        if (opts.dates) step('dates', 'วันที่แบบราชการ', samples => DATE_RULES.reduce((n, [re, fix]) => n + rep(re, (...m) => fix(...m) || m[0], samples), 0));
        if (opts.digits === 'thai') step('digits', 'เปลี่ยนเป็นเลขไทย', samples => rep(/[0-9]+/g, toThai, samples));
        if (opts.digits === 'arabic') step('digits', 'เปลี่ยนเป็นเลขอารบิก', samples => rep(/[๐-๙]+/g, toArabic, samples));

        // ---- AI ที่แก้ข้อความ (ทำก่อนจัดหน้า เพราะการวัดบรรทัดต้องวัดหลังข้อความนิ่งแล้ว) ----
        let aiOk = false;
        if (AI_FUNCS.some(k => opts[k])) {
          const pre = aiPrecheck();
          if (pre) log.push({ key: 'ai', label: 'AI (ข้ามทั้งหมด)', count: 0, samples: [pre] });
          else aiOk = true;
        }
        if (aiOk && opts.aiCheck) await aiStep('aiCheck', 'AI ตรวจคำผิด/ไวยากรณ์/การใช้คำ', async samples => {
          let n = 0;
          for (const p of pageList()) {
            progress(`AI ตรวจคำผิด หน้า ${p + 1}…`);
            const text = pageTextOf(p).replace(/\n+$/, '');
            if (text.trim().length < 3) continue;
            if (text.length > AI_MAX_CHARS) { samples.push(`หน้า ${p + 1} ยาวเกิน ${AI_MAX_CHARS.toLocaleString()} ตัวอักษร จึงข้าม`); continue; }
            const data = await askAiCached('check', text);
            n += ed.withPage(p, q => applyTextEdits(q, data.items || [], samples, p));
          }
          return n;
        });
        if (aiOk && opts.aiRewrite) await aiStep('aiRewrite', 'AI เรียบเรียงภาษาราชการ', async samples => {
          let n = 0;
          const all = ed.paragraphs(scope);
          for (const p of pageList()) {
            // เฉพาะย่อหน้าเนื้อความ/รายการ ที่ยาวพอ และมีรูปแบบอักษรชุดเดียว (ไม่เสียตัวหนา/เอียงที่ตั้งใจใส่)
            const cand = all.filter(x => x.page === p && ['body', 'list'].includes(guessRole(x)) && x.variety <= 1 && x.text.trim().length >= 30 && x.text.length <= 1500)
              .map(x => ({ n: x.n, text: x.text.replace(/\u00A0/g, ' ').replace(/\u2060/g, '') }));
            const chunks = [];
            for (const c of cand) {
              const last = chunks[chunks.length - 1];
              if (last && last.chars + c.text.length <= 12000) { last.items.push(c); last.chars += c.text.length; } else chunks.push({ items: [c], chars: c.text.length });
            }
            for (const [i, ch] of chunks.entries()) {
              progress(`AI เรียบเรียงภาษาราชการ หน้า ${p + 1}${chunks.length > 1 ? ` (ชุด ${i + 1}/${chunks.length})` : ''}…`);
              const data = await askAiCached('rewrite', JSON.stringify({ paragraphs: ch.items }));
              n += ed.withPage(p, q => applyRewrites(q, data.items || [], ch.items, samples, p));
            }
          }
          return n;
        });

        // ---- จัดหน้า: แบบในเครื่อง (วัดจากหน้าจอ) หรือให้ AI วางแผน ----
        // ถ้าเลือก AI วางแผนจัดหน้า ขั้น “จัดย่อหน้า/กระจายตัวอักษร” ในเครื่องจะถูกแทน เหลือเฉพาะการผูกตัวเลขกับหน่วย
        const L = opts.aiLayout ? { layout: false, spread: false, bind: opts.bind } : opts;
        if (L.layout || L.bind || L.spread) {
          const items = localPlan(ed.paragraphs(scope));
          const cnt = { layout: 0, bind: 0, spread: 0 }, smp = { layout: [], bind: [], spread: [] };
          const where = it => `หน้า ${it.page + 1} ย่อหน้า ${it.n + 1}`;
          for (const it of items) {
            const { letterspacing, ...block } = it.changes;
            const lay = L.layout ? block : {};
            const ls = L.spread && letterspacing != null && Math.abs(letterspacing) <= 0.03 ? letterspacing : null;
            const bind = L.bind ? it.bind : [], join = L.bind && !prof.stripWJ ? (it.join || []) : [];
            if (!Object.keys(lay).length && ls == null && !bind.length && !join.length) continue;
            if (join.length) addNoBreak(join, true);
            ed.applyParagraph(it.page, it.n, lay, bind, ls != null ? { letterspacing: ls } : {}, join);
            if (Object.keys(lay).length) { cnt.layout++; smp.layout.push(`${where(it)}: ${describeChanges({ ...it, changes: lay, bind: [], join: [] })}`); }
            if (bind.length || join.length) { cnt.bind++; smp.bind.push(`${where(it)}: ${[...bind, ...join].map(w => `“${auVis(w)}”`).join(', ')}`); }
            if (ls != null) { cnt.spread++; smp.spread.push(`${where(it)}: ช่องไฟ ${signedEm(ls)}`); }
          }
          const lab = { layout: 'จัดย่อหน้าให้สอดคล้อง', bind: 'ตัดคำ: ผูกตัวเลขกับหน่วย/ชื่อ', spread: 'กระจายตัวอักษร: ปรับช่องไฟ' };
          for (const k of ['layout', 'bind', 'spread']) if (L[k]) log.push({ key: k, label: lab[k], count: cnt[k], samples: smp[k].slice(0, 3) });
        }
        if (aiOk && opts.aiLayout) await aiStep('aiLayout', 'AI วางแผนจัดหน้า (ตัดคำ/กระจายตัวอักษร/ระยะบรรทัด)', async samples => {
          let n = 0;
          const all = ed.paragraphs(scope);
          for (const p of pageList()) {
            const paras = all.filter(x => x.page === p);
            if (!paras.length) continue;
            progress(`AI วางแผนจัดหน้า หน้า ${p + 1}…`);
            const data = await askAiCached('layout', JSON.stringify(layoutPayload(paras)));
            for (const it of fromAi(data, paras)) {
              const { letterspacing, ...block } = it.changes;
              const ls = letterspacing != null && Math.abs(letterspacing) <= 0.05 ? letterspacing : null;
              const join = prof.stripWJ ? [] : (it.join || []);
              if (!Object.keys(block).length && ls == null && !it.bind.length && !join.length) continue;
              if (join.length) addNoBreak(join, true);
              ed.applyParagraph(it.page, it.n, block, it.bind, ls != null ? { letterspacing: ls } : {}, join);
              n++;
              if (samples.length < 12) samples.push(`หน้า ${it.page + 1} ย่อหน้า ${it.n + 1}: ${describeChanges({ ...it, changes: { ...block, ...(ls != null ? { letterspacing: ls } : {}) }, join })}${it.reason ? ` — ${it.reason}` : ''}`);
            }
          }
          return n;
        });
        if (opts.bind) {
          if (prof.stripWJ) log.push({ key: 'wj', label: 'ผูกคำในพจนานุกรม (ข้าม)', count: 0, samples: ['ผลทดสอบวางบอกว่า e-Office ล้าง Word Joiner จึงไม่ผูกคำ'] });
          else step('wj', 'ผูกคำในพจนานุกรมคำห้ามตัด', () => ed.bindWords(scope, noBreak));
        }
        if (opts.pagenum || opts.digits !== 'keep') step('pagenum', 'เลขหน้า / เลขรายการ', samples => {
          let n = 0;
          const set = (k, v, text) => { if (ed.settings()[k] !== v) { ed.setSetting(k, v); n++; samples.push(text); } };
          if (opts.pagenum) set('pageNumbers', true, 'เปิดเลขหน้า “- ๒ -” ตอนพิมพ์');
          if (opts.digits !== 'keep') { set('pageDigits', opts.digits, `เลขหน้าเป็น${opts.digits === 'thai' ? 'เลขไทย' : 'เลขอารบิก'}`); set('listDigits', opts.digits, `เลขรายการเป็น${opts.digits === 'thai' ? 'เลขไทย' : 'เลขอารบิก'}`); }
          return n;
        });
        // ---- AI ตรวจรายงาน (ทำท้ายสุด ตรวจข้อความฉบับสุดท้าย ไม่แก้เอกสาร) ----
        if (aiOk && opts.aiAudit) await aiStep('aiAudit', 'AI ตรวจโครงสร้างและความสอดคล้อง (รายงาน)', async samples => {
          progress('AI ตรวจโครงสร้างหนังสือ…');
          const text = pageList().map(p => `===== หน้า ${p + 1} =====\n${pageTextOf(p).replace(/\n+$/, '').replace(/\u2060/g, '')}`).join('\n');
          if (text.length > AI_MAX_CHARS) { samples.push(`เอกสารยาวเกิน ${AI_MAX_CHARS.toLocaleString()} ตัวอักษร — เลือกขอบเขต “หน้านี้”`); return 0; }
          const data = await askAiCached('audit', text);
          if (data.summary) samples.push('สรุป: ' + data.summary);
          for (const nt of data.notes || []) samples.push(`[${nt.severity}] ${nt.where}: ${nt.issue} → ${nt.suggestion}`);
          return (data.notes || []).length;
        }, { max: 14, report: true });

        const after = ed.exportHtml();
        if (restore) auRestore(undoInfo);
        return { log, before, after, undoInfo };
      } catch (err) {
        auRestore(undoInfo);          // เกิดข้อผิดพลาดกลางทาง: คืนเอกสารทั้งหมดก่อนแจ้ง ไม่ปล่อยให้ค้างครึ่งทาง
        throw err;
      }
    }
    function auRestore(info) {
      ed.restoreAll(info.snap);
      for (const [k, v] of Object.entries(info.settings0)) if (ed.settings()[k] !== v) ed.setSetting(k, v);
    }
    function auReadOpts() {
      for (const c of $$('[data-au]', panel)) auOpts[c.dataset.au] = c.checked;
      auOpts.scope = $('#auScope').value;
      auOpts.digits = $('#auDigits').value;
      store.set(AU_KEY, JSON.stringify(auOpts));
      return { ...auOpts };
    }
    // ประเมินปริมาณที่จะส่งให้ AI (ตัวอักษรของขอบเขตที่เลือก × จำนวนฟังก์ชัน AI) และแสดงผู้ให้บริการที่ใช้
    function auAiInfo() {
      const on = AI_FUNCS.filter(k => $(`[data-au=${k}]`, panel).checked);
      const info = $('#auAiInfo');
      for (const k of ['layout', 'spread']) $(`[data-au=${k}]`, panel).disabled = $('[data-au=aiLayout]', panel).checked;
      if (!on.length) { info.textContent = 'ไม่ได้เลือกฟังก์ชัน AI — ทำงานในเครื่องทั้งหมด ไม่ส่งข้อมูลออกนอกเครื่อง'; return; }
      const scope = $('#auScope').value;
      const idx = scope === 'all' ? ed.pages().map((_, i) => i) : [ed.currentPage()];
      const chars = idx.reduce((n, p) => n + pageTextOf(p).length, 0);
      const dest = staysLocal() ? 'เซิร์ฟเวอร์ในเครื่อง (ไม่ออกนอกเครื่อง)' : `${PROVIDERS[provider].label} (${modelOf(provider)})`;
      const pre = aiPrecheck();
      info.innerHTML = `${esc(dest)} · ส่งประมาณ ${chars.toLocaleString()} ตัวอักษร × ${on.length} ฟังก์ชัน · ดูตัวอย่างจะเรียก AI จริง (มีค่าใช้จ่าย) แต่ผลที่ได้ถูกเก็บไว้ ถ้ากด “จัดทั้งหมด” ต่อทันทีจะไม่เรียกซ้ำ${pre ? ` · <b style="color:#b91c1c">⚠ ${esc(pre)}</b>` : ''}`;
    }
    function renderAuto() {
      for (const c of $$('[data-au]', panel)) c.checked = !!auOpts[c.dataset.au];
      $('#auScope').value = auOpts.scope;
      $('#auDigits').value = auOpts.digits;
      $('#auUndoBtn').disabled = !auUndo;
      auAiInfo();
    }
    panel.addEventListener('change', e => { if (e.target.closest('[data-panel="auto"]')) auAiInfo(); });
    function auShow(which) {
      if (!auFrames) return;
      $('#auCompare').hidden = false;
      $('#auShowing').textContent = which === 'before' ? 'ก่อนจัด (หน้าที่เปิดอยู่)' : 'หลังจัด (หน้าที่เปิดอยู่)';
      $('#auFrame').srcdoc = `<!doctype html><meta charset="utf-8"><body style="margin:12px;font-family:Tahoma,sans-serif">${auFrames[which]}</body>`;
    }
    function auRender(res, applied) {
      const total = res.log.filter(s => !s.report).reduce((n, s) => n + s.count, 0);
      const notes = res.log.filter(s => s.report).reduce((n, s) => n + s.count, 0);
      $('#auLog').innerHTML = res.log.map(s => `<li><div class="au-step"><span class="au-cnt${s.count ? '' : ' zero'}">${s.count}</span><span>${esc(s.label)}</span></div>${s.samples.map(x => `<span class="au-ex">${esc(x)}</span>`).join('')}</li>`).join('')
        || '<li class="hint">ไม่ได้เลือกขั้นตอนใดเลย</li>';
      $('#auStatus').textContent = applied
        ? (total ? `จัดแล้ว ${total} จุด — ย้อนกลับทั้งเอกสารได้ด้วยปุ่ม “ย้อนกลับทั้งหมด”` : 'ไม่มีจุดที่ต้องแก้ เอกสารเรียบร้อยอยู่แล้ว')
        : (total ? `ตัวอย่าง: จะเปลี่ยน ${total} จุด (ยังไม่เปลี่ยนเอกสาร) — กด “จัดทั้งหมด” เพื่อใช้จริง` : 'ตัวอย่าง: ไม่มีจุดที่ต้องแก้');
      if (notes) $('#auStatus').textContent += ` · ข้อสังเกตจาก AI ${notes} ข้อ (รายงานอย่างเดียว)`;
      auFrames = { before: res.before, after: res.after };
      auShow('after');
    }
    Object.assign(actions, {
      auPreview() { return auGo(false); },
      auApply() { return auGo(true); },
      auUndo() {
        if (!auUndo) return;
        auRestore(auUndo);
        auUndo = null;
        $('#auUndoBtn').disabled = true;
        $('#auStatus').textContent = 'ย้อนกลับการจัดอัตโนมัติแล้ว (ทุกหน้า)';
        say('ย้อนกลับการจัดอัตโนมัติทั้งหมดแล้ว');
      },
      auShow(btn) { auShow(btn.dataset.which); },
    });
    // รันตัวจัดอัตโนมัติ (ตัวอย่างหรือจริง) พร้อมล็อกหน้าจอระหว่างรอ AI เพื่อไม่ให้แก้เอกสารพร้อมกัน
    // ล็อกหน้าจอระหว่างรัน: ใช้แผ่นกั้นเต็มจอ + บล็อกคีย์บอร์ด (ห้ามตั้ง contenteditable=false เพราะ Quill จะทิ้งการแก้ไขแบบ user ทั้งหมดโดยไม่แจ้ง)
    const shield = document.createElement('div');
    shield.id = 'auShield';
    shield.hidden = true;
    shield.innerHTML = '<div class="au-shield-card"><div id="auShieldMsg" role="status">กำลังจัดอัตโนมัติ…</div><button type="button" class="tbtn" id="auCancelBtn">ยกเลิก</button></div>';
    document.body.append(shield);
    let auCancel = false;
    $('#auCancelBtn').addEventListener('click', () => { auCancel = true; $('#auShieldMsg').textContent = 'กำลังยกเลิกและคืนเอกสารเดิม…'; });
    document.addEventListener('keydown', e => { if (auBusy) { e.preventDefault(); e.stopPropagation(); } }, true);
    function auLock(on) {
      auBusy = on;
      auCancel = false;
      shield.hidden = !on;
      if (on) { document.activeElement?.blur?.(); $('#auShieldMsg').textContent = 'กำลังจัดอัตโนมัติ…'; }
      for (const b of $$('[data-act^=au]', panel)) if (b.dataset.act !== 'auShow') b.disabled = on || (b.dataset.act === 'auUndo' && !auUndo);
    }
    async function auGo(apply) {
      if (auBusy) return;
      const o = auReadOpts();
      if (apply && o.scope === 'all' && !confirm(`จัดรูปแบบอัตโนมัติทุกหน้า (${ed.pages().length} หน้า)? ย้อนกลับทั้งหมดได้ด้วยปุ่ม “ย้อนกลับทั้งหมด”`)) return;
      auLock(true);
      try {
        const res = await auRun(o, { restore: !apply });
        if (apply) auUndo = res.undoInfo;
        auRender(res, apply);
        say(apply ? 'จัดรูปแบบอัตโนมัติแล้ว' : 'ดูตัวอย่างการจัดอัตโนมัติแล้ว — เอกสารยังไม่เปลี่ยน');
      } catch (err) {
        $('#auStatus').textContent = (auCancel ? 'ยกเลิกแล้ว (คืนเอกสารเดิม)' : 'ไม่สำเร็จ (คืนเอกสารเดิมแล้ว): ' + (err?.message || err));
      } finally { auLock(false); }
    }
    onTab.auto = renderAuto;
    renderAuto();

    showTab(store.get(KEY.tab) || 'num');
    if (store.get(KEY.panel) === '1') setOpen(true);
    window.eofficeTools = { bahtText, thaiDate, scanOffline, replaceInDoc, toThai, toArabic, showTab, setOpen, applyTheme };
  }
})();

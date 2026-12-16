/**
 * แอปตรวจความพร้อมสินค้า (Google Sheets)
 * วิธีติดตั้ง: วางโค้ดทั้งหมดนี้ใน Apps Script กดบันทึก เลือกฟังก์ชัน setup แล้วกด "เรียกใช้"
 * รหัสแอดมินอยู่ที่แท็บ "ตั้งค่า" รหัสของแต่ละคนอยู่ที่แท็บ "ผู้ตรวจ"
 * ถ้าเคยติดตั้งรุ่นก่อน: วางทับโค้ดเดิม กดบันทึก แล้วเรียกใช้ setup อีกครั้ง ข้อมูลเดิมไม่หาย
 */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return; // เรียกจากหน้าเว็บไม่ได้ ใช้ได้เฉพาะเจ้าของชีต
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  var made = function (name, head, widths) {
    var sh = ss.getSheetByName(name), isNew = !sh;
    if (isNew) {
      sh = ss.insertSheet(name);
      sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1746b0').setFontColor('#ffffff');
      sh.setFrozenRows(1);
      widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    }
    return isNew ? sh : null;
  };
  made(T_.checks, HEAD_, [110, 100, 170, 70, 90, 100, 120, 280, 140, 150, 220]);
  if (ss.getSheetByName(T_.checks).getLastRow() > 0) label_(ss.getSheetByName(T_.checks), 11, HEAD_[10]);
  made(T_.plans, ['สัปดาห์เริ่มวันจันทร์', 'PO', 'BLOCK'], [160, 80, 260]);
  var who = made(T_.who, ['ผู้ตรวจ', 'รหัสส่วนตัว'], [240, 140]);
  if (who) put_(who, WHO_.map(function (n) { return [n, rand_(6)]; }));
  else fillCodes_(ss.getSheetByName(T_.who));
  var cfg = made(T_.cfg, ['รายการ', 'ค่า'], [200, 640]);
  if (cfg) put_(cfg, [['รหัสแอดมิน', rand_(10)], ['รหัสลิงก์ Excel', rand_(24)], ['ลิงก์แอป', 'จะขึ้นเองหลังเปิดแอปครั้งแรก'], ['ลิงก์สำหรับ Excel', 'จะขึ้นเองหลังเปิดแอปครั้งแรก']]);
  else { // ยกระดับจากรุ่นรหัสเดียว: ออกรหัสแอดมินใหม่ เพราะรหัสเดิมอาจแจกทีมไปแล้ว
    var cs = ss.getSheetByName(T_.cfg), cn = cs.getLastRow(), cv = cn > 1 ? cs.getRange(2, 1, cn - 1, 1).getDisplayValues() : [];
    cv.forEach(function (r, i) { if (r[0].trim() === 'รหัสเข้าแอป') cs.getRange(i + 2, 1, 1, 2).setValues([['รหัสแอดมิน', rand_(10)]]); });
  }
  bump_();
  ss.setActiveSheet(ss.getSheetByName(T_.cfg));
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!PropertiesService.getScriptProperties().getProperty('SHEET_ID')) return HtmlService.createHtmlOutput('ยังไม่ได้ติดตั้ง ให้กลับไปที่ Apps Script แล้วเรียกใช้ฟังก์ชัน setup ก่อน');
  if (p.excel !== undefined) {
    var key = conf_()['รหัสลิงก์ Excel'], out = '';
    if (key && p.excel === key) {
      out = '\ufeff' + [HEAD_].concat(rows_(T_.checks, 11)).map(function (r) {
        return r.map(function (v) { return '"' + String(v).replace(/"/g, '""') + '"'; }).join(',');
      }).join('\r\n');
      return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.CSV);
    }
    return ContentService.createTextOutput('รหัสลิงก์ Excel ไม่ถูกต้อง');
  }
  try { links_(); } catch (err) {}
  return HtmlService.createHtmlOutput(HTML_.join('\n')).setTitle('ตรวจความพร้อมสินค้า').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// หน้าแอปที่อยู่บน GitHub Pages เรียกผ่านช่องทางนี้ ต้องมีรหัสทุกครั้งเหมือนกัน
function doPost(e) {
  var r;
  try { var q = JSON.parse(e.postData.contents); r = api(q.pass, String(q.action), q.json); } catch (err) { r = JSON.stringify({ err: 'bad' }); }
  return ContentService.createTextOutput(r).setMimeType(ContentService.MimeType.JSON);
}

// แก้ในชีตโดยตรงแล้วให้แอปรู้ว่าข้อมูลเปลี่ยน
function onEdit() { bump_(); }

// จุดเดียวที่หน้าเว็บเรียกได้ ต้องมีรหัสทุกครั้ง
function api(pass, action, json) {
  try {
    var me = auth_(pass);
    if (!me) { Utilities.sleep(1000); return JSON.stringify({ err: 'pass' }); }
    var d = JSON.parse(json || '{}');
    if (action === 'load') return JSON.stringify(load_(me, d.ver));
    // ผู้ตรวจทำได้อย่างเดียวคือบันทึก/แก้รายการของตัวเอง
    if (!me.admin && action !== 'setCheck') return JSON.stringify({ err: 'deny' });
    var fn = { setCheck: setCheck_, delCheck: delCheck_, setPlan: setPlan_, delPlan: delPlan_, setWho: setWho_ }[action];
    if (!fn) return JSON.stringify({ err: 'bad' });
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return JSON.stringify({ err: 'busy' });
    try { fn(d, me); bump_(); SpreadsheetApp.flush(); return JSON.stringify(load_(me)); } finally { lock.releaseLock(); }
  } catch (err) {
    return JSON.stringify({ err: err && (err.message === 'bad' || err.message === 'deny' || err.message === 'late') ? err.message : 'fail' });
  }
}

var T_ = { checks: 'ผลตรวจ', plans: 'แผน PO', who: 'ผู้ตรวจ', cfg: 'ตั้งค่า' };
var HEAD_ = ['รหัสรายการ', 'วันที่ตรวจ', 'ผู้ตรวจ', 'PO', 'BLOCK', 'สินค้าครบ', 'สะดวกหยิบใช้', 'ปัญหาที่พบ', 'แก้แล้วเมื่อ', 'บันทึกเมื่อ', 'แก้ไขล่าสุด'];
var WHO_ = ['ผู้ตรวจ 1','ผู้ตรวจ 2'];

function ss_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')); }
function rand_(n) { var a = 'abcdefghjkmnpqrstuvwxyz23456789', s = '', h = ''; while (s.length < n) { h = Utilities.getUuid().replace(/-/g, ''); for (var i = 0; i + 1 < h.length && s.length < n; i += 2) { var v = parseInt(h.substr(i, 2), 16); if (v < 248) s += a.charAt(v % 31); } } return s; }
function rows_(name, cols) { var sh = ss_().getSheetByName(name), n = sh ? sh.getLastRow() : 0; return n < 2 ? [] : sh.getRange(2, 1, n - 1, cols).getDisplayValues().map(function (r) { return r.map(function (v) { return v.trim(); }); }); }
function conf_() { var o = {}; rows_(T_.cfg, 2).forEach(function (r) { o[r[0]] = r[1]; }); return o; }
function auth_(pass) {
  var p = String(pass || '').trim().toLowerCase(), a = (conf_()['รหัสแอดมิน'] || '').toLowerCase(); if (p.length < 4) return null;
  if (a && p === a) return { admin: true, name: '' };
  var hit = rows_(T_.who, 2).filter(function (r) { return r[0] && r[1].toLowerCase() === p; });
  return hit.length === 1 ? { admin: false, name: hit[0][0] } : null;
}
function label_(sh, col, t) { if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns()); sh.getRange(1, col, sh.getMaxRows(), 1).setNumberFormat('@'); sh.getRange(1, col).setValue(t).setFontWeight('bold').setBackground('#1746b0').setFontColor('#ffffff'); }
function fillCodes_(sh) {
  label_(sh, 2, 'รหัสส่วนตัว');
  rows_(T_.who, 2).forEach(function (r, i) { if (r[0] && !r[1]) sh.getRange(i + 2, 2).setValue(rand_(6)); });
}
function bump_() { PropertiesService.getScriptProperties().setProperty('VER', String(Date.now())); }
// เติมช่องว่างหน้าข้อความที่ขึ้นต้นด้วย = + @ ' เพื่อไม่ให้กลายเป็นสูตร
function safe_(v) { v = v === null || v === undefined ? '' : String(v); return /^[=+@'\-]/.test(v) ? ' ' + v : v; }
function put_(sh, a) {
  if (!a.length) return;
  var at = sh.getLastRow() + 1, need = at + a.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 200);
  sh.getRange(at, 1, a.length, a[0].length).setNumberFormat('@').setValues(a.map(function (r) { return r.map(safe_); }));
}
function drop_(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return;
  var v = sh.getRange(2, 1, n - 1, 1).getDisplayValues(), i = v.length - 1;
  while (i >= 0) {
    if (v[i][0].trim() !== id) { i--; continue; }
    var end = i; while (i > 0 && v[i - 1][0].trim() === id) i--;
    if (end - i + 1 >= sh.getMaxRows() - 1) sh.insertRowAfter(sh.getMaxRows());
    sh.deleteRows(i + 2, end - i + 1); i--;
  }
}
function when_(ms) { return ms ? Utilities.formatDate(new Date(Number(ms)), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') : ''; }
function ms_(s) { var m = /^(\d{4}-\d\d-\d\d)(?:[ T](\d\d:\d\d)(:\d\d)?)?$/.exec(s); return m ? new Date(m[1] + 'T' + (m[2] || '00:00') + (m[3] || ':00') + '+07:00').getTime() : 0; }
function bad_(x) { if (x) throw new Error('bad'); }
function txt_(v, max) { v = String(v === undefined || v === null ? '' : v).trim(); bad_(v.length > max); return v; }
function date_(v) { v = String(v); bad_(!/^\d{4}-\d\d-\d\d$/.test(v)); return v; }

function load_(me, ver) {
  var ss = ss_(), n = [T_.checks, T_.plans, T_.who].map(function (t) { var s = ss.getSheetByName(t); return s ? s.getLastRow() : 0; });
  var now = (PropertiesService.getScriptProperties().getProperty('VER') || '0') + ':' + n.join('.');
  if (ver && ver === now) return { same: true };
  var ws = rows_(T_.who, 2).filter(function (r) { return r[0]; }), cf = conf_(), codes = {};
  if (me.admin) ws.forEach(function (r) { codes[r[0]] = r[1]; });
  var yn = { 'ผ่าน': 'y', 'ไม่ผ่าน': 'n' }, map = {}, list = [], pm = {}, plans = [];
  rows_(T_.checks, 11).forEach(function (r) {
    if (!r[0]) return;
    var c = map[r[0]];
    if (!c) { c = map[r[0]] = { id: r[0], date: r[1], who: r[2], po: r[3], results: [], note: r[7], fixed: ms_(r[8]) || null, at: ms_(r[9]), edited: ms_(r[10].slice(0, 19)) || null }; list.push(c); }
    c.results.push({ b: r[4], full: yn[r[5]] || '', reach: yn[r[6]] || '' });
  });
  rows_(T_.plans, 3).forEach(function (r) {
    if (!/^\d{4}-\d\d-\d\d$/.test(r[0]) || !r[1]) return;
    if (!pm[r[0]]) { pm[r[0]] = { id: r[0], pos: [] }; plans.push(pm[r[0]]); }
    pm[r[0]].pos.push({ n: r[1], b: r[2].split(',').map(function (b) { return b.trim().replace(/^\d/, 'B $&'); }).filter(String) });
  });
  list.sort(function (a, b) { return b.at - a.at; });
  return { ver: now, me: me, checks: list.slice(0, 1500), plans: plans, who: me.admin ? ws.map(function (r) { return r[0]; }) : [me.name], codes: me.admin ? codes : undefined, url: me.admin && /^https/.test(cf['ลิงก์แอป']) ? cf['ลิงก์แอป'] : undefined };
}
function sig_(po, rs, note) { return JSON.stringify([po, rs.filter(function (r) { return r[1] === 'ไม่ผ่าน' || r[2] === 'ไม่ผ่าน'; }), note]); }
function setCheck_(d, me) {
  var id = String(d.id), w = { y: 'ผ่าน', n: 'ไม่ผ่าน' }; bad_(!/^[\w-]{4,40}$/.test(id) || !Array.isArray(d.results) || !d.results.length || d.results.length > 99);
  var old = rows_(T_.checks, 11).filter(function (r) { return r[0] === id; });
  if (!me.admin) { if (old.length && old[0][2] !== me.name) throw new Error('deny'); if (old.length && old[0][9].slice(0, 10) !== when_(Date.now()).slice(0, 10)) throw new Error('late'); d.who = me.name; }
  var date = date_(d.date), who = txt_(d.who, 80), po = txt_(d.po, 40), note = txt_(d.note, 2000); bad_(!who || !po);
  var rs = d.results.map(function (r) { return [txt_(r.b, 40), w[r.full] || '', w[r.reach] || '']; });
  // เวลาบันทึกและสถานะ "แก้แล้ว" ของผู้ตรวจ ยึดตามชีต ไม่เชื่อค่าจากหน้าเว็บ
  var at = me.admin ? when_(d.at || Date.now()) : old.length ? old[0][9] : when_(Date.now()), fixed = me.admin ? when_(d.fixed) : '', ed = old.length ? old[0][10] : '';
  if (old.length) {
    var same = sig_(po, rs, note) === sig_(old[0][3], old.map(function (r) { return [r[4], r[5], r[6]]; }), old[0][7]);
    if (!me.admin && same) fixed = old[0][8];
    if (JSON.stringify([date, who, po, note, rs]) !== JSON.stringify([old[0][1], old[0][2], old[0][3], old[0][7], old.map(function (r) { return [r[4], r[5], r[6]]; })])) ed = when_(Date.now()) + ' โดย ' + (me.admin ? 'แอดมิน' : me.name);
  }
  var a = rs.map(function (r) { return [id, date, who, po, r[0], r[1], r[2], note, fixed, at, ed]; });
  var sh = ss_().getSheetByName(T_.checks); drop_(sh, id); put_(sh, a);
}
function delCheck_(d) { bad_(!d.id); drop_(ss_().getSheetByName(T_.checks), String(d.id)); }
function setPlan_(d) {
  var id = date_(d.id); bad_(!Array.isArray(d.pos) || !d.pos.length || d.pos.length > 200);
  var a = d.pos.map(function (p) { var n = txt_(p.n, 40), b = txt_((p.b || []).join(', '), 1000); bad_(!n || !b); return [id, n, b]; });
  var sh = ss_().getSheetByName(T_.plans); drop_(sh, id); put_(sh, a);
}
function delPlan_(d) { drop_(ss_().getSheetByName(T_.plans), date_(d.id)); }
function setWho_(d) {
  bad_(!Array.isArray(d.who) || !d.who.length || d.who.length > 300);
  var had = {}; rows_(T_.who, 2).forEach(function (r) { had[r[0]] = r[1]; });
  var a = d.who.map(function (n) { n = txt_(n, 80); return [n, had[n] || rand_(6)]; }), sh = ss_().getSheetByName(T_.who), n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, 2).clearContent();
  put_(sh, a);
}
function links_() {
  var url = ScriptApp.getService().getUrl(); if (!url || !/\/exec$/.test(url)) return;
  var c = conf_(), want = { 'ลิงก์แอป': url, 'ลิงก์สำหรับ Excel': url + '?excel=' + c['รหัสลิงก์ Excel'] }, sh = ss_().getSheetByName(T_.cfg);
  rows_(T_.cfg, 2).forEach(function (r, i) { if (want[r[0]] && want[r[0]] !== r[1]) sh.getRange(i + 2, 2).setValue(want[r[0]]); });
}

// ---- หน้าจอแอป (ไม่ต้องแก้ส่วนนี้) ----
var HTML_ = [
"<!DOCTYPE html>",
"<html lang=\"th\"><head><meta charset=\"utf-8\">",
"<title>ตรวจความพร้อมสินค้า</title>",
"<link rel=\"stylesheet\" href=\"https://fonts.googleapis.com/css2?family=Anuphan:wght@400;600&family=Prompt:wght@500;600&display=swap\">",
"<style>",
"/* บล็อกสี: ม่วงไลแลค เหลืองเนย ชมพูสด หมึกเข้ม */",
":root{color-scheme:light dark;--bg:light-dark(#f5f1ff,#15112b);--ink:light-dark(#1c1638,#f4f0ff);--soft:light-dark(#625a80,#b5abd6);--line:light-dark(#d9cff5,#3d3465);--panel:light-dark(#fff,#221b42);--lilac:light-dark(#c8b6ff,#4a3a8c);--dark:light-dark(#1c1638,#0c091c);--cta:light-dark(#1c1638,#ffd95a);--ctaink:light-dark(#fff,#1c1638);--link:light-dark(#5233c4,#cdbdff);--butter:#ffd95a;--pink:#d9185a;--badtx:light-dark(#c01250,#ff8fb3)}",
":root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}",
"*{box-sizing:border-box;min-width:0}",
"body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 Anuphan,\"Noto Sans Thai\",sans-serif;overflow-x:clip}",
"h1,h2,h3{font-family:Prompt,\"Noto Sans Thai\",sans-serif;font-weight:600;line-height:1.3;margin:0}",
"html{scroll-padding-bottom:190px}h2{font-size:26px}p{margin:0}",
".in{max-width:1160px;margin:auto;padding-inline:max(16px,3vw)}",
"button,input,select,textarea{font:inherit;color:inherit}button{cursor:pointer}",
"input:not([type=radio]),select,textarea{width:100%;min-height:50px;padding:10px 16px;background:var(--panel);border:1.5px solid var(--line);border-radius:16px}",
"input[type=checkbox]{accent-color:var(--link)}",
".btn{min-height:48px;padding:8px 22px;border:1.5px solid var(--line);border-radius:99px;background:var(--panel);font-weight:600}",
".btn.main{background:var(--cta);border-color:var(--cta);color:var(--ctaink)}.btn.del{color:var(--badtx)}",
".btn:disabled{opacity:.5;cursor:default}",
":focus-visible{outline:3px solid var(--pink);outline-offset:2px}",
"[hidden]{display:none!important}.soft{color:var(--soft)}.row{display:flex;flex-wrap:wrap;gap:10px;align-items:center}",
"@media (prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}",
"</style></head><body>",
"",
"<style>",
"header{background:var(--lilac);padding-bottom:96px;margin-bottom:-96px}",
"header .in{display:flex;flex-wrap:wrap;align-items:center;gap:6px 20px;padding-block:18px}",
"h1{font-size:22px;margin-right:auto}",
"#meline{order:3}#meline button{min-height:44px;margin-left:6px;border:0;background:none;text-decoration:underline;text-underline-offset:3px}",
"nav{display:flex;gap:4px;padding:6px;border-radius:99px;background:var(--dark);color:#fff}",
"nav button{position:relative;display:flex;align-items:center;justify-content:center;gap:8px;min-height:46px;padding:4px 16px;border:0;border-radius:99px;background:none;color:#fff;font-weight:600;font-size:15px;white-space:nowrap}",
"nav svg{width:21px;height:21px;fill:none;stroke:currentColor;stroke-width:2;stroke-linecap:round;stroke-linejoin:round;flex:none}",
"nav button[aria-current=page]{background:var(--butter);color:#1c1638}",
"nav b{min-width:20px;padding:0 5px;border-radius:10px;background:var(--pink);color:#fff;font-size:13px;line-height:20px;text-align:center}",
"#msg{position:relative;background:var(--panel)}#msg .in{padding-block:10px}",
"main{position:relative;padding-block:14px 72px}",
"@media(max-width:760px){nav{position:fixed;z-index:8;left:12px;right:12px;bottom:max(12px,env(safe-area-inset-bottom));border-radius:28px;box-shadow:0 10px 30px #1c163855}",
"nav button{flex:1 1 0;flex-direction:column;gap:1px;min-height:54px;padding:4px 0;border-radius:22px;font-size:13px}nav b{position:absolute;top:2px;left:calc(50% + 6px)}main{padding-bottom:124px}}",
"</style>",
"<header><div class=\"in\"><h1>ตรวจความพร้อมสินค้า</h1><p id=\"meline\" hidden><span id=\"mename\"></span> <button id=\"out\">ออกจากระบบ</button></p>",
"<nav aria-label=\"เมนูหลัก\">",
"<button data-go=\"home\" aria-current=\"page\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M4 4h7v7H4zM13 4h7v7h-7zM4 13h7v7H4zM13 13h7v7h-7z\"/></svg><span>ภาพรวม</span></button><button data-go=\"form\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M12 5v14M5 12h14\"/></svg><span>บันทึก</span></button><button data-go=\"fix\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M12 4 3 20h18zM12 10v4M12 17v.01\"/></svg><span>ต้องแก้</span><b id=\"nfix\" hidden></b></button><button data-go=\"log\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M8 6h12M8 12h12M8 18h12M4 6v.01M4 12v.01M4 18v.01\"/></svg><span>ประวัติ</span></button><button data-go=\"set\"><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"M5 6h14v14H5zM5 10h14M9 3v4M15 3v4\"/></svg><span>แผน PO</span></button>",
"</nav></div></header>",
"<div id=\"msg\" role=\"status\"><p class=\"in\">กำลังโหลดข้อมูล…</p></div>",
"<main class=\"in\">",
"",
"<style>",
".hero{display:grid;grid-template-columns:auto minmax(0,1fr);gap:8px 28px;align-items:center;padding:26px;border-radius:32px;background:var(--dark);color:#fff;margin-bottom:18px}",
"#ring{--p:0;display:grid;place-items:center;width:clamp(112px,24vw,168px);aspect-ratio:1;border-radius:50%;background:radial-gradient(closest-side,var(--dark) 76%,#0000 77%),conic-gradient(var(--butter) calc(var(--p)*1%),#ffffff2b 0)}",
"#ring b{font:600 clamp(32px,7vw,50px)/1 Prompt,sans-serif}#ring small{font-size:.5em;font-weight:500;color:#d9cff5}",
".hero h2{font-size:clamp(23px,4.6vw,38px)}",
".figs{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}.figs span{padding:6px 14px;border-radius:99px;background:#ffffff1f}.figs b{font-family:Prompt,sans-serif;font-weight:600}.figs .r{background:var(--pink)}",
".day{display:grid;grid-template-columns:50px minmax(0,190px) 50px auto;gap:8px;margin-bottom:18px;justify-content:end}.day .btn{padding:0 14px}",
"#racks{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:14px}",
".rack{display:flex;flex-direction:column;gap:12px;text-align:left;padding:18px;border:0;border-radius:26px;background:var(--panel);transition:transform .15s}",
".rack:hover{transform:translateY(-3px)}",
".rack .hd{display:flex;justify-content:space-between;align-items:baseline;gap:4px 8px;flex-wrap:wrap}.rack strong{font:600 25px/1.1 Prompt,sans-serif}.rack em{font-style:normal;font-weight:600;font-size:14px}",
".rack .by{margin-top:auto;font-size:14px}",
".rack.ok{background:var(--butter);color:#1c1638}.rack.no{background:var(--pink);color:#fff}.rack.part{background:#b7a2fa;color:#1c1638}",
".bay{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:6px}",
".bx{display:flex;flex-direction:column;padding:7px 8px;border-radius:14px;border:1.5px dashed var(--line);font-size:13px;line-height:1.35}",
".bx b{white-space:nowrap}.rack:not(.wait) .bx{border-color:#1c163866}.rack.no .bx{border-color:#ffffff99}",
".rack .bx.ok{border-style:solid;border-color:#0000;background:#1c163817}.rack.no .bx.ok{background:#ffffff2e}.rack .bx.no{border-style:solid;border-color:#fff;background:#fff;color:#b00f48}",
".rack.wait .bx{color:var(--soft)}",
"@media(max-width:560px){.hero{padding:20px;gap:8px 18px;border-radius:28px}#racks{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.rack{padding:14px 12px;border-radius:22px;gap:10px}.bay{grid-template-columns:1fr 1fr}.bx{padding:6px 7px}.day{grid-template-columns:48px minmax(0,1fr) 48px auto}}",
".week{margin-top:18px;padding:24px;border-radius:32px;background:var(--panel)}.week h2{font-size:22px}",
".week ol{list-style:none;display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:6px;margin:18px 0 0;padding:0}",
".week button{display:flex;flex-direction:column;align-items:center;gap:6px;width:100%;padding:4px 0;border:0;background:none;font-size:13px;text-align:center}",
".week i{display:flex;align-items:flex-end;width:min(100%,60px);height:120px;border-radius:16px;background:var(--bg);overflow:hidden}.week i span{width:100%;border-radius:16px;background:var(--lilac)}.week li:last-child i span{background:var(--butter)}",
".week button>span:last-child{font-weight:600}",
"</style>",
"<section id=\"v-home\">",
"<div class=\"hero\"><div id=\"ring\"><b id=\"ringn\"></b></div><div><h2 id=\"dayname\"></h2><div class=\"figs\" id=\"figs\"></div></div></div>",
"<div class=\"day\"><button class=\"btn\" id=\"prev\" aria-label=\"วันก่อนหน้า\">‹</button><input type=\"date\" id=\"day\" aria-label=\"เลือกวันที่\"><button class=\"btn\" id=\"next\" aria-label=\"วันถัดไป\">›</button><button class=\"btn\" id=\"now\">วันนี้</button></div>",
"<div id=\"racks\"></div>",
"<div class=\"week\"><h2>ความเคลื่อนไหว 7 วัน</h2><ol id=\"week\"></ol></div>",
"</section>",
"",
"<style>",
"#v-form,#v-fix,#v-log,#v-set>*{padding:clamp(18px,3vw,32px);border-radius:32px;background:var(--panel)}",
"#v-form input:not([type=radio]),#v-form select,#v-form textarea,#v-log select,#v-set input,#v-set textarea{background:var(--bg)}",
"#v-form{max-width:880px;margin:auto}.two{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,220px),1fr));gap:14px;margin:18px 0}",
"label.fl,.fl{display:block;font-weight:600}.fl>input,.fl>select,.fl>textarea{margin-top:6px;font-weight:400}",
"fieldset{border:0;padding:0;margin:0}legend{padding:0;font-weight:600}",
".pos{display:grid;grid-template-columns:repeat(auto-fill,minmax(72px,1fr));gap:8px;margin-top:8px}",
".pos label,.seg label{position:relative;display:grid;place-items:center;min-height:50px;border-radius:16px;font-weight:600;cursor:pointer;background:var(--bg)}",
".pos input,.seg input{position:absolute;inset:0;opacity:0;margin:0;cursor:pointer;width:100%;height:100%}",
".pos label:has(:checked){background:var(--cta);color:var(--ctaink)}",
".pos label:has(:focus-visible),.seg label:has(:focus-visible){outline:3px solid var(--pink);outline-offset:2px}",
"#blocks{display:grid;gap:10px;margin:24px 0}",
".blk{display:grid;grid-template-columns:118px repeat(2,minmax(0,1fr));gap:10px 18px;align-items:center;padding:16px;border-radius:24px;border:1.5px solid var(--line)}",
".blk h3{font-size:22px}.clr{display:inline-block;min-height:44px;padding:0 6px;border:0;background:none;color:var(--link);font:400 15px Anuphan,sans-serif;text-decoration:underline;text-underline-offset:3px}.blk legend{font-size:15px;margin-bottom:6px}",
".seg{display:grid;grid-template-columns:1fr 1fr;gap:4px;padding:4px;border-radius:18px;background:var(--bg)}.seg label{min-height:44px;border-radius:14px}",
".seg label:has([value=y]:checked){background:var(--butter);color:#1c1638}.seg label:has([value=n]:checked){background:var(--pink);color:#fff}",
"#dup{background:var(--lilac);padding:12px 18px;margin-top:14px;border-radius:18px}",
".savebar{position:sticky;bottom:0;z-index:2;background:var(--panel);padding:14px 0 10px;margin-top:14px}.savebar .main{flex:1 1 160px;min-height:54px}",
"@media(max-width:760px){.savebar{bottom:84px}.savebar::after{content:\"\";position:absolute;inset:100% 0 auto;height:90px;background:inherit;pointer-events:none}#v-form,#v-set>form{overflow:clip}}",
"@media(max-width:600px){.blk{grid-template-columns:1fr 1fr;gap:6px 10px;padding:12px}.blk h3{grid-column:1/-1}.seg label{font-size:15px}}",
"</style>",
"<section id=\"v-form\" hidden><form id=\"f\" novalidate>",
"<h2 id=\"ftitle\">บันทึกผลการตรวจ</h2>",
"<div class=\"two\"><label class=\"fl\">วันที่ตรวจ<input type=\"date\" id=\"fdate\" required></label>",
"<label class=\"fl\" id=\"fwhol\">ผู้ตรวจ<select id=\"fwho\"></select></label>",
"<label class=\"fl\" id=\"fowrap\" hidden>ชื่อผู้ตรวจ<input id=\"fother\" maxlength=\"80\" autocomplete=\"off\"></label></div>",
"<fieldset><legend>เลือก PO</legend><div class=\"pos\" id=\"fpos\"></div></fieldset>",
"<p id=\"dup\" hidden></p>",
"<div id=\"blocks\"></div>",
"<label class=\"fl\">แจ้งปัญหาที่พบ (ถ้าไม่มี ไม่ต้องใส่)<textarea id=\"fnote\" rows=\"3\" maxlength=\"2000\"></textarea></label>",
"<div class=\"savebar\"><p id=\"ferr\" role=\"alert\" style=\"color:var(--badtx);font-weight:600\"></p><div class=\"row\"><button class=\"btn main\" id=\"fsave\">บันทึก</button><button type=\"button\" class=\"btn\" id=\"fclear\">ล้างแบบฟอร์ม</button></div></div>",
"</form></section>",
"",
"<style>",
".list{list-style:none;display:grid;gap:10px;margin:18px 0 0;padding:0}.list>li{display:flex;flex-wrap:wrap;gap:10px 20px;justify-content:space-between;align-items:center;padding:16px 18px;border-radius:22px;background:var(--bg)}",
".list>li>div:first-child{flex:1 1 260px}.list strong{font:600 20px/1.3 Prompt,sans-serif}.list .f{color:var(--badtx);font-weight:600}.list p{overflow-wrap:anywhere;white-space:pre-line}",
".empty{background:var(--lilac);padding:34px 24px;margin-top:18px;border-radius:24px;font-weight:600}",
"</style>",
"<section id=\"v-fix\" hidden><div class=\"row\" style=\"justify-content:space-between\"><h2>จุดที่ต้องแก้ไข</h2><label class=\"row\"><input type=\"checkbox\" id=\"showdone\" style=\"width:22px;min-height:22px\"> แสดงที่แก้แล้ว</label></div><div id=\"fixes\"></div></section>",
"",
"<section id=\"v-log\" hidden><div class=\"row\" style=\"justify-content:space-between\"><h2 id=\"logh\">ประวัติการตรวจ</h2><button class=\"btn\" id=\"csv\" hidden>ดาวน์โหลด Excel</button></div>",
"<div class=\"two\"><label class=\"fl\">PO<select id=\"lpo\"></select></label><label class=\"fl\" id=\"lwhol\">ผู้ตรวจ<select id=\"lwho\"></select></label><label class=\"fl\">ผลตรวจ<select id=\"lres\"><option value=\"\">ทั้งหมด</option><option value=\"no\">มีจุดไม่ผ่าน</option><option value=\"ok\">ผ่านทั้งหมด</option><option value=\"part\">ตรวจไม่ครบข้อ</option></select></label></div>",
"<div id=\"logs\"></div><button class=\"btn\" id=\"more\" hidden>แสดงเพิ่ม</button></section>",
"",
"<style>",
"#v-set>*{max-width:880px;margin:0 auto 16px!important}.wk{display:grid;grid-template-columns:50px minmax(0,1fr) 50px;gap:8px;align-items:center;margin:16px auto 10px;max-width:480px;text-align:center}.wk .btn{padding:0}.wk strong{font:600 20px/1.3 Prompt,sans-serif;display:block}",
"#pstat{background:var(--lilac);padding:12px 18px;border-radius:18px;margin:14px 0}",
".sp{padding:14px;margin-bottom:10px;border:1.5px solid var(--line);border-radius:24px;display:grid;grid-template-columns:84px minmax(0,1fr) auto;gap:8px}.sp .btn{padding:0 16px}",
".nums{grid-column:1/-1;display:grid;grid-template-columns:repeat(auto-fill,minmax(44px,1fr));gap:6px}",
".nums button{min-height:44px;padding:0;border:0;border-radius:14px;background:var(--bg);font-weight:600}.nums button[aria-pressed=true]{background:var(--butter);color:#1c1638}",
"</style>",
"<section id=\"v-set\" hidden><form id=\"s\"><h2>แผน PO รายสัปดาห์</h2>",
"<div class=\"wk\"><button type=\"button\" class=\"btn\" id=\"wprev\" aria-label=\"สัปดาห์ก่อนหน้า\">‹</button><div><strong id=\"wname\"></strong><span class=\"soft\" id=\"wrange\"></span></div><button type=\"button\" class=\"btn\" id=\"wnext\" aria-label=\"สัปดาห์ถัดไป\">›</button></div>",
"<p id=\"pstat\" role=\"status\"></p>",
"<p class=\"soft\">แตะหมายเลข BLOCK ที่จะโฟกัส หรือพิมพ์เอง เช่น 1, 5, 9-10</p>",
"<div id=\"spos\" style=\"margin:12px 0\"></div>",
"<button type=\"button\" class=\"btn\" id=\"sadd\">เพิ่ม PO</button>",
"<div class=\"savebar\"><div class=\"row\"><button class=\"btn main\" id=\"psave\">บันทึกแผน</button><button type=\"button\" class=\"btn\" id=\"pundo\">ยกเลิกการแก้ไข</button><button type=\"button\" class=\"btn del\" id=\"pdel\">ลบแผนสัปดาห์นี้</button></div></div></form>",
"<form id=\"sw\" style=\"margin-top:44px\"><h2>รายชื่อผู้ตรวจ</h2><label class=\"fl\" style=\"margin:10px 0\">บรรทัดละ 1 ชื่อ<textarea id=\"swho\" rows=\"9\"></textarea></label><button class=\"btn main\">บันทึกรายชื่อ</button></form><div id=\"codes\" hidden style=\"max-width:820px;margin-top:44px\"><h2>รหัสของผู้ตรวจแต่ละคน</h2><p class=\"soft\" style=\"margin-top:6px\">ส่งให้เจ้าตัวเท่านั้น คนที่ใช้รหัสนี้จะบันทึกและแก้รายการในชื่อนี้ได้</p><ul class=\"list\" id=\"codel\"></ul></div></section>",
"</main>",
"",
"<style>",
"dialog{width:min(540px,calc(100vw - 24px));max-height:88vh;padding:26px;border:0;border-radius:32px;background:var(--panel);color:var(--ink);overflow:auto}dialog::backdrop{background:#0c091cb3}",
"dialog table{width:100%;border-collapse:collapse;margin:16px 0}th,td{text-align:left;padding:10px 4px;border-top:1px solid var(--line)}td.n{color:var(--badtx);font-weight:600}",
"#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);display:flex;gap:14px;align-items:center;width:max-content;max-width:calc(100vw - 24px);padding:12px 22px;border-radius:24px;background:#1c1638;color:#fff;border:1px solid #ffffff40;z-index:9}#toast button{border:0;background:none;color:var(--butter);font-weight:600;min-height:44px}",
"@media(max-width:760px){#toast{bottom:96px}}",
"</style>",
"<dialog id=\"dlg\" aria-labelledby=\"dt\"></dialog>",
"<div id=\"toast\" role=\"status\" hidden></div>",
"",
"<style>",
"#lock{position:fixed;inset:0;z-index:20;display:grid;place-items:center;padding:16px;background:var(--lilac);overflow:auto}",
"#lock form{width:min(400px,100%);padding:0 28px 28px;background:var(--panel);border-radius:32px}#lock svg{display:block;width:200px;margin:-34px auto 18px}#lock h2{text-align:center}#lock .btn{width:100%;min-height:54px;margin-top:14px}#lock input{background:var(--bg)}",
"</style>",
"<div id=\"lock\"><form id=\"lf\"><svg viewBox=\"0 0 200 130\" aria-hidden=\"true\"><rect x=\"22\" y=\"66\" width=\"74\" height=\"60\" rx=\"14\" fill=\"#ffd95a\"/><rect x=\"102\" y=\"66\" width=\"74\" height=\"60\" rx=\"14\" fill=\"#d9185a\"/><rect x=\"62\" y=\"4\" width=\"74\" height=\"60\" rx=\"14\" fill=\"#1c1638\"/><path d=\"M85 34l10 10 18-20\" fill=\"none\" stroke=\"#ffd95a\" stroke-width=\"7\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/><path d=\"M46 97l9 9 17-19\" fill=\"none\" stroke=\"#1c1638\" stroke-width=\"7\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/><path d=\"M130 88l18 18M148 88l-18 18\" stroke=\"#fff\" stroke-width=\"7\" stroke-linecap=\"round\"/></svg><h2>ตรวจความพร้อมสินค้า</h2><label class=\"fl\" style=\"margin-top:16px\">รหัสของคุณ<input id=\"lp\" autocapitalize=\"none\" type=\"password\" autocomplete=\"current-password\" required></label><p id=\"le\" role=\"alert\" style=\"color:var(--badtx);font-weight:600;margin-top:8px\"></p><button class=\"btn main\" id=\"lb\">เข้าใช้งาน</button></form></div>",
"<script>{",
"const $=i=>document.getElementById(i),K='ckpass';let pass='',ver='',S=null,go=null,subs=[],fails=0,busy=0;",
"const mem=v=>{try{if(v===undefined)return localStorage.getItem(K)||'';v?localStorage.setItem(K,v):localStorage.removeItem(K)}catch{return ''}};",
"const rpc=(a,d)=>window.API_URL?fetch(window.API_URL,{method:'POST',body:JSON.stringify({pass,action:a,json:JSON.stringify(d||{})})}).then(r=>r.json()).then(r=>r.err?Promise.reject(r):r,()=>Promise.reject({err:'net'})):new Promise((ok,no)=>google.script.run.withSuccessHandler(t=>{const r=JSON.parse(t);r.err?no(r):ok(r)}).withFailureHandler(()=>no({err:'net'})).api(pass,a,JSON.stringify(d||{})));",
"const take=r=>{if(r.same)return;ver=r.ver;S={};window.ckMe=r.me;for(const c of r.checks)S['checks/'+c.id]=c;for(const p of r.plans)S['plans/'+p.id]={...p,at:p.id};S['config/main']=r.who.length?{who:r.who,codes:r.codes,url:window.API_URL?location.origin+location.pathname:r.url}:undefined;subs.forEach(f=>f())};",
"const lock=t=>{mem('');pass='';ver='';$('lock').hidden=false;$('le').textContent=t||'';$('lp').value='';$('lp').focus()};",
"window.ckOut=()=>lock();",
"const call=async(a,d)=>{busy++;try{take(await rpc(a,d))}catch(e){if(e.err==='pass')lock('รหัสถูกเปลี่ยนแล้ว ใส่รหัสใหม่');throw{code:e.err==='deny'||e.err==='late'?e.err:e.err==='bad'?'invalid_argument':e.err==='busy'?'resource_exhausted':'unavailable'}}finally{busy--}};",
"const snap=p=>({id:p.split('/').pop(),exists:!!S[p],data:()=>S[p],metadata:{fromCache:false}});",
"const on=f=>{subs.push(f);setTimeout(f)};",
"const doc=p=>{const[c,id]=p.split('/');return{onSnapshot:f=>on(()=>f(snap(p))),",
" set:d=>c==='config'?call('setWho',{who:d.who}):call(c==='plans'?'setPlan':'setCheck',{...d,id}),",
" update:d=>call('setCheck',{...S[p],...d,id}),delete:()=>call(c==='plans'?'delPlan':'delCheck',{id})}};",
"const col=c=>{const q={orderBy:()=>q,limit:()=>q,onSnapshot:f=>on(()=>f({docs:Object.keys(S).filter(k=>S[k]&&k.startsWith(c+'/')).map(snap),metadata:{fromCache:false}}))};return q};",
"const ready=new Promise(r=>go=r);",
"window.claude={use:n=>n==='db'?ready.then(()=>({doc,collection:col})):Promise.resolve(n==='downloads'?{save:async({filename,data})=>{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));a.download=filename;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),60000)}}:null)};",
"async function enter(p,auto){pass=p;$('lb').disabled=true;$('lb').textContent='กำลังเข้า…';try{take(await rpc('load',{}));mem(p);$('lock').hidden=true;go()}catch(e){pass=e.err==='pass'?'':p;if(e.err==='pass')lock(auto?'ใส่รหัสอีกครั้ง':'รหัสไม่ถูกต้อง');else $('le').textContent='เชื่อมต่อไม่ได้ ตรวจอินเทอร์เน็ตแล้วลองใหม่'}$('lb').disabled=false;$('lb').textContent='เข้าใช้งาน'}",
"$('lf').addEventListener('submit',e=>{e.preventDefault();const p=$('lp').value.trim();if(p)enter(p)});",
"const poll=async()=>{if(!S||!pass||busy||document.hidden)return;const b=$('msg');try{const r=await rpc('load',{ver});if(!busy)take(r);if(fails>1)b.hidden=true;fails=0}catch(e){if(e.err==='pass')lock('รหัสถูกเปลี่ยนแล้ว ใส่รหัสใหม่');else if(++fails>1){b.hidden=false;b.firstElementChild.textContent='อัปเดตข้อมูลล่าสุดไม่ได้ ตรวจอินเทอร์เน็ต'}}};",
"setInterval(poll,60000);document.addEventListener('visibilitychange',poll);window.__poll=poll;",
"const m=mem();if(m){$('lp').value=m;enter(m,true)}else $('lp').focus();",
"}</script>",
"",
"<script>{",
"const $=i=>document.getElementById(i),esc=s=>String(s??'').replace(/[&<>\"']/g,c=>'&#'+c.charCodeAt()+';');",
"const A=['B 3-4','B 9-10','B 15-16','B 20'],B=['B 1-2','B 7-8','B 13-14','B 19'],C=['B 5-6','B 11-12','B 17-18','B 21'];",
"const DEF={who:['ผู้ตรวจ 1','ผู้ตรวจ 2'],",
"pos:[A,B,C,A,B,C,A,B,C,['B 2','B 8','B 14','B 20'],['B 4','B 10','B 16','B 22'],['B 6'],['B 6','B 12']].map((b,i)=>({n:'PO'+(i+1),b}))};",
"const iso=d=>d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');",
"const today=()=>iso(new Date()),dt=s=>{const[y,m,d]=String(s).split('-').map(Number);return new Date(y,m-1,d)};",
"const add=(s,n)=>{const d=dt(s);d.setDate(d.getDate()+n);return iso(d)};",
"const th=(s,o)=>dt(s).toLocaleDateString('th-TH',o||{weekday:'long',day:'numeric',month:'long',year:'numeric'});",
"const sh=s=>th(s,{day:'numeric',month:'short',year:'2-digit'}),tm=t=>new Date(t).toLocaleTimeString('th-TH',{hour:'2-digit',minute:'2-digit'})+' น.';",
"const ls=(k,v)=>{try{if(v===undefined)return localStorage.getItem(k);localStorage.setItem(k,v)}catch{return null}};",
"const mon=x=>{const d=dt(x);d.setDate(d.getDate()-(d.getDay()+6)%7);return iso(d)};",
"// สิทธิ์: แอดมินทำได้ทุกอย่าง ผู้ตรวจบันทึกและแก้เฉพาะรายการของตัวเอง",
"const me=()=>window.ckMe||{admin:true},mine=c=>me().admin||c.who===me().name,canEdit=c=>me().admin||mine(c)&&iso(new Date(c.at))===today();let was='';",
"function role(){const m=me(),k=m.admin?'*':m.name;for(const v of ['fix','set'])document.querySelector(`nav [data-go=${v}]`).hidden=!m.admin;",
" document.querySelector('nav [data-go=log] span').textContent=m.admin?'ประวัติ':'ของฉัน';$('logh').textContent=m.admin?'ประวัติการตรวจ':'รายการที่ฉันบันทึก';",
" $('lwhol').hidden=$('fwhol').hidden=!m.admin;$('csv').hidden=!m.admin||!dl;$('meline').hidden=!window.ckMe;$('mename').textContent=m.admin?'แอดมิน':m.name;",
" if(k!==was){was=k;dirty=whoDirty=false;week=null;$('dlg').close();for(const i of ['lpo','lwho','lres'])$(i).value='';blank();go('home')}}",
"let plans=[],plansOk=false,week=null,dirty=false,whoDirty=false;",
"// แผนของวันใดๆ = แผนล่าสุดที่เริ่มไม่เกินสัปดาห์นั้น",
"const src=x=>{const w=mon(x);return plans.find(p=>p.id<=w)},plan=x=>src(x)?.pos||cfg.pos;",
"let db=null,dl=null,ready=false,cfg=DEF,cfgOk=false,rows=[],view='home',day=null,edit=null,fday=false,shown=50,busy=false,tt;",
"",
"// ---- ความหมายของผลตรวจ",
"const st=r=>r.full==='n'||r.reach==='n'?'no':r.full==='y'&&r.reach==='y'?'ok':r.full||r.reach?'part':'';",
"const res=c=>Array.isArray(c.results)?c.results:[];",
"const fails=c=>res(c).flatMap(r=>[r.full==='n'&&r.b+' สินค้าไม่ครบ',r.reach==='n'&&r.b+' หยิบใช้ไม่สะดวก'].filter(Boolean));",
"const overall=c=>fails(c).length?'no':res(c).length&&res(c).every(r=>st(r)==='ok')?'ok':'part';",
"const issue=c=>fails(c).length>0||!!c.note;",
"const latest=d=>{const m={};for(const c of rows)if(c.date===d&&(!m[c.po]||c.at>m[c.po].at))m[c.po]=c;return m};",
"const word=c=>({no:'ไม่ผ่าน '+fails(c).length+' จุด',ok:'ผ่านทั้งหมด',part:'ตรวจไม่ครบข้อ'})[overall(c)];",
"",
"// ---- แสดงผล",
"function home(){const d=day||today(),m=latest(d);$('day').value=d;$('dayname').textContent=th(d);",
" const pl=plan(d),cs=pl.map(p=>m[p.n]).filter(Boolean),all=[...pl,...Object.keys(m).filter(n=>!pl.some(p=>p.n===n)).map(n=>({n,b:[],x:1}))],nf=Object.values(m).reduce((a,c)=>a+fails(c).length,0);",
" const left=pl.length-cs.length;$('ring').style.setProperty('--p',pl.length?cs.length/pl.length*100:0);$('ringn').innerHTML=`${cs.length}<small>/${pl.length}</small>`;",
" $('figs').innerHTML=`<span>${left?`รอตรวจ <b>${left}</b> PO`:'ตรวจครบทุก PO แล้ว'}</span><span class=\"${nf?'r':''}\">ไม่ผ่าน <b>${nf}</b> จุด</span>`;",
" const why=r=>({ok:'ผ่าน',part:'ตรวจไม่ครบ','':'รอตรวจ'})[st(r)]??(r.full==='n'&&r.reach==='n'?'ไม่ผ่าน':r.full==='n'?'ของขาด':'หยิบยาก');",
" $('racks').innerHTML=all.map(p=>{const c=m[p.n],rs=c?res(c):[],bs=[...rs,...p.b.filter(b=>(!c||d>=today())&&!rs.some(r=>r.b===b)).map(b=>({b}))],k=!c?'wait':overall(c)==='ok'&&bs.length>rs.length?'part':overall(c);",
" return `<button class=\"rack ${k}\" data-rack=\"${esc(p.n)}\"><span class=\"hd\"><strong>${esc(p.n)}</strong><em>${c?(k==='part'?'ยังตรวจไม่ครบ':word(c)):'รอตรวจ'}</em></span><span class=\"bay\">${bs.map(r=>`<span class=\"bx ${st(r)}\"><b>${esc(r.b)}</b>${why(r)}</span>`).join('')}</span>${c?`<span class=\"by\">${p.x?'นอกแผน · ':''}${esc(c.who.split(' ')[0])} ${tm(c.at)}</span>`:''}</button>`}).join('');",
" $('week').innerHTML=[6,5,4,3,2,1,0].map(i=>{const x=add(d,-i),mm=latest(x),q=plan(x),n=q.filter(p=>mm[p.n]).length;return `<li><button data-day=\"${x}\"><span>${th(x,{weekday:'short',day:'numeric'})}</span><i><span style=\"height:${q.length?n/q.length*100:0}%\"></span></i><span>${n}/${q.length}</span></button></li>`}).join('')}",
"function fix(){const open=rows.filter(c=>issue(c)&&!c.fixed);$('nfix').hidden=!open.length;$('nfix').textContent=open.length;",
" const l=$('showdone').checked?rows.filter(issue):open;",
" $('fixes').innerHTML=l.length?`<ul class=\"list\">${l.slice(0,200).map(c=>`<li><div><strong>${esc(c.po)}</strong> <span class=\"soft\">${sh(c.date)} · ${esc(c.who)}</span>${fails(c).length?`<p class=\"f\">${esc(fails(c).join(', '))}</p>`:''}${c.note?`<p>${esc(c.note)}</p>`:''}${c.fixed?`<p class=\"soft\">แก้แล้ว ${sh(iso(new Date(c.fixed)))} ${tm(c.fixed)}</p>`:''}</div><div class=\"row\"><button class=\"btn\" data-open=\"${esc(c.id)}\">ดูผลตรวจ</button><button class=\"btn ${c.fixed?'':'main'}\" data-fix=\"${esc(c.id)}\">${c.fixed?'เปิดรายการอีกครั้ง':'แก้แล้ว'}</button></div></li>`).join('')}</ul>`:`<p class=\"empty\">${ready?'ไม่มีจุดค้างแก้ไข จุดที่ไม่ผ่านและปัญหาที่แจ้งจะขึ้นที่นี่เอง':'ยังโหลดข้อมูลไม่เสร็จ'}</p>`}",
"const pick=()=>rows.filter(c=>mine(c)&&(!$('lpo').value||c.po===$('lpo').value)&&(!$('lwho').value||c.who===$('lwho').value)&&(!$('lres').value||overall(c)===$('lres').value));",
"function log(){const opt=(e,a)=>{const v=e.value;e.innerHTML='<option value=\"\">ทั้งหมด</option>'+a.map(x=>`<option>${esc(x)}</option>`).join('');e.value=a.includes(v)?v:''};",
" if(document.activeElement!==$('lpo'))opt($('lpo'),[...new Set([...plan(today()).map(p=>p.n),...rows.map(c=>c.po)])]);",
" if(document.activeElement!==$('lwho'))opt($('lwho'),[...new Set([...cfg.who,...rows.map(c=>c.who)])]);",
" const l=pick();$('more').hidden=l.length<=shown;$('csv').disabled=!l.length;",
" $('logs').innerHTML=l.length?`<ul class=\"list\">${l.slice(0,shown).map(c=>`<li><div><strong>${esc(c.po)}</strong> <span class=\"${overall(c)==='no'?'f':''}\">${word(c)}</span><p class=\"soft\">${sh(c.date)} · ${tm(c.at)} · ${esc(c.who)}</p></div><button class=\"btn\" data-open=\"${esc(c.id)}\">ดูผลตรวจ</button></li>`).join('')}</ul>`:`<p class=\"empty\">${!ready?'ยังโหลดข้อมูลไม่เสร็จ':rows.length?'ไม่มีรายการตรงกับตัวกรอง':'ยังไม่มีรายการ กดเมนูบันทึกเพื่อเริ่มรายการแรก'}</p>`}",
"const paint=()=>{role();home();fix();log();dup()};",
"function go(v){if(!me().admin&&(v==='fix'||v==='set'))v='home';view=v;for(const s of ['home','form','fix','log','set'])$('v-'+s).hidden=s!==v;document.querySelectorAll('nav button').forEach(b=>b.dataset.go===v?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));if(v==='set'){codes();if(!dirty)setForm();if(!whoDirty)$('swho').value=cfg.who.join('\\n')}scrollTo(0,0)}",
"function toast(t,fn){const e=$('toast');e.textContent=t;if(fn){const b=document.createElement('button');b.textContent='เลิกทำ';b.onclick=()=>{e.hidden=true;fn()};e.append(b)}e.hidden=false;clearTimeout(tt);tt=setTimeout(()=>e.hidden=true,fn?8000:3500)}",
"const msg=t=>{$('msg').hidden=!t;$('msg').firstElementChild.textContent=t||''};",
"const why=e=>({late:'เลยวันที่บันทึกแล้ว แก้เองไม่ได้ ให้แจ้งแอดมิน',deny:'ไม่มีสิทธิ์ทำรายการนี้ แก้ได้เฉพาะรายการที่ตัวเองบันทึก',invalid_argument:'บันทึกไม่ได้ ข้อมูลบางช่องไม่ถูกต้องหรือยาวเกินไป',quota_exceeded:'พื้นที่เก็บข้อมูลเต็ม ให้ดาวน์โหลด Excel แล้วลบรายการเก่า',resource_exhausted:'มีคนกำลังบันทึกอยู่ รอสักครู่แล้วลองใหม่'})[e?.code]||'บันทึกไม่สำเร็จ ตรวจอินเทอร์เน็ตแล้วลองใหม่';",
"async function write(fn){if(!db){toast('ยังเชื่อมต่อที่เก็บข้อมูลไม่ได้ จึงยังบันทึกไม่ได้');return false}if(busy)return false;busy=true;try{await fn();return true}catch(e){toast(why(e));return false}finally{busy=false}}",
"const body=c=>{const{id,...x}=c;return JSON.parse(JSON.stringify(x))};",
"",
"// ---- แบบฟอร์ม",
"const fd=()=>fday&&$('fdate').value?$('fdate').value:today(),fpl=()=>{const q=plan(fd());return edit&&!q.some(p=>p.n===edit.po)?[...q,{n:edit.po,b:res(edit).map(r=>r.b)}]:q};",
"const po=()=>document.querySelector('[name=po]:checked')?.value||'';",
"const who=()=>!me().admin?me().name:$('fwho').value==='*'?$('fother').value.trim():$('fwho').value;",
"function lists(){const w=$('fwho').value||ls('who')||'',p=po();",
" $('fwho').innerHTML='<option value=\"\">เลือกผู้ตรวจ</option>'+cfg.who.map(x=>`<option>${esc(x)}</option>`).join('')+'<option value=\"*\">อื่นๆ</option>';$('fwho').value=w;if($('fwho').selectedIndex<0)$('fwho').value='';",
" $('fpos').innerHTML=fpl().map((x,i)=>`<label><input type=\"radio\" name=\"po\" id=\"po${i}\" value=\"${esc(x.n)}\">${esc(x.n)}</label>`).join('');if(p)setPo(p)}",
"function setPo(p){document.querySelectorAll('[name=po]').forEach(r=>r.checked=r.value===p)}",
"function blocks(rs){const l=rs||(fpl().find(x=>x.n===po())?.b||[]).map(b=>({b}));",
" const q=(i,k,t,v)=>`<fieldset><legend>${t}</legend><div class=\"seg\"><label><input type=\"radio\" id=\"${k}${i}y\" name=\"${k}${i}\" value=\"y\" ${v==='y'?'checked':''}>ผ่าน</label><label><input type=\"radio\" id=\"${k}${i}n\" name=\"${k}${i}\" value=\"n\" ${v==='n'?'checked':''}>ไม่ผ่าน</label></div></fieldset>`;",
" $('blocks').innerHTML=l.length?`<div class=\"row\" style=\"justify-content:space-between;margin-bottom:12px\"><h3 style=\"font-size:20px\">ผลตรวจแต่ละ BLOCK</h3><button type=\"button\" class=\"btn\" id=\"all\">ผ่านทั้งหมด</button></div>`+l.map((r,i)=>`<div class=\"blk\" data-b=\"${esc(r.b)}\"><h3>${esc(r.b)} <button type=\"button\" class=\"clr\" data-clr aria-label=\"ล้างผล ${esc(r.b)}\">ล้าง</button></h3>${q(i,'full','สินค้าครบ',r.full)}${q(i,'reach','สะดวกหยิบใช้',r.reach)}</div>`).join(''):'<p class=\"soft\">เลือก PO เพื่อแสดง BLOCK ที่ต้องตรวจ</p>'}",
"const read=()=>[...document.querySelectorAll('.blk')].map((e,i)=>({b:e.dataset.b,full:e.querySelector(`[name=full${i}]:checked`)?.value||'',reach:e.querySelector(`[name=reach${i}]:checked`)?.value||''}));",
"function dup(){const c=!edit&&po()?latest(fd())[po()]:null;$('dup').hidden=!c;if(c)$('dup').textContent=`${c.po} ตรวจไปแล้วเมื่อ ${tm(c.at)} โดย ${c.who} ถ้าบันทึกอีก ภาพรวมจะแสดงผลรอบล่าสุด`}",
"function blank(p,d){edit=null;fday=!!d&&d!==today();$('fdate').value=d||today();$('fnote').value='';$('ferr').textContent='';$('ftitle').textContent='บันทึกผลการตรวจ';$('fsave').textContent='บันทึก';$('fclear').textContent='ล้างแบบฟอร์ม';lists();setPo(p||'');blocks();dup()}",
"function load(c){edit=c;fday=true;$('fdate').value=c.date;lists();$('fwho').value=cfg.who.includes(c.who)?c.who:'*';$('fother').value=c.who;$('fowrap').hidden=$('fwho').value!=='*';$('fnote').value=c.note||'';$('ferr').textContent='';$('ftitle').textContent='แก้ไขผลตรวจ '+c.po;$('fsave').textContent='บันทึกการแก้ไข';$('fclear').textContent='ยกเลิกการแก้ไข';setPo(c.po);blocks([...res(c),...(fpl().find(p=>p.n===c.po)?.b||[]).filter(b=>!res(c).some(r=>r.b===b)).map(b=>({b}))]);dup();go('form')}",
"$('f').addEventListener('submit',async e=>{e.preventDefault();const old=edit&&edit.po===po()?res(edit).map(x=>x.b):null,r=read().filter(x=>!old||old.includes(x.b)||x.full||x.reach),left=r.reduce((a,x)=>a+!x.full+!x.reach,0),date=fday?$('fdate').value:today();",
" const er=!date?['เลือกวันที่ตรวจ','fdate']:!who()?['เลือกผู้ตรวจ',$('fwho').value==='*'?'fother':'fwho']:!po()?['เลือก PO','po0']:null;",
" if(er){$('ferr').textContent=er[0];$(er[1])?.focus();return}",
" if(left===r.length*2&&!$('fnote').value.trim()){$('ferr').textContent='ยังไม่ได้เลือกผลตรวจ';return}",
" const was=edit,id=was?was.id:Date.now().toString(36)+Math.random().toString(36).slice(2,8);",
" const c={date,who:who(),po:po(),results:r,note:$('fnote').value.trim(),at:was?was.at:Date.now(),fixed:null};if(was&&was.fixed&&was.po===c.po&&fails(was)+'|'+(was.note||'')===fails(c)+'|'+c.note)c.fixed=was.fixed;if(was)c.edited=Date.now();",
" $('fsave').disabled=true;const ok=await write(()=>db.doc('checks/'+id).set(c));$('fsave').disabled=false;if(!ok)return;",
" if($('fwho').value!=='*')ls('who',$('fwho').value);",
" toast(`บันทึก ${c.po} แล้ว`+(left?` เหลือ ${left} ข้อที่ยังไม่ได้ตรวจ`:''));blank();day=date===today()?null:date;home();go('home')});",
"$('f').addEventListener('change',e=>{if(e.target.name==='po'){blocks();dup()}if(e.target.id==='fdate'){fday=true;refit()}if(e.target.id==='fwho')$('fowrap').hidden=e.target.value!=='*';$('ferr').textContent=''});",
"$('fclear').onclick=()=>{const w=edit;blank();if(w)go('log')};",
"",
"// เปลี่ยนวันหรือแผน: โหลด PO/BLOCK ของสัปดาห์นั้น โดยเก็บคำตอบที่เลือกไว้แล้ว",
"function refit(){const old=read();lists();if(edit)return;blocks();for(const r of old)document.querySelectorAll('.blk').forEach(e=>{if(e.dataset.b===r.b)for(const k of ['full','reach'])if(r[k]){const i=e.querySelector(`[name^=${k}][value=${r[k]}]`);i.checked=true}});dup()}",
"",
"// ---- รายละเอียด",
"function open(id){const c=rows.find(x=>x.id===id);if(!c)return;const w=v=>v==='y'?'ผ่าน':v==='n'?'ไม่ผ่าน':'ยังไม่ตรวจ';",
" $('dlg').innerHTML=`<h2 id=\"dt\">${esc(c.po)} ${word(c)}</h2><p class=\"soft\">${th(c.date)} ${tm(c.at)} · ${esc(c.who)}${c.edited?'<br>แก้ไขล่าสุด '+sh(iso(new Date(c.edited)))+' '+tm(c.edited):''}</p><table><thead><tr><th>BLOCK</th><th>สินค้าครบ</th><th>สะดวกหยิบใช้</th></tr></thead><tbody>${res(c).map(r=>`<tr><td><b>${esc(r.b)}</b></td><td class=\"${r.full==='n'?'n':''}\">${w(r.full)}</td><td class=\"${r.reach==='n'?'n':''}\">${w(r.reach)}</td></tr>`).join('')}</tbody></table>${c.note?`<p style=\"white-space:pre-line;overflow-wrap:anywhere;margin-bottom:16px\"><b>ปัญหาที่พบ</b><br>${esc(c.note)}</p>`:''}<div class=\"row\"><button class=\"btn main\" data-again=\"${esc(c.id)}\">ตรวจรอบใหม่</button>${canEdit(c)?`<button class=\"btn\" data-edit=\"${esc(c.id)}\">แก้ไข</button>`:''}${me().admin?`<button class=\"btn del\" data-del=\"${esc(c.id)}\">ลบ</button>`:''}<button class=\"btn\" data-close>ปิด</button></div>${mine(c)&&!canEdit(c)?'<p class=\"soft\" style=\"margin-top:12px\">แก้ได้เฉพาะภายในวันที่บันทึก ถ้าต้องแก้ ให้แจ้งแอดมิน</p>':''}`;$('dlg').showModal()}",
"document.addEventListener('click',async e=>{const b=e.target.closest('button');if(!b)return;const d=b.dataset,g=i=>rows.find(x=>x.id===i);",
" if(d.go)go(d.go);",
" else if(d.rack){const c=latest(day||today())[d.rack];if(c)open(c.id);else{blank(d.rack,day);go('form')}}",
" else if(d.day){day=d.day===today()?null:d.day;home();scrollTo(0,0)}",
" else if(d.open)open(d.open);",
" else if('close' in d)$('dlg').close();",
" else if(d.again){const c=g(d.again);$('dlg').close();blank(c?.po,c?.date);go('form')}",
" else if(d.edit){const c=g(d.edit);$('dlg').close();if(c)load(c)}",
" else if(d.del){const c=g(d.del);if(c&&await write(()=>db.doc('checks/'+c.id).delete())){$('dlg').close();toast('ลบผลตรวจ '+c.po+' แล้ว',()=>write(()=>db.doc('checks/'+c.id).set(body(c))))}}",
" else if(d.fix){const c=g(d.fix);if(c){b.disabled=true;await write(()=>db.doc('checks/'+c.id).update({fixed:c.fixed?null:Date.now()}));b.disabled=false}}",
" else if(d.copy)copy(`แอปตรวจความพร้อมสินค้า${cfg.url?'\\n'+cfg.url:''}\\nชื่อ: ${d.copy}\\nรหัส: ${cfg.codes[d.copy]}`);",
" else if(b.id==='out')window.ckOut?.();",
" else if('clr' in d)b.closest('.blk').querySelectorAll('input').forEach(r=>r.checked=false);",
" else if(b.id==='all')document.querySelectorAll('#blocks [value=y]').forEach(r=>r.checked=true)});",
"$('prev').onclick=()=>{day=add(day||today(),-1);home()};$('next').onclick=()=>{const n=add(day||today(),1);day=n===today()?null:n;home()};$('now').onclick=()=>{day=null;home()};",
"$('day').onchange=e=>{day=e.target.value&&e.target.value!==today()?e.target.value:null;home()};",
"$('showdone').onchange=fix;for(const i of ['lpo','lwho','lres'])$(i).onchange=()=>{shown=50;log()};$('more').onclick=()=>{shown+=50;log()};",
"const lib=()=>window.XLSX?Promise.resolve():new Promise((ok,no)=>{const e=document.createElement('script');e.src='https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';e.onload=ok;e.onerror=()=>{e.remove();no()};document.head.append(e)});",
"function book(l){const w=v=>v==='y'?'ผ่าน':v==='n'?'ไม่ผ่าน':'ยังไม่ตรวจ',day=x=>{const[y,m,d]=x.split('-').map(Number);return{t:'n',v:Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/864e5),z:'dd/mm/yyyy'}},clk=t=>{const d=new Date(t);return{t:'n',v:(d.getHours()*60+d.getMinutes())/1440,z:'hh:mm'}},fx=c=>c.fixed?day(iso(new Date(c.fixed))):'';",
" const B=XLSX.utils.book_new(),put=(n,h,a,cw)=>{const x=XLSX.utils.aoa_to_sheet([h,...a]);x['!cols']=cw.map(wch=>({wch}));x['!autofilter']={ref:x['!ref']};XLSX.utils.book_append_sheet(B,x,n)};",
" put('ผลตรวจราย BLOCK',['วันที่ตรวจ','เวลา','ผู้ตรวจ','PO','BLOCK','สินค้าครบ','สะดวกหยิบใช้','ปัญหาที่พบ','แก้แล้วเมื่อ'],l.flatMap(c=>res(c).map(r=>[day(c.date),clk(c.at),c.who,c.po,r.b,w(r.full),w(r.reach),c.note||'',fx(c)])),[12,8,22,8,11,12,14,40,13]);",
" put('สรุปราย PO',['วันที่ตรวจ','เวลา','ผู้ตรวจ','PO','จำนวน BLOCK','จุดไม่ผ่าน','ผลรวม','รายละเอียดที่ไม่ผ่าน','ปัญหาที่พบ','สถานะแก้ไข','แก้แล้วเมื่อ'],l.map(c=>[day(c.date),clk(c.at),c.who,c.po,res(c).length,fails(c).length,({no:'ไม่ผ่าน',ok:'ผ่านทั้งหมด',part:'ตรวจไม่ครบข้อ'})[overall(c)],fails(c).join(', '),c.note||'',!issue(c)?'':c.fixed?'แก้แล้ว':'ค้างแก้',fx(c)]),[12,8,22,8,13,11,15,40,40,12,13]);",
" return XLSX.write(B,{type:'array',bookType:'xlsx'})}",
"$('csv').onclick=async()=>{$('csv').disabled=true;try{await lib();await dl.save({filename:'ผลตรวจสินค้า_'+today()+'.xlsx',data:book(pick())})}catch(e){if(e?.code!=='declined')toast('ดาวน์โหลดไม่สำเร็จ ลองใหม่อีกครั้ง')}$('csv').disabled=false};",
"",
"// ---- ตั้งค่า",
"const norm=t=>[...new Set(String(t).split(/[,;\\n]+/).flatMap(x=>{x=x.trim();if(!x)return[];",
" return /^((b|block|บล็อ[คก])?\\s*\\d+(\\s*[-–]\\s*\\d+)?\\s*)+$/i.test(x)?[...x.matchAll(/(\\d+)(?:\\s*[-–]\\s*(\\d+))?/g)].map(m=>'B '+Number(m[1])+(m[2]?'-'+Number(m[2]):'')):[x]}))];",
"const span=b=>{const m=/^B (\\d+)(?:-(\\d+))?$/.exec(b);if(!m)return[];const a=+m[1],z=+(m[2]||a),o=[];for(let i=a;i<=z&&o.length<99;i++)o.push(i);return o};",
"const nums=b=>{const on=new Set(b.flatMap(span)),max=Math.min(99,Math.max(22,...on));return Array.from({length:max},(_,i)=>`<button type=\"button\" data-num=\"${i+1}\" aria-pressed=\"${on.has(i+1)}\" aria-label=\"BLOCK ${i+1}\">${i+1}</button>`).join('')};",
"function codes(){const c=cfg.codes;$('codes').hidden=!c;if(c)$('codel').innerHTML=cfg.who.map(n=>`<li><div><strong>${esc(n)}</strong><p>รหัส ${esc(c[n]||'ยังไม่มี')}</p></div><button class=\"btn\" data-copy=\"${esc(n)}\">คัดลอกข้อความส่ง</button></li>`).join('')}",
"async function copy(t){try{await navigator.clipboard.writeText(t)}catch{const e=document.createElement('textarea');e.value=t;document.body.append(e);e.select();const ok=document.execCommand('copy');e.remove();if(!ok){toast('คัดลอกไม่ได้ ให้ก๊อปรหัสเอง');return}}toast('คัดลอกแล้ว')}",
"const line=p=>`<div class=\"sp\"><input class=\"pn\" aria-label=\"ชื่อ PO\" maxlength=\"40\" value=\"${esc(p.n)}\"><input class=\"pb\" aria-label=\"BLOCK ของ ${esc(p.n)}\" placeholder=\"ยังไม่ได้เลือก BLOCK\" value=\"${esc(p.b.join(', '))}\"><button type=\"button\" class=\"btn del\" data-rm aria-label=\"ลบ ${esc(p.n)}\">ลบ</button><div class=\"nums\">${nums(p.b)}</div></div>`;",
"const own=()=>plans.find(p=>p.id===week);",
"function pstat(){const o=own(),f=src(week),c=mon(today()),n=week===c?'สัปดาห์นี้':week===add(c,7)?'สัปดาห์หน้า':week===add(c,-7)?'สัปดาห์ที่แล้ว':'สัปดาห์อื่น';",
" $('wname').textContent=n;$('wrange').textContent='จ. '+sh(week)+' – อา. '+sh(add(week,6));",
" $('pstat').textContent=dirty?'มีการแก้ไขที่ยังไม่ได้บันทึก':o?'สัปดาห์นี้มีแผนของตัวเอง ใช้ต่อไปจนกว่าจะถึงสัปดาห์ที่ตั้งแผนใหม่':f?'ยังไม่ได้ตั้งแผนใหม่ จึงใช้ตามแผนของสัปดาห์ '+sh(f.id)+' แก้แล้วกดบันทึกเพื่อตั้งแผนใหม่':'ยังไม่ได้ตั้งแผน จึงใช้รายการจากฟอร์มเดิม แก้แล้วกดบันทึกเพื่อตั้งแผนใหม่';",
" if(o&&n!=='สัปดาห์นี้'&&!dirty)$('pstat').textContent=$('pstat').textContent.replace('สัปดาห์นี้มี','สัปดาห์ที่เลือกมี');",
" $('pundo').hidden=!dirty;$('pdel').hidden=!o||dirty}",
"function setForm(){week=week||mon(today());dirty=false;$('spos').innerHTML=plan(week).map(line).join('');pstat()}",
"const touch=()=>{dirty=true;pstat()};",
"const move=n=>{if(dirty){toast('บันทึกแผนหรือยกเลิกการแก้ไขก่อนเปลี่ยนสัปดาห์');return}week=add(week,n);setForm()};",
"$('wprev').onclick=()=>move(-7);$('wnext').onclick=()=>move(7);$('pundo').onclick=setForm;",
"$('sadd').onclick=()=>{const u=[...document.querySelectorAll('.pn')].map(x=>x.value.trim());let i=u.length+1;while(u.includes('PO'+i))i++;$('spos').insertAdjacentHTML('beforeend',line({n:'PO'+i,b:[]}));touch();$('spos').lastElementChild.scrollIntoView({block:'center'})};",
"$('spos').addEventListener('input',e=>{touch();if(e.target.className==='pb')e.target.parentNode.querySelector('.nums').innerHTML=nums(norm(e.target.value))});",
"$('spos').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;const r=b.closest('.sp');",
" if('rm' in b.dataset){const nx=r.nextSibling;r.remove();touch();toast('นำ '+(r.querySelector('.pn').value||'PO')+' ออกแล้ว กดบันทึกแผนเพื่อยืนยัน',()=>{$('spos').insertBefore(r,nx&&nx.parentNode?nx:null);touch()});return}",
" const k=+b.dataset.num,i=r.querySelector('.pb');let l=norm(i.value);",
" if(l.some(x=>span(x).includes(k)))l=l.flatMap(x=>span(x).includes(k)?span(x).filter(j=>j!==k).map(j=>'B '+j):[x]);else l.push('B '+k);",
" l.sort((a,z)=>(span(a)[0]??999)-(span(z)[0]??999));i.value=[...new Set(l)].join(', ');const on=new Set(l.flatMap(span));r.querySelectorAll('[data-num]').forEach(x=>x.setAttribute('aria-pressed',on.has(+x.dataset.num)));touch()});",
"$('s').addEventListener('submit',async e=>{e.preventDefault();if(!plansOk){toast('ยังโหลดแผนเดิมไม่เสร็จ ลองใหม่อีกครั้ง');return}",
" const pos=[...document.querySelectorAll('.sp')].map(x=>({n:x.querySelector('.pn').value.trim(),b:norm(x.querySelector('.pb').value)})),bad=pos.find(p=>!p.b.length);",
" if(!pos.length){toast('ต้องมี PO อย่างน้อย 1 รายการ');return}if(pos.some(p=>!p.n)){toast('มี PO ที่ยังไม่ได้ใส่ชื่อ');return}",
" if(bad){toast(bad.n+' ยังไม่ได้เลือก BLOCK');return}if(new Set(pos.map(p=>p.n)).size<pos.length){toast('มีชื่อ PO ซ้ำกัน');return}",
" const w=week;if(await write(()=>db.doc('plans/'+w).set({pos,at:Date.now()}))){setForm();toast('บันทึกแผนสัปดาห์ '+sh(w)+' แล้ว')}});",
"$('pdel').onclick=async()=>{const o=own();if(!o)return;const w=week,x=body(o);if(await write(()=>db.doc('plans/'+w).delete())){setForm();toast('ลบแผนสัปดาห์ '+sh(w)+' แล้ว',()=>write(()=>db.doc('plans/'+w).set(x)))}};",
"$('swho').oninput=()=>{whoDirty=true};",
"$('sw').addEventListener('submit',async e=>{e.preventDefault();if(!cfgOk){toast('ยังโหลดรายชื่อเดิมไม่เสร็จ ลองใหม่อีกครั้ง');return}",
" const who=[...new Set($('swho').value.split('\\n').map(x=>x.trim()).filter(Boolean))];if(!who.length){toast('ต้องมีผู้ตรวจอย่างน้อย 1 คน');return}",
" if(await write(()=>db.doc('config/main').set({who,pos:cfg.pos}))){whoDirty=false;toast('บันทึกรายชื่อผู้ตรวจแล้ว')}});",
"",
"// ---- เริ่มต้น",
"function replan(){refit();paint();if(!$('v-set').hidden){if(dirty)pstat();else setForm();if(!whoDirty)$('swho').value=cfg.who.join('\\n');codes()}}",
"lists();blank();paint();",
"let last=today();setInterval(()=>{if(today()!==last){last=today();if(!fday){$('fdate').value=last;refit()}paint()}},30000);",
"(async()=>{const use=n=>window.claude?.use?window.claude.use(n).catch(()=>null):Promise.resolve(null);",
" use('downloads').then(x=>{dl=x;role()});",
" db=await use('db');if(!db){msg('เชื่อมต่อที่เก็บข้อมูลไม่ได้ ปิดแล้วเปิดแอปนี้ใหม่ ตอนนี้ยังบันทึกผลไม่ได้');return}",
" const t=setTimeout(()=>msg('ข้อมูลมาช้ากว่าปกติ ที่เห็นอยู่อาจยังไม่ล่าสุด'),10000),die=()=>{clearTimeout(t);msg('การเชื่อมต่อข้อมูลหลุด ปิดแล้วเปิดแอปนี้ใหม่')};",
" db.collection('checks').orderBy('at','desc').limit(1000).onSnapshot(s=>{rows=s.docs.map(d=>({...d.data(),id:d.id})).filter(c=>c.po&&/^\\d{4}-\\d\\d-\\d\\d$/.test(c.date)).map(c=>({...c,who:String(c.who||''),at:Number(c.at)||0}));if(!s.metadata.fromCache){ready=true;clearTimeout(t);msg('')}paint()},die);",
" db.doc('config/main').onSnapshot(s=>{if(!s.metadata.fromCache)cfgOk=true;const c=s.exists&&s.data();const n=c&&Array.isArray(c.who)?{who:c.who,pos:Array.isArray(c.pos)?c.pos:DEF.pos,codes:c.codes,url:c.url}:DEF;if(JSON.stringify(n)!==JSON.stringify(cfg)){cfg=n;replan()}},die);",
" db.collection('plans').orderBy('at','desc').limit(1000).onSnapshot(s=>{if(!s.metadata.fromCache)plansOk=true;const n=s.docs.map(d=>({...d.data(),id:d.id})).filter(p=>/^\\d{4}-\\d\\d-\\d\\d$/.test(p.id)&&Array.isArray(p.pos)).sort((a,b)=>a.id<b.id?1:-1);if(JSON.stringify(n)!==JSON.stringify(plans)){plans=n;replan()}},die);",
"})();",
"}</script></body></html>",
""
];

const KEY = '1';  // ពាក្យសម្ងាត់ (App ផ្ញើ 1 ជានិច្ច)
const TABS = {subject: 'កិច្ចព្រមព្រៀង គ្រូមុខវិជ្ជា', homeroom: 'កិច្ចព្រមព្រៀង គ្រូបន្ទុកថ្នាក់', staff: 'កិច្ចព្រមព្រៀង បុគ្គលិកទីចាត់ការ'};
const HEAD = ['ឈ្មោះគ្រូ', 'មុខវិជ្ជា / ថ្នាក់', 'ធ្វើបច្ចុប្បន្នភាព', 'ទិន្នន័យ (JSON) ១', 'ទិន្នន័យ (JSON) ២', 'ទិន្នន័យ (JSON) ៣', 'ទិន្នន័យ (JSON) ៤'];
const norm = s => String(s).replace(/\s+/g, '');
const fz = s => String(s).replace(/[\s\u200b\u200c\u200d៉៊ុូឹឺ]+/g, '');
function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fetchBlob(url) {
  const res = UrlFetchApp.fetch(url, {headers: {Authorization: 'Bearer ' + ScriptApp.getOAuthToken()}, muteHttpExceptions: true});
  return res.getResponseCode() === 200 ? res.getBlob() : null;
}
function tsaveOp(r) {
  const ss = SpreadsheetApp.getActive(), sh = findTab(ss, r.tab || 'ឈ្មោះគ្រូ');
  if (!sh) return {ok: false, error: 'មិនឃើញផ្ទាំង ' + r.tab};
  const last = sh.getLastRow(), keep = {};
  if (last >= 2) sh.getRange(2, 1, last - 1, 4).getValues().forEach(x => { const k = fz(String(x[0])); if (k && String(x[3] || '').indexOf('data:image') === 0) keep[k] = String(x[3]); });
  const rows = (r.rows || []).map(x => [String(x[0] || ''), String(x[1] || ''), String(x[2] || ''), (x[3] && String(x[3]).length <= 49000) ? String(x[3]) : (keep[fz(String(x[0] || ''))] || '')]);
  if (last >= 2) sh.getRange(2, 1, last - 1, 4).clearContent();
  if (rows.length) { sh.getRange(2, 3, rows.length, 1).setNumberFormat('@'); sh.getRange(2, 1, rows.length, 4).setValues(rows); }
  return {ok: true, n: rows.length};
}
function tsigOp(r) {
  const ss = SpreadsheetApp.getActive(), sh = findTab(ss, r.tab || 'ឈ្មោះគ្រូ');
  if (!sh) return {ok: false, error: 'មិនឃើញផ្ទាំង ' + r.tab};
  const last = sh.getLastRow(); if (last < 2) return {ok: false, error: 'ផ្ទាំងគ្មានទិន្នន័យ'};
  const names = sh.getRange(2, 1, last - 1, 1).getValues().map(x => fz(String(x[0])));
  const k = fz(String(r.teacher || '')); let i = names.indexOf(k);
  if (i < 0) { const hit = names.map((n, j) => n && (n.indexOf(k) >= 0 || k.indexOf(n) >= 0) ? j : -1).filter(j => j >= 0); if (hit.length === 1) i = hit[0]; }
  if (i < 0) return {ok: false, error: 'រកមិនឃើញឈ្មោះគ្រូ ' + r.teacher};
  const d = String(r.data || ''); if (d.length > 49000) return {ok: false, error: 'រូបធំពេក'};
  const cell = sh.getRange(i + 2, 4); if (d) cell.setValue(d); else cell.clearContent();
  return {ok: true};
}
function findTab(ss, name) {
  let sh = ss.getSheetByName(name); if (sh) return sh;
  const all = ss.getSheets(), k = fz(name).replace(/[.\u17d0\u17cc\u17cb]/g, '');
  const hit = all.filter(s => fz(s.getName()).replace(/[.\u17d0\u17cc\u17cb]/g, '') === k);
  return hit.length ? hit[0] : null;
}
function sigOp(r) {
  const ss = SpreadsheetApp.openById(r.sheetId), sh = findTab(ss, r.tab);
  if (!sh) return {ok: false, error: 'មិនឃើញផ្ទាំង ' + r.tab + ' ក្នុង Sheet «' + ss.getName() + '» (មានផ្ទាំង៖ ' + ss.getSheets().map(s => s.getName()).join(' | ') + ')'};
  const last = sh.getLastRow();
  const names = sh.getRange(1, 1, last, 1).getValues().map(x => String(x[0]));
  let i = names.findIndex(n => norm(n) === norm(r.teacher));
  if (i < 0) { const c = []; names.forEach((n, k) => { if (n && fz(n) === fz(r.teacher)) c.push(k); }); if (c.length === 1) i = c[0]; }
  if (i < 0) return {ok: true, found: false};
  const row = i + 1; const blob = rowBlob(sh, row, null);
  if (!blob) return {ok: true, found: true, image: false};
  return {ok: true, found: true, image: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes())};
}
function rowBlob(sh, row, imgs) {
  let blob = null;
  try { const v = sh.getRange(row, 2).getValue(); if (v && typeof v.getContentUrl === 'function') blob = fetchBlob(v.getContentUrl()); } catch (err) {}
  if (!blob) { try { (imgs || sh.getImages()).forEach(im => { const a = im.getAnchorCell(); if (!blob && a.getRow() === row && a.getColumn() === 2) { const u = im.getUrl(); if (u) blob = fetchBlob(u); } }); } catch (err) {} }
  return blob;
}
function sigsOp(r) {
  const ss = SpreadsheetApp.openById(r.sheetId), sh = findTab(ss, r.tab);
  if (!sh) return {ok: false, error: 'មិនឃើញផ្ទាំង ' + r.tab + ' ក្នុង Sheet «' + ss.getName() + '» (មានផ្ទាំង៖ ' + ss.getSheets().map(s => s.getName()).join(' | ') + ')'};
  const last = sh.getLastRow(); if (last < 1) return {ok: true, list: []};
  const names = sh.getRange(1, 1, last, 1).getValues().map(x => String(x[0]));
  const imgs = (function () { try { return sh.getImages(); } catch (err) { return []; } })();
  const want = r.names || null, list = [], t0 = Date.now();
  for (let k = 0; k < names.length; k++) {
    const n = names[k]; if (!n.trim()) continue;
    if (want && !want.some(w => fz(w) === fz(n))) continue;
    if (Date.now() - t0 > 270000) { list.push({name: n, image: false, partial: true}); break; }
    const blob = rowBlob(sh, k + 1, imgs);
    list.push(blob ? {name: n, image: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes())} : {name: n, image: false});
  }
  return {ok: true, list: list};
}
function doPost(e) {
  let out;
  try {
    const r = JSON.parse(e.postData.contents);
    if (KEY && r.key !== KEY) throw new Error('ពាក្យសម្ងាត់មិនត្រូវ');
    if (r.op === 'sig') return reply(sigOp(r));
    if (r.op === 'sigs') return reply(sigsOp(r));
    if (r.op === 'tsig') return reply(tsigOp(r));
    if (r.op === 'tsave') return reply(tsaveOp(r));
    const name = TABS[r.kind] || (String(r.tab || '').indexOf('កិច្ចព្រមព្រៀង ') === 0 ? String(r.tab) : ''); if (!name) throw new Error('kind');
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, 7).setValues([HEAD]); sh.setFrozenRows(1); }
    const last = Math.max(sh.getLastRow(), 1);
    const names = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(x => norm(x[0])) : [];
    const idx = names.indexOf(norm(r.teacher));
    if (r.op === 'save') {
      const ch = []; for (let i = 0; i < 4; i++) ch.push(String(r.data).slice(i * 40000, (i + 1) * 40000));
      const row = idx >= 0 ? idx + 2 : last + 1;
      sh.getRange(row, 1, 1, 7).setValues([[r.teacher, r.desc || '', Utilities.formatDate(new Date(), 'Asia/Phnom_Penh', 'dd/MM/yyyy HH:mm'), ch[0], ch[1], ch[2], ch[3]]]);
      out = {ok: true, row: row};
    } else if (r.op === 'load') {
      if (idx < 0) out = {ok: true, found: false};
      else { const v = sh.getRange(idx + 2, 1, 1, 7).getValues()[0]; out = {ok: true, found: true, at: String(v[2]), data: v.slice(3).join('')}; }
    } else throw new Error('op');
  } catch (err) { out = {ok: false, error: String(err.message || err)}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ដំណើរការមួយដង (Run) ក្នុង Editor ដើម្បីផ្តល់សិទ្ធិ មុនពេល Deploy
function authorize() {
  SpreadsheetApp.getActive().getName();
  UrlFetchApp.fetch('https://www.google.com', {muteHttpExceptions: true});
  ScriptApp.getOAuthToken();
  Logger.log('OK — សិទ្ធិរួចរាល់ អាច Deploy បាន');
}
function doGet() { return ContentService.createTextOutput('OK'); }

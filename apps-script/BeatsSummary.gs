/**
 * One Big Aftercare: Aftercare Beats summary  (add-on file)
 * ---------------------------------------------------------------------------
 * Adds two things to the dashboard data, read live from Aftercare Beats:
 *   1. The chapter-wise table on the "Overview Dashboard" tab: gender, current
 *      status, annual budget, Wingman mapping and age bands, per chapter.
 *   2. The SSG groups of each chapter: the "SSG Name" column of every chapter
 *      tab, with how many youth are in each group.
 * Only totals and group names leave this script. No youth names or contacts.
 *
 * Keep this file BELOW Code.gs in the Apps Script file list (PublicData can sit
 * anywhere below Code.gs). Delete this file and deploy to switch it off.
 * Written for the older Apps Script engine this project uses (no arrow
 * functions, no let/const).
 */

var buildDataBeforeBeats_ = buildData_;
buildData_ = function () {
  var r = buildDataBeforeBeats_();
  try {
    if (r && r.data) r.data.beats = beatsSummary_();
  } catch (err) {
    if (r) (r.notes = r.notes || []).push('Aftercare Beats summary could not be read: ' + String(err && err.message || err));
  }
  return r;
};

function beatsKey_(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function beatsNum_(s) { var n = Number(String(s == null ? '' : s).replace(/[,\s₹%]/g, '').replace(/^rs\.?/i, '')); return isNaN(n) ? 0 : n; }
function beatsGroupKey_(s) { return String(s).toLowerCase().replace(/\s+/g, ' ').replace(/ssg\s*(\d+)/, 'ssg $1').trim(); }

function beatsSummary_() {
  var ss = SpreadsheetApp.openById(CONFIG.MASTER_ID);
  var out = { asOf: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), src: 'live', rows: [], ssg: {} };

  // 1. Chapter-wise table on the Overview Dashboard tab
  var ov = ss.getSheetByName('Overview Dashboard');
  if (ov && ov.getLastRow() > 1) {
    var v = ov.getRange(1, 1, Math.min(ov.getLastRow(), 120), Math.min(ov.getLastColumn(), 40)).getDisplayValues();
    var hi = -1, i, j;
    for (i = 1; i < v.length && hi < 0; i++) {
      var ks = v[i].map(beatsKey_);
      if (ks.indexOf('male') >= 0 && ks.indexOf('female') >= 0 && ks.join('|').indexOf('scholarship') >= 0) hi = i;
    }
    if (hi > 0) {
      var sub = v[hi].map(beatsKey_), top = v[hi - 1].map(beatsKey_);
      var col = function (names, row) { for (var a = 0; a < names.length; a++) { var x = row.indexOf(names[a]); if (x >= 0) return x; } return -1; };
      var C = {
        male: col(['male'], sub), female: col(['female'], sub), total: col(['totalyouths', 'totalyouth', 'total'], top),
        studying: col(['studying'], sub), working: col(['working'], sub), both: col(['both', 'studywork'], sub),
        looking: col(['lookingforjob', 'lookingforjobs'], sub), notEngaged: col(['notengaged'], sub),
        schN: col(['scholarshipn'], sub), schRs: col(['scholarshiprs'], sub), housN: col(['housingn'], sub), housRs: col(['housingrs'], sub),
        stipN: col(['stipendn'], sub), stipRs: col(['stipendrs'], sub), budget: col(['totalbudgetrs', 'totalbudget'], sub),
        wmMapped: col(['wingmanmapped'], sub), a1821: col(['1821'], sub), a2225: col(['2225'], sub), a26: col(['2628', '26', '2628plus'], sub)
      };
      for (i = hi + 1; i < v.length; i++) {
        var ch = String(v[i][0] || '').trim();
        if (!ch) { if (out.rows.length) break; else continue; }
        if (/grand\s*total/i.test(ch)) break;
        var o = { ch: ch };
        for (var k in C) if (C.hasOwnProperty(k)) o[k] = C[k] >= 0 ? beatsNum_(v[i][C[k]]) : null;
        out.rows.push(o);
      }
    }
  }

  // 2. SSG groups from the "SSG Name" column of each chapter tab
  var chapters = out.rows.length ? out.rows.map(function (r) { return r.ch; }) : [];
  if (!chapters.length) ss.getSheets().forEach(function (sh) { chapters.push(sh.getName()); });
  chapters.forEach(function (ch) {
    var sh = ss.getSheetByName(ch);
    if (!sh || sh.getLastRow() < 2) return;
    var lc = Math.min(sh.getLastColumn(), 40), head = sh.getRange(1, 1, Math.min(8, sh.getLastRow()), lc).getDisplayValues();
    var hr = -1, sc = -1;
    for (var a = 0; a < head.length && hr < 0; a++) {
      var ks = head[a].map(beatsKey_);
      if (ks.indexOf('madcode') >= 0 && ks.indexOf('ssgname') >= 0) { hr = a; sc = ks.indexOf('ssgname'); }
    }
    if (hr < 0) return;
    var first = hr + 2, n = sh.getLastRow() - first + 1;
    if (n < 1) { out.ssg[ch] = []; return; }
    var cells = sh.getRange(first, sc + 1, n, 1).getDisplayValues(), seen = {}, list = [];
    cells.forEach(function (c) {
      var name = String(c[0] || '').trim();
      if (!name) return;
      var key = beatsGroupKey_(name);
      if (!seen.hasOwnProperty(key)) { seen[key] = list.length; list.push([name.replace(/SSG(\d)/, 'SSG $1'), 0]); }
      list[seen[key]][1]++;
    });
    out.ssg[ch] = list;
  });
  return out;
}

var SHEET_NAME = "المسوقين";

var MAP = {"ا":"A","أ":"A","إ":"A","آ":"A","ء":"A","ع":"A","ب":"B","ت":"T","ط":"T","ث":"S","س":"S","ش":"S","ص":"S",
  "ج":"J","ح":"H","ه":"H","ة":"H","خ":"K","ك":"K","د":"D","ض":"D","ذ":"Z","ز":"Z","ظ":"Z","ر":"R","غ":"G",
  "ف":"F","ق":"Q","ل":"L","م":"M","ن":"N","و":"W","ؤ":"W","ي":"Y","ى":"Y","ئ":"Y"};

function firstLetter_(name) {
  for (var i = 0; i < name.length; i++) {
    var c = name.charAt(i);
    if (/[A-Za-z]/.test(c)) return c.toUpperCase();
    if (MAP[c]) return MAP[c];
  }
  return "X";
}

function key_(p) {
  return String(p).replace(/\D/g, "").replace(/^0+/, "").slice(-9);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() { return out_({ ok: true, msg: "ZAKAIE registration endpoint" }); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = JSON.parse(e.postData.contents);
    var name = String(d.name || "").trim();
    var phone = String(d.phone || "").replace(/\D/g, "");
    if (name.length < 3 || phone.length < 9 || phone.length > 15) return out_({ ok: false, error: "invalid" });

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(["التاريخ", "الاسم", "رقم الواتساب", "كود التسويق", "عدد محاولات التكرار", "آخر محاولة تكرار"]);
      sh.setFrozenRows(1);
      sh.getRange("A:D").setNumberFormat("@");
      sh.getRange("F:F").setNumberFormat("@");
    }
    if (!sh.getRange("E1").getValue()) {
      sh.getRange("E1:F1").setValues([["عدد محاولات التكرار", "آخر محاولة تكرار"]]);
      sh.getRange("F:F").setNumberFormat("@");
    }

    var now = Utilities.formatDate(new Date(), "Africa/Khartoum", "yyyy-MM-dd HH:mm:ss");
    var n = sh.getLastRow() - 1;
    var rows = n > 0 ? sh.getRange(2, 1, n, 4).getValues() : [];
    var k0 = key_(phone);
    for (var i = 0; i < rows.length; i++) {
      if (key_(rows[i][2]) === k0) {
        var row = i + 2;
        var cnt = Number(sh.getRange(row, 5).getValue()) || 0;
        sh.getRange(row, 5).setValue(cnt + 1);
        sh.getRange(row, 6).setValue(now);
        sh.getRange(row, 1, 1, 6).setBackground("#fff2cc");
        return out_({ ok: true, existing: true, code: String(rows[i][3]) });
      }
    }

    var used = {};
    rows.forEach(function (r) { used[String(r[3])] = true; });
    var base = "ZAK" + firstLetter_(name) + phone.slice(-3), code = base, k = 2;
    while (used[code]) code = base + (k++);

    sh.appendRow([now, name, phone, code, 0, ""]);
    return out_({ ok: true, existing: false, code: code });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

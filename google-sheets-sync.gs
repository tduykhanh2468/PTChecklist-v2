/**
 * Cầu nối Đồng bộ 2 chiều: Sổ tập PT Khánh Duy (PTChecklist) <-> Google Sheets (Quản Lý Khách Hàng PT)
 * Hướng dẫn cài 1 lần duy nhất:
 * 1. Mở file Google Sheets "Quản Lý Khách Hàng PT" -> Tiện ích mở rộng -> Apps Script.
 * 2. Dán toàn bộ mã này vào Code.gs -> Lưu.
 * 3. Bấm Triển khai -> Tùy chọn triển khai mới -> Ứng dụng web:
 *    - Thực thi dưới dạng: Tôi
 *    - Ai có quyền truy cập: Bất kỳ ai
 * 4. Chép URL ứng dụng web dán vào mục "⚙️ Cài đặt cầu nối" trong app Sổ tập PT Khánh Duy.
 */

const MASTER_TAB = "Danh sách tổng";
const TEMPLATE_TAB = "Mẫu Học Viên";
const BACKUP_PROP = "PT_APP_SCHEDULE_BACKUP";
// (Khuyến nghị bảo mật) Đặt 1 mã khóa bí mật bất kỳ (VD: "PT2026#99") rồi nhập y hệt vào ô "Mã khóa bảo mật" trong Cài đặt cầu nối của app.
// Để trống "" nếu tạm chưa bật khóa.
const SYNC_SECRET = "";

function verifyToken(tok) {
  if (!SYNC_SECRET) return true;
  return String(tok || "").trim() === SYNC_SECRET;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function fmtCellDate(v) {
  if (!v) return "";
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v.getTime())) {
    return Utilities.formatDate(v, Session.getScriptTimeZone() || "Asia/Ho_Chi_Minh", "yyyy-MM-dd");
  }
  const s = String(v).trim();
  let m = s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
  if (m) {
    let yr = m[3].length === 2 ? "20" + m[3] : m[3];
    return yr + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2);
  }
  return "";
}

function doGet(e) {
  try {
    if (!verifyToken(e && e.parameter ? e.parameter.token : "")) {
      return jsonOut({ ok: false, error: "Sai mã khóa bảo mật (Token). Kiểm tra lại trong Cài đặt cầu nối." });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const clients = [];
    const measKeys = ["can", "bf", "vai", "nguc", "eo", "bung", "mong", "duiT", "duiP", "tayT", "tayP"];

    sheets.forEach(sh => {
      const title = sh.getName();
      if (title === MASTER_TAB || title === TEMPLATE_TAB) return;
      const vals = sh.getRange(1, 1, 25, 10).getDisplayValues();
      const rawVals = sh.getRange(1, 1, 25, 10).getValues();
      const name = (vals[3][2] || "").trim();
      if (!name) return;

      const body = [];
      for (let col = 2; col <= 8; col++) {
        const hdr = vals[12][col] || "";
        const m = {};
        let hasAny = false;
        for (let k = 0; k < measKeys.length; k++) {
          const v = vals[13 + k][col];
          if (v !== "" && v !== null && v !== undefined) {
            m[measKeys[k]] = String(v).replace(",", ".");
            hasAny = true;
          }
        }
        if (hasAny) {
          const d = fmtCellDate(hdr) || fmtCellDate(rawVals[6][6]) || Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "yyyy-MM-dd");
          body.push({ date: d, m: m, note: hdr });
        }
      }

      clients.push({
        tab: title,
        name: name,
        nickname: vals[4][2] || "",
        dob: fmtCellDate(rawVals[5][2]) || vals[5][2] || "",
        phone: vals[6][2] || "",
        height: vals[7][2] || "",
        goal: vals[9][2] || "",
        fb: vals[3][6] || "",
        zalo: vals[4][6] || "",
        pkgName: vals[5][6] || "",
        pkgStart: fmtCellDate(rawVals[6][6]) || vals[6][6] || "",
        pkgEnd: fmtCellDate(vals[7][6]) || "",
        note: vals[9][6] || "",
        body: body
      });
    });

    let appBackup = null;
    try {
      const rawB = PropertiesService.getDocumentProperties().getProperty(BACKUP_PROP);
      if (rawB) appBackup = JSON.parse(rawB);
    } catch (err) {}

    return jsonOut({ ok: true, clients: clients, appBackup: appBackup });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || "{}");
    if (!verifyToken(payload.token)) {
      return jsonOut({ ok: false, error: "Sai mã khóa bảo mật (Token). Kiểm tra lại trong Cài đặt cầu nối." });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tpl = ss.getSheetByName(TEMPLATE_TAB);
    const master = ss.getSheetByName(MASTER_TAB);
    const measKeys = ["can", "bf", "vai", "nguc", "eo", "bung", "mong", "duiT", "duiP", "tayT", "tayP"];

    if (payload.appBackup) {
      PropertiesService.getDocumentProperties().setProperty(BACKUP_PROP, JSON.stringify(payload.appBackup));
    }

    const list = Array.isArray(payload.clients) ? payload.clients : [];
    const allSheets = ss.getSheets();

    list.forEach((c, idx) => {
      if (!c || !c.name) return;
      let sh = allSheets.find(s => {
        const n = s.getName();
        if (n === MASTER_TAB || n === TEMPLATE_TAB) return false;
        const cName = String(s.getRange("C4").getDisplayValue() || "").trim().toLowerCase();
        return cName === c.name.trim().toLowerCase() || n.toLowerCase() === c.name.trim().toLowerCase();
      });

      if (!sh && tpl) {
        const tabTitle = c.nickname && c.nickname.toLowerCase() !== c.name.toLowerCase()
          ? (c.name.split(/\s+/).slice(-2).join(" ") + " - " + c.nickname).slice(0, 45)
          : c.name.slice(0, 45);
        sh = tpl.copyTo(ss).setName(tabTitle);
        ss.setActiveSheet(sh);
        ss.moveActiveSheet(ss.getSheets().length - 1);
        sh.getRange("C14:I24").clearContent();
        if (master) {
          const nextRow = master.getLastRow() + 1;
          const t = "'" + sh.getName() + "'";
          master.getRange(nextRow, 1, 1, 14).setValues([[
            nextRow - 4,
            "=" + t + "!C4", "=" + t + "!C5", "=" + t + "!C6", "=" + t + "!C7",
            "=" + t + "!C8", "=" + t + "!C9", "=" + t + "!C10", "=" + t + "!G6",
            "=" + t + "!G7", "=" + t + "!G8", "=" + t + "!G4", "=" + t + "!G5",
            "Đồng bộ từ App Sổ tập PT"
          ]]);
        }
      }
      if (!sh) return;

      sh.getRange("C4").setValue(c.name);
      if (c.nickname) sh.getRange("C5").setValue(c.nickname);
      if (c.dob) {
        const p = c.dob.split("-");
        sh.getRange("C6").setValue(p.length === 3 ? "'" + p[2] + "/" + p[1] + "/" + p[0] : c.dob);
      }
      if (c.phone) sh.getRange("C7").setValue("'" + c.phone);
      if (c.height) sh.getRange("C8").setValue(Number(c.height));
      if (c.goal) sh.getRange("C10").setValue(c.goal);
      if (c.fb) sh.getRange("G4").setValue(c.fb);
      if (c.zalo) sh.getRange("G5").setValue(c.zalo);
      if (c.pkg && c.pkg.name) sh.getRange("G6").setValue(c.pkg.name);
      if (c.pkg && c.pkg.start) {
        const sp = c.pkg.start.split("-");
        if (sp.length === 3) sh.getRange("G7").setValue(new Date(+sp[0], +sp[1] - 1, +sp[2]));
      }
      const sessNote = (c.pkg && c.pkg.total) ? ("Đã tập " + (c.doneCount || 0) + "/" + c.pkg.total + " buổi") : (c.doneCount ? ("Đã tập " + c.doneCount + " buổi") : "");
      const fullNote = [sessNote, c.health || ""].filter(Boolean).join(" | ");
      if (fullNote) sh.getRange("G10").setValue(fullNote);

      const bList = Array.isArray(c.body) ? c.body.slice(0, 7) : [];
      bList.forEach((b, bi) => {
        const col = 3 + bi; // C..I
        const dp = (b.date || "").split("-");
        const dTxt = dp.length === 3 ? (dp[2] + "/" + dp[1] + "/" + dp[0].slice(2)) : "";
        sh.getRange(13, col).setValue((bi === 0 ? "Ban đầu" : "Lần " + (bi + 1)) + (dTxt ? " (" + dTxt + ")" : ""));
        measKeys.forEach((k, ki) => {
          if (b.m && b.m[k] !== undefined && b.m[k] !== "") {
            const n = parseFloat(String(b.m[k]).replace(",", "."));
            if (!isNaN(n)) sh.getRange(14 + ki, col).setValue(n);
          }
        });
      });
    });

    return jsonOut({ ok: true, count: list.length });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

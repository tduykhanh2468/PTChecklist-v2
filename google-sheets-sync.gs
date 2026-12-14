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
const SCHEDULE_TAB = "Lịch Tập & Giáo Án";
const INCOME_TAB = "Thu Nhập & Điểm Danh";
const SYNC_LOG_TAB = "Đồng Bộ Trợ Lý";
const SKIP_TABS = [MASTER_TAB, TEMPLATE_TAB, SCHEDULE_TAB, INCOME_TAB, SYNC_LOG_TAB];
const BACKUP_PROP = "PT_APP_SCHEDULE_BACKUP";
// (Khuyến nghị bảo mật) Đặt 1 mã khóa bí mật bất kỳ (VD: "PT2026#99") rồi nhập y hệt vào ô "Mã khóa bảo mật" trong Cài đặt cầu nối của app.
// Để trống "" nếu tạm chưa bật khóa.
const SYNC_SECRET = "";

function verifyToken(tok) {
  if (!SYNC_SECRET) return true;
  return String(tok || "").trim() === SYNC_SECRET;
}

function saveChunkedBackup(obj) {
  try {
    const props = PropertiesService.getDocumentProperties();
    const raw = JSON.stringify(obj || {});
    const chunkSize = 3000;
    const count = Math.ceil(raw.length / chunkSize);
    const oldCount = Number(props.getProperty(BACKUP_PROP + "_N") || 0);
    for (let i = 0; i < count; i++) {
      props.setProperty(BACKUP_PROP + "_" + i, raw.slice(i * chunkSize, (i + 1) * chunkSize));
    }
    props.setProperty(BACKUP_PROP + "_N", String(count));
    for (let i = count; i < oldCount; i++) props.deleteProperty(BACKUP_PROP + "_" + i);
  } catch (e) {}
}

function loadChunkedBackup() {
  try {
    const props = PropertiesService.getDocumentProperties();
    const n = Number(props.getProperty(BACKUP_PROP + "_N") || 0);
    if (n > 0) {
      let raw = "";
      for (let i = 0; i < n; i++) raw += (props.getProperty(BACKUP_PROP + "_" + i) || "");
      return raw ? JSON.parse(raw) : null;
    }
    const legacy = props.getProperty(BACKUP_PROP);
    return legacy ? JSON.parse(legacy) : null;
  } catch (e) { return null; }
}

function writeWorkoutSheet(ss, clients) {
  let sh = ss.getSheetByName(SCHEDULE_TAB);
  if (!sh) sh = ss.insertSheet(SCHEDULE_TAB);
  const rows = [[
    "Học viên", "Lịch tuần (Thứ & Giờ)", "Giai đoạn", "Buổi tập",
    "Khởi động", "Bài tập", "Set × Rep", "Mức tạ các tuần (kg)", "Lỗi kỹ thuật & Ghi chú"
  ]];
  const dayLbl = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"];
  (clients || []).forEach(c => {
    if (!c || !c.name) return;
    const who = c.nickname && c.nickname.toLowerCase() !== c.name.toLowerCase() ? (c.name + " (" + c.nickname + ")") : c.name;
    const wDays = (c.weekly && Array.isArray(c.weekly.days)) ? c.weekly.days : [];
    const sessList = (c.program && Array.isArray(c.program.sessions)) ? c.program.sessions : [];
    const sessById = {};
    sessList.forEach(s => { if (s && s.id) sessById[s.id] = s.name || ""; });
    const weekTxt = c.weeklyText || wDays.slice().sort((a, b) => a.d - b.d).map(x => {
      const d = dayLbl[x.d] || "";
      const t = x.t ? (" " + x.t) : "";
      const sn = x.s && sessById[x.s] ? (" [" + sessById[x.s] + "]") : "";
      return d + t + sn;
    }).join(" · ");
    const phaseTxt = (c.program && (c.program.name || c.program.phaseGoal))
      ? [c.program.name || "", c.program.phaseGoal || ""].filter(Boolean).join(" — ")
      : "";
    if (!sessList.length) {
      if (weekTxt) rows.push([who, weekTxt, phaseTxt, "Chưa soạn buổi tập", "", "", "", "", ""]);
      return;
    }
    sessList.forEach((sess, si) => {
      const items = Array.isArray(sess.items) ? sess.items : [];
      const sName = sess.name || ("Buổi " + (si + 1));
      const warm = String(sess.warmup || "").replace(/\n+/g, " · ").trim();
      if (!items.length) {
        rows.push([who, si === 0 ? weekTxt : "", si === 0 ? phaseTxt : "", sName, warm, "(Chưa có bài tập)", "", "", ""]);
        return;
      }
      items.forEach((it, ii) => {
        const sr = [it.sets ? (it.sets + " set") : "", it.reps ? (it.reps + " rep") : ""].filter(Boolean).join(" × ");
        const wts = Array.isArray(it.weights)
          ? it.weights.map((w, wi) => (w !== undefined && w !== null && String(w).trim() !== "") ? ("T" + (wi + 1) + ": " + w) : "").filter(Boolean).join(" | ")
          : "";
        const cues = Array.isArray(it.cues) && it.cues.length ? ("⚠️ " + it.cues.join(", ")) : "";
        const note = [cues, it.note || ""].filter(Boolean).join(" · ");
        rows.push([
          (si === 0 && ii === 0) ? who : "",
          (si === 0 && ii === 0) ? weekTxt : "",
          (si === 0 && ii === 0) ? phaseTxt : "",
          ii === 0 ? sName : "",
          ii === 0 ? warm : "",
          it.label || "",
          sr,
          wts,
          note
        ]);
      });
    });
  });
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 9).setValues(rows);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#1e293b").setFontColor("#ffffff");
}

function writeIncomeSheet(ss, rep) {
  if (!rep) return;
  let sh = ss.getSheetByName(INCOME_TAB);
  if (!sh) sh = ss.insertSheet(INCOME_TAB);
  const rows = [];
  const headerRows = [];

  // 1. Tổng hợp thu nhập theo tháng
  rows.push(["1. TỔNG HỢP THU NHẬP PT THEO THÁNG", "", "", "", "", "", "", ""]);
  headerRows.push(rows.length);
  rows.push(["Tháng", "Trạng thái", "Số buổi dạy", "Tiền công dạy (VNĐ)", "Doanh số bán gói (VNĐ)", "Bậc Com (%)", "Tiền Com Bán (VNĐ)", "Tổng thu nhập (VNĐ)"]);
  headerRows.push(rows.length);
  const months = Array.isArray(rep.months) ? rep.months : [];
  if (months.length) {
    months.forEach(m => {
      rows.push([
        m.ym || "", m.locked ? "🔒 Đã chốt sổ" : "Đang mở",
        Number(m.sessionCount || 0), Math.round(Number(m.teachTotal || 0)),
        Math.round(Number(m.salesGross || 0)), (Number(m.comPct || 0)) + "%",
        Math.round(Number(m.comTotal || 0)), Math.round(Number(m.grandTotal || 0))
      ]);
    });
  } else {
    rows.push(["(Chưa có dữ liệu tháng)", "", 0, 0, 0, "0%", 0, 0]);
  }

  rows.push(["", "", "", "", "", "", "", ""]);

  // 2. Doanh số bán gói (Com Bán)
  rows.push(["2. DANH SÁCH BÁN GÓI (COM BÁN)", "", "", "", "", "", "", ""]);
  headerRows.push(rows.length);
  rows.push(["Ngày bán", "Học viên", "Tên gói", "Giá gói (VNĐ)", "Tính Com (×0,93)", "Ghi chú", "", ""]);
  headerRows.push(rows.length);
  const sales = Array.isArray(rep.sales) ? rep.sales : [];
  if (sales.length) {
    sales.forEach(sl => {
      const gross = Math.round(Number(sl.amount || 0));
      rows.push([sl.date || "", sl.clientName || "", sl.pkgName || "", gross, Math.round(gross * 0.93), sl.note || "", "", ""]);
    });
  } else {
    rows.push(["(Chưa có giao dịch bán gói)", "", "", 0, 0, "", "", ""]);
  }

  rows.push(["", "", "", "", "", "", "", ""]);

  // 3. Nhật ký điểm danh từng buổi
  rows.push(["3. NHẬT KÝ ĐIỂM DANH TỪNG BUỔI DẠY", "", "", "", "", "", "", ""]);
  headerRows.push(rows.length);
  rows.push(["Ngày tập", "Giờ", "Học viên", "Gói PT", "Buổi tập", "Tiền công dạy (VNĐ)", "Ghi chú", ""]);
  headerRows.push(rows.length);
  const checkins = Array.isArray(rep.checkins) ? rep.checkins : [];
  if (checkins.length) {
    checkins.forEach(ck => {
      rows.push([ck.date || "", ck.time || "", ck.clientName || "", ck.pkgName || "", ck.session || "", Math.round(Number(ck.fee || 0)), ck.note || "", ""]);
    });
  } else {
    rows.push(["(Chưa có lịch sử điểm danh)", "", "", "", "", 0, "", ""]);
  }

  sh.clearContents();
  sh.getRange(1, 1, rows.length, 8).setValues(rows);
  sh.setFrozenRows(2);
  headerRows.forEach((rIdx, i) => {
    const rng = sh.getRange(rIdx, 1, 1, 8);
    if (i % 2 === 0) rng.setFontWeight("bold").setBackground("#0f172a").setFontColor("#ffffff");
    else rng.setFontWeight("bold").setBackground("#334155").setFontColor("#ffffff");
  });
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
      if (SKIP_TABS.indexOf(title) >= 0) return;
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

    const appBackup = loadChunkedBackup();

    return jsonOut({ ok: true, clients: clients, appBackup: appBackup });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function stripSessionPrefix(note) {
  return String(note || "")
    .replace(/(?:Đã tập\s+\d+(?:\/\d+)?\s*buổi\s*(?:\|\s*)?)+/gi, "")
    .trim();
}

function uniqueSheetName(ss, base) {
  const clean = String(base || "Hoc Vien").replace(/[\\/?*\[\]:]/g, " ").trim().slice(0, 42) || "Hoc Vien";
  if (!ss.getSheetByName(clean)) return clean;
  for (let i = 2; i < 99; i++) {
    const cand = (clean.slice(0, 38) + " (" + i + ")");
    if (!ss.getSheetByName(cand)) return cand;
  }
  return clean + "_" + Date.now().toString().slice(-4);
}

function findNextMasterRow(master) {
  const last = Math.max(5, master.getLastRow());
  const vals = master.getRange(5, 2, Math.max(1, last - 4), 1).getDisplayValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0] || "").trim() !== "") return 5 + i + 1;
  }
  return 5;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(15000)) {
      return jsonOut({ ok: false, error: "Hệ thống đang đồng bộ từ thiết bị khác, vui lòng thử lại sau vài giây." });
    }
    const payload = JSON.parse(e.postData.contents || "{}");
    if (!verifyToken(payload.token)) {
      return jsonOut({ ok: false, error: "Sai mã khóa bảo mật (Token). Kiểm tra lại trong Cài đặt cầu nối." });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tpl = ss.getSheetByName(TEMPLATE_TAB);
    const master = ss.getSheetByName(MASTER_TAB);
    const measKeys = ["can", "bf", "vai", "nguc", "eo", "bung", "mong", "duiT", "duiP", "tayT", "tayP"];

    if (payload.appBackup) saveChunkedBackup(payload.appBackup);

    const list = Array.isArray(payload.clients) ? payload.clients : [];
    const allSheets = ss.getSheets();

    list.forEach((c, idx) => {
      if (!c || !c.name) return;
      let sh = allSheets.find(s => {
        const n = s.getName();
        if (SKIP_TABS.indexOf(n) >= 0) return false;
        const cName = String(s.getRange("C4").getDisplayValue() || "").trim().toLowerCase();
        return cName === c.name.trim().toLowerCase() || n.toLowerCase() === c.name.trim().toLowerCase();
      });

      if (!sh && tpl) {
        const tabTitle = c.nickname && c.nickname.toLowerCase() !== c.name.toLowerCase()
          ? (c.name.split(/\s+/).slice(-2).join(" ") + " - " + c.nickname).slice(0, 45)
          : c.name.slice(0, 45);
        sh = tpl.copyTo(ss).setName(uniqueSheetName(ss, tabTitle));
        ss.setActiveSheet(sh);
        ss.moveActiveSheet(ss.getSheets().length - 1);
        sh.getRange("C14:I24").clearContent();
        if (master) {
          const nextRow = findNextMasterRow(master);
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
      const cleanHealth = stripSessionPrefix(c.health || "");
      const fullNote = [sessNote, cleanHealth].filter(Boolean).join(" | ");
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

    writeWorkoutSheet(ss, list);
    if (payload.incomeReport) writeIncomeSheet(ss, payload.incomeReport);
    return jsonOut({ ok: true, count: list.length });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

/**
 * QLCN — Google Apps Script cau noi giua trang web congno.click va Google Sheet.
 *
 * CHUC NANG:
 *   1) Nut "Nap du lieu ngay" tu moi thiet bi:
 *      GET ?action=trigger&token=...&who=...
 *      -> ghi timestamp ISO vao SyncTrigger!A1
 *      (watch_sync.py tren may chu quet o nay moi phut roi chay run_daily.sh)
 *
 *   2) Nut "Import thang T" / "Import thang T-" ghi thang len sheet:
 *      POST JSON {token, type:"assignment"|"prevMonth", fileName, importedAt, rows:[[...]]}
 *      -> ghi tab "PhanCong" / "NgayTT_T-" + cap nhat meta o "ImportMeta"!A1
 *      POST {token, type:"clear_assignment"|"clear_prevMonth"} -> xoa tab tuong ung
 *
 *   3) GET ?action=ping&token=... -> kiem tra song
 *
 * CAI DAT (lam 1 lan):
 *   1) Mo Google Sheet QLCN -> Tien ich (Extensions) -> Apps Script
 *   2) Xoa code mau trong Code.gs, dan toan bo file nay vao -> Luu (Ctrl+S)
 *   3) Trien khai (Deploy) -> New deployment -> bam banh rang -> chon "Web app"
 *      - Execute as: Me (tai khoan cua ban)
 *      - Who has access: Anyone
 *      -> Deploy -> copy URL https://script.google.com/macros/s/.../exec
 *   4) Dan URL do vao APPS_SCRIPT_URL trong script.js roi deploy lai web.
 *
 * Neu doi SECRET_TOKEN o day thi doi SHEET_API_TOKEN trong script.js cho giong.
 */

const SECRET_TOKEN = "qlcn-sync-2026";
const SHEET_ID = "1W2JbsnZr3fJTihZMro70HMhUWm1cYYSt5s26MVdwSHc";
const TABS = {
    assignment: "PhanCong",
    prevMonth: "NgayTT_T-",
    meta: "ImportMeta",
    trigger: "SyncTrigger",
};
const HEADERS = {
    assignment: ["Số HĐ", "Nhân viên thu", "Nhân sự DVKH", "Ngày thanh toán T-"],
    prevMonth: ["Số HĐ", "Ngày thanh toán T-"],
};

function out(payload) {
    return ContentService
        .createTextOutput(JSON.stringify(payload))
        .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreate(ss, name) {
    return ss.getSheetByName(name) || ss.insertSheet(name);
}

function writeMeta(ss, key, value) {
    const ws = getOrCreate(ss, TABS.meta);
    let meta = {};
    try {
        meta = JSON.parse(ws.getRange("A1").getValue() || "{}");
    } catch (e) {
        meta = {};
    }
    if (value) meta[key] = value; else delete meta[key];
    ws.getRange("A1").setValue(JSON.stringify(meta));
}

function okToken(source) {
    return source && source.token === SECRET_TOKEN;
}

function doGet(e) {
    const p = (e && e.parameter) || {};
    if (!okToken(p)) return out({ ok: false, error: "sai token" });
    if (p.action === "ping") return out({ ok: true, now: new Date().toISOString() });
    if (p.action === "trigger") {
        const ss = SpreadsheetApp.openById(SHEET_ID);
        const ws = getOrCreate(ss, TABS.trigger);
        ws.getRange("A1").setValue(new Date().toISOString());
        return out({ ok: true, action: "trigger", who: p.who || "" });
    }
    return out({ ok: false, error: "action khong hop le" });
}

function doPost(e) {
    let body;
    try {
        body = JSON.parse(e.postData.contents);
    } catch (err) {
        return out({ ok: false, error: "body khong phai JSON" });
    }
    if (!okToken(body)) return out({ ok: false, error: "sai token" });

    const ss = SpreadsheetApp.openById(SHEET_ID);
    const type = body.type;

    if (type === "assignment" || type === "prevMonth") {
        const headers = HEADERS[type];
        const rows = Array.isArray(body.rows) ? body.rows : [];
        const ws = getOrCreate(ss, TABS[type]);
        ws.clearContents();
        ws.getRange(1, 1, 1, headers.length).setValues([headers]);
        if (rows.length) {
            ws.getRange(2, 1, rows.length, headers.length).setValues(rows);
        }
        writeMeta(ss, type, {
            fileName: body.fileName || "",
            importedAt: body.importedAt || new Date().toISOString(),
            total: rows.length,
        });
        return out({ ok: true, type: type, written: rows.length });
    }

    if (type === "clear_assignment" || type === "clear_prevMonth") {
        const key = type === "clear_assignment" ? "assignment" : "prevMonth";
        getOrCreate(ss, TABS[key]).clearContents();
        writeMeta(ss, key, null);
        return out({ ok: true, cleared: key });
    }

    return out({ ok: false, error: "type khong hop le" });
}

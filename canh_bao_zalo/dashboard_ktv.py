"""Tao dashboard 16 KTV (lich truc, ton ca, KPI) thanh 1 file HTML.

Nguon du lieu:
- ho.mypt.vn (qua Chrome bot, cong CDP 9333): danh sach nhan vien + diem danh thang hien tai.
- inside.fpt.net > Ton giam sat (ton ca; du phong: Downloads/bao_cao_chi_tiet_ton__YYYY-MM-DD.xlsx),
- Thu muc Downloads: lich truc*.xls(x),
  Chi so do*.xlsx / bao cao SOC*.xlsx (checklist >= 24h).
  inside.fpt.net > Bao cao > Bao tri (checklist lap lan 2 / lan 3 trong thang).
- fox-erp.fpt.net > Quan ly vat tu thu hoi > Bao cao chung > TIN/PNC (thu hoi thiet bi thang truoc + thang nay, 1 lan/ngay).
Chi tieu KPI doc tu kpi.json (tu tao neu chua co).
"""
import csv, datetime, glob, gzip, json, math, os, re, sys, unicodedata, urllib.parse, urllib.request

BASE = os.path.dirname(os.path.abspath(__file__))
DL_DIR = os.environ.get("DL_DIR", os.path.join(os.path.expanduser("~"), "Downloads"))
OUT_FILE = os.environ.get("OUT_FILE", os.path.join(BASE, "dashboard_ktv.html"))
KTV_FILE = os.path.join(BASE, "ktv.csv")
KPI_FILE = os.path.join(BASE, "kpi.json")
MYPT_CACHE = os.path.join(BASE, "mypt_cache.json")
CDP_URL = "http://127.0.0.1:9333"
DAILY_HOUR = 8  # gio lay lai cac bao cao moi ngay 1 lan (thu hoi, thu bill, thanh toan cuoc); trung voi tac vu Dashboard16KTV_8h
DEPART = os.environ.get("MYPT_DEPART", "PKHAUSR1")
API = "https://apis.fpt.vn"

DEFAULT_KPI = {
    "ngay_cong_chuan_thang": 26,
    "gio_vao_ca": "08:00",
    "dung_gio_min_pct": 95,
    "ton_ca_max": 6,
    "qua_hen_max": 0,
    "checklist24_max": 0,
    "checklist_lap_max": 0,
    "doi_truong": "Lê Đình Lâm",
    "kpi_thang_truoc_den_ngay": 5,
}

# Bang KPI "BÁO CÁO CHỈ SỐ SỨC KHỎE | CHI TIẾT NHÂN VIÊN" (Power BI Sức khỏe chi nhánh tren ho.mypt.vn)
PBI_URL = "https://wabi-south-east-asia-api.analysis.windows.net/public/reports/querydata?synchronous=true"
PBI_QUERY = os.path.join(BASE, "pbi_suckhoe_query.json")
PBI_CACHE = os.path.join(BASE, "pbi_cache.json")
# (ten, measure, so sanh, nguong, dinh dang)
KPI_DEFS = [
    ("% Đúng hẹn", "measure.% ontime", ">=", 0.95, "pct"),
    ("TGXL TK", "measure.TGXLTB TK", "<=", 18, "h"),
    ("TGXL BT", "measure.TGXLTB BT", "<=", 8, "h"),
    ("% CLL", "measure.% CLL2", "<=", 0.085, "pct"),
    ("CSAT 1,2 CLDV", "measure.%csat12_lan2", "<=", 0.03, "pct"),
    ("NSLĐ", "measure.1 NSLĐ", ">=", 7, "num"),
    ("% Rời mạng", "measure.%RM_nv", "<=", 0.006, "pct"),
]


def log(msg):
    print(f"[{datetime.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}", flush=True)


def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", s).strip()


def load_ktv():
    with open(KTV_FILE, encoding="utf-8-sig") as f:
        return [{"code": r["ma_nv"].strip().zfill(8), "name": r["ho_ten"].strip(), "phone": r["dien_thoai"].strip()}
                for r in csv.DictReader(f) if r.get("ma_nv")]


def load_kpi():
    kpi = dict(DEFAULT_KPI)
    if os.path.exists(KPI_FILE):
        with open(KPI_FILE, encoding="utf-8") as f:
            kpi.update(json.load(f))
    else:
        with open(KPI_FILE, "w", encoding="utf-8") as f:
            json.dump(kpi, f, ensure_ascii=False, indent=2)
    return kpi


# ---------- ho.mypt.vn ----------

def sanitize_mypt(raw):
    """Chi giu truong can thiet, bo thong tin ca nhan nhay cam (CMND, luong, ngan hang...)."""
    emp = {}
    for e in raw["emp"]["data"]["data"]:
        local = (e.get("email") or "").split("@")[0]
        acc = "KHA01." + local.split(".", 1)[1].upper() if "." in local else ""
        emp[e["code"]] = {"name": e.get("name"), "job": e.get("jobTitle"), "acc": acc}
    checkin = []
    for c in raw["checkin"]["data"]["data"]:
        checkin.append({"code": c["code"], "date": c["checkinDate"], "time": c.get("checkinTime"),
                        "sheet": c.get("sheetTime"), "factor": c.get("workdayFactor"),
                        "ok": c.get("checkinSuccess") == "OK", "block": c.get("blockName"), "acc": c.get("accountNameMBN")})
        if c.get("accountNameMBN") and c["code"] in emp:
            emp[c["code"]]["acc"] = c["accountNameMBN"].upper()
    return {"emp": emp, "checkin": checkin, "fetched_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M")}


def fetch_mypt_raw():
    from playwright.sync_api import sync_playwright
    today = datetime.date.today()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        pg = next((x for x in ctx.pages if "ho.mypt.vn" in x.url), None)
        own = pg is None
        if own:
            pg = ctx.new_page()
        hdr = {}

        def on_req(r):
            if "emp-info" in r.url and not hdr:
                hdr.update({k: v for k, v in r.headers.items() if k.lower() in ("authorization", "content-type")})
        pg.on("request", on_req)
        pg.goto("https://ho.mypt.vn/api/auth/nhansu/emp", wait_until="networkidle", timeout=60000)
        if "login" in pg.url:
            raise RuntimeError("ho.mypt.vn chua dang nhap trong Chrome bot")
        pg.wait_for_timeout(2000)
        pg.locator("button", has_text="Xem").first.click(timeout=15000, force=True)
        for _ in range(20):
            if hdr:
                break
            pg.wait_for_timeout(500)
        if not hdr:
            raise RuntimeError("Khong lay duoc token ho.mypt.vn")

        def post(path, body):
            r = pg.request.post(API + path, data=json.dumps(body), headers=hdr, timeout=60000)
            return r.json()
        raw = {
            "emp": post("/mypt-ho-profile-api/emp-info?page=1&perPage=1000",
                        {"childDepart": [DEPART], "statusWork": [1], "show": "EN"}),
            "checkin": post("/mypt-ho-checkin-api/get-info-checkin?page=1&perPage=20000",
                            {"dateStart": str(today.replace(day=1)), "dateEnd": str(today),
                             "childDepart": [DEPART], "result": [], "show": "EN"}),
        }
        if own:
            pg.close()
        return raw


LICHTRUC_CACHE = os.path.join(BASE, "lichtruc_cache.json")
LICHTRUC_URL = "http://partner.fpt.net/optimal-assign/employeemanagement/divisionthejob"

def fetch_lichtruc_raw():
    """Lich truc thang hien tai tu partner.fpt.net (can phien inside.fpt.net trong Chrome bot)."""
    from playwright.sync_api import sync_playwright
    today = datetime.date.today()
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        # Mo lai "Lich truc" tu menu inside.fpt.net de lam moi phien partner.fpt.net (het han sau vai phut)
        left = next((f for pg in ctx.pages for f in pg.frames if "left.asp" in f.url.lower()), None)
        if left:
            try:
                left.locator("a", has_text="Lịch trực").first.dispatch_event("click")
                left.page.wait_for_timeout(6000)
            except Exception as e:
                log(f"[LOI] mo menu Lich truc: {e}")
        fr = next((f for pg in ctx.pages for f in pg.frames if "divisionthejob" in f.url.lower()), None)
        own = None
        if fr is None:
            own = ctx.new_page()
            own.goto(LICHTRUC_URL, wait_until="networkidle", timeout=60000)
            fr = own.main_frame
            if "divisionthejob" not in fr.url.lower():
                own.close()
                raise RuntimeError("chua dang nhap inside.fpt.net / partner.fpt.net trong Chrome bot")
        # Goi API truc tiep bi Chrome chan, nen bam nut "Xem bao cao" cua trang va doc response
        today = datetime.date.today()

        def this_month(route):
            dj = json.loads(urllib.parse.parse_qs(route.request.post_data or "").get("dataJson", ["{}"])[0])
            dj.update(Months=str(today.month), Years=str(today.year))
            route.continue_(post_data="dataJson=" + urllib.parse.quote(json.dumps(dj, ensure_ascii=False)))

        pat = "**/*handler=ViewDivisionthejobs*"
        fr.page.route(pat, this_month)
        try:
            with fr.page.expect_response(lambda r: "handler=ViewDivisionthejobs" in r.url, timeout=60000) as info:
                fr.get_by_text("Xem báo cáo", exact=True).first.click(timeout=15000)
        finally:
            fr.page.unroute(pat, this_month)
        resp = info.value
        st, body = resp.status, resp.text()
        if own:
            own.close()
        if st != 200:
            raise RuntimeError(f"lich truc HTTP {st}")
        rows = json.loads(body)
        return [{k: v for k, v in r.items() if k.startswith("Day") or k in ("CodeStaff", "NameStaff", "SubTeam", "TotalDay", "Months", "Years")}
                for r in rows]


def get_lichtruc():
    try:
        rows = fetch_lichtruc_raw()
        data = {"rows": rows, "fetched_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
                "month": datetime.date.today().month}
        with open(LICHTRUC_CACHE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        return data, None
    except Exception as e:
        log(f"[LOI] lich truc: {e}")
        if os.path.exists(LICHTRUC_CACHE):
            with open(LICHTRUC_CACHE, encoding="utf-8") as f:
                data = json.load(f)
            if data.get("month") == datetime.date.today().month:
                return data, f"Không lấy được lịch trực mới ({e}). Đang dùng lịch trực lúc {data.get('fetched_at')}."
        return None, f"Không lấy được lịch trực từ partner.fpt.net ({e}); dùng file lịch trực trong Downloads nếu có."


def dsr_rows(data):
    """Giai nen ket qua querydata (DSR) cua Power BI thanh list dict {ten cot: gia tri}."""
    names = {x["Value"]: x["Name"] for x in data["descriptor"]["Select"]}
    ds = data["dsr"]["DS"][0]
    vd = ds.get("ValueDicts", {})
    schema, prev, out = {}, {}, []

    def walk(key, rows, ctx):
        for row in rows:
            if "S" in row:
                schema[key] = row["S"]
                prev[key] = [None] * len(row["S"])
            cols, vals = schema[key], []
            it = iter(row.get("C", []))
            rep, nul = row.get("R", 0), row.get("Ø", 0)
            for i, col in enumerate(cols):
                if rep >> i & 1:
                    v = prev[key][i]
                elif nul >> i & 1:
                    v = None
                else:
                    v = next(it) if "C" in row else row.get(col["N"])
                    if col.get("DN") and isinstance(v, int):
                        v = vd[col["DN"]][v]
                vals.append(v)
            prev[key] = vals
            nctx = dict(ctx, **{names.get(c["N"], c["N"]): v for c, v in zip(cols, vals)})
            subs = [(k, v) for m in row.get("M", []) for k, v in m.items() if k.startswith("DM")]
            if subs:
                for k, v in subs:
                    walk(k, v, nctx)
            else:
                out.append(nctx)

    for ph in ds["PH"]:
        for k, v in ph.items():
            walk(k, v, {})
    return out


def fetch_pbi_raw(captain, year, month):
    with open(PBI_QUERY, encoding="utf-8") as f:
        q = json.load(f)
    where = q["queries"][0]["Query"]["Commands"][0]["SemanticQueryDataShapeCommand"]["Query"]["Where"]
    for w in where:
        cond = w["Condition"].get("In")
        if not cond:
            continue
        props = [e["Column"]["Property"] for e in cond["Expressions"]]
        if props == ["captain_full_name"]:
            cond["Values"] = [[{"Literal": {"Value": "'%s'" % captain.replace("'", "''")}}]]
        elif props == ["Nam_quy", "month"]:
            cond["Values"] = [[{"Literal": {"Value": f"'{year}-Q{(month - 1) // 3 + 1}'"}}, {"Literal": {"Value": f"{month}L"}}]]
    key = os.environ.get("PBI_KEY") or load_kpi().get("pbi_key")
    if not key:
        raise RuntimeError("chưa khai báo pbi_key trong kpi.json")
    req = urllib.request.Request(PBI_URL, data=json.dumps(q, ensure_ascii=False).encode(),
                                 headers={"X-PowerBI-ResourceKey": key, "Content-Type": "application/json;charset=UTF-8"})
    raw = urllib.request.urlopen(req, timeout=90).read()
    if raw[:2] == b"\x1f\x8b":
        raw = gzip.decompress(raw)
    data = json.loads(raw)["results"][0]["result"]["data"]
    res = {}
    for r in dsr_rows(data):
        code = str(r.get("Dim_captain.emp_code") or "").zfill(8)
        res[code] = {k: (float(v) if isinstance(v, str) and re.fullmatch(r"-?[\d.]+(E-?\d+)?", v) else v) for k, v in r.items()}
    return res


def get_pbi(captain):
    today = datetime.date.today()
    try:
        # dau thang so thang moi chua co / chua on dinh: hien KPI thang truoc den het ngay `hold`
        hold = int(load_kpi().get("kpi_thang_truoc_den_ngay") or 0)
        rows = fetch_pbi_raw(captain, today.year, today.month) if today.day > hold else None
        if not rows:
            prev = today.replace(day=1) - datetime.timedelta(days=1)
            rows = fetch_pbi_raw(captain, prev.year, prev.month)
            if not rows:
                raise RuntimeError(f"không có dòng nào cho đội trưởng {captain}")
            why = (f"Đến hết ngày {hold:02d}/{today.month:02d}" if today.day <= hold
                   else f"Power BI chưa có KPI tháng {today.month}/{today.year}")
            data = {"rows": rows, "fetched_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
                    "month": prev.month, "year": prev.year, "captain": captain}
            with open(PBI_CACHE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False)
            return data, f"{why}: đang hiện KPI tháng {prev.month}/{prev.year}."
        data = {"rows": rows, "fetched_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
                "month": today.month, "year": today.year, "captain": captain}
        with open(PBI_CACHE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        return data, None
    except Exception as e:
        log(f"[LOI] power bi: {e}")
        if os.path.exists(PBI_CACHE):
            with open(PBI_CACHE, encoding="utf-8") as f:
                data = json.load(f)
            prev = today.replace(day=1) - datetime.timedelta(days=1)
            if data.get("captain") == captain and (data.get("month"), data.get("year")) in (
                    (today.month, today.year), (prev.month, prev.year)):
                return data, (f"Không lấy được KPI Power BI mới ({e}). "
                              f"Đang dùng KPI tháng {data['month']}/{data['year']} lúc {data.get('fetched_at')}.")
        return None, f"Không lấy được KPI từ Power BI Sức khỏe chi nhánh ({e})."


def fmt_kpi(v, kind):
    if v is None:
        return "-"
    return f"{v * 100:.2f}%" if kind == "pct" else f"{v:.2f}"


def get_mypt():
    src = os.environ.get("MYPT_JSON")
    try:
        if src:
            with open(src, encoding="utf-8") as f:
                data = sanitize_mypt(json.load(f))
        else:
            data = sanitize_mypt(fetch_mypt_raw())
        with open(MYPT_CACHE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        return data, None
    except Exception as e:
        log(f"[LOI] mypt: {e}")
        if os.path.exists(MYPT_CACHE):
            with open(MYPT_CACHE, encoding="utf-8") as f:
                data = json.load(f)
            return data, f"Không lấy được dữ liệu ho.mypt.vn ({e}). Đang dùng dữ liệu lúc {data.get('fetched_at')}."
        return {"emp": {}, "checkin": [], "fetched_at": None}, f"Không lấy được dữ liệu ho.mypt.vn: {e}"


# ---------- Excel ----------

def read_sheets(path):
    """Tra ve {ten_sheet: [dict theo dong tieu de dau tien]}."""
    out = {}
    if path.lower().endswith(".xls"):
        import xlrd
        wb = xlrd.open_workbook(path)
        for sh in wb.sheets():
            rows = [sh.row_values(i) for i in range(sh.nrows)]
            out[sh.name.strip()] = rows
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            out[ws.title.strip()] = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    res = {}
    for name, rows in out.items():
        rows = [r for r in rows if any(v not in (None, "") for v in r)]
        if not rows:
            res[name] = []
            continue
        hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
        res[name] = [{hdr[i]: r[i] for i in range(min(len(hdr), len(r))) if hdr[i]} for r in rows[1:]]
    return res


def to_dt(v):
    if isinstance(v, datetime.datetime):
        return v
    s = str(v or "").strip()
    for fmt in ("%d-%m-%Y %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def fmt_dt(d):
    return d.strftime("%d/%m %H:%M") if d else ""


TON_CACHE = os.path.join(BASE, "ton_cache.json")
TON_DETAIL_API = "/optimal-assign/report-pctu/Monitor/MonitorReport/MonitorOfDetailVer2?handler=GetDataMonitorOfDetail"
_SLOTS = [("06:00", "08:00"), ("08:00", "10:00"), ("10:00", "12:00"), ("12:00", "13:30"), ("13:30", "15:30"),
          ("15:30", "17:30"), ("17:30", "19:30"), ("19:30", "21:30"), ("21:30", "23:30")]
_ALLDAY = ("08:00", "17:30")
# cot khung gio cua bang chi tiet Ton giam sat -> (loai ca, khung gio hen)
# Cac danh sach "da phan cong" tren Ton giam sat: (nhan, Type, Net, Box, Vat, Log, Camera, Reason).
# Dong dau la tong TK + BT; cac dong sau la tac vu khac hien tren lich (khong gom thu hoi thiet bi).
TON_LISTS = [(None, "3", 0, 0, 0, 0, 0, 55), ("Camera TK", "1", 1, 0, 0, 0, 1, 6), ("Camera BT", "2", 0, 1, 0, 0, 1, 6),
             ("Camera SME TK", "1", 1, 0, 0, 0, 2, 6), ("Camera SME BT", "2", 0, 1, 0, 0, 2, 6),
             ("CSCĐ", "2", 0, 0, 0, 1, 0, 6), ("Wifi marketing", "5", 1, 0, 0, 0, 0, 6),
             ("Cắt CĐĐ", "5", 0, 0, 1, 0, 0, 6), ("Sự cố", "2", 0, 0, 1, 0, 0, 7)]
TON_SLOTS = {"TIMEZONETKNEW19": ("TK", _ALLDAY), "TIMEZONEBTALLDAYVAT": ("BT Vật lý", _ALLDAY),
             "TIMEZONEBTALLDAYLOG": ("BT Logic", _ALLDAY)}
for _i, _s in enumerate(_SLOTS):
    TON_SLOTS[f"TIMEZONETKNEW{_i + 1}"] = ("TK NET", _s)
    TON_SLOTS[f"TIMEZONETKNEW{_i + 10}"] = ("TK BOX", _s)
    TON_SLOTS[f"TIMEZONEBTNEW{_i + 1}"] = ("BT Vật lý", _s)
    TON_SLOTS[f"TIMEZONEBTNEW{_i + 10}"] = ("BT Logic", _s)


def fetch_ton_raw():
    """Danh sach ca da phan cong (ton) tu inside.fpt.net > Ton giam sat (can phien inside trong Chrome bot)."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        left = next((f for pg in ctx.pages for f in pg.frames if "left.asp" in f.url.lower()), None)
        if left is None:
            raise RuntimeError("chưa đăng nhập inside.fpt.net trong Chrome bot")
        pg = left.page
        # muc menu co the dang bi thu gon nen khong click() duoc; kich hoat onclick truc tiep
        left.get_by_text("Tồn giám sát", exact=True).first.dispatch_event("click")
        pg.wait_for_timeout(4000)  # cho khung cu (neu co) tai lai xong
        for _ in range(30):
            fr = next((f for f in pg.frames if "mainmonitor" in f.url.lower()), None)
            if fr and fr.get_by_text("Xem báo cáo", exact=True).count():
                break
            pg.wait_for_timeout(1000)
        else:
            raise RuntimeError("không mở được trang Tồn giám sát")
        with pg.expect_response(lambda r: "handler=ISMonitorIndex" in r.url, timeout=90000) as info:
            fr.get_by_text("Xem báo cáo", exact=True).first.click(timeout=15000)
        main = info.value
        summary = (main.json() or {}).get("Data") or []
        if main.status != 200 or not summary:
            raise RuntimeError(f"Tồn giám sát HTTP {main.status}, không có dữ liệu")
        filt = json.loads(urllib.parse.parse_qs(main.request.post_data or "")["dataJson"][0])
        tail_ids = ("Number_Contract", "DateSearch")
        sub = summary[0]["SubParentDescVN"].replace("Vùng", "Vung")
        rows, seen = [], set()
        for label, typ, net, box, vat, log_, cam, reason in TON_LISTS:
            detail = [{"id": k, "value": [v], "namepar": "@" + k} for k, v in [
                ("Type", typ), ("Status", "1"), ("SmallSubParentDesc", sub), ("SmallPartner", None),
                ("SmallBlock", None), ("SmallEmployee", None), ("Net", net), ("Box", box), ("Vat", vat),
                ("Log", log_), ("Camera", cam), ("Reason", reason)]]
            data = [f for f in filt if f["id"] not in tail_ids] + detail + [f for f in filt if f["id"] in tail_ids]
            res = fr.evaluate("""([url, d]) => new Promise(ok => $.ajax({
                url: url, data: {dataJson: JSON.stringify(d)}, type: 'POST',
                beforeSend: x => x.setRequestHeader('XSRF-TOKEN', $('input:hidden[name="__RequestVerificationToken"]').val()),
                success: ok, error: x => ok({Status: false, http: x.status})}))""", [TON_DETAIL_API, data])
            if not res or not res.get("Status"):
                raise RuntimeError(f"chi tiết Tồn giám sát lỗi (HTTP {(res or {}).get('http')})")
            part = res.get("Data") or []
            part = (json.loads(part) or []) if isinstance(part, str) else part
            new = [r for r in part if (r.get("OBJID"), r.get("Employee")) not in seen]
            seen.update((r.get("OBJID"), r.get("Employee")) for r in new)
            rows += [dict(r, _kind=label) for r in new] if label else new
        return rows


def ton_item(r, now):
    key = next((k for k in TON_SLOTS if r.get(k)), None)
    if key:
        kind, slot = TON_SLOTS[key]
        hd = str(r[key])
        kind = r.get("_kind") or kind
    else:
        kind, slot, hd = {1: "TK", 2: "BT"}.get(r.get("COLOR"), ""), None, str(r.get("TIMEZONENA") or "")
    try:
        day = datetime.datetime.fromisoformat(str(r.get("Appointmentdate") or ""))
    except ValueError:
        day = None
    start = end = None
    if day and slot:
        start, end = (datetime.datetime.combine(day.date(), datetime.time(*map(int, t.split(":")))) for t in slot)
    elif day:
        start, end = day, day + datetime.timedelta(days=1)
    if start and slot:
        xanh = f"{start:%d/%m} {slot[0]} - {slot[1]}"
    else:
        xanh = f"{start:%d/%m}" if start else "Chưa hẹn"
    red = r.get("ISBLUE") in (0, 2, 3)
    return {"hd": hd, "kh": "", "status": "", "type": kind, "xanh": xanh, "do": "Có" if red else "",
            "xanh_ts": start.isoformat() if start else "", "late": bool(end and end < now), "red": red,
            "note": str(r.get("LOYALTY") or "")}


def get_ton_live(acc_to_code):
    """(current, trend, meta, warn) tu inside.fpt.net; current=None neu khong lay duoc va khong co cache hom nay."""
    today = str(datetime.date.today())
    cache = {}
    if os.path.exists(TON_CACHE):
        try:
            with open(TON_CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    trend, warn = cache.get("trend") or {}, None
    try:
        rows = fetch_ton_raw()
        now = datetime.datetime.now()
        current = {}
        for r in rows:
            acc = str(r.get("Employee") or "").strip().upper()
            code = acc_to_code.get(acc) or acc_to_code.get(acc.split(".")[-1])
            if code:
                current.setdefault(code, []).append(ton_item(r, now))
        trend[today] = {c: len(v) for c, v in current.items()}
        trend = dict(sorted(trend.items())[-60:])
        cache = {"date": today, "fetched_at": now.strftime("%d/%m/%Y %H:%M"), "current": current, "trend": trend}
        tmp = TON_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, TON_CACHE)
    except Exception as e:
        log(f"[LOI] ton giam sat: {e}")
        if cache.get("date") != today:
            return None, trend, None, f"Không lấy được tồn ca từ inside.fpt.net ({e})."
        current = cache["current"]
        warn = f"Không lấy được tồn ca mới từ inside.fpt.net ({e}). Đang dùng số liệu lúc {cache.get('fetched_at')}."
    for lst in current.values():
        lst.sort(key=lambda x: (not x["late"], x["xanh_ts"] or "9"))
    meta = {"date": today, "file": "inside.fpt.net · Tồn giám sát", "exported": cache["fetched_at"], "live": True,
            "cached": warn is not None}
    return current, trend, meta, warn


def ton_files():
    """{ngay: duong_dan} - moi ngay lay file lon nhat (ban day du)."""
    best = {}
    for f in glob.glob(os.path.join(DL_DIR, "bao_cao_chi_tiet_ton__*.xlsx")):
        m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(f))
        if not m:
            continue
        d = m.group(1)
        if d not in best or os.path.getsize(f) > os.path.getsize(best[d]):
            best[d] = f
    return dict(sorted(best.items()))


def latest(patterns):
    files = [f for p in patterns for f in glob.glob(os.path.join(DL_DIR, p))]
    return max(files, key=os.path.getmtime) if files else None


SHIFT_DAY = {"CA1": 1, "CA2": 1, "CA3": 1, "S": 0.5, "C": 0.5, "T": 0.5}

DONE_STATUS = {"da xu ly dang theo doi"}


CLL_CACHE = os.path.join(BASE, "cll_cache.json")
CLL_API = "/report/MaintanFinish/RepeatSameCause/Views/PageDetail?handler=LoadRepeatSameCauseDetail"


def fetch_cll_raw(day):
    """{2: [...], 3: [...]}: chi tiet checklist lap lan 2 / lan 3 tu dau thang, tu inside.fpt.net > Bao cao > Bao tri
    > 'Checklist lap cung nguyen nhan trong 30 ngay'."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        left = next((f for pg in ctx.pages for f in pg.frames if "left.asp" in f.url.lower()), None)
        if left is None:
            raise RuntimeError("chưa đăng nhập inside.fpt.net trong Chrome bot")
        pg = left.page
        left.locator("a[onclick*='partner.fpt.net/report/mainpages']").first.dispatch_event("click")
        pg.wait_for_timeout(4000)
        for _ in range(30):
            fr = next((f for f in pg.frames if "report/mainpages" in f.url.lower()), None)
            if fr and fr.locator("#GS_cbbAreas option").count() and fr.locator("input[name=__RequestVerificationToken]").count():
                break
            pg.wait_for_timeout(1000)
        else:
            raise RuntimeError("không mở được trang Báo cáo")
        area, loc = fr.evaluate("[$('#GS_cbbAreas option').first().val(), $('#GS_cbbRegion option').first().val()]")
        base = {
            "SubParentDesc": area, "Location": loc, "BranchCode": "", "Partner": "", "District": "", "Block": "",
            "Employee": "", "CheckListCenter": "1", "FromDateDw": day.strftime("01/%m/%Y"), "SUPPORTONLINE": "2",
            "StatusDw": "0", "CheckListDw": "2", "ToDateDw": day.strftime("%d/%m/%Y 23:59:59"),
            "CL_CheckListpartner": "1", "InitStatus": "", "FNDw": "", "UrgentDw": "", "Employment": "1",
            "CusTypeSI": "", "IsInfDw": "", "IsVipDw": "", "LoyaltySelect": "", "LOCALTYPE": "", "ViewBytimeDw": "3",
            "Contract": "", "SSOURCECL": "", "ReportSelect": "5", "ReportSelect_Punctually": "0", "CREATEBY": "1",
            "SUBPARENTDESCDETAIL": area, "PARTNERDETAIL": "", "Reason": "",
        }
        out = {}
        for typ in (2, 3):
            res = fr.evaluate("""([url, d]) => new Promise(ok => $.ajax({
                url: url, data: {dataJson: JSON.stringify(d)}, type: 'POST',
                beforeSend: x => x.setRequestHeader('XSRF-TOKEN', $('input:hidden[name="__RequestVerificationToken"]').val()),
                success: ok, error: x => ok('HTTP ' + x.status)}))""", [CLL_API, dict(base, TYPE=str(typ))])
            if res is None or (isinstance(res, str) and res.strip().strip('"') in ("", "no_data_found")):
                res = []
            try:
                rows = json.loads(res) if isinstance(res, str) else res
            except ValueError:
                raise RuntimeError(f"báo cáo checklist lặp trả về: {str(res)[:80]}")
            if rows is None:
                rows = []
            if not isinstance(rows, list):
                raise RuntimeError(f"báo cáo checklist lặp trả về: {str(rows)[:80]}")
            out[typ] = rows
        return out


def get_cll(acc_to_code):
    """({ma_nv: {"lap2": n, "lap3": n}}, meta, warn): so checklist lap lan 2 / lan 3 trong thang cua tung KTV."""
    today = datetime.date.today()
    cache, warn = {}, None
    if os.path.exists(CLL_CACHE):
        try:
            with open(CLL_CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    try:
        raw = fetch_cll_raw(today)
        counts = {}
        for typ, rows in raw.items():
            for r in rows:
                acc = str(r.get("ACCOUNTEMP") or "").strip().upper()
                code = acc_to_code.get(acc) or acc_to_code.get(acc.split(".")[-1])
                if code:
                    d = counts.setdefault(code, {"lap2": 0, "lap3": 0, "hd2": [], "hd3": []})
                    d[f"lap{typ}"] += 1
                    d[f"hd{typ}"].append(str(r.get("CONTRACT") or ""))
        cache = {"month": today.strftime("%m/%Y"), "fetched_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
                 "counts": counts}
        tmp = CLL_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, CLL_CACHE)
    except Exception as e:
        log(f"[LOI] checklist lap: {e}")
        if cache.get("month") != today.strftime("%m/%Y"):
            return {}, None, f"Không lấy được checklist lặp từ inside.fpt.net ({e})."
        warn = f"Không lấy được checklist lặp mới từ inside.fpt.net ({e}). Đang dùng số liệu lúc {cache.get('fetched_at')}."
    meta = {"file": "inside.fpt.net · Báo cáo bảo trì · Checklist lặp cùng nguyên nhân trong 30 ngày",
            "date": cache["fetched_at"], "range": f"01/{cache['month']} đến nay"}
    return cache["counts"], meta, warn

TH_CACHE = os.path.join(BASE, "thuhoi_cache.json")
TH_URL = "https://fox-erp.fpt.net/resource/recall/general-report"
TH_APP = "https://fox-erp.fpt.net/app/supply-chain"
TH_FILTER = [("Vùng", "06.Khánh Hòa"), ("Tỉnh", "Khánh Hòa"), ("Đối tác", "Phuong Nam KHA-01"), ("Quản lý KPI", "Có")]
TH_LY_DO = ["Bùng cước", "Thanh lý hợp đồng tại quầy", "Thanh lý hợp đồng tại nhà"]
# Chi tinh thiet bi co MAC (modem, box, camera). Modem quang khong thuoc chung loai nao trong o loc nen khong loc thang duoc:
# lay tong roi tru bang cua cac chung loai khong co MAC (bo thiet bi ten co "modem", vd "Modem khac" trong nhom Khac).
TH_KHONG_MAC = ["Converter", "Nguồn", "Khác"]
TH_TABLE = """() => [...document.querySelectorAll('table')].filter(t => t.getBoundingClientRect().width > 0)
    .flatMap(t => [...t.rows].map(r => [...r.cells].map(c => c.innerText.trim().replace(/\\s+/g, ' '))))"""


def fetch_thuhoi_raw(ranges, chung_loai=None):
    """[[dong bang], ...] cho tung khoang (tu, den): fox-erp.fpt.net > Quan ly vat tu thu hoi > Bao cao chung > tab TIN/PNC.
    Trang la Blazor Server (khong co API) nen phai thao tac tren giao dien."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        pg = ctx.new_page()
        try:
            # mo thang TH_URL thi bi day ve trang chu: phai vao ung dung roi doi khung noi dung sang bao cao
            pg.goto(TH_APP, wait_until="domcontentloaded", timeout=60000)
            menu = pg.get_by_text("Quản lý vật tư thu hồi", exact=True).first
            try:
                menu.wait_for(state="visible", timeout=60000)
            except Exception:
                raise RuntimeError("chưa đăng nhập fox-erp.fpt.net trong Chrome bot")

            def field(label):
                return fr.locator(".rz-form-field", has=fr.locator("label", has_text=label)).first

            # Moi muc menu mo trong 1 iframe rieng (cac iframe khac bi an): bam menu roi lay iframe cua bao cao
            fr = None
            try:
                menu.click()
                pg.wait_for_timeout(2000)
                pg.get_by_text("Báo cáo chung", exact=True).first.click()
                ifr = pg.locator('iframe[src*="recall/general-report"]').first
                ifr.wait_for(state="attached", timeout=30000)
                fr = ifr.element_handle().content_frame()
                field("Vùng").wait_for(state="visible", timeout=60000)
            except Exception:
                fr = next((x for x in pg.frames if "fox-erp.fpt.net/resource/" in x.url), None)
                if fr is None:
                    raise RuntimeError("không mở được báo cáo thu hồi trên fox-erp.fpt.net")
                fr.goto(TH_URL, wait_until="domcontentloaded", timeout=60000)
                try:
                    field("Vùng").wait_for(state="visible", timeout=30000)
                except Exception:
                    raise RuntimeError("không mở được báo cáo thu hồi trên fox-erp.fpt.net")
            pg.wait_for_timeout(3000)

            def is_open(pid):
                return fr.evaluate("id => { const e = document.getElementById('popup-' + id); return !!e && e.getBoundingClientRect().width > 0; }", pid)

            def toggle(d, pid, want):
                for _ in range(4):
                    if is_open(pid) == want:
                        return
                    d.locator(".rz-dropdown-trigger").first.click()
                    pg.wait_for_timeout(1500)
                raise RuntimeError("không mở/đóng được ô lọc báo cáo thu hồi")

            def pick(label, text):
                d = field(label).locator(".rz-dropdown").first
                pid = d.get_attribute("id")
                toggle(d, pid, True)
                pop = fr.locator("#popup-" + pid)
                idx = pop.evaluate("(e, t) => [...e.querySelectorAll('li')].findIndex(l => l.innerText.normalize('NFC').trim() === t)", text)
                if idx < 0:
                    raise RuntimeError(f"ô lọc {label} không có lựa chọn {text}")
                pop.locator("li").nth(idx).click()
                pg.wait_for_timeout(1500)
                if is_open(pid):
                    toggle(d, pid, False)
                for _ in range(10):
                    got = unicodedata.normalize("NFC", d.inner_text()).strip()
                    if got == text:
                        return
                    pg.wait_for_timeout(500)
                raise RuntimeError(f"không chọn được {label} = {text} (đang là '{got}')")

            state_js = """e => [...e.querySelectorAll('li')].map(l => [l.innerText.normalize('NFC').trim(),
                !!l.querySelector('.rz-chkbox-box.rz-state-active, .rz-state-active, [aria-checked=true]')])"""

            def pick_many(label, texts):
                d = field(label).locator(".rz-dropdown").first
                pid = d.get_attribute("id")
                toggle(d, pid, True)
                pop = fr.locator("#popup-" + pid)
                for i, (name, on) in enumerate(pop.evaluate(state_js)):
                    if (name in texts) != on:
                        pop.locator("li").nth(i).click()
                        pg.wait_for_timeout(800)
                got = sorted(n for n, on in pop.evaluate(state_js) if on)
                if is_open(pid):
                    toggle(d, pid, False)
                if got != sorted(texts):
                    raise RuntimeError(f"không chọn được {label} = {', '.join(texts)} (đang là '{', '.join(got)}')")

            def tab(name):
                fr.locator(".rz-tabview-nav li").filter(has_text=name).first.click()
                pg.wait_for_timeout(3000)

            for label, text in TH_FILTER:
                pick(label, text)
            pick_many("Lý do thu hồi", TH_LY_DO)
            if chung_loai:
                pick_many("Chủng loại", chung_loai)
                # bao cao TIN/PNC bo qua o Chung loai, chi loc theo o Thiet bi thu hoi (danh sach da thu theo chung loai)
                d = field("Thiết bị thu hồi").locator(".rz-dropdown").first
                pid = d.get_attribute("id")
                toggle(d, pid, True)
                pop = fr.locator("#popup-" + pid)
                pop.locator(".rz-multiselect-header .rz-chkbox-box").first.click()
                pg.wait_for_timeout(1500)
                q = pop.locator("input:not([type=checkbox])").first
                q.fill("modem")
                pg.wait_for_timeout(1500)
                for i, (name, on) in enumerate(pop.evaluate(state_js)):
                    if on and "modem" in name.lower():
                        pop.locator("li").nth(i).click()
                        pg.wait_for_timeout(800)
                q.fill("")
                pg.wait_for_timeout(1500)
                if is_open(pid):
                    toggle(d, pid, False)
                if not d.inner_text().replace("Thiết bị thu hồi", "").strip():
                    raise RuntimeError("không chọn được Thiết bị thu hồi")
            out = []
            for d1, d2 in ranges:
                for label, val in (("Từ ngày", d1), ("Đến ngày", d2)):
                    inp = field(label).locator("input.rz-inputtext").first
                    inp.click()
                    inp.fill(val)
                    pg.keyboard.press("Tab")
                    pg.wait_for_timeout(1500)
                    if inp.input_value() != val:
                        raise RuntimeError(f"không đặt được {label} = {val}")
                tab("Báo cáo chung")  # doi tab de xoa bang cua lan truoc
                tab("TIN/PNC")
                fr.get_by_role("button", name="Xem danh sách").click()
                rows = []
                for i in range(90):
                    pg.wait_for_timeout(1000)
                    rows = fr.evaluate(TH_TABLE)
                    # bang trong ("No records") hien ngay khi doi tab, chi tin sau 30 giay
                    if any(len(r) == 9 and r[0].startswith("06.") for r in rows) or (i >= 30 and any("No records" in " ".join(r) for r in rows)):
                        break
                else:
                    raise RuntimeError("báo cáo thu hồi không trả kết quả")
                for _ in range(5):
                    n = fr.evaluate("""() => { let n = 0; document.querySelectorAll('tr .rz-row-toggler').forEach(e => {
                        if (e.getBoundingClientRect().width > 0 && /right/.test(e.className)) { e.click(); n++; } }); return n; }""")
                    if not n:
                        break
                    last = -1
                    for _ in range(30):
                        pg.wait_for_timeout(1500)
                        cur = len(fr.evaluate(TH_TABLE))
                        if cur == last:
                            break
                        last = cur
                out.append(fr.evaluate(TH_TABLE))
            return out
        finally:
            pg.close()


def parse_thuhoi(rows):
    """({ACCOUNT: {tong, da, chua, ktc}}, tong doi tac). Da thu hoi = da TH chua nhap kho + da nhap kho."""
    def num(c):
        m = re.match(r"\d+", c.replace(".", ""))
        return int(m.group()) if m else 0
    accs, partner = {}, None
    for r in rows:
        if len(r) != 9 or not re.search(r"\d|^-$", r[8]):
            continue
        d = {"tong": num(r[8]), "da": num(r[6]) + num(r[7]), "chua": num(r[3]), "ktc": num(r[5])}
        if r[1]:
            accs[r[1].upper()] = d
        elif not r[0].startswith("06."):
            partner = d
    if partner and sum(a["tong"] for a in accs.values()) != partner["tong"]:
        raise RuntimeError("bảng thu hồi chưa tải đủ các dòng nhân viên")
    return accs, partner


def fetch_retry(rng, chung_loai=None, tries=3):
    """fetch_thuhoi_raw 1 khoang, thu lai khi trang fox-erp thao tac loi (o loc doi luc khong mo/dong duoc)."""
    for i in range(tries):
        try:
            return fetch_thuhoi_raw(rng, chung_loai)[0]
        except Exception as e:
            if i == tries - 1 or "chưa đăng nhập" in str(e):
                raise
            log(f"thu hoi: lan {i + 1} loi ({str(e).splitlines()[0][:100]}), thu lai")


def tru_thuhoi(accs, partner, accs2, partner2):
    """So thu hoi (accs, partner) tru di bang thiet bi khong co MAC (accs2, partner2)."""
    def tru(x, y):
        d = {k: x[k] - (y or {}).get(k, 0) for k in x}
        if min(d.values()) < 0:
            raise RuntimeError("bảng thiết bị không có MAC lớn hơn bảng tổng")
        return d
    if set(accs2) - set(accs) or (partner2 and not partner):
        raise RuntimeError("bảng thiết bị không có MAC có nhân viên không có trong bảng tổng")
    return {k: tru(v, accs2.get(k)) for k, v in accs.items()}, (tru(partner, partner2) if partner else None)


def get_thuhoi():
    """(cache, warn): so thu hoi thiet bi thang truoc va thang nay theo account; moi ngay lay 1 lan tu DAILY_HOUR gio."""
    now = datetime.datetime.now()
    today = now.date()
    cache, warn = {}, None
    if os.path.exists(TH_CACHE):
        try:
            with open(TH_CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    if cache.get("ly_do") != TH_LY_DO or cache.get("tru_chung_loai") != TH_KHONG_MAC:
        cache = {}
    if cache.get("day") == str(today) or (cache and now.hour < DAILY_HOUR):
        return cache, None
    prev_end = today.replace(day=1) - datetime.timedelta(days=1)
    spans = [(prev_end.replace(day=1), prev_end), (today.replace(day=1), today)]
    try:
        # moi thang mo trang rieng: xem lan 2 tren cung trang hay tra bang trong hoac giu bang cua lan truoc
        months = []
        for a, b in spans:
            rng = [(a.strftime("%d/%m/%Y"), b.strftime("%d/%m/%Y"))]
            accs, partner = parse_thuhoi(fetch_retry(rng))
            accs, partner = tru_thuhoi(accs, partner, *parse_thuhoi(fetch_retry(rng, TH_KHONG_MAC)))
            # bang trong chi hop le o vai ngay dau thang; con lai la bao cao chua tai xong
            if not partner and (b.day > 3 or b < today):
                raise RuntimeError(f"báo cáo thu hồi tháng {a:%m/%Y} trả về bảng trống")
            months.append({"label": a.strftime("%m/%Y"), "range": f"{a:%d/%m/%Y} – {b:%d/%m/%Y}", "accs": accs, "partner": partner})
        if months[0]["partner"] and months[0]["partner"] == months[1]["partner"]:
            raise RuntimeError("báo cáo thu hồi hai tháng trả về cùng một bảng")
        cache = {"day": str(today) if now.hour >= DAILY_HOUR else "", "fetched_at": now.strftime("%d/%m/%Y %H:%M"), "months": months, "ly_do": TH_LY_DO, "tru_chung_loai": TH_KHONG_MAC}
        tmp = TH_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, TH_CACHE)
    except Exception as e:
        log(f"[LOI] thu hoi: {e}")
        msg = str(e).splitlines()[0][:150]
        if not cache:
            return {}, f"Không lấy được số thu hồi từ fox-erp.fpt.net ({msg})."
        warn = f"Không lấy được số thu hồi mới từ fox-erp.fpt.net ({msg}). Đang dùng số liệu lúc {cache.get('fetched_at')}."
    return cache, warn

BILL_CACHE = os.path.join(BASE, "bill_cache.json")
BILL_FILE = os.path.join(BASE, "thu_bill.xlsx")


def fetch_bill_raw(sender, known=None):
    """Tai file Excel thu bill moi nhat ma `sender` gui tren Zalo (o tim kiem > tab File) ve BILL_FILE.
    Tra ve (main, extra): main = (ten file, ngay gui theo Zalo, cac dong cua sheet dau), None neu file thu bill moi nhat van la
    `known` = (ten file, ngay gui); extra = (ten cac file, [[tai khoan, ngay TT thang truoc, hop dong], ...]) lay tu cac file ton
    (cot "So HD" + "Phan Cong") gui sau file thu bill. File khac nua thi bo qua."""
    def key(k):
        return unicodedata.normalize("NFC", str(k)).strip().lower()
    ex_files, ex_rows = [], []
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        pg = next((x for x in ctx.pages if "chat.zalo.me" in x.url), None)
        if pg is None:
            raise RuntimeError("chưa mở Zalo trong Chrome bot")
        s = pg.locator("#contact-search-input")
        try:
            s.click()
            s.fill("")
            s.type("xlsx", delay=40)
            pg.wait_for_timeout(2500)
            pg.get_by_text("File", exact=True).first.click()
            pg.wait_for_timeout(3500)
            items = pg.locator(".search-result-file").filter(has=pg.locator(f".search-result-file__file-size[title$='- {sender}']"))
            for i in range(items.count()):  # Zalo xep file moi nhat len dau
                it = items.nth(i)
                info = [t.strip() for t in it.inner_text().split("\n") if t.strip()]
                # file dang dung van la file thu bill moi nhat: khoi tai lai
                if known and info and info[-1] == known[1] and known[0].endswith(info[0].lstrip(". ")):
                    return None, (ex_files, ex_rows)
                it.scroll_into_view_if_needed()
                it.hover()
                pg.wait_for_timeout(500)
                with pg.expect_download(timeout=30000) as d:
                    it.locator("[icon='icon-solid-download']").first.click()
                d.value.save_as(BILL_FILE)
                rows = next(iter(read_sheets(BILL_FILE).values()), [])
                if rows and "Phân công" in rows[0] and any(re.match(r"Ngày TT T\d+", k) for k in rows[0]):
                    return (d.value.suggested_filename, info[-1] if info else "", rows), (ex_files, ex_rows)
                cols = {key(k): k for k in rows[0]} if rows else {}
                if "số hđ" in cols and "phân công" in cols:
                    hist = next((k for c, k in cols.items() if re.match(r"history t\d+", c)), None)
                    ex_files.append(d.value.suggested_filename)
                    for r in rows:
                        day = r.get(hist) if hist else 0
                        ex_rows.append([str(r.get(cols["phân công"]) or "").strip().upper().split(".")[-1],
                                        int(day) if isinstance(day, (int, float)) else 0, str(r.get(cols["số hđ"]) or "").strip().upper()])
            raise RuntimeError(f"không thấy file thu bill của {sender} trên Zalo")
        finally:
            try:  # dong o tim kiem de bot canh bao dung lai trang Zalo nhu cu
                pg.get_by_text("Đóng", exact=True).first.click(timeout=3000)
            except Exception:
                pass


def get_bill(sender):
    """(cache, warn): danh sach bill giao trong thang tu file Excel tren Zalo; moi ngay tai 1 lan tu DAILY_HOUR gio.
    cache["rows"] = [[tai khoan duoc phan cong, ngay thanh toan thang truoc, tinh trang, so hop dong], ...];
    cache["extra"] dong cuoi la hop dong chi co trong file ton gui sau (cache["extra_files"])."""
    now = datetime.datetime.now()
    today = now.date()
    cache, warn = {}, None
    if os.path.exists(BILL_CACHE):
        try:
            with open(BILL_CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    if cache.get("sender") != sender or any(len(r) < 4 for r in cache.get("rows", [])):
        cache = {}
    if cache.get("day") == str(today) or (cache and now.hour < DAILY_HOUR):
        return cache, None
    try:
        got, (ex_files, ex_rows) = fetch_bill_raw(sender, (cache["file"], cache["sent"]) if cache.get("file") else None)

        def add_extra(base):
            have, add = {r[3] for r in base}, []
            for acc, day, contract in ex_rows:
                if contract and acc and contract not in have:
                    have.add(contract)
                    add.append([acc, day, "", contract])
            return base + add, len(add)

        if got is None:
            base = cache["rows"][:len(cache["rows"]) - cache.get("extra", 0)]
            cache["rows"], cache["extra"] = add_extra(base)
            cache["extra_files"] = ex_files
            cache["day"] = str(today) if now.hour >= DAILY_HOUR else ""
            cache["checked_at"] = now.strftime("%d/%m/%Y %H:%M")
            with open(BILL_CACHE + ".tmp", "w", encoding="utf-8") as f:
                json.dump(cache, f, ensure_ascii=False)
            os.replace(BILL_CACHE + ".tmp", BILL_CACHE)
            return cache, None
        name, sent, rows = got
        # Zalo ghi "Hom nay" / "Hom qua" cho file moi: doi sang ngay cu the de con dung khi dung lai cache
        sent = {"Hôm nay": today, "Hôm qua": today - datetime.timedelta(days=1)}.get(unicodedata.normalize("NFC", sent), sent)
        sent = sent.strftime("%d/%m/%Y") if isinstance(sent, datetime.date) else sent
        col = next(k for k in rows[0] if re.match(r"Ngày TT T\d+", k))
        out = []
        for r in rows:
            day = r.get(col)
            if isinstance(day, datetime.date):  # o dinh dang ngay thay vi so ngay trong thang
                day = day.day
            out.append([str(r.get("Phân công") or "").strip().upper().split(".")[-1],
                        int(day) if isinstance(day, (int, float)) else 0, str(r.get("Tình trạng") or "").strip(),
                        str(r.get("Hợp đồng") or "").strip().upper()])
        out, n_extra = add_extra(out)
        cache = {"day": str(today) if now.hour >= DAILY_HOUR else "", "fetched_at": now.strftime("%d/%m/%Y %H:%M"), "file": name, "sent": sent,
                 "sender": sender, "prev_month": int(re.search(r"\d+", col).group()), "rows": out, "extra": n_extra, "extra_files": ex_files}
        tmp = BILL_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, BILL_CACHE)
    except Exception as e:
        log(f"[LOI] thu bill: {e}")
        msg = str(e).splitlines()[0][:150]
        if not cache:
            return {}, f"Không tải được file thu bill từ Zalo ({msg})."
        warn = f"Không tải được file thu bill mới từ Zalo ({msg}). Đang dùng file tải lúc {cache.get('fetched_at')}."
    return cache, warn


BILLTT_CACHE = os.path.join(BASE, "bill_tt_cache.json")
# Chay trong trang mvc.inside.fpt.net: tra "Liet ke cuoc" cua tung hop dong, giu cac hoa don co noi dung "... YYYY.MM" thuoc `periods`
BILLTT_JS = """async ([contracts, ids, periods]) => {
  const hdr = {'X-Requested-With': 'XMLHttpRequest'}, out = {};
  const day = v => { const m = /\\d+/.exec(v || ''); if (!m) return ''; const d = new Date(+m[0]);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const one = async c => {
    try {
      let id = ids[c];
      if (!id) {
        const r = await fetch('/InternetSubs/Accounting/LayoutSearch20/onLS_ViewReport', {method: 'POST',
          headers: {...hdr, 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8'}, body: 'LocationID=58&Search=4&KeywordSup=1&Keyword=' + encodeURIComponent(c)});
        const hit = JSON.parse((await r.json()).data).find(x => String(x.Contract).toUpperCase() === c);
        if (!hit) { out[c] = {err: 'không tìm thấy hợp đồng'}; return; }
        id = hit.ID;
      }
      const r = await fetch('/InternetSubs/Accounting/BillHistoryNew/LoadReport?vID=' + id + '&QMont=0&QYear=0&IsSSTCus=0', {headers: hdr});
      const j = await r.json();
      if (j.msg !== 'success' || !Array.isArray(j.data)) { out[c] = {err: String(j.msg).slice(0, 80)}; return; }
      out[c] = {id, bills: j.data.map(b => [(/\\d{4}\\.\\d{2}/.exec(b.Content || '') || [''])[0], b.Amount || 0, b.PaidTotal || 0, day(b.LastPaidDate)])
        .filter(b => periods.includes(b[0]))};
    } catch (e) { out[c] = {err: String(e).slice(0, 80)}; }
  };
  for (let i = 0; i < contracts.length; i += 4) await Promise.all(contracts.slice(i, i + 4).map(one));
  return out;
}"""


def bill_periods(today):
    """Ky cuoc cua hoa don thu trong thang nay va thang truoc: cuoc thang M-1 duoc thu trong thang M."""
    out, y, m = [], today.year, today.month
    for _ in range(2):
        m -= 1
        if m == 0:
            y, m = y - 1, 12
        out.append(f"{y}.{m:02d}")
    return out


def fetch_bill_tt(contracts, ids, periods):
    """{hop dong: {id, bills: [[ky cuoc, so tien, da thanh toan, ngay thanh toan cuoi], ...]} | {err}}
    tu inside.fpt.net > Liet ke cuoc (can phien inside.fpt.net trong Chrome bot)."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = p.chromium.connect_over_cdp(CDP_URL).contexts[0]
        left = next((f for pg in ctx.pages for f in pg.frames if "left.asp" in f.url.lower()), None)
        if left is None:
            raise RuntimeError("chưa đăng nhập inside.fpt.net trong Chrome bot")
        pg = left.page
        left.locator("a[onclick*='BillHistoryNew']").first.dispatch_event("click")
        for _ in range(30):
            pg.wait_for_timeout(1000)
            fr = next((f for f in pg.frames if "billhistorynew" in f.url.lower()), None)
            if fr and fr.locator("#btnLS_ViewReport").count():
                break
        else:
            raise RuntimeError("không mở được trang Liệt kê cước")
        out = {}
        for i in range(0, len(contracts), 40):
            out.update(fr.evaluate(BILLTT_JS, [contracts[i:i + 40], ids, periods]))
        return out


def bill_ref_day(bill, today):
    """Ngay moc de tinh ky cuoc: hom nay neu file thu bill la cua thang nay, khong thi ngay cuoi thang cua file
    (sang thang moi ma chua co file moi thi van tinh dung thang cua file)."""
    m = bill["prev_month"] % 12 + 1
    if m == today.month:
        return today
    y = today.year - (m > today.month)
    return datetime.date(y + m // 12, m % 12 + 1, 1) - datetime.timedelta(days=1)


def get_bill_tt(bill, ref):
    """(cache, warn): tinh trang thanh toan hoa don cuoc cua cac hop dong trong file thu bill; moi ngay tra 1 lan tu DAILY_HOUR gio.
    `ref` = bill_ref_day(): thang cua file quyet dinh ky cuoc can tra.
    cache["tt"] = {hop dong: [[ky cuoc, so tien, da thanh toan, ngay thanh toan cuoi], ...]}."""
    now = datetime.datetime.now()
    today = now.date()
    contracts = sorted({r[3] for r in bill.get("rows", []) if r[3]})
    if not contracts:
        return {}, None
    cache = {}
    if os.path.exists(BILLTT_CACHE):
        try:
            with open(BILLTT_CACHE, encoding="utf-8") as f:
                cache = json.load(f)
        except Exception:
            cache = {}
    periods = bill_periods(ref)
    fresh = cache.get("periods") == periods and all(c in cache.get("tt", {}) for c in contracts)
    if fresh and (cache.get("day") == str(today) or now.hour < DAILY_HOUR):
        return cache, None
    try:
        res = fetch_bill_tt(contracts, cache.get("ids", {}), periods)
        bad = {c: v["err"] for c, v in res.items() if "err" in v}
        if len(bad) > len(contracts) // 20:  # mat phien giua chung: khong dung so thieu
            raise RuntimeError(f"{len(bad)}/{len(contracts)} hợp đồng không tra được ({next(iter(bad.values()))})")
        cache = {"day": str(today) if now.hour >= DAILY_HOUR else "", "fetched_at": now.strftime("%d/%m/%Y %H:%M"), "periods": periods,
                 "ids": {**cache.get("ids", {}), **{c: v["id"] for c, v in res.items() if "id" in v}},
                 "tt": {c: v.get("bills") for c, v in res.items()}, "errors": len(bad)}
        tmp = BILLTT_CACHE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, BILLTT_CACHE)
        return cache, None
    except Exception as e:
        log(f"[LOI] thanh toan cuoc: {e}")
        msg = str(e).splitlines()[0][:150]
        if not fresh:
            return {}, f"Không tra được tình trạng thanh toán cước trên inside.fpt.net ({msg})."
        return cache, f"Không tra được tình trạng thanh toán cước mới trên inside.fpt.net ({msg}). Đang dùng số lúc {cache.get('fetched_at')}."


def bill_stats(cache, today, tt=None):
    """{tai khoan: {giao, da, ton, kbill, cung_ky, ca_thang, ton_truoc}}.
    Khong co `tt` (so Inside): da = so dong co Tinh trang (None neu file chua dien), cung_ky / ca_thang theo cot "Ngay TT Tn".
    Co `tt`: thang nay da = moi hoa don ky nay da thanh toan du, ton = con hoa don chua du, kbill = khong co hoa don / khong tra duoc;
    thang truoc ca_thang = da thanh toan du (den nay), cung_ky = da du tinh den cung ngay thang truoc, ton_truoc = con no."""
    rows = cache.get("rows", [])
    has_tt = any(r[2] for r in rows)
    cur, prev = bill_periods(today)
    first = today.replace(day=1)
    cutoff = str((first - datetime.timedelta(days=1)).replace(day=1) + datetime.timedelta(days=today.day - 1))
    cutoff = min(cutoff, str(first - datetime.timedelta(days=1)))
    out = {}
    for acc, d, st, contract in rows:
        x = out.setdefault(acc, {"giao": 0, "da": 0 if has_tt or tt else None, "ton": None, "kbill": None, "cung_ky": 0, "ca_thang": 0,
                                 "ton_truoc": None, **({"ton": 0, "kbill": 0, "ton_truoc": 0} if tt else {})})
        x["giao"] += 1
        if not tt:
            x["da"] = x["da"] + 1 if has_tt and st else x["da"]
            x["ca_thang"] += d > 0
            x["cung_ky"] += 0 < d <= today.day
            continue
        bills = tt.get(contract) or []
        b_cur, b_prev = [b for b in bills if b[0] == cur], [b for b in bills if b[0] == prev]
        if not b_cur:
            x["kbill"] += 1
        elif all(b[2] >= b[1] for b in b_cur):
            x["da"] += 1
        else:
            x["ton"] += 1
        if b_prev and all(b[2] >= b[1] for b in b_prev):
            x["ca_thang"] += 1
            x["cung_ky"] += max(b[3] for b in b_prev) <= cutoff
        elif b_prev:
            x["ton_truoc"] += 1
    return out


def build_ton(acc_to_code):
    files = ton_files()
    trend, current, meta = {}, {}, None
    for d, f in files.items():
        rows = next(iter(read_sheets(f).values()), [])
        cnt = {}
        for r in rows:
            code = acc_to_code.get(str(r.get("Nhân sự") or "").strip().upper())
            if code:
                cnt[code] = cnt.get(code, 0) + 1
        trend[d] = cnt
    if files:
        d, f = list(files.items())[-1]
        ref = datetime.datetime.fromtimestamp(os.path.getmtime(f))
        meta = {"date": d, "file": os.path.basename(f), "exported": ref.strftime("%d/%m/%Y %H:%M")}
        for r in next(iter(read_sheets(f).values()), []):
            code = acc_to_code.get(str(r.get("Nhân sự") or "").strip().upper())
            if not code:
                continue
            xanh, do = to_dt(r.get("TG Hẹn xanh")), to_dt(r.get("TG Hẹn đỏ"))
            st = str(r.get("Tình trạng") or "")
            late = bool(xanh and xanh < ref and norm(st) not in DONE_STATUS)
            current.setdefault(code, []).append({
                "hd": str(r.get("Số HĐ") or ""), "kh": str(r.get("Tên KH") or ""), "status": st,
                "type": str(r.get("Loại triển khai") or ""), "xanh": fmt_dt(xanh), "do": fmt_dt(do),
                "xanh_ts": xanh.isoformat() if xanh else "", "late": late, "red": bool(do),
                "note": str(r.get("Ghi chú triển khai TIN/PNC") or "")[:200],
            })
    for lst in current.values():
        lst.sort(key=lambda x: (not x["late"], x["xanh_ts"] or "9"))
    return current, trend, meta


HD_RE = re.compile(r"^(?=[A-Z]*\d)[A-Z]{2}[A-Z0-9]{6,8}(\(\d+\))?$")


def build_checklist(acc_to_code):
    f = latest(["Chi so do*.xlsx", "Chi số đo*.xlsx", "báo cáo SOC*.xlsx", "bao cao SOC*.xlsx"])
    res = {}
    if not f:
        return res, None
    accs = sorted(acc_to_code, key=len, reverse=True)
    for sheet, rows in read_sheets(f).items():
        key = "c24" if "24h" in sheet else "lap" if "lặp" in sheet.lower() or "lap" in norm(sheet) else None
        if not key:
            continue
        # Moi HD la mot nhom dong (dong khong co so HD thuoc HD phia tren); moi KTV co ten trong nhom tinh 1 HD
        groups, cur = {}, None
        for i, r in enumerate(rows):
            vals = [str(v).strip() for v in r.values() if v is not None]
            if not vals:
                continue
            hd = next((v.upper() for v in vals[:4] if HD_RE.match(v.upper())), None)
            if hd or cur is None:
                cur = hd or i
            groups[cur] = groups.get(cur, "") + " " + " ".join(vals).upper()
        for text in groups.values():
            for code in {acc_to_code[a] for a in accs if re.search(r"(?<![A-Z0-9.])" + re.escape(a) + r"(?![A-Z0-9])", text)}:
                res.setdefault(code, {}).setdefault(key, 0)
                res[code][key] += 1
    mt = datetime.datetime.fromtimestamp(os.path.getmtime(f))
    return res, {"file": os.path.basename(f), "date": mt.strftime("%d/%m/%Y")}


def build_plan(codes, year, month, lt=None):
    if lt and lt.get("rows"):
        plan = {}
        for r in lt["rows"]:
            code = str(r.get("CodeStaff") or "").zfill(8)
            if code in codes and int(r.get("Months") or 0) == month and int(r.get("Years") or 0) == year:
                plan[code] = {d: str(r.get(f"Day{d}") or "").strip() for d in range(1, 32) if str(r.get(f"Day{d}") or "").strip()}
        if plan:
            return plan, {"file": f"partner.fpt.net (lấy lúc {lt.get('fetched_at')})"}
    files = [f for pat in ["lịch trực*.xls*", "lich truc*.xls*", "Lich truc*.xls*"] for f in glob.glob(os.path.join(DL_DIR, pat))]
    for f in sorted(set(files), key=os.path.getmtime, reverse=True):
        plan = plan_from_file(f, codes, year, month)
        if plan:
            return plan, {"file": os.path.basename(f)}
    return {}, None


def plan_from_file(f, codes, year, month):
    plan = {}
    for rows in read_sheets(f).values():
        for r in rows:
            raw = r.get("CodeStaff")
            if raw in (None, ""):
                continue
            code = str(raw).split(".")[0].strip().zfill(8)
            if code not in codes:
                continue
            try:
                if int(float(r.get("Months") or 0)) != month or int(float(r.get("Years") or 0)) != year:
                    continue
            except ValueError:
                continue
            plan[code] = {d: str(r.get(f"Day{d}") or "").strip() for d in range(1, 32) if str(r.get(f"Day{d}") or "").strip()}
    return plan


# ---------- tong hop ----------

def build_data():
    ktv = load_ktv()
    kpi = load_kpi()
    mypt, mypt_warn = get_mypt()
    today = datetime.date.today()
    codes = {k["code"] for k in ktv}
    acc_to_code = {}
    for code, e in mypt["emp"].items():
        if e.get("acc"):
            acc_to_code[e["acc"].upper()] = code
    days_in_month = ((today.replace(day=28) + datetime.timedelta(days=4)).replace(day=1) - datetime.timedelta(days=1)).day

    ton, trend, ton_meta = build_ton(acc_to_code)
    live, live_trend, live_meta, ton_warn = get_ton_live(acc_to_code)
    # so lieu Inside luu tam cu hon file Excel tai ve trong ngay thi dung file Excel
    newer_file = bool(live_meta and live_meta["cached"] and ton_meta and ton_meta["date"] == live_meta["date"]
                      and to_dt(ton_meta["exported"]) > to_dt(live_meta["exported"]))
    if newer_file:
        live_trend = {d: v for d, v in live_trend.items() if d != live_meta["date"]}
    trend = dict(sorted({**trend, **live_trend}.items()))
    if live is not None and not newer_file:
        ton, ton_meta = live, live_meta
    chk, chk_meta = build_checklist(acc_to_code)
    cll, cll_meta, cll_warn = get_cll(acc_to_code)
    th, th_warn = get_thuhoi()
    bill, bill_warn = get_bill(kpi.get("bill_zalo") or "Dangthibaotu")
    bill_ref = bill_ref_day(bill, today) if bill else today
    btt, btt_warn = get_bill_tt(bill, bill_ref) if bill else ({}, None)
    bill_by_acc = bill_stats(bill, bill_ref, btt.get("tt"))
    if bill and bill["prev_month"] % 12 + 1 != today.month:
        bill_warn = bill_warn or f"File thu bill đang dùng ({bill['file']}) là của tháng {bill['prev_month'] % 12 + 1}, chưa có file tháng {today.month}."
    lt, lt_warn = get_lichtruc()
    pbi, pbi_warn = get_pbi(kpi["doi_truong"])
    plan, plan_meta = build_plan(codes, today.year, today.month, lt)

    att = {}
    for c in mypt["checkin"]:
        if c["code"] not in codes:
            continue
        try:
            d = datetime.datetime.strptime(c["date"], "%d/%m/%Y").date()
        except ValueError:
            continue
        if d.month == today.month and d.year == today.year:
            att.setdefault(c["code"], {})[d.day] = c

    target_days = math.floor(kpi["ngay_cong_chuan_thang"] * today.day / days_in_month)
    people = []
    for k in ktv:
        code = k["code"]
        e = mypt["emp"].get(code, {})
        a = att.get(code, {})
        work = [c for c in a.values() if c["sheet"] != "O" and c["ok"]]
        cong = round(sum(c["factor"] or 0 for c in work), 2)
        ontime = sum(1 for c in work if c["time"] and c["time"][:5] <= kpi["gio_vao_ca"])
        ontime_pct = round(100 * ontime / len(work), 1) if work else None
        lst = ton.get(code, [])
        late = sum(1 for x in lst if x["late"])
        c24 = chk.get(code, {}).get("c24", 0)
        lap2 = cll.get(code, {}).get("lap2", 0)
        lap3 = cll.get(code, {}).get("lap3", 0)
        t = a.get(today.day)
        pr = (pbi or {}).get("rows", {}).get(code)
        checks = []
        for name, meas, op, thr, kind in KPI_DEFS:
            v = (pr or {}).get(meas)
            v = v if isinstance(v, (int, float)) else None
            ok = None if v is None else (v >= thr - 1e-12 if op == ">=" else v <= thr + 1e-12)
            checks.append({"name": name, "val": fmt_kpi(v, kind), "target": f"{'≥' if op == '>=' else '≤'} {fmt_kpi(thr, kind).replace('.00', '')}{'h' if kind == 'h' else ''}", "ok": ok})
        ops = [
            {"name": "Ngày công", "val": cong, "target": f"≥ {target_days}", "ok": cong >= target_days - 1e-9},
            {"name": "Đúng giờ", "val": f"{ontime_pct}%" if ontime_pct is not None else "-",
             "target": f"≥ {kpi['dung_gio_min_pct']}%", "ok": ontime_pct is not None and ontime_pct >= kpi["dung_gio_min_pct"]},
            {"name": "Tồn ca", "val": len(lst), "target": f"≤ {kpi['ton_ca_max']}", "ok": len(lst) <= kpi["ton_ca_max"]},
            {"name": "Quá hẹn", "val": late, "target": f"≤ {kpi['qua_hen_max']}", "ok": late <= kpi["qua_hen_max"]},
            {"name": "Checklist ≥24h", "val": c24, "target": f"≤ {kpi['checklist24_max']}", "ok": c24 <= kpi["checklist24_max"]},
            {"name": "CL lặp lần 2", "val": lap2, "target": f"≤ {kpi['checklist_lap_max']}", "ok": lap2 <= kpi["checklist_lap_max"],
             "tip": ", ".join(cll.get(code, {}).get("hd2", []))},
            {"name": "CL lặp lần 3", "val": lap3, "target": f"≤ {kpi['checklist_lap_max']}", "ok": lap3 <= kpi["checklist_lap_max"],
             "tip": ", ".join(cll.get(code, {}).get("hd3", []))},
        ]
        mapped = bool(e.get("acc"))
        for c in ops[2:4]:
            if not (ton_meta and mapped):
                c["val"], c["ok"] = "-", None
        if not (chk_meta and mapped):
            ops[4]["val"], ops[4]["ok"] = "-", None
        for c in ops[5:7]:
            if not (cll_meta and mapped):
                c["val"], c["ok"] = "-", None
        pl = plan.get(code)
        if pl:
            tgt = sum(SHIFT_DAY.get(pl.get(d, ""), 0) for d in range(1, today.day + 1))
            ops[0]["target"], ops[0]["ok"] = f"≥ {tgt:g} (theo lịch)", cong >= tgt - 1e-9
        cal = {}
        for d in range(1, days_in_month + 1):
            c = a.get(d)
            p = plan.get(code, {}).get(d, "")
            if c and c["sheet"] == "O":
                st = "off"
            elif c and c["ok"]:
                st = "full" if (c["factor"] or 0) >= 0.95 else "part"
            elif c:
                st = "miss"
            elif p == "O":
                st = "off" if d <= today.day else "future"
            elif d < today.day and p:
                st = "miss"
            else:
                st = "future" if d > today.day else "none"
            cal[d] = {"st": st, "plan": p, "time": (c or {}).get("time") or "", "f": (c or {}).get("factor")}
        people.append({
            "code": code, "name": k["name"], "phone": k["phone"], "acc": e.get("acc", ""), "job": e.get("job", ""),
            "block": next((c["block"] for c in a.values() if c.get("block")), ""),
            "today": {"st": cal[today.day]["st"], "time": (t or {}).get("time") or "", "plan": cal[today.day]["plan"]},
            "cong": cong, "ontime_pct": ontime_pct, "ton": lst, "late": late, "c24": c24, "lap2": lap2, "lap3": lap3,
            "checks": checks, "score": sum(1 for c in checks if c["ok"] is True), "cal": cal, "ops": ops,
            "pbi": {"total": (pr or {}).get("measure.total_score_csatlan2"), "rank": (pr or {}).get("measure.xep_loai_csatlan2"),
                    "level": (pr or {}).get("Sum(Dim_captain.level)"), "au": (pr or {}).get("measure.AU"),
                    "tk": (pr or {}).get("measure.Slg_Triển_khai"), "bt": (pr or {}).get("measure.Slg BT")} if pr else None,
            "trend": [trend[d].get(code, 0) for d in trend],
            "bill": bill_by_acc.get((e.get("acc") or "").upper().split(".")[-1]) if e.get("acc") else None,
            "thuhoi": [m["accs"].get((e.get("acc") or "").upper(), {"tong": 0, "da": 0, "chua": 0, "ktc": 0}) if mapped else None
                       for m in th.get("months", [])],
        })
    warns = [w for w in [mypt_warn, lt_warn, pbi_warn, cll_warn, th_warn, bill_warn, btt_warn] if w]
    if pbi:
        miss = [k["name"] for k in ktv if k["code"] not in pbi["rows"]]
        if miss:
            warns.append("Power BI chưa có KPI của: " + ", ".join(miss) + ".")
    if ton_warn:
        warns.append(ton_warn)
    if ton_meta and ton_meta["date"] != str(today):
        warns.append(f"Tồn ca đang lấy từ file {ton_meta['file']} (ngày {ton_meta['date']}) — đăng nhập lại inside.fpt.net trong Chrome bot để tự cập nhật.")
    if not ton_meta:
        warns.append("Chưa có dữ liệu tồn ca: đăng nhập inside.fpt.net trong Chrome bot, hoặc tải file bao_cao_chi_tiet_ton__*.xlsx vào Downloads.")
    return {
        "generated": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"), "today": today.day, "month": today.month, "daily_hour": DAILY_HOUR,
        "year": today.year, "days": days_in_month, "kpi": {k: v for k, v in kpi.items() if k != "pbi_key"}, "people": people, "trend_dates": list(trend),
        "ton_meta": ton_meta, "chk_meta": chk_meta, "cll_meta": cll_meta, "plan_meta": plan_meta, "mypt_at": mypt.get("fetched_at"), "warns": warns,
        "pbi_at": (pbi or {}).get("fetched_at"),
        "bill_meta": {"date": bill["fetched_at"], "file": bill["file"], "sent": bill["sent"], "sender": bill["sender"], "prev_month": bill["prev_month"],
                      "inside": btt.get("fetched_at"), "inside_err": btt.get("errors", 0), "day": bill_ref.day,
                      "total": len(bill["rows"]), "extra": bill.get("extra", 0), "extra_files": bill.get("extra_files", []), "others": sum(v["giao"] for a, v in bill_by_acc.items()
                                                               if a not in {(p["acc"] or "").upper().split(".")[-1] for p in people})} if bill else None,
        "thuhoi_meta": {"date": th["fetched_at"], "months": [{"label": m["label"], "range": m["range"], "partner": m["partner"]} for m in th["months"]]} if th else None, "kpi_defs": [[n, op, t, k] for n, _, op, t, k in KPI_DEFS],
    }


def main():
    data = build_data()
    with open(os.path.join(BASE, "dashboard_template.html"), encoding="utf-8") as f:
        tpl = f.read()
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    tmp = OUT_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(tpl.replace("/*__DATA__*/null", payload))
    os.replace(tmp, OUT_FILE)
    log(f"Da tao {OUT_FILE} ({len(data['people'])} KTV)")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()

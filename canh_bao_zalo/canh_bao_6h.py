# -*- coding: utf-8 -*-
"""Canh bao checklist bao tri sap qua 6h tu inside.fpt.net -> Zalo.

Quy trinh:
  1. Ket noi Chrome bot (profile zalo_profile/, cong CDP 9333) dang dang nhap inside.fpt.net va chat.zalo.me.
  2. Mo Thong tin chung (partner.fpt.net/par-transition) -> tab BAO TRI -> tab TON GIO -> Xem bao cao
     -> bam so Tong de mo DS CHECKLIST -> doc toan bo cac trang.
  3. Loc cac checklist bao tri co Ton gio >= MIN_HOURS (mac dinh 4h), tach nhom sap qua 6h (4h - <6h)
     va da qua 6h (>=6h).
  4. Gui thong bao Zalo toi TARGET_PHONE (mac dinh 0905383038), lap lai moi INTERVAL_MINUTES phut (120p).

Chay:
  python canh_bao_6h.py                     (chay lien tuc 120p/lan)
  python canh_bao_6h.py --once              (kiem tra va gui ngay 1 lan)
  python canh_bao_6h.py --once --dry-run    (chi in ra, khong gui Zalo)
  python canh_bao_6h.py --excel file.xlsx --dry-run
"""
import argparse
import os
import subprocess
import sys
import time
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PROFILE_DIR = os.path.join(BASE_DIR, "zalo_profile")
LOG_FILE = os.path.join(BASE_DIR, "canh_bao_6h.log")

INSIDE_URL = os.environ.get("INSIDE_URL", "http://inside.fpt.net/")
ZALO_URL = "https://chat.zalo.me/"
CDP_PORT = int(os.environ.get("CDP_PORT", "9333"))
TARGET_PHONE = os.environ.get("TARGET_PHONE", "0905383038")
MIN_HOURS = float(os.environ.get("MIN_HOURS", "4"))
WARN_LIMIT_HOURS = float(os.environ.get("WARN_LIMIT_HOURS", "6"))
INTERVAL_MINUTES = int(os.environ.get("INTERVAL_MINUTES", "120"))
MAX_MSG_LEN = 3000

CHROME_PATHS = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    "/usr/bin/google-chrome",
]


def log(msg):
    line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
    print(line, flush=True)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def parse_float(v):
    try:
        return float(str(v or "").strip().replace(",", "."))
    except ValueError:
        return None


def fmt_hours(h):
    return f"{int(h)}" if abs(h - round(h)) < 1e-6 else f"{h:.1f}"


def filter_checklists(rows, min_hours=MIN_HOURS):
    """Loc checklist bao tri co Ton gio >= min_hours."""
    out = []
    for r in rows:
        ton = parse_float(r.get("Tồn giờ"))
        if ton is None or ton < min_hours:
            continue
        out.append({
            "hd": str(r.get("Số HĐ") or "").strip(),
            "kh": str(r.get("Tên đầy đủ") or "").strip(),
            "ton": ton,
            "han": str(r.get("Hạn còn lại") or "").strip(),
            "tao": str(r.get("Thời gian tạo") or "").strip(),
            "ns": str(r.get("Nhân sự") or "").strip(),
            "ttcl": str(r.get("TTCL") or "").strip(),
        })
    out.sort(key=lambda x: (-x["ton"], x["hd"]))
    return out


def build_messages(items, min_hours=MIN_HOURS, limit_hours=WARN_LIMIT_HOURS, now=None):
    """Tao danh sach tin nhan Zalo (tu tach thanh nhieu tin neu vuot MAX_MSG_LEN)."""
    if not items:
        return []
    now = now or datetime.now()
    sap_qua = [x for x in items if x["ton"] < limit_hours]
    da_qua = [x for x in items if x["ton"] >= limit_hours]
    header = [
        f"⚠️ CẢNH BÁO CHECKLIST BẢO TRÌ SẮP QUÁ {fmt_hours(limit_hours)}H ({now:%H:%M %d/%m})",
        f"Tổng {len(items)} ca tồn từ {fmt_hours(min_hours)}h trở lên "
        f"({len(sap_qua)} ca sắp quá {fmt_hours(limit_hours)}h, {len(da_qua)} ca đã quá {fmt_hours(limit_hours)}h):",
    ]

    def fmt_item(x):
        parts = [f"• {x['hd']} — Tồn {fmt_hours(x['ton'])}h"]
        if x["ns"]:
            parts.append(x["ns"])
        if x["ttcl"]:
            parts.append(x["ttcl"])
        return " | ".join(parts)

    lines = list(header)
    if sap_qua:
        lines += ["", f"Sắp quá {fmt_hours(limit_hours)}h ({fmt_hours(min_hours)}h - <{fmt_hours(limit_hours)}h):"]
        lines += [fmt_item(x) for x in sap_qua]
    if da_qua:
        lines += ["", f"Đã quá {fmt_hours(limit_hours)}h:"]
        lines += [fmt_item(x) for x in da_qua]

    chunks, cur = [], []
    for ln in lines:
        if cur and sum(len(s) + 1 for s in cur) + len(ln) > MAX_MSG_LEN:
            chunks.append("\n".join(cur))
            cur = [ln]
        else:
            cur.append(ln)
    if cur:
        chunks.append("\n".join(cur))
    return chunks


def read_excel_rows(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    raw = list(ws.iter_rows(values_only=True))
    wb.close()
    if not raw:
        return []
    hdr = [str(c).strip() if c is not None else "" for c in raw[0]]
    return [{hdr[i]: r[i] for i in range(min(len(hdr), len(r))) if hdr[i]} for r in raw[1:]]


# ---------------------------------------------------------------- Playwright

def open_browser(p):
    """Ket noi Chrome bot (profile zalo_profile, cong CDP_PORT); tu mo Chrome neu chua chay."""
    url = f"http://127.0.0.1:{CDP_PORT}"
    try:
        return p.chromium.connect_over_cdp(url).contexts[0]
    except Exception:
        pass
    exe = next((c for c in CHROME_PATHS if os.path.exists(c)), None)
    if not exe:
        raise RuntimeError("Khong tim thay chrome.exe")
    subprocess.Popen([
        exe, f"--remote-debugging-port={CDP_PORT}", f"--user-data-dir={PROFILE_DIR}",
        "--no-first-run", "--no-default-browser-check", "--disable-background-timer-throttling",
        "--disable-renderer-backgrounding", "--disable-backgrounding-occluded-windows",
        INSIDE_URL, ZALO_URL,
    ])
    for _ in range(30):
        time.sleep(1)
        try:
            return p.chromium.connect_over_cdp(url).contexts[0]
        except Exception:
            pass
    raise RuntimeError("Khong ket noi duoc Chrome qua CDP")


def get_page(ctx, url_part, url):
    for pg in ctx.pages:
        if url_part in (pg.url or "").lower():
            return pg
    pg = ctx.pages[0] if (ctx.pages and ctx.pages[0].url in ("about:blank", "")) else ctx.new_page()
    pg.goto(url, wait_until="domcontentloaded")
    return pg


_inside_page = None


def _get_inside_page(ctx):
    global _inside_page
    if _inside_page in ctx.pages and "zalo.me" not in (_inside_page.url or "").lower():
        return _inside_page
    for pg in ctx.pages:
        u = (pg.url or "").lower()
        if any(k in u for k in ("inside.fpt.net", "login.microsoftonline.com", "sso.fpt")):
            _inside_page = pg
            return pg
    pg = ctx.pages[0] if (ctx.pages and ctx.pages[0].url in ("about:blank", "")) else ctx.new_page()
    _inside_page = pg
    return pg


def fetch_ton_baotri(ctx):
    """Lay danh sach chi tiet checklist ton bao tri tu inside.fpt.net > Thong tin chung > Bao tri."""
    global _inside_page
    left = next((f for pg in ctx.pages for f in pg.frames if "left.asp" in f.url.lower()), None)
    if left is None:
        pg = _get_inside_page(ctx)
        pg.goto(INSIDE_URL, wait_until="domcontentloaded")
        for _ in range(15):
            left = next((f for f in pg.frames if "left.asp" in f.url.lower()), None)
            if left is not None:
                break
            pg.wait_for_timeout(1000)
    if left is None:
        raise RuntimeError("Chua dang nhap inside.fpt.net trong Chrome bot")
    _inside_page = left.page
    pg = left.page

    # Mo lai 'Thong tin chung' tu left.asp de lam moi phien partner.fpt.net
    left.locator("a[onclick*='partner.fpt.net/par-transition']").first.dispatch_event("click")
    pg.wait_for_timeout(3000)

    par = None
    for _ in range(30):
        par = next((f for f in pg.frames if "par-transition" in f.url.lower()), None)
        if par and par.locator(".mud-tab").count() >= 2:
            break
        pg.wait_for_timeout(1000)
    if par is None:
        raise RuntimeError("Khong mo duoc trang Thong tin chung (partner.fpt.net/par-transition)")

    # Chon tab BAO TRI (index 1)
    par.evaluate("() => { const t = document.querySelectorAll('.mud-tab')[1]; if (t) t.click(); }")
    pg.wait_for_timeout(3000)

    bt = None
    for _ in range(30):
        bt = next((f for f in pg.frames if "/bt/reportbacklog" in f.url.lower()), None)
        if bt and bt.locator(".mud-tab").count() >= 2:
            ready = bt.evaluate("""() => !!Array.from(document.querySelectorAll('button')).find(
                b => b.getBoundingClientRect().width > 0 && b.innerText.trim().startsWith('Xem b'))""")
            if ready:
                break
        pg.wait_for_timeout(1000)
    if bt is None:
        raise RuntimeError("Khong mo duoc khung Bao cao ton bao tri (/bt/reportbacklog)")

    # Chon tab TON GIO (index 1) roi bam Xem bao cao
    bt.evaluate("() => { const t = document.querySelectorAll('.mud-tab')[1]; if (t) t.click(); }")
    pg.wait_for_timeout(1000)
    bt.evaluate("""() => {
        const b = Array.from(document.querySelectorAll('button')).find(
            x => x.getBoundingClientRect().width > 0 && x.innerText.trim().startsWith('Xem b'));
        if (b) b.click();
    }""")

    # Cho bang TON GIO hien so Tong
    total_text = None
    for _ in range(45):
        total_text = bt.evaluate("""() => {
            const tb = Array.from(document.querySelectorAll('table')).find(t => t.getBoundingClientRect().width > 0);
            if (!tb) return null;
            const a = tb.querySelector('tbody tr td:last-child a');
            return a ? a.innerText.trim() : null;
        }""")
        if total_text is not None:
            break
        pg.wait_for_timeout(1000)
    if total_text is None:
        raise RuntimeError("Khong tai duoc bang Ton gio bao tri")
    if total_text == "0":
        return []

    # Bam vao so Tong de mo bang DS CHECKLIST chi tiet
    bt.evaluate("""() => {
        const tb = Array.from(document.querySelectorAll('table')).find(t => t.getBoundingClientRect().width > 0);
        const a = tb && tb.querySelector('tbody tr td:last-child a');
        if (a) a.click();
    }""")

    for _ in range(45):
        loaded = bt.evaluate("""() => {
            const tb = Array.from(document.querySelectorAll('table')).find(
                t => t.getBoundingClientRect().width > 0 && t.querySelectorAll('thead th').length > 12);
            return !!(tb && tb.querySelectorAll('tbody tr').length > 0);
        }""")
        if loaded:
            break
        pg.wait_for_timeout(1000)
    else:
        raise RuntimeError("Khong tai duoc bang DS CHECKLIST chi tiet")

    # Doc toan bo cac trang cua DS CHECKLIST
    all_rows, seen = [], set()
    for _ in range(100):
        data = bt.evaluate("""() => {
            const tb = Array.from(document.querySelectorAll('table')).find(
                t => t.getBoundingClientRect().width > 0 && t.querySelectorAll('thead th').length > 12);
            if (!tb) return null;
            const ths = Array.from(tb.querySelectorAll('thead th')).map(th => th.innerText.trim());
            const rows = Array.from(tb.querySelectorAll('tbody tr')).map(
                tr => Array.from(tr.querySelectorAll('td')).map(td => td.innerText.trim()));
            const caps = Array.from(document.querySelectorAll('.mud-table-pagination-caption')).map(e => e.innerText.trim());
            const nextBtn = document.querySelector('.mud-table-pagination-actions button[aria-label="Next page"]');
            return {ths, rows, cap: caps[caps.length - 1] || '', hasNext: !!(nextBtn && !nextBtn.disabled)};
        }""")
        if not data:
            break
        ths = data["ths"]
        for r in data["rows"]:
            if len(r) < 12:
                continue
            d = dict(zip(ths, r))
            key = (d.get("STT"), d.get("Số HĐ"))
            if key not in seen:
                seen.add(key)
                all_rows.append(d)
        if not data["hasNext"]:
            break
        prev_cap = data["cap"]
        bt.evaluate("""() => {
            const b = document.querySelector('.mud-table-pagination-actions button[aria-label="Next page"]');
            if (b) b.click();
        }""")
        for _ in range(20):
            pg.wait_for_timeout(400)
            cur_cap = bt.evaluate("""() => {
                const caps = Array.from(document.querySelectorAll('.mud-table-pagination-caption')).map(e => e.innerText.trim());
                return caps[caps.length - 1] || '';
            }""")
            if cur_cap and cur_cap != prev_cap:
                break
    return all_rows


def _open_self_cloud(page):
    """Mo khung chat 'My Documents' (Cloud cua toi) khi SDT dich la chinh tai khoan Zalo dang dang nhap."""
    page.keyboard.press("Escape")
    page.wait_for_timeout(500)
    search = page.locator("#contact-search-input")
    search.click()
    search.fill("")
    search.type("Cloud", delay=40)
    page.wait_for_timeout(1500)
    clicked = page.evaluate("""() => {
        const items = Array.from(document.querySelectorAll('.conv-item, [data-id*="Search"] div, .search-result-item'));
        const hit = items.find(e => /My\\s*Documents|Cloud của tôi/i.test(e.innerText || ''));
        if (hit) { hit.click(); return (hit.innerText || '').trim().split('\\n')[0]; }
        return null;
    }""")
    if not clicked:
        raise RuntimeError("Khong tim thay khung chat My Documents / Cloud cua toi")
    box = page.locator("#richInput")
    box.wait_for(state="visible", timeout=6000)
    log(f"SDT la chinh tai khoan Zalo dang dang nhap -> gui vao '{clicked}' (Cloud cua toi)")


def zalo_send(page, phone, message):
    page.bring_to_front()
    search = page.locator("#contact-search-input")
    search.click()
    search.fill("")
    search.type(phone, delay=40)
    result = page.get_by_text(phone, exact=True).last
    try:
        result.wait_for(state="visible", timeout=8000)
    except Exception:
        raise RuntimeError(f"Khong tim thay tai khoan Zalo cua SDT {phone}")
    result.click()
    box = page.locator("#richInput")
    try:
        box.wait_for(state="visible", timeout=4000)
    except Exception:
        btn = page.get_by_text("Nhắn tin", exact=True)
        if btn.count():
            btn.first.click()
        try:
            box.wait_for(state="visible", timeout=4000)
        except Exception:
            _open_self_cloud(page)
    page.wait_for_timeout(800)
    box.click()
    page.evaluate("""(t) => {
        const el = document.querySelector('#richInput'); el.focus();
        const dt = new DataTransfer(); dt.setData('text/plain', t);
        el.dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true}));
    }""", message)
    page.wait_for_timeout(300)
    if not (box.inner_text() or "").strip():
        page.keyboard.insert_text(message.replace("\n", " "))
    page.wait_for_timeout(400)
    page.keyboard.press("Enter")
    page.wait_for_timeout(1500)
    if (box.inner_text() or "").strip():
        raise RuntimeError("Tin nhan chua duoc gui (o nhap van con noi dung)")


def check_once(ctx, dry_run=False, phone=TARGET_PHONE):
    rows = fetch_ton_baotri(ctx)
    items = filter_checklists(rows, MIN_HOURS)
    log(f"Da doc {len(rows)} checklist bao tri -> {len(items)} ca ton >= {fmt_hours(MIN_HOURS)}h.")
    if not items:
        return
    msgs = build_messages(items, MIN_HOURS, WARN_LIMIT_HOURS)
    if dry_run:
        for i, m in enumerate(msgs, 1):
            log(f"[DRY {i}/{len(msgs)}] -> {phone}:\n{m}")
        return
    zalo = get_page(ctx, "zalo.me", ZALO_URL)
    for i, m in enumerate(msgs, 1):
        zalo_send(zalo, phone, m)
        log(f"[OK] Da gui tin {i}/{len(msgs)} toi {phone}")
        if i < len(msgs):
            time.sleep(2)


def run(dry_run=False, once=False, phone=TARGET_PHONE, delay_first=False):
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        ctx = open_browser(p)
        get_page(ctx, "inside.fpt.net", INSIDE_URL)
        if not dry_run:
            get_page(ctx, "zalo.me", ZALO_URL)
        if once:
            check_once(ctx, dry_run=dry_run, phone=phone)
            return
        log(f"Bat dau theo doi checklist bao tri >= {fmt_hours(MIN_HOURS)}h, moi {INTERVAL_MINUTES} phut -> Zalo {phone}.")
        if delay_first:
            log(f"Cho {INTERVAL_MINUTES} phut toi lan kiem tra tiep theo...")
            time.sleep(INTERVAL_MINUTES * 60)
        while True:
            started = time.monotonic()
            try:
                check_once(ctx, dry_run=dry_run, phone=phone)
            except Exception as e:
                log(f"[LOI] {e}")
                if "has been closed" in str(e):
                    log("Chrome/tab da bi dong, thoat de khoi dong lai.")
                    return
            wait = max(0, INTERVAL_MINUTES * 60 - (time.monotonic() - started))
            time.sleep(wait)


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true", help="Chi in noi dung, khong gui Zalo")
    ap.add_argument("--once", action="store_true", help="Chay 1 lan roi thoat")
    ap.add_argument("--delay-first", action="store_true", help="Cho 1 chu ky truoc khi gui lan dau")
    ap.add_argument("--phone", default=TARGET_PHONE, help="SDT Zalo nhan canh bao")
    ap.add_argument("--excel", metavar="FILE", help="Doc tu file Excel Bao_Cao_Chi_Tiet_Ton_Bao_Tri thay vi inside.fpt.net")
    args = ap.parse_args()
    if args.excel:
        rows = read_excel_rows(args.excel)
        items = filter_checklists(rows, MIN_HOURS)
        print(f"Doc {len(rows)} dong -> {len(items)} ca ton >= {fmt_hours(MIN_HOURS)}h")
        for m in build_messages(items, MIN_HOURS, WARN_LIMIT_HOURS):
            print("\n" + m)
    else:
        run(dry_run=args.dry_run, once=args.once, phone=args.phone, delay_first=args.delay_first)

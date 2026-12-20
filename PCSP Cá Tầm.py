<<<<<<< HEAD
# -*- coding: utf-8 -*-
"""
Cập nhật số liệu hằng ngày cho trang «PCSP dầu Cá Tầm».

Lấy số từ svodka.vsp (mục 15.1, 15.3, 15.5, 4.1) theo đúng quy trình trong
project «Web theo dõi PCSP Cá Tầm», rồi:
1. in bảng tóm tắt ra màn hình;
2. ghi file  pcsp_YYYY-MM-DD.json  (6 phần D, D3, C5, R13, VR, VS cho từng ngày);
3. (tuỳ chọn, --html) sửa trực tiếp 6 chỗ trong một bản index.html của trang;
4. (tuỳ chọn, --push) tự động add/commit/push file .json và index.html lên GitHub.

Phải chạy trên máy vào được mạng VSP (svodka.vsp).

Cài đặt (một lần):
    pip install playwright openpyxl
    (dùng Google Chrome đã cài sẵn trên máy, không cần "playwright install")

Ví dụ:
    python "PCSP Cá Tầm.py"                                      # lấy ngày hôm qua
    python "PCSP Cá Tầm.py" 2026-12-19 --html index.html --push  # sửa HTML và đẩy GitHub
"""
import argparse
import datetime as dt
import io
import json
import math
import re
import subprocess
import sys
import zipfile
import time
from pathlib import Path
from urllib.parse import quote

import openpyxl
from playwright.sync_api import sync_playwright

BASE = "http://svodka.vsp"
URL_151 = BASE + "/KhaiThacBomEps.aspx"
URL_155 = BASE + "/BC15_5/vanchuyendau1.aspx"
URL_41 = BASE + "/TauDauHangNgay.aspx"
URL_153 = BASE + "/dieudo/platform/"

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


# ----------------------------------------------------------------- tiện ích
def num(s):
    """'1 079,9' / '1079.9' / '57,95%' -> float; rỗng -> None."""
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return None if (isinstance(s, float) and math.isnan(s)) else float(s)
    s = str(s).replace("\xa0", "").replace(" ", "").replace("%", "").strip()
    if s in ("", "-", "—"):
        return None
    if "," in s and "." in s:
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def clean(x, nd=2):
    """Làm tròn, bỏ .0 cho đẹp khi ghi JSON."""
    if x is None:
        return None
    x = round(float(x), nd)
    return int(x) if x.is_integer() else x


_LOOK = str.maketrans("АВЕКМНОРСТХаеорсху", "ABEKMHOPCTXaeopcxy")


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).translate(_LOOK).lower()


def log(*a):
    print(*a, flush=True)


# JS dùng chung: lấy control DevExpress theo id
JS_C = """
window.__C = function(id){
  try { var c = ASPx.GetControlCollection().Get(id); if (c) return c; } catch(e) {}
  try { return ASPxClientControl.GetControlCollection().GetByName(id); } catch(e) {}
  return window[id] || null;
};
"""

JS_SET_DATES = JS_C + """
([ids, y, m, d]) => { ids.forEach(id => __C(id).SetDate(new Date(y, m-1, d))); return true; }
"""

# Chọn đúng các mục trong listbox có checkbox (bỏ chọn các mục khác).
JS_LISTBOX = JS_C + """
([ddId, lbId, wanted]) => {
  var dd = __C(ddId); if (dd && dd.ShowDropDown) dd.ShowDropDown();
  var lb = __C(lbId); if (!lb) return 'NO_LISTBOX';
  var n = lb.GetItemCount(), picked = [];
  for (var i = 0; i < n; i++) {
    var t = (lb.GetItem(i).text || '').trim();
    var want = wanted.some(w => t.toUpperCase() === w.toUpperCase());
    var sel = lb.GetSelectedIndices().indexOf(i) >= 0;
    if (want !== sel) lb.GetItemCheckBoxInput(i).click();
    if (want) picked.push(t);
  }
  if (dd && dd.HideDropDown) dd.HideDropDown();
  var now = lb.GetSelectedIndices().map(i => lb.GetItem(i).text.trim());
  return JSON.stringify(now);
}
"""

JS_GRID = """
(id) => {
  var g = document.getElementById(id); if (!g) return null;
  var rows = g.querySelectorAll('tr[id*="DXDataRow"]');
  if (!rows.length) rows = g.querySelectorAll('tr.dxgvDataRow, tr[class*="dxgvDataRow"]');
  return Array.from(rows).map(tr => Array.from(tr.children).map(td => td.innerText.replace(/\\s+/g,' ').trim()));
}
"""


def click_view(page, btn_id):
    """Bấm «Просмотр»; nút này tải lại cả trang."""
    try:
        with page.expect_navigation(timeout=90000):
            page.evaluate(JS_C + "(id) => __C(id).DoClick()", btn_id)
    except Exception:
        page.wait_for_load_state("networkidle", timeout=90000)
    page.wait_for_load_state("networkidle", timeout=90000)
    time.sleep(1.5)


# ------------------------------------------------------------- mục 15.1
def lay_151(page, day):
    page.goto(URL_151, wait_until="networkidle", timeout=90000)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ngayNhapPicker", "ctl00_MainContent_todatePicker"],
                                 day.year, day.month, day.day])
    sel = page.evaluate(JS_LISTBOX, ["ctl00_MainContent_listGian",
                                     "ctl00_MainContent_listGian_DDD_DDTC_listBox",
                                     ["RP-1", "RP-2", "CTC-01"]])
    log("   15.1 đã chọn ГТС:", sel)
    click_view(page, "ctl00_MainContent_View_GiengBtn")

    out = {"cata_rp2": None, "cum_rp2": None, "cum_rp1": None, "ctc1": None}

    # 1.2 Откачка на УБН
    gts = None
    for cells in page.evaluate(JS_GRID, "ctl00_MainContent_gridTauDau") or []:
        for c in cells:
            if re.match(r"^(RP-\d|CTC-\d)", c):
                gts = c
                break
        j = next((i for i, c in enumerate(cells) if "VSP-02" in c), None)
        if j is None or len(cells) <= j + 10:
            continue
        vals = (num(cells[j + 1]), num(cells[j + 3]), num(cells[j + 10]))
        d = cells[j]
        if gts and gts.startswith("RP-1") and d.startswith("7.") and "ВСП" in d:
            out["cum_rp1"] = vals
        elif gts and gts.startswith("RP-2") and d.startswith("7.") and "ВСП" in d:
            out["cum_rp2"] = vals
        elif gts and gts.startswith("RP-2") and d.startswith("12.") and "CTC" in d.upper():
            out["cata_rp2"] = vals

    # 1.1 Добыча, закачка — dòng CTC-01
    for cells in page.evaluate(JS_GRID, "ctl00_MainContent_gridKhaiThacBomEp") or []:
        k = next((i for i, c in enumerate(cells) if c.startswith("CTC-01")), None)
        if k is not None and len(cells) > k + 10:
            out["ctc1"] = (num(cells[k + 1]), num(cells[k + 4]), num(cells[k + 10]))
            break
    return out


# ------------------------------------------------------------- mục 15.5
def lay_155(page, d1, d2, tmpdir):
    page.goto(URL_155, wait_until="networkidle", timeout=90000)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_FromDatePicker"], d1.year, d1.month, d1.day])
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ToDatePicker"], d2.year, d2.month, d2.day])
    click_view(page, "ctl00_MainContent_View_GiengBtn")
    with page.expect_download(timeout=180000) as dl:
        page.evaluate(JS_C + "(id) => __C(id).DoClick()", "ctl00_MainContent_ASPxButton1")
    f = Path(tmpdir) / f"15_5_{d1:%Y%m%d}_{d2:%Y%m%d}.xlsx"
    dl.value.save_as(f)
    fixed_f = Path(str(f) + "_fixed.xlsx")
    with zipfile.ZipFile(f, "r") as zin, zipfile.ZipFile(fixed_f, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = re.sub(rb'\s*xxid="[^"]*"', b"", data)
            zout.writestr(item, data)
    wb = openpyxl.load_workbook(fixed_f, data_only=True)

    res = {}
    day = d1
    while day <= d2:
        names = [f"{day.month}_{day.day}_{day.year}", f"{day.month:02d}_{day.day:02d}_{day.year}"]
        ws = next((wb[n] for n in names if n in wb.sheetnames), None)
        res[day] = doc_sheet_155(ws) if ws else None
        day += dt.timedelta(days=1)
    return res


def doc_sheet_155(ws):
    blocks = {}
    a = b = None
    for r in range(1, ws.max_row + 1):
        va, vb = ws.cell(r, 1).value, ws.cell(r, 2).value
        if va not in (None, ""):
            a, b = str(va).strip(), None
        if vb not in (None, ""):
            b = str(vb).strip()
        lab = str(ws.cell(r, 3).value or "").strip()
        if not a or not lab:
            continue
        blk = blocks.setdefault((a, b or ""), {})
        v = num(ws.cell(r, 9).value)
        for key, label in (("qj", "Qж, м3/4-24h Today"), ("qn", "Qн, т/4-24h Today"),
                           ("w", "% воды для расчета Qн")):
            if norm(lab) == norm(label) and key not in blk:
                blk[key] = v

    def pick(cond):
        for (a, b), v in blocks.items():
            if cond(a, b):
                return (v.get("qj"), v.get("qn"), v.get("w"))
        return None

    ctc1 = pick(lambda a, b: a.startswith("CTC-01") and "RP-2" in b)
    if ctc1 and not ctc1[2]:
        ctc1 = (ctc1[0], ctc1[1], None)
    return {
        "cum_rp1": pick(lambda a, b: a == "RP-1" and "УБН" in b),
        "cum_rp2": pick(lambda a, b: a.startswith("RP-2 (+") and "УБН" in b),
        "cata_rp2": pick(lambda a, b: a.startswith("CTC-01") and "УБН" in b),
        "ctc1": ctc1,
    }


# ------------------------------------------------------------- mục 15.3
def tai_153(ctx, day, kind):
    ten = [f"{day:%d%m%y}-{kind}.xlsx"]
    if kind == "rp1":
        ten.append(f"{day:%d%m%y}-pr1.xlsx")
    thu_muc = ["", f"Archiv {day:%Y}/{day:%m}/", f"Archiv {day:%Y}/{day:%m.%Y}/"]
    for t in thu_muc:
        for n in ten:
            url = URL_153 + quote(t + n)
            try:
                r = ctx.request.get(url, timeout=60000)
            except Exception:
                continue
            if r.ok:
                body = r.body()
                if body[:2] == b"PK":
                    return body, t + n
    return None, None


def lay_153(ctx, day):
    out = {"rp2": None, "rp1": None, "file": []}
    body, name = tai_153(ctx, day, "rp2")
    if body:
        out["file"].append(name)
        ws = openpyxl.load_workbook(io.BytesIO(body), data_only=True)["SVODKA-RP2"]
        nm = {}
        for r in range(1, 80):
            lab = ws.cell(r, 30).value
            if lab is None:
                continue
            c = ws.cell(r, 33)
            for key, label in (("qj", "Qж, м3"), ("qn", "Qн, тн"), ("w", "% Н2O")):
                if norm(lab) == norm(label) and key not in nm:
                    v = num(c.value)
                    if key == "w" and v is not None and "%" in (c.number_format or ""):
                        v *= 100
                    nm[key] = v
        i7 = num(ws["I7"].value)
        out["rp2"] = {
            "cata": (clean(nm.get("qj"), 1), clean(nm.get("qn"), 1), clean(nm.get("w"), 1)),
            "cum": (clean(num(ws["J7"].value)), clean(num(ws["N7"].value)),
                    clean(i7 * 100 if i7 is not None else None)),
            "massomer": clean(num(ws["E17"].value)),
            "_kiem_tra_G7": str(ws["G7"].value or ""),
        }
    body, name = tai_153(ctx, day, "rp1")
    if body:
        out["file"].append(name)
        ws = openpyxl.load_workbook(io.BytesIO(body), data_only=True)["SVODKA"]
        hdr = None
        for r in range(20, 90):
            if any("ОТКАЧКА НЕФТИ" in str(ws.cell(r, c).value or "").upper() for c in range(1, 8)):
                hdr = r
                break
        if hdr:
            for r in range(hdr + 1, hdr + 10):
                k, o = num(ws.cell(r, 11).value), num(ws.cell(r, 15).value)
                if k is not None and o is not None:
                    out["rp1"] = (clean(k), clean(o), clean(num(ws.cell(r, 9).value)))
                    break
    return out


# ------------------------------------------------------------- mục 4.1
def lay_41(page, d1, d2):
    page.goto(URL_41, wait_until="networkidle", timeout=90000)
    sel = page.evaluate(JS_LISTBOX, ["ctl00_MainContent_listGian",
                                     "ctl00_MainContent_listGian_DDD_DDTC_listBox", ["VSP-02"]])
    log("   4.1 đã chọn УБН:", sel)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ngayNhapPicker"], d1.year, d1.month, d1.day])
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_todatePicker"], d2.year, d2.month, d2.day])
    click_view(page, "ctl00_MainContent_View_GiengBtn")

    def theo_ngay(grid, getter):
        res = {}
        for cells in page.evaluate(JS_GRID, grid) or []:
            m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", cells[0] if cells else "")
            if m:
                res[dt.date(int(m[3]), int(m[2]), int(m[1]))] = getter(cells)
        return res

    md = theo_ngay("ctl00_MainContent_gridThongSoCongNghe", lambda c: num(c[3]) if len(c) > 3 else None)
    a = theo_ngay("ctl00_MainContent_gridLuongDauVaom3a", lambda c: num(c[-1]))
    t = theo_ngay("ctl00_MainContent_gridLuongDauVao", lambda c: num(c[-1]))
    b = theo_ngay("ctl00_MainContent_gridLuongDauVaom3", lambda c: num(c[-1]))
    res = {}
    day = d1
    while day <= d2:
        res[day] = {"md": md.get(day), "v12a": a.get(day), "v12": t.get(day), "v12b": b.get(day)}
        day += dt.timedelta(days=1)
    return res


# ------------------------------------------------------------- ghép số
def ghep(day, s151, s153, s155, s41):
    k = day.isoformat()
    t3 = lambda v: [clean(x) for x in v] if v else [None, None, None]
    s155 = s155 or {}
    D = [k] + t3(s151.get("cata_rp2")) + t3(s151.get("cum_rp2")) + t3(s151.get("cum_rp1")) \
        + t3(s151.get("ctc1")) + t3(s155.get("cata_rp2")) + t3(s155.get("cum_rp2")) + t3(s155.get("cum_rp1"))
    rp2 = s153.get("rp2")
    D3 = (list(rp2["cata"]) + list(rp2["cum"]) + [rp2["massomer"]]) if rp2 else [None] * 7
    C5 = t3(s155.get("ctc1"))
    R13 = list(s153["rp1"]) if s153.get("rp1") else [None] * 3
    v = s41 or {}
    nuoc = None
    if v.get("v12b") and v.get("v12a") is not None:
        nuoc = (v["v12b"] - v["v12a"]) / v["v12b"] * 100
    VR = [clean(v.get("v12b")), clean(v.get("v12")), clean(nuoc)]
    VS = [clean(v.get("md")), clean(v.get("v12a"))]

    thieu = []
    for ten, key in (("15.1 Cá Tầm RP-2", "cata_rp2"), ("15.1 cụm RP-2", "cum_rp2"),
                     ("15.1 cụm RP-1", "cum_rp1"), ("15.1 CTC-1", "ctc1")):
        if not s151.get(key):
            thieu.append(ten)
    for ten, key in (("15.5 Cá Tầm RP-2", "cata_rp2"), ("15.5 cụm RP-2", "cum_rp2"),
                     ("15.5 cụm RP-1", "cum_rp1"), ("15.5 CTC-1", "ctc1")):
        if not (s155.get(key) and s155[key][0]):
            thieu.append(ten)
    if not rp2:
        thieu.append("15.3 rp2")
    if not s153.get("rp1"):
        thieu.append("15.3 rp1")
    for ten, key in (("4.1 ∑Md", "md"), ("4.1 1.2a", "v12a"), ("4.1 1.2", "v12"), ("4.1 1.2b", "v12b")):
        if v.get(key) is None:
            thieu.append(ten)
    return {"ngay": k, "D": D, "D3": D3, "C5": C5, "R13": R13, "VR": VR, "VS": VS,
            "thieu": thieu, "file_15_3": s153.get("file", [])}


# ------------------------------------------------------------- sửa HTML
def _obj_anchor(html, name):
    if name == "VS":
        m = re.search(r"\};\s*var NM=", html)
    else:
        m = re.search(r"\};\s*D\.forEach\(function\(r\)\{var x=" + name + r"\[", html)
    if not m:
        raise ValueError(f"Không tìm thấy cuối đối tượng {name}")
    start = html.rfind(name + "={", 0, m.start())
    if start < 0:
        raise ValueError(f"Không tìm thấy đầu đối tượng {name}")
    return start, m.start()


def sua_html(html, rec):
    k = rec["ngay"]
    js = lambda v: json.dumps(v, ensure_ascii=False, separators=(",", ":"))
    row = js(rec["D"])
    pat = re.compile(r'\["' + k + r'",[^\[\]]*\]')
    end = html.index("]],WF=")
    if pat.search(html[:end + 1]):
        html = pat.sub(row, html, count=1)
    else:
        html = html[:end] + "]," + row + html[end + 1:]
    for name in ("D3", "C5", "R13", "VR", "VS"):
        s, e = _obj_anchor(html, name)
        body = html[s:e]
        item = '"' + k + '":' + js(rec[name])
        p2 = re.compile(r'"' + k + r'":\[[^\[\]]*\]')
        if p2.search(body):
            body = p2.sub(item, body, count=1)
        else:
            body = body + ("," if not body.endswith("{") else "") + item
        html = html[:s] + body + html[e:]
    return html


# ------------------------------------------------------------- đẩy GitHub
def run_git(args, cwd):
    return subprocess.run(
        ["git", *args],
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def day_len_git(repo_dir: Path, files: list[Path], message: str, branch: str = "main"):
    if not (repo_dir / ".git").exists():
        log("[Git] Chưa khởi tạo repository (.git). Bỏ qua push.")
        return

    rel_files = []
    for f in files:
        p = f.resolve()
        if not p.exists():
            continue
        try:
            rel_files.append(str(p.relative_to(repo_dir.resolve())))
        except ValueError:
            log(f"[Git] File nằm ngoài repo, bỏ qua: {p}")

    if not rel_files:
        log("[Git] Không có file hợp lệ để đẩy.")
        return

    r = run_git(["add", "--", *rel_files], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git add:", r.stderr.strip() or r.stdout.strip())
        return

    diff = run_git(["diff", "--cached", "--quiet"], repo_dir)
    if diff.returncode == 0:
        log("[Git] Không có thay đổi mới để commit.")
        return

    r = run_git(["commit", "-m", message], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git commit:", r.stderr.strip() or r.stdout.strip())
        return

    r = run_git(["push", "origin", branch], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git push:", r.stderr.strip() or r.stdout.strip())
        return

    log(f"[Git] Đã đẩy lên GitHub ({branch}): {', '.join(rel_files)}")


# ------------------------------------------------------------- in bảng
def in_bang(rec):
    D = rec["D"]
    f = lambda v: "—" if v is None else f"{v:g}"
    t = lambda a: " / ".join(f(x) for x in a)
    log(f"\n=== {rec['ngay']} ===")
    log(f"{'Nguồn':<16}{'15.1':<26}{'15.3':<26}{'15.5':<26}")
    log(f"{'Cá Tầm RP-2':<16}{t(D[1:4]):<26}{t(rec['D3'][0:3]):<26}{t(D[13:16]):<26}")
    log(f"{'Cụm RP-2':<16}{t(D[4:7]):<26}{t(rec['D3'][3:6]):<26}{t(D[16:19]):<26}")
    log(f"{'Cụm RP-1':<16}{t(D[7:10]):<26}{t(rec['R13']):<26}{t(D[19:22]):<26}")
    log(f"{'Cá Tầm CTC-1':<16}{t(D[10:13]):<26}{'массомер ' + f(rec['D3'][6]):<26}{t(rec['C5']):<26}")
    log(f"Dầu tại VSP-02 (lỏng/dầu/nước): {t(rec['VR'])}   ∑Md: {f(rec['VS'][0])}   V incoming oil: {f(rec['VS'][1])}")
    log("Còn thiếu: " + (", ".join(rec["thieu"]) if rec["thieu"] else "không — ĐỦ"))


# ------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Lấy số PCSP Cá Tầm từ svodka.vsp")
    ap.add_argument("ngay", nargs="*", help="YYYY-MM-DD (mặc định: hôm qua)")
    ap.add_argument("--tu"), ap.add_argument("--den")
    ap.add_argument("--doi-chieu", help="Một ngày đã có trên trang, lấy lại để so")
    ap.add_argument("--html", help="Đường dẫn index.html cần sửa (tuỳ chọn)")
    ap.add_argument("--push", action="store_true", help="Tự động commit & push .json / index.html lên GitHub")
    ap.add_argument("--branch", default="main", help="Nhánh GitHub (mặc định: main)")
    ap.add_argument("--chrome", default="chrome", help="chrome | msedge")
    ap.add_argument("--profile", default=str(Path.home() / ".pcsp_chrome_profile"))
    ap.add_argument("--an", action="store_true", help="Chạy ẩn cửa sổ trình duyệt")
    a = ap.parse_args()

    days = [dt.date.fromisoformat(x) for x in a.ngay]
    if a.tu:
        d, d2 = dt.date.fromisoformat(a.tu), dt.date.fromisoformat(a.den or a.tu)
        while d <= d2:
            days.append(d)
            d += dt.timedelta(days=1)
    if not days:
        days = [dt.date.today() - dt.timedelta(days=1)]
    if a.doi_chieu:
        days.append(dt.date.fromisoformat(a.doi_chieu))
    days = sorted(set(days))
    d1, d2 = days[0], days[-1]
    tmp = Path("pcsp_tmp")
    tmp.mkdir(exist_ok=True)

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            a.profile, channel=a.chrome, headless=a.an, accept_downloads=True,
            args=["--auth-server-allowlist=*.vsp,svodka.vsp"])
        page = ctx.new_page()
        log(f"Lấy 4.1 ({d1} → {d2}) ...")
        s41 = lay_41(page, d1, d2)
        log(f"Lấy 15.5 ({d1} → {d2}) ...")
        s155 = lay_155(page, d1, d2, tmp)
        recs = []
        for day in days:
            log(f"Lấy 15.1 và 15.3 ngày {day} ...")
            s151 = lay_151(page, day)
            s153 = lay_153(ctx, day)
            recs.append(ghep(day, s151, s153, s155.get(day), s41.get(day)))
        ctx.close()

    for r in recs:
        in_bang(r)
    out = Path(f"pcsp_{d2.isoformat()}.json")
    out.write_text(json.dumps(recs, ensure_ascii=False, indent=1), encoding="utf-8")
    log(f"\nĐã ghi {out.resolve()}")

    files_to_push = [out]
    if a.html:
        hp = Path(a.html)
        html = hp.read_text(encoding="utf-8")
        for r in recs:
            if a.doi_chieu and r["ngay"] == a.doi_chieu:
                continue
            html = sua_html(html, r)
        bak = hp.with_suffix(".bak.html")
        bak.write_text(hp.read_text(encoding="utf-8"), encoding="utf-8")
        hp.write_text(html, encoding="utf-8")
        log(f"Đã sửa {hp} (bản cũ: {bak})")
        files_to_push.append(hp)

    if a.push:
        repo_dir = Path(__file__).resolve().parent
        msg = f"Update PCSP {d2.isoformat()}"
        day_len_git(repo_dir, files_to_push, msg, branch=a.branch)


if __name__ == "__main__":
    main()
=======
# -*- coding: utf-8 -*-
"""
Cập nhật số liệu hằng ngày cho trang «PCSP dầu Cá Tầm».

Lấy số từ svodka.vsp (mục 15.1, 15.3, 15.5, 4.1) theo đúng quy trình trong
project «Web theo dõi PCSP Cá Tầm», rồi:
1. in bảng tóm tắt ra màn hình;
2. ghi file  pcsp_YYYY-MM-DD.json  (6 phần D, D3, C5, R13, VR, VS cho từng ngày);
3. (tuỳ chọn, --html) sửa trực tiếp 6 chỗ trong một bản index.html của trang;
4. (tuỳ chọn, --push) tự động add/commit/push file .json và index.html lên GitHub.

Phải chạy trên máy vào được mạng VSP (svodka.vsp).

Cài đặt (một lần):
    pip install playwright openpyxl
    (dùng Google Chrome đã cài sẵn trên máy, không cần "playwright install")

Ví dụ:
    python "PCSP Cá Tầm.py"                                      # lấy ngày hôm qua
    python "PCSP Cá Tầm.py" 2026-12-19 --html index.html --push  # sửa HTML và đẩy GitHub
"""
import argparse
import datetime as dt
import io
import json
import math
import re
import subprocess
import sys
import zipfile
import time
from pathlib import Path
from urllib.parse import quote

import openpyxl
from playwright.sync_api import sync_playwright

BASE = "http://svodka.vsp"
URL_151 = BASE + "/KhaiThacBomEps.aspx"
URL_155 = BASE + "/BC15_5/vanchuyendau1.aspx"
URL_41 = BASE + "/TauDauHangNgay.aspx"
URL_153 = BASE + "/dieudo/platform/"

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


# ----------------------------------------------------------------- tiện ích
def num(s):
    """'1 079,9' / '1079.9' / '57,95%' -> float; rỗng -> None."""
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return None if (isinstance(s, float) and math.isnan(s)) else float(s)
    s = str(s).replace("\xa0", "").replace(" ", "").replace("%", "").strip()
    if s in ("", "-", "—"):
        return None
    if "," in s and "." in s:
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def clean(x, nd=2):
    """Làm tròn, bỏ .0 cho đẹp khi ghi JSON."""
    if x is None:
        return None
    x = round(float(x), nd)
    return int(x) if x.is_integer() else x


_LOOK = str.maketrans("АВЕКМНОРСТХаеорсху", "ABEKMHOPCTXaeopcxy")


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).translate(_LOOK).lower()


def log(*a):
    print(*a, flush=True)


# JS dùng chung: lấy control DevExpress theo id
JS_C = """
window.__C = function(id){
  try { var c = ASPx.GetControlCollection().Get(id); if (c) return c; } catch(e) {}
  try { return ASPxClientControl.GetControlCollection().GetByName(id); } catch(e) {}
  return window[id] || null;
};
"""

JS_SET_DATES = JS_C + """
([ids, y, m, d]) => { ids.forEach(id => __C(id).SetDate(new Date(y, m-1, d))); return true; }
"""

# Chọn đúng các mục trong listbox có checkbox (bỏ chọn các mục khác).
JS_LISTBOX = JS_C + """
([ddId, lbId, wanted]) => {
  var dd = __C(ddId); if (dd && dd.ShowDropDown) dd.ShowDropDown();
  var lb = __C(lbId); if (!lb) return 'NO_LISTBOX';
  var n = lb.GetItemCount(), picked = [];
  for (var i = 0; i < n; i++) {
    var t = (lb.GetItem(i).text || '').trim();
    var want = wanted.some(w => t.toUpperCase() === w.toUpperCase());
    var sel = lb.GetSelectedIndices().indexOf(i) >= 0;
    if (want !== sel) lb.GetItemCheckBoxInput(i).click();
    if (want) picked.push(t);
  }
  if (dd && dd.HideDropDown) dd.HideDropDown();
  var now = lb.GetSelectedIndices().map(i => lb.GetItem(i).text.trim());
  return JSON.stringify(now);
}
"""

JS_GRID = """
(id) => {
  var g = document.getElementById(id); if (!g) return null;
  var rows = g.querySelectorAll('tr[id*="DXDataRow"]');
  if (!rows.length) rows = g.querySelectorAll('tr.dxgvDataRow, tr[class*="dxgvDataRow"]');
  return Array.from(rows).map(tr => Array.from(tr.children).map(td => td.innerText.replace(/\\s+/g,' ').trim()));
}
"""


def click_view(page, btn_id):
    """Bấm «Просмотр»; nút này tải lại cả trang."""
    try:
        with page.expect_navigation(timeout=90000):
            page.evaluate(JS_C + "(id) => __C(id).DoClick()", btn_id)
    except Exception:
        page.wait_for_load_state("networkidle", timeout=90000)
    page.wait_for_load_state("networkidle", timeout=90000)
    time.sleep(1.5)


# ------------------------------------------------------------- mục 15.1
def lay_151(page, day):
    page.goto(URL_151, wait_until="networkidle", timeout=90000)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ngayNhapPicker", "ctl00_MainContent_todatePicker"],
                                 day.year, day.month, day.day])
    sel = page.evaluate(JS_LISTBOX, ["ctl00_MainContent_listGian",
                                     "ctl00_MainContent_listGian_DDD_DDTC_listBox",
                                     ["RP-1", "RP-2", "CTC-01"]])
    log("   15.1 đã chọn ГТС:", sel)
    click_view(page, "ctl00_MainContent_View_GiengBtn")

    out = {"cata_rp2": None, "cum_rp2": None, "cum_rp1": None, "ctc1": None}

    # 1.2 Откачка на УБН
    gts = None
    for cells in page.evaluate(JS_GRID, "ctl00_MainContent_gridTauDau") or []:
        for c in cells:
            if re.match(r"^(RP-\d|CTC-\d)", c):
                gts = c
                break
        j = next((i for i, c in enumerate(cells) if "VSP-02" in c), None)
        if j is None or len(cells) <= j + 10:
            continue
        vals = (num(cells[j + 1]), num(cells[j + 3]), num(cells[j + 10]))
        d = cells[j]
        if gts and gts.startswith("RP-1") and d.startswith("7.") and "ВСП" in d:
            out["cum_rp1"] = vals
        elif gts and gts.startswith("RP-2") and d.startswith("7.") and "ВСП" in d:
            out["cum_rp2"] = vals
        elif gts and gts.startswith("RP-2") and d.startswith("12.") and "CTC" in d.upper():
            out["cata_rp2"] = vals

    # 1.1 Добыча, закачка — dòng CTC-01
    for cells in page.evaluate(JS_GRID, "ctl00_MainContent_gridKhaiThacBomEp") or []:
        k = next((i for i, c in enumerate(cells) if c.startswith("CTC-01")), None)
        if k is not None and len(cells) > k + 10:
            out["ctc1"] = (num(cells[k + 1]), num(cells[k + 4]), num(cells[k + 10]))
            break
    return out


# ------------------------------------------------------------- mục 15.5
def lay_155(page, d1, d2, tmpdir):
    page.goto(URL_155, wait_until="networkidle", timeout=90000)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_FromDatePicker"], d1.year, d1.month, d1.day])
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ToDatePicker"], d2.year, d2.month, d2.day])
    click_view(page, "ctl00_MainContent_View_GiengBtn")
    with page.expect_download(timeout=180000) as dl:
        page.evaluate(JS_C + "(id) => __C(id).DoClick()", "ctl00_MainContent_ASPxButton1")
    f = Path(tmpdir) / f"15_5_{d1:%Y%m%d}_{d2:%Y%m%d}.xlsx"
    dl.value.save_as(f)
    fixed_f = Path(str(f) + "_fixed.xlsx")
    with zipfile.ZipFile(f, "r") as zin, zipfile.ZipFile(fixed_f, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                data = re.sub(rb'\s*xxid="[^"]*"', b"", data)
            zout.writestr(item, data)
    wb = openpyxl.load_workbook(fixed_f, data_only=True)

    res = {}
    day = d1
    while day <= d2:
        names = [f"{day.month}_{day.day}_{day.year}", f"{day.month:02d}_{day.day:02d}_{day.year}"]
        ws = next((wb[n] for n in names if n in wb.sheetnames), None)
        res[day] = doc_sheet_155(ws) if ws else None
        day += dt.timedelta(days=1)
    return res


def doc_sheet_155(ws):
    blocks = {}
    a = b = None
    for r in range(1, ws.max_row + 1):
        va, vb = ws.cell(r, 1).value, ws.cell(r, 2).value
        if va not in (None, ""):
            a, b = str(va).strip(), None
        if vb not in (None, ""):
            b = str(vb).strip()
        lab = str(ws.cell(r, 3).value or "").strip()
        if not a or not lab:
            continue
        blk = blocks.setdefault((a, b or ""), {})
        v = num(ws.cell(r, 9).value)
        for key, label in (("qj", "Qж, м3/4-24h Today"), ("qn", "Qн, т/4-24h Today"),
                           ("w", "% воды для расчета Qн")):
            if norm(lab) == norm(label) and key not in blk:
                blk[key] = v

    def pick(cond):
        for (a, b), v in blocks.items():
            if cond(a, b):
                return (v.get("qj"), v.get("qn"), v.get("w"))
        return None

    ctc1 = pick(lambda a, b: a.startswith("CTC-01") and "RP-2" in b)
    if ctc1 and not ctc1[2]:
        ctc1 = (ctc1[0], ctc1[1], None)
    return {
        "cum_rp1": pick(lambda a, b: a == "RP-1" and "УБН" in b),
        "cum_rp2": pick(lambda a, b: a.startswith("RP-2 (+") and "УБН" in b),
        "cata_rp2": pick(lambda a, b: a.startswith("CTC-01") and "УБН" in b),
        "ctc1": ctc1,
    }


# ------------------------------------------------------------- mục 15.3
def tai_153(ctx, day, kind):
    ten = [f"{day:%d%m%y}-{kind}.xlsx"]
    if kind == "rp1":
        ten.append(f"{day:%d%m%y}-pr1.xlsx")
    thu_muc = ["", f"Archiv {day:%Y}/{day:%m}/", f"Archiv {day:%Y}/{day:%m.%Y}/"]
    for t in thu_muc:
        for n in ten:
            url = URL_153 + quote(t + n)
            try:
                r = ctx.request.get(url, timeout=60000)
            except Exception:
                continue
            if r.ok:
                body = r.body()
                if body[:2] == b"PK":
                    return body, t + n
    return None, None


def lay_153(ctx, day):
    out = {"rp2": None, "rp1": None, "file": []}
    body, name = tai_153(ctx, day, "rp2")
    if body:
        out["file"].append(name)
        ws = openpyxl.load_workbook(io.BytesIO(body), data_only=True)["SVODKA-RP2"]
        nm = {}
        for r in range(1, 80):
            lab = ws.cell(r, 30).value
            if lab is None:
                continue
            c = ws.cell(r, 33)
            for key, label in (("qj", "Qж, м3"), ("qn", "Qн, тн"), ("w", "% Н2O")):
                if norm(lab) == norm(label) and key not in nm:
                    v = num(c.value)
                    if key == "w" and v is not None and "%" in (c.number_format or ""):
                        v *= 100
                    nm[key] = v
        i7 = num(ws["I7"].value)
        out["rp2"] = {
            "cata": (clean(nm.get("qj"), 1), clean(nm.get("qn"), 1), clean(nm.get("w"), 1)),
            "cum": (clean(num(ws["J7"].value)), clean(num(ws["N7"].value)),
                    clean(i7 * 100 if i7 is not None else None)),
            "massomer": clean(num(ws["E17"].value)),
            "_kiem_tra_G7": str(ws["G7"].value or ""),
        }
    body, name = tai_153(ctx, day, "rp1")
    if body:
        out["file"].append(name)
        ws = openpyxl.load_workbook(io.BytesIO(body), data_only=True)["SVODKA"]
        hdr = None
        for r in range(20, 90):
            if any("ОТКАЧКА НЕФТИ" in str(ws.cell(r, c).value or "").upper() for c in range(1, 8)):
                hdr = r
                break
        if hdr:
            for r in range(hdr + 1, hdr + 10):
                k, o = num(ws.cell(r, 11).value), num(ws.cell(r, 15).value)
                if k is not None and o is not None:
                    out["rp1"] = (clean(k), clean(o), clean(num(ws.cell(r, 9).value)))
                    break
    return out


# ------------------------------------------------------------- mục 4.1
def lay_41(page, d1, d2):
    page.goto(URL_41, wait_until="networkidle", timeout=90000)
    sel = page.evaluate(JS_LISTBOX, ["ctl00_MainContent_listGian",
                                     "ctl00_MainContent_listGian_DDD_DDTC_listBox", ["VSP-02"]])
    log("   4.1 đã chọn УБН:", sel)
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_ngayNhapPicker"], d1.year, d1.month, d1.day])
    page.evaluate(JS_SET_DATES, [["ctl00_MainContent_todatePicker"], d2.year, d2.month, d2.day])
    click_view(page, "ctl00_MainContent_View_GiengBtn")

    def theo_ngay(grid, getter):
        res = {}
        for cells in page.evaluate(JS_GRID, grid) or []:
            m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", cells[0] if cells else "")
            if m:
                res[dt.date(int(m[3]), int(m[2]), int(m[1]))] = getter(cells)
        return res

    md = theo_ngay("ctl00_MainContent_gridThongSoCongNghe", lambda c: num(c[3]) if len(c) > 3 else None)
    a = theo_ngay("ctl00_MainContent_gridLuongDauVaom3a", lambda c: num(c[-1]))
    t = theo_ngay("ctl00_MainContent_gridLuongDauVao", lambda c: num(c[-1]))
    b = theo_ngay("ctl00_MainContent_gridLuongDauVaom3", lambda c: num(c[-1]))
    res = {}
    day = d1
    while day <= d2:
        res[day] = {"md": md.get(day), "v12a": a.get(day), "v12": t.get(day), "v12b": b.get(day)}
        day += dt.timedelta(days=1)
    return res


# ------------------------------------------------------------- ghép số
def ghep(day, s151, s153, s155, s41):
    k = day.isoformat()
    t3 = lambda v: [clean(x) for x in v] if v else [None, None, None]
    s155 = s155 or {}
    D = [k] + t3(s151.get("cata_rp2")) + t3(s151.get("cum_rp2")) + t3(s151.get("cum_rp1")) \
        + t3(s151.get("ctc1")) + t3(s155.get("cata_rp2")) + t3(s155.get("cum_rp2")) + t3(s155.get("cum_rp1"))
    rp2 = s153.get("rp2")
    D3 = (list(rp2["cata"]) + list(rp2["cum"]) + [rp2["massomer"]]) if rp2 else [None] * 7
    C5 = t3(s155.get("ctc1"))
    R13 = list(s153["rp1"]) if s153.get("rp1") else [None] * 3
    v = s41 or {}
    nuoc = None
    if v.get("v12b") and v.get("v12a") is not None:
        nuoc = (v["v12b"] - v["v12a"]) / v["v12b"] * 100
    VR = [clean(v.get("v12b")), clean(v.get("v12")), clean(nuoc)]
    VS = [clean(v.get("md")), clean(v.get("v12a"))]

    thieu = []
    for ten, key in (("15.1 Cá Tầm RP-2", "cata_rp2"), ("15.1 cụm RP-2", "cum_rp2"),
                     ("15.1 cụm RP-1", "cum_rp1"), ("15.1 CTC-1", "ctc1")):
        if not s151.get(key):
            thieu.append(ten)
    for ten, key in (("15.5 Cá Tầm RP-2", "cata_rp2"), ("15.5 cụm RP-2", "cum_rp2"),
                     ("15.5 cụm RP-1", "cum_rp1"), ("15.5 CTC-1", "ctc1")):
        if not (s155.get(key) and s155[key][0]):
            thieu.append(ten)
    if not rp2:
        thieu.append("15.3 rp2")
    if not s153.get("rp1"):
        thieu.append("15.3 rp1")
    for ten, key in (("4.1 ∑Md", "md"), ("4.1 1.2a", "v12a"), ("4.1 1.2", "v12"), ("4.1 1.2b", "v12b")):
        if v.get(key) is None:
            thieu.append(ten)
    return {"ngay": k, "D": D, "D3": D3, "C5": C5, "R13": R13, "VR": VR, "VS": VS,
            "thieu": thieu, "file_15_3": s153.get("file", [])}


# ------------------------------------------------------------- sửa HTML
def _obj_anchor(html, name):
    if name == "VS":
        m = re.search(r"\};\s*var NM=", html)
    else:
        m = re.search(r"\};\s*D\.forEach\(function\(r\)\{var x=" + name + r"\[", html)
    if not m:
        raise ValueError(f"Không tìm thấy cuối đối tượng {name}")
    start = html.rfind(name + "={", 0, m.start())
    if start < 0:
        raise ValueError(f"Không tìm thấy đầu đối tượng {name}")
    return start, m.start()


def sua_html(html, rec):
    k = rec["ngay"]
    js = lambda v: json.dumps(v, ensure_ascii=False, separators=(",", ":"))
    row = js(rec["D"])
    pat = re.compile(r'\["' + k + r'",[^\[\]]*\]')
    end = html.index("]],WF=")
    if pat.search(html[:end + 1]):
        html = pat.sub(row, html, count=1)
    else:
        html = html[:end] + "]," + row + html[end + 1:]
    for name in ("D3", "C5", "R13", "VR", "VS"):
        s, e = _obj_anchor(html, name)
        body = html[s:e]
        item = '"' + k + '":' + js(rec[name])
        p2 = re.compile(r'"' + k + r'":\[[^\[\]]*\]')
        if p2.search(body):
            body = p2.sub(item, body, count=1)
        else:
            body = body + ("," if not body.endswith("{") else "") + item
        html = html[:s] + body + html[e:]
    return html


# ------------------------------------------------------------- đẩy GitHub
def run_git(args, cwd):
    return subprocess.run(
        ["git", *args],
        cwd=str(cwd),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def day_len_git(repo_dir: Path, files: list[Path], message: str, branch: str = "main"):
    if not (repo_dir / ".git").exists():
        log("[Git] Chưa khởi tạo repository (.git). Bỏ qua push.")
        return

    rel_files = []
    for f in files:
        p = f.resolve()
        if not p.exists():
            continue
        try:
            rel_files.append(str(p.relative_to(repo_dir.resolve())))
        except ValueError:
            log(f"[Git] File nằm ngoài repo, bỏ qua: {p}")

    if not rel_files:
        log("[Git] Không có file hợp lệ để đẩy.")
        return

    r = run_git(["add", "--", *rel_files], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git add:", r.stderr.strip() or r.stdout.strip())
        return

    diff = run_git(["diff", "--cached", "--quiet"], repo_dir)
    if diff.returncode == 0:
        log("[Git] Không có thay đổi mới để commit.")
        return

    r = run_git(["commit", "-m", message], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git commit:", r.stderr.strip() or r.stdout.strip())
        return

    r = run_git(["push", "origin", branch], repo_dir)
    if r.returncode != 0:
        log("[Git] Lỗi git push:", r.stderr.strip() or r.stdout.strip())
        return

    log(f"[Git] Đã đẩy lên GitHub ({branch}): {', '.join(rel_files)}")


# ------------------------------------------------------------- in bảng
def in_bang(rec):
    D = rec["D"]
    f = lambda v: "—" if v is None else f"{v:g}"
    t = lambda a: " / ".join(f(x) for x in a)
    log(f"\n=== {rec['ngay']} ===")
    log(f"{'Nguồn':<16}{'15.1':<26}{'15.3':<26}{'15.5':<26}")
    log(f"{'Cá Tầm RP-2':<16}{t(D[1:4]):<26}{t(rec['D3'][0:3]):<26}{t(D[13:16]):<26}")
    log(f"{'Cụm RP-2':<16}{t(D[4:7]):<26}{t(rec['D3'][3:6]):<26}{t(D[16:19]):<26}")
    log(f"{'Cụm RP-1':<16}{t(D[7:10]):<26}{t(rec['R13']):<26}{t(D[19:22]):<26}")
    log(f"{'Cá Tầm CTC-1':<16}{t(D[10:13]):<26}{'массомер ' + f(rec['D3'][6]):<26}{t(rec['C5']):<26}")
    log(f"Dầu tại VSP-02 (lỏng/dầu/nước): {t(rec['VR'])}   ∑Md: {f(rec['VS'][0])}   V incoming oil: {f(rec['VS'][1])}")
    log("Còn thiếu: " + (", ".join(rec["thieu"]) if rec["thieu"] else "không — ĐỦ"))


# ------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description="Lấy số PCSP Cá Tầm từ svodka.vsp")
    ap.add_argument("ngay", nargs="*", help="YYYY-MM-DD (mặc định: hôm qua)")
    ap.add_argument("--tu"), ap.add_argument("--den")
    ap.add_argument("--doi-chieu", help="Một ngày đã có trên trang, lấy lại để so")
    ap.add_argument("--html", help="Đường dẫn index.html cần sửa (tuỳ chọn)")
    ap.add_argument("--push", action="store_true", help="Tự động commit & push .json / index.html lên GitHub")
    ap.add_argument("--branch", default="main", help="Nhánh GitHub (mặc định: main)")
    ap.add_argument("--chrome", default="chrome", help="chrome | msedge")
    ap.add_argument("--profile", default=str(Path.home() / ".pcsp_chrome_profile"))
    ap.add_argument("--an", action="store_true", help="Chạy ẩn cửa sổ trình duyệt")
    a = ap.parse_args()

    days = [dt.date.fromisoformat(x) for x in a.ngay]
    if a.tu:
        d, d2 = dt.date.fromisoformat(a.tu), dt.date.fromisoformat(a.den or a.tu)
        while d <= d2:
            days.append(d)
            d += dt.timedelta(days=1)
    if not days:
        days = [dt.date.today() - dt.timedelta(days=1)]
    if a.doi_chieu:
        days.append(dt.date.fromisoformat(a.doi_chieu))
    days = sorted(set(days))
    d1, d2 = days[0], days[-1]
    tmp = Path("pcsp_tmp")
    tmp.mkdir(exist_ok=True)

    with sync_playwright() as p:
        ctx = p.chromium.launch_persistent_context(
            a.profile, channel=a.chrome, headless=a.an, accept_downloads=True,
            args=["--auth-server-allowlist=*.vsp,svodka.vsp"])
        page = ctx.new_page()
        log(f"Lấy 4.1 ({d1} → {d2}) ...")
        s41 = lay_41(page, d1, d2)
        log(f"Lấy 15.5 ({d1} → {d2}) ...")
        s155 = lay_155(page, d1, d2, tmp)
        recs = []
        for day in days:
            log(f"Lấy 15.1 và 15.3 ngày {day} ...")
            s151 = lay_151(page, day)
            s153 = lay_153(ctx, day)
            recs.append(ghep(day, s151, s153, s155.get(day), s41.get(day)))
        ctx.close()

    for r in recs:
        in_bang(r)
    out = Path(f"pcsp_{d2.isoformat()}.json")
    out.write_text(json.dumps(recs, ensure_ascii=False, indent=1), encoding="utf-8")
    log(f"\nĐã ghi {out.resolve()}")

    files_to_push = [out]
    if a.html:
        hp = Path(a.html)
        html = hp.read_text(encoding="utf-8")
        for r in recs:
            if a.doi_chieu and r["ngay"] == a.doi_chieu:
                continue
            html = sua_html(html, r)
        bak = hp.with_suffix(".bak.html")
        bak.write_text(hp.read_text(encoding="utf-8"), encoding="utf-8")
        hp.write_text(html, encoding="utf-8")
        log(f"Đã sửa {hp} (bản cũ: {bak})")
        files_to_push.append(hp)

    if a.push:
        repo_dir = Path(__file__).resolve().parent
        msg = f"Update PCSP {d2.isoformat()}"
        day_len_git(repo_dir, files_to_push, msg, branch=a.branch)


if __name__ == "__main__":
    main()
>>>>>>> bcbf30efd7adcf4503674509253e340f7afab451

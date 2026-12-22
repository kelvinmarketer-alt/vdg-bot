"""
Nhật ký quảng cáo theo NGÀY (Google + Facebook) → tab ẩn 'raw_gg_fb'.
Hai sheet 'Báo cáo năm 2027 - miền bắc/nam' lấy số từ tab này bằng công thức.

- Google: đọc tab 'raw_daily' (Google Ads Script đẩy 7 ngày gần nhất mỗi sáng).
- Facebook: kéo thẳng Meta API (mặc định 10 ngày gần nhất).
- Ngày nào có trong lần kéo thì THAY TRỌN ngày đó, ngày cũ hơn giữ nguyên → chạy lại bao nhiêu lần cũng được.
- Không gửi Telegram.
"""
import os
import re
import sys
from datetime import date, datetime, timedelta

import gspread
from google.oauth2.service_account import Credentials

from daily_combined import (GG_TAB, GSA_PATH, SHEET_ID, VN_TZ, calc_thang_tuan, digits,
                            extract_messages, gg_product, graph_insights, product_of, with_retry)

LOG_TAB = "raw_gg_fb"
LOG_HEADER = ["Ngày", "Kênh", "Miền", "Nhóm SP", "Chi tiêu", "Tin nhắn",
              "Chiến dịch", "Nhóm quảng cáo", "Cập nhật lúc", "Mã tuần"]
EPOCH = date(1899, 12, 30)


def mien_of(campaign):
    """Miền đọc từ tên chiến dịch. Không ghi miền → 'Chung' (sheet tự chia theo tỷ lệ cài đặt)."""
    c = (campaign or "").lower()
    if re.search(r"miền bắc|mien bac|phía bắc|hà nội|\bbắc\b|\bmb\b", c):
        return "Bắc"
    if re.search(r"miền nam|mien nam|phía nam|sài gòn|hcm|\bmn\b", c):
        return "Nam"
    return "Chung"


def fb_group(campaign):
    s = product_of(campaign).lower()
    for keys, nhom in [
        (("không trục", "khong truc", "kỹ thuật số", "kĩ thuật số"), "In không trục"),
        (("hút chân không", "hut chan khong"), "Túi hút chân không"),
        (("màng đơn", "mang don"), "Màng đơn"),
        (("zipper",), "Zipper"),
        (("8 cạnh", "8 canh"), "Túi 8 cạnh"),
        (("xốp",), "Túi xốp"),
        (("bao bì", "bao bi"), "Bao bì"),
    ]:
        if any(k in s for k in keys):
            return nhom
    return "Khác"


def ma_tuan(d):
    t, w = calc_thang_tuan(d)
    return f"{d.year}-T{t}-W{w}"


def serial(d):
    return (d - EPOCH).days


def open_sheet():
    creds = Credentials.from_service_account_file(
        GSA_PATH, scopes=["https://www.googleapis.com/auth/spreadsheets"])
    return with_retry(lambda: gspread.authorize(creds).open_by_key(SHEET_ID))


def log_ws(sh):
    try:
        return sh.worksheet(LOG_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(LOG_TAB, rows=2000, cols=len(LOG_HEADER))
        ws.update(range_name="A1", values=[LOG_HEADER])
        ws.format("A2:A", {"numberFormat": {"type": "DATE", "pattern": "yyyy-mm-dd"}})
        ws.format("E2:E", {"numberFormat": {"type": "NUMBER", "pattern": "#,##0"}})
        ws.format("A1:J1", {"textFormat": {"bold": True}})
        ws.freeze(rows=1)
        ws.hide()
        return ws


def read_log(ws):
    """Trả list dòng; cột Ngày là số serial, tiền là số."""
    rows = with_retry(lambda: ws.get("A2:J", value_render_option="UNFORMATTED_VALUE"))
    return [r + [""] * (len(LOG_HEADER) - len(r)) for r in rows if r and r[0] != ""]


def pull_google(sh, now):
    out = {}
    for row in with_retry(lambda: sh.worksheet(GG_TAB).get_all_values())[1:]:
        if len(row) < 4 or not re.match(r"\d{4}-\d\d-\d\d$", row[0].strip()):
            continue
        d = date.fromisoformat(row[0].strip())
        camp, adg = row[1].strip(), row[2].strip()
        out[(d, camp, adg)] = out.get((d, camp, adg), 0) + digits(row[3])
    return [[serial(d), "Google", mien_of(c), gg_product(a, c), sp, "", c, a, now, ma_tuan(d)]
            for (d, c, a), sp in out.items() if sp > 0]


def pull_facebook(now):
    token = os.environ.get("META_ACCESS_TOKEN")
    acct = os.environ.get("META_AD_ACCOUNT_ID", "").replace("act_", "").strip()
    if not token or not acct:
        raise RuntimeError("thiếu META_ACCESS_TOKEN / META_AD_ACCOUNT_ID")
    days = int(os.environ.get("FB_DAYS_BACK") or "10")
    today = datetime.now(VN_TZ).date()
    out = {}
    for r in graph_insights(acct, token, (today - timedelta(days=days)).isoformat(), today.isoformat()):
        e = out.setdefault((date.fromisoformat(r["date_start"]), r.get("campaign_name", "")), [0, 0])
        e[0] += int(round(float(r.get("spend", 0))))
        e[1] += extract_messages(r.get("actions"))
    return [[serial(d), "Facebook", mien_of(c), fb_group(c), sp, ms, c, "", now, ma_tuan(d)]
            for (d, c), (sp, ms) in out.items() if sp > 0 or ms > 0]


def merge(old, new):
    """Thay trọn các (ngày, kênh) có trong `new`; phần còn lại của `old` giữ nguyên."""
    covered = {(r[0], r[1]) for r in new}
    kept = [r for r in old if (r[0], r[1]) not in covered]
    return sorted(kept + new, key=lambda r: (r[0], r[1], str(r[2]), str(r[3]), str(r[6]), str(r[7])))


def write_log(ws, rows, old_len):
    need = len(rows) + 1
    if ws.row_count < need + 200:
        with_retry(lambda: ws.resize(rows=need + 2000))
    pad = [[""] * len(LOG_HEADER)] * max(0, old_len - len(rows))  # xoá đuôi cũ trong CÙNG một lần ghi
    if rows or pad:
        with_retry(lambda: ws.update(range_name="A2", values=rows + pad, value_input_option="RAW"))


def main():
    now = datetime.now(VN_TZ).strftime("%Y-%m-%d %H:%M")
    sh = open_sheet()
    ws = log_ws(sh)
    old = read_log(ws)
    new, loi = [], []
    for ten, fn in [("Google", lambda: pull_google(sh, now)), ("Facebook", lambda: pull_facebook(now))]:
        try:
            got = fn()
            print(f"✓ {ten}: {len(got)} dòng")
            new += got
        except Exception as e:  # một kênh lỗi vẫn ghi kênh kia, cuối cùng báo đỏ
            loi.append(ten)
            print(f"❌ {ten}: {type(e).__name__}")
    rows = merge(old, new)
    write_log(ws, rows, len(old))
    print(f"✓ {LOG_TAB}: {len(old)} → {len(rows)} dòng")
    if loi:
        sys.exit(f"Kênh lỗi: {', '.join(loi)}")


if __name__ == "__main__":
    main()

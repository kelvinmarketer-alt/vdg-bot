"""
Tạo 2 tab 'Báo cáo năm <NĂM> - miền bắc' / '- miền nam' trống, có cả Google và Facebook.
- Chi tiêu + tin nhắn: công thức lấy từ tab ẩn 'raw_gg_fb' (nhat_ky_ads.py ghi mỗi ngày).
- Data (Form/Hotline/Zalo/Mess) và doanh thu: ô vàng, nhân viên điền.
Chạy:  python tao_sheet_nam.py --nam 2027            (tab đã có → dừng, không đè)
       python tao_sheet_nam.py --nam 2027 --lam-lai  (chỉ đè khi CHƯA ai điền ô vàng)
       python tao_sheet_nam.py --nam 2027 --thu      (thử bằng số giả, tự xoá sau khi thử)
"""
import argparse
import sys
import time
from datetime import date, timedelta

import gspread

from daily_combined import calc_thang_tuan, with_retry
from nhat_ky_ads import LOG_TAB, log_ws, ma_tuan, open_sheet, read_log, serial, write_log

GG = ["Túi 8 cạnh", "Zipper", "Bao bì", "Túi hút chân không", "Màng đơn"]
FB = ["In không trục", "Túi hút chân không", "Màng đơn", "Khác"]
DROP_GG = GG + ["In không trục", "Túi xốp", "Ngách"]
DROP_FB = FB[:-1] + ["Bao bì", "Zipper", "Túi 8 cạnh", "Túi xốp", "Khác"]
BLK = len(GG) + len(FB)
R0 = 3  # dòng dữ liệu đầu

NAVY, RED, YEL, INP = "#293F7B", "#B20000", "#F1C232", "#FFF2CC"
GGBG, FBBG, GREY, SUMBG = "#FFFFFF", "#E8EEF9", "#F3F3F3", "#DCE4F5"
VND = '#,##0" đ";-#,##0" đ";""'
SO = '#,##0;-#,##0;""'

COLS = [  # (mã, tiêu đề, độ rộng, ẩn)
    ("thang_g", "Tháng", 58, 0), ("tuan_g", "Tuần", 92, 0), ("thang", "Tháng", 50, 1), ("tuan", "Tuần", 50, 1),
    ("bd", "Ngày bắt đầu", 72, 0), ("kt", "Ngày kết thúc", 72, 0), ("kenh", "Kênh", 78, 0), ("nhom", "Nhóm SP", 150, 0),
    ("chi", "Chi tiêu nhóm", 100, 0), ("data", "Tổng data nhóm", 76, 0),
    ("form", "Form", 62, 0), ("hot", "Hotline", 62, 0), ("zalo", "Zalo", 62, 0), ("mess", "Mess", 62, 0),
    ("gia", "$/cđ nhóm", 100, 0), ("tin", "Tin nhắn FB (Meta đếm)", 88, 0),
    ("n1", "Nguồn: Google Ads", 84, 0), ("n2", "Nguồn: SEO / Google tự nhiên", 100, 0),
    ("n3", "Nguồn: Zalo OA / khác", 84, 0), ("n4", "Nguồn: KH cũ / giới thiệu", 92, 0),
    ("quy_ve", "Nhóm tính giá", 90, 1), ("s1", "", 16, 0),
    ("dthang", "Tháng", 50, 1), ("dquy", "Quý", 46, 0), ("dthang_g", "Tháng", 54, 0), ("dtuan", "Tuần", 48, 0),
    ("dbd", "Ngày bắt đầu", 72, 0), ("dkt", "Ngày kết thúc", 72, 0),
    ("cu", "Doanh thu khách cũ", 112, 0), ("mgg", "Mới: từ Google", 112, 0), ("mfb", "Mới: từ Facebook", 112, 0),
    ("mkh", "Mới: nguồn khác", 112, 0), ("moi", "Doanh thu khách mới", 112, 0), ("dt", "Tổng", 118, 0), ("s2", "", 16, 0),
    ("hquy", "Quý", 46, 0), ("hthang", "Tháng", 50, 1), ("hthang_g", "Tháng", 54, 0),
    ("mchi_g", "Chi Google tháng", 104, 0), ("mchi_f", "Chi Facebook tháng", 104, 0), ("mchi", "Tổng chi tháng", 108, 0),
    ("thue", "Thuế", 96, 0), ("phi", "Phí nạp", 84, 0), ("htuan", "Tuần", 48, 0),
    ("w_g", "Chi Google tuần", 100, 0), ("w_f", "Chi Facebook tuần", 100, 0), ("w", "Tổng chi tuần", 104, 0),
    ("d_g", "Data Google", 66, 0), ("d_f", "Data Facebook", 72, 0), ("d", "Tổng data", 62, 0),
    ("g_g", "$/data Google", 92, 0), ("g_f", "$/data Facebook", 92, 0), ("g", "$/data chung", 92, 0),
    ("hdt", "Doanh thu", 118, 0), ("s3", "", 16, 0),
]
TK0 = len(COLS) + 1            # cột đầu của khu tổng kết
TK_W = [96, 150] + [104] * 12 + [96]


def L(i):
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


C = {k: L(i) for i, (k, *_) in enumerate(COLS, 1)}
I = {k: i for i, (k, *_) in enumerate(COLS, 1)}


def rgb(h):
    return {k: int(h[i:i + 2], 16) / 255 for k, i in (("red", 1), ("green", 3), ("blue", 5))}


def weeks_of(nam):
    d, out = date(nam, 1, 1), {}
    while d.year == nam:
        out.setdefault(calc_thang_tuan(d), []).append(d)
        d += timedelta(1)
    return [(t, w, v[0], v[-1]) for (t, w), v in out.items()]


class Tab:
    def __init__(self, nam, mien, tab_bac):
        self.nam, self.mien, self.wk = nam, mien, weeks_of(nam)
        self.nr = R0 + len(self.wk) * BLK - 1
        self.nw = R0 + len(self.wk) - 1
        self.ncol = TK0 + len(TK_W) - 1
        self.cell, self.req, self.sid, self.tab_bac = {}, [], None, tab_bac
        self.fill()

    def put(self, a, v):
        self.cell[a] = v

    def fill(self):
        p, c = self.put, C
        k = [L(TK0 + i) for i in range(len(TK_W))]
        self.k = k
        end = self.nr
        rg = lambda col, last=end: f"${c[col]}${R0}:${c[col]}${last}"
        # --- vị trí khu tổng kết
        self.t1 = 3                                   # bảng data theo nhóm
        self.t1_end = self.t1 + len(GG) + len(FB) + 2
        self.t2 = self.t1_end + 2                     # tiêu đề bảng tháng
        self.t3 = self.t2 + 16                        # tiêu đề bảng quý
        self.cd = self.t3                             # cài đặt, nằm cạnh bảng quý
        S = lambda i: f"${k[9]}${self.cd + 1 + i}"    # ô giá trị cài đặt
        ty_le = S(0) if self.mien == "Bắc" else f"'{self.tab_bac}'!{S(0)}"
        # --- tiêu đề
        for key, t, _, _ in COLS:
            if t:
                p(f"{c[key]}2", t)
        p("A1", f"MIỀN {self.mien.upper()} {self.nam}")
        p(f"{c['kenh']}1", "CHI TIÊU QUẢNG CÁO VÀ DATA (Google + Facebook)")
        p(f"{c['n1']}1", "NGUỒN KHÁCH (số data)")
        p(f"{c['dquy']}1", "DOANH THU")
        p(f"{c['hquy']}1", "HIỆU QUẢ")

        # --- khối chi tiêu / data
        log = lambda col: f"{LOG_TAB}!${col}:${col}"

        def lay(col, kenh, ma, nhom=None):
            """Tổng cột `col` của nhật ký: phần đúng miền + phần 'Chung' chia theo tỷ lệ (Bắc + Nam luôn đủ 100%)."""
            f = lambda m: (f'SUMIFS({log(col)};{log("J")};{ma};{log("B")};"{kenh}";{log("C")};"{m}"'
                           + (f';{log("D")};{nhom}' if nhom else "") + ")")
            ch = f("Chung")
            bac = f"ROUND({ch}*{ty_le};0)"
            return f"{f(self.mien)}+" + (bac if self.mien == "Bắc" else f"{ch}-{bac}")

        r = R0
        self.wrows, self.mrows = [], {}
        for t, w, d0, d1 in self.wk:
            a, b = r, r + BLK - 1
            self.wrows.append((a, b))
            self.mrows.setdefault(t, [a, b])[1] = b
            p(f"{c['tuan_g']}{a}", f"T{t} · Tuần {w}")
            p(f"{c['bd']}{a}", serial(d0))
            p(f"{c['kt']}{a}", serial(d1))
            for i, nhom in enumerate(GG + FB):
                kenh = "Google" if i < len(GG) else "Facebook"
                ka, kb = (a, a + len(GG) - 1) if i < len(GG) else (a + len(GG), b)
                gom = (i == GG.index("Bao bì")) if kenh == "Google" else (i == BLK - 1)
                p(f"{c['thang']}{r}", t)
                p(f"{c['tuan']}{r}", w)
                p(f"{c['kenh']}{r}", kenh)
                p(f"{c['nhom']}{r}", nhom)
                ma = f'"{self.nam}-T"&${c["thang"]}{r}&"-W"&${c["tuan"]}{r}'
                for key, col in (("chi", "E"), ("tin", "F")):
                    if key == "tin" and kenh == "Google":
                        continue
                    if gom:  # dòng gom = tổng kênh trong tuần − các dòng còn lại → không sót đồng nào
                        tru = "".join(f"-{c[key]}{x}" for x in range(ka, kb + 1) if x != r)
                        p(f"{c[key]}{r}", f"={lay(col, kenh, ma)}{tru}")
                    else:
                        p(f"{c[key]}{r}", f"={lay(col, kenh, ma, '$' + c['nhom'] + str(r))}")
                p(f"{c['data']}{r}", f"=SUM({c['form']}{r}:{c['mess']}{r})")
                chi, dat, qv = f"{c['chi']}{r}", f"{c['data']}{r}", c["quy_ve"]
                if kenh == "Google":  # sếp chốt 22/12/2026: nhóm không chi mà có data → tính vào Bao bì
                    p(f"{qv}{r}", f'=IF(AND({chi}=0;{dat}>0);"Bao bì";{c["nhom"]}{r})')
                    p(f"{c['gia']}{r}", f'=IF({chi}=0;IF({qv}{r}<>{c["nhom"]}{r};"vào Bao bì";"");'
                      f'IFERROR({chi}/SUMIFS({c["data"]}${ka}:{c["data"]}${kb};{qv}${ka}:{qv}${kb};{c["nhom"]}{r});"-"))')
                else:
                    p(f"{qv}{r}", f"={c['nhom']}{r}")
                    p(f"{c['gia']}{r}", f'=IF({chi}=0;"";IFERROR({chi}/{dat};"-"))')
                r += 1
        for t, (a, _) in self.mrows.items():
            p(f"{c['thang_g']}{a}", t)

        # --- doanh thu + hiệu quả: mỗi tuần 1 dòng
        self.dm, self.dq = {}, {}
        for i, (t, w, d0, d1) in enumerate(self.wk):
            r = R0 + i
            q = (t - 1) // 3 + 1
            self.dm.setdefault(t, [r, r])[1] = r
            self.dq.setdefault(q, [r, r])[1] = r
            for key, v in (("dthang", t), ("dtuan", w), ("dbd", serial(d0)), ("dkt", serial(d1)), ("hthang", t), ("htuan", w)):
                p(f"{c[key]}{r}", v)
            p(f"{c['moi']}{r}", f"=SUM({c['mgg']}{r}:{c['mkh']}{r})")
            p(f"{c['dt']}{r}", f"={c['cu']}{r}+{c['moi']}{r}")
            a, b = self.wrows[i]
            m = a + len(GG)
            p(f"{c['w_g']}{r}", f"=SUM({c['chi']}{a}:{c['chi']}{m - 1})")
            p(f"{c['w_f']}{r}", f"=SUM({c['chi']}{m}:{c['chi']}{b})")
            p(f"{c['w']}{r}", f"={c['w_g']}{r}+{c['w_f']}{r}")
            p(f"{c['d_g']}{r}", f"=SUM({c['data']}{a}:{c['data']}{m - 1})")
            p(f"{c['d_f']}{r}", f"=SUM({c['data']}{m}:{c['data']}{b})")
            p(f"{c['d']}{r}", f"={c['d_g']}{r}+{c['d_f']}{r}")
            for g, ww, dd in (("g_g", "w_g", "d_g"), ("g_f", "w_f", "d_f"), ("g", "w", "d")):
                p(f"{c[g]}{r}", f'=IFERROR({c[ww]}{r}/{c[dd]}{r};"")')
            p(f"{c['hdt']}{r}", f"={c['dt']}{r}")
        for t, (a, b) in self.dm.items():
            p(f"{c['dthang_g']}{a}", t)
            p(f"{c['hthang_g']}{a}", t)
            p(f"{c['mchi_g']}{a}", f"=SUM({c['w_g']}{a}:{c['w_g']}{b})")
            p(f"{c['mchi_f']}{a}", f"=SUM({c['w_f']}{a}:{c['w_f']}{b})")
            p(f"{c['mchi']}{a}", f"={c['mchi_g']}{a}+{c['mchi_f']}{a}")
            p(f"{c['thue']}{a}", f"={c['mchi_g']}{a}*{S(1)}+{c['mchi_f']}{a}*{S(2)}")
            p(f"{c['phi']}{a}", f"=IF({c['mchi_g']}{a}>0;{c['mchi_g']}{a}*{S(3)}+{S(4)};0)")
        for q, (a, _) in self.dq.items():
            p(f"{c['dquy']}{a}", q)
            p(f"{c['hquy']}{a}", q)

        # --- khu tổng kết 1: data theo nhóm × tháng
        p(f"{k[0]}1", "DATA THEO NHÓM SẢN PHẨM (nhóm không chi mà có data được cộng vào Bao bì)")
        p(f"{k[0]}2", "Kênh")
        p(f"{k[1]}2", "Nhóm sản phẩm")
        for m in range(1, 13):
            p(f"{k[1 + m]}2", f"Tháng {m}")
        p(f"{k[14]}2", f"Tổng {self.nam}")
        rr = self.t1
        self.sub = []
        for kenh, ds in (("Google", GG), ("Facebook", FB)):
            r1 = rr
            for nhom in ds + ["Cộng " + kenh]:
                tong = nhom.startswith("Cộng")
                p(f"{k[0]}{rr}", kenh)
                p(f"{k[1]}{rr}", nhom)
                for m in range(1, 13):
                    col = k[1 + m]
                    base = f'=SUMIFS({rg("data")};{rg("kenh")};"{kenh}";{rg("thang")};{m}'
                    if tong:
                        f = base + ")"
                    elif nhom in ("Bao bì", "Khác") and nhom == ds[2 if kenh == "Google" else -1]:
                        # dòng gom: nhận cả nhóm mà nhân viên chọn ngoài danh sách
                        khac = "".join(f"-{col}{x}" for x in range(r1, r1 + len(ds)) if x != rr)
                        f = base + ")" + khac
                    else:
                        f = base + f";{rg('quy_ve')};${k[1]}{rr})"
                    p(f"{col}{rr}", f)
                p(f"{k[14]}{rr}", f"=SUM({k[2]}{rr}:{k[13]}{rr})")
                if tong:
                    self.sub.append(rr)
                rr += 1
        p(f"{k[0]}{rr}", "Tổng cộng")
        for j in range(2, 15):
            p(f"{k[j]}{rr}", f"={k[j]}{self.sub[0]}+{k[j]}{self.sub[1]}")
        self.sub.append(rr)
        assert rr == self.t1_end, (rr, self.t1_end)

        # --- khu 2: theo tháng
        h = self.t2
        p(f"{k[0]}{h}", "DOANH THU VÀ CHI PHÍ THEO TỪNG THÁNG (kèm thuế, phí)")
        heads = ["Tháng", "Doanh thu tổng", "Doanh thu KH cũ", "Doanh thu KH mới", "KH mới từ Google", "KH mới từ Facebook",
                 "Chi Google", "Chi Facebook", "Chi kèm phí + thuế", "Data Google", "Data Facebook", "Tổng data",
                 "$/data Google", "$/data Facebook", "Tỷ lệ CIR"]
        for j, t in enumerate(heads):
            p(f"{k[j]}{h + 1}", t)
        wr = lambda col: rg(col, self.nw)
        for m in range(1, 14):
            x = h + 1 + m
            if m == 13:
                p(f"{k[0]}{x}", "Tổng")
                for j in range(1, 12):
                    p(f"{k[j]}{x}", f"=SUM({k[j]}{h + 2}:{k[j]}{h + 13})")
            else:
                p(f"{k[0]}{x}", m)
                for j, key in ((1, "dt"), (2, "cu"), (3, "moi"), (4, "mgg"), (5, "mfb"), (6, "w_g"), (7, "w_f"), (9, "d_g"), (10, "d_f"), (11, "d")):
                    p(f"{k[j]}{x}", f"=SUMIFS({wr(key)};{wr('dthang')};${k[0]}{x})")
                p(f"{k[8]}{x}", f"={k[6]}{x}*(1+{S(1)}+{S(3)})+IF({k[6]}{x}>0;{S(4)};0)+{k[7]}{x}*(1+{S(2)})")
            p(f"{k[12]}{x}", f'=IFERROR({k[6]}{x}/{k[9]}{x};"")')
            p(f"{k[13]}{x}", f'=IFERROR({k[7]}{x}/{k[10]}{x};"")')
            p(f"{k[14]}{x}", f'=IFERROR({k[8]}{x}/{k[1]}{x};"")')

        # --- khu 3: theo quý
        z = self.t3
        p(f"{k[0]}{z}", "THEO QUÝ")
        for j, t in enumerate(["Quý", "Doanh thu", "Chi kèm phí + thuế", "Tổng data", "Tỷ lệ CIR"]):
            p(f"{k[j]}{z + 1}", t)
        for q in range(1, 5):
            x, a, b = z + 1 + q, h + 2 + (q - 1) * 3, h + 4 + (q - 1) * 3
            p(f"{k[0]}{x}", q)
            for j, src in ((1, 1), (2, 8), (3, 11)):
                p(f"{k[j]}{x}", f"=SUM({k[src]}{a}:{k[src]}{b})")
            p(f"{k[4]}{x}", f'=IFERROR({k[2]}{x}/{k[1]}{x};"")')

        # --- cài đặt + tình trạng số tự động
        p(f"{k[6]}{z}", "CÀI ĐẶT VÀ TÌNH TRẠNG SỐ TỰ ĐỘNG")
        bac = self.mien == "Bắc"
        cd = [("Phần quảng cáo chạy chung tính cho miền Bắc", 0.5 if bac else f"={ty_le}"),
              ("Thuế Google", 0.1 if bac else f"='{self.tab_bac}'!{S(1)}"),
              ("Thuế Facebook", 0.1 if bac else f"='{self.tab_bac}'!{S(2)}"),
              ("Phí nạp Google", 0.0033 if bac else f"='{self.tab_bac}'!{S(3)}"),
              ("Phí nạp cố định mỗi tháng", 1100 if bac else f"='{self.tab_bac}'!{S(4)}"),
              ("Google đã có số đến ngày", f'=IFERROR(1/(1/MAXIFS({log("A")};{log("B")};"Google"));"chưa có")'),
              ("Facebook đã có số đến ngày", f'=IFERROR(1/(1/MAXIFS({log("A")};{log("B")};"Facebook"));"chưa có")')]
        for i, (t, v) in enumerate(cd):
            p(f"{k[6]}{z + 1 + i}", t)
            p(f"{k[9]}{z + 1 + i}", v)
        p(f"{k[6]}{z + 9}", "Ô vàng: nhân viên điền. Ô còn lại: tự tính, không gõ đè.")

    # ---------- định dạng ----------
    def g(self, a):
        """'A1:B2' → GridRange."""
        import re
        m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", a)
        n = lambda s: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(s)))
        c1, r1, c2, r2 = m[1], int(m[2]), m[3] or m[1], int(m[4] or m[2])
        return {"sheetId": self.sid, "startRowIndex": r1 - 1, "endRowIndex": r2, "startColumnIndex": n(c1) - 1, "endColumnIndex": n(c2)}

    def fmt(self, a, bg=None, fg=None, bold=None, num=None, al=None, sz=None, wrap=None, italic=None):
        f, fields, tf = {}, [], {}
        if bg:
            f["backgroundColorStyle"] = {"rgbColor": rgb(bg)}; fields.append("backgroundColorStyle")
        if fg:
            tf["foregroundColorStyle"] = {"rgbColor": rgb(fg)}; fields.append("textFormat.foregroundColorStyle")
        for key, v in (("bold", bold), ("fontSize", sz), ("italic", italic)):
            if v is not None:
                tf[key] = v; fields.append("textFormat." + key)
        if tf:
            f["textFormat"] = tf
        if num:
            kind = "DATE" if num[0] == "d" else "PERCENT" if "%" in num else "NUMBER"
            f["numberFormat"] = {"type": kind, "pattern": num}; fields.append("numberFormat")
        if al:
            f["horizontalAlignment"] = al; fields.append("horizontalAlignment")
        if wrap:
            f["wrapStrategy"] = wrap; fields.append("wrapStrategy")
        self.req.append({"repeatCell": {"range": self.g(a), "cell": {"userEnteredFormat": f},
                                        "fields": ",".join("userEnteredFormat." + x for x in fields)}})

    def merge(self, a):
        self.req.append({"mergeCells": {"range": self.g(a), "mergeType": "MERGE_ALL"}})

    def border(self, a, color="#BFC5D2", inner=True, style="SOLID"):
        b = {"style": style, "colorStyle": {"rgbColor": rgb(color)}}
        d = {"range": self.g(a), "top": b, "bottom": b, "left": b, "right": b}
        if inner:
            d.update(innerHorizontal=b, innerVertical=b)
        self.req.append({"updateBorders": d})

    def note(self, a, t):
        self.req.append({"updateCells": {"range": self.g(a), "rows": [{"values": [{"note": t}]}], "fields": "note"}})

    def style(self):
        c, k, nr, nw = C, self.k, self.nr, self.nw
        last = L(self.ncol)
        self.fmt(f"A1:{last}{nr}", al="CENTER", sz=10)
        self.req[-1]["repeatCell"]["cell"]["userEnteredFormat"]["verticalAlignment"] = "MIDDLE"
        self.req[-1]["repeatCell"]["fields"] += ",userEnteredFormat.verticalAlignment"
        # tiêu đề
        self.fmt(f"A1:{c['hdt']}1", bg=NAVY, fg="#FFFFFF", bold=True, sz=11)
        self.fmt(f"A2:{c['hdt']}2", bg=YEL, bold=True, wrap="WRAP")
        for a, b in (("A", c["kt"]), (c["kenh"], c["tin"]), (c["n1"], c["n4"]), (c["dquy"], c["dt"]), (c["hquy"], c["hdt"])):
            self.merge(f"{a}1:{b}1")
        # vùng tuần
        self.fmt(f"{c['kenh']}{R0}:{c['tin']}{nr}", bg=GGBG)
        self.fmt(f"{c['bd']}{R0}:{c['kt']}{nr}", num="d/m")
        self.fmt(f"{c['nhom']}{R0}:{c['nhom']}{nr}", bold=True, al="LEFT")
        self.fmt(f"{c['kenh']}{R0}:{c['kenh']}{nr}", bold=True)
        self.fmt(f"{c['chi']}{R0}:{c['chi']}{nr}", num=VND, al="RIGHT")
        self.fmt(f"{c['gia']}{R0}:{c['gia']}{nr}", num=VND, al="RIGHT")
        self.fmt(f"{c['data']}{R0}:{c['data']}{nr}", num=SO, bold=True)
        self.fmt(f"{c['tin']}{R0}:{c['tin']}{nr}", num=SO)
        self.border(f"A{R0}:{c['n4']}{nr}")
        self.fmt(f"{c['form']}{R0}:{c['mess']}{nr}", bg=INP, num=SO)
        self.fmt(f"{c['n1']}{R0}:{c['n4']}{nr}", bg=INP, num=SO)
        for a, b in self.wrows:
            m = a + len(GG)
            for key in ("tuan_g", "bd", "kt"):
                self.merge(f"{c[key]}{a}:{c[key]}{b}")
            self.fmt(f"{c['kenh']}{m}:{c['data']}{b}", bg=FBBG)
            self.fmt(f"{c['gia']}{m}:{c['tin']}{b}", bg=FBBG)
            self.fmt(f"{c['n1']}{m}:{c['n4']}{b}", bg=GREY)      # nguồn khách chỉ hỏi cho dòng Google
            self.fmt(f"{c['tin']}{a}:{c['tin']}{m - 1}", bg=GREY)
            self.req.append({"updateBorders": {"range": self.g(f"A{b}:{c['n4']}{b}"),
                                               "bottom": {"style": "SOLID_MEDIUM", "colorStyle": {"rgbColor": rgb(NAVY)}}}})
        self.fmt(f"A{R0}:B{nr}", bold=True)
        for t, (a, b) in self.mrows.items():
            self.merge(f"A{a}:A{b}")
        self.fmt(f"A{R0}:A{nr}", bg=SUMBG, sz=14, fg=NAVY)
        # doanh thu + hiệu quả
        for a, b in (("dquy", "dt"), ("hquy", "hdt")):
            self.border(f"{c[a]}{R0}:{c[b]}{nw}")
        self.fmt(f"{c['dbd']}{R0}:{c['dkt']}{nw}", num="d/m")
        self.fmt(f"{c['cu']}{R0}:{c['dt']}{nw}", num=VND, al="RIGHT")
        self.fmt(f"{c['cu']}{R0}:{c['mkh']}{nw}", bg=INP)
        self.fmt(f"{c['dt']}{R0}:{c['dt']}{nw}", bold=True, bg=SUMBG)
        self.fmt(f"{c['mchi_g']}{R0}:{c['phi']}{nw}", num=VND, al="RIGHT")
        self.fmt(f"{c['w_g']}{R0}:{c['w']}{nw}", num=VND, al="RIGHT")
        self.fmt(f"{c['g_g']}{R0}:{c['hdt']}{nw}", num=VND, al="RIGHT")
        self.fmt(f"{c['d_g']}{R0}:{c['d']}{nw}", num=SO)
        for t, (a, b) in self.dm.items():
            for key in ("dthang_g", "hthang_g", "mchi_g", "mchi_f", "mchi", "thue", "phi"):
                if b > a:
                    self.merge(f"{c[key]}{a}:{c[key]}{b}")
            for x, y in (("dquy", "dt"), ("hquy", "hdt")):
                self.req.append({"updateBorders": {"range": self.g(f"{c[x]}{b}:{c[y]}{b}"),
                                                   "bottom": {"style": "SOLID_MEDIUM", "colorStyle": {"rgbColor": rgb(NAVY)}}}})
        for q, (a, b) in self.dq.items():
            self.merge(f"{c['dquy']}{a}:{c['dquy']}{b}")
            self.merge(f"{c['hquy']}{a}:{c['hquy']}{b}")
        for key in ("dquy", "dthang_g", "hquy", "hthang_g"):
            self.fmt(f"{c[key]}{R0}:{c[key]}{nw}", bold=True, bg=SUMBG, fg=NAVY)
        for s in ("s1", "s2", "s3"):
            self.fmt(f"{c[s]}1:{c[s]}{nr}", bg=RED)
        # tổng kết 1
        self.fmt(f"{k[0]}1:{k[14]}1", bg=NAVY, fg="#FFFFFF", bold=True, sz=11)
        self.merge(f"{k[0]}1:{k[14]}1")
        self.fmt(f"{k[0]}2:{k[14]}2", bg=YEL, bold=True, wrap="WRAP")
        self.fmt(f"{k[1]}{self.t1}:{k[1]}{self.t1_end}", al="LEFT")
        self.fmt(f"{k[2]}{self.t1}:{k[14]}{self.t1_end}", num=SO)
        self.border(f"{k[0]}2:{k[14]}{self.t1_end}")
        for a, b in ((self.t1, self.sub[0]), (self.sub[0] + 1, self.sub[1])):
            self.merge(f"{k[0]}{a}:{k[0]}{b}")
        self.fmt(f"{k[0]}{self.t1}:{k[0]}{self.t1_end}", bold=True)
        for x in self.sub:
            self.fmt(f"{k[1]}{x}:{k[14]}{x}", bg=SUMBG, bold=True)
        self.merge(f"{k[0]}{self.t1_end}:{k[1]}{self.t1_end}")
        self.fmt(f"{k[0]}{self.t1_end}:{k[14]}{self.t1_end}", bg=SUMBG, bold=True)
        self.fmt(f"{k[14]}{self.t1}:{k[14]}{self.t1_end}", bold=True)
        # tổng kết 2
        h = self.t2
        self.merge(f"{k[0]}{h}:{k[14]}{h}")
        self.fmt(f"{k[0]}{h}:{k[14]}{h}", bg=NAVY, fg="#FFFFFF", bold=True, sz=11)
        self.fmt(f"{k[0]}{h + 1}:{k[14]}{h + 1}", bg=YEL, bold=True, wrap="WRAP")
        self.fmt(f"{k[1]}{h + 2}:{k[8]}{h + 14}", num=VND, al="RIGHT")
        self.fmt(f"{k[9]}{h + 2}:{k[11]}{h + 14}", num=SO)
        self.fmt(f"{k[12]}{h + 2}:{k[13]}{h + 14}", num=VND, al="RIGHT")
        self.fmt(f"{k[14]}{h + 2}:{k[14]}{h + 14}", num="0.00%")
        self.fmt(f"{k[0]}{h + 2}:{k[0]}{h + 13}", bold=True)
        self.fmt(f"{k[0]}{h + 14}:{k[14]}{h + 14}", bg=SUMBG, bold=True)
        self.border(f"{k[0]}{h + 1}:{k[14]}{h + 14}")
        # tổng kết 3
        z = self.t3
        self.merge(f"{k[0]}{z}:{k[4]}{z}")
        self.fmt(f"{k[0]}{z}:{k[4]}{z}", bg=NAVY, fg="#FFFFFF", bold=True, sz=11)
        self.fmt(f"{k[0]}{z + 1}:{k[4]}{z + 1}", bg=YEL, bold=True, wrap="WRAP")
        self.fmt(f"{k[1]}{z + 2}:{k[2]}{z + 5}", num=VND, al="RIGHT")
        self.fmt(f"{k[3]}{z + 2}:{k[3]}{z + 5}", num=SO)
        self.fmt(f"{k[4]}{z + 2}:{k[4]}{z + 5}", num="0.00%")
        self.border(f"{k[0]}{z + 1}:{k[4]}{z + 5}")
        # cài đặt
        self.merge(f"{k[6]}{z}:{k[9]}{z}")
        self.fmt(f"{k[6]}{z}:{k[9]}{z}", bg=NAVY, fg="#FFFFFF", bold=True, sz=11)
        for i, nf in enumerate(["0%", "0%", "0%", "0.00%", VND, "dd/mm/yyyy", "dd/mm/yyyy"]):
            x = z + 1 + i
            self.merge(f"{k[6]}{x}:{k[8]}{x}")
            self.fmt(f"{k[6]}{x}", al="LEFT")
            self.fmt(f"{k[9]}{x}", num=nf, bold=True, bg=INP if i < 5 and self.mien == "Bắc" else SUMBG)
        self.border(f"{k[6]}{z + 1}:{k[9]}{z + 7}")
        self.merge(f"{k[6]}{z + 9}:{k[11]}{z + 9}")
        self.fmt(f"{k[6]}{z + 9}", al="LEFT", italic=True)
        # rộng, cao, ẩn
        for i, w in enumerate([x[2] for x in COLS] + TK_W):
            hide = i < len(COLS) and bool(COLS[i][3])
            self.req.append({"updateDimensionProperties": {
                "range": {"sheetId": self.sid, "dimension": "COLUMNS", "startIndex": i, "endIndex": i + 1},
                "properties": {"pixelSize": w, "hiddenByUser": hide}, "fields": "pixelSize,hiddenByUser"}})
        for a, b, px in ((0, 1, 28), (1, 2, 46), (2, nr, 22)):
            self.req.append({"updateDimensionProperties": {
                "range": {"sheetId": self.sid, "dimension": "ROWS", "startIndex": a, "endIndex": b},
                "properties": {"pixelSize": px}, "fields": "pixelSize"}})
        for x in (h + 1, z + 1):
            self.req.append({"updateDimensionProperties": {
                "range": {"sheetId": self.sid, "dimension": "ROWS", "startIndex": x - 1, "endIndex": x},
                "properties": {"pixelSize": 34}, "fields": "pixelSize"}})
        # danh sách chọn nhóm + chỉ nhận số
        for a, b in self.wrows:
            m = a + len(GG)
            for rng, ds in ((f"{c['nhom']}{a}:{c['nhom']}{m - 1}", DROP_GG), (f"{c['nhom']}{m}:{c['nhom']}{b}", DROP_FB)):
                self.req.append({"setDataValidation": {"range": self.g(rng), "rule": {
                    "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": x} for x in ds]},
                    "strict": True, "showCustomUi": True}}})
        for rng in (f"{c['form']}{R0}:{c['mess']}{nr}", f"{c['n1']}{R0}:{c['n4']}{nr}", f"{c['cu']}{R0}:{c['mkh']}{nw}"):
            self.req.append({"setDataValidation": {"range": self.g(rng), "rule": {
                "condition": {"type": "NUMBER_GREATER_THAN_EQ", "values": [{"userEnteredValue": "0"}]},
                "inputMessage": "Chỉ nhập số, không gõ chữ.", "strict": True}}})
        # tô đỏ khi tổng nguồn khách khác tổng data (giống 2026)
        self.req.append({"addConditionalFormatRule": {"index": 0, "rule": {
            "ranges": [self.g(f"{c['n1']}{R0}:{c['n4']}{nr}")],
            "booleanRule": {"condition": {"type": "CUSTOM_FORMULA", "values": [{"userEnteredValue":
                f"=AND(SUM(${c['n1']}{R0}:${c['n4']}{R0})>0;SUM(${c['n1']}{R0}:${c['n4']}{R0})<>${c['data']}{R0})"}]},
                "format": {"backgroundColorStyle": {"rgbColor": rgb("#F9CCCC")}}}}}})
        # ghi chú cho nhân viên
        self.note(f"{c['chi']}2", "Tự lấy từ Google Ads và Facebook, cập nhật mỗi ngày. Không gõ đè.\nDòng Bao bì (Google) và dòng Khác (Facebook) nhận phần chi không thuộc nhóm nào trong tuần.")
        self.note(f"{c['form']}2", "Nhân viên điền số khách thật. Khách từ Google điền dòng Google, khách từ Facebook điền dòng Facebook.")
        self.note(f"{c['tin']}2", "Số cuộc nhắn tin Facebook tự đếm, để đối chiếu. Không cộng vào Tổng data.")
        self.note(f"{c['gia']}2", "Chi tiêu chia cho số data.\nNhóm Google không chi tiền mà có data thì data đó tính vào Bao bì.")
        self.note(f"{c['mkh']}2", "Doanh thu khách mới từ SEO, Zalo, giới thiệu, hoặc chưa rõ nguồn.")
        # cảnh báo khi sửa ô công thức (vẫn sửa được nếu bấm đồng ý)
        for rng, t in ((f"{c['chi']}{R0}:{c['data']}{nr}", "Chi tiêu, tổng data: tự tính"), (f"{c['gia']}{R0}:{c['tin']}{nr}", "Giá data, tin nhắn: tự tính"),
                       (f"{c['moi']}{R0}:{c['dt']}{nw}", "Doanh thu mới, tổng: tự tính"), (f"{c['hquy']}{R0}:{c['hdt']}{nw}", "Hiệu quả: tự tính"),
                       (f"{k[0]}1:{k[14]}{h + 14}", "Bảng tổng kết: tự tính")):
            self.req.append({"addProtectedRange": {"protectedRange": {"range": self.g(rng), "description": t, "warningOnly": True}}})

    def values(self):
        import re
        rows = [[""] * self.ncol for _ in range(self.nr)]
        n = lambda s: sum((ord(ch) - 64) * 26 ** i for i, ch in enumerate(reversed(s)))
        for a, v in self.cell.items():
            m = re.match(r"([A-Z]+)(\d+)$", a)
            rows[int(m[2]) - 1][n(m[1]) - 1] = v
        return rows

    def create(self, sh, title, index):
        ws = with_retry(lambda: sh.add_worksheet(title, rows=self.nr, cols=self.ncol, index=index))
        self.sid = ws.id
        self.req.append({"updateSheetProperties": {
            "properties": {"sheetId": self.sid, "tabColorStyle": {"rgbColor": rgb(NAVY if self.mien == "Bắc" else RED)},
                           "gridProperties": {"frozenRowCount": 2, "frozenColumnCount": 2}},
            "fields": "tabColorStyle,gridProperties.frozenRowCount,gridProperties.frozenColumnCount"}})
        self.style()
        with_retry(lambda: ws.update(range_name="A1", values=self.values(), value_input_option="USER_ENTERED"))
        for i in range(0, len(self.req), 400):
            with_retry(lambda: sh.batch_update({"requests": self.req[i:i + 400]}))
        print(f"✓ {title}: {len(self.wk)} tuần, {self.nr} dòng")
        return ws


def da_dien(ws, tab):
    """Có ai điền ô vàng chưa?"""
    rng = [f"{C['form']}{R0}:{C['mess']}{tab.nr}", f"{C['n1']}{R0}:{C['n4']}{tab.nr}", f"{C['cu']}{R0}:{C['mkh']}{tab.nw}"]
    return any(str(x).strip() for block in with_retry(lambda: ws.batch_get(rng)) for r in block for x in r)


def ten_tab(nam):
    return {m: f"Báo cáo năm {nam} - miền {m.lower()}" for m in ("Bắc", "Nam")}


def thu(sh, nam, tabs):
    """Đổ số giả vào nhật ký + ô vàng → đọc lại kết quả công thức → xoá sạch số giả."""
    names = ten_tab(nam)
    ws = {m: sh.worksheet(t) for m, t in names.items()}
    if any(da_dien(ws[m], tabs[m]) for m in ws):
        sys.exit("Đã có người điền số, không chạy thử.")
    lg = log_ws(sh)
    cu = read_log(lg)
    d1, d2 = date(nam, 1, 6), date(nam, 12, 31)
    gia = [(d1, "Google", "Bắc", "Bao bì", 1000000, ""), (d1, "Google", "Bắc", "Zipper", 300000, ""),
           (d1, "Google", "Bắc", "Giấy", 50000, ""), (d1, "Google", "Nam", "Màng đơn", 200000, ""),
           (d1, "Google", "Nam", "Bao bì", 700000, ""), (d1, "Facebook", "Chung", "In không trục", 100001, 11),
           (d1, "Facebook", "Nam", "Túi hút chân không", 60000, 4), (d1, "Facebook", "Chung", "Túi xốp", 40000, 3),
           (d2, "Google", "Bắc", "Túi 8 cạnh", 90000, "")]
    rows = [[serial(d), k, m, n, sp, ms, "THU", "THU", "THU", ma_tuan(d)] for d, k, m, n, sp, ms in gia]
    a = tabs["Bắc"].wrows[1][0]        # T1 · Tuần 2
    o = {f"{C['hot']}{a + 1}": 3, f"{C['zalo']}{a + 2}": 6, f"{C['form']}{a + 4}": 2, f"{C['mess']}{a + 5}": 5}
    dr = R0 + 1
    o2 = {f"{C['cu']}{dr}": 10000000, f"{C['mgg']}{dr}": 5000000, f"{C['mfb']}{dr}": 2000000, f"{C['mkh']}{dr}": 1000000}
    loi = []
    try:
        write_log(lg, cu + rows, len(cu))
        ws["Bắc"].batch_update([{"range": x, "values": [[v]]} for x, v in {**o, **o2}.items()], value_input_option="USER_ENTERED")
        time.sleep(8)
        tb = tabs["Bắc"]
        k, h, t1 = tb.k, tb.t2, tb.t1
        mong = {"Bắc": {
            f"{C['chi']}{a + 1}": 300000, f"{C['chi']}{a + 2}": 1050000, f"{C['chi']}{a + 5}": 50001, f"{C['chi']}{a + 8}": 20000,
            f"{C['tin']}{a + 5}": 6, f"{C['gia']}{a + 1}": 100000, f"{C['gia']}{a + 2}": 131250, f"{C['gia']}{a + 4}": "vào Bao bì",
            f"{C['gia']}{a + 5}": 50001 / 5, f"{C['w_g']}{dr}": 1350000, f"{C['w_f']}{dr}": 70001, f"{C['d_g']}{dr}": 11, f"{C['d_f']}{dr}": 5,
            f"{C['dt']}{dr}": 18000000, f"{C['moi']}{dr}": 8000000, f"{C['mchi']}{R0}": 1420001,
            f"{C['thue']}{R0}": 142000.1, f"{C['phi']}{R0}": 1350000 * .0033 + 1100,
            f"{k[2]}{t1 + 2}": 8, f"{k[2]}{t1 + 4}": 0, f"{k[2]}{t1 + 1}": 3, f"{k[2]}{t1 + 6}": 5, f"{k[14]}{tb.t1_end}": 16,
            f"{k[8]}{h + 2}": 1350000 * 1.1033 + 1100 + 70001 * 1.1, f"{k[1]}{h + 14}": 18000000, f"{k[6]}{h + 13}": 90000,
            f"{k[3]}{tb.t3 + 2}": 16},
            "Nam": {f"{C['chi']}{a + 2}": 700000, f"{C['chi']}{a + 4}": 200000, f"{C['chi']}{a + 5}": 50000,
                    f"{C['chi']}{a + 6}": 60000, f"{C['chi']}{a + 8}": 20000, f"{C['tin']}{a + 5}": 5, f"{C['w']}{dr}": 1030000}}
        for m, ds in mong.items():
            got = with_retry(lambda: ws[m].batch_get(list(ds), value_render_option="UNFORMATTED_VALUE"))
            for (x, muon), g in zip(ds.items(), got):
                v = g[0][0] if g and g[0] else ""
                ok = v == muon if isinstance(muon, str) else isinstance(v, (int, float)) and abs(v - muon) < 0.5
                print(("  ✓" if ok else "  ❌"), m, x, "=", v, "" if ok else f"(cần {muon})")
                if not ok:
                    loi.append(x)
        # không ô nào báo lỗi
        for m in ws:
            bad = [str(v) for r in with_retry(lambda: ws[m].get_all_values()) for v in r if str(v).startswith("#")]
            print(f"  {m}: {len(bad)} ô lỗi", bad[:5])
            loi += bad
    finally:
        now = read_log(lg)
        write_log(lg, [r for r in now if r[6] != "THU"], len(now))
        ws["Bắc"].batch_clear(list(o) + list(o2))
        con = sum(1 for r in read_log(lg) if r[6] == "THU")
        print(f"✓ Đã xoá số giả (còn {con} dòng thử); ô vàng còn chữ: {da_dien(ws['Bắc'], tabs['Bắc'])}")
    if loi:
        sys.exit(f"❌ {len(loi)} ô sai")
    print("✓ Công thức đúng hết")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--nam", type=int, required=True)
    ap.add_argument("--lam-lai", action="store_true")
    ap.add_argument("--thu", action="store_true")
    a = ap.parse_args()
    names = ten_tab(a.nam)
    tabs = {m: Tab(a.nam, m, names["Bắc"]) for m in names}
    sh = open_sheet()
    log_ws(sh)
    if a.thu:
        return thu(sh, a.nam, tabs)
    co = {w.title: w for w in with_retry(lambda: sh.worksheets())}
    cu = {m: co[t] for m, t in names.items() if t in co}
    if cu and not a.lam_lai:
        sys.exit("Tab đã có sẵn, không đè: " + ", ".join(names[m] for m in cu))
    for m, w in cu.items():
        if da_dien(w, tabs[m]):
            sys.exit(f"'{names[m]}' đã có người điền số, không làm lại.")
    for w in cu.values():
        sh.del_worksheet(w)
    truoc = co.get(f"Báo cáo năm {a.nam - 1} - miền bắc")
    idx = with_retry(lambda: [w.title for w in sh.worksheets()]).index(truoc.title) if truoc else 0
    tabs["Bắc"].create(sh, names["Bắc"], idx)
    tabs["Nam"].create(sh, names["Nam"], idx + 1)


if __name__ == "__main__":
    main()

import os
import json
import math
import sqlite3
import threading
import webbrowser
from datetime import datetime
import requests

from kivy.app import App
from kivy.clock import Clock
from kivy.core.clipboard import Clipboard
from kivy.core.text import LabelBase
from kivy.core.window import Window
from kivy.graphics import Color, RoundedRectangle
from kivy.metrics import dp
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.textinput import TextInput
from kivy.uix.button import Button
from kivy.uix.spinner import Spinner
from kivy.uix.popup import Popup
from kivy.uix.filechooser import FileChooserListView
from kivy.uix.image import Image as KivyImage


def register_vietnamese_font():
    candidates = [
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\segoeui.ttf",
        "/system/fonts/Roboto-Regular.ttf",
        "/system/fonts/NotoSans-Regular.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                LabelBase.register(name="VnFont", fn_regular=path)
                return "VnFont"
            except Exception:
                pass
    return "Roboto"


VN_FONT = register_vietnamese_font()

C_BG = (0.941, 0.957, 0.976, 1)          # #F0F4F8
C_NAVY = (0.106, 0.227, 0.369, 1)        # #1B3A5E
C_BLUE = (0.114, 0.306, 0.847, 1)        # #1D4ED8
C_GREEN = (0.086, 0.600, 0.310, 1)       # #16994F
C_TEAL = (0.055, 0.525, 0.549, 1)        # #0E868C
C_AMBER = (0.851, 0.467, 0.024, 1)       # #D97706
C_RED = (0.800, 0.160, 0.160, 1)         # #CC2929
C_WHITE = (1, 1, 1, 0.90)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_TA_LAI_PATH = os.path.join(BASE_DIR, "assets", "logo_ta_lai.png")
BG_TA_LAI_PATH = os.path.join(BASE_DIR, "assets", "bg_ta_lai_watermark.png")
BG_TA_LAI_RAW_PATH = os.path.join(BASE_DIR, "assets", "bg_ta_lai_goc.png")


def build_faint_background(src_image_path, out_image_path, opacity_pct=18):
    """Tạo ảnh nền mờ dịu mắt từ ảnh gốc để không làm chìm chữ trên giao diện."""
    try:
        from PIL import Image as PilImage
        im = PilImage.open(src_image_path).convert("RGBA")
        max_side = 1600
        if max(im.size) > max_side:
            im.thumbnail((max_side, max_side), PilImage.LANCZOS)
        base = PilImage.new("RGBA", im.size, (240, 244, 248, 255))
        r, g, b, a = im.split()
        alpha_scale = max(0.05, min(0.45, float(opacity_pct) / 100.0))
        a = a.point(lambda p: int(p * alpha_scale))
        faint = PilImage.merge("RGBA", (r, g, b, a))
        base.paste(faint, (0, 0), faint)
        base.convert("RGB").save(out_image_path, quality=92)
        return out_image_path
    except Exception:
        import shutil
        shutil.copy(src_image_path, out_image_path)
        return out_image_path
C_TEXT = (0.078, 0.125, 0.188, 1)        # #142030
C_MUTED = (0.392, 0.455, 0.545, 1)       # #64748B
C_SOFT_BLUE = (0.890, 0.933, 0.988, 1)   # #E3EEFC
C_SOFT_AMBER = (0.996, 0.953, 0.855, 1)  # #FEF3DA

DEFAULT_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxP3eWiBd9nJppouxt8erzKSGEGAQvC4OSNl6EBJ9atmvoIwsfkQmRs6AeU3s2IdK3P/exec"
DEFAULT_PIN = "1234"
DEFAULT_CREATOR = "Lê Hữu Hiệp"
ADMIN_EMAIL = "huuhiep0690@gmail.com"
DEFAULT_ACCESS_CODE = "202688"
DEFAULT_LIST_NAME = "Danh sách chính"

EXCEL_HEADERS = [
    "Họ tên", "Số điện thoại", "Ngày sinh YYYY-MM-DD", "Quan hệ chủ hộ",
    "Tên chủ hộ", "Tên cha", "Tên mẹ", "Dân tộc", "Địa chỉ", "Giới tính",
    "Chức vụ", "Nghề nghiệp", "Quê quán", "Tôn giáo", "Ghi chú",
    "Vĩ độ", "Kinh độ", "Chia sẻ", "Tạm trú"
]

EXCEL_KEYS = [
    "ho_ten", "sdt", "ngay_sinh", "quan_he_chu_ho",
    "ten_chu_ho", "ten_cha", "ten_me", "dan_toc", "dia_chi", "gioi_tinh",
    "chuc_vu", "nghe_nghiep", "que_quan", "ton_giao", "ghi_chu",
    "vi_do", "kinh_do", "chia_se", "tam_tru"
]


def haversine_meters(lat1, lon1, lat2, lon2):
    try:
        la1, lo1, la2, lo2 = float(lat1), float(lon1), float(lat2), float(lon2)
        if (la1 == 0 and lo1 == 0) or (la2 == 0 and lo2 == 0):
            return None
        r = 6371000.0
        p1, p2 = math.radians(la1), math.radians(la2)
        dp_lat = math.radians(la2 - la1)
        dp_lon = math.radians(lo2 - lo1)
        a = math.sin(dp_lat / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dp_lon / 2) ** 2
        return 2 * r * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    except Exception:
        return None


def calc_age(dob_str):
    if not dob_str:
        return None
    s = str(dob_str).strip()[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            dt = datetime.strptime(s, fmt)
            today = datetime.now()
            return today.year - dt.year - ((today.month, today.day) < (dt.month, dt.day))
        except Exception:
            continue
    if len(s) >= 4 and s[:4].isdigit():
        return datetime.now().year - int(s[:4])
    return None


def clean_coord(val, is_lat=True):
    s = str(val or "").strip().replace(",", ".")
    if not s or s in ("0", "0.0", "None", "nan"):
        return "0.0"
    if s.count(".") > 1:
        digits = "".join(ch for ch in s if ch.isdigit())
        if is_lat and len(digits) >= 3:
            s = digits[:2] + "." + digits[2:]
        elif (not is_lat) and len(digits) >= 4:
            s = digits[:3] + "." + digits[3:]
    try:
        v = float(s)
        if v == 0 or math.isnan(v):
            return "0.0"
        return f"{v:.7f}".rstrip("0").rstrip(".") or "0.0"
    except Exception:
        return "0.0"


def clean_phone(val):
    s = str(val or "").strip()
    if s.endswith(".0"):
        s = s[:-2]
    if not s or s in ("0", "None", "nan") or "?" in s:
        return ""
    if s.isdigit() and len(s) == 9 and not s.startswith("0"):
        s = "0" + s
    return s


def normalize_dob(val):
    s = str(val or "").strip()
    if not s or s in ("None", "nan"):
        return ""
    if len(s) >= 10 and s[4] == "-" and s[7] == "-":
        return s[:10]
    for fmt in ("%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s[:19], fmt).strftime("%Y-%m-%d")
        except Exception:
            continue
    return s[:10]


def create_sample_excel_file(out_path):
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Mau_Nhap_Lieu"

        hdr_fill = PatternFill(start_color="1B3A5E", end_color="1B3A5E", fill_type="solid")
        hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        sample_fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
        thin = Side(border_style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        ws.append(EXCEL_HEADERS)
        for col_idx in range(1, len(EXCEL_HEADERS) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = hdr_fill
            c.font = hdr_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[1].height = 28

        samples = [
            [
                "NGUYỄN VĂN AN", "0912345678", "2004-05-15", "CON", "NGUYỄN VĂN BÌNH",
                "NGUYỄN VĂN BÌNH", "TRẦN THỊ CÚC", "Kinh", "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
                "Nam", "", "Làm vườn", "Tà Lài, Đồng Nai", "Không", "Danh sách bổ sung",
                "11.385200", "107.415300", "1", "0"
            ],
            [
                "TRẦN MINH KHANG", "0987654321", "2005-11-20", "CON", "TRẦN VĂN HÙNG",
                "TRẦN VĂN HÙNG", "LÊ THỊ HOA", "Kinh", "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
                "Nam", "", "Công nhân", "Tà Lài, Đồng Nai", "Không", "Danh sách phụ đợt 1",
                "11.386100", "107.416000", "1", "0"
            ]
        ]

        for r_idx, row_data in enumerate(samples, start=2):
            ws.append(row_data)
            for col_idx in range(1, len(EXCEL_HEADERS) + 1):
                c = ws.cell(row=r_idx, column=col_idx)
                c.fill = sample_fill
                c.font = Font(name="Arial", size=10)
                c.border = border

        for col_idx, h in enumerate(EXCEL_HEADERS, start=1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = max(len(h) + 5, 15)
        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["I"].width = 32

        ws_note = wb.create_sheet("Huong_Dan_Nhap")
        ws_note.append(["Mục", "Hướng dẫn nhập liệu chuẩn cho App Ấp 6 Tà Lài"])
        ws_note.append(["1. Họ tên", "Bắt buộc nhập (VD: NGUYỄN VĂN AN)."])
        ws_note.append(["2. Ngày sinh", "Định dạng YYYY-MM-DD (VD: 2004-05-15) hoặc DD/MM/YYYY."])
        ws_note.append(["3. Giới tính", "Nhập 'Nam' hoặc 'Nữ'."])
        ws_note.append(["4. Vĩ độ / Kinh độ", "Dùng dấu chấm thập phân (VD: 11.385200 và 107.415300)."])
        ws_note.append(["5. Tên danh sách", "Khi nhập file vào app, có thể đặt tên như 'Danh sách phụ', 'Đợt 1'... để lọc riêng hoặc xuất Excel riêng."])
        ws_note.column_dimensions["A"].width = 22
        ws_note.column_dimensions["B"].width = 75

        wb.save(out_path)
        return out_path
    except Exception:
        csv_path = out_path.rsplit(".", 1)[0] + ".csv"
        with open(csv_path, "w", encoding="utf-8-sig") as f:
            f.write(",".join(f'"{h}"' for h in EXCEL_HEADERS) + "\n")
            f.write('"NGUYỄN VĂN AN","0912345678","2004-05-15","CON","NGUYỄN VĂN BÌNH","NGUYỄN VĂN BÌNH","TRẦN THỊ CÚC","Kinh","Ấp 6, xã Tà Lài, tỉnh Đồng Nai","Nam","","Làm vườn","Tà Lài, Đồng Nai","Không","Danh sách phụ","11.385200","107.415300","1","0"\n')
        return csv_path


class VnLabel(Label):
    def __init__(self, **kwargs):
        kwargs.setdefault("font_name", VN_FONT)
        super().__init__(**kwargs)


class VnInput(TextInput):
    def __init__(self, **kwargs):
        kwargs.setdefault("font_name", VN_FONT)
        kwargs.setdefault("multiline", False)
        kwargs.setdefault("background_normal", "")
        kwargs.setdefault("background_color", (0.975, 0.985, 0.996, 1))
        kwargs.setdefault("foreground_color", C_TEXT)
        super().__init__(**kwargs)


class VnSpinner(Spinner):
    def __init__(self, **kwargs):
        kwargs.setdefault("font_name", VN_FONT)
        super().__init__(**kwargs)


class CardBox(BoxLayout):
    def __init__(self, bg_color=C_WHITE, radius=10, **kwargs):
        super().__init__(**kwargs)
        with self.canvas.before:
            self._c = Color(*bg_color)
            self._r = RoundedRectangle(pos=self.pos, size=self.size, radius=[dp(radius)])
        self.bind(pos=self._upd, size=self._upd)

    def _upd(self, *_):
        self._r.pos = self.pos
        self._r.size = self.size


class FlatBtn(Button):
    def __init__(self, bg_color=C_BLUE, fg_color=C_WHITE, radius=8, **kwargs):
        kwargs.setdefault("font_name", VN_FONT)
        super().__init__(**kwargs)
        self.background_normal = ""
        self.background_down = ""
        self.background_color = (0, 0, 0, 0)
        self.color = fg_color
        self.bold = True
        with self.canvas.before:
            self._c = Color(*bg_color)
            self._r = RoundedRectangle(pos=self.pos, size=self.size, radius=[dp(radius)])
        self.bind(pos=self._upd, size=self._upd)

    def _upd(self, *_):
        self._r.pos = self.pos
        self._r.size = self.size


class LocalDB:
    def __init__(self, path):
        self.path = path
        self._init()

    def _conn(self):
        c = sqlite3.connect(self.path, check_same_thread=False)
        c.row_factory = sqlite3.Row
        return c

    def _init(self):
        with self._conn() as c:
            c.execute("""
                CREATE TABLE IF NOT EXISTS nhan_khau (
                    rec_key TEXT PRIMARY KEY,
                    ho_ten TEXT NOT NULL,
                    sdt TEXT DEFAULT '',
                    ngay_sinh TEXT DEFAULT '',
                    quan_he_chu_ho TEXT DEFAULT '',
                    ten_chu_ho TEXT DEFAULT '',
                    ten_cha TEXT DEFAULT '',
                    ten_me TEXT DEFAULT '',
                    dan_toc TEXT DEFAULT 'Kinh',
                    dia_chi TEXT DEFAULT '',
                    gioi_tinh TEXT DEFAULT 'Nam',
                    chuc_vu TEXT DEFAULT '',
                    nghe_nghiep TEXT DEFAULT '',
                    que_quan TEXT DEFAULT '',
                    ton_giao TEXT DEFAULT 'Không',
                    ghi_chu TEXT DEFAULT '',
                    vi_do TEXT DEFAULT '0.0',
                    kinh_do TEXT DEFAULT '0.0',
                    chia_se TEXT DEFAULT '1',
                    tam_tru TEXT DEFAULT '0',
                    ten_danh_sach TEXT DEFAULT 'Danh sách chính',
                    dirty INTEGER DEFAULT 1
                )
            """)
            # Bổ sung cột ten_danh_sach nếu nâng cấp từ DB cũ
            cols = [r["name"] for r in c.execute("PRAGMA table_info(nhan_khau)").fetchall()]
            if "ten_danh_sach" not in cols:
                c.execute("ALTER TABLE nhan_khau ADD COLUMN ten_danh_sach TEXT DEFAULT 'Danh sách chính'")
            c.execute("CREATE TABLE IF NOT EXISTS cfg (k TEXT PRIMARY KEY, v TEXT NOT NULL)")
            c.commit()

    def set_cfg(self, k, v):
        with self._conn() as c:
            c.execute("INSERT INTO cfg(k, v) VALUES(?, ?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (k, str(v)))
            c.commit()

    def get_cfg(self, k, default=""):
        with self._conn() as c:
            r = c.execute("SELECT v FROM cfg WHERE k=?", (k,)).fetchone()
            return r["v"] if r else default

    @staticmethod
    def make_key(d):
        ds = str(d.get("ten_danh_sach") or DEFAULT_LIST_NAME).strip().upper()
        return "|".join([
            ds,
            str(d.get("ho_ten", "")).strip().upper(),
            str(d.get("ngay_sinh", "")).strip(),
            str(d.get("ten_chu_ho", "")).strip().upper(),
        ])

    def upsert(self, d, dirty=1):
        ds_name = str(d.get("ten_danh_sach") or DEFAULT_LIST_NAME).strip() or DEFAULT_LIST_NAME
        d_copy = dict(d)
        d_copy["ten_danh_sach"] = ds_name
        key = self.make_key(d_copy)
        if key.endswith("|||"):
            return
        with self._conn() as c:
            c.execute("""
                INSERT INTO nhan_khau (
                    rec_key, ho_ten, sdt, ngay_sinh, quan_he_chu_ho, ten_chu_ho,
                    ten_cha, ten_me, dan_toc, dia_chi, gioi_tinh, chuc_vu,
                    nghe_nghiep, que_quan, ton_giao, ghi_chu, vi_do, kinh_do,
                    chia_se, tam_tru, ten_danh_sach, dirty
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(rec_key) DO UPDATE SET
                    ho_ten=excluded.ho_ten, sdt=excluded.sdt, ngay_sinh=excluded.ngay_sinh,
                    quan_he_chu_ho=excluded.quan_he_chu_ho, ten_chu_ho=excluded.ten_chu_ho,
                    ten_cha=excluded.ten_cha, ten_me=excluded.ten_me, dan_toc=excluded.dan_toc,
                    dia_chi=excluded.dia_chi, gioi_tinh=excluded.gioi_tinh, chuc_vu=excluded.chuc_vu,
                    nghe_nghiep=excluded.nghe_nghiep, que_quan=excluded.que_quan, ton_giao=excluded.ton_giao,
                    ghi_chu=excluded.ghi_chu, vi_do=excluded.vi_do, kinh_do=excluded.kinh_do,
                    chia_se=excluded.chia_se, tam_tru=excluded.tam_tru,
                    ten_danh_sach=excluded.ten_danh_sach, dirty=excluded.dirty
            """, (
                key,
                str(d.get("ho_ten", "")).strip(),
                clean_phone(d.get("sdt", "")),
                normalize_dob(d.get("ngay_sinh", "")),
                str(d.get("quan_he_chu_ho", "")).strip(),
                str(d.get("ten_chu_ho", "")).strip(),
                str(d.get("ten_cha", "")).strip(),
                str(d.get("ten_me", "")).strip(),
                str(d.get("dan_toc", "Kinh")).strip() or "Kinh",
                str(d.get("dia_chi", "")).strip(),
                str(d.get("gioi_tinh", "Nam")).strip() or "Nam",
                str(d.get("chuc_vu", "")).strip(),
                str(d.get("nghe_nghiep", "")).strip(),
                str(d.get("que_quan", "")).strip(),
                str(d.get("ton_giao", "Không")).strip() or "Không",
                str(d.get("ghi_chu", "")).strip(),
                clean_coord(d.get("vi_do", "0.0"), is_lat=True),
                clean_coord(d.get("kinh_do", "0.0"), is_lat=False),
                str(d.get("chia_se", "1")).strip() or "1",
                str(d.get("tam_tru", "0")).strip() or "0",
                ds_name,
                dirty,
            ))
            c.commit()

    def get_dirty(self):
        with self._conn() as c:
            return [dict(r) for r in c.execute("SELECT * FROM nhan_khau WHERE dirty=1").fetchall()]

    def mark_synced(self):
        with self._conn() as c:
            c.execute("UPDATE nhan_khau SET dirty=0")
            c.commit()

    def get_list_names(self):
        with self._conn() as c:
            rows = c.execute("SELECT DISTINCT ten_danh_sach FROM nhan_khau WHERE ten_danh_sach != '' ORDER BY ten_danh_sach").fetchall()
            names = [r["ten_danh_sach"] for r in rows]
            if DEFAULT_LIST_NAME not in names:
                names.insert(0, DEFAULT_LIST_NAME)
            return names

    def delete_list(self, list_name):
        if list_name == DEFAULT_LIST_NAME:
            return
        with self._conn() as c:
            c.execute("DELETE FROM nhan_khau WHERE ten_danh_sach=?", (list_name,))
            c.commit()

    def all_records(self):
        with self._conn() as c:
            return [dict(r) for r in c.execute("SELECT * FROM nhan_khau ORDER BY ho_ten COLLATE NOCASE ASC").fetchall()]


class Ap6ThanhNienApp(App):
    def build(self):
        Window.clearcolor = C_BG
        self.title = "Ấp 6 Tà Lài - Quản Lý Thanh Niên"
        self.db = LocalDB(os.path.join(self.user_data_dir, "ap6_thanh_nien.db"))
        self.unlocked = False
        self.near_mode = False
        self.logged_in_email = self.db.get_cfg("email", ADMIN_EMAIL).strip()
        self.logged_in_role = "Quản trị viên (Admin)"
        self.current_ref_lat = self.db.get_cfg("ref_lat", "11.3850")
        self.current_ref_lon = self.db.get_cfg("ref_lon", "107.4150")
        self.filtered_cache = []

        if not self.db.all_records():
            for sample in [
                {
                    "ho_ten": "NGUYỄN KHANG HOÀNG VŨ",
                    "sdt": "0395xxxxxx",
                    "ngay_sinh": "2003-08-07",
                    "quan_he_chu_ho": "CON",
                    "ten_chu_ho": "NGUYỄN KHANG BA",
                    "dan_toc": "Kinh",
                    "dia_chi": "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
                    "gioi_tinh": "Nam",
                    "nghe_nghiep": "Làm vườn",
                    "vi_do": "11.385800",
                    "kinh_do": "107.415600",
                    "ten_danh_sach": DEFAULT_LIST_NAME,
                },
                {
                    "ho_ten": "BÙI VĂN DUY HẠNH",
                    "sdt": "09xxxxxxxx",
                    "ngay_sinh": "2002-05-14",
                    "quan_he_chu_ho": "CON",
                    "ten_chu_ho": "BÙI VĂN HIỆP",
                    "dan_toc": "Kinh",
                    "dia_chi": "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
                    "gioi_tinh": "Nam",
                    "nghe_nghiep": "Công nhân",
                    "vi_do": "11.386300",
                    "kinh_do": "107.416100",
                    "ten_danh_sach": DEFAULT_LIST_NAME,
                },
            ]:
                self.db.upsert(sample, dirty=0)

        init_logo = self.get_active_logo_path()
        if os.path.exists(init_logo):
            self.icon = init_logo

        from kivy.uix.floatlayout import FloatLayout
        self.app_shell = FloatLayout()
        init_bg = self.get_active_bg_path()
        self.bg_watermark = KivyImage(
            source=init_bg if os.path.exists(init_bg) else "",
            allow_stretch=True,
            keep_ratio=False,
            size_hint=(1, 1),
            pos_hint={"x": 0, "y": 0},
        )
        self.app_shell.add_widget(self.bg_watermark)

        self.root_container = BoxLayout(orientation="vertical", size_hint=(1, 1), pos_hint={"x": 0, "y": 0})
        self.app_shell.add_widget(self.root_container)
        self.show_lock_screen()
        return self.app_shell

    def get_active_logo_path(self):
        custom = self.db.get_cfg("custom_logo_path", "").strip()
        if custom and os.path.exists(custom):
            return custom
        return LOGO_TA_LAI_PATH

    def get_active_bg_path(self):
        custom = self.db.get_cfg("custom_bg_path", "").strip()
        if custom and os.path.exists(custom):
            return custom
        return BG_TA_LAI_PATH

    def apply_brand_assets(self):
        logo_p = self.get_active_logo_path()
        bg_p = self.get_active_bg_path()
        if logo_p and os.path.exists(logo_p):
            self.icon = logo_p
        if hasattr(self, "bg_watermark") and bg_p and os.path.exists(bg_p):
            self.bg_watermark.source = bg_p
            self.bg_watermark.reload()

    def is_admin(self):
        em = (self.logged_in_email or "").strip().lower()
        admin_cfg = self.db.get_cfg("admin_email", ADMIN_EMAIL).strip().lower()
        return em in (ADMIN_EMAIL.lower(), admin_cfg)

    # --- 1. MÀN HÌNH ĐĂNG NHẬP BẮT BUỘC NHẬP GMAIL + MÃ PIN ---
    def show_lock_screen(self):
        self.unlocked = False
        self.root_container.clear_widgets()

        outer = BoxLayout(orientation="vertical", padding=dp(18), spacing=dp(10))
        outer.add_widget(BoxLayout(size_hint_y=0.06))

        card = CardBox(orientation="vertical", padding=dp(16), spacing=dp(7), size_hint_y=None, height=dp(470))
        active_logo = self.get_active_logo_path()
        if os.path.exists(active_logo):
            logo_top = KivyImage(
                source=active_logo,
                allow_stretch=True,
                keep_ratio=True,
                size_hint=(None, None),
                size=(dp(82), dp(82)),
                pos_hint={"center_x": 0.5},
            )
            card.add_widget(logo_top)
        card.add_widget(VnLabel(
            text="Ấp 6 Tà Lài — Xác thực Danh tính",
            color=C_NAVY,
            bold=True,
            font_size="18sp",
            size_hint_y=None,
            height=dp(28),
        ))
        card.add_widget(VnLabel(
            text=f"Người tạo app: {DEFAULT_CREATOR}",
            color=C_MUTED,
            font_size="12sp",
            size_hint_y=None,
            height=dp(20),
        ))

        badge = CardBox(bg_color=C_SOFT_BLUE, radius=6, orientation="vertical", padding=dp(8), size_hint_y=None, height=dp(48))
        badge.add_widget(VnLabel(
            text="Bắt buộc nhập Gmail cán bộ & Mã PIN nội bộ để xác định danh tính truy cập.",
            color=C_NAVY,
            bold=True,
            font_size="11sp",
            halign="left",
            valign="middle",
        ))
        badge.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        card.add_widget(badge)

        lbl_em = VnLabel(text="Gmail cán bộ đăng nhập (*):", color=C_TEXT, bold=True, font_size="12sp", size_hint_y=None, height=dp(20), halign="left")
        lbl_em.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        card.add_widget(lbl_em)

        self.inp_login_email = VnInput(
            text=self.db.get_cfg("email", ""),
            hint_text="Nhập địa chỉ Gmail của bạn (VD: huuhiep0690@gmail.com)",
            size_hint_y=None,
            height=dp(40),
        )
        card.add_widget(self.inp_login_email)

        lbl_p = VnLabel(text="Mã PIN đăng nhập (*):", color=C_TEXT, bold=True, font_size="12sp", size_hint_y=None, height=dp(20), halign="left")
        lbl_p.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        card.add_widget(lbl_p)

        self.inp_pin = VnInput(
            text="",
            hint_text="Nhập mã PIN đăng nhập",
            password=True,
            size_hint_y=None,
            height=dp(40),
        )
        self.inp_pin.bind(on_text_validate=lambda *_: self.verify_login())
        card.add_widget(self.inp_pin)

        self.lbl_pin_err = VnLabel(text="", color=C_RED, font_size="12sp", size_hint_y=None, height=dp(22))
        card.add_widget(self.lbl_pin_err)

        btn_unlock = FlatBtn(text="🔐 Xác thực Gmail & Mở khóa", bg_color=C_NAVY, size_hint_y=None, height=dp(44))
        btn_unlock.bind(on_press=lambda *_: self.verify_login())
        card.add_widget(btn_unlock)

        outer.add_widget(card)
        outer.add_widget(BoxLayout(size_hint_y=0.14))
        self.root_container.add_widget(outer)

    def verify_login(self):
        email = self.inp_login_email.text.strip().lower()
        entered_pin = self.inp_pin.text.strip()

        if not email or "@" not in email or not email.endswith("@gmail.com"):
            self.lbl_pin_err.text = "Vui lòng nhập địa chỉ @gmail.com hợp lệ để xác định danh tính!"
            return

        # Kiểm tra danh sách Gmail được phép (Admin mặc định + danh sách Gmail đã lưu)
        allowed_raw = self.db.get_cfg("allowed_emails", ADMIN_EMAIL).lower()
        allowed_list = [x.strip() for x in allowed_raw.split(",") if x.strip()]
        if ADMIN_EMAIL.lower() not in allowed_list:
            allowed_list.append(ADMIN_EMAIL.lower())

        if email not in allowed_list:
            self.lbl_pin_err.text = f"Gmail '{email}' chưa được cấp quyền truy cập nội bộ!"
            return

        saved_pin = self.db.get_cfg("pin", DEFAULT_PIN)
        if entered_pin != saved_pin:
            self.lbl_pin_err.text = "Mã PIN đăng nhập chưa đúng. Thử lại!"
            return

        self.logged_in_email = email
        self.db.set_cfg("email", email)
        if self.is_admin():
            self.logged_in_role = f"Admin: {email} (Ấp đội trưởng Ấp 6)"
        else:
            self.logged_in_role = f"Cán bộ: {email}"

        self.unlocked = True
        self.build_main_ui()
        self.apply_filters()

    # --- ADMIN ĐỔI MÃ PIN ĐĂNG NHẬP & QUẢN LÝ GMAIL ---
    def open_admin_pin_popup(self):
        if not self.is_admin():
            self.lbl_sync_msg.text = "Chỉ Admin mới có quyền đổi mã PIN!"
            return

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(VnLabel(
            text=f"Tài khoản Admin: {self.logged_in_email}",
            color=C_SOFT_AMBER,
            bold=True,
            font_size="12sp",
            size_hint_y=None,
            height=dp(22),
            halign="left",
        ))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))

        box.add_widget(VnLabel(text="Mã PIN hiện tại:", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_old = VnInput(text="", password=True, hint_text="Nhập mã PIN cũ", size_hint_y=None, height=dp(36))
        box.add_widget(inp_old)

        box.add_widget(VnLabel(text="Mã PIN mới (4–8 ký tự/số):", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_new = VnInput(text="", password=True, hint_text="Nhập mã PIN mới", size_hint_y=None, height=dp(36))
        box.add_widget(inp_new)

        box.add_widget(VnLabel(text="Xác nhận mã PIN mới:", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_cfm = VnInput(text="", password=True, hint_text="Nhập lại mã PIN mới", size_hint_y=None, height=dp(36))
        box.add_widget(inp_cfm)

        box.add_widget(VnLabel(text="Danh sách Gmail được phép đăng nhập (cách nhau dấu phẩy):", color=C_WHITE, font_size="11sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_emails = VnInput(text=self.db.get_cfg("allowed_emails", ADMIN_EMAIL), size_hint_y=None, height=dp(36))
        box.add_widget(inp_emails)

        lbl_err = VnLabel(text="", color=C_SOFT_AMBER, font_size="12sp", size_hint_y=None, height=dp(22))
        box.add_widget(lbl_err)

        pop = Popup(title="Admin — Đổi mã PIN & Phân quyền Gmail", title_font=VN_FONT, content=box, size_hint=(0.92, 0.78))

        def _save_pin(*_):
            cur_pin = self.db.get_cfg("pin", DEFAULT_PIN)
            if inp_old.text.strip() != cur_pin:
                lbl_err.text = "Mã PIN hiện tại chưa chính xác!"
                return
            np = inp_new.text.strip()
            if len(np) < 4:
                lbl_err.text = "Mã PIN mới phải có ít nhất 4 ký tự!"
                return
            if np != inp_cfm.text.strip():
                lbl_err.text = "Xác nhận mã PIN mới không khớp!"
                return

            self.db.set_cfg("pin", np)
            emails_val = inp_emails.text.strip() or ADMIN_EMAIL
            if ADMIN_EMAIL not in emails_val.lower():
                emails_val = ADMIN_EMAIL + ", " + emails_val
            self.db.set_cfg("allowed_emails", emails_val)
            pop.dismiss()
            self.lbl_sync_msg.text = "Admin đã cập nhật mã PIN mới!"

        btn_save = FlatBtn(text="💾 Lưu mã PIN mới", bg_color=C_GREEN, size_hint_y=None, height=dp(42))
        btn_save.bind(on_press=_save_pin)
        box.add_widget(btn_save)
        pop.open()

    # --- ADMIN THAY THẾ LOGO & HÌNH NỀN MỜ TOÀN ỨNG DỤNG ---
    def open_admin_branding_popup(self):
        if not self.is_admin():
            self.lbl_sync_msg.text = "Chỉ Admin mới có quyền đổi Logo và Hình nền!"
            return

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(VnLabel(
            text="Quản trị Giao diện — Thay Logo & Hình nền mờ Tà Lài",
            color=C_SOFT_AMBER,
            bold=True,
            font_size="13sp",
            size_hint_y=None,
            height=dp(24),
            halign="left",
        ))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))

        preview_row = BoxLayout(size_hint_y=None, height=dp(68), spacing=dp(10))
        cur_logo = self.get_active_logo_path()
        img_prev = KivyImage(
            source=cur_logo if os.path.exists(cur_logo) else "",
            allow_stretch=True,
            keep_ratio=True,
            size_hint=(None, None),
            size=(dp(64), dp(64)),
        )
        preview_row.add_widget(img_prev)

        lbl_info = VnLabel(
            text=f"Logo: {os.path.basename(cur_logo)}\nNền mờ: {os.path.basename(self.get_active_bg_path())} (Độ đậm: {self.db.get_cfg('bg_opacity', '18')}%)",
            color=C_WHITE,
            font_size="11sp",
            halign="left",
            valign="middle",
        )
        lbl_info.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        preview_row.add_widget(lbl_info)
        box.add_widget(preview_row)

        btn_pick_logo = FlatBtn(
            text="🏅 1. Chọn ảnh Logo mới từ máy (.png / .jpg)",
            bg_color=C_BLUE,
            size_hint_y=None,
            height=dp(40),
            font_size="12sp",
        )
        box.add_widget(btn_pick_logo)

        op_row = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6))
        lbl_op = VnLabel(
            text="Độ đậm hình nền mờ (5% - 35%):",
            color=C_WHITE,
            font_size="12sp",
            size_hint_x=0.65,
            halign="left",
            valign="middle",
        )
        lbl_op.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_opacity = VnInput(
            text=self.db.get_cfg("bg_opacity", "18"),
            hint_text="18",
            size_hint_x=0.35,
        )
        op_row.add_widget(lbl_op)
        op_row.add_widget(inp_opacity)
        box.add_widget(op_row)

        btn_pick_bg = FlatBtn(
            text="🏞 2. Chọn ảnh Hình nền phong cảnh mới (tự làm mờ)",
            bg_color=C_TEAL,
            size_hint_y=None,
            height=dp(40),
            font_size="12sp",
        )
        box.add_widget(btn_pick_bg)

        btn_reapply_op = FlatBtn(
            text="✨ Cập nhật độ mờ cho hình nền hiện tại",
            bg_color=C_GREEN,
            size_hint_y=None,
            height=dp(38),
            font_size="12sp",
        )
        box.add_widget(btn_reapply_op)

        btn_restore = FlatBtn(
            text="↺ Khôi phục Logo & Phong cảnh Tà Lài mặc định",
            bg_color=C_AMBER,
            size_hint_y=None,
            height=dp(38),
            font_size="12sp",
        )
        box.add_widget(btn_restore)

        lbl_msg = VnLabel(text="", color=C_SOFT_AMBER, font_size="11sp", size_hint_y=None, height=dp(26))
        box.add_widget(lbl_msg)

        pop = Popup(title="Admin — Đổi Logo & Hình nền App", title_font=VN_FONT, content=box, size_hint=(0.94, 0.78))

        def _choose_image_file(mode):
            fc_box = BoxLayout(orientation="vertical", padding=dp(8), spacing=dp(6))
            fc = FileChooserListView(path=os.path.expanduser("~"), filters=["*.png", "*.jpg", "*.jpeg", "*.webp"])
            fc_box.add_widget(fc)

            r_btn = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(8))
            b_cancel = FlatBtn(text="Hủy", bg_color=C_MUTED)
            b_ok = FlatBtn(text="Áp dụng ảnh này", bg_color=C_GREEN)
            r_btn.add_widget(b_cancel)
            r_btn.add_widget(b_ok)
            fc_box.add_widget(r_btn)

            fc_pop = Popup(
                title="Chọn ảnh Logo" if mode == "logo" else "Chọn ảnh Hình nền phong cảnh",
                title_font=VN_FONT,
                content=fc_box,
                size_hint=(0.95, 0.85),
            )
            b_cancel.bind(on_press=fc_pop.dismiss)

            def _apply_selected(*_):
                if not fc.selection:
                    return
                chosen = fc.selection[0]
                os.makedirs(self.user_data_dir, exist_ok=True)
                if mode == "logo":
                    dst_logo = os.path.join(self.user_data_dir, "admin_custom_logo.png")
                    try:
                        from PIL import Image as PilImage
                        im = PilImage.open(chosen).convert("RGBA")
                        im.thumbnail((512, 512), PilImage.LANCZOS)
                        im.save(dst_logo)
                    except Exception:
                        import shutil
                        shutil.copy(chosen, dst_logo)
                    self.db.set_cfg("custom_logo_path", dst_logo)
                    img_prev.source = dst_logo
                    img_prev.reload()
                    lbl_msg.text = "Đã cập nhật Logo mới!"
                else:
                    try:
                        op_val = int(inp_opacity.text.strip())
                    except Exception:
                        op_val = 18
                    op_val = max(5, min(35, op_val))
                    self.db.set_cfg("bg_opacity", str(op_val))
                    raw_copy = os.path.join(self.user_data_dir, "admin_custom_bg_raw.png")
                    import shutil
                    shutil.copy(chosen, raw_copy)
                    dst_bg = os.path.join(self.user_data_dir, "admin_custom_bg_faint.jpg")
                    build_faint_background(raw_copy, dst_bg, opacity_pct=op_val)
                    self.db.set_cfg("custom_bg_path", dst_bg)
                    lbl_msg.text = f"Đã cập nhật Hình nền mờ ({op_val}%)!"

                fc_pop.dismiss()
                self.apply_brand_assets()
                self.build_main_ui()
                self.apply_filters()

            b_ok.bind(on_press=_apply_selected)
            fc_pop.open()

        def _reapply_opacity(*_):
            try:
                op_val = int(inp_opacity.text.strip())
            except Exception:
                op_val = 18
            op_val = max(5, min(35, op_val))
            self.db.set_cfg("bg_opacity", str(op_val))
            raw_custom = os.path.join(self.user_data_dir, "admin_custom_bg_raw.png")
            source_raw = raw_custom if os.path.exists(raw_custom) else (
                BG_TA_LAI_RAW_PATH if os.path.exists(BG_TA_LAI_RAW_PATH) else BG_TA_LAI_PATH
            )
            dst_bg = os.path.join(self.user_data_dir, "admin_custom_bg_faint.jpg")
            build_faint_background(source_raw, dst_bg, opacity_pct=op_val)
            self.db.set_cfg("custom_bg_path", dst_bg)
            self.apply_brand_assets()
            lbl_msg.text = f"Đã chỉnh độ đậm nền mờ thành {op_val}%!"

        def _restore_default(*_):
            self.db.set_cfg("custom_logo_path", "")
            self.db.set_cfg("custom_bg_path", "")
            self.db.set_cfg("bg_opacity", "18")
            self.apply_brand_assets()
            pop.dismiss()
            self.build_main_ui()
            self.apply_filters()
            self.lbl_sync_msg.text = "Đã khôi phục Logo & Nền Tà Lài mặc định"

        btn_pick_logo.bind(on_press=lambda *_: _choose_image_file("logo"))
        btn_pick_bg.bind(on_press=lambda *_: _choose_image_file("bg"))
        btn_reapply_op.bind(on_press=_reapply_opacity)
        btn_restore.bind(on_press=_restore_default)
        pop.open()

    # --- 2. GIAO DIỆN CHÍNH ---
    def build_main_ui(self):
        self.root_container.clear_widgets()
        main = BoxLayout(orientation="vertical", padding=[dp(8), dp(6), dp(8), dp(6)], spacing=dp(6))

        # Header App + Logo Tà Lài + Định danh Gmail + Nút Đổi PIN (Admin) + Khóa lại
        hdr = CardBox(orientation="horizontal", padding=[dp(8), dp(6)], size_hint_y=None, height=dp(64), spacing=dp(6))
        active_logo_hdr = self.get_active_logo_path()
        if os.path.exists(active_logo_hdr):
            hdr_logo = KivyImage(
                source=active_logo_hdr,
                allow_stretch=True,
                keep_ratio=True,
                size_hint=(None, None),
                size=(dp(48), dp(48)),
                pos_hint={"center_y": 0.5},
            )
            hdr.add_widget(hdr_logo)
        title_box = BoxLayout(orientation="vertical")
        t1 = VnLabel(text="Ấp 6 Tà Lài", color=C_NAVY, bold=True, font_size="16sp", halign="left", valign="middle")
        t1.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        t2 = VnLabel(text=f"👤 {self.logged_in_role}", color=C_BLUE, bold=True, font_size="11sp", halign="left", valign="middle")
        t2.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        title_box.add_widget(t1)
        title_box.add_widget(t2)
        hdr.add_widget(title_box)

        if self.is_admin():
            btn_brand = FlatBtn(text="🖼 Ảnh/Logo", bg_color=C_SOFT_BLUE, fg_color=C_TEAL, font_size="11sp", size_hint_x=None, width=dp(78))
            btn_brand.bind(on_press=lambda *_: self.open_admin_branding_popup())
            hdr.add_widget(btn_brand)

            btn_pin = FlatBtn(text="🔑 PIN", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=None, width=dp(58))
            btn_pin.bind(on_press=lambda *_: self.open_admin_pin_popup())
            hdr.add_widget(btn_pin)

        btn_lock = FlatBtn(text="🔒 Khóa", bg_color=C_SOFT_AMBER, fg_color=C_AMBER, font_size="11sp", size_hint_x=None, width=dp(68))
        btn_lock.bind(on_press=lambda *_: self.show_lock_screen())
        hdr.add_widget(btn_lock)
        main.add_widget(hdr)

        # Hàng nút chức năng chính: Tra cứu | Lọc & Excel | + Nhập mới | Đồng bộ
        pills = BoxLayout(size_hint_y=None, height=dp(36), spacing=dp(6))
        btn_search_tab = FlatBtn(text="🔍 Tra cứu", bg_color=C_BLUE, font_size="12sp")
        btn_search_tab.bind(on_press=lambda *_: self.focus_search())

        btn_export_hub = FlatBtn(text="📊 Lọc & Excel", bg_color=C_SOFT_AMBER, fg_color=C_AMBER, font_size="12sp")
        btn_export_hub.bind(on_press=lambda *_: self.open_excel_manager_popup())

        btn_add = FlatBtn(text="+ Nhập mới", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="12sp")
        btn_add.bind(on_press=lambda *_: self.open_form_popup(None))

        btn_sync = FlatBtn(text="🔄 Đồng bộ", bg_color=C_GREEN, font_size="12sp")
        btn_sync.bind(on_press=lambda *_: self.sync_data())

        pills.add_widget(btn_search_tab)
        pills.add_widget(btn_export_hub)
        pills.add_widget(btn_add)
        pills.add_widget(btn_sync)
        main.add_widget(pills)

        # Bảng điều khiển lọc
        filter_scroll = ScrollView(size_hint_y=None, height=dp(238))
        fbox = CardBox(orientation="vertical", padding=dp(8), spacing=dp(5), size_hint_y=None)
        fbox.bind(minimum_height=fbox.setter("height"))

        # Dòng 1: Lọc nhanh 18-25 tuổi + Nhập Excel + Link
        row_18_25 = BoxLayout(size_hint_y=None, height=dp(32), spacing=dp(5))
        self.btn_18_25 = FlatBtn(text="⚡ Thanh niên 18-25 tuổi", bg_color=C_SOFT_AMBER, fg_color=C_TEXT, font_size="11sp")
        self.btn_18_25.bind(on_press=lambda *_: self.quick_filter_18_25())
        btn_imp_xl = FlatBtn(text="📥 Nhập Excel", bg_color=C_TEAL, font_size="11sp", size_hint_x=None, width=dp(92))
        btn_imp_xl.bind(on_press=lambda *_: self.open_excel_manager_popup())
        btn_cfg_url = FlatBtn(text="⚙ Link", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=None, width=dp(54))
        btn_cfg_url.bind(on_press=lambda *_: self.open_sync_config_popup())
        row_18_25.add_widget(self.btn_18_25)
        row_18_25.add_widget(btn_imp_xl)
        row_18_25.add_widget(btn_cfg_url)
        fbox.add_widget(row_18_25)

        # Dòng 2: Chọn Danh sách (Tất cả danh sách / Danh sách chính / Danh sách phụ...)
        row_ds = BoxLayout(size_hint_y=None, height=dp(34), spacing=dp(6))
        lbl_ds = VnLabel(text="Danh sách:", color=C_NAVY, bold=True, font_size="12sp", size_hint_x=0.28, halign="left", valign="middle")
        lbl_ds.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        self.spn_list_name = VnSpinner(
            text="Tất cả danh sách",
            values=["Tất cả danh sách"] + self.db.get_list_names(),
            size_hint_x=0.72,
        )
        self.spn_list_name.bind(text=lambda *_: self.apply_filters())
        row_ds.add_widget(lbl_ds)
        row_ds.add_widget(self.spn_list_name)
        fbox.add_widget(row_ds)

        # Dòng 3: Giới tính + Tuổi từ .. đến ..
        row_age = BoxLayout(size_hint_y=None, height=dp(34), spacing=dp(6))
        self.spn_gender = VnSpinner(text="Tất cả GT", values=("Tất cả GT", "Nam", "Nữ"), size_hint_x=0.36)
        self.spn_gender.bind(text=lambda *_: self.apply_filters())
        self.inp_age_min = VnInput(text="", hint_text="Từ tuổi (VD: 18)", size_hint_x=0.32)
        self.inp_age_max = VnInput(text="", hint_text="Đến tuổi (VD: 25)", size_hint_x=0.32)
        row_age.add_widget(self.spn_gender)
        row_age.add_widget(self.inp_age_min)
        row_age.add_widget(self.inp_age_max)
        fbox.add_widget(row_age)

        # Dòng 4: Nghề nghiệp / chức vụ
        self.inp_job = VnInput(
            text="",
            hint_text="Lọc nghề nghiệp / chức vụ (VD: làm vườn, công nhân)",
            size_hint_y=None,
            height=dp(34),
        )
        fbox.add_widget(self.inp_job)

        # Dòng 5: Từ khóa + Dân số + Tìm
        row_kw = BoxLayout(size_hint_y=None, height=dp(34), spacing=dp(5))
        self.inp_kw = VnInput(text="", hint_text="Từ khóa: tên, SĐT, địa chỉ, chủ hộ", size_hint_x=0.62)
        self.inp_kw.bind(on_text_validate=lambda *_: self.apply_filters())
        btn_pop = FlatBtn(text="Dân số", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=0.18)
        btn_pop.bind(on_press=lambda *_: self.show_stats_popup())
        btn_find = FlatBtn(text="Tìm", bg_color=C_BLUE, font_size="12sp", size_hint_x=0.20)
        btn_find.bind(on_press=lambda *_: self.apply_filters())
        row_kw.add_widget(self.inp_kw)
        row_kw.add_widget(btn_pop)
        row_kw.add_widget(btn_find)
        fbox.add_widget(row_kw)

        # Dòng 6: Quét ở gần + Chế độ + Đặt lại
        row_near = BoxLayout(size_hint_y=None, height=dp(34), spacing=dp(5))
        self.btn_near = FlatBtn(text="📍 Quét ở gần", bg_color=C_TEAL, font_size="12sp", size_hint_x=0.42)
        self.btn_near.bind(on_press=lambda *_: self.toggle_near_scan())
        self.spn_mode = VnSpinner(text="Tất cả", values=("Tất cả", "Chủ hộ", "Tạm trú", "Chờ gửi"), size_hint_x=0.33)
        self.spn_mode.bind(text=lambda *_: self.apply_filters())
        btn_reset = FlatBtn(text="Đặt lại", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=0.25)
        btn_reset.bind(on_press=lambda *_: self.reset_filters())
        row_near.add_widget(self.btn_near)
        row_near.add_widget(self.spn_mode)
        row_near.add_widget(btn_reset)
        fbox.add_widget(row_near)

        filter_scroll.add_widget(fbox)
        main.add_widget(filter_scroll)

        # Nút xanh xuất file Excel (.xlsx) danh sách đang lọc
        self.btn_excel = FlatBtn(
            text="📊 Xuất file Excel (.xlsx) danh sách đang lọc",
            bg_color=C_GREEN,
            size_hint_y=None,
            height=dp(36),
            font_size="12sp",
        )
        self.btn_excel.bind(on_press=lambda *_: self.export_filtered_excel())
        main.add_widget(self.btn_excel)

        # Thanh đếm số lượng + trạng thái đồng bộ
        info_bar = BoxLayout(size_hint_y=None, height=dp(24))
        self.lbl_count = VnLabel(text="Hiển thị 0 / 0 công dân", color=C_MUTED, font_size="11sp", halign="left", valign="middle")
        self.lbl_count.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        self.lbl_sync_msg = VnLabel(text="Sẵn sàng", color=C_BLUE, font_size="11sp", halign="right", valign="middle")
        self.lbl_sync_msg.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        info_bar.add_widget(self.lbl_count)
        info_bar.add_widget(self.lbl_sync_msg)
        main.add_widget(info_bar)

        # Danh sách thẻ công dân
        self.list_scroll = ScrollView()
        self.cards_box = BoxLayout(orientation="vertical", size_hint_y=None, spacing=dp(8), padding=[0, dp(2)])
        self.cards_box.bind(minimum_height=self.cards_box.setter("height"))
        self.list_scroll.add_widget(self.cards_box)
        main.add_widget(self.list_scroll)

        self.root_container.add_widget(main)

    def refresh_list_spinner(self):
        if hasattr(self, "spn_list_name"):
            cur = self.spn_list_name.text
            opts = ["Tất cả danh sách"] + self.db.get_list_names()
            self.spn_list_name.values = opts
            if cur not in opts:
                self.spn_list_name.text = "Tất cả danh sách"

    # --- HỘP THOẠI QUẢN LÝ LỌC, TẢI MẪU, NHẬP EXCEL & DANH SÁCH PHỤ ---
    def open_excel_manager_popup(self):
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))

        box.add_widget(VnLabel(
            text="Quản lý Danh sách & Tệp Excel (.xlsx)",
            color=C_WHITE,
            bold=True,
            font_size="15sp",
            size_hint_y=None,
            height=dp(26),
        ))

        # 1. Tải file Excel mẫu
        btn_tpl = FlatBtn(
            text="📄 1. Tải file Excel mẫu chuẩn (.xlsx)",
            bg_color=C_BLUE,
            size_hint_y=None,
            height=dp(40),
            font_size="12sp",
        )
        box.add_widget(btn_tpl)

        # 2. Đặt tên danh sách mới / danh sách phụ khi nhập Excel
        lbl_ln = VnLabel(
            text="2. Tên danh sách khi nhập Excel (VD: Danh sách phụ, Khám NVQS...):",
            color=C_WHITE,
            font_size="12sp",
            size_hint_y=None,
            height=dp(22),
            halign="left",
        )
        lbl_ln.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        box.add_widget(lbl_ln)

        inp_list_name = VnInput(
            text="Danh sách phụ",
            hint_text="Nhập tên danh sách mới hoặc 'Danh sách chính'",
            size_hint_y=None,
            height=dp(38),
        )
        box.add_widget(inp_list_name)

        btn_pick_excel = FlatBtn(
            text="📥 3. Chọn file Excel (.xlsx / .csv) để nhập dữ liệu",
            bg_color=C_TEAL,
            size_hint_y=None,
            height=dp(42),
            font_size="12sp",
        )
        box.add_widget(btn_pick_excel)

        # 3. Xuất file Excel danh sách đang lọc
        btn_exp_now = FlatBtn(
            text="📊 4. Xuất file Excel (.xlsx) danh sách đang lọc",
            bg_color=C_GREEN,
            size_hint_y=None,
            height=dp(40),
            font_size="12sp",
        )
        box.add_widget(btn_exp_now)

        lbl_status = VnLabel(text="", color=C_SOFT_AMBER, font_size="12sp", size_hint_y=None, height=dp(36))
        box.add_widget(lbl_status)

        pop = Popup(title="Lọc & Nhập / Xuất Excel", title_font=VN_FONT, content=box, size_hint=(0.94, 0.72))

        def _download_template(*_):
            out_dir = os.path.expanduser("~/Downloads") if os.path.exists(os.path.expanduser("~/Downloads")) else self.user_data_dir
            tpl_path = os.path.join(out_dir, "Mau_Nhap_Nhan_Khau_Ap6.xlsx")
            saved = create_sample_excel_file(tpl_path)
            lbl_status.text = f"Đã tạo file mẫu tại:\n{saved}"
            self.lbl_sync_msg.text = "Đã tải file mẫu Excel"

        def _open_file_chooser(*_):
            target_list = inp_list_name.text.strip() or "Danh sách phụ"
            fc_box = BoxLayout(orientation="vertical", padding=dp(8), spacing=dp(6))
            start_dir = os.path.expanduser("~")
            fc = FileChooserListView(path=start_dir, filters=["*.xlsx", "*.xls", "*.csv"])
            fc_box.add_widget(fc)

            row_btn = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(8))
            btn_cancel = FlatBtn(text="Hủy", bg_color=C_MUTED)
            btn_ok = FlatBtn(text=f"Nhập vào '{target_list}'", bg_color=C_GREEN)
            row_btn.add_widget(btn_cancel)
            row_btn.add_widget(btn_ok)
            fc_box.add_widget(row_btn)

            fc_pop = Popup(title="Chọn tệp Excel / CSV", title_font=VN_FONT, content=fc_box, size_hint=(0.95, 0.85))
            btn_cancel.bind(on_press=fc_pop.dismiss)

            def _do_import(*_):
                if not fc.selection:
                    return
                filepath = fc.selection[0]
                count, err = self.import_excel_file(filepath, target_list)
                fc_pop.dismiss()
                if err:
                    lbl_status.text = f"Lỗi nhập file: {err}"
                else:
                    self.refresh_list_spinner()
                    self.spn_list_name.text = target_list
                    self.apply_filters()
                    lbl_status.text = f"Đã nhập {count} hồ sơ vào '{target_list}'!"
                    self.lbl_sync_msg.text = f"Nhập +{count} ({target_list})"

            btn_ok.bind(on_press=_do_import)
            fc_pop.open()

        def _export_from_modal(*_):
            pop.dismiss()
            self.export_filtered_excel()

        btn_tpl.bind(on_press=_download_template)
        btn_pick_excel.bind(on_press=_open_file_chooser)
        btn_exp_now.bind(on_press=_export_from_modal)
        pop.open()

    def import_excel_file(self, filepath, list_name):
        try:
            ext = os.path.splitext(filepath)[1].lower()
            raw_rows = []
            if ext in (".xlsx", ".xlsm"):
                import openpyxl
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                rows_iter = list(ws.iter_rows(values_only=True))
                if len(rows_iter) <= 1:
                    return 0, "Tệp Excel không có dữ liệu"
                headers = [str(h or "").strip() for h in rows_iter[0]]
                for r in rows_iter[1:]:
                    row_dict = {}
                    for idx, h in enumerate(headers):
                        if h and idx < len(r):
                            row_dict[h] = r[idx] if r[idx] is not None else ""
                    raw_rows.append(row_dict)
            elif ext == ".csv":
                import csv
                with open(filepath, "r", encoding="utf-8-sig") as f:
                    reader = csv.DictReader(f)
                    for r in reader:
                        raw_rows.append(dict(r))
            else:
                return 0, "Chỉ hỗ trợ định dạng .xlsx hoặc .csv"

            imported = 0
            for item in raw_rows:
                ho_ten = str(
                    item.get("Họ tên") or item.get("ho_ten") or item.get("Họ và tên") or ""
                ).strip()
                if not ho_ten:
                    continue

                mapped = {
                    "ho_ten": ho_ten,
                    "sdt": item.get("Số điện thoại") or item.get("sdt") or item.get("SĐT") or "",
                    "ngay_sinh": item.get("Ngày sinh YYYY-MM-DD") or item.get("Ngày sinh") or item.get("ngay_sinh") or "",
                    "quan_he_chu_ho": item.get("Quan hệ chủ hộ") or item.get("quan_he_chu_ho") or "",
                    "ten_chu_ho": item.get("Tên chủ hộ") or item.get("ten_chu_ho") or "",
                    "ten_cha": item.get("Tên cha") or item.get("ten_cha") or "",
                    "ten_me": item.get("Tên mẹ") or item.get("ten_me") or "",
                    "dan_toc": item.get("Dân tộc") or item.get("dan_toc") or "Kinh",
                    "dia_chi": item.get("Địa chỉ") or item.get("dia_chi") or "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
                    "gioi_tinh": item.get("Giới tính") or item.get("gioi_tinh") or "Nam",
                    "chuc_vu": item.get("Chức vụ") or item.get("chuc_vu") or "",
                    "nghe_nghiep": item.get("Nghề nghiệp") or item.get("nghe_nghiep") or "",
                    "que_quan": item.get("Quê quán") or item.get("que_quan") or "",
                    "ton_giao": item.get("Tôn giáo") or item.get("ton_giao") or "Không",
                    "ghi_chu": item.get("Ghi chú") or item.get("ghi_chu") or "",
                    "vi_do": item.get("Vĩ độ") or item.get("vi_do") or "0.0",
                    "kinh_do": item.get("Kinh độ") or item.get("kinh_do") or "0.0",
                    "chia_se": item.get("Chia sẻ") or item.get("chia_se") or "1",
                    "tam_tru": item.get("Tạm trú") or item.get("tam_tru") or "0",
                    "ten_danh_sach": list_name,
                }
                self.db.upsert(mapped, dirty=1)
                imported += 1

            return imported, None
        except Exception as ex:
            return 0, str(ex)

    def focus_search(self):
        if hasattr(self, "inp_kw"):
            self.inp_kw.focus = True
            self.apply_filters()

    def quick_filter_18_25(self):
        self.spn_gender.text = "Nam"
        self.inp_age_min.text = "18"
        self.inp_age_max.text = "25"
        self.apply_filters()

    def reset_filters(self):
        self.near_mode = False
        self.btn_near.text = "📍 Quét ở gần"
        if hasattr(self, "spn_list_name"):
            self.spn_list_name.text = "Tất cả danh sách"
        self.spn_gender.text = "Tất cả GT"
        self.inp_age_min.text = ""
        self.inp_age_max.text = ""
        self.inp_job.text = ""
        self.inp_kw.text = ""
        self.spn_mode.text = "Tất cả"
        self.apply_filters()

    def toggle_near_scan(self):
        self.near_mode = not self.near_mode
        self.btn_near.text = "📍 Đang lọc gần" if self.near_mode else "📍 Quét ở gần"
        self.apply_filters()

    def apply_filters(self):
        all_rows = self.db.all_records()
        total_all = len(all_rows)

        sel_list = self.spn_list_name.text if hasattr(self, "spn_list_name") else "Tất cả danh sách"
        gt = self.spn_gender.text
        kw = self.inp_kw.text.strip().lower()
        job = self.inp_job.text.strip().lower()
        mode = self.spn_mode.text

        try:
            age_min = int(self.inp_age_min.text.strip()) if self.inp_age_min.text.strip() else None
        except ValueError:
            age_min = None
        try:
            age_max = int(self.inp_age_max.text.strip()) if self.inp_age_max.text.strip() else None
        except ValueError:
            age_max = None

        matched = []
        for r in all_rows:
            r_list = str(r.get("ten_danh_sach") or DEFAULT_LIST_NAME).strip()
            if sel_list != "Tất cả danh sách" and r_list != sel_list:
                continue
            if gt != "Tất cả GT" and str(r.get("gioi_tinh", "")).strip().lower() != gt.lower():
                continue
            if mode == "Chủ hộ" and str(r.get("quan_he_chu_ho", "")).strip().upper() != "CHỦ HỘ":
                continue
            if mode == "Tạm trú" and str(r.get("tam_tru", "")).strip() != "1":
                continue
            if mode == "Chờ gửi" and not r.get("dirty"):
                continue

            age = calc_age(r.get("ngay_sinh", ""))
            if age_min is not None and (age is None or age < age_min):
                continue
            if age_max is not None and (age is None or age > age_max):
                continue

            if job:
                j_hay = (str(r.get("nghe_nghiep", "")) + " " + str(r.get("chuc_vu", ""))).lower()
                if job not in j_hay:
                    continue

            if kw:
                k_hay = " ".join([
                    str(r.get("ho_ten", "")),
                    str(r.get("sdt", "")),
                    str(r.get("dia_chi", "")),
                    str(r.get("ten_chu_ho", "")),
                    r_list,
                ]).lower()
                if kw not in k_hay:
                    continue

            dist = haversine_meters(self.current_ref_lat, self.current_ref_lon, r.get("vi_do"), r.get("kinh_do"))
            rec_copy = dict(r)
            rec_copy["_dist_m"] = dist
            if self.near_mode and dist is None:
                continue
            matched.append(rec_copy)

        if self.near_mode:
            matched.sort(key=lambda x: x["_dist_m"] if x["_dist_m"] is not None else 999999999)

        self.filtered_cache = matched
        self.lbl_count.text = f"Hiển thị {len(matched)} / {total_all} công dân"
        self.render_cards(matched[:80])

    def render_cards(self, rows):
        self.cards_box.clear_widgets()
        if not rows:
            self.cards_box.add_widget(VnLabel(
                text="Chưa có dữ liệu hiển thị.\nBấm '🔄 Đồng bộ' để tải từ Google Sheets hoặc '📥 Nhập Excel'.",
                color=C_MUTED,
                font_size="12sp",
                size_hint_y=None,
                height=dp(70),
            ))
            return

        for r in rows:
            card = CardBox(orientation="vertical", padding=dp(10), spacing=dp(3), size_hint_y=None, height=dp(152))

            # Hàng 1: Tên + Nhãn danh sách phụ (nếu có) + Khoảng cách + Sửa
            r1 = BoxLayout(size_hint_y=None, height=dp(26), spacing=dp(4))
            lbl_name = VnLabel(
                text=r.get("ho_ten", "").upper(),
                color=C_NAVY,
                bold=True,
                font_size="14sp",
                halign="left",
                valign="middle",
            )
            lbl_name.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
            r1.add_widget(lbl_name)

            ds_tag = str(r.get("ten_danh_sach") or DEFAULT_LIST_NAME)
            if ds_tag != DEFAULT_LIST_NAME:
                b_ds = FlatBtn(text=ds_tag[:14], bg_color=C_SOFT_BLUE, fg_color=C_BLUE, font_size="10sp", size_hint_x=None, width=dp(84))
                r1.add_widget(b_ds)

            dist_m = r.get("_dist_m")
            if dist_m is not None:
                dist_txt = f"Cách {int(round(dist_m))} m" if dist_m < 1000 else f"Cách {dist_m/1000:.1f} km"
                badge = FlatBtn(text=dist_txt, bg_color=C_SOFT_AMBER, fg_color=C_AMBER, font_size="11sp", size_hint_x=None, width=dp(78))
                r1.add_widget(badge)

            btn_edit = FlatBtn(text="✎", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="12sp", size_hint_x=None, width=dp(32))
            btn_edit.bind(on_press=lambda *_, rec=r: self.open_form_popup(rec))
            r1.add_widget(btn_edit)
            card.add_widget(r1)

            # Hàng 2: SĐT • SN • Giới tính
            l2 = VnLabel(
                text=f"📞 SĐT: {r.get('sdt') or 'Chưa có'} • SN: {r.get('ngay_sinh') or '---'} • {r.get('gioi_tinh') or 'Nam'}",
                color=C_TEXT,
                font_size="11sp",
                size_hint_y=None,
                height=dp(18),
                halign="left",
                valign="middle",
            )
            l2.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
            card.add_widget(l2)

            # Hàng 3: Địa chỉ + Chủ hộ
            l3 = VnLabel(
                text=f"🏠 ĐC: {r.get('dia_chi') or '---'} | Chủ hộ: {r.get('ten_chu_ho') or '---'} ({r.get('quan_he_chu_ho') or ''})",
                color=C_MUTED,
                font_size="11sp",
                size_hint_y=None,
                height=dp(18),
                halign="left",
                valign="middle",
            )
            l3.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
            card.add_widget(l3)

            # Hàng 4: Tọa độ + Nghề nghiệp + Dân tộc
            l4 = VnLabel(
                text=f"🌐 Tọa độ: {r.get('vi_do')}, {r.get('kinh_do')} | Nghề: {r.get('nghe_nghiep') or '---'} • DT: {r.get('dan_toc') or 'Kinh'}",
                color=C_MUTED,
                font_size="11sp",
                size_hint_y=None,
                height=dp(18),
                halign="left",
                valign="middle",
            )
            l4.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
            card.add_widget(l4)

            # Hàng 5: Chỉ đường | Lấy vị trí | Gọi | Copy
            act = BoxLayout(size_hint_y=None, height=dp(30), spacing=dp(5))
            b_dir = FlatBtn(text="➤ Chỉ đường", bg_color=C_BLUE, font_size="11sp")
            b_dir.bind(on_press=lambda *_, rec=r: self.open_directions(rec))

            b_loc = FlatBtn(text="📍 Lấy vị trí", bg_color=C_SOFT_AMBER, fg_color=C_AMBER, font_size="11sp")
            b_loc.bind(on_press=lambda *_, rec=r: self.open_location_popup(rec))

            b_call = FlatBtn(text="📞 Gọi", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=0.72)
            b_call.bind(on_press=lambda *_, rec=r: self.call_phone(rec))

            b_copy = FlatBtn(text="Copy", bg_color=C_SOFT_BLUE, fg_color=C_NAVY, font_size="11sp", size_hint_x=0.72)
            b_copy.bind(on_press=lambda *_, rec=r: self.copy_record(rec))

            act.add_widget(b_dir)
            act.add_widget(b_loc)
            act.add_widget(b_call)
            act.add_widget(b_copy)
            card.add_widget(act)

            self.cards_box.add_widget(card)

    def open_directions(self, rec):
        lat = str(rec.get("vi_do", "")).strip()
        lon = str(rec.get("kinh_do", "")).strip()
        if lat not in ("", "0", "0.0") and lon not in ("", "0", "0.0"):
            webbrowser.open(f"https://www.google.com/maps/dir/?api=1&destination={lat},{lon}")
        else:
            addr = requests.utils.quote(str(rec.get("dia_chi") or "Ấp 6, xã Tà Lài, tỉnh Đồng Nai"))
            webbrowser.open(f"https://www.google.com/maps/dir/?api=1&destination={addr}")

    def call_phone(self, rec):
        sdt = "".join(ch for ch in str(rec.get("sdt", "")) if ch.isdigit() or ch == "+")
        if not sdt:
            self.lbl_sync_msg.text = "Chưa có SĐT"
            return
        webbrowser.open(f"tel:{sdt}")

    def copy_record(self, rec):
        txt = (
            f"Họ tên: {rec.get('ho_ten', '')} | SN: {rec.get('ngay_sinh', '')} | "
            f"SĐT: {rec.get('sdt', '')} | ĐC: {rec.get('dia_chi', '')} | "
            f"Chủ hộ: {rec.get('ten_chu_ho', '')} ({rec.get('quan_he_chu_ho', '')}) | "
            f"Danh sách: {rec.get('ten_danh_sach', DEFAULT_LIST_NAME)}"
        )
        Clipboard.copy(txt)
        self.lbl_sync_msg.text = f"Đã copy: {rec.get('ho_ten', '')}"

    def open_location_popup(self, rec):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(8))
        box.add_widget(VnLabel(text=f"Cập nhật tọa độ cho: {rec.get('ho_ten', '')}", color=C_WHITE, bold=True, size_hint_y=None, height=dp(24)))
        inp_lat = VnInput(text=str(rec.get("vi_do", "0.0")), hint_text="Vĩ độ (VD: 11.385123)", size_hint_y=None, height=dp(38))
        inp_lon = VnInput(text=str(rec.get("kinh_do", "0.0")), hint_text="Kinh độ (VD: 107.415456)", size_hint_y=None, height=dp(38))
        box.add_widget(inp_lat)
        box.add_widget(inp_lon)

        pop = Popup(title="Cập nhật vị trí", title_font=VN_FONT, content=box, size_hint=(0.9, 0.48))

        def _save_loc(*_):
            updated = dict(rec)
            updated["vi_do"] = clean_coord(inp_lat.text.strip(), is_lat=True)
            updated["kinh_do"] = clean_coord(inp_lon.text.strip(), is_lat=False)
            self.db.upsert(updated, dirty=1)
            self.current_ref_lat = updated["vi_do"]
            self.current_ref_lon = updated["kinh_do"]
            self.db.set_cfg("ref_lat", self.current_ref_lat)
            self.db.set_cfg("ref_lon", self.current_ref_lon)
            pop.dismiss()
            self.apply_filters()

        btn_ok = FlatBtn(text="Lưu tọa độ & làm mốc quét gần", bg_color=C_GREEN, size_hint_y=None, height=dp(40))
        btn_ok.bind(on_press=_save_loc)
        box.add_widget(btn_ok)
        pop.open()

    def open_form_popup(self, rec):
        fields = [
            ("ten_danh_sach", "Tên danh sách"),
            ("ho_ten", "Họ và tên *"),
            ("sdt", "Số điện thoại"),
            ("ngay_sinh", "Ngày sinh (YYYY-MM-DD)"),
            ("gioi_tinh", "Giới tính (Nam/Nữ)"),
            ("quan_he_chu_ho", "Quan hệ chủ hộ"),
            ("ten_chu_ho", "Tên chủ hộ"),
            ("dia_chi", "Địa chỉ"),
            ("nghe_nghiep", "Nghề nghiệp"),
            ("chuc_vu", "Chức vụ"),
            ("dan_toc", "Dân tộc"),
            ("vi_do", "Vĩ độ"),
            ("kinh_do", "Kinh độ"),
            ("ghi_chu", "Ghi chú"),
        ]
        defaults = {
            "ten_danh_sach": DEFAULT_LIST_NAME,
            "gioi_tinh": "Nam",
            "quan_he_chu_ho": "CON",
            "dia_chi": "Ấp 6, xã Tà Lài, tỉnh Đồng Nai",
            "dan_toc": "Kinh",
            "vi_do": "0.0",
            "kinh_do": "0.0",
        }

        layout = BoxLayout(orientation="vertical", padding=dp(8), spacing=dp(6))
        sc = ScrollView()
        grid = GridLayout(cols=2, size_hint_y=None, spacing=dp(5))
        grid.bind(minimum_height=grid.setter("height"))

        inputs = {}
        for k, label_txt in fields:
            lb = VnLabel(text=label_txt, color=C_WHITE, font_size="12sp", size_hint_x=0.42, size_hint_y=None, height=dp(34), halign="left", valign="middle")
            lb.bind(size=lambda w, *_: setattr(w, "text_size", w.size))
            val = str(rec.get(k, "")) if rec else defaults.get(k, "")
            inp = VnInput(text=val, size_hint_y=None, height=dp(34))
            inputs[k] = inp
            grid.add_widget(lb)
            grid.add_widget(inp)

        sc.add_widget(grid)
        layout.add_widget(sc)

        pop = Popup(
            title="Sửa hồ sơ" if rec else "Nhập hồ sơ mới",
            title_font=VN_FONT,
            content=layout,
            size_hint=(0.94, 0.88),
        )

        def _save(*_):
            d = dict(rec) if rec else {}
            for k, w in inputs.items():
                d[k] = w.text.strip()
            if not d.get("ho_ten"):
                return
            self.db.upsert(d, dirty=1)
            self.refresh_list_spinner()
            pop.dismiss()
            self.lbl_sync_msg.text = f"Đã lưu: {d['ho_ten']}"
            self.apply_filters()

        btn_save = FlatBtn(text="💾 Lưu hồ sơ", bg_color=C_GREEN, size_hint_y=None, height=dp(42))
        btn_save.bind(on_press=_save)
        layout.add_widget(btn_save)
        pop.open()

    def show_stats_popup(self):
        rows = self.db.all_records()
        nam = sum(1 for r in rows if str(r.get("gioi_tinh", "")).strip().lower() == "nam")
        nu = sum(1 for r in rows if str(r.get("gioi_tinh", "")).strip().lower() == "nữ")
        age_18_25 = sum(1 for r in rows if (calc_age(r.get("ngay_sinh")) or -1) in range(18, 26))
        lists = self.db.get_list_names()

        msg = (
            f"Tổng nhân khẩu trên máy: {len(rows)}\n"
            f"Nam: {nam} | Nữ: {nu}\n"
            f"Thanh niên 18–25 tuổi: {age_18_25}\n"
            f"Số danh sách hiện có: {len(lists)} ({', '.join(lists[:3])})"
        )
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        box.add_widget(VnLabel(text=msg, color=C_WHITE, font_size="13sp"))
        pop = Popup(title="Thống kê dân số Ấp 6", title_font=VN_FONT, content=box, size_hint=(0.88, 0.48))
        btn = FlatBtn(text="Đóng", bg_color=C_BLUE, size_hint_y=None, height=dp(38))
        btn.bind(on_press=pop.dismiss)
        box.add_widget(btn)
        pop.open()

    def export_filtered_excel(self):
        rows = self.filtered_cache if self.filtered_cache else self.db.all_records()
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        sel_list = self.spn_list_name.text if hasattr(self, "spn_list_name") else "Danh_Sach"
        safe_prefix = "".join(ch if ch.isalnum() else "_" for ch in sel_list).strip("_") or "Danh_Sach_Ap6"
        out_dir = os.path.expanduser("~/Downloads") if os.path.exists(os.path.expanduser("~/Downloads")) else self.user_data_dir

        export_headers = EXCEL_HEADERS + ["Tên danh sách"]
        export_keys = EXCEL_KEYS + ["ten_danh_sach"]

        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment

            out_path = os.path.join(out_dir, f"{safe_prefix}_{ts}.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Danh_Sach_Loc"
            ws.append(export_headers)

            hdr_fill = PatternFill(start_color="1B3A5E", end_color="1B3A5E", fill_type="solid")
            hdr_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            for idx in range(1, len(export_headers) + 1):
                c = ws.cell(row=1, column=idx)
                c.fill = hdr_fill
                c.font = hdr_font
                c.alignment = Alignment(horizontal="center", vertical="center")

            for r in rows:
                ws.append([str(r.get(k, "")) for k in export_keys])
            wb.save(out_path)
        except Exception:
            out_path = os.path.join(out_dir, f"{safe_prefix}_{ts}.csv")
            with open(out_path, "w", encoding="utf-8-sig") as f:
                f.write(",".join(f'"{h}"' for h in export_headers) + "\n")
                for r in rows:
                    vals = [str(r.get(k, "")).replace('"', '""') for k in export_keys]
                    f.write(",".join(f'"{v}"' for v in vals) + "\n")

        self.lbl_sync_msg.text = f"Đã xuất {len(rows)} dòng"
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        box.add_widget(VnLabel(text=f"Đã xuất {len(rows)} hồ sơ ra tệp:\n{out_path}", color=C_WHITE, font_size="12sp"))
        pop = Popup(title="Xuất Excel thành công", title_font=VN_FONT, content=box, size_hint=(0.92, 0.46))
        btn = FlatBtn(text="OK", bg_color=C_GREEN, size_hint_y=None, height=dp(38))
        btn.bind(on_press=pop.dismiss)
        box.add_widget(btn)
        pop.open()

    def open_sync_config_popup(self):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(6))
        box.add_widget(VnLabel(text="Đường dẫn Web App Apps Script (/exec):", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_url = VnInput(text=self.db.get_cfg("url", DEFAULT_WEBAPP_URL).strip(), size_hint_y=None, height=dp(34))
        box.add_widget(inp_url)

        box.add_widget(VnLabel(text="Gmail cán bộ đồng bộ:", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_email = VnInput(text=self.logged_in_email or self.db.get_cfg("email", ADMIN_EMAIL).strip(), size_hint_y=None, height=dp(34))
        box.add_widget(inp_email)

        box.add_widget(VnLabel(text="Mã truy cập (access_code):", color=C_WHITE, font_size="12sp", size_hint_y=None, height=dp(20), halign="left"))
        box.children[0].bind(size=lambda w, *_: setattr(w, "text_size", w.size))
        inp_code = VnInput(text=self.db.get_cfg("access_code", DEFAULT_ACCESS_CODE).strip(), hint_text="Mặc định: 202688", size_hint_y=None, height=dp(34))
        box.add_widget(inp_code)

        pop = Popup(title="Cấu hình đồng bộ Google Sheets", title_font=VN_FONT, content=box, size_hint=(0.92, 0.68))

        def _save_cfg(*_):
            u = inp_url.text.strip()
            em = inp_email.text.strip().lower()
            ac = inp_code.text.strip()
            if u:
                self.db.set_cfg("url", u)
            if em:
                self.db.set_cfg("email", em)
                self.logged_in_email = em
            self.db.set_cfg("access_code", ac)
            pop.dismiss()
            self.sync_data()

        btn_save = FlatBtn(text="💾 Lưu & Đồng bộ ngay", bg_color=C_GREEN, size_hint_y=None, height=dp(40))
        btn_save.bind(on_press=_save_cfg)
        box.add_widget(btn_save)
        pop.open()

    # --- 3. ĐỒNG BỘ GOOGLE SHEETS / WEB APP ---
    def sync_data(self):
        url = self.db.get_cfg("url", DEFAULT_WEBAPP_URL).strip()
        email = (self.logged_in_email or self.db.get_cfg("email", ADMIN_EMAIL)).strip().lower()
        access_code = self.db.get_cfg("access_code", DEFAULT_ACCESS_CODE).strip()
        self.lbl_sync_msg.text = "Đang đồng bộ..."

        def _parse_json_response(resp_obj):
            txt = (resp_obj.text or "").strip()
            if not txt:
                return None, "Rỗng"
            try:
                return resp_obj.json(), None
            except Exception:
                pass
            start_obj = txt.find("{")
            start_arr = txt.find("[")
            starts = [i for i in (start_obj, start_arr) if i != -1]
            if starts:
                s = min(starts)
                candidate = txt[s:]
                for end_ch in ("}", "]"):
                    pos = candidate.rfind(end_ch)
                    if pos != -1:
                        try:
                            return json.loads(candidate[:pos + 1]), None
                        except Exception:
                            pass
            low = txt.lower()
            if "<!doctype html" in low or "<html" in low or "accounts.google.com" in low or "servicelogin" in low:
                return None, "Web App chưa mở quyền Anyone"
            return None, txt.replace("\n", " ")[:65]

        def _worker():
            try:
                dirty_rows = self.db.get_dirty()
                payload = {
                    "email": email,
                    "access_code": access_code,
                    "accessCode": access_code,
                    "pin": access_code,
                    "token": access_code,
                    "rows": dirty_rows,
                    "limit": 5000,
                }
                get_params = {
                    "email": email,
                    "access_code": access_code,
                    "accessCode": access_code,
                    "limit": 5000,
                }

                resp = requests.post(url, json=payload, timeout=25, allow_redirects=True)
                data, err_post = _parse_json_response(resp)

                if data is None:
                    r_get = requests.get(url, params=get_params, timeout=25, allow_redirects=True)
                    data, err_get = _parse_json_response(r_get)
                    if data is None:
                        raise RuntimeError(err_get or err_post or "Web App không trả JSON")

                rows = []
                if isinstance(data, list):
                    rows = data
                elif isinstance(data, dict):
                    if data.get("ok") is False:
                        raise RuntimeError(data.get("error", "Web App từ chối truy cập"))
                    rows = data.get("rows") or data.get("data") or []

                self.db.mark_synced()
                for item in rows:
                    if isinstance(item, dict):
                        mapped = {
                            "ho_ten": item.get("ho_ten") or item.get("Họ tên") or item.get("hoTen") or "",
                            "sdt": item.get("sdt") or item.get("Số điện thoại") or "",
                            "ngay_sinh": item.get("ngay_sinh") or item.get("Ngày sinh YYYY-MM-DD") or item.get("ngaySinh") or "",
                            "quan_he_chu_ho": item.get("quan_he_chu_ho") or item.get("Quan hệ chủ hộ") or "",
                            "ten_chu_ho": item.get("ten_chu_ho") or item.get("Tên chủ hộ") or "",
                            "ten_cha": item.get("ten_cha") or item.get("Tên cha") or "",
                            "ten_me": item.get("ten_me") or item.get("Tên mẹ") or "",
                            "dan_toc": item.get("dan_toc") or item.get("Dân tộc") or "Kinh",
                            "dia_chi": item.get("dia_chi") or item.get("Địa chỉ") or "",
                            "gioi_tinh": item.get("gioi_tinh") or item.get("Giới tính") or "Nam",
                            "chuc_vu": item.get("chuc_vu") or item.get("Chức vụ") or "",
                            "nghe_nghiep": item.get("nghe_nghiep") or item.get("Nghề nghiệp") or "",
                            "que_quan": item.get("que_quan") or item.get("Quê quán") or "",
                            "ton_giao": item.get("ton_giao") or item.get("Tôn giáo") or "Không",
                            "ghi_chu": item.get("ghi_chu") or item.get("Ghi chú") or "",
                            "vi_do": item.get("vi_do") or item.get("Vĩ độ") or "0.0",
                            "kinh_do": item.get("kinh_do") or item.get("Kinh độ") or "0.0",
                            "chia_se": item.get("chia_se") or item.get("Chia sẻ") or "1",
                            "tam_tru": item.get("tam_tru") or item.get("Tạm trú") or "0",
                            "ten_danh_sach": item.get("ten_danh_sach") or item.get("Tên danh sách") or DEFAULT_LIST_NAME,
                        }
                        self.db.upsert(mapped, dirty=0)

                now_s = datetime.now().strftime("%H:%M:%S")
                Clock.schedule_once(lambda *_: self._done_sync(f"OK ({now_s}) - {len(rows)} bản ghi"))
            except Exception as ex:
                msg = str(ex)
                if len(msg) > 90:
                    msg = msg[:90] + "..."
                Clock.schedule_once(lambda *_, m=msg: self._on_sync_error(m))

        threading.Thread(target=_worker, daemon=True).start()

    def _done_sync(self, msg):
        self.lbl_sync_msg.text = msg
        self.refresh_list_spinner()
        self.apply_filters()

    def _on_sync_error(self, msg):
        self.lbl_sync_msg.text = f"Lỗi: {msg}"


if __name__ == "__main__":
    Ap6ThanhNienApp().run()

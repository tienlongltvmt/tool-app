#!/usr/bin/env python3
"""
Đọc QR code ngân hàng Việt Nam từ folder ảnh.
- OCR lấy Tên chủ TK và Số TK trực tiếp từ ảnh
- Decode QR lấy mã Ngân hàng
- Xuất Excel với ảnh nhúng trực tiếp

Yêu cầu:
    brew install tesseract
    pip install opencv-python openpyxl Pillow pytesseract
"""

import sys, re, io, argparse
from pathlib import Path
from datetime import datetime

try:
    import cv2
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.drawing.image import Image as XLImage
    from PIL import Image as PILImage
    import pytesseract
except ImportError as e:
    print(f"Thiếu thư viện: {e}")
    print("Cài: pip install opencv-python openpyxl Pillow pytesseract")
    sys.exit(1)

pytesseract.pytesseract.tesseract_cmd = "/opt/homebrew/bin/tesseract"

# ---------- Bảng BIN ngân hàng ----------
BANK_BIN = {
    "970400": "Saigonbank",       "970403": "Sacombank",
    "970405": "Agribank",         "970406": "DongA Bank",
    "970407": "Techcombank",      "970408": "VietA Bank",
    "970409": "NCB",              "970410": "Standard Chartered VN",
    "970412": "PVcomBank",        "970414": "OceanBank",
    "970415": "VietinBank",       "970416": "ACB",
    "970418": "BIDV",             "970419": "NCB",
    "970421": "VRB",              "970422": "MBBank",
    "970423": "TPBank",           "970425": "VPBank",
    "970426": "MSB",              "970427": "VAB",
    "970428": "Nam A Bank",       "970429": "SCB",
    "970430": "KienLongBank",     "970431": "Eximbank",
    "970432": "VietBank",         "970433": "VBSP",
    "970436": "Vietcombank",      "970437": "HDBank",
    "970438": "Baoviet Bank",     "970439": "Saigon Bank",
    "970440": "SeABank",          "970441": "VIB",
    "970442": "Hong Leong VN",    "970443": "SHB",
    "970444": "CBBank",           "970445": "Viet Capital Bank",
    "970446": "Cake Bank",        "970448": "OCB",
    "970449": "LienVietPostBank", "970452": "KienLong Bank",
    "970454": "Viet Credit",      "970457": "Woori Bank VN",
    "970463": "Co-op Bank",       "970464": "UOB Vietnam",
    "970466": "Vikki",            "970472": "TIMO",
}

BANK_KEYWORDS = {
    "bidv": "BIDV", "agribank": "Agribank", "vietcombank": "Vietcombank",
    "vietinbank": "VietinBank", "techcombank": "Techcombank", "mbbank": "MBBank",
    "tpbank": "TPBank", "vpbank": "VPBank", "acb": "ACB", "sacombank": "Sacombank",
    "hdbank": "HDBank", "shb": "SHB", "vib": "VIB", "ocb": "OCB",
    "msb": "MSB", "seabank": "SeABank", "eximbank": "Eximbank",
    "lienviet": "LienVietPostBank", "pvcombank": "PVcomBank",
}

IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tiff", ".webp"}

_NOISE = {
    "QR", "VIETQR", "NAPAS", "NAPAS247", "VIETQR247", "STRANGER",
    "BIDV", "AGRIBANK", "TECHCOMBANK", "VIETCOMBANK", "VIETINBANK",
    "MBBANK", "TPBANK", "VPBANK", "ACB", "SCB", "SHB", "VIB",
    "OCB", "MSB", "HDBANK", "SACOMBANK", "EXIMBANK", "NCB",
    "SEABANK", "VRB", "PVCOMBANK", "BAOVIET", "COOPBANK",
    "LIENVIET", "KIENLONGBANK", "VIETBANK", "NAMABANK",
    "PGDHAI", "HAU", "PGD", "HD",
    # OCR artifacts thường gặp trên ảnh card ngân hàng
    "AT", "BY", "OR", "TO", "IN", "OF", "ON", "NO",
    "MESSAGE", "TRANSFER", "PAYMENT", "AMOUNT", "ZALO",
    "PAY", "APP", "SCAN", "CODE", "BANK", "CARD",
}

THUMB_W, THUMB_H = 110, 110
ROW_HEIGHT       = 85
COL_WIDTHS       = [15, 28, 26, 22, 22]   # Ảnh | Tên Zalo | Tên chủ TK | Số TK | Ngân hàng


# ─── Parse QR EMVCo TLV ───────────────────────────────────────────────────────

def _tlv(data: str) -> dict:
    out, i = {}, 0
    while i + 4 <= len(data):
        tag = data[i:i+2]
        try: ln = int(data[i+2:i+4])
        except ValueError: break
        out[tag] = data[i+4:i+4+ln]
        i += 4 + ln
    return out


def parse_bank_from_qr(raw: str) -> str:
    outer = _tlv(raw)
    for ft in ("38", "26", "27", "28", "29", "30"):
        if ft not in outer: continue
        acct = _tlv(_tlv(outer[ft]).get("01", ""))
        bin_code = acct.get("00", "")
        return BANK_BIN.get(bin_code, f"BIN {bin_code}" if bin_code else "")
    return ""


def parse_account_from_qr(raw: str) -> str:
    outer = _tlv(raw)
    for ft in ("38", "26", "27", "28", "29", "30"):
        if ft not in outer: continue
        acct = _tlv(_tlv(outer[ft]).get("01", ""))
        return acct.get("01", "")
    return ""


# ─── Decode QR code (trả về cả vị trí QR trong ảnh gốc) ──────────────────────

def decode_qr(image_path: Path) -> tuple[str | None, tuple | None]:
    """Trả về (data, bbox) với bbox = (x1,y1,x2,y2) toạ độ gốc, hoặc (None, None)."""
    img = cv2.imread(str(image_path))
    if img is None:
        return None, None
    det = cv2.QRCodeDetector()
    orig_h, orig_w = img.shape[:2]

    scales_fns = [
        (1, lambda x: x),
        (2, lambda x: cv2.resize(x, (x.shape[1]*2, x.shape[0]*2), interpolation=cv2.INTER_CUBIC)),
        (3, lambda x: cv2.resize(x, (x.shape[1]*3, x.shape[0]*3), interpolation=cv2.INTER_CUBIC)),
        (1, lambda x: cv2.cvtColor(x, cv2.COLOR_BGR2GRAY)),
        (1, lambda x: cv2.threshold(cv2.cvtColor(x, cv2.COLOR_BGR2GRAY),
                                    0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]),
    ]
    for scale, fn in scales_fns:
        try:
            processed = fn(img)
            data, pts, _ = det.detectAndDecode(processed)
            if data and pts is not None:
                pts = pts.reshape(-1, 2) / scale
                x1 = max(0, int(pts[:, 0].min()))
                y1 = max(0, int(pts[:, 1].min()))
                x2 = min(orig_w, int(pts[:, 0].max()))
                y2 = min(orig_h, int(pts[:, 1].max()))
                return data, (x1, y1, x2, y2)
        except Exception:
            pass
    return None, None


# ─── OCR card: tên chủ TK, số TK, ngân hàng ─────────────────────────────────

# Ký tự hoa tiếng Việt (Ễ, Ă, Ị, Đ, ...) để match ALL-CAPS có dấu như NGUYỄN VĂN ĐỊNH
_VN_UC = 'áàảãạăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵđ'.upper()
_NAME_CAPS_RE = re.compile(
    r'\b([A-Z' + _VN_UC + r']{2,}(?:\s+[A-Z' + _VN_UC + r']{2,}){1,4})\b'
)
_VOWELS = frozenset("AEIOUY")   # Y là nguyên âm trong tiếng Việt (LY, MY, THUY...)
_VOWELS_LC = frozenset(
    "aeiouyáàảãạăắằẳẵặâấầẩẫậéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵ"
)

# Âm tiết tiếng Việt phổ biến trong tên người (dài → ngắn để greedy match)
_VN_SYLS = sorted([
    "NGUYEN","TRUONG","HOANG","PHUONG","THANH","TRINH","TRANG","HUONG",
    "QUANG","TUYEN","TUYET","PHUNG","DANG","DINH","DONG","DUONG","GIANG",
    "HUYNH","KHANH","KIEU","LINH","LOAN","LUONG","NHUNG","THIEN","THUY",
    "TRANG","TRUNG","TUAN","UYEN","VINH","VUONG","XUAN","BACH","BICH",
    "CHAU","DIEU","DOAN","DUNG","HANH","HANG","HIEP","HIEN","HINH","HOA",
    "HOAI","HONG","HUNG","HIEU","KHOA","KIEN","LIEN","LONG","LUYEN","MANH",
    "MINH","NGOC","PHONG","PHUC","SANG","SUONG","TOAN","TRAM","TUAN",
    "VIET","OANH","TIEN","LUAN","NGAN","NHAT","TIEN","BIEN","BACH",
    "QUYNH","THAO","XUAN","SON","ANH","DAO","VAN","THI","VAN","THU",
    "LE","VU","VO","DO","HA","LY","NGO","HO","LA","LU",
    "TRIEN","XOAN","XUYEN","HUYEN","PHUOC","PHUC","HUNG","SANG","TUNG",
    "TAM","TRI","TAI","NAM","LOC","DUC","DAT","HAI","BONG","DAM",
], key=len, reverse=True)

def _split_vn_name(word: str) -> str:
    """Tách từ ghép ALL-CAPS như 'VOTHITRIEN' → 'VO THI TRIEN'."""
    if len(word) < 6 or not word.isalpha():
        return word
    parts, i = [], 0
    while i < len(word):
        matched = False
        for syl in _VN_SYLS:
            if word[i:].startswith(syl):
                parts.append(syl)
                i += len(syl)
                matched = True
                break
        if not matched:
            parts.append(word[i:i+2])
            i += 2
    return " ".join(parts) if len(parts) >= 2 else word
_ACCOUNT_RE   = re.compile(r'\b(QRGD[A-Z0-9]{5,}|\d{8,20})\b')

# Tên người Việt Title Case (fallback khi card không có ALL CAPS)
_VN_NAME_RE = re.compile(
    r'[A-ZÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴ]'
    r'[a-záàảãạăắằẳẵặâấầẩẫậđéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵ]+'
    r'(?:\s+'
    r'[A-ZÁÀẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÉÈẺẼẸÊẾỀỂỄỆÍÌỈĨỊÓÒỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÚÙỦŨỤƯỨỪỬỮỰÝỲỶỸỴ]'
    r'[a-záàảãạăắằẳẵặâấầẩẫậđéèẻẽẹêếềểễệíìỉĩịóòỏõọôốồổỗộơớờởỡợúùủũụưứừửữựýỳỷỹỵ]*'
    r'){1,4}'
)

_BANK_NAME_WORDS = {
    "vietcombank", "vietinbank", "techcombank", "agribank", "mbbank",
    "tpbank", "vpbank", "bidv", "acb", "sacombank", "hdbank", "shb",
    "vib", "ocb", "msb", "seabank", "eximbank", "lienvietpostbank",
    "pvcombank", "namabank", "coopbank", "ngân", "hàng", "bank",
    # Biến thể OCR của tên ngân hàng
    "agrbsnk", "agrbank", "agrib", "chinhanh", "nhanh",
}


def _normalize_name(name: str) -> str:
    """Chuyển tên về IN HOA không dấu."""
    import unicodedata
    nfd = unicodedata.normalize("NFD", name)
    ascii_name = "".join(c for c in nfd if unicodedata.category(c) != "Mn")
    # Xử lý thêm chữ đặc biệt tiếng Việt không tự tách được qua NFD
    replacements = {"đ": "d", "Đ": "D"}
    for src, dst in replacements.items():
        ascii_name = ascii_name.replace(src, dst)
    return ascii_name.upper()


def _ascii_upper(w: str) -> str:
    """Chuyển từ về ASCII in hoa (bỏ dấu) để so sánh với _NOISE."""
    import unicodedata
    nfd = unicodedata.normalize("NFD", w)
    s = "".join(c for c in nfd if unicodedata.category(c) != "Mn")
    return s.replace("đ", "D").replace("Đ", "D").upper()


def _strip_bank_from_name(name: str, bank: str) -> str:
    """Xoá từ khoá ngân hàng và từ nhiễu khỏi tên chủ TK."""
    if not name:
        return name
    remove = set(_NOISE)
    if bank:
        for word in re.split(r'\W+', bank.upper()):
            if word:
                remove.add(word)
    words = name.split()
    # So sánh sau khi bỏ dấu để bắt được "Cô"→"CO", "Thị"→"THI", v.v.
    cleaned = [w for w in words
               if _ascii_upper(w) not in remove and 2 <= len(w) <= 12 and not w.isdigit()]
    # Không trả về tên 1 từ đơn lẻ (thường là nhiễu còn sót)
    if len(cleaned) < 2:
        return ""
    return " ".join(cleaned)


def _valid_caps_name(s: str) -> bool:
    import unicodedata
    def _a(w: str) -> str:  # bỏ dấu → ASCII uppercase
        nfd = unicodedata.normalize("NFD", w)
        r = "".join(c for c in nfd if unicodedata.category(c) != "Mn")
        return r.replace("đ", "D").replace("Đ", "D").upper()
    words = s.split()
    if len(words) < 2: return False
    if all(_a(w) in _NOISE for w in words): return False
    if any(c.isdigit() for c in s): return False
    real = [w for w in words if 2 <= len(w) <= 12 and _a(w) not in _NOISE]
    if len(real) < 2: return False
    for w in real:
        wa = _a(w)
        vc = sum(1 for c in wa if c in _VOWELS)
        ratio = vc / len(wa)
        if ratio < 0.15:
            return False
        if len(wa) >= 5 and ratio > 0.74:
            return False
    return True


def _is_person_name(s: str) -> bool:
    words = s.split()
    lwords = [w.lower() for w in words]
    if len(words) < 2: return False
    if any(len(w) < 2 for w in lwords): return False
    if any(w in _BANK_NAME_WORDS for w in lwords): return False
    if any(c in "zjwZJW" for c in s): return False
    # Loại OCR artifact bằng tỉ lệ nguyên âm
    # - Quá ít: áp dụng mọi độ dài → bắt "Ng" (0%), "Bsnk" (0%)
    # - Quá nhiều: áp dụng từ 5+ ký tự → bắt "Eoereeis" (75%), tránh lọc "Hoai" (75%, 4 chars)
    for w in words:
        wl = w.lower()
        vc = sum(1 for c in wl if c in _VOWELS_LC)
        ratio = vc / len(wl)
        if ratio < 0.15:
            return False
        if len(wl) >= 5 and ratio > 0.74:
            return False
    return True


def _bank_from_text(text: str) -> str:
    low = text.lower()
    for kw, name in BANK_KEYWORDS.items():
        if kw in low:
            return name
    return ""


def _crop_near_qr(img: PILImage.Image, bbox: tuple) -> PILImage.Image:
    """
    Crop toàn chiều ngang + vùng dọc xung quanh QR.
    - Dùng full width để bắt tên ở góc trái (kiểu MBBank)
    - Lên 3× QR height để bắt tên xa phía trên QR
    - Bỏ qua 80px đầu (header Zalo)
    """
    w, h = img.size
    _, y1, _, y2 = bbox
    qr_h = max(y2 - y1, 1)
    top    = max(80, y1 - int(qr_h * 3.0))
    bottom = min(h, y2 + int(qr_h * 1.5))
    return img.crop((0, top, w, bottom))


def _ocr_region(region: PILImage.Image) -> str:
    """Scale và chạy Tesseract, trả về plain text."""
    rw, rh = region.size
    scale = max(1, min(4, 800 // max(rw, 1)))
    if scale > 1:
        region = region.resize((rw * scale, rh * scale), PILImage.LANCZOS)
    return pytesseract.image_to_string(region, lang="vie+eng", config="--psm 6 --oem 3")


def _parse_text(flat: str) -> tuple[str, str, str]:
    """Trả về (holder_name, account, bank_text) từ text OCR."""
    account = ""
    for m in _ACCOUNT_RE.finditer(flat):
        c = m.group(1)
        if c.startswith("QRGD") or 9 <= len(c) <= 20:
            account = c
            break

    best, best_len = "", 0
    for m in _NAME_CAPS_RE.finditer(flat):
        c = m.group(1)
        if _valid_caps_name(c) and len(c) > best_len:
            best, best_len = c, len(c)

    # Tách từ ghép ALL-CAPS như "VOTHITRIEN" → "VO THI TRIEN" (ưu tiên hơn title-case)
    if not best:
        for m in re.finditer(r'\b[A-Z]{7,16}\b', flat):
            candidate = _split_vn_name(m.group())
            if " " in candidate and _valid_caps_name(candidate):
                best = candidate
                break

    # Fallback cuối: tên Title Case tiếng Việt (Agribank Zalo Pay, một số ACB)
    if not best:
        for m in _VN_NAME_RE.finditer(flat):
            c = m.group().strip()
            if _is_person_name(c) and len(c) > best_len:
                best, best_len = c, len(c)

    return best, account, _bank_from_text(flat)


def ocr_card(image_path: Path, bbox: tuple | None = None) -> dict:
    """OCR vùng gần QR code. Thử thêm ảnh đảo ngược cho card tối chữ trắng."""
    result = {"holder_name": "", "account": "", "bank_text": ""}
    try:
        img = PILImage.open(image_path).convert("RGB")
        region = _crop_near_qr(img, bbox) if bbox else img
    except Exception:
        return result

    # Pass 1: ảnh gốc
    try:
        flat = " ".join(_ocr_region(region).split())
        name, acct, bank = _parse_text(flat)
        if name: result["holder_name"] = name
        if acct: result["account"]     = acct
        if bank: result["bank_text"]   = bank
    except Exception:
        pass

    # Pass 2: ảnh đảo màu — bắt chữ trắng trên nền tối (MBBank, Techcombank)
    if not result["holder_name"]:
        try:
            from PIL import ImageOps
            flat2 = " ".join(_ocr_region(ImageOps.invert(region)).split())
            name2, acct2, bank2 = _parse_text(flat2)
            if name2: result["holder_name"] = name2
            if not result["account"]   and acct2: result["account"]   = acct2
            if not result["bank_text"] and bank2: result["bank_text"] = bank2
        except Exception:
            pass

    return result


# ─── Thumbnail ────────────────────────────────────────────────────────────────

def make_thumbnail(image_path: Path) -> bytes | None:
    try:
        img = PILImage.open(image_path).convert("RGB")
        img.thumbnail((THUMB_W, THUMB_H), PILImage.LANCZOS)
        sq = PILImage.new("RGB", (THUMB_W, THUMB_H), (255, 255, 255))
        sq.paste(img, ((THUMB_W - img.width) // 2, (THUMB_H - img.height) // 2))
        buf = io.BytesIO()
        sq.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        return None


# ─── Xử lý folder ────────────────────────────────────────────────────────────

def process_folder(folder: Path) -> list[dict]:
    files = sorted(f for f in folder.rglob("*") if f.suffix.lower() in IMAGE_EXTENSIONS)
    if not files:
        print("Không tìm thấy ảnh nào.")
        return []

    print(f"Tìm thấy {len(files)} ảnh — đang xử lý...\n")
    records = []

    for img_path in files:
        print(f"  {img_path.name[:50]:50}", end="", flush=True)

        # 1. Decode QR → data chính xác + vị trí QR trong ảnh
        raw, bbox = decode_qr(img_path)
        bank = parse_bank_from_qr(raw) if raw else ""
        acct = parse_account_from_qr(raw) if raw else ""

        # 2. OCR vùng gần QR để lấy tên (và bank/acct fallback nếu QR không decode được)
        card = ocr_card(img_path, bbox)
        if not bank:
            bank = card["bank_text"]
        if not acct:
            acct = card["account"]
        holder = _normalize_name(_strip_bank_from_name(card["holder_name"], bank))

        ok     = bool(bank or acct or holder)
        status = "OK" if ok else "Không đọc được"

        zalo_name = img_path.stem
        print(f"-> {holder or '-':20} | {acct or '-':22} | {bank or '-'}")
        records.append({
            "path":        img_path,
            "zalo_name":   zalo_name,
            "holder_name": holder,
            "account":     acct,
            "bank":        bank,
            "status":      status,
        })

    return records


# ─── Xuất Excel ──────────────────────────────────────────────────────────────

def write_excel(records: list[dict], output_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách tài khoản"

    H_FILL  = PatternFill("solid", fgColor="1F497D")
    H_FONT  = Font(bold=True, color="FFFFFF", size=11, name="Arial")
    OK_FILL = PatternFill("solid", fgColor="EBF5FB")
    ER_FILL = PatternFill("solid", fgColor="FFF3E0")
    CTR     = Alignment(horizontal="center", vertical="center")
    MID     = Alignment(horizontal="left",   vertical="center")
    BORDER  = Border(
        left=Side(style="thin", color="BDC3C7"), right=Side(style="thin", color="BDC3C7"),
        top=Side(style="thin", color="BDC3C7"),  bottom=Side(style="thin", color="BDC3C7"),
    )

    HEADERS = ["Ảnh QR", "Tên Zalo", "Tên chủ TK", "Số TK", "Ngân hàng"]

    for col, (h, w) in enumerate(zip(HEADERS, COL_WIDTHS), 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font, cell.fill, cell.alignment, cell.border = H_FONT, H_FILL, CTR, BORDER
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 24

    for row_idx, rec in enumerate(records, 2):
        fill = OK_FILL if rec["status"] == "OK" else ER_FILL
        for col, val in enumerate(
            [rec["zalo_name"], rec["holder_name"], rec["account"], rec["bank"]], 2
        ):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.fill, cell.alignment, cell.border = fill, MID, BORDER
            cell.font = Font(name="Arial", size=10)

        ws.cell(row=row_idx, column=1, value="").fill = fill
        ws.cell(row=row_idx, column=1).border         = BORDER
        thumb = make_thumbnail(rec["path"])
        if thumb:
            xl = XLImage(io.BytesIO(thumb))
            xl.width, xl.height = THUMB_W, THUMB_H
            ws.add_image(xl, f"A{row_idx}")
        ws.row_dimensions[row_idx].height = ROW_HEIGHT

    ws.freeze_panes = "B2"

    # Tóm tắt
    ws2 = wb.create_sheet("Tóm tắt")
    total = len(records)
    ok    = sum(1 for r in records if r["status"] == "OK")
    named = sum(1 for r in records if r["holder_name"])
    for r, (lbl, val) in enumerate([
        ("Thời gian xuất",   datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Tổng số ảnh",      total),
        ("Đọc thành công",   ok),
        ("Có tên chủ TK",    named),
        ("Lỗi",              total - ok),
    ], 1):
        ws2.cell(row=r, column=1, value=lbl).font = Font(bold=True, name="Arial")
        ws2.cell(row=r, column=2, value=val).font  = Font(name="Arial")
    ws2.column_dimensions["A"].width = 26
    ws2.column_dimensions["B"].width = 26

    wb.save(output_path)
    print(f"\n{'='*60}")
    print(f"  Đã lưu: {output_path}")
    print(f"  Tổng {total} ảnh | OK: {ok} | Có tên chủ TK: {named}")
    print(f"{'='*60}")


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="QR ngân hàng → Excel (OCR tên + số TK + ảnh nhúng)"
    )
    parser.add_argument("folder", nargs="?", default=".", help="Folder chứa ảnh")
    parser.add_argument("-o", "--output", help="File Excel đầu ra")
    args = parser.parse_args()

    folder = Path(args.folder).resolve()
    if not folder.is_dir():
        print(f"Lỗi: '{folder}' không phải folder hợp lệ.")
        sys.exit(1)

    output  = Path(args.output).resolve() if args.output else folder / "qr_result.xlsx"
    records = process_folder(folder)
    if records:
        write_excel(records, output)


if __name__ == "__main__":
    main()

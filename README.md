# QR Ngân hàng → Excel

Đọc ảnh mã QR ngân hàng Việt Nam từ một folder, trích xuất thông tin tài khoản và xuất ra file Excel có nhúng ảnh.

---

## Tính năng

- **Decode QR** — đọc mã VietQR/NAPAS 247, lấy chính xác số tài khoản và tên ngân hàng từ dữ liệu QR (không phụ thuộc OCR)
- **OCR thông minh** — nhận diện tên chủ tài khoản từ ảnh thẻ/card, hỗ trợ:
  - Chữ hoa ASCII (`NGUYEN VAN AN`)
  - Chữ hoa tiếng Việt có dấu (`NGUYỄN VĂN ĐỊNH`, `PHAN THỊ THIEN TRANG`)
  - Tên liền không cách (`VOTHITRIEN` → `VO THI TRIEN`)
  - Card tối chữ trắng (MBBank, Techcombank) qua ảnh đảo màu
- **Hỗ trợ nhiều loại card**: VietQR chuẩn, MoMo, ZaloPay, Agribank, MBBank, Vietcombank, TPBank, ...
- **Tên Zalo** — lấy từ tên file ảnh (bỏ đuôi)
- **Tên chủ TK** — in hoa, không dấu, loại từ nhiễu (tên ngân hàng, ký tự rác OCR)
- **Excel đẹp** — ảnh QR nhúng trực tiếp, màu nền xen kẽ, tiêu đề cột, sheet tóm tắt

---

## Cột xuất ra

| Cột | Nội dung |
|-----|----------|
| Ảnh QR | Ảnh thu nhỏ nhúng trực tiếp trong Excel |
| Tên Zalo | Tên lấy từ tên file (bỏ đuôi `.jpg/.png`) |
| Tên chủ TK | Tên chủ tài khoản — IN HOA KHÔNG DẤU |
| Số TK | Số tài khoản ngân hàng |
| Ngân hàng | Tên ngân hàng (BIDV, MBBank, Vietcombank, ...) |

---

## Yêu cầu

### Python
```
Python 3.10+
```

### Thư viện Python
```bash
pip install opencv-python openpyxl Pillow pytesseract
```

### Tesseract OCR
```bash
# macOS
brew install tesseract tesseract-lang

# Ubuntu / Debian
sudo apt install tesseract-ocr tesseract-ocr-vie

# Windows
# Tải installer tại: https://github.com/UB-Mannheim/tesseract/wiki
# Sau đó cập nhật đường dẫn trong script (dòng pytesseract.pytesseract.tesseract_cmd)
```

> **Lưu ý macOS**: nếu `brew install tesseract-lang` bị lỗi lock, tải thủ công file `vie.traineddata` từ  
> https://github.com/tesseract-ocr/tessdata  
> và đặt vào `/opt/homebrew/share/tessdata/`

---

## Cách chạy

### Cơ bản — xử lý folder hiện tại
```bash
python3 qr_to_excel.py
```

### Chỉ định folder ảnh
```bash
python3 qr_to_excel.py /path/to/folder
```

### Chỉ định file Excel đầu ra
```bash
python3 qr_to_excel.py /path/to/folder -o /path/to/output.xlsx
```

### Ví dụ thực tế
```bash
python3 qr_to_excel.py ~/Downloads/QR -o ~/Desktop/danh_sach_tk.xlsx
```

Nếu không chỉ định `-o`, file Excel sẽ được lưu tại `<folder>/qr_result.xlsx`.

---

## Định dạng ảnh hỗ trợ

`.jpg` `.jpeg` `.png` `.bmp` `.tiff` `.webp`

Ảnh thường là screenshot Zalo chat chứa card QR ngân hàng.

---

## Kết quả mẫu

```
Tìm thấy 30 ảnh — đang xử lý...

  z7873125626534_....jpg -> NGUYEN THI BICH PHUONG | 9212519999        | MBBank
  z7874064617851_....jpg -> VO THI TRIEN           | 4514205071036     | Agribank
  z7874065999499_....jpg -> DUONG NGUYEN VIET DUY  | 8825508952        | BIDV
  ...

============================================================
  Đã lưu: /path/to/qr_result.xlsx
  Tổng 30 ảnh | OK: 30 | Có tên chủ TK: 27
============================================================
```

---

## Ngân hàng được nhận diện

BIDV · Agribank · Vietcombank · VietinBank · Techcombank · MBBank · TPBank · VPBank · ACB · Sacombank · HDBank · SHB · VIB · OCB · MSB · SeABank · Eximbank · LienVietPostBank · PVcomBank · NCB · SCB · VRB · Nam A Bank · KienLong Bank · và nhiều ngân hàng khác qua mã BIN.

---

## Ghi chú

- Tên chủ TK được trích từ **ảnh card** bằng OCR — độ chính xác phụ thuộc chất lượng ảnh.
- Số tài khoản và ngân hàng lấy từ **dữ liệu QR** (chính xác 100% nếu QR đọc được).
- Ảnh Zalo chat bị cắt sát, mờ, hoặc có overlay chữ lớn có thể làm OCR kém chính xác.

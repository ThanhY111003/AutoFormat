# AutoFormat Văn Bản - BCHQS Phước Hải

Ứng dụng Desktop Windows (10/11) hoạt động **Offline 100%**, hỗ trợ chuẩn hóa văn bản hành chính `.doc`, `.docx`, `.dotx` hoặc văn bản thô theo đúng thể thức **Nghị định 30/2020/NĐ-CP** và lưu nhớ dữ liệu cục bộ bằng SQLite.

## Cấu trúc thư mục
```
AutoFormat_BCHQS_PhuocHai/
├── app/
│   ├── __init__.py
│   ├── database.py           # Quản lý SQLite (./data/app_data.db) & ./data/outputs/
│   ├── formatter_engine.py   # Engine chuẩn hóa Nghị định 30/2020/NĐ-CP
│   └── main.py               # FastAPI + Uvicorn + pywebview Desktop GUI
├── static/
│   ├── index.html            # Giao diện 3 tab tiếng Việt (Offline 100%)
│   ├── style.css             # CSS thuần cục bộ
│   └── app.js                # Vanilla JS xử lý kéo-thả, API, lịch sử
├── data/
│   └── outputs/              # Nơi lưu trữ các file .docx đã chuẩn hóa
├── tests/
│   └── test_formatter.py     # Unit tests kiểm tra database & formatter engine
├── requirements.txt
├── build_windows.bat         # Script tự động đóng gói PyInstaller (--onedir)
└── README.md
```

## Đóng gói Portable trên Windows 10/11
1. Cài Python 3.11+ trên Windows (nhớ tích chọn **Add Python to PATH**).
2. Bấm đúp chạy `build_windows.bat`.
3. Sau khi chạy xong, toàn bộ phần mềm nằm trong:
   - Thư mục chạy ngay: `dist\AutoFormat_BCHQS_PhuocHai\` (chứa `AutoFormat.exe` và thư mục `data\`)
   - File nén sẵn để gửi sang máy khác: `dist\AutoFormat_BCHQS_PhuocHai.zip`

Khi chuyển sang máy Windows khác, chỉ cần giải nén file `.zip` và bấm đúp `AutoFormat.exe` để sử dụng ngay (toàn bộ cấu hình cơ quan, danh sách cán bộ ký và lịch sử văn bản nằm trong `data\app_data.db` và `data\outputs\`).

## Định dạng đầu vào và gõ tiếng Việt
- `.docx`, `.dotx`: đọc trực tiếp bằng python-docx.
- `.doc`: cần LibreOffice/Apache OpenOffice (hoặc Microsoft Word) để chuyển sang `.docx` trước khi engine xử lý. Ứng dụng tự tìm `soffice.exe`/`soffice` trong các thư mục phổ biến.
- Ô nhập văn bản thô hỗ trợ IME tiếng Việt như Unikey và EVKey. Phần mềm không ghi đè cách gõ do hệ điều hành cung cấp.

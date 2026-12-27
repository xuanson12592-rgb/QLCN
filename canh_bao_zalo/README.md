# Cảnh báo trễ hẹn FoxOne → Zalo KTV

Theo dõi hội thoại **FoxOne** trên FPT Chat (chat.fpt.com). Khi có tin `CẢNH BÁO ... TRỄ HẸN`,
tách từng dòng `HĐ: <mã> — KTV: <tên>`, tra SĐT trong `ktv.csv` và gửi Zalo (chat.zalo.me) **chỉ cho KTV nhận ca đó**.
KTV không có trong `ktv.csv` sẽ bị bỏ qua và ghi vào `foxone_zalo.log`.

## Cài đặt (Windows)
```powershell
winget install -e --id Python.Python.3.12 --scope user
cd C:\Users\<user>\canh_bao_zalo
& "$env:LOCALAPPDATA\Programs\Python\Python312\python.exe" -m venv venv
.\venv\Scripts\python.exe -m pip install playwright
```
Dùng Chrome có sẵn trên máy (không cần `playwright install`).

## Chạy
- `chay_canh_bao.bat` — chạy liên tục, tự khởi động lại nếu lỗi.
- Lần đầu: script mở cửa sổ Chrome riêng (profile `zalo_profile/`, cổng 9333) → đăng nhập chat.fpt.com và quét QR Zalo. Không đóng cửa sổ này.
- `python foxone_zalo.py --dry-run` — chỉ ghi log, không gửi.
- `python foxone_zalo.py --test-send <SĐT> "nội dung"` — gửi thử 1 tin.
- `python foxone_zalo.py --parse <file.txt>` — thử tách cảnh báo từ text.

Lần chạy đầu tiên đánh dấu các cảnh báo đang có là đã xem; chỉ cảnh báo mới sau đó mới được gửi.
Trạng thái lưu ở `sent_state.json`.

## Cập nhật danh sách KTV
Sửa `ktv.csv` (cột `ho_ten` phải trùng tên KTV trong tin FoxOne, `dien_thoai` là SĐT Zalo).

## Cảnh báo checklist bảo trì sắp quá 6h (`canh_bao_6h.py`)

Đọc trực tiếp danh sách tồn bảo trì từ `inside.fpt.net` → **Thông tin chung** → **BẢO TRÌ** → **TỒN GIỜ** → **DS CHECKLIST** qua Chrome bot (cổng 9333), lọc các ca có `Tồn giờ >= 4h` (tách nhóm sắp quá 6h và đã quá 6h) và gửi Zalo tới SĐT nhận cảnh báo (mặc định `0905383038`, chu kỳ `120` phút/lần). Nếu SĐT đích là chính tài khoản Zalo đang đăng nhập, bot tự gửi vào **My Documents (Cloud của tôi)**.

- `chay_canh_bao_6h.bat` — chạy liên tục mỗi 120 phút, tự khởi động lại nếu lỗi.
- `python canh_bao_6h.py --once --dry-run` — kiểm tra 1 lần và in ra màn hình, không gửi Zalo.
- `python canh_bao_6h.py --once` — kiểm tra và gửi Zalo ngay 1 lần.
- `python canh_bao_6h.py --excel <Bao_Cao_Chi_Tiet_Ton_Bao_Tri.xlsx>` — kiểm thử từ file Excel tải về.

## Dashboard: khóa Power BI

KPI lấy từ Power BI "Sức khỏe chi nhánh". Khóa báo cáo không đưa lên GitHub: khai báo `"pbi_key": "..."` trong `kpi.json` (đã bị `.gitignore`) hoặc biến môi trường `PBI_KEY`.

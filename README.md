# Outlook Work Assistant — Trợ Lý Đọc, Phân Tích Mail & Nhắc Việc Đa Người Dùng

Ứng dụng Desktop Windows độc lập giúp **tự động đọc và phân tích email Outlook để nhắc công việc và lịch hẹn kịp thời (không bao giờ miss việc)**, phân chia hồ sơ theo từng **Khách hàng**, **bấm chọn tay để tải file đính kèm / xuất lưu email hàng loạt**, tìm kiếm toàn văn cả bên trong tài liệu đính kèm (`PDF`, `Excel`, `Word`) và hỗ trợ soạn nháp trả lời nhanh.

Thiết kế **tổng quát 100% cho nhiều người dùng và nhiều phiên bản Outlook khác nhau** (không gán cứng tài khoản, tên miền hay đường dẫn của bất kỳ cá nhân nào).

## Tải về & Chạy ngay (1 File `.EXE` Duy Nhất — Không Cần Cài Thư Viện)

- **Tải bản cài đặt một chạm mới nhất tại GitHub Releases (tự động cập nhật mỗi lần Push lên `main`):**
  - Trang Releases mới nhất: https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/latest
  - **`OutlookWorkAssistant-Setup.exe` *(Khuyên dùng)***: https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/latest/download/OutlookWorkAssistant-Setup.exe — Bấm mở 1 lần tự cài đặt, tự tạo biểu tượng **`Trợ Lý Outlook AI`** ngoài màn hình Desktop & Start Menu và tự bật ứng dụng chạy ngay (không cần quyền Admin).
  - **`OutlookWorkAssistant-Portable.exe` *(Bản chạy trực tiếp không cài đặt)***: https://github.com/kuroshiroloveloan-ops/OUTLOOK-AUTO/releases/latest/download/OutlookWorkAssistant-Portable.exe — 1 file `.exe` độc lập duy nhất để ở đâu bấm mở chạy ngay ở đó.
- **Đã đóng gói trọn gói 100% bên trong 1 file `.exe` duy nhất:** Gồm sẵn **Node + Electron (Chromium) + Giao diện + Bộ xử lý Python 3.12 / Outlook COM / IMAP / SMTP / Đọc Excel-PDF-Word + Quy tắc phân loại Khách hàng & Bộ phận chung đã mã hóa bảo mật (`rules/default_org_rules.json`)**.
- **Cập nhật 1 chạm ngay trong phần mềm:** Đồng nghiệp đã cài từ trước chỉ cần bấm nút **`Cập nhật`** trên thanh công cụ — ứng dụng tự tải bản `.exe` mới nhất từ GitHub Releases, nâng cấp và tự khởi động lại ngay (giữ nguyên 100% cấu hình & lịch sử mail, đồng thời tự gộp bổ sung các quy tắc Khách hàng / Bộ phận mới).

---

## Tính năng nổi bật

1. **Giữ nguyên hộp thư Outlook gốc an toàn 100%:**
   - Chỉ đọc và lập chỉ mục cục bộ vào máy của người dùng; **tuyệt đối không tự ý gửi mail, không xóa, không di chuyển hay làm xáo trộn thư mục `Inbox` / `Sent` / `Archive` gốc**.
2. **Tương thích mọi phiên bản Outlook:**
   - **Outlook Classic (`2013 / 2016 / 2019 / 2021 / LTSC / Microsoft 365 Classic`, cả 32-bit & 64-bit):** Kết nối tự động qua COM/MAPI không cần mật khẩu, đọc đồng thời nhiều hộp thư (`Exchange`, `Microsoft 365`, `IMAP`, `POP3`) và cả các file lưu trữ `.PST` (`Archives`). Có cầu chì chống treo `Object Model Guard` trên máy cài phần mềm diệt virus cũ.
   - **New Outlook (`olk.exe` trên Windows 10/11) hoặc máy không cài Outlook Classic:** Hỗ trợ **Kết nối Hộp thư Trực tiếp qua IMAP/SSL** (Mail tên miền công ty Zimbra/cPanel/MDaemon, Gmail App Password, Zoho, Yahoo...), tùy chọn **Microsoft 365 Graph OAuth2**, và **Nhập trực tiếp file `.EML` / `.MSG`**.
3. **Chống sót việc 2 chiều (`Inbox` ↔ `Sent`) & Nhắc hẹn nổi Windows:**
   - Bóc tách đầu việc, deadline, lịch họp, mã PO từ cả thân mail và chữ bên trong file `PDF / Excel (.xlsx) / Word (.docx)`.
   - Chạy tốt cả khi **có gắn API AI** (`Google Gemini` tự dò model mạnh nhất còn hạn mức, hoặc `OpenAI-Compatible` / `Ollama` / `FreeLLMAPI`) **lẫn khi không có API Key** (nhờ bộ phân tích ngôn ngữ Tiếng Việt + Tiếng Anh Offline tích hợp sẵn).
   - Tự phát hiện **Mail khách hỏi chưa trả lời** (tự động gỡ cảnh báo ngay khi bạn hoặc đồng nghiệp cùng công ty đã phản hồi, đếm hạn theo khung Giờ làm việc hành chính) và **Mail đã gửi đang chờ khách phản hồi (Follow-up)**.
   - Thu gọn xuống **Khay hệ thống (System Tray)** khi bấm `X`, tự bật **Cửa sổ Popup Nhắc việc Nổi (Always-on-top) + Chuông báo** góc màn hình Windows, nhắc lặp định kỳ nếu việc quá hạn chưa bấm Hoàn thành, kèm nút **1-click đẩy vào Outlook Calendar / Task (hoặc xuất `.ICS`)**.
4. **Phân chia Đơn vị (`Khách hàng` • `Nhà cung cấp` • `Nội bộ`) & `Bộ phận` thông minh:**
   - Hỗ trợ phân loại theo 3 nhóm đối tượng (**Khách hàng**, **Nhà cung cấp / Forwarder**, **Nội bộ công ty**) và chia nhỏ tới từng **Bộ phận** (`BP Mua hàng`, `BP Kinh doanh`, `BP Chứng từ / XNK`, `BP Kế toán`, `BP Kho / Giao nhận`, `BP Kỹ thuật / QA`, `BP Sản xuất`, hoặc tùy chỉnh) theo địa chỉ email, tên miền hoặc từ khóa tiêu đề.
   - Gom luồng hội thoại đầy đủ (xem xuyên suốt tất cả email cũ & mới trong cùng một tiêu đề/luồng mail) và hiển thị trực tiếp ảnh nhúng (`cid:`) ngay trên App.
5. **Soạn & Gửi Mail Trực Tiếp + Đồng bộ Nhóm Contact (`Group`) & `Quick Steps` từ Outlook:**
   - Soạn mail mới, `Reply`, `Reply All`, `Forward` kèm tệp đính kèm và gửi trực tiếp ngay trên App qua kết nối SMTP trực tiếp (tự lưu bản sao vào `Sent` và tự đánh dấu hoàn thành đầu việc liên quan mà không bật bảng xác nhận Outlook COM).
   - Tự động đồng bộ **Danh bạ email**, **Nhóm Contact (`IPM.DistList`)** và **Quick Steps** từ Outlook để chọn nhanh người nhận `To` / `CC` và mẫu thao tác chỉ bằng 1 cú bấm.
6. **Bấm chọn tay để Tải File & Tải Mail hàng loạt:**
   - Tích chọn 1 hoặc nhiều file/email để tải vào thư mục tùy chọn, tự lọc bỏ ảnh logo chữ ký nhỏ (`< 15 KB`) và tự xếp gọn vào thư mục con `<Tên Khách Hàng>` chống trùng tên file.
   - Xuất lưu email ra chuẩn **`.EML`** (mở nguyên bản trên mọi bản Outlook), **`.MSG`** (trên máy có Outlook Classic), **`.HTML`** (đọc/in nhanh), và xuất báo cáo tổng hợp **Excel `.XLSX`**.

---

## Cách chạy & Đóng gói gửi cho nhiều người khác

### 1. Chạy trực tiếp trên máy phát triển
Nhấp đúp **`Chay_Tro_Ly_Outlook.bat`** (hoặc chạy `uv run python outlook_assistant_launcher.py`).

### 2. Đóng gói bản Portable `.exe` để gửi sang máy đồng nghiệp (Không cần cài Python/Node)
Nhấp đúp **`Build_Portable_EXE.bat`** (hoặc chạy `uv run pyinstaller --noconfirm --clean outlook_work_assistant.spec`).
- Sau khi đóng gói xong, toàn bộ phần mềm nằm gọn trong thư mục **`dist\OutlookWorkAssistant\`**.
- Nén thư mục `OutlookWorkAssistant` thành file `.zip` gửi cho bất kỳ đồng nghiệp nào dùng Windows 10/11 -> giải nén và bấm **`OutlookWorkAssistant.exe`** là màn hình **Thiết lập lần đầu** sẽ tự động nhận diện phiên bản Outlook và email của người đó!
- **Dữ liệu riêng biệt & bảo mật:** Dữ liệu của ai lưu riêng trên máy người đó tại `%LOCALAPPDATA%\OutlookWorkAssistant\` (mật khẩu IMAP và API Key được mã hóa bằng **Windows DPAPI** theo tài khoản Windows của máy đó). Nếu muốn chạy dạng USB di động, chỉ cần tạo một file rỗng tên `portable.flag` nằm cạnh `OutlookWorkAssistant.exe`.

---

## Kiểm thử tự động

```powershell
uv run pytest -v
```

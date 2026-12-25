# Thiết Kế Phần Mềm: Outlook Work Assistant — Trợ Lý Đọc, Phân Tích Mail & Nhắc Việc Đa Người Dùng

- **Ngày thiết kế:** 2026-12-25
- **Thư mục dự án:** `C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\outlook-work-assistant`
- **Quy mô công việc:** Dự án phần mềm Desktop Windows độc lập hoàn chỉnh (Full Project — Portable `.exe` cho nhiều người dùng & nhiều phiên bản Outlook)

---

## 1. Mục Đích & Lý Do Xây Dựng (Intent & Why)

Người dùng cần một phần mềm Desktop chạy trực tiếp trên Windows giúp **tự động đọc và phân tích email Outlook để nhắc công việc và lịch hẹn kịp thời, tuyệt đối không bị sót việc (miss việc)**, đồng thời cung cấp trọn bộ tiện ích xử lý mail công việc hằng ngày: **gom và phân chia mail theo từng khách hàng, bấm chọn tay để tải file đính kèm / xuất lưu email hàng loạt, đối chiếu mail chưa phản hồi / chờ khách phản hồi, tìm kiếm sâu cả trong file đính kèm và hỗ trợ soạn nháp trả lời**.

Đặc biệt, phần mềm phải được thiết kế **tổng quát và đóng gói độc lập để nhiều người khác nhau trên nhiều máy tính và nhiều phiên bản Outlook khác nhau đều sử dụng được** (không gán cứng địa chỉ email, tên miền, đường dẫn ổ đĩa hay cấu hình riêng của một máy cố định).

---

## 2. Mục Tiêu, Ngoài Phạm Vi & Điều Tuyệt Đối Tránh

### 2.1. Mục tiêu (Goals)
1. **Giữ nguyên hộp thư Outlook gốc an toàn 100% (Chế độ Không Xâm Lấn):**
   - Phần mềm chỉ đọc và lập chỉ mục email vào cơ sở dữ liệu cục bộ riêng của từng máy người dùng, **tuyệt đối không tự ý di chuyển, xóa, sửa hay làm xáo trộn cấu trúc thư mục `Inbox` / `Sent` / `Archive` trên Outlook gốc**.
2. **Tương thích đa phiên bản Outlook & đa người dùng:**
   - **Outlook Classic Desktop (`OUTLOOK.EXE` — Office 2013, 2016, 2019, 2021, LTSC, Microsoft 365 Classic, cả bản 32-bit và 64-bit):** Tự động kết nối cục bộ qua late-bound COM/MAPI không cần nhập mật khẩu hay cấu hình OAuth, tự liệt kê toàn bộ các kho dữ liệu (`Exchange`, `Microsoft 365`, `IMAP`, `POP3`, và các file `.pst` lưu trữ) để người dùng chọn thư mục theo dõi.
   - **New Outlook for Windows (`olk.exe` trên Windows 10/11) hoặc máy không mở Outlook Classic:** Do Microsoft đã loại bỏ cổng COM cục bộ trên *New Outlook*, phần mềm tích hợp sẵn:
     1) **Bộ kết nối IMAP/SSL chuẩn (`DirectImapConnector`)** cho mọi hộp thư tên miền công ty (Zimbra, cPanel, MDaemon, Postfix/Dovecot...) và Gmail/Yahoo/Zoho (App Password);
     2) **Bộ kết nối Microsoft Graph OAuth2 (`GraphOAuthConnector` — Device Code / PKCE với `Client ID` tùy chọn)** dành riêng cho tài khoản *Microsoft 365 / Outlook.com* trên máy không cài Outlook Classic (do Microsoft đã khóa mật khẩu cơ bản trên IMAP của M365), kèm hướng dẫn bật song song *Outlook Classic*;
     3) **Chế độ Nhập file `.eml` / `.msg` từ ổ cứng**, đảm bảo đồng nghiệp dùng bất kỳ bản Outlook nào cũng chạy đủ tính năng.
   - **Trình Thiết Lập Lần Đầu (First-Run Onboarding Wizard):** Mỗi người dùng trên máy mới khi mở phần mềm lần đầu sẽ qua 3 bước thiết lập trực quan (Chọn nguồn kết nối Outlook -> Chọn thư mục mail & xác nhận email/tên miền nội bộ công ty mình -> Chọn chế độ phân tích AI hoặc Offline).
   - **Đóng gói `.exe` độc lập (Portable Windows App):** Đóng gói qua `PyInstaller` sử dụng `PyWebView` (`Edge WebView2`), copy sang máy Windows 10/11 của người khác bấm chạy ngay mà không cần cài Python hay Node.js.
3. **Chống sót việc toàn diện (AI + Offline NLP + Đối chiếu 2 chiều `Inbox` ↔ `Sent`):**
   - Tự động bóc tách **Công việc cần làm (Tasks)**, **Lịch hẹn / Họp / Cut-off / ETD (Appointments)** và **Mức độ khẩn cấp** từ cả nội dung thân mail lẫn văn bản bên trong file đính kèm phổ biến (`PDF`, `Excel .xlsx`, `Word .docx`).
   - Hoạt động tốt cả khi **có gắn khóa AI** (Google Gemini API, OpenAI-Compatible API như OpenAI / Groq / OpenRouter / Ollama / FreeLLMAPI) **lẫn khi chưa gắn khóa AI** (nhờ bộ phân tích quy tắc ngôn ngữ Tiếng Việt + Tiếng Anh Offline tích hợp sẵn để đồng nghiệp chưa có API Key vẫn dùng được ngay).
   - Tự động đối chiếu luồng hội thoại giữa thư mục đến (`Inbox`) và thư mục đã gửi (`Sent`) để cảnh báo:
     - **`Chưa trả lời khách` (`UNREPLIED`):** Mail khách hỏi/yêu cầu nhưng quá thời gian quy định chưa có mail phản hồi trong `Sent` (tự động gỡ cảnh báo ngay khi người dùng đã trả lời trên Outlook).
     - **`Chờ khách phản hồi / Follow-up` (`WAITING_REPLY`):** Mail người dùng đã gửi cho khách cần xác nhận nhưng quá hạn chưa thấy khách hồi âm.
4. **Hệ thống Nhắc hẹn Nổi Không Thể Bỏ Sót + Chạy ngầm System Tray:**
   - Khi bấm đóng cửa sổ chính (`X`), ứng dụng thu gọn xuống **Khay hệ thống Windows (System Tray)** để tiếp tục canh mail mới và canh giờ nhắc hẹn.
   - Tới giờ nhắc hẹn hoặc khi công việc quá hạn: bật **Cửa sổ Popup Nhắc việc Nổi (Always-on-top)** ở góc dưới bên phải màn hình kèm **Âm báo nhẹ** (có thể bật/tắt âm), cho phép bấm nhanh *Hoàn thành*, *Hoãn 15 phút / 1 giờ / Sáng mai 8:30*, hoặc *Mở mail gốc*, và nhắc lặp định kỳ nếu việc quá hạn chưa được xử lý.
   - Hỗ trợ nút **1-click đẩy lịch hẹn / cờ nhắc việc sang Outlook Calendar hoặc Outlook Tasks** (trên Outlook Classic, hoặc xuất file lịch chuẩn `.ics` mở được trên mọi bản New Outlook / Lịch bất kỳ).
5. **Phân chia Hồ sơ Khách hàng thông minh:**
   - Tự động gom cả mail đến và mail đi theo từng **Khách hàng** dựa trên tên miền doanh nghiệp bên ngoài (loại trừ email của chính người dùng và tên miền nội bộ công ty người dùng; tách riêng từng địa chỉ email miễn phí `@gmail.com`, `@yahoo.com`, `@hotmail.com`, `@outlook.com` để không gộp nhầm nhiều khách cá nhân làm một).
   - Cho phép người dùng tạo, đổi tên, gắn nhãn VIP, đặt thời hạn phản hồi mục tiêu (SLA), và **gộp nhiều email / nhiều tên miền** (ví dụ khách hàng + bên vận chuyển/forwarder liên quan) vào chung một Hồ sơ Khách hàng.
6. **Bấm chọn tay để Tải File & Tải Mail + Trọn bộ Tiện ích:**
   - **Tuyệt đối không tự động tải tràn ổ cứng:** Chỉ tải file đính kèm và xuất lưu email khi người dùng **bấm chọn tay** (chọn 1 file/mail hoặc tích chọn hàng loạt theo khách hàng, khoảng thời gian, loại file), cho phép chọn thư mục đích ngay lúc tải và tuỳ chọn tự chia thư mục con `<Tên Khách Hàng>\<Ngày hoặc Chủ đề>`.
   - Tự động nhận diện và cho phép lọc ẩn các file ảnh chữ ký/icon nhỏ (`< 15 KB` hoặc ảnh nhúng inline `Content-ID`) để kho file đính kèm của khách luôn sạch sẽ.
   - Xuất lưu email đã chọn ra chuẩn **`.eml`** (chuẩn quốc tế mở nguyên bản trên cả *New Outlook*, *Outlook Classic*, Thunderbird...), **`.msg`** (chuẩn gốc nhị phân Outlook — khả dụng khi máy có *Outlook Classic COM*), **`.html`** (đọc/in nhanh), và xuất danh sách công việc / báo cáo mail ra **Excel `.xlsx`**.
   - Các tiện ích đi kèm: **Tìm kiếm toàn văn tức thì (SQLite FTS5)** trên cả mail và nội dung file đính kèm đã quét; **Bản tin Tổng hợp Đầu ngày (Daily Briefing)**; **Soạn nháp trả lời AI + Kho mẫu câu nhanh (Templates)** kèm nút mở thẳng cửa sổ Reply của Outlook điền sẵn nội dung nháp.

### 2.2. Ngoài phạm vi (Non-Goals)
- Không phải là phần mềm thay thế hoàn toàn trình gửi/nhận mail Outlook (không tự đứng ra gửi SMTP ngầm thay người dùng; việc gửi mail thật luôn mở qua cửa sổ soạn thảo của Outlook để người dùng kiểm tra chữ ký, người nhận và tự bấm nút *Send*).
- Không bắt buộc quyền Quản trị viên Azure AD / Enterprise Admin Consent của IT công ty (mặc định ưu tiên COM cục bộ 0-cấu-hình của Outlook Classic và IMAP tiêu chuẩn; riêng trường hợp máy không có Outlook Classic mà dùng tài khoản Microsoft 365 Cloud thì mới cung cấp tuỳ chọn đăng nhập OAuth2 Public Client tùy chọn).
- Không đồng bộ dữ liệu lên máy chủ đám mây trung gian (toàn bộ cơ sở dữ liệu mail, việc cần làm và thông tin đăng nhập của ai nằm cục bộ 100% trên máy tính Windows của người đó; chỉ phần văn bản của những mail được đưa vào diện phân tích AI mới gửi tới endpoint AI do chính người dùng cấu hình).

### 2.3. Điều tuyệt đối tránh (Anti-Goals)
- **Không bao giờ tự động gửi email đi** mà không có thao tác bấm *Send* trực tiếp của người dùng trên cửa sổ Outlook.
- **Không tự ý di chuyển, xóa, đánh dấu đã đọc (`UnRead = False`) hoặc sửa mail gốc** trên hộp thư của người dùng khi quét ngầm.
- **Không gán cứng (hardcode)** bất kỳ email, tên miền, tên thư mục hay đường dẫn ổ cứng của máy phát triển vào mã nguồn.
- **Không đốt cạn hạn mức API AI khi mới kết nối hộp thư cũ hàng nghìn mail:** Khi đồng bộ lần đầu, hệ thống lập chỉ mục toàn bộ lịch sử mail vào SQLite để tra cứu/lọc khách/tải file miễn phí `0` token, nhưng **chỉ tự động gọi AI phân tích sâu cho mail mới phát sinh + mail trong cửa sổ ngày gần nhất** (mặc định `7 ngày`, người dùng chỉnh được và có nút bấm quét AI thủ công cho bất kỳ khoảng ngày/khách hàng nào).
- **Không để hộp thoại bảo mật COM của Outlook làm treo ứng dụng:** Phải dùng `Folder.GetTable()` không vướng bảo mật cho bước lập chỉ mục nhanh, và bọc lệnh đọc thân mail chi tiết trong cơ chế giới hạn thời gian (timeout) kèm fallback mượt mà nếu máy người dùng có phần mềm diệt virus hết hạn kích hoạt Outlook Object Model Guard.

---

## 3. Ràng Buộc Môi Trường & Kỹ Thuật (Constraints)

- **Hệ điều hành mục tiêu:** Windows 10 / Windows 11 (64-bit), sử dụng `Edge WebView2` có sẵn trên Windows để hiển thị giao diện hiện đại mà vẫn giữ dung lượng gói `.exe` nhẹ (~50–70 MB).
- **Nền tảng phát triển & đóng gói trên máy build:** Python 3.12 (quản lý qua `uv`), `FastAPI` + `Uvicorn` (chỉ bind trên loopback `127.0.0.1`), `PyWebView`, `pywin32`, `pystray`, `Pillow`, `openpyxl`, `pypdf`, `python-docx`, `extract-msg` (đọc file `.msg` rời), `PyInstaller`.
- **Bảo mật thông tin nhạy cảm cục bộ:** Mật khẩu IMAP và API Key lưu trên máy người dùng được mã hóa bằng **Windows DPAPI (`CryptProtectData` gắn với tài khoản Windows hiện tại)** — copy file cấu hình sang máy khác cũng không giải mã trộm được mật khẩu.

---

## 4. Các Hướng Kiến Trúc Đã Cân Nhắc (Approaches)

1. **Cách 1 — Ứng dụng Desktop Windows `.exe` độc lập (Python + `PyWebView` Edge + `FastAPI/SQLite` + Kết nối Kép `COM Đa phiên bản` & `IMAP trực tiếp`) *(Đã chọn)*:**
   - *Đánh đổi & Lý do chọn:* Bộ chạy `.exe` gọn nhẹ dễ chia sẻ cho nhiều người; late-bound COM giao tiếp xuyên suốt mọi bản Outlook Classic 2013–365 (cả 32-bit lẫn 64-bit); IMAP trực tiếp phủ trọn người dùng *New Outlook (`olk.exe`)*; hệ sinh thái Python trích xuất `PDF / Excel / Word / .msg / .eml` chính xác và sạch gọn nhất.
2. **Cách 2 — Ứng dụng Desktop Electron (Node.js + Chromium đi kèm + Cầu nối `.NET C#` + `IMAP`) *(Đã loại)*:**
   - *Đánh đổi khiến loại:* Dung lượng gói phân phối cho đồng nghiệp nặng gấp 4–5 lần (~250–300 MB) và bóc tách tài liệu văn phòng phức tạp hơn mà không mang lại lợi thế thực tế trên Windows 10/11 đã có sẵn WebView2.
3. **Cách 3 — Outlook Add-in gắn trong thanh Ribbon của Outlook *(Đã loại)*:**
   - *Đánh đổi khiến loại:* Không tương thích đồng thời giữa tài khoản IMAP/POP3/`.pst` của Outlook Classic và New Outlook `olk.exe`, khó cài đặt sang máy khác do rào cản chứng chỉ, và mất khả năng chạy ngầm nhắc việc khi đóng/thu nhỏ Outlook.

---

## 5. Thiết Kế Kỹ Thuật Chi Tiết

### 5.1. Tổ Chức Lưu Trữ Đa Người Dùng & Vòng Đời Ứng Dụng *(Builder's call)*

- **Tách biệt hoàn toàn Mã nguồn và Dữ liệu người dùng:**
  - Mặc định mọi dữ liệu của người dùng lưu tại `%LOCALAPPDATA%\OutlookWorkAssistant\` (gồm `assistant.db` SQLite, `settings.json`, `logs/`, `temp_extract/`).
  - *Chế độ USB / Thư mục di động (Portable Mode):* Nếu phát hiện file `portable.flag` nằm cạnh file `.exe`, phần mềm lưu dữ liệu vào `./portable_data/` ngay trong thư mục ứng dụng.
- **Khóa đơn phiên (Single-Instance Lock) & Vòng đời cửa sổ:**
  - Dùng Named Mutex / file `instance.json` kèm kiểm tra `/api/health`. Nếu phần mềm đang ẩn dưới System Tray mà người dùng bấm mở lại biểu tượng App, cửa sổ chính lập tức bật lên tiền cảnh thay vì mở chồng 2 tiến trình.
  - Bấm nút `X` trên thanh tiêu đề mặc định ẩn cửa sổ chính xuống **System Tray** (có thông báo nhắc nhẹ lần đầu và có tuỳ chọn trong Cài đặt nếu ai muốn bấm `X` là thoát hẳn; menu chuột phải ở icon góc đồng hồ luôn có: *Mở Trợ Lý Outlook*, *Quét mail ngay*, *Tạm tắt âm chuông nhắc*, *Thoát hẳn*).

### 5.2. Kiến Trúc Kết Nối Đa Nguồn Outlook (`connectors/`)

Mọi bộ kết nối đều cài đặt chung giao diện chuẩn `MailConnector`:
- `test_connection() -> ConnectionStatus`
- `list_mail_folders() -> list[MailFolderInfo]` (trả về ID kho, ID thư mục, đường dẫn hiển thị, loại thư mục gợi ý `inbox | sent | archive | other`, tổng số mail)
- `fetch_headers_incremental(folder_ref, since_dt, limit) -> list[RawMailHeader]`
- `fetch_full_detail(message_ref) -> RawMailDetail` (thân chữ thuần, HTML, danh sách đính kèm)
- `save_attachment_to(message_ref, attachment_id, dest_path) -> Path`
- `export_message_to(message_ref, fmt: 'msg' | 'eml' | 'html', dest_path) -> Path`
- `open_in_client(message_ref, action: 'view' | 'reply' | 'reply_all', draft_body: str | None)`
- `push_reminder_to_client(task_item) -> PushResult`

#### A. Bộ Kết Nối Outlook Classic (`ClassicOutlookComConnector`)
1. **Cô lập luồng STA & Tương thích mọi phiên bản (2013–365, x86/x64):**
   - Toàn bộ lệnh gọi COM chạy trên một **tiến trình con / worker STA chuyên biệt** (`pythoncom.CoInitialize()`) sử dụng `win32com.client.Dispatch("Outlook.Application")` (late-binding qua `IDispatch`, tuyệt đối không khóa cứng GUID phiên bản Office). Nếu Outlook Classic chưa mở, `Dispatch` tự khởi chạy tiến trình nền của Outlook.
2. **Duyệt đa kho dữ liệu (`Namespace.Stores`):**
   - Quét tất cả `Namespace.Stores` (kể cả hộp thư chính lẫn các file `.pst` Archive rời), không dùng `GetDefaultFolder(6)` đơn lẻ để tránh lỗi nhầm kho khi người dùng đặt `.pst` làm kho mặc định.
   - Tự đọc danh sách `Namespace.Accounts` (`SmtpAddress`) để gợi ý danh sách *"Email của tôi"* và *"Tên miền nội bộ công ty"* trong màn hình Thiết lập.
   - **Đồng bộ 3 tầng chống hộp thoại bảo mật (`Object Model Guard`) & bảo toàn hạn mức AI *(Builder's call)*:**
   - **Tầng 1 — Quét chỉ mục tiêu đề siêu tốc qua `Folder.GetTable()` (Không bao giờ kích hoạt popup bảo mật):**
     - Lọc theo `[ReceivedTime]` (hoặc đọc toàn bộ bảng lần đầu, tốc độ ~1.000 mail < 0.5 giây) với các cột MAPI an toàn: `EntryID`, `Subject`, `ReceivedTime`, `CreationTime`, `SenderName`, `ConversationTopic`, `UnRead`, `Importance`, `MessageClass` (`IPM.Note*`), `0x0E1B000B` (`PR_HASATTACH`), `0x0C1F001F` (`PR_SENDER_EMAIL_ADDRESS`), `0x0E04001F` (`PR_DISPLAY_TO`), `0x0E03001F` (`PR_DISPLAY_CC`), `0x1035001F` (`PR_INTERNET_MESSAGE_ID`), và `urn:schemas:httpmail:textdescription` (255 ký tự đầu của nội dung mail).
   - **Tầng 2a — Nạp chi tiết nền không tốn token AI (`Background Non-AI Detail Hydration` — mặc định `90 ngày` gần nhất, chỉnh được `30 / 90 / 365 ngày / Toàn bộ`):**
     - Do `Folder.GetTable()` không chứa bảng con danh sách tên file đính kèm và địa chỉ SMTP người nhận của thư mục `Sent`, một hàng đợi chạy nền tốc độ vừa phải sẽ gọi `Namespace.GetItemFromID(entry_id, store_id)` (theo lô nhỏ, `timeout = 5 giây/lệnh`) để nạp đầy đủ thân mail (phục vụ tìm kiếm toàn văn `FTS5`), tên/dung lượng file đính kèm (phục vụ `📎 Kho File Đính Kèm`) và địa chỉ SMTP người nhận trên mail `Sent` (phục vụ gom đúng Khách hàng cho cả mail đã gửi) mà **không tốn bất kỳ token AI nào**.
     - **Cầu chì chống làm phiền (`OOM Guard Circuit-Breaker`):** Nếu máy người dùng có phần mềm diệt virus hết hạn làm Outlook bật bảng hỏi quyền COM mà người dùng bấm *Deny* (`E_ABORT`) hoặc quá thời gian chờ 2 lần liên tiếp, hàng đợi nền **tự động ngắt ngay lập tức** (không bật popup lặp lại), giữ nguyên dữ liệu preview Tầng 1, đánh dấu `oom_guarded` và hiện thanh hướng dẫn tiếng Việt gọn gàng trên giao diện (*cách bật Programmatic Access trong Outlook Trust Center hoặc chuyển sang chế độ IMAP trực tiếp*). Người dùng cũng có nút *"Nạp chi tiết cho khoảng ngày / thư mục đang chọn"* theo nhu cầu.
   - **Tầng 2b — Phân tích sâu AI & Đọc chữ trong File đính kèm (Mặc định `7 ngày` gần nhất + mail mới về):**
     - Chỉ các mail trong cửa sổ phân tích AI (hoặc khi người dùng tích chọn mail cũ bấm *"Quét AI sâu"*) mới trích xuất chữ bên trong `PDF/Excel/Word` và gọi LLM.
4. **Thao tác tương tác ngược an toàn theo lệnh người dùng:**
   - Mở mail gốc (`.Display()`), mở cửa sổ Reply/ReplyAll điền sẵn bản nháp phía trên chữ ký gốc của Outlook (chỉ `.Display()`, không bao giờ `.Send()`), tạo `AppointmentItem` / `TaskItem` khi người dùng bấm đồng bộ lịch, và lưu file `.msg` gốc (`SaveAs(..., 3)` `olMSG` — chỉ bật nút `.msg` khi máy có Outlook Classic COM) hoặc dựng file `.eml` hoàn chỉnh.

#### B. Bộ Kết Nối Hộp Thư Trực Tiếp cho New Outlook / Đa nền tảng (`DirectImapConnector` & `GraphOAuthConnector`) *(Builder's call)*
- Hỗ trợ máy chỉ cài **New Outlook (`olk.exe`)** hoặc người dùng muốn đọc mail độc lập không cần bật Outlook Classic; hỗ trợ gắn đồng thời **1 hoặc nhiều tài khoản** thông qua bảng `accounts` (mỗi tài khoản định tuyến đúng connector khi tải file đính kèm / mở trả lời, đồng thời trong Cài đặt có nút *"Đặt lại / Tạo hồ sơ người dùng mới"* khi chuyển máy).
- **`DirectImapConnector` (IMAP/SSL chuẩn):** Đi kèm cấu hình nhanh cho **Gmail (App Password)**, **Yahoo / Zoho**, và **Mail Tên Miền Công Ty (IMAP SSL cổng 993 / STARTTLS cổng 143)**. Mặc định đồng bộ khung `90 ngày` gần nhất (người dùng chỉnh được `30 / 90 / 365 ngày / Tất cả`), lấy nhanh `ENVELOPE + BODYSTRUCTURE` theo lô để có ngay danh sách file đính kèm & địa chỉ người nhận mà không cần tải toàn bộ file nặng, phân tích chuẩn MIME bằng `email.policy.default` (UTF-8, Windows-1258, Quoted-Printable, Base64).
- **`GraphOAuthConnector` (Tùy chọn OAuth2 PKCE / Device Code cho Microsoft 365 / Outlook.com không có Outlook Classic):** Do Microsoft đã khóa Basic Auth trên IMAP của M365/Outlook.com, giao diện Thiết lập tách rõ hướng dẫn: khuyến nghị 1-click dùng *Outlook Classic* nếu máy có cài bộ Office, hoặc cho phép nhập `Entra Public Client ID` để đăng nhập OAuth2 qua trình duyệt đọc mail/đính kèm qua Microsoft Graph REST API (token lưu mã hóa DPAPI).
- Khi người dùng bấm *"Mở trả lời"* ở chế độ không có Outlook Classic: mở trình mail mặc định qua liên kết `mailto:` đã mã hóa tiêu đề/người nhận kèm nút **1-click Copy bản nháp vào Clipboard**; khi bấm *"Đẩy vào Lịch"*: tạo và mở file lịch chuẩn **`.ics` (iCalendar)**; khi xuất mail: hỗ trợ xuất **`.eml`**, **`.html`**, và **Excel `.xlsx`** (khóa nút `.msg` kèm chú thích `.eml` mở trực tiếp trên New Outlook).

#### C. Bộ Nhập File Rời (`LocalMailFileImporter`)
- Cho phép chọn/kéo-thả các file `.eml` hoặc `.msg` có sẵn trên đĩa vào ứng dụng để phân tích công việc, gom khách hàng và trích xuất file đính kèm.

---

### 5.3. Quy Trình Phân Loại Khách Hàng Thông Minh (`core/customer_resolver.py`)

1. **Phân tách rõ Địa chỉ của Chính Tôi, Đồng nghiệp Cùng Công ty & Đối tác Bên ngoài *(Builder's call)*:**
   - Cấu hình danh tính của từng người dùng chia rõ 2 tập:
     - `my_emails`: các địa chỉ email cá nhân của chính người dùng (và các hòm thư nhóm như `sales@...` nếu người dùng tích chọn *"Tôi trực tiếp phụ trách trả lời hòm thư chung này"*).
     - `internal_domains`: các tên miền nội bộ công ty của người dùng (ví dụ `@congty.com`) để nhận diện **đồng nghiệp cùng công ty**.
   - Chiều email (`direction`) được phân loại chính xác thành 4 trạng thái:
     - `inbound`: đối tác/khách hàng bên ngoài gửi đến.
     - `outbound`: chính người dùng (`sender_email` thuộc `my_emails`) gửi đi cho đối tác/khách hàng.
     - `outbound_teammate`: đồng nghiệp cùng công ty (`sender_email` thuộc `internal_domains` nhưng không thuộc `my_emails`) gửi/trả lời cho đối tác bên ngoài (ví dụ luồng mail có `CC` người dùng).
     - `internal`: toàn bộ người gửi và người nhận đều thuộc nội bộ công ty -> xếp vào nhóm riêng **`🏢 Nội bộ công ty`** để vẫn bắt được nhắc việc sếp/đồng nghiệp giao mà không lẫn vào danh sách Khách hàng.
   - Với mọi email giao dịch bên ngoài (`inbound`, `outbound`, `outbound_teammate`): trích toàn bộ địa chỉ `(From, To, CC)` không thuộc `my_emails` và không thuộc `internal_domains` để gắn về đúng Hồ sơ Khách hàng.
2. **Quy tắc gom Hồ sơ Khách hàng:**
   - **Bước 1 (Khớp quy tắc thủ công ưu tiên cao nhất):** Kiểm tra bảng `customer_rules` (khớp chính xác địa chỉ email, khớp tên miền `@...`, hoặc khớp từ khóa tên khách/mã khách trên tiêu đề — giúp gom cả mail của bên vận chuyển/forwarder bàn về đơn hàng của khách đó về đúng Khách hàng).
   - **Bước 2 (Tách tên miền doanh nghiệp vs Email miễn phí):**
     - Danh sách tên miền hộp thư đại trà (`PUBLIC_FREEMAIL_DOMAINS`: `gmail.com`, `googlemail.com`, `yahoo.com`, `yahoo.com.vn`, `hotmail.com`, `outlook.com`, `live.com`, `msn.com`, `icloud.com`, `zalo.me`, ...): **không bao giờ gom chung theo domain**; mỗi địa chỉ cá nhân tạo một hồ sơ riêng theo `Tên hiển thị (email)` cho tới khi người dùng gộp tay.
     - Với tên miền doanh nghiệp riêng (ví dụ `@abc-corp.co.jp`): tự động gom tất cả người gửi/nhận cùng tên miền gốc vào chung một Hồ sơ Khách hàng (gợi ý tên đẹp viết hoa từ tên công ty/tên miền, ví dụ `ABC CORP`).

---

### 5.4. Bộ Phân Tích Công Việc, File Đính Kèm & Đối Chiếu Sót Việc (`core/analyzer.py`)

1. **Đọc văn bản trong File Đính Kèm có Kiểm Soát (`core/attachment_reader.py`):**
   - Chỉ áp dụng cho các mail nằm trong diện phân tích sâu (hoặc khi người dùng bấm *"Phân tích AI"* trên mail đó), và chỉ đọc các định dạng tài liệu công việc có kích thước hợp lý (`<= 15 MB`):
     - `.pdf`: trích xuất tối đa 15 trang đầu bằng `pypdf`.
     - `.xlsx` / `.xlsm`: đọc tên các sheet và các dòng dữ liệu đầu của từng sheet bằng `openpyxl` (`read_only=True, data_only=True`).
     - `.docx`: trích các đoạn văn và bảng biểu bằng `python-docx`.
     - `.txt` / `.csv`: đọc trực tiếp UTF-8 / fallback encoding.
   - Trích xuất diễn ra trên file tạm trong `%LOCALAPPDATA%\OutlookWorkAssistant\temp_extract\` và **tự xóa ngay lập tức** sau khi rút xong văn bản (lưu bản chữ rút gọn tối đa `10.000 ký tự` vào bảng `attachment_text_cache` theo khóa băm để không bao giờ phải đọc lại lần hai, đồng thời giữ đúng nguyên tắc không tự tải lưu file của khách ra ổ cứng khi chưa bấm tải).
2. **Hai Tầng Trí Tuệ Phân Tích (AI Cloud/Local + Offline Engine):**
   - **Tầng Offline (Luôn chạy tức thì trong `<10ms`, `0` tốn quota, đảm bảo người dùng không có API Key vẫn chạy tốt):**
     - Nhận diện email rác/quảng cáo tự động (`newsletter`, `no-reply`, `unsubscribe`...) để không báo nhầm nhắc việc rác.
     - Bắt câu hỏi, yêu cầu hành động tiếng Việt & tiếng Anh (`vui lòng`, `nhờ anh/chị`, `báo giá`, `gửi giúp`, `xác nhận`, `kiểm tra`, `gấp`, `khẩn`, `please`, `kindly`, `urgent`, `ASAP`, `confirm`, `quotation`, `invoice`, `packing list`, `booking`, `cut-off`, `ETD`, `ETA`, `PO#`...).
     - Bóc tách biểu thức thời gian tương đối & tuyệt đối (`hôm nay`, `ngày mai`, `thứ 2..CN`, `trước 16h`, `15:30`, `DD/MM/YYYY`, `YYYY-MM-DD`, `by tomorrow`, `end of day`) quy đổi ra mốc thời gian thực dựa trên `ReceivedTime` của email.
   - **Tầng AI (Khi người dùng bật Google Gemini API hoặc OpenAI-Compatible API):**
     - Hỗ trợ tự dò và kiểm chứng hạn mức Model Gemini cao nhất gọi được (như `gemini-helium`, `gemini-2.5-flash`...) hoặc bất kỳ cổng OpenAI-compatible nào (`OpenAI`, `Groq`, `OpenRouter`, `Ollama`, `FreeLLMAPI`).
     - Nhận đầu vào gồm: thông tin người gửi/nhận, chiều mail (` đến` hay `đã gửi`), thân mail đã làm sạch chữ ký lặp dài, và bản tóm lược chữ trong file đính kèm `PDF/Excel/Word`.
     - Trả về cấu trúc JSON chuẩn:
       ```json
       {
         "summary": "Tóm tắt 1-2 câu rõ ràng nội dung cốt lõi của mail & file đính kèm",
         "category": "customer_request | quotation_order | shipping_docs | meeting | internal | fyi_newsletter",
         "priority": "urgent | high | normal | low",
         "needs_user_reply": true,
         "expects_their_reply": false,
         "extracted_po_or_refs": ["PO-2026-889"],
         "tasks": [
           {
             "title": "Kiểm tra và xác nhận lịch giao hàng đơn PO-2026-889",
             "task_type": "todo | appointment",
             "due_at_iso": "2026-12-26T16:00:00+07:00",
             "remind_before_minutes": 30,
             "evidence": "Khách ghi trong mail & file lịch tàu: Please confirm ETD before 4PM Dec 26"
           }
         ],
         "suggested_reply": "Bản nháp trả lời lịch sự khớp ngôn ngữ (Việt/Anh) của email khách"
       }
       ```
3. **Bộ Đối Chiếu Hồi Đáp 2 Chiều, Xử Lý Mail `CC` & Đồng Hồ Giờ Hành Chính (`ThreadFollowupTracker`) *(Builder's call)*:**
   - Gom luồng hội thoại (`thread_key`) kết hợp `ConversationTopic` đã chuẩn hóa (bỏ tiền tố `RE:`, `FW:`, `FWD:`, `TR:`, `TL:`) + mã `InternetMessageID / In-Reply-To / References` (nếu có) + `customer_id`.
   - **Quy tắc xử lý Mail `CC` & Đồng nghiệp trả lời thay:**
     - Nếu người dùng chỉ nằm ở ô **`CC`** (không nằm ở `To` trên `my_emails`), mặc định **không** tự bật báo động đỏ `CHƯA TRẢ LỜI` (trừ khi nội dung mail nhắc trực tiếp tên người dùng hoặc người dùng bật công tắc *"Cảnh báo chưa trả lời cho cả mail CC"* trong Cài đặt).
     - Nếu trong luồng hội thoại xuất hiện mail mới hơn do chính người dùng gửi (`direction = 'outbound'`) **hoặc do đồng nghiệp cùng công ty trả lời khách (`direction = 'outbound_teammate'`)**, hệ thống tự động gỡ cảnh báo `CHƯA TRẢ LỜI` và chuyển luồng sang **`ĐÃ PHẢN HỒI`** (ghi chú rõ *"Bạn đã trả lời"* hoặc *"Đồng nghiệp đã phản hồi"*), tuyệt đối không báo động nhầm mail trả lời của đồng nghiệp là mail khách hỏi mới.
   - **Tính hạn SLA theo Giờ Làm Việc Hành Chính:**
     - Mặc định tính ngưỡng cảnh báo `Chưa trả lời (4 giờ)` và `Nhắc Follow-up (24 giờ làm việc)` theo khung **Giờ hành chính (`08:00–17:30, Thứ 2 – Thứ 7`, người dùng chỉnh được giờ/ngày hoặc chuyển sang đếm `24/7`)** để mail về cuối buổi chiều không réo chuông quá hạn giữa đêm hoặc ngày nghỉ.
   - Nếu tin mới nhất trong luồng là **mail người dùng gửi đi (`outbound`)** có câu hỏi/đề nghị xác nhận (`expects_their_reply = true` hoặc người dùng tích nút *"Canh khách phản hồi"*) mà sau ngưỡng `Follow-up` chưa có mail hồi âm từ khách -> tự tạo nhắc việc **`NHẮC HỎI LẠI KHÁCH (FOLLOW-UP)`**.

---

### 5.5. Hệ Thống Nhắc Hẹn Nổi & Đồng Bộ Lịch (`desktop/reminder_popup.py` & `core/scheduler.py`)

- **Bộ lập lịch nền (`ReminderScheduler`):** Chạy mỗi `15 giây`, kiểm tra các mục trong bảng `tasks` có `status IN ('pending', 'snoozed')` và thời điểm nhắc `next_remind_at <= now`.
- **Cửa sổ Popup Nhắc Việc Nổi Trên Windows:**
  - Hiển thị một cửa sổ nhỏ gọn, sắc nét ở góc dưới bên phải màn hình (`Always-on-top`, kích thước `420x250`, không cướp focus gõ phím đột ngột khi người dùng đang đánh máy nhưng nổi rõ trên mọi phần mềm kèm tiếng chuông báo nhẹ qua `winsound`).
  - Cho phép xử lý ngay trên Popup bằng 1 cú nhấp:
    - **`✓ Đã xong`** (đóng nhắc việc, lưu lịch sử hoàn thành)
    - **`⏰ Hoãn 15p` | `1 giờ` | `Sáng mai 08:30`**
    - **`✉ Xem Mail / Mở Reply Outlook`**
  - **Cơ chế Nhắc Bám Đuổi (Anti-Miss Escalation):** Nếu người dùng chỉ tắt tạm Popup mà chưa bấm *Đã xong* hay *Hoãn*, công việc chuyển sang nhãn đỏ **`QUÁ HẠN`** và tự động nhắc lại sau mỗi `30 phút` (cấu hình được trong Cài đặt) để đảm bảo tuyệt đối không quên việc.

---

### 5.6. Trung Tâm Bấm Chọn Tải File, Xuất Mail & Giao Diện Chính (`webapp/`)

Giao diện tiếng Việt hiện đại, trực quan, chia thành các phân khu rõ ràng:

1. **Thanh Trạng Thái & Điều Khiển Nhanh (Top Bar):**
   - Hiển thị nguồn đang kết nối (VD: `Outlook Classic • 2 kho mail` hoặc `IMAP Trực tiếp`), thời điểm đồng bộ gần nhất, nút **`🔄 Quét mail mới ngay`**, ô **`🔎 Tìm kiếm tức thì (Mail, Khách, Mã PO, Nội dung file...)`**, nút **`📊 Tổng hợp hôm nay`**, và **`⚙ Cài đặt / Đổi hộp thư`**.
2. **Cột Trái — Bộ Lọc Chống Sót Việc & Danh Bạ Khách Hàng:**
   - **Nhóm Khẩn & Nhắc Việc:**
     - `🔥 Tổng quan & Việc hôm nay` (kèm huy hiệu số việc quá hạn / sắp tới hạn)
     - `🔴 Chưa trả lời khách` (bộ đếm trực tiếp)
     - `⏳ Chờ khách phản hồi (Follow-up)`
     - `📅 Lịch hẹn & Deadline`
     - `📎 Kho File Đính Kèm (Tất cả khách)`
   - **Danh Sách Khách Hàng (có ô lọc nhanh tên khách):**
     - Liệt kê từng Khách hàng kèm tổng số mail, số việc đang mở và chấm đỏ nếu có mail chưa trả lời; nút `+ Gộp / Sửa quy tắc Khách hàng` và nhóm riêng `🏢 Nội bộ công ty`.
3. **Khung Giữa — Danh Sách Email & Thanh Tác Vụ Hàng Loạt (Manual Batch Download Bar):**
   - Có ô tích chọn từng mail / *Chọn tất cả đang lọc*.
   - Ngay khi tích chọn 1 hoặc nhiều mail, thanh công cụ nổi hiện lên:
     - **`📥 Tải file đính kèm của mail đã chọn`** (mở hộp thoại chọn thư mục lưu trên Windows + tuỳ chọn: *Lưu phẳng vào 1 thư mục* hoặc *Tự chia thư mục con theo `<Tên Khách Hàng>\<YYYY-MM>`* + công tắc *Bỏ qua ảnh chữ ký nhỏ <15KB*).
     - **`💾 Xuất / Tải Mail đã chọn`** (chọn định dạng: **`.msg` gốc Outlook**, **`.eml` chuẩn đa phiên bản**, **`.html` đọc/in nhanh**, hoặc **Xuất bảng tổng hợp ra Excel `.xlsx`**).
     - **`🤖 Quét AI sâu cho các mail đã chọn`** (dùng khi người dùng muốn phân tích AI cho một lô mail cũ trong `Archives`).
4. **Khung Phải — Chi Tiết Mail, File Đính Kèm, Công Việc & Soạn Nháp:**
   - Hiển thị **Khối Tóm Tắt AI / Thông tin trích xuất từ File đính kèm** ở ngay đầu để nắm ý trong 3 giây.
   - Danh sách **File đính kèm của mail** kèm ô tích chọn tay từng file -> nút **`Tải file đã tích chọn`**.
   - Khối **Việc cần làm & Nhắc hẹn của mail này** (cho phép chỉnh sửa giờ nhắc, thêm nhắc việc mới 1-click, hoặc bấm **`📅 Đẩy vào Lịch/Task Outlook`**).
   - Khối **Nháp trả lời gợi ý & Mẫu câu nhanh (Templates)** (cho sửa trực tiếp câu chữ, bấm **`✉ Mở cửa sổ Reply trên Outlook`** điền sẵn nháp hoặc **`📋 Copy nháp`**) bên dưới khung đọc nội dung mail gốc sạch sẽ.

---

### 5.7. Lược Đồ Cơ Sở Dữ Liệu Cục Bộ (`SQLite` — `storage/db.py`) *(Builder's call)*

- `settings` (key-value JSON: khung giờ làm việc hành chính, cửa sổ nạp chi tiết `90 ngày`, cửa sổ quét AI `7 ngày`, `my_emails`, `internal_domains`, âm báo...)
- `accounts` (`id`, `account_name`, `connector_type` [`classic_com|imap_direct|graph_oauth|file_import`], `email_address`, `config_json`, `encrypted_secret_blob`, `enabled`, `created_at`)
- `monitored_folders` (`id`, `account_id`, `connector_type`, `store_id`, `store_name`, `folder_id`, `folder_path`, `folder_role` [`inbox|sent|archive|other`], `enabled`, `last_sync_at`, `sync_cursor`)
- `customers` (`id`, `display_name`, `primary_domain`, `is_vip`, `sla_reply_hours`, `notes`, `color_tag`, `created_at`)
- `customer_rules` (`id`, `customer_id`, `match_type` [`email|domain|subject_keyword`], `match_value`)
- `emails` (`id`, `account_id`, `message_uid` UNIQUE, `connector_type`, `store_id`, `folder_id`, `entry_id`, `internet_msg_id`, `in_reply_to`, `thread_key`, `customer_id`, `direction` [`inbound|outbound|outbound_teammate|internal`], `is_direct_to_me`, `subject`, `sender_name`, `sender_email`, `recipients_json`, `received_at`, `is_unread`, `importance`, `has_attachments`, `real_attachment_count`, `preview_text`, `body_text`, `body_html`, `body_status`, `ai_status`, `ai_summary`, `ai_category`, `ai_priority`, `extracted_refs_json`, `suggested_reply`, `reply_state` [`none|unreplied|replied|teammate_replied|waiting_reply|followed_up`], `raw_meta_json`)
- `attachments` (`id`, `email_id`, `att_index`, `filename`, `ext`, `size_bytes`, `content_id`, `is_inline_noise`, `extracted_text`, `sha256`)
- `tasks` (`id`, `email_id` NULLABLE, `customer_id` NULLABLE, `title`, `description`, `task_type` [`todo|appointment|reply_sla|followup`], `priority`, `due_at`, `remind_at`, `next_remind_at`, `status` [`pending|snoozed|completed|dismissed`], `source` [`ai|offline_rule|sla_tracker|manual`], `synced_to_outlook`, `completed_at`, `created_at`)
- `reply_templates` (`id`, `title`, `language`, `body_template`, `created_at`)
- `emails_fts` (Bảng ảo `FTS5` đồng bộ tìm kiếm toàn văn trên `subject`, `sender_name`, `sender_email`, `body_text`, `ai_summary`, `attachment_names`, `attachment_texts`).

---

## 6. Những Phần Để Người Xây Dựng Tự Quyết Định (Left to Builder)

- Bảng màu giao diện, bố cục CSS chi tiết, bộ biểu tượng SVG và âm thanh chuông nhắc (`winsound` hợp âm nhẹ nhàng, lịch sự nơi công sở).
- Các biểu thức chính quy (Regex) chi tiết trong bộ phân tích thời gian/hành động Offline Tiếng Việt & Tiếng Anh và câu chữ System Prompt gửi cho LLM.
- Cấu trúc bảng chi tiết của file báo cáo xuất Excel `.xlsx` và danh sách các mẫu câu trả lời nhanh (Reply Templates) cài sẵn ban đầu (VD: xác nhận đã nhận đơn, hẹn kiểm tra báo lại, nhắc phản hồi lịch giao hàng bằng song ngữ Việt/Anh).
- Cấu hình file `.spec` của `PyInstaller` để gom gọn toàn bộ tài nguyên tĩnh (`static/`, icon `.ico`) vào thư mục phân phối `dist/OutlookWorkAssistant/`.

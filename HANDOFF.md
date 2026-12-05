# Kế Hoạch Triển Khai (v3.0): Trợ Lý Soạn Thảo AI, Bảo Mật 7 Lớp & Đọc Đa Định Dạng (Giai Đoạn 1 & 2)

## 1. Mục tiêu & Tổng quan kiến trúc

Nâng cấp **PC Đồng Tháp Word Add-in** lên phiên bản **v3.0**, tích hợp trọn vẹn các năng lực cốt lõi của **Giai đoạn 1 & Giai đoạn 2** theo đúng 5 quyết định thiết kế đã thống nhất, đồng thời phát huy thế mạnh vượt trội sẵn có của Add-in (22 biểu mẫu QĐ 739/EVN, 5 khối tổ chức, Danh bạ người ký, Phân cấp N cấp, Tờ trình nội bộ D-Office và thao tác trực tiếp trên tài liệu Word đang mở):

- **Giai đoạn 1 — Lõi Bảo mật 7 lớp, Đa nguồn AI Streaming, Thư viện 12 Mẫu Prompt & Trợ lý Soạn thảo AI 2 cột**:
  1. **Bảo mật Ẩn danh 7 lớp 2 chiều (`js/privacy-shield.js`)**: Mặc định **BẬT** khi gọi Cloud AI cho **cả Soạn thảo AI lẫn Rà soát lỗi Bước 2 & 3** (tự động tắt khi chạy Ollama/vLLM nội bộ LAN để tối ưu tốc độ), có Kiểm toán tiền truyền chống rò rỉ và Giải mã thông minh giữ chuẩn chữ Hoa/Thường tiếng Việt.
  2. **Đa nguồn AI & SSE Streaming (`/api/ai/chat` + `js/ai-gateway.js`)**: Dùng chung ngay **Gemini API Key** và **Ollama** hiện có (hỗ trợ chọn model nhanh/sâu & chạy chữ thời gian thực), đồng thời bổ sung **API tương thích OpenAI** (OpenAI, DeepSeek, OpenRouter, vLLM LAN) qua proxy của `offline-server/server.js`.
  3. **Thư viện ~12 Mẫu Prompt 5 khối & Tri thức Chức năng Nhiệm vụ (`config/mau-prompt.json` + `config/chuc-nang-nhiem-vu.txt`)**: Bao phủ Chuyên môn QĐ 739, Tờ trình nội bộ D-Office, Đảng, Công đoàn, Đoàn Thanh niên, Tổ Thẩm định/Chuyên gia và Điền biểu mẫu; quản lý trực tiếp trên giao diện và dùng chung toàn đơn vị.
  4. **Hộp thoại Trợ lý Soạn thảo AI 2 cột (`ai-composer.html`)**: Mở từ **cả nút lớn trên Ribbon Word lẫn nút nổi bật đầu khung Taskpane**; hỗ trợ 3 cấp độ Tư duy (*Nhanh* / *Pro High 5 bước* / *Ultra thẩm định 2 pha*), Map-Reduce tài liệu dài (`> 24.000` ký tự), Tối ưu Prompt, Tinh chỉnh nhiều vòng, Kho Lịch sử khôi phục 1 chạm, và **đổ thẳng OOXML chuẩn QĐ 739 / NĐ 30 / Đảng / Đoàn / Công đoàn / D-Office vào Word** (1 lần `Ctrl+Z` hoàn tác).

- **Giai đoạn 2 — Đọc Đa Định Dạng (20+ đuôi tệp), OCR Ngoại Tuyến & Chỉnh Sửa / Điền Bảng Tại Chỗ**:
  1. **Bộ đọc đa định dạng trên `offline-server` (`offline-server/doc-extractor.js`)**: Đọc trực tiếp `.docx` (tự vá lỗi ZIP/EOCD), `.doc`, `.rtf`, `.odt`, `.xlsx`, `.xls`, `.csv`, `.tsv`, `.ods`, `.pptx`, `.ppt`, `.txt`, `.md`, `.html`, `.xml`, `.json`, và `.pdf` số hóa (lớp chữ).
  2. **Xử lý PDF scan dấu đỏ & Ảnh chụp bảng biểu**: Kết xuất ảnh từng trang PDF bằng **WinRT `Windows.Data.Pdf`** có sẵn trên Windows 10/11 + chuỗi OCR tự động ưu tiên: *(1) Ollama/vLLM Vision LAN → (2) WinRT OCR `vi` (nếu máy đã cài gói ngôn ngữ `vi`) → (3) Bộ nhận diện tiếng Việt có dấu Offline (`tesseract.js` / `vie` cache cục bộ trong `offline-server`, đảm bảo máy chưa cài gói OCR tiếng Việt của Windows vẫn đọc đủ dấu 100% Offline) → (4) Gemini Vision (chỉ khi người dùng chủ động tắt Lớp 7 bảo mật)*.
  3. **Tương tác vùng chọn & Điền bảng biểu Word tại chỗ**: Bôi đen đoạn văn hoặc bảng biểu ngay trong Word đang mở để **Tinh chỉnh đoạn đang chọn** hoặc **Điền số liệu từ file Excel/PDF đính kèm thẳng vào bảng Word đang mở** (giữ nguyên định dạng, viền bảng và công thức) + **Xuất/Nhập trọn gói Preset `.json`**.

```mermaid
flowchart TB
    subgraph Word["Microsoft Word (Ribbon + Taskpane + Dialog)"]
        R["Ribbon: Nút lớn 'Soạn thảo AI'<br/>+ Taskpane: Nút mở nhanh & Công tắc Bảo mật 7 lớp"]
        DLG["Hộp thoại 2 cột: ai-composer.html<br/>Trái: Tệp đính kèm + Mẫu Prompt + Chỉ đạo<br/>Phải: Xem đẹp / Chỉnh sửa / Biểu mẫu / Phân tích"]
        CHK["Rà soát Bước 2 & 3 (checker-ai.js)"]
        DOC["Tài liệu Word đang mở<br/>Chèn OOXML QĐ 739 / Sửa vùng chọn / Điền bảng tại chỗ"]
    end

    subgraph Shield["Lớp Bảo mật Cục bộ (js/privacy-shield.js)"]
        MASK["Ẩn danh 7 lớp -> 10 thẻ ngữ nghĩa<br/>+ Kiểm toán tiền truyền + Giải mã Hoa/Thường"]
    end

    subgraph LocalSrv["offline-server/server.js (https://localhost:8443)"]
        EXT["/api/docs/extract & /api/docs/ocr<br/>ZIP/XML + Office COM + WinRT PDF + OCR tiếng Việt"]
        PRX["/api/ai/chat (SSE Streaming Proxy)<br/>Gemini / Ollama / OpenAI / DeepSeek / OpenRouter / vLLM"]
        CFG["/api/config/*<br/>mau-prompt.json + chuc-nang-nhiem-vu.txt + Preset .json"]
    end

    R --> DLG
    DLG <--> EXT
    DLG <--> CFG
    DLG --> MASK
    CHK --> MASK
    MASK <--> PRX
    DLG --> DOC
```

---

## 2. Điểm lưu ý kỹ thuật quan trọng (User Review Required)

> [!IMPORTANT]
> **1. Phát hiện thực tế về gói ngôn ngữ OCR trên máy Windows hiện tại**:
> Qua kiểm tra trực tiếp trên máy (`[Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages`), Windows hiện mới chỉ cài gói OCR `en-US` (chưa có `vi-VN`). Nếu chỉ gọi `Windows.Media.Ocr` mặc định sẽ bị mất dấu tiếng Việt. Do đó trong Giai đoạn 2, kế hoạch thiết kế **cơ chế kép**:
> - Dùng `Windows.Data.Pdf` (luôn có sẵn trên mọi máy Windows 10/11) để kết xuất trang PDF scan ra ảnh PNG sắc nét;
> - Nếu máy có `Ollama Vision` hoặc `WinRT vi-VN` thì dùng ngay; nếu chưa có `vi-VN`, hệ thống tự động dùng bộ OCR tiếng Việt dự phòng (kèm nút hướng dẫn 1 dòng PowerShell cài gói `vi-VN` chính chủ Windows nếu muốn tăng tốc gấp 5 lần). Nhờ vậy **100% máy tính đều đọc chuẩn dấu tiếng Việt ngoại tuyến ngay từ lần đầu**.

> [!NOTE]
> **2. Cập nhật Manifest cho nút Ribbon mới**:
> Nút **`✨ Soạn thảo AI`** sẽ được đặt ở **cả trên thanh Ribbon** (`manifest-offline.xml` & `manifest.xml`) **lẫn ngay đầu khung Taskpane** (`taskpane.html`). Các máy đang chạy sẵn chỉ cần bấm Reload Taskpane là thấy ngay nút mới mà chưa cần nạp lại Manifest ngay lập tức.

---

## 3. Chi tiết các thành phần sẽ tạo mới & nâng cấp (Proposed Changes)

### Thành phần 1: Hạ tầng Backend Cục bộ — Proxy Đa Nguồn AI, Đọc Đa Định Dạng & Lưu Cấu Hình

#### [NEW] [doc-extractor.js](file:///d:/Soft/vn-doc-checker-addin/offline-server/doc-extractor.js)
Module Node.js thuần (sử dụng `zlib`, `fs`, `path`, `child_process` sẵn có của Node.js, **không cần cài Python**) xử lý trích xuất văn bản & bảng biểu từ hơn 20 định dạng:
- **Nhóm OpenXML & ODF (`.docx`, `.docm`, `.dotx`, `.xlsx`, `.xlsm`, `.pptx`, `.odt`, `.ods`, `.odp`)**: Bộ đọc ZIP resilient (tự dò ngược `EOCD` `0x06054b50` để cứu các file `.docx` lỗi header từ WPS/eOffice) + giải nén `zlib.inflateRawSync` + chuyển các đoạn văn và bảng biểu sang cấu trúc Markdown sạch (giữ đúng hàng/cột và định dạng ngày tháng Excel).
- **Nhóm Văn bản & Web (`.txt`, `.md`, `.csv`, `.tsv`, `.html`, `.htm`, `.xml`, `.json`, `.rtf`)**: Tự nhận diện bảng mã UTF-8 / UTF-16LE, tách cột CSV/TSV thành bảng Markdown, lọc sạch thẻ HTML/RTF.
- **Nhóm Office cũ (`.doc`, `.xls`, `.ppt`)**: Gọi PowerShell STA ngắn có timeout an toàn qua Word/Excel/PowerPoint COM trên máy để trích xuất trọn vẹn chữ & bảng.
- **Nhóm PDF & Hình ảnh (`.pdf`, `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tif`, `.tiff`)**:
  - Bước 1: Trích lớp chữ số hóa trong PDF (hỗ trợ `FlateDecode` text streams) và kiểm tra mật độ ký tự hợp lệ từng trang (phát hiện PDF scan dấu đỏ hoặc PDF lỗi font CID).
  - Bước 2 (khi trang là scan/ảnh hoặc người dùng bấm ép `OCR`): Gọi PowerShell WinRT `Windows.Data.Pdf.PdfDocument` render trang PDF ra ảnh PNG độ nét cao (`1600px–2400px`) → chạy WinRT `Windows.Media.Ocr` (nếu máy có `vi`) hoặc trả ảnh base64 nội bộ để chạy Ollama Vision / Tesseract tiếng Việt cục bộ.

#### [MODIFY] [server.js](file:///d:/Soft/vn-doc-checker-addin/offline-server/server.js)
Bổ sung các API cục bộ (chỉ cho phép gọi từ `127.0.0.1` / `::1` để bảo mật tuyệt đối):
- `POST /api/ai/chat`: Proxy tổng quát hỗ trợ **cả JSON lẫn SSE Streaming (`text/event-stream`)** cho:
  - `gemini` (`generativelanguage.googleapis.com/v1beta/models/...:streamGenerateContent?alt=sse`)
  - `ollama` (`http://localhost:11434/api/chat` hoặc IP mạng LAN nội bộ)
  - `openai_compat` (OpenAI, DeepSeek, OpenRouter, vLLM nội bộ — chuẩn `/v1/chat/completions`, kèm `GET /api/ai/models` để tải danh sách model từ máy chủ).
- `POST /api/docs/extract`: Nhận danh sách tệp đính kèm (tối đa 35 MB/gói) → trả về văn bản đã trích xuất theo từng tệp/trang, số trang, danh sách bảng biểu và cờ báo các trang cần OCR.
- `POST /api/docs/render-pdf-pages`: Kết xuất trang PDF chỉ định sang ảnh PNG phục vụ xem trực quan PDF và OCR ngoại tuyến.
- Mở rộng `ALLOWED_CONFIG_TEXT_FILES` trong `/api/config/save-text`:
  - `rules` → `config/quy-dinh-noi-bo.txt` (giữ nguyên)
  - `duties` → `config/chuc-nang-nhiem-vu.txt` (mới — Tri thức chức năng nhiệm vụ Phòng/Ban)
  - `prompts` → `config/mau-prompt.json` (mới — Thư viện Mẫu Prompt dùng chung)
  - `history` → `config/lich-su-soan-thao.json` (mới — Kho lịch sử phiên làm việc cục bộ)

---

### Thành phần 2: Lõi Bảo Mật Ẩn Danh 7 Lớp 2 Chiều & Tích Hợp Toàn Hệ Thống

#### [NEW] [privacy-shield.js](file:///d:/Soft/vn-doc-checker-addin/js/privacy-shield.js)
Xây dựng động cơ `PCDT.PrivacyShield` chạy thuần JavaScript với đầy đủ 7 lớp bảo vệ và 10 nhóm thẻ ngữ nghĩa:
- **7 lớp tự động** (bật/tắt từng lớp được):
  1. *Tên tắt & cụm nhân xưng liên quan* (khi đã mã hóa `Nguyễn Văn Nam` → `[DOI_TUONG_01]`, tự ánh xạ `ông Nam`, `anh Nam` vào cùng `[DOI_TUONG_01]`).
  2. *Độ mật, Chuyên án, Vụ việc & Số hồ sơ nội bộ* (`[CHUYEN_AN_01]`, `[HO_SO_MAT_01]`).
  3. *Họ tên cá nhân & năm sinh* (`[DOI_TUONG_01]` — kết hợp thông minh danh sách nhân sự từ `config/danh-ba-nguoi-ky.csv`, tránh mã hóa nhầm tên cơ quan hành chính chung).
  4. *Doanh nghiệp, Nhà thầu, Ngân hàng, Gói thầu/Dự án* (`[TO_CHUC_01]` — giữ nguyên Quốc hiệu, EVN, EVNSPC, tên Luật/Nghị định/Thông tư).
  5. *Địa chỉ chi tiết, Số nhà, Thửa đất, Tọa độ GPS* (`[DIA_DIEM_01]`).
  6. *SĐT, CCCD/CMND, MST, Biển số xe, Số tài khoản, Số tiền nhạy cảm, Email, IP, API Key/Mật khẩu* (`[THONG_TIN_CA_NHAN_01]`, `[PHUONG_TIEN_01]`, `[TAI_CHINH_01]`).
  7. *Chặn gửi Ảnh/PDF gốc lên Cloud AI* (mặc định **BẬT** — bắt buộc trích xuất chữ/OCR cục bộ rồi mã hóa văn bản trước khi gửi).
- **Đánh dấu thủ công**: Hỗ trợ bôi đen cụm từ bất kỳ → gắn vào 1 trong 10 nhóm thẻ (`[DOI_TUONG]`, `[THOI_GIAN]`, `[DIA_DIEM]`, `[THONG_TIN_CA_NHAN]`, `[TO_CHUC]`, `[CHUYEN_AN]`, `[HO_SO_MAT]`, `[PHUONG_TIEN]`, `[TAI_CHINH]`, `[DU_LIEU_MAT]`).
- **Kiểm toán tiền truyền (`auditPayload`)**: Quét kiểm tra gói tin ngay trước khi gửi Cloud AI để đảm bảo không sót SĐT, CCCD 12 số, STK hay khóa bí mật.
- **Giải mã thông minh theo ngữ cảnh Hoa/Thường (`unmaskSmart`)**: Nếu thẻ nằm trong dòng tiêu đề IN HOA (VD: `QUYẾT ĐỊNH VỀ GÓI THẦU [TO_CHUC_01]`) thì tự khôi phục dạng IN HOA; nếu nằm giữa câu thường thì khôi phục đúng chuẩn chữ hoa/thường gốc.
- **Tự động theo nguồn AI**: Mặc định **BẬT** khi `provider` là `gemini` hoặc `openai_compat`, và tự động bỏ qua khi `provider === "ollama"` (hoặc địa chỉ LAN nội bộ `127.0.0.1` / `192.168.x.x` / `10.x.x.x`), kèm công tắc ghi đè 1 chạm ở Footer.

#### [MODIFY] [checker-ai.js](file:///d:/Soft/vn-doc-checker-addin/js/checker-ai.js)
- Tích hợp `PCDT.PrivacyShield` trực tiếp vào `callActiveAiJson`, `runStep2Spelling` và `runStep3FormatAndValidity`:
  - Trước khi gửi văn bản lên Cloud AI: tạo phiên ánh xạ `sessionMap`, mã hóa `documentText` (giúp Bước 2 Chính tả **không bao giờ bắt nhầm tên riêng/mã số là lỗi chính tả!**).
  - Khi nhận mảng JSON `issues` trả về: tự động gọi `unmaskSmart` trên cả `quote`, `issue`, `suggestion` và `replacement` để chức năng tìm kiếm & tô vàng/gắn Comment trên Word khớp chính xác 100% từng ký tự gốc trong tài liệu!

---

### Thành phần 3: Dữ Liệu Tri Thức Đơn Vị, Thư Viện 12 Mẫu Prompt & Động Cơ Tư Duy AI 3 Cấp

#### [NEW] [chuc-nang-nhiem-vu.txt](file:///d:/Soft/vn-doc-checker-addin/config/chuc-nang-nhiem-vu.txt)
Tệp tri thức mặc định tóm tắt chức năng, nhiệm vụ tham mưu chính của 12 Phòng/Ban & các Đơn vị trực thuộc tại Công ty Điện lực Đồng Tháp (`VP`, `TCNS`, `KHVT`, `TCKT`, `ĐT`, `KT`, `KD`, `AT`, `ĐĐ`, `KTTTPC`, `VTCNTT/KHCN&CĐS`, `QLDA`, các Điện lực/Xí nghiệp) — người dùng có thể sửa trực tiếp hoặc nạp từ file `.docx`/`.txt` Quyết định quy định chức năng nhiệm vụ thực tế của Công ty.

#### [NEW] [mau-prompt.json](file:///d:/Soft/vn-doc-checker-addin/config/mau-prompt.json)
Đóng gói sẵn **12 Mẫu Prompt tham mưu chuyên sâu** gắn chặt với 5 khối tổ chức của PC Đồng Tháp:
1. `[Chuyên môn]` Kế hoạch triển khai văn bản chỉ đạo cấp trên (`/KH-PCĐT` hoặc `/KH-...`)
2. `[Chuyên môn]` Báo cáo kết quả công tác định kỳ / chuyên đề (`/BC-PCĐT`)
3. `[Chuyên môn]` Tờ trình đề xuất chủ trương / phương án / kinh phí (`/TTr-PCĐT`)
4. `[Chuyên môn]` Công văn tham mưu / hướng dẫn / phúc đáp (`/PCĐT-...`)
5. `[Chuyên môn]` Quyết định ban hành Quy định / Kế hoạch / Thành lập Tổ (`/QĐ-PCĐT`)
6. `[Nội bộ D-Office]` Tờ trình / Báo cáo nội bộ Phòng/Ban trình Ban Giám đốc (`/...` — khớp chuẩn BM20–BM23)
7. `[Tổ trực thuộc]` Báo cáo thẩm định / Báo cáo đánh giá của Tổ Thẩm định, Tổ Chuyên gia
8. `[Biểu mẫu]` Tổng hợp số liệu đa tệp & Điền bảng biểu mẫu Word
9. `[Đảng]` Nghị quyết của Đảng ủy / Chi bộ (`-NQ/ĐU`)
10. `[Đảng]` Kế hoạch triển khai Nghị quyết / Chỉ thị của Đảng (`-KH/ĐU`)
11. `[Đảng]` Báo cáo sơ kết / tổng kết / kiểm điểm công tác Đảng (`-BC/ĐU`)
12. `[Đoàn thể]` Kế hoạch / Báo cáo phong trào Công đoàn & Đoàn Thanh niên

#### [NEW] [ai-composer-engine.js](file:///d:/Soft/vn-doc-checker-addin/js/ai-composer-engine.js)
Động cơ điều phối AI trung tâm cho cả Soạn thảo, Tinh chỉnh & Điền bảng:
- **Kết nối đa nguồn Streaming (`streamAiCompletion`)**: Chuẩn hóa luồng SSE cho Gemini (`gemini-2.5-flash`, `gemini-2.5-pro`...), Ollama LAN và OpenAI-compatible (OpenAI, DeepSeek, OpenRouter, vLLM), có nút **Dừng (`AbortController`)** giữ nguyên phần đã viết.
- **3 cấp độ Tư duy**:
  - `fast`: 1 lượt trực tiếp, kiểm soát chống bịa số liệu.
  - `pro` *(Mặc định khuyên dùng)*: Pha 1 phân tích 5 bước (bóc dữ kiện cứng → ma trận nhiệm vụ 7 cột → lập lịch tiến độ ngược → đề cương → soát điểm mù, nhiệt độ `0.1`) → Pha 2 soạn thảo toàn văn bám sát đề cương (nhiệt độ `0.2`).
  - `ultra`: Chạy `pro` + Pha 3A thẩm định phản biện độc lập (đối chiếu chéo từng con số/mốc hạn với văn bản đính kèm) → Pha 3B tự hiệu đính bản cuối nếu phát hiện lệch.
- **Map-Reduce tài liệu dài & Chống cắt cụt / lặp dòng**:
  - Khi tổng văn bản đính kèm `> 24.000` ký tự: tự chia theo ranh giới `Tệp → Trang → Đoạn` (bảo toàn nguyên vẹn thẻ `[...]`), tóm lược dữ kiện cứng từng phần rồi hợp nhất trước khi soạn thảo.
  - Tự phát hiện phản hồi bị cắt giữa chừng để nối tiếp liền mạch và ngắt vòng lặp câu thời gian thực.
- **Tối ưu Prompt (`optimizeUserDirective`)**: Mở rộng vài gạch đầu dòng chỉ đạo ngắn thành yêu cầu tham mưu chặt chẽ dựa trên `chuc-nang-nhiem-vu.txt` và tài liệu đính kèm.
- **Parser Markdown Hành chính → OOXML chuẩn PCĐT (`buildComposerOoxml`)**:
  - Kết hợp trực tiếp với `PCDT.buildHeaderTableXml`, `PCDT.buildSignatureTableXml`, `PCDT.buildMultiApprovalXml` của [template-builder.js](file:///d:/Soft/vn-doc-checker-addin/js/template-builder.js) để sinh trọn vẹn Quốc hiệu, Cơ quan (tự tách dòng cấp trên / 1 dòng cấp ban hành), Tên loại + Trích yếu, phần Căn cứ (kèm tùy chọn 3 căn cứ CV 9975 cho Quyết định), mục `I / 1 / a`, **bảng biểu OpenXML tự căn cột & lặp tiêu đề trang sau**, khối chữ ký (Ban Giám đốc / Phòng đồng trình / 2 kiểu Tổ Thẩm định & Tổ Chuyên gia) và khung phê duyệt D-Office!

---

### Thành phần 4: Giao Diện Hộp Thoại Trợ Lý Soạn Thảo AI 2 Cột & Thao Tác Tại Chỗ Trên Word

#### [NEW] [ai-composer.html](file:///d:/Soft/vn-doc-checker-addin/ai-composer.html)
#### [NEW] [ai-composer.js](file:///d:/Soft/vn-doc-checker-addin/js/ai-composer.js)
Giao diện hộp thoại 2 cột hiện đại (mở ở kích thước `90% × 88%` màn hình, có thanh kéo chia cột ở giữa, chống mất dữ liệu khi bấm `ESC`/Đóng):
- **Thanh Header**: Chọn nhanh **Đơn vị / Khối ban hành** (đồng bộ từ ⭐ Phòng của tôi), nút `Phiên mới (Ctrl+N)`, `Mẫu thử`, `Kho Lịch sử`, `Quản lý Mẫu Prompt`, `Kết nối AI`.
- **Cột Trái (Nguồn đầu vào & Chỉ đạo)**:
  - 3 chế độ làm việc (Segmented Tabs):
    1. `📄 Soạn văn bản theo mẫu` (chọn 1 trong 5 Khối tổ chức + Mẫu Prompt + Thành phần ký/D-Office + tùy chọn file `.docx` mẫu văn phong).
    2. `✨ Sửa vùng chọn / Điền bảng trong Word` (tự động đọc đoạn văn hoặc bảng biểu người dùng đang bôi đen trong Word đang mở!).
    3. `💬 Trao đổi & Phân tích tự do` (tóm tắt hồ sơ dài, đối chiếu 2 văn bản, phân tích bảng số liệu Excel, dịch thuật — vẫn giữ tri thức PCĐT & Bảo mật 7 lớp).
  - **Khung Đính kèm đa tệp**: Chọn nhiều tệp hoặc Kéo & Thả (`.pdf`, `.docx`, `.doc`, `.xlsx`, `.xls`, `.pptx`, `.csv`, `.txt`, Ảnh...); có thẻ `Xem văn bản trích xuất` và `Xem trang PDF` (zoom + nút ép `OCR` từng tệp).
  - **Ô Yêu cầu chỉ đạo bổ sung**: Kèm nút `🛡️ Đánh dấu mã hóa` (bôi đen từ nhạy cảm gán vào 10 thẻ), nút `✨ Tối ưu Prompt`, bộ chọn **3 cấp độ Tư duy** và nút **`🚀 Thực hiện AI`** (kèm nút `⏹ Dừng` khi đang stream).
- **Cột Phải (Dự thảo, Biểu mẫu & Kết xuất trực tiếp sang Word)**:
  - 4 thẻ hiển thị:
    1. `Xem đẹp`: Hiển thị trực quan chuẩn thể thức 2 cột Quốc hiệu/Cơ quan, bảng biểu, chữ ký & phê duyệt D-Office.
    2. `Chỉnh sửa`: Khung Markdown sạch để sửa tay nhanh câu chữ/con số trước khi chèn.
    3. `Biểu mẫu`: Xem trước kế hoạch điền từng ô dữ liệu vào bảng đang chọn trong Word (kèm cảnh báo kiểm toán số liệu).
    4. `Phân tích & Bảo mật`: Xem toàn bộ Hồ sơ Tư duy 5 bước, kết quả Thẩm định 2 pha và bảng đối chiếu các thẻ đã ẩn danh/giải mã.
  - Khung chỉnh nhanh thể thức (Số/Ký hiệu, Địa danh, Ngày tháng, Người ký/Tổ ký, Nơi nhận) + Thanh **Tinh chỉnh nhiều vòng cùng AI** (`Enter` để yêu cầu sửa tiếp).
  - Nhóm nút hành động xuất sang Word:
    - **`📥 Chèn văn bản chuẩn vào Word`** (chèn trọn vẹn OOXML chuẩn QĐ 739 / NĐ 30 / Đảng / Đoàn / Công đoàn / D-Office).
    - **`🔄 Thay thế vùng đang chọn`** / **`📊 Điền vào bảng đang chọn trong Word`** (giữ nguyên định dạng gốc).
- **Thanh Footer**: Tiến trình AI theo thời gian thực + đồng hồ giây, trạng thái nguồn AI/Model, công tắc nhanh **`🛡️ Bảo mật 7 lớp: BẬT/TẮT`**.

---

### Thành phần 5: Nâng Cấp Cài Đặt Hệ Thống, Thanh Ribbon & Khung Taskpane

#### [MODIFY] [system-settings.html](file:///d:/Soft/vn-doc-checker-addin/system-settings.html)
#### [MODIFY] [system-settings.js](file:///d:/Soft/vn-doc-checker-addin/js/system-settings.js)
- **Tab 4 (`Động cơ AI & API Key`)**:
  - Thêm lựa chọn nhà cung cấp **`🌐 API Tương thích OpenAI (OpenAI / DeepSeek / OpenRouter / vLLM LAN)`** gồm: `Gateway URL`, `API Key`, ô nhập/chọn `Model ID` + nút `🔄 Tải DS mô hình` & `✔️ Kiểm tra kết nối`.
  - Ở mục **Gemini Online**: thêm ô chọn model ưu tiên khi soạn thảo (`gemini-2.5-flash` / `gemini-2.5-pro` hoặc tự nhập) bên cạnh cơ chế dự phòng tự động.
- **Tab 5 (`Quy định, Tri thức & Bảo mật AI`)**:
  - Bổ sung thẻ **Chức năng, nhiệm vụ các Phòng/Ban (`config/chuc-nang-nhiem-vu.txt`)** hỗ trợ gõ trực tiếp hoặc bấm `📥 Nạp từ file .docx / .pdf / .txt`.
  - Bổ sung thẻ **Quản lý Thư viện Mẫu Prompt (`config/mau-prompt.json`)**: Thêm, Sửa, Xóa (có xác nhận), Tối ưu bằng AI, Khôi phục 12 mẫu mặc định.
  - Bổ sung thẻ **Cấu hình Bảo mật Ẩn danh 7 lớp** (tích chọn từng lớp 1–7 + ô kiểm thử trực tiếp xem trước chuỗi mã hóa & chuỗi giải mã).
  - Bổ sung 2 nút dưới chân cửa sổ: **`📤 Xuất Preset (.json)`** và **`📥 Nhập Preset (.json)`** sao lưu/khôi phục trọn gói cấu hình đơn vị, danh mục, mẫu prompt, tri thức và từ điển.

#### [MODIFY] [taskpane.html](file:///d:/Soft/vn-doc-checker-addin/taskpane.html)
#### [MODIFY] [app.js](file:///d:/Soft/vn-doc-checker-addin/js/app.js)
#### [MODIFY] [ribbon-commands.js](file:///d:/Soft/vn-doc-checker-addin/js/ribbon-commands.js)
#### [MODIFY] [commands.html](file:///d:/Soft/vn-doc-checker-addin/commands.html)
#### [MODIFY] [manifest-offline.xml](file:///d:/Soft/vn-doc-checker-addin/manifest-offline.xml)
#### [MODIFY] [manifest.xml](file:///d:/Soft/vn-doc-checker-addin/manifest.xml)
- Trên **Ribbon** (Nhóm 4 `Kiểm tra & AI`): Thêm nút lớn **`Soạn thảo AI`** (`cmdOpenAiComposer`) ngay cạnh menu `Kiểm tra AI ▾` (tạo bộ icon chuẩn `16/32/80px` đồng bộ phong cách hiện tại).
- Trên **Taskpane**: Thêm thanh mở nhanh **`✨ Trợ lý Soạn thảo AI & Điền biểu mẫu`** kèm huy hiệu trạng thái **`🛡️ Ẩn danh 7 lớp`** ngay phía trên khu vực điều khiển chính.
- Xử lý trọn vẹn các thông điệp từ `ai-composer.html` gửi về (`INSERT_COMPOSED_DOC`, `REPLACE_SELECTION_OOXML`, `FILL_WORD_TABLE_IN_PLACE`, `OPEN_SYSTEM_SETTINGS`) cả khi mở từ Ribbon lẫn mở từ Taskpane.
- Nâng mã phiên bản cache lên `?v=36` đồng bộ trên toàn bộ tệp HTML/JS.

---

## 4. Kế hoạch kiểm chứng (Verification Plan)

### 4.1. Kiểm thử tự động (Automated Tests)
1. **Kiểm tra cú pháp toàn bộ mã nguồn**:
   ```powershell
   Get-ChildItem -Path "js\*.js","offline-server\*.js" | ForEach-Object { node --check $_.FullName }
   ```
2. **Bộ kiểm thử tích hợp v3.0 (`verify-v30.js`)**:
   - Kiểm tra **DOM ID Parity = 0 thiếu** trên tất cả 6 cặp HTML ↔ JS (bao gồm `ai-composer.html <-> js/ai-composer.js` và `system-settings.html <-> js/system-settings.js`).
   - Kiểm tra **Export Parity (`PCDT.*`) = 0 thiếu** và **Manifest & Icon Parity = 0 thiếu** trên cả `manifest-offline.xml` và `manifest.xml` (đầy đủ 36 hàm Ribbon & toàn bộ tệp icon PNG).
   - **Unit Test `PrivacyShield`**: Kiểm tra đủ 7 lớp mã hóa (tên người + tên tắt `ông Nam`, SĐT, CCCD 12 số, STK, địa chỉ, gói thầu; giữ nguyên Quốc hiệu & tên Luật), kiểm toán tiền truyền chặn rò rỉ, giải mã giữ đúng chữ IN HOA trong tiêu đề & chữ thường trong thân câu, và tích hợp vào `checker-ai.js` khôi phục đúng `quote`/`replacement`.
   - **Unit Test `doc-extractor.js`**: Kiểm tra trích xuất thực tế tệp `.docx` (`VanBanMau_ChuanND30.docx`), tệp `.xlsx`/`.csv`, `.txt`/`.html`, vá lỗi EOCD ZIP và trích xuất lớp chữ PDF.
   - **Unit Test `ai-composer-engine.js`**: Kiểm tra nạp 12 Mẫu Prompt mặc định, cắt đoạn Map-Reduce không làm vỡ thẻ `[DOI_TUONG_01]`, chống lặp dòng và sinh OOXML cân bằng thẻ `<w:tbl>/<w:tr>/<w:tc>/<w:p>` chuẩn QĐ 739/EVN.
3. **Kiểm thử HTTPS & API thực tế (`smoke-v30.js`)**:
   - Kiểm tra toàn bộ URL tĩnh (`?v=36`), các API mới `/api/docs/extract`, `/api/config/save-text` (`duties`, `prompts`, `history`) và `/api/ai/chat` trên máy chủ HTTPS cục bộ `https://localhost:8443`.

### 4.2. Kiểm thử thực tế trên Microsoft Word (Manual Verification)
1. Mở Word → kiểm tra mở hộp thoại **Trợ lý Soạn thảo AI** từ nút đầu Taskpane (và nút trên Ribbon), kiểm tra kéo thả đính kèm 1 tệp Công văn/Kế hoạch (`.docx`/`.pdf`) + 1 bảng số liệu (`.xlsx`/`.csv`).
2. Kiểm tra bật **Bảo mật 7 lớp**, xem trước bảng thẻ ẩn danh (`[DOI_TUONG_01]`, `[TAI_CHINH_01]`...), chạy soạn thảo với **Gemini API Key** hiện có ở chế độ *Suy nghĩ kỹ (Pro High)*, kiểm tra chữ chạy Streaming và bấm **Chèn vào Word** (kiểm tra bố cục Quốc hiệu, Cơ quan, Bảng biểu, Chữ ký PCĐT và `Ctrl+Z` 1 lần hoàn tác).
3. Bôi đen 1 bảng trống trong Word → mở chế độ **Điền bảng trong Word** kèm file số liệu → kiểm tra dữ liệu đổ đúng ô giữ nguyên định dạng bảng.

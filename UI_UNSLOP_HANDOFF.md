# ĐẶC TẢ NÂNG CẤP GIAO DIỆN & RIBBON (CHUẨN UNSLOP / FLUENT UI 2)
**Dự án:** Rà soát & Soạn thảo văn bản Offline (PC Đồng Tháp Word Add-in)

---

## 0. NGUYÊN TẮC BẮT BUỘC (DO NO HARM)
1. **Bảo toàn 100% logic JavaScript:** TUYỆT ĐỐI KHÔNG xóa, đổi tên hoặc thay đổi bất kỳ `id`, `name`, `data-*`, `value`, `onclick` hay class nào đang được file `.js` tham chiếu.
2. **Hoạt động 100% Offline:** Không nhúng CDN ngoài (Google Fonts, Lucide CDN...). Dùng System Font Stack (`"Segoe UI", -apple-system, sans-serif`) và nhúng trực tiếp Inline SVG cho toàn bộ icon giao diện.
3. **Quy tắc CẤM (Anti-AI-Slop):**
   - **CẤM Emoji** (⚡, ✨, 🧠, 💾, 🗑️, 📄, 🛡️...) trong nút bấm, tab, tiêu đề. Thay bằng Inline SVG đơn sắc (`15px`, `stroke-width="1.75"`, `stroke="currentColor"`).
   - **CẤM Gradient tím, nút màu đen đặc, nút xanh lá đậm** tranh chấp màu chủ đạo.
   - **CẤM lồng khung (Box-in-Box):** Không bọc viền con bên trong thẻ đã có viền; dùng khoảng trắng (`gap: 12px`) và đường kẻ ngang mảnh `1px solid #E2E8F0` để phân tách.

---

## 1. HỆ THỐNG DESIGN TOKENS (`css/unslop-theme.css`)
Tạo file CSS dùng chung `css/unslop-theme.css` và nhúng vào tất cả các trang HTML:

```css
:root {
  --bg-app: #F8FAFC;
  --bg-surface: #FFFFFF;
  --bg-subtle: #F1F5F9;
  --border-subtle: #E2E8F0;
  --border-strong: #CBD5E1;
  --text-primary: #0F172A;
  --text-secondary: #475569;
  --text-muted: #64748B;
  --primary: #0F6CBD;        /* Màu chủ đạo duy nhất (Xanh Office/EVN) */
  --primary-hover: #115EA3;
  --primary-soft: #EBF3FC;
  --primary-border: #B4D6FA;
  --danger: #C4314B;         /* Chỉ dùng cho nút Xóa */
  --success: #107C10;
  --radius-sm: 4px;
  --radius-md: 6px;
  --radius-lg: 8px;
}
```
- **Phân cấp nút bấm:** Mỗi màn hình chỉ có 1 nút `Primary` (`--primary`) cho hành động chính; nút phụ dùng `Secondary` (nền trắng, viền `--border-subtle`) hoặc `Ghost` (không viền).

---

## 2. REFACTOR GIAO DIỆN 3 MÀN HÌNH

### A. Thanh bên Word (Taskpane)
- **Header gọn 1 dòng:** Tên `PC Đồng Tháp` + badge phẳng `v3.0`, bên phải là 1 chấm trạng thái nhỏ (`Online` / `Offline`).
- **Nút mở Trợ lý AI:** Bỏ nền tím gradient. Đổi sang nền `--primary-soft`, chữ `--primary`, viền `1px solid --primary-border`, kèm icon SVG mảnh.
- **Nhóm 10 tùy chọn chuẩn hóa:** Chuyển sang lưới **2 cột phẳng** (`grid-template-columns: 1fr 1fr; gap: 6px 8px;`), bỏ số thứ tự `1., 2., 3...` ở đầu nhãn.
- **Sticky Footer:** 1 nút chính full-width `Chuẩn hóa toàn văn bản (N)` màu `--primary`; hàng dưới là 3 nút `Secondary` đều nhau (`Vùng chọn`, `Soát thể thức`, `Làm sạch AI`).

### B. Trợ lý Soạn thảo AI (`ai-composer.html`)
- **Top Header:** Giữ dropdown chọn khối công tác, nút `+ Phiên mới` (`Secondary`) và nút icon `Cài đặt`.
- **Cột trái (42%):** Văn bản mẫu văn phong & Tài liệu nguồn đính kèm dạng Accordion gọn, nút `Thực hiện AI` màu `--primary`, cảnh báo bảo mật 1 dòng chữ xám mảnh `11px`.
- **Cột phải (58%):** Khối `Thể thức & Cấu trúc khi chèn Word` mặc định thu gọn 1 dòng, khung xem trước trang giấy A4 trắng sạch (`border: 1px solid #E2E8F0; box-shadow: 0 1px 4px rgba(15,23,42,0.06)`), nút chèn chính màu `--primary`.

### C. Cài đặt Hệ thống (`system-settings.html`)
- **Sidebar trái:** Đổi trạng thái active thành nền `--primary-soft`, chữ `--primary`, thanh chỉ thị dọc `3px solid --primary` bên trái. Tách riêng mục **Giao diện & Hiển thị** ra khỏi **Hồ sơ người dùng**.
- **Tab Quy định & Từ điển:** 4 Sub-tabs ngang (`Quy định nội bộ` | `Từ điển Offline` | `Danh sách bỏ qua` | `Chức năng nhiệm vụ`), ô nhập quy định font monospace `Consolas, monospace`.

---

## 3. BỘ ICON FLUENT DUAL-TONE (`assets/icons-svg/`)
- Thư mục `assets/icons-svg/` chứa 7 icon SVG (`viewBox="0 0 32 32"`, `stroke-width="1.75"`, `stroke-linecap="round"`, nền trong suốt) với 2 màu `#334155` và `#0F6CBD`, kèm script xuất PNG `16/32/80px`.

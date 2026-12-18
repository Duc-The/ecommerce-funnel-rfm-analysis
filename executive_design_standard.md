## Executive BI Design Standard (Stripe / Data Goblins / IBCS)

Nguồn: data-goblin/power-bi-agentic-development (pbi-report-design, svg-visuals, modifying-theme-json), MattRudy/PowerBI-ThemeTemplates, Microsoft Learn (New card format settings), Anthropic "Improving frontend design through skills".

### 1. Grid & Padding
- Canvas 1920x1080. Lề ngoài 24px, khe giữa visual 16–20px, mọi khe bằng nhau.
- Tính grid từ kích thước trang: cột = (1920 − 2·24 − (n−1)·gap)/n. Toạ độ X/Y/W/H là số nguyên, đặt bằng Format > General > Properties, không kéo tay.
- Bố cục Z: header band → hàng KPI (4–6 KPI) → visual chính bên trái → chi tiết / slicer bên phải.
- Tối đa 12–15 visual, ≤3 slicer mỗi trang. Padding trong visual 12/16px.

### 2. Bảng màu tiết chế có chiều sâu
- Một màu chủ đạo (accent #1D4ED8) + thang slate trung tính (#0F172A, #334155, #475569, #94A3B8, #CBD5E1, #E2E8F0, #F3F5F9).
- Accent bão hoà chỉ dùng cho điểm cần chú ý (category nổi bật, giá trị đang chọn). Còn lại xám slate.
- Màu ngữ nghĩa cố định: good #15803D, neutral #B45309, bad #B91C1C. Không dùng đỏ/xanh lá để trang trí. Không dựa vào màu đơn lẻ để truyền thông tin.
- Chiều sâu tạo bằng lớp nền (page #F3F5F9, card #FFFFFF, viền 1px #E2E8F0, radius 8), không dùng drop shadow, không gradient tím, không cầu vồng.
- Mọi màu lấy từ theme; tránh hex inline trong visual. Contrast chữ ≥ 4.5:1.

### 3. Typography
- Một họ font: Segoe UI / Segoe UI Semibold. Thang chữ nhỏ: KPI 28, tiêu đề visual 14, header 12, nhãn 10–11. Tối thiểu 10pt.
- Thứ bậc bằng cỡ + độ đậm, không bằng màu. Tiêu đề visual là câu nói insight / câu hỏi, không phải tên field thô. Tắt subtitle thừa.

### 4. KPI = New Card visual (cardVisual)
- Một cardVisual chứa nhiều measure thay vì nhiều card rời ("wall of cards").
- Accent bar: Cards > Accent bar, 4px, cùng một màu accent (hoặc màu ngữ nghĩa khi KPI có mục tiêu).
- Reference labels: Apply settings to → từng card → thêm measure phụ (tỷ lệ, so kỳ trước, so mục tiêu). Layout dạng ngang, tắt nền reference label, nhãn 10–11pt màu #475569.
- Giá trị làm tròn (K/M, 1 chữ số thập phân với %). Nhãn card ngắn, không emoji.

### 5. Icon vector bằng DAX SVG measure (thay emoji)
- Measure trả về chuỗi `data:image/svg+xml;utf8,<svg ...>`; thuộc tính SVG dùng nháy đơn, có viewBox. Đặt Data category = Image URL, gom vào display folder "Icons".
- Phong cách outline (Lucide), stroke 1.75, màu accent trên nền ô vuông bo góc #EFF6FF — đồng nhất mọi icon.
- Gắn vào New card: Callout > Apply settings to card > Image = On > Image type "Select from data" > measure icon, kích thước 36–40px.
- Nếu `#` không render, đổi sang `data:image/svg+xml,` và mã hoá `#` thành `%23`. Giới hạn 32K ký tự.

### 6. Biểu đồ
- Bar sort giảm dần, data label thay cho trục giá trị, bỏ gridline dọc. Một màu xám + accent cho điểm nhấn.
- Funnel: thang một sắc độ (đậm → nhạt), không đa màu.
- Tránh dual y-axis khi có thể; nếu dùng combo thì cột xám, line accent.
- Matrix: chỉ kẻ ngang mảnh #F1F5F9, không banding đậm, header Semibold màu #475569.

### 7. Chữ ký thiết kế (signature)
- Chọn một tone (restrained/corporate) + 1–2 yếu tố chữ ký lặp lại mọi trang: header band Navy #0F172A cao 64–76px, chữ trắng Semibold, không emoji.

### 8. Anti-AI-slop checklist
- Không emoji làm icon. Không drop shadow + gradient + bo góc lớn cùng lúc. Không bảng màu "đều đều nhạt nhẽo" hay tím-gradient.
- Không tiêu đề là tên field thô, không subtitle thừa, không theme mặc định.
- Sau khi đổi theme: xoá override cũ (Reset to default) để theme thắng.

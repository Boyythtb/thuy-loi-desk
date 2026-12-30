# DESIGN SYSTEM — ThủyLợi Desk (Xây dựng & Thủy lợi)

## 1. Bản sắc & Tinh thần thị giác
Lấy cảm hứng từ **bàn vẽ kỹ thuật giấy can ấm của kỹ sư thủy lợi**, kết hợp độ rõ ràng, thân thiện và chữ to dễ đọc cho phụ huynh sử dụng hàng ngày.

## 2. Bảng màu (Anti-Templatization — KHÔNG trắng-xanh tím)
- **Nền chính (Drafting Paper):** `#F4F0E6` (giấy ngà ấm, có lưới blueprint mảnh mờ)
- **Bề mặt (Surface):** `#FFFDF8` (trắng kem ấm)
- **Bề mặt kính mờ (Liquid Glass):** `rgba(255, 253, 248, 0.78)` + `backdrop-filter: blur(16px)`
- **Màu chính (Hydro Teal / Nước kênh sâu):** `#0F5C6E` (hover `#0B4857`, soft `#E1F0F3`)
- **Màu nhấn (Safety Amber / Đồng thau đo đạc):** `#C87D20` (hover `#A96715`, soft `#FBF0DD`)
- **Màu phụ trợ (Concrete Slate & Forest Moss):**
  - Chữ chính: `#1B2A2F`
  - Chữ phụ: `#4E6268`
  - Hoàn thành / Tốt: `#256D4C`
  - Cảnh báo / Khẩn: `#B43E2D`
  - Viền kỹ thuật: `#D7CFC0`

## 3. Typography
- **Font UI:** `Be Vietnam Pro` (rõ dấu tiếng Việt, dễ đọc ở mọi độ tuổi)
- **Font số liệu / công thức:** `JetBrains Mono`

## 4. Nút bấm & Vi tương tác
- **Nút chính (Tactile 3D Brass/Hydro):** Viền dưới dày tạo khối nổi cơ học, khi nhấn lún `translateY(2px)`, hiệu ứng shimmer nhẹ khi hover.
- **Chuyển động:** Spring physics (Framer Motion), Scale tap `0.97` -> bounce nhẹ.
- **Phản hồi:** Toast notification tiếng Việt + hộp thoại xác nhận cho các thao tác xóa.

## 5. Khả năng mở rộng (Plugin Architecture)
Mỗi tính năng là một module độc lập khai báo trong `src/data/modules.ts`, giúp bổ sung các module chuyên sâu (thủy lực kênh mương, khối lượng đào đắp, dự toán, nghiệm thu...) chỉ trong vài phút.

# Bản tin bóng đá mỗi ngày

Chương trình này tự xem các trận bóng trên Hyperliquid, ước tính tỷ lệ thắng / hòa / thua từ số liệu trận đấu (bàn thắng kỳ vọng, phong độ, sân nhà, lực lượng), rồi gửi bản tin tiếng Việt qua Telegram.

Đây là bản tin để theo dõi, không phải lệnh mua và không cam kết thắng.

Bản tin sáng gửi lúc 10:00 giờ Việt Nam. Bản cập nhật tối gửi lúc 18:00 giờ Việt Nam, chỉ những ngày đã có trận trong bản tin sáng.

## Cách bật (3 bước)

### 1. Tạo bot Telegram và lấy 2 mã

1. Mở Telegram, tìm `@BotFather`, bấm **Bắt đầu**, gửi lệnh `/newbot`.
2. Đặt tên bot theo hướng dẫn. BotFather trả về một mã dài. Đó là `TELEGRAM_BOT_TOKEN`. Hãy giữ kín mã này.
3. Mở chat với bot vừa tạo, bấm **Bắt đầu** và gửi một tin nhắn bất kỳ (ví dụ `xin chào`).
4. Tìm `@userinfobot`, bấm **Bắt đầu**. Bot này trả về một số. Đó là `TELEGRAM_CHAT_ID`.

### 2. Đưa 2 mã vào GitHub

1. Mở repo này trên GitHub.
2. Vào **Settings → Secrets and variables → Actions**.
3. Bấm **New repository secret** hai lần:
   - Tên `TELEGRAM_BOT_TOKEN`, dán mã bot.
   - Tên `TELEGRAM_CHAT_ID`, dán số chat.

Không viết hai mã này vào file code.

### 3. Chạy thử ngay

1. Mở tab **Actions**.
2. Chọn **Bản tin sáng**.
3. Bấm **Run workflow**.
4. Nếu chỉ muốn xem chữ, chưa gửi Telegram và chưa ghi dữ liệu, hãy tick **Chạy thử**.
5. Vài phút sau, mở mục chạy vừa xong để đọc bản tin. Nếu không tick chạy thử, tin nhắn sẽ tới Telegram.

Lần sau, bản tin tự chạy mỗi ngày. Không cần bấm lại.

## Bạn sẽ nhận được gì

- Buổi sáng: kết quả các trận đã chốt (tính 90 phút, không tính hiệp phụ hay luân lưu), tổng đúng/sai từ trước tới nay, và các trận sắp đá có giá đội thắng từ 0,40 đến 0,60. Kèm file Excel nếu có ít nhất một trận như vậy.
- Buổi tối: giá mới và danh sách vắng, chỉ khi buổi sáng đã có trận.
- Cuối mỗi tin có câu: "Đây là phân tích, không phải cam kết thắng. Đội hình chính thức thường có khoảng 1 tiếng trước giờ đá."

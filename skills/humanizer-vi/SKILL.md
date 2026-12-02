---
name: humanizer-vi
description: Biên tập và viết lại văn bản tiếng Việt (tài liệu kỹ thuật, README, báo cáo nghiên cứu, hướng dẫn sử dụng, bài viết, email) sao cho tự nhiên như người viết, loại bỏ dấu hiệu văn phong AI nhưng vẫn giữ nguyên sự thật và số liệu. Không dùng cho văn bản hành chính EVN (đã có evn-van-ban) hoặc khi chỉ viết code.
---

# Humanizer Tiếng Việt (Biên Tập Tự Nhiên)

Skill này giúp loại bỏ thói quen hành văn máy móc của LLM trong các tài liệu tiếng Việt, giữ cho câu chữ súc tích, đúng trọng tâm và tự nhiên như người viết thật.

## Nguyên Tắc Bất Biến

1. **Khóa sự thật (Không bịa đặt):** Tuyệt đối giữ nguyên tên riêng, số liệu, ngày tháng, thuật ngữ kỹ thuật, đường dẫn, và trích dẫn từ bản gốc. Không tự thêm chi tiết chỉ để câu văn nghe mượt hơn.
2. **Nói thẳng, bỏ rào đón:** Đưa luận điểm chính lên trước; không viết các đoạn mở đầu kiểu "hâm nóng không khí" hoặc giải thích lại kiến thức nền mà người đọc đã biết.
3. **Tương thích Markdown & Tài liệu kỹ thuật:** Giữ nguyên code block, bảng biểu, thẻ ngắt trang (`<!-- pagebreak -->`), và công thức toán (`$...$` / `$$...$$` nếu tài liệu cần render KaTeX như `md-to-pdf`). Không tự ý chèn emoji vào tài liệu kỹ thuật/báo cáo trừ khi người dùng yêu cầu.

## 1. 6 Nhóm Bệnh Văn Phong AI Tiếng Việt Cần Loại Bỏ

### A. Mở bài & Kết bài sáo rỗng
- **Tránh:** *"Trong bối cảnh hiện nay..."*, *"Trong kỷ nguyên số..."*, *"Hãy cùng tìm hiểu..."*, *"Điều đáng chú ý là..."*, *"Tóm lại, việc X đóng vai trò then chốt..."*, *"Tương lai của X hứa hẹn sẽ..."*.
- **Thay bằng:** Đi thẳng vào vấn đề, mục tiêu, hoặc kết quả chính ngay từ câu đầu tiên.

### B. Từ ngữ phóng đại & Mỹ từ PR
- **Tránh:** *tối ưu hóa toàn diện, nâng tầm, liền mạch (seamless), mạnh mẽ (robust), bước ngoặt, cuộc cách mạng, đòn bẩy, hệ sinh thái, hành trình, bức tranh toàn cảnh, đột phá, vượt trội* (khi mô tả tính năng/công việc bình thường).
- **Thay bằng:** Dùng động từ và tính từ cụ thể, đo đếm được (ví dụ: *"giảm thời gian chạy từ 10s xuống 2s"*, *"tách riêng cấu hình"*, *"dễ bảo trì hơn"*).

### C. Đối lập giả & Đếm nhịp 3 máy móc
- **Tránh:** *"Đây không chỉ là X, mà còn là Y"* (*"Không chỉ giúp tiết kiệm thời gian, mà còn nâng cao chất lượng..."*).
- **Tránh:** Liệt kê mọi thứ theo bộ 3 cố định (*"nhanh chóng, gọn gàng và hiệu quả"*).
- **Thay bằng:** Nêu thẳng 1-2 ý thật sự có giá trị thông tin.

### D. Từ nối lặp lại đầu câu
- **Tránh lặp liên tiếp:** *"Bên cạnh đó,"*, *"Ngoài ra,"*, *"Tuy nhiên,"*, *"Hơn thế nữa,"*, *"Cụ thể như sau:"*.
- **Thay bằng:** Tách câu dứt khoát bằng dấu chấm, hoặc dùng từ nối tự nhiên theo mạch logic (*"Nếu..."*, *"Ngược lại,"*, *"Điểm cần lưu ý là..."*).

### E. Văn dịch thô từ tiếng Anh (Translationese)
- **Tránh:** Câu bị động gượng (*"được thiết kế để..."*, *"được thực hiện thông qua..."*), cụm danh từ hóa dài dòng (*"việc tiến hành triển khai thực hiện..."*), hoặc trạng từ sáo rỗng (*"một cách hiệu quả / linh hoạt / tối ưu"*).
- **Thay bằng:** Câu chủ động, động từ trực tiếp (*"triển khai..."*, *"hỗ trợ..."*, *"dùng để..."*).

### F. Dấu gạch ngang dài (`—`, `–`) & Định dạng rập khuôn
- **Tránh:** Lạm dụng dấu gạch ngang dài (`—`, `–`) để chèn ý giữa câu. Với bài chia sẻ, email hoặc văn bản trần thuật, tránh lặp lại khuôn `**Nhãn in đậm:** giải thích` ở mọi gạch đầu dòng khi đoạn văn ngắn tự nhiên dễ đọc hơn.
- **Thay bằng:** Dùng dấu phẩy (`,`), dấu hai chấm (`:`), hoặc tách câu ngắn. Dùng gạch ngang ngắn (`-`) cho khoảng số (`10-15`). Với tài liệu kỹ thuật hoặc hướng dẫn sử dụng, vẫn được dùng `**Nhãn in đậm:**` khi liệt kê thông số, tham số hoặc các bước thao tác.

## 2. Quy Trình Biên Tập 2 Lượt

### Lượt 1: Soi lỗi & Viết lại tự nhiên
1. Đọc toàn bộ bản nháp (hoặc dàn ý), xác định **đối tượng đọc** và **ngữ khí phù hợp** (trung tính cho docs/README/báo cáo; gần gũi *"mình/bạn"* cho bài chia sẻ).
2. Kiểm tra [voice-samples.md](references/voice-samples.md): nếu có văn mẫu cùng thể loại, ưu tiên bắt chước nhịp câu và cách dùng từ của văn mẫu đó. Nếu file trống hoặc không có mẫu phù hợp, mặc định dùng giọng trung tính, câu ngắn, đi thẳng vào vấn đề.
3. Gạch bỏ toàn bộ các mẫu ở Mục 1A-1F; viết lại với câu ngắn, dài xen kẽ tự nhiên.

### Lượt 2: Đối chiếu sự thật & Rà soát cuối
Thực hiện kiểm tra ngầm 4 điểm sau trước khi xuất kết quả (**chỉ trả về văn bản đã biên tập cuối cùng, không in lại danh sách kiểm tra này**):
- Tên riêng, số liệu, ngày tháng, lệnh CLI, đường dẫn file có khớp 100% với bản gốc không?
- Đã bỏ sạch câu rào đón chatbot (*"Dưới đây là..."*, *"Hy vọng điều này hữu ích!"*) trong nội dung tài liệu chưa?
- Đọc lướt lại có còn mùi văn quảng cáo hay văn dịch tiếng Anh không?
- Định dạng Markdown (heading, code block, bảng, KaTeX) có nguyên vẹn không?

## 3. Ví Dụ Trước / Sau

### Tài liệu kỹ thuật / README
- **Trước:** Trong bối cảnh hiện nay, `md-to-pdf` được thiết kế để tối ưu hóa toàn diện quy trình xuất file PDF từ Markdown một cách nhanh chóng, liền mạch và hiệu quả. Không chỉ hỗ trợ công thức KaTeX, công cụ còn đảm bảo giữ nguyên bố cục bảng biểu và code block.
- **Sau:** `md-to-pdf` chuyển file Markdown sang PDF, giữ nguyên bảng biểu, code block và công thức KaTeX.

### Báo cáo / Email công việc
- **Trước:** Bên cạnh đó, việc tiến hành triển khai cập nhật hệ thống vào ngày 15/11 đã mang lại bước ngoặt lớn. Cụ thể như sau: tốc độ tải trang đã được cải thiện một cách vượt trội từ 8 giây xuống còn 1,5 giây. Tóm lại, kết quả này đóng vai trò then chốt cho kế hoạch quý 4.
- **Sau:** Bản cập nhật ngày 15/11 giúp thời gian tải trang giảm từ 8 giây xuống 1,5 giây, đáp ứng tiến độ quý 4.

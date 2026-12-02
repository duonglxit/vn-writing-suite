# Mẫu Giọng Văn Tham Chiếu (Voice Samples)

Tài liệu này cung cấp các đoạn văn mẫu thực tế để AI bắt chước **nhịp câu, đại từ xưng hô và mức độ trang trọng** khi chạy skill `humanizer-vi`.

**Quy tắc cho AI khi đọc file này:**
- Chỉ học **cách hành văn** (độ dài câu, cách ngắt ý, cách chọn động từ), tuyệt đối không chép nội dung hay số liệu từ mẫu sang bài đang biên tập.
- Chọn đúng mục khớp với thể loại văn bản hiện tại. Nếu mục đó chưa có mẫu hoặc đang để trống, quay về giọng mặc định trong `SKILL.md` (trung tính, câu ngắn, đi thẳng vào vấn đề).

---

## 1. Tài liệu kỹ thuật / README

**Đặc trưng:** Trung tính, câu ngắn, dùng động từ trực tiếp, ưu tiên thông tin có thể hành động ngay. Không dùng đại từ nhân xưng.

**Mẫu tham chiếu:**
<!-- Thay đoạn dưới bằng 1-2 đoạn README hoặc docs do anh viết -->
> Công cụ chuyển file `.docx` sang Markdown giữ nguyên bảng biểu và tiêu đề. Chạy lệnh `python convert.py input.docx` để xuất file vào thư mục `output/`. Lưu ý công cụ chưa hỗ trợ các bảng có ô gộp phức tạp; nếu gặp lỗi định dạng, cần tách ô trên Word trước khi chạy lại.

---

## 2. Báo cáo công việc / Nghiên cứu

**Đặc trưng:** Khách quan, đưa kết luận hoặc số liệu lên đầu đoạn, tách rõ thực trạng, nguyên nhân và đề xuất.

**Mẫu tham chiếu:**
<!-- Thay đoạn dưới bằng 1-2 đoạn báo cáo kỹ thuật hoặc tổng hợp do anh viết -->
> Qua kiểm tra dữ liệu tháng 10, thời gian phản hồi của trang tra cứu tăng trung bình 3,2 giây vào khung giờ 8h-10h. Nguyên nhân chính là truy vấn lọc theo ngày chưa đánh chỉ mục trên bảng lịch sử. Đề xuất bổ sung chỉ mục cho cột `NgayTao` và gom bộ lọc ở phía server trước khi phát hành bản cập nhật tuần tới.

---

## 3. Hướng dẫn sử dụng (User Guide)

**Đặc trưng:** Rõ ràng, đi theo đúng thứ tự thao tác trên màn hình, tránh thuật ngữ kỹ thuật không cần thiết với người dùng cuối.

**Mẫu tham chiếu:**
<!-- Thay đoạn dưới bằng 1-2 đoạn hướng dẫn anh viết cho đồng nghiệp/người dùng -->
> Để xuất bảng tổng hợp, mở mục **Báo cáo** trên thanh menu trái, chọn khoảng thời gian rồi nhấn **Xuất Excel**. Nếu file tải về bị lỗi font tiếng Việt khi mở trên Excel, đóng file và mở lại bằng tính năng **Data - From Text/CSV** với mã hóa UTF-8.

---

## 4. Email công việc

**Đặc trưng:** Lịch sự nhưng gọn, nêu mục đích ngay câu đầu, chốt rõ người cần xử lý và mốc thời gian. Xưng hô linh hoạt theo người nhận (*anh/chị - em* hoặc *mình - bạn*).

**Mẫu tham chiếu:**
<!-- Thay đoạn dưới bằng 1-2 email thực tế anh thường gửi -->
> Chào anh/chị,
>
> Em gửi bản cập nhật tính năng lọc theo đơn vị vừa hoàn thành trên môi trường test. Anh/chị dùng thử giúp em mục phân quyền và phản hồi nếu phát sinh lỗi trước 16h thứ Sáu để em kịp chỉnh sửa trước khi đưa lên bản chính thức.
>
> Cảm ơn anh/chị.

---

## 5. Bài chia sẻ / Ghi chú cá nhân

**Đặc trưng:** Tự nhiên như nói chuyện trực tiếp, dùng câu ngắn xen kẽ, có quan điểm rõ ràng nhưng không lên lớp.

**Mẫu tham chiếu:**
<!-- Thay đoạn dưới bằng 1-2 đoạn bài viết chia sẻ kinh nghiệm của anh -->
> Trước đây mình mất gần 30 phút mỗi tuần chỉ để định dạng lại cùng một mẫu file báo cáo. Sau đó mình viết một script Python ngắn hơn 40 dòng để chạy tự động. Mất nửa buổi viết ban đầu, nhưng đổi lại cả năm không phải đụng tay vào việc lặp lại đó nữa.

---

## 6. Từ vựng ưu tiên & Hạn chế riêng (Tùy chọn)

- **Ưu tiên dùng:** *(Ví dụ: "bản cập nhật" thay vì "phiên bản nâng cấp", "chạy thử" thay vì "vận hành thí điểm")*
- **Tránh dùng:** *(Ví dụ: các từ sáo rỗng hoặc thuật ngữ anh không thích thấy trong bài của mình)*

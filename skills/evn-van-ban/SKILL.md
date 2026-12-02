---
name: evn-van-ban
description: >-
  Soạn thảo, rà soát thể thức, chính tả và xuất file Word (.docx) văn bản hành chính
  chuẩn Nghị định 30/2020/NĐ-CP và Quyết định 9779/QĐ-EVNCPC (PC Đắk Lắk / EVNCPC).
  Sử dụng khi người dùng yêu cầu soạn Công văn, Tờ trình, Báo cáo, Quyết định,
  Thông báo, Phương án, Biên bản hoặc kiểm tra lỗi thể thức file .docx trước khi trình ký.
---

# Skill Soạn Thảo & Kiểm Tra Thể Thức Văn Bản EVNCPC / PC Đắk Lắk

> **Mục tiêu:** Đảm bảo mọi văn bản hành chính soạn ra hoặc kiểm tra đạt **0 lỗi thể thức** theo **Nghị định 30/2020/NĐ-CP** và **Quyết định 9779/QĐ-EVNCPC** (*Quy định về công tác Văn phòng trong EVNCPC*, mã hiệu `EVNCPC-VP/QĐ.01`, hiệu lực từ `01/01/2026`), tránh bị Văn thư hoàn trả theo quy chế kiểm soát nội bộ (từ 03 lỗi trở lên).

---

## Quy trình 4 bước bắt buộc

### Bước 1: Xác định chế độ làm việc, loại văn bản & vị trí lưu trữ
1. Xác định đầu vào từ người dùng:
   - **Soạn mới từ ý chính:** Người dùng đưa gạch đầu dòng/mục tiêu → mở rộng thành văn bản hoàn chỉnh theo [van_phong_hanh_chinh_evn.md](./references/van_phong_hanh_chinh_evn.md).
   - **Viết lại / Bổ sung:** Người dùng đưa bản nháp hoặc file `.docx` có sẵn → giữ nguyên số liệu/ý cốt lõi, nâng cấp văn phong hành chính chuẩn ĐLPC và chuẩn hóa lại thể thức.
2. Phân loại văn bản (Điều 4 & Phụ lục I Mục V QĐ 9779/QĐ-EVNCPC):
   - **Không có tên loại:** Công văn (`CV`).
   - **Có tên loại:** Quyết định (`QD` — quy định trực tiếp hoặc gián tiếp), Tờ trình (`TTr`), Báo cáo (`BC`), Thông báo (`TB`), Phương án (`PA`), Kế hoạch (`KH`), Biên bản (`BB`), Hướng dẫn (`HD`), Giấy mời (`GM`), Giấy giới thiệu (`GGT`)...
3. Phân biệt hai quy tắc đặt tên file:
   - **Lưu trữ trong workspace (nếu workspace có quy ước trong `GEMINI.md`):** áp dụng theo quy tắc đặt tên và thư mục của workspace đó (ví dụ `[YYYY-MM-DD hoặc YYYY]_[MãLoạiVB]_[NoiDungKhongDau]_[Ver].docx`); nếu không có quy ước riêng, lưu theo thư mục người dùng chỉ định.
   - **File tải lên trình ký trên Hệ thống Văn phòng số (Điều 7.3 QĐ 9779):**
     `[yyyy][TenFileKhongDau].docx` (4 chữ số năm trình ký viết liền + tên file viết không dấu). Nếu người dùng cần bản trình ký trực tiếp, nhắc hoặc xuất thêm bản đặt tên theo chuẩn D-Office.

### Bước 2: Soạn thảo / Viết lại nội dung chuẩn văn phong EVN
1. Đọc tài liệu tham chiếu [the_thuc_nd30_evn.md](./references/the_thuc_nd30_evn.md) để nắm đúng thông số trình bày, viết tắt đơn vị/phòng ban chuẩn Chương VII QĐ 9779 (`ĐLPC`, `VTCNTT`, `ĐT`, `KHVT`...) và quy tắc viết hoa.
2. Đọc [van_phong_hanh_chinh_evn.md](./references/van_phong_hanh_chinh_evn.md) để áp dụng đúng văn phong, mẫu câu mở đầu, lập luận và kết thúc của PC Đắk Lắk.
3. Tuyệt đối không tự bịa số văn bản, ngày tháng hay tên đầu mối chưa được cung cấp (để trống `...` hoặc hỏi lại nếu thiếu).

### Bước 3: Rà soát lỗi thể thức, điều kiện D-Office & chính tả (QA)
1. Đối chiếu trực tiếp với [checklist_loi_thuong_gap.md](./references/checklist_loi_thuong_gap.md) và kiểm tra lại văn phong theo Mục 4 của [van_phong_hanh_chinh_evn.md](./references/van_phong_hanh_chinh_evn.md) để loại bỏ cụm từ AI sáo rỗng.
2. Kiểm tra đủ **5 điều kiện D-Office** (Điều 7.2 QĐ 9779): có chữ `Số:`, có chữ `ngày`, kết thúc nội dung có `./.`, có đủ `Họ tên người ký` (không học hàm/học vị), khoảng trống vùng ký từ **07 đến 11 dòng đơn**.
3. Nếu đã có file `.docx`, chạy script kiểm tra tự động:
   ```powershell
   python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\evn-van-ban\scripts\check_format.py" "<duong_dan_file.docx>"
   ```
4. Sửa triệt để các lỗi được cảnh báo trước khi bàn giao cho người dùng.

### Bước 4: Xuất file `.docx` chuẩn thể thức trình ký
1. Chuẩn bị dữ liệu JSON đúng cấu trúc trong [data_schema.json](./references/data_schema.json), sau đó dùng script đổ dữ liệu vào template chuẩn:
   ```powershell
   python "$env:USERPROFILE\.gemini\config\plugins\vn-writing-suite\skills\evn-van-ban\scripts\build_docx.py" --input "<data.json>" --output "<out.docx>"
   ```
2. Lưu ý ghép file & phát hành (Điều 7.4 & 7.5 QĐ 9779):
   - Phụ lục dạng Word/Excel **phải ghép vào cùng tệp văn bản chính** trước khi trình ký (trên bản điện tử không điền số/ngày văn bản vào chỗ trống của phụ lục).
   - Phụ lục dạng bản vẽ/ảnh/scan ký giấy tải riêng ở trường `"file phụ lục"`.
   - Ghi rõ `(bản giấy)` tại `Nơi nhận:` nếu gửi đơn vị ngoài hoặc nơi chưa kết nối văn bản điện tử; các trường hợp khác mặc định gửi điện tử.

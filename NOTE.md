# Nhật ký phương pháp — Giai đoạn 01

Kết quả đối chiếu trước khi đưa code lên GitHub (từ các workbook đã kiểm tra trong cuộc trao đổi): 23 ngân hàng; 255 cặp tài chính gốc, 274 cặp chi nhánh, 253 cặp giao nhau, 225 cặp giao nhau đủ số liệu 8 vùng. Mẫu 24 ngân hàng × 12 năm = 288; danh mục 23 ngân hàng × 12 năm = 276. Các số này là mốc tham chiếu, không phải kết quả chạy GitHub mới.

## Cần xử lý
- Thiếu tài chính 2024 ở 21 ngân hàng; BID 2024 thiếu nhiều trường.
- VPB và TCB thiếu dòng chi nhánh 2013.
- Kiểm tra sai lệch kế toán: BVB 2015; HDB 2014/2015/2020; STB 2014/2015/2016; VCB 2023; MBB 2014; SHBVN 2015. Đây là danh sách cảnh báo trước, không phải kết luận sai BCTC.
- Đối chiếu lại ROA gốc, nhất là SSB 2013–2020; xác minh chi phí dự phòng; thu thập ROA lịch sử.
- Xác nhận lại phạm vi mẫu IVB, SHBVN và ngân hàng thứ 24.
- Đối chiếu phạm vi địa lý phía Bắc trước ghép khí hậu.

## Đọc kết quả
- audit_log.csv: mỗi cảnh báo chứa Bank_ID, Year, dòng nguồn và nội dung. Một quan sát có thể có nhiều cảnh báo.
- panel.csv: dữ liệu gốc + biến tính lại, giữ ô thiếu; chưa được phê duyệt.
- key_audit.csv: có dòng tài chính, dòng chi nhánh, đủ 8 vùng; không có nghĩa nguồn đã được xác minh.
- manifest.json: hash SHA-256 đầu vào giúp nhận biết phiên bản.
- AUDIT_NOTE.md: tổng hợp tự sinh mỗi lần chạy. Chạy thành công chỉ nghĩa code chạy được, không nghĩa dữ liệu đạt chuẩn nghiên cứu.

Nguồn vĩ mô: https://data.worldbank.org/indicator/NY.GDP.MKTP.KD.ZG?locations=VN ; https://fred.stlouisfed.org/data/FPCPITOTLZGVNM . Snapshot sử dụng lại từ workbook kiểm toán trước; lưu riêng để tái lập.

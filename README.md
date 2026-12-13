# Bank climate research — Kiểm toán dữ liệu

**Giai đoạn 01:** kiểm toán BCTC, GDPG, CPI, lnZ-score trượt 3 năm và chuẩn hóa khóa ghép. Chưa hồi quy, chưa kết luận tác động nhân quả.

## Chạy nhanh trên GitHub
1. Mở nhánh `data-audit-v1` (hoặc merge PR vào main sau khi duyệt).
2. Upload hai workbook gốc vào `data/raw/`, đặt tên đúng `finance.xlsx` và `branches.xlsx`. Repo riêng tư; không đưa bảng điểm rèn luyện vào.
3. Vào **Actions → Data audit**. Mỗi lần push vào nhánh sẽ tự kiểm thử; khi đủ hai file, workflow chạy dữ liệu thật. Tải **bank-audit-results** ở mục Artifacts của lần chạy. Có thể chạy thủ công từ main sau khi merge workflow.
4. Mở `AUDIT_NOTE.md` trong kết quả trước, sau đó kiểm tra CSV/XLSX.

## Chạy trên máy (Python 3.11)
```bash
python -m pip install -r requirements.txt
python -m unittest discover -s tests -v
python scripts/audit.py
```
Hoặc chỉ định đường dẫn: `python scripts/audit.py --finance "file tài chính.xlsx" --branches "file chi nhánh.xlsx" --out outputs`.

## Trình tự
| Bước | Nội dung | Kết quả |
|---|---|---|
| 01 | Đọc nguồn, lưu tên gốc và vị trí dòng, kiểm tra trùng | audit_log.csv |
| 02 | Ánh xạ Bank_ID, Year; không nhập nhầm SHB/SHBVN | bank_id.csv |
| 03 | Kiểm tra phương trình kế toán, tỷ lệ, dữ liệu thiếu | audit_log.csv |
| 04 | Đối chiếu GDPG, CPI với snapshot WDI | macro.csv |
| 05 | Tính lại ROA, CAP, SIZE, LDR, CG, SD_ROA_3Y, Z, lnZ | panel.csv |
| 06 | Kiểm tra khóa với chi nhánh; không ghép trực tiếp 8 vùng thành 8 bản ghi tài chính | key_audit.csv, branches.csv |
| 07 | Xuất báo cáo, bảng Excel và nhật ký nguồn | audit.xlsx, AUDIT_NOTE.md, manifest.json |

## Quy ước cần nhóm duyệt
- Bank_ID dùng mã chứng khoán cố định (kể cả trước niêm yết); AGRIBANK, BAOVIETBANK, IVB, SHBVN là mã nội bộ. SHBVN khác SHB. Chưa xác định ngân hàng thứ 24; không tự tạo ngân hàng giả.
- Sheet2 ưu tiên; Tổng hợp chỉ bổ sung năm 2024 chưa có trong Sheet2. Số tiền Sheet2 theo giả định tỷ đồng; đối với VPB 2024, các trường có cách trình bày dấu chấm được quy đổi x1000 theo quy ước nguồn; BID 2024 chỉ có tài sản dạng chuỗi. Giữ nguồn và ghi cờ xác minh đơn vị. Không tự suy diễn đơn vị cho các dòng Tổng hợp mới.
- ROA_calc = LNST / tài sản cuối kỳ (quy ước tạm thời), CAP = vốn chủ / tài sản. SD mẫu 3 năm liên tiếp cùng ngân hàng. Không có ROA 2011–2012 thì không tính 2013–2014. Không lấy log khi Z ≤ 0. Không điền 0 vào ô thiếu.
- LLP_candidate = dự phòng gốc / dư nợ; chưa xác minh tử số là chi phí trong kỳ, nên không coi là LLP chính thức. NPL gốc chưa đối chiếu nợ nhóm 3–5.
- GDPG/CPI sử dụng snapshot đối chiếu trước đó; đây không phải lần tải mới. GDPG làm tròn 2 chữ số phần trăm. Các tỷ lệ xuất theo dạng thập phân, chênh lệch theo điểm phần trăm. GDPG/CPI bị hấp thụ khi mô hình có đầy đủ FE năm.
- Vùng Đông Bắc Bộ và Trung du và miền núi phía Bắc giữ riêng cho đến khi xác nhận phạm vi tỉnh. Không coi cặp đủ 8 dòng là đủ số liệu.
- Kiểm toán số học không thay thế đối chiếu từng BCTC/BCTN gốc. Panel xuất ra là bản ứng viên, không phải dữ liệu sạch cuối cùng.

Xem thêm [NOTE.md](NOTE.md) để biết các vấn đề từ lần kiểm tra trước và cách đọc kết quả.

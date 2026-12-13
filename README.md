# Rủi ro khí hậu và sự ổn định của các ngân hàng thương mại Việt Nam

## 1. Phạm vi nghiên cứu

Nghiên cứu xem xét mối liên hệ giữa các cú sốc thời tiết cực đoan và sự ổn định tài chính của ngân hàng thương mại Việt Nam trong giai đoạn 2013–2024. Công việc hiện tại tập trung vào chất lượng dữ liệu tài chính và khả năng liên kết với mạng lưới chi nhánh, trước khi đưa dữ liệu khí hậu vào mô hình.

Hai bảng nguồn có chung 23 ngân hàng. Phạm vi xử lý hiện tại gồm 20 ngân hàng, không bao gồm VietCapital Bank (BVB), PG Bank (PGB) và BaoVietBank (BAOVIETBANK). Dữ liệu gốc của 23 ngân hàng được bảo toàn để truy xuất lịch sử.

## 2. Phương pháp kiểm toán

Dữ liệu tài chính được lấy từ Sheet2; trang Tổng hợp bổ sung hai dòng năm 2024 chưa xuất hiện trong Sheet2. Sheet1 được kiểm tra trùng khóa nhưng không dùng để nhân thêm quan sát. Dữ liệu chi nhánh lấy từ trang CHI NHÁNH (CHÍNH).

Mỗi ngân hàng được định danh bằng Bank_ID, ưu tiên mã chứng khoán. Agribank, BaoVietBank, Indovina Bank và Shinhan Bank Việt Nam sử dụng mã nội bộ. SHB và SHBVN là hai đơn vị riêng biệt. Cặp Bank_ID–Year là khóa của bảng tài chính; bảng chi nhánh có thêm chiều vùng địa lý. Việc ghép nối không được làm tăng số dòng tài chính theo số vùng.

Các chỉ tiêu ROA, CAP, LDR, CG và SIZE được tính đối chiếu từ BCTC. ROA tạm tính bằng lợi nhuận sau thuế chia tài sản cuối kỳ. LLP_candidate là dự phòng ghi nhận trong nguồn chia dư nợ; cần xác nhận tử số là chi phí dự phòng phát sinh trong kỳ. NPL gốc được lưu lại, chưa xác minh từ nợ nhóm 3–5.

Z-score tại năm t bằng tổng ROA và tỷ lệ vốn chủ sở hữu trên tài sản năm t, chia cho độ lệch chuẩn mẫu của ROA ba năm liên tiếp t−2, t−1, t. Biến lnZ-score là logarit tự nhiên của Z-score dương. Dữ liệu thiếu, độ lệch chuẩn bằng 0 hoặc Z-score không dương không được thay thế bằng 0. ROA 2011–2012 chưa có trong nguồn nên không tính được lnZ-score 2013–2014.

GDPG và CPI được đối chiếu với chuỗi World Development Indicators của World Bank, CPI sử dụng bản công bố qua FRED. GDPG lưu theo mức làm tròn hai chữ số phần trăm. Các tỷ lệ trong CSV ở dạng thập phân; chênh lệch vĩ mô tính theo điểm phần trăm. Với hiệu ứng cố định năm đầy đủ, hai biến vĩ mô quốc gia không được nhận diện riêng.

## 3. Kết quả thực nghiệm của bước kiểm toán

| Chỉ tiêu | 23 ngân hàng | 20 ngân hàng (dự kiến) |
|---|---:|---:|
| Quan sát tối đa | 276 | 240 |
| Có dòng tài chính | 255 | 222 |
| Có dòng chi nhánh | 274 | 238 |
| Khớp khóa hai nguồn | 253 | 220 |
| Khớp và đủ dữ liệu 8 vùng | 225 | 220 |
| Tính được lnZ-score | 207 | 180 |
| Có lnZ-score và đủ dữ liệu chi nhánh | 184 | 180 |

Kết quả trên được tính trực tiếp từ hai workbook nguồn bằng Python ngày 13/12/2026 trong môi trường xử lý cục bộ. GitHub Actions chỉ chạy dữ liệu thật khi có hai workbook trong thư mục dữ liệu nguồn. Thông tin nhận diện phiên bản và kết quả tổng hợp được lưu tại [results/2026-12-13/manifest.json](results/2026-12-13/manifest.json) và [NOTE.md](NOTE.md).

## 4. Cấu trúc dữ liệu và khả năng tái lập

Chương trình chính là [scripts/audit_source.py](scripts/audit_source.py). Hai workbook nguồn được đặt tại data/raw/finance.xlsx và data/raw/branches.xlsx. Chuỗi tham chiếu vĩ mô nằm ở data/reference/macro.csv. Khi dữ liệu được cập nhật, chương trình có thể được thực thi lại bằng Python 3.11 hoặc GitHub Actions.

```bash
python scripts/audit_source.py --finance data/raw/finance.xlsx --branches data/raw/branches.xlsx --macro data/reference/macro.csv --out outputs
```

Các bảng đầu ra gồm panel_all.csv (23 ngân hàng), panel_20.csv (mẫu dự kiến), bank_id.csv (danh mục mã), macro.csv (đối chiếu vĩ mô), branches.csv (chi nhánh), key_audit.csv (khóa ghép), audit_log.csv (nhật ký), summary.csv và manifest.json. Tất cả giá trị tính toán được lưu riêng với số liệu nguồn.

Bước kiểm toán này chưa thay thế việc đối chiếu từng chỉ tiêu với BCTC/BCTN đã công bố. Dữ liệu khí hậu chưa được ghép và chưa có kết quả hồi quy.

## 5. Hồ sơ xử lý và truy xuất nguồn — mẫu 20 ngân hàng

Sau bước kiểm toán số học, [scripts/build_tracker.py](scripts/build_tracker.py) tự động tạo workbook **Theo_doi_xu_ly_20_ngan_hang.xlsx**. Workbook gồm bảng tổng quan tiến độ, các nhóm đầu việc ưu tiên, tài chính 2024, ROA lịch sử, LLP, chi nhánh và khóa trùng, bảng panel, danh mục nguồn, nhật ký audit và các bản sao dòng dữ liệu đầu vào. Liên kết “Mở dữ liệu” dẫn đến đúng dòng bản sao trong workbook; vị trí và cột Excel gốc vẫn được lưu riêng. Liên kết “Mở nguồn” dẫn đến trang công bố hoặc tài liệu ứng viên; “Tìm theo năm” là phương án tra cứu bổ sung khi đường dẫn không truy cập được. Các đường dẫn này chưa thay thế bằng chứng đã xác minh.

Mỗi đầu việc được định danh bằng Task_ID. Các trường người xử lý, trạng thái, giá trị đã xác minh, URL tài liệu, trang PDF, đơn vị và phạm vi báo cáo cho phép nhóm lưu lại quá trình đối chiếu. Bảng tổng quan tính tiến độ theo trạng thái. Để giữ tiến độ qua lần chạy mới, nhóm có thể đặt workbook đã điền tại audit/review.xlsx; chương trình chỉ kế thừa các trường theo dõi, không tự sửa nguồn hay biến nghiên cứu.

Workbook và các CSV dành riêng cho mẫu 20 (audit_20.csv, branches_20.csv, tasks_20.csv) nằm trong artifact bank-audit-results tại [GitHub Actions](https://github.com/Kiwischan17/Bank-climate-research/actions). Kết quả mới được tính từ dữ liệu đầu vào hiện tại, không phải bản Excel tĩnh. Chi tiết cách bảo toàn hồ sơ tại [audit/README.md](audit/README.md).

```bash
python scripts/build_tracker.py --out outputs --finance data/raw/finance.xlsx --branches data/raw/branches.xlsx
```

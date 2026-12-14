# Ghi chú kết quả kiểm toán dữ liệu — 13/12/2026

## 1. Kết quả và phạm vi mẫu

Hai workbook nguồn đã được đọc và xử lý bằng Python. Bảng tài chính có 255 cặp ngân hàng–năm, bảng chi nhánh có 274 cặp. Hai nguồn khớp 253 cặp, trong đó 225 cặp có đủ số liệu định lượng của tám vùng và vượt qua kiểm tra tổng, tỷ trọng.

Phương án mẫu 20 ngân hàng loại BVB, PGB và BAOVIETBANK có 240 quan sát mục tiêu, 220 cặp khớp và đủ số liệu chi nhánh. Có 180 cặp đồng thời tính được lnZ-score và có đủ chi nhánh. Đây là phạm vi dự kiến để nhóm xem xét; việc loại ba ngân hàng vì hạn chế dữ liệu có thể ảnh hưởng đến tính đại diện của mẫu. Cột In_Sample_20 ghi nhận phương án này mà không xóa dữ liệu gốc.

## 2. Dữ liệu tài chính

Kiểm tra phương trình kế toán sử dụng ngưỡng sai lệch đồng thời vượt 2 tỷ đồng và 0,1% tổng tài sản (đơn vị Sheet2 tạm quy ước tỷ đồng). Có 10 quan sát vượt ngưỡng trong mẫu 23 ngân hàng và 9 quan sát trong mẫu dự kiến 20 ngân hàng. Các trường hợp cần đối chiếu gồm BVB 2015; HDB 2014, 2015, 2020; STB 2014–2016; VCB 2023; MBB 2014; SHBVN 2015. Đây là dấu hiệu cần xác minh, không phải kết luận rằng BCTC công bố sai.

Có 11 quan sát chênh lệch ROA gốc và ROA tính trên tài sản cuối kỳ trên 0,5 điểm phần trăm: VPB 2015; SSB 2013–2020; NAB 2013; MBB 2020. Cần xem xét định nghĩa ROA, kỳ báo cáo và số liệu lợi nhuận. Sheet1 có một dòng IVB 2023 trùng khóa, không được nhân vào mẫu. Tử số LLP của 253 dòng Sheet2 cần được xác nhận là chi phí dự phòng trong kỳ.

Trong mẫu dự kiến 20 ngân hàng, 18 ngân hàng chưa có dòng tài chính năm 2024. Hai dòng BID và VPB năm 2024 được lưu nguyên văn từ Tổng hợp, chưa đưa các số tiền có dấu phân cách không nhất quán vào công thức tính lại cho đến khi xác minh đơn vị và nguồn BCTC. Không suy đoán đơn vị hoặc thay thế bằng số 0.

## 3. Z-score trượt ba năm

Công thức độ lệch chuẩn ROA toàn giai đoạn trong nguồn không đáp ứng yêu cầu trượt ba năm. Code sử dụng ROA của đúng ba năm liên tiếp trong cùng ngân hàng và CAP tại năm đang xét. Mẫu dự kiến 20 ngân hàng hiện có 180 giá trị lnZ-score, tương ứng 2015–2023. Muốn có giá trị 2013–2014 cần bổ sung ROA 2011–2012; muốn tính năm 2024 cần xác minh và bổ sung BCTC năm 2024. Cửa sổ ngắn chỉ có ba quan sát nên có thể nhạy với ROA bất thường.

## 4. Biến vĩ mô

CPI 2016 trong nguồn là 4,70%, trong khi chuỗi WDI qua FRED là 2,6682%, chênh lệch khoảng −2,032 điểm phần trăm. Có khả năng khác biệt về định nghĩa hoặc thời điểm đo; cần thống nhất lạm phát bình quân năm. GDPG gốc và chuỗi tham chiếu cũng có chênh lệch ở một số năm, có thể do cập nhật số liệu. Bảng macro lưu cả hai chuỗi, không ghi đè nguồn.

Nguồn: [World Bank GDP growth](https://data.worldbank.org/indicator/NY.GDP.MKTP.KD.ZG?locations=VN), [WDI DataBank](https://databank.worldbank.org/id/16dc3d77), [FRED CPI](https://fred.stlouisfed.org/data/FPCPITOTLZGVNM).

## 5. Dữ liệu chi nhánh và điều kiện ghép bảng

VPB và TCB thiếu dòng chi nhánh năm 2013. BVB, PGB và BAOVIETBANK có các năm thiếu số liệu định lượng. Tên Đông Bắc Bộ và Trung du và miền núi phía Bắc được giữ nguyên để tránh đồng nhất hai phạm vi địa lý chưa được xác nhận. Những quan sát đã nội suy trong nguồn vẫn được lưu với ghi chú phương pháp; đủ số liệu không có nghĩa đã đối chiếu từng địa chỉ với BCTN.

## 6. Kết luận

Nhật ký lần chạy có 392 dòng cảnh báo và ghi nhận, trong đó một quan sát có thể xuất hiện nhiều lần. Các kết quả được xem là dữ liệu ứng viên phục vụ kiểm tra nội bộ, chưa phải bộ dữ liệu hồi quy chính thức. Công việc tiếp theo là xác nhận phạm vi mẫu, truy xuất các BCTC nghi vấn, bổ sung năm thiếu và thống nhất phạm vi vùng trước khi ghép dữ liệu khí hậu.

## 7. Quản lý các vấn đề cần xác minh — cập nhật mẫu 20 ngân hàng

Phạm vi theo dõi từ giai đoạn này chỉ gồm 20 ngân hàng. Nhật ký tổng thể vẫn được bảo toàn, nhưng bảng audit_20.csv và workbook theo dõi chỉ chứa các ghi nhận thuộc mẫu. Các cảnh báo liên quan đến cùng một vấn đề được tổ chức thành đầu việc: sai lệch phương trình kế toán và ROA được tách riêng; bảy trường tài chính năm 2024 được gom theo ngân hàng; thiếu lnZ-score được xử lý thông qua bổ sung ROA lịch sử và BCTC 2024; LLP được đối chiếu theo ngân hàng–năm. Số đầu việc vì vậy không đồng nhất với số dòng nhật ký.

Vị trí dòng và cột trong workbook nguồn được lưu cùng bản sao nội bộ để tránh nhầm địa chỉ Excel với URL tài liệu. Danh mục sources/ lưu các địa chỉ tra cứu kế thừa; nguồn chi nhánh được giữ riêng, không mặc định là bằng chứng cho chỉ tiêu tài chính. Việc ghi nhận số liệu đã xác minh cần kèm tài liệu, trang, đơn vị và phạm vi báo cáo. Không có giá trị nào được tự động thay thế từ bảng theo dõi.

## 8. Phân tách các giai đoạn đầu ra

Từ phiên bản này, việc chuẩn hóa khóa, ghép nguồn thô, kiểm tra khuyết tật và kiểm toán được xuất thành bốn nhóm sản phẩm độc lập; hồ sơ theo dõi là giai đoạn thứ năm. Mỗi giai đoạn lưu bảng dữ liệu và ghi chú riêng, được thực thi tuần tự trong GitHub Actions. Các thống kê tại mục 1–6 là mốc lịch sử, không thay thế thống kê động ở 00_DOC_TRUOC.md của lần chạy hiện tại.

Giai đoạn ghép thô không tính lại chỉ tiêu. Kiểm tra khuyết tật được thực hiện trên dữ liệu này, bao gồm kiểm tra ngoại lệ IQR theo từng năm, chỉ nhằm phát hiện ứng viên cần xem xét. Engine kiểm toán cũ được giữ nguyên và có phép kiểm tra tương ứng với dữ liệu ghép thô trước khi xuất bảng chỉ tiêu. Mẫu làm việc là 20 ngân hàng. Chưa tiến hành tiền xử lý, xác minh đầy đủ BCTC hoặc hồi quy.

## 9. Trình bày kết quả gọn

Hai workbook làm việc và một hồ sơ kỹ thuật nén thay cho việc mở hàng chục CSV. File chính có panel dạng rộng gồm chỉ tiêu tài chính ứng viên, số điểm giao dịch và tỷ trọng từng tên vùng gốc, bảng ghép thô, danh mục và nhật ký. Dữ liệu dài theo vùng chỉ phục vụ đối chiếu và xây dựng biến tiếp xúc khí hậu; không làm tăng số quan sát hồi quy độc lập. Không tự gộp hai tên vùng phía Bắc hoặc điền 0 vào ô thiếu. Phần phân loại chi tiết 2.713 khác biệt giữa nguồn chưa được thực hiện tự động trong phiên bản này.

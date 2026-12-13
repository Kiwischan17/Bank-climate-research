# Hồ sơ xác minh dữ liệu

Bảng Theo_doi_xu_ly_20_ngan_hang.xlsx do GitHub Actions sinh tự động. Các cột Người xử lý, Trạng thái, Giá trị đã xác minh, URL BCTC/BCTN đã xác minh, Trang PDF, Đơn vị, Phạm vi báo cáo và Ghi chú xử lý là phần ghi nhận của nhóm. Các liên kết đến dòng nguồn trong workbook là liên kết nội bộ, không yêu cầu mở workbook gốc bên ngoài.

Để bảo toàn tiến độ qua các lần chạy, có thể lưu bản workbook đã điền vào audit/review.xlsx trên repository. Chương trình đọc các trường theo dõi theo Task_ID ổn định, không ghi đè số liệu tài chính. Các nhiệm vụ không còn xuất hiện trong lần kiểm toán mới được lưu trong bản review cũ, không tự đánh dấu hoàn tất. Giá trị đã xác minh chỉ là hồ sơ đối chiếu, chưa được áp dụng tự động vào panel.

Các tài liệu trong sources/ là danh mục tra cứu kế thừa từ bảng theo dõi; không phải chứng nhận nguồn đã được kiểm tra đến từng trang. Mỗi mục có thêm liên kết tìm kiếm theo ngân hàng và năm để sử dụng khi trang công bố không mở được.

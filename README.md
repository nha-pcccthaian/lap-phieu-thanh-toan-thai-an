# Thái An · Lập phiếu thanh toán

Webapp chạy cục bộ trên Windows để lập phiếu thanh toán từ báo giá/biên bản giao hàng. Tệp nguồn không được tải lên dịch vụ bên ngoài; bảng giá được lưu trong thư mục app và trên trình duyệt.

## Chạy nhanh

1. Cài Python 3.10+ và các thư viện trong `requirements.txt` (`py -3 -m pip install -r requirements.txt`).
2. Cài Microsoft Excel và Word nếu cần đọc `.xls`/`.doc` cũ hoặc xuất bản `.xls`.
3. Mở `start_local.bat`. App mở tại `http://127.0.0.1:8765`.
4. Dùng `stop_local.bat` để dừng app.

## Luồng sử dụng

- Tải một báo giá, biên bản giao hàng, ảnh hoặc bản scan lên.
- Kiểm tra các trường trích tự động; nhập công trình nếu chứng từ không ghi.
- Giá được tra theo công trình + tên vật tư. Lưu giá để dùng lại; bổ sung đơn giá khi chứng từ giao hàng không có giá.
- Chọn trang ngang/dọc. Bốn khu vực ký được chia đều.
- Xuất gói ZIP có hai phiếu cùng nội dung: `.xlsx` và `.xls`. Tên theo `YYYY.MM.DD Tên công trình Nhà cung cấp`.

## Hỗ trợ định dạng

- `.xlsx`: đọc bảng và tiêu đề cột.
- `.xls`: chuyển qua Microsoft Excel cục bộ rồi đọc.
- `.pdf`: đọc lớp chữ; PDF scan dùng Poppler và OCR Windows nếu các thành phần có sẵn.
- `.docx`: đọc văn bản và bảng.
- `.doc`: chuyển qua Microsoft Word cục bộ rồi đọc.
- Ảnh `.png`, `.jpg`, `.tif`, `.bmp`, `.webp`: OCR bằng Windows OCR cục bộ.

Kết quả OCR cần được rà soát trước khi xuất, đặc biệt tên hàng, đơn vị, số lượng, đơn giá và VAT. OCR tiếng Việt phụ thuộc gói ngôn ngữ Windows đã cài. Một số bảng bố cục quá phức tạp có thể cần nhập/sửa tay.

## Repo công khai / GitHub Pages

Mã nguồn có thể đưa lên repo công khai; không đưa báo giá/biên bản mẫu hoặc dữ liệu bảng giá lên repo. Đây là app Python chạy trên máy Windows, nên GitHub Pages không thể chạy phần xử lý tệp, OCR Windows hay chuyển đổi Office. Dùng repo để chia sẻ mã; chạy app bằng `start_local.bat`.

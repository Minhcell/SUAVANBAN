# Sửa Văn Bản – Word & Excel trên điện thoại

App chạy **offline** để mở, sửa và lưu file Word/Excel, có công cụ **xử lý nhanh văn bản**.
Chạy trên **Android (.apk)**, **iPhone/iPad (.ipa hoặc bản web cài từ Safari)** và trình duyệt máy tính.

## Tính năng
**Word (.docx, .doc 97-2003 giữ định dạng, .txt)**
- Phông, cỡ, đậm/nghiêng/gạch, màu chữ, tô nền, chỉ số trên/dưới, kiểu đoạn (Tiêu đề 1/2/3…)
- Căn lề, gạch đầu dòng, đánh số, tăng/giảm lề, giãn dòng, cách đoạn, thụt đầu dòng
- **Trang:** xem dạng trang in, khổ giấy (A4/A5/A3/Letter/Legal), dọc/ngang, lề (có mẫu chuẩn NĐ 30), sửa tiêu đề/chân trang, chèn số trang, "Trang x / y", ngắt trang
- **Bảng:** chèn, thêm/xóa hàng cột, gộp/tách ô, tô màu ô, căn dọc trong ô, chỉnh độ rộng cột, viền từng ô, căn giữa bảng
- **Ảnh:** chèn, thay, đổi kích thước (cm / %), trong dòng hoặc bao quanh chữ trái/phải, trên–dưới, sau/trước chữ, viền ảnh
- **Xem lại:** theo dõi thay đổi (chấp nhận/từ chối từng chỗ hoặc tất cả), ghi chú (comment), chú thích cuối trang, mục lục tự động
- Lưu giữ nguyên các phần không sửa được (hình vẽ, khung chữ, công thức toán, trường…)

**Excel (.xlsx, .xls 97-2003 giữ định dạng, .csv)**
- Lưới cuộn mượt cho bảng lớn, nhiều trang tính, ảnh/biểu đồ có sẵn hiển thị trên lưới
- **Định dạng ô đầy đủ:** phông, cỡ, màu, đậm/nghiêng/gạch, căn ngang/dọc, xuống dòng, xoay chữ, thụt lề, viền từng cạnh (mảnh/vừa/dày/đôi/nét đứt), màu nền, định dạng số
- **Định dạng có điều kiện:** lớn hơn / nhỏ hơn / bằng / giữa / chứa chữ / trùng lặp / top N / trên trung bình / thang màu
- **Lọc** theo cột, sắp xếp, **cố định** dòng/cột tiêu đề, **ẩn/hiện** hàng cột, gộp ô, chèn/xóa hàng cột (công thức tự dời)
- **Điền tự động:** điền xuống, sang phải, dãy số / ngày / "Mục 1, Mục 2…"
- **Công thức:** 126 hàm (SUM, IF, IFS, SUMIFS, COUNTIFS, VLOOKUP, XLOOKUP, INDEX/MATCH, DATEDIF, EDATE, NETWORKDAYS, TEXT, MEDIAN, SUMPRODUCT…), gợi ý khi gõ, chạm ô để chèn địa chỉ, kiểm tra lỗi công thức
- **Biểu đồ** cột / thanh / đường / tròn từ vùng chọn (chèn vào trang tính hoặc lưu ảnh)
- **In / PDF:** hướng giấy, khổ, lề, vừa 1 trang ngang, vùng in, lặp dòng tiêu đề, đường lưới

**Xử lý nhanh văn bản**
Xóa khoảng trắng thừa · chuẩn hóa dấu câu · xóa dòng trống · gộp dòng bị ngắt (chữ copy từ PDF) · viết hoa đầu câu · IN HOA / in thường / Viết Hoa Mỗi Từ · sửa dấu tiếng Việt tổ hợp · **đổi font TCVN3 (.VnTime) → Unicode** · bỏ dấu · tìm & thay thế.

## Cấu trúc
- `app/www/` – toàn bộ giao diện và xử lý (dùng chung cho mọi nền tảng). **Chỉ cần sửa ở đây.**
- `android/` – vỏ Android (WebView), build ra APK
- `ios/` – vỏ iOS (WKWebView), build ra IPA
- `web/`, `tools/make_web.py` – đóng gói bản web offline (PWA)
- `.github/workflows/build.yml` – GitHub Actions tự build mỗi lần đẩy code

## Link tải (bản mới nhất)
- Android: https://github.com/Minhcell/SUAVANBAN/releases/latest/download/SuaVanBan.apk
- iPhone (.ipa): https://github.com/Minhcell/SUAVANBAN/releases/latest/download/SuaVanBan-iOS.ipa
- Bản web: https://github.com/Minhcell/SUAVANBAN/releases/latest/download/SuaVanBan-Web.zip

## Cài trên iPhone
1. **Bản web (dễ nhất):** mở trang web của app bằng Safari → nút Chia sẻ → *Thêm vào MH chính*. Mở lần đầu cần mạng, sau đó chạy offline.
2. **Bản .ipa:** cài bằng Sideloadly hoặc AltStore với Apple ID (tài khoản miễn phí phải cài lại sau 7 ngày).

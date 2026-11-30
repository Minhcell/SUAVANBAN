# Sửa Văn Bản – Word & Excel trên điện thoại

App chạy **offline** để mở, sửa và lưu file Word/Excel, có công cụ **xử lý nhanh văn bản**.
Chạy trên **Android (.apk)**, **iPhone/iPad (.ipa hoặc bản web cài từ Safari)** và trình duyệt máy tính.

## Tính năng
**Word (.docx; .doc cũ chỉ lấy chữ; .txt)**
- Phông, cỡ chữ, đậm/nghiêng/gạch chân/gạch ngang, màu chữ, tô nền
- Căn trái/giữa/phải/đều, gạch đầu dòng, đánh số, tăng/giảm lề, giãn dòng, cách đoạn, thụt đầu dòng
- Chèn ảnh, bảng (thêm/xóa hàng cột, bật tắt viền), ngắt trang, ngày tháng, ký tự đặc biệt
- Lưu lại giữ nguyên tiêu đề/chân trang, khổ giấy, lề, ảnh, bảng gộp ô, các đối tượng không sửa được
- Xuất .txt, .html; in

**Excel (.xlsx, .xls, .csv)**
- Lưới cuộn mượt cho bảng lớn, nhiều trang tính
- Đậm/nghiêng/gạch chân, cỡ chữ, màu chữ, màu nền, căn lề, xuống dòng trong ô, gộp ô, kẻ viền
- Định dạng số (1.234 / 1.234,56 / % / ngày dd/mm/yyyy / văn bản giữ số 0 đầu)
- Công thức: SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, IF, IFERROR, ROUND, SUMIF(S), COUNTIF(S), VLOOKUP, HLOOKUP, INDEX, MATCH, LEFT/RIGHT/MID, CONCAT, TEXT, DATE, TODAY… (tự tính lại khi sửa)
- Chèn/xóa hàng cột (công thức tự dời), sắp xếp, sao chép/dán, Σ tính tổng nhanh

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

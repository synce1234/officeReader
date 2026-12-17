# OfficeViewer

Thư viện Android (Jetpack Compose) đọc và hiển thị tệp Office: **DOCX, XLSX, PPTX** và định dạng cũ **DOC, XLS, PPT**.
Tự phân tích tệp (không dùng Apache POI) và tự vẽ để giống cách Word, Excel, PowerPoint hiển thị trên máy tính.

- `officeviewer/` — thư viện
- `sample/` — ứng dụng mẫu (chọn tệp hoặc mở tệp mẫu có sẵn)

## Dùng

```kotlin
// Từ Uri (ví dụ kết quả của ActivityResultContracts.OpenDocument)
OfficeViewer(uri = uri, modifier = Modifier.fillMaxSize())

// Hoặc từ File
OfficeViewer(file = File(path), modifier = Modifier.fillMaxSize())

// Hoặc tự đọc rồi hiển thị
val doc: OfficeDocument = OfficeReader.read(file)   // gọi ở luồng nền
OfficeDocumentView(doc)
```

`OfficeViewer` có tham số `loading` và `error` để thay giao diện chờ và giao diện lỗi.
`OfficeReader.read` ném `OfficeReadException` khi không đọc được tệp. Thuộc tính `reason` cho biết lý do:

| `reason` | Khi nào |
|---|---|
| `PASSWORD_PROTECTED` | Tệp có mật khẩu |
| `DAMAGED` | Tệp Office bị hỏng hoặc tải về chưa hết |
| `NOT_OFFICE` | Tệp không phải Word, Excel hay PowerPoint dù đuôi tên giống. `actualFormat` cho biết tệp thực chất là gì, ví dụ `"PDF"`, `"ODT"`, `"TXT"`, `"PNG"` |
| `OLD_VERSION` | Tệp lưu bằng Office 95 hoặc cũ hơn |
| `TOO_LARGE` | Tệp quá lớn so với bộ nhớ |
| `EMPTY` | Tệp trống |
| `CANNOT_OPEN` | Tệp đã bị xoá hoặc di chuyển, hoặc không có quyền đọc |

Giao diện lỗi mặc định hiện thông báo tiếng Việt theo từng lý do. Muốn tự làm giao diện lỗi mà vẫn dùng câu chữ này,
gọi `OfficeErrorText.describe(error)` để lấy `title` và `detail`.

## Phông chữ

Android không có sẵn Calibri, Cambria, Times New Roman… Thư viện thay bằng phông gần nhất và chỉnh độ rộng chữ
để dòng và trang ngắt giống máy tính. Muốn giống hơn nữa, đăng ký phông tương thích về số đo
(ví dụ Carlito ≈ Calibri, Caladea ≈ Cambria, Liberation Serif/Sans ≈ Times New Roman/Arial):

```kotlin
OfficeFonts.register("Calibri", FontFamily(Font(R.font.carlito_regular), Font(R.font.carlito_bold, FontWeight.Bold)))
```

## Hiển thị

| | |
|---|---|
| Word | Trang thật (khổ giấy, lề), đầu/chân trang, số trang, bảng, ảnh, danh sách, tab stop, phóng to bằng hai ngón |
| Excel | Lưới ô, độ rộng cột/cao hàng, ô gộp, màu nền, viền, định dạng số/ngày, chữ tràn sang ô trống, nhiều sheet |
| PowerPoint | Vị trí chính xác, theme/master/layout, hình khối, bảng, ảnh, gradient, xoay/lật |

## Chưa hỗ trợ

Biểu đồ, SmartArt, ảnh EMF/WMF (hiện khung giữ chỗ), đầu/chân trang của tệp DOC, hình vẽ trong XLS,
tính lại công thức (dùng giá trị đã lưu trong tệp), tệp có mật khẩu.

## Kiểm thử

```bash
./gradlew :officeviewer:testDebugUnitTest
```

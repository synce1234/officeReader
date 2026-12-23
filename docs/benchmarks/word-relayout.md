# Dàn lại trang Word sau khi sửa

Đo bằng `officeviewer/src/androidTest/java/com/officeviewer/WordRelayoutBenchmark.kt`, với bộ đo chữ thật của Compose.
Tài liệu sinh ra có 1500 khối (tiêu đề, đoạn văn, bảng), dàn thành 195 trang. Mỗi dòng là trung vị của 3 lần.

- Máy ảo Medium_Phone_2, bản debug, ngày 2026-12-23
- "Dàn mới": bộ dàn trang mới, không có gì lưu sẵn (như trước ticket 13)
- "Dàn lại": bộ dàn trang giữ kết quả đo của lần trước

| Chỗ sửa | Sửa gì | Dàn mới (ms) | Dàn lại (ms) | Số đoạn phải đo |
|---|---|---:|---:|---:|
| Đầu | một chữ cái | 205,8 | 4,0 | 1 |
| Đầu | thêm hai dòng | 188,6 | 2,7 | 1 |
| Giữa | một chữ cái | 176,1 | 1,5 | 1 |
| Giữa | thêm hai dòng | 174,7 | 1,6 | 1 |
| Cuối | một chữ cái | 172,9 | 1,2 | 1 |
| Cuối | thêm hai dòng | 154,5 | 1,1 | 1 |

Ngoài ra, ghi thay đổi và đọc lại tài liệu mất 5–14 ms; phần này không đổi theo cách dàn trang.
Sau mỗi lần sửa, bài đo cũng so các trang của hai cách dàn và yêu cầu chúng giống nhau.

Chạy lại (cần máy ảo hoặc điện thoại; kết quả nằm trong logcat, thẻ `WordRelayout`):

```bash
./gradlew :officeviewer:connectedDebugAndroidTest
```

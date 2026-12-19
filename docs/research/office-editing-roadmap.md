# Nghiên cứu & Lộ trình Kiến trúc: Bổ sung Khả năng Chỉnh sửa Tệp Office cho `OfficeViewer`

> **Phạm vi:** Nghiên cứu kiến trúc, chuẩn định dạng, API nền tảng Android/Compose và lộ trình triển khai tính năng **chỉnh sửa tệp Office** (từ đơn giản đến phức tạp) cho thư viện `OfficeViewer` (Android Jetpack Compose, Kotlin, `minSdk = 24`, `compileSdk = 36`, Compose BOM `2025.10.01`, **không dùng thư viện Office bên ngoài**).
>
> **Nguồn sơ cấp:** Phân tích trực tiếp mã nguồn `OfficeViewer`, đặc tả chuẩn [ECMA-376 / ISO/IEC 29500](https://ecma-international.org/publications-and-standards/standards/ecma-376/), bộ [Microsoft Open Specifications](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offfflp/a837054a-510d-4292-9f9c-73a137425444) (`[MS-CFB]`, `[MS-DOC]`, `[MS-XLS]`, `[MS-PPT]`, `[MS-OFFCRYPTO]`), tài liệu chính thức [Android Developers (SAF & Compose Text)](https://developer.android.com/training/data-storage/shared/documents-provider), và tài liệu dự án của Apache POI, docx4j, LibreOfficeKit, ONLYOFFICE.

---

## 1. Phân tích Hiện trạng Codebase `OfficeViewer`

Để thiết kế khả năng chỉnh sửa mà không phá vỡ kiến trúc tinh gọn hiện tại, cần nhìn rõ 5 đặc điểm cốt lõi trong mã nguồn hiện nay:

### 1.1. Không phụ thuộc thư viện Office bên ngoài
Trong [officeviewer/build.gradle.kts](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/build.gradle.kts#L24-L32), thư viện chỉ phụ thuộc `compose-ui`, `compose-foundation`, `compose-material3`, và `kotlinx-coroutines-android` (cùng `kxml2` cho unit test). Toàn bộ parser ZIP/OPC, XML, OLE2 Compound File, AES/RC4 decryption, định dạng số, công thức `CfFormula`, layout Word, lưới Excel và vẽ Slide đều tự viết bằng Kotlin thuần.

### 1.2. Vòng đời tệp nguồn hiện tại là "đọc một lần rồi huỷ"
* [OfficeReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/OfficeReader.kt#L144-L163): Khi đọc từ `Uri` hoặc `InputStream`, `OfficeReader.read` sao chép toàn bộ luồng ra một tệp tạm `File.createTempFile("office", ".tmp", tempDir)`, gọi `readFile(...)`, và **xoá ngay tệp tạm trong khối `finally`**.
* [OfficeReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/OfficeReader.kt#L207-L219): `OpcPackage(file).use { ... }` đóng `ZipFile` ngay sau khi parse xong.
* [OfficeReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/OfficeReader.kt#L236-L252): Tệp mã hoá Agile AES được giải mã bằng [AgileDecryptor.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/crypto/AgileDecryptor.kt#L20-L101) ra tệp tạm rồi xoá ngay; mật khẩu và tham số mã hoá không được giữ lại trong `OfficeDocument`.
* **Hệ quả:** `OfficeDocument` hiện không giữ liên kết nào tới gói ZIP gốc, các part XML chưa chỉnh sửa, hay metadata gốc của tệp. Muốn chỉnh sửa và lưu lại (save), cần một lớp phiên chỉnh sửa (`OfficeSession` / working copy) giữ tệp gốc (hoặc bản giải mã tạm có kiểm soát vòng đời).

### 1.3. Bộ phân tích XML hiện tại là "lossy" (mất dữ liệu cho round-trip)
* [XElement.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xml/XElement.kt#L8-L142):
  * Giữ URI namespace (`ns`) và tên cục bộ (`name`), nhưng **bỏ qua toàn bộ khai báo `xmlns:*` và tiền tố prefix** gốc (ví dụ `w:`, `r:`, `a:`, `p:`, `mc:Ignorable`).
  * Bỏ qua XML comment, processing instruction, và mixed content (dòng 131: `if (e.children.isEmpty() && sb != null) e.text = sb.toString()`).
  * **Biến đổi phá huỷ `mc:AlternateContent`** ngay trong lúc parse (dòng 132–136): xoá node `AlternateContent` và thay trực tiếp bằng con của `Choice` hoặc `Fallback`. Nếu ghi lại cây `XElement` này, các khối tương thích ngược của Word/PowerPoint/Excel sẽ bị hỏng hoặc mất `Fallback`.
* [ByteXmlReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xml/ByteXmlReader.kt#L16-L163): Là bộ đọc streaming forward-only tối ưu tốc độ trên byte UTF-8 cho worksheet lớn và `sharedStrings.xml`; cố tình bỏ qua prefix, `xmlns`, comment, DOCTYPE. Nó rất xuất sắc cho tốc độ đọc (50.000 dòng trong ~1,6 giây), nhưng không phải DOM để ghi ngược.

### 1.4. Các Display Model hiện tại hoàn toàn bất biến (`val`) và đánh rơi cấu trúc nguồn
Tất cả model trong [model/](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/OfficeDocument.kt) đều là **hình chiếu chỉ-đọc tối ưu cho hiển thị**, không chứa địa chỉ ngược về XML/nhị phân:

| Định dạng | Model hiện tại | Thông tin bị đánh rơi khi parse (không thể tái tạo từ model) |
|---|---|---|
| **CSV / TSV** | [Workbook](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SheetModel.kt#L4-L8) + [Sheet](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SheetModel.kt#L10-L39) | Bảng mã gốc (`UTF-8` / `UTF-16LE` / `UTF-16BE` / `Windows-1258`), có BOM hay không, dấu phân cách thực (`sep=;` hay `,`/`;`/`\t`), dòng `sep=` đầu tệp, kiểu xuống dòng (`\r\n` vs `\n`), công thức gốc `=...` (bị ghi đè bởi kết quả tính trong [CsvParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/csv/CsvParser.kt#L222-L248)). |
| **XLSX** | [Workbook / Sheet / SheetCell](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SheetModel.kt#L4-L62) | Chỉ số style `s` (`cellXfs` index), `numFmtId`, công thức `<f>` và shared formula (`t="shared"`, `si`, `ref`), loại ô gốc `t` (`s` vs `inlineStr` vs `str`), rich text `<is><r>` trong ô, ẩn sheet (`state="hidden"` bị bỏ qua ở [XlsxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xlsx/XlsxParser.kt#L68-L73)), data validation, autoFilter, pivot tables, tables (`table*.xml`), macros (`vbaProject.bin`), page setup, print area, `calcChain.xml`, raw conditional formatting (đã áp thẳng vào `SheetCell` lúc build). |
| **DOCX** | [WordDocument / WordBlock](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/WordModel.kt#L4-L162) | Style ID (`w:pStyle`, `w:rStyle`) & chuỗi kế thừa trong `styles.xml` (đã phẳng hoá thành `RunProps`/`ParagraphProps`), `numId`/`ilvl` (chỉ còn chuỗi `listLabel`), đa section `w:sectPr` (chỉ lấy 1 `PageSetup` ở [DocxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/docx/DocxParser.kt#L54-L55)), header/footer trang đầu/chẵn/lẻ, tracked changes (`w:ins`/`w:del`), content controls (`w:sdt` đã mở phẳng ở dòng 433), field codes phức tạp, bookmarks kết thúc, XML node index của từng đoạn/run/bảng. |
| **PPTX** | [Presentation / Slide / SlideElement](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SlideModel.kt#L4-L181) | Kế thừa từ `slideMaster`/`slideLayout` (shape của master/layout bị trộn chung vào `slide.elements` ở [PptxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/pptx/PptxParser.kt#L129-L136)), `schemeClr` đã resolve thành ARGB cứng, shape ID (`p:cNvPr id`), placeholder `p:ph type/idx`, slide ẩn (`show="0"` bị lọc ở dòng 96), nhóm `p:grpSp` đã phẳng hoá, hiệu ứng `p:timing` & chuyển trang `p:transition`, dữ liệu nguồn SmartArt (`data*.xml`) & Chart (`chart*.xml`). |
| **DOC / XLS / PPT** | Chung model với OOXML | Toàn bộ cấu trúc nhị phân OLE2 ([CompoundFile.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/ole/CompoundFile.kt#L42-L139)), FIB/Piece Table/PLCF của DOC ([DocParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/doc/DocParser.kt#L53-L97)), bản ghi BIFF8 của XLS ([XlsParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xls/XlsParser.kt#L27-L44)), và chuỗi record/PersistDirectory của PPT ([PptParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/ppt/PptParser.kt#L30-L59)). |

### 1.5. Tầng UI đang vẽ hoàn toàn bằng `Canvas` + `TextMeasurer`
* **Word** ([WordView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/word/WordView.kt#L89-L218), [WordLayout.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/word/WordLayout.kt#L137-L286)): `WordLayoutEngine` phân trang **toàn bộ tài liệu một lượt** trên `Dispatchers.Default` thành danh sách bất biến `List<Page>` chứa `PageOp` (`TextOp`, `RectOp`, `LineOp`, `ImageOp`), rồi vẽ từng trang trong `ZoomableLazyColumn`. Chọn chữ ([TextSelection.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/TextSelection.kt#L53-L137)) dùng custom pointer gestures — **chưa kết nối Android IME (`InputConnection`)**.
* **Excel** ([SheetView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/sheet/SheetView.kt#L156-L239)): Vẽ lưới ảo trên `Canvas`, hỗ trợ freeze panes, cuộn mượt và chọn 1 ô (`picked`). Đây là màn hình **dễ tích hợp chỉnh sửa nhất** vì chỉ cần thanh công thức (formula bar) hoặc overlay `BasicTextField` đặt ngay lên ô đang chọn.
* **PowerPoint** ([SlideView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/slide/SlideView.kt#L238-L250)): Vẽ từng slide theo hệ toạ độ EMU trong `ZoomableLazyColumn`, kèm khung ghi chú (`SlideNotes`). Rất phù hợp để nhấn đúp vào một `ShapeElement` / `TableElement` rồi bật khung nhập phủ (overlay editor) hoặc hộp thoại sửa nội dung.

---

## 2. Bài toán Cốt lõi: Bảo toàn Dữ liệu Round-Trip (Round-Trip Preservation)

Đây là **cái bẫy số 1** khi xây dựng trình chỉnh sửa Office.

### 2.1. Vì sao serialize ngược từ `WordDocument` / `Workbook` / `Presentation` sẽ phá huỷ tệp người dùng?
Nếu lấy `WordDocument`, `Workbook`, hay `Presentation` hiện có của `OfficeViewer` và viết một bộ serializer tạo lại tệp `.docx`/`.xlsx`/`.pptx` từ đầu:
1. **Mất sạch mọi phần không thuộc display model:** Macros (`vbaProject.bin`), chữ ký số, biểu mẫu ActiveX, PivotTable (`pivotTable*.xml`), Power Query / Data Model, Custom XML Parts, Print/Page Setup của Excel, Animations/Transitions của PowerPoint, SmartArt source (`data*.xml`), Chart gốc (`chart*.xml`), Watermark, Textbox nâng cao, Track Changes, và các phần mở rộng `mc:AlternateContent` / `extLst` của Office 2010–365.
2. **Phá vỡ hệ thống Style & Theme:** Vì parser đã resolve `themeColor` + `tint` thành ARGB cứng và phẳng hoá chuỗi kế thừa `styles.xml` / `slideMaster` / `slideLayout`, việc xuất lại sẽ biến toàn bộ tài liệu thành direct formatting, mất liên kết Theme/Master/Heading (mục lục tự động TOC bị hỏng).
3. **Phá vỡ công thức Excel:** `SheetCell` chỉ giữ giá trị đã tính/định dạng; xuất lại từ `SheetCell` sẽ biến toàn bộ công thức `=SUM(...)` thành hằng số chết!

### 2.2. So sánh hai kiến trúc thực tế

| Tiêu chí | Kiến trúc A: **Surgical XML Patching / DOM-backed Round-Trip** (OPC ZIP pass-through + đột biến XML có mục tiêu) | Kiến trúc B: **Native Document Model + Writer** (Xây dựng gói mới từ mô hình dữ liệu) |
|---|---|---|
| **Cơ chế hoạt động** | Giữ bản sao tệp ZIP/OPC gốc. Mọi part **không bị sửa** (ảnh, theme, chart, macro, master, slide khác, sheet khác…) được copy **nguyên từng byte** sang ZIP mới. Chỉ những part XML bị chạm tới mới được parse bằng DOM bảo toàn nguyên vẹn (`org.w3c.dom` hoặc lossless XML node tree), sửa đúng node mục tiêu rồi ghi lại. | Chuyển đổi toàn bộ tệp sang mô hình đối tượng đầy đủ rồi serialize lại toàn bộ tệp khi lưu. |
| **Độ bảo toàn tệp doanh nghiệp** | **Rất cao (~95–99%):** Macro, chart, pivot table, SmartArt, animation, theme, header/footer phức tạp, `extLst` còn nguyên vẹn 100% nếu không đụng vào. | **Thấp** trừ khi mô hình hoá hàng nghìn thẻ của chuẩn ECMA-376 (hàng chục năm công sức như LibreOffice/POI). |
| **Dung lượng & hiệu năng trên Android** | **Rất nhẹ:** Không cần kéo thư viện ngoài; chỉ parse DOM cho 1 worksheet/slide/document đang sửa; tiết kiệm RAM. | Nặng RAM nếu giữ toàn bộ cấu trúc chi tiết trong object graph. |
| **Giới hạn** | Khó dùng cho tệp CSV (không phải ZIP/XML) và không đủ nếu cần tạo tệp `.docx`/`.xlsx`/`.pptx` mới tinh từ con số 0. | Tuyệt vời cho **CSV/TSV** và **tạo tệp Office mới đơn giản** (từ template OOXML tối thiểu). |
| **Kết luận cho `OfficeViewer`** | **Kiến trúc chủ đạo cho chỉnh sửa DOCX, XLSX, PPTX.** | **Dùng cho CSV/TSV** và **tạo tệp mới** (hoặc chuyển đổi DOC/XLS/PPT sang OOXML khi lưu bản sao). |

### 2.3. Thiết kế kỹ thuật cho Kiến trúc Surgical XML Patching trong `OfficeViewer`

Để Surgical XML Patching chạy chuẩn xác với Microsoft Office, LibreOffice và Google Docs, cần tuân thủ nghiêm ngặt các quy tắc sau của [ECMA-376 / ISO/IEC 29500](https://ecma-international.org/publications-and-standards/standards/ecma-376/):

#### (1) Công cụ XML cho đường ghi (Write Path) — Đừng dùng `XElement` hiện tại
* **Vấn đề:** Như đã chỉ ra ở mục 1.3, [XElement.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xml/XElement.kt) đánh mất prefix namespace, `xmlns:*` và phá `mc:AlternateContent`.
* **Giải pháp 0-dependency sẵn có trên Android SDK:** Sử dụng `javax.xml.parsers.DocumentBuilderFactory` (`isNamespaceAware = true`) + `org.w3c.dom.Document` + `javax.xml.transform.Transformer` (có sẵn trong Android runtime từ API 1, không tăng kích thước APK).
  * `org.w3c.dom` giữ nguyên prefix (`w:p`, `r:id`, `a:t`), tất cả thuộc tính `xmlns:*`, `mc:Ignorable`, comment, và mọi thẻ lạ không nhận diện.
  * **Cảnh báo bảo mật & hiệu năng:** Phải tắt external entities (XXE) khi cấu hình `DocumentBuilderFactory`. Với worksheet XLSX siêu lớn (>2 MB, hàng chục nghìn dòng), giữ `org.w3c.dom` cho toàn bộ `sheet1.xml` sẽ tốn nhiều RAM; khi đó cần **Streaming XML Patcher** (đọc tuần tự qua `XmlPullParser` hoặc `ByteXmlReader` mở rộng vị trí byte, stream thẳng các `<row>` không đổi sang `OutputStream` và chỉ thay thế/chèn các `<row>`/`<c>` nằm trong tập `dirtyCells`).

#### (2) Quy tắc đóng gói OPC ([ECMA-376 Part 2 — Open Packaging Conventions](https://ecma-international.org/publications-and-standards/standards/ecma-376/))
* **Không dùng tên entry có dấu `/` đầu tiên** trong `ZipEntry` (ví dụ `word/document.xml`, không phải `/word/document.xml`).
* **`[Content_Types].xml`** (ở gốc gói): Mọi part mới thêm vào (ảnh `.png`/`.jpg`, `comments.xml`, `slideN.xml`, `notesSlideN.xml`) **bắt buộc** phải có khai báo `<Default Extension="..." ContentType="..."/>` hoặc `<Override PartName="/..." ContentType="..."/>`. Nếu thiếu, Microsoft Office báo *"We found a problem with some content..."*.
* **Relationships (`.rels`)**: Mỗi part mới được tham chiếu từ part cha phải đăng ký `<Relationship Id="rIdN" Type="..." Target="..."/>` trong `<dir>/_rels/<name>.rels` với `Id` duy nhất (chọn `max(existingId) + 1`). Khi xoá part (như `calcChain.xml` hoặc một slide), phải xoá cả `<Relationship>` tương ứng và `<Override>` trong `[Content_Types].xml` để tránh lỗi dangling reference.
* **ZIP pass-through:** Với các entry không đổi, đọc raw stream (hoặc copy deflated stream nếu dùng bộ copy ZIP cấp thấp, hoặc copy qua `ZipInputStream` → `ZipOutputStream` với mức nén hợp lý; các tệp ảnh `.jpg`/`.png` nên giữ phương thức `STORED` nếu ban đầu là `STORED`).

#### (3) Quy tắc đặc thù của SpreadsheetML (XLSX) — [ECMA-376 Part 1, §18](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-sheets)
1. **Chuỗi văn bản — `sharedStrings.xml` vs `t="inlineStr"`:**
   * Theo đặc tả [SpreadsheetML Shared String Table](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-shared-string-table), Excel mặc định lưu chuỗi trong `xl/sharedStrings.xml` (`<sst>`) và ô trỏ bằng chỉ số 0-based (`<c r="A1" t="s"><v>0</v></c>`).
   * **Cạm bẫy khi sửa trực tiếp một mục trong `sharedStrings.xml`:** Nhiều ô khác có thể đang trỏ tới cùng chỉ số `<si>` đó! Không bao giờ sửa đè `<si>` tại chỗ nếu không kiểm đếm tham chiếu.
   * **Hai chiến lược an toàn:**
     * *Chiến lược 1 (Đơn giản nhất, hợp lệ chuẩn ECMA-376):* Ghi ô chuỗi mới sửa thành **inline string**: `<c r="A1" s="3" t="inlineStr"><is><t xml:space="preserve">Nội dung mới</t></is></c>`. Không cần chạm `sharedStrings.xml` (cực nhanh với tệp lớn có hàng trăm nghìn chuỗi). Excel, LibreOffice, Google Sheets đều đọc chuẩn; khi Excel lưu lại sẽ tự gom vào `sharedStrings.xml`.
     * *Chiến lược 2 (Append-only `sharedStrings.xml`):* Thêm `<si><t>...</t></si>` mới vào cuối `sharedStrings.xml` và tăng `count`/`uniqueCount` (hoặc bỏ 2 thuộc tính tuỳ chọn này) — vẫn giữ nguyên chỉ số của mọi ô cũ. Phù hợp nếu muốn tương thích tối đa với các tool đọc đơn giản chỉ hỗ trợ `t="s"`.
2. **Vô hiệu hoá `calcChain.xml` & xử lý cached `<v>` của công thức:**
   * Theo [SpreadsheetML Calculation Chain](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.calculationchain), `xl/calcChain.xml` chỉ là bảng thứ tự tính toán tối ưu hoá và **không bắt buộc**. Nếu bạn thêm/sửa/xoá công thức mà giữ `calcChain.xml` cũ (trỏ tới ô không còn công thức), **Microsoft Excel sẽ báo tệp bị lỗi (corrupted) và yêu cầu Repair!**
   * **Quy tắc vàng:** Bất cứ khi nào sửa ô dữ liệu có thể ảnh hưởng công thức hoặc thêm/sửa/xoá công thức:
     * **Xoá hoàn toàn `xl/calcChain.xml`** khỏi gói ZIP, xoá `<Relationship>` trỏ tới `calcChain.xml` trong `xl/_rels/workbook.xml.rels`, và xoá `<Override PartName="/xl/calcChain.xml" .../>` trong `[Content_Types].xml`.
     * Đặt thuộc tính `fullCalcOnLoad="1"` trong thẻ `<calcPr .../>` của `xl/workbook.xml` để Excel tự tính lại mọi công thức phụ thuộc ngay khi mở.
     * Đối với ô công thức vừa sửa: nếu engine cục bộ tính được thì ghi cả `<f>...</f>` và `<v>giá_trị_mới</v>` (để viewer không có engine tính như iOS QuickLook / Gmail preview vẫn thấy số đúng); nếu chưa tính được công thức đó thì **xoá thẻ `<v>` cũ** (tránh hiển thị số cũ sai lệch — theo [SpreadsheetML Formulas](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-formulas), khi thiếu `<v>`, ứng dụng đọc có trách nhiệm tính lại).
3. **Bảo toàn style `s="..."` và kiểu số/ngày:**
   * Khi sửa giá trị của `<c r="B5" s="12">`, **giữ nguyên thuộc tính `s="12"`** để không mất font, màu nền, viền và định dạng tiền tệ/ngày tháng.
   * Ghi `<v>` của số theo chuẩn dấu chấm thập phân (invariant locale, không dùng dấu phẩy). Nếu ô đang mang `t="s"`/`"inlineStr"` mà người dùng nhập số, bỏ thuộc tính `t` (mặc định là `n`) và xoá `<is>`.

#### (4) Quy tắc đặc thù của WordprocessingML (DOCX) — [ECMA-376 Part 1, §17](https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document)
* **Bảo toàn `w:pPr` và `w:rPr`:** Khi sửa chữ trong `<w:r><w:rPr>...</w:rPr><w:t>...</w:t></w:r>`, giữ nguyên `w:rPr` và `w:pPr` của đoạn (nhờ đó giữ nguyên Heading, Style, đánh số danh sách, khoảng cách đoạn, theme font/color).
* **Bắt buộc `xml:space="preserve"`:** Theo [WordprocessingML Text (`w:t`)](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.text), bất kỳ `<w:t>` nào có khoảng trắng ở đầu hoặc cuối (rất hay xảy ra khi một câu bị tách thành nhiều run kiểu `<b>Xin </b><i>chào</i>`) **phải** đặt `xml:space="preserve"`, nếu không Word sẽ nuốt mất dấu cách giữa các từ.
* **Ánh xạ ngược (Node Addressing):** Trong quá trình `DocxParser` đọc `word/document.xml`, gắn cho mỗi `WordParagraph` / `WordInline.Text` một `DocxNodeAddress` nhẹ (ví dụ đường dẫn chỉ số phần tử trong `w:body`, kể cả bên trong `w:tbl`/`w:tr`/`w:tc`, cùng cờ `editable = false` nếu đoạn/run nằm trong `w:fldChar` phức tạp hoặc `w:sdt` bị khoá).

#### (5) Quy tắc đặc thù của PresentationML (PPTX) — [ECMA-376 Part 1, §19](https://learn.microsoft.com/en-us/office/open-xml/presentation/structure-of-a-presentationml-document)
* **Phân biệt shape thuộc Slide vs Master/Layout:** Như thấy ở [PptxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/pptx/PptxParser.kt#L129-L136), `slide.elements` gộp cả shape từ `slideMaster`, `slideLayout` và `slide`. Chỉ các shape sinh từ chính `ppt/slides/slideN.xml` (mang `p:cNvPr id="..."` hoặc đường dẫn trong `p:spTree`) mới cho phép sửa trực tiếp trên slide.
* **Sửa chữ (`p:txBody` → `a:p` → `a:r` → `a:t`):** Giữ nguyên `a:bodyPr`, `a:lstStyle`, `a:pPr`, `a:rPr`, `a:endParaRPr` để giữ nguyên kích thước chữ, bullet, autofit và màu theo theme.
* **Di chuyển / đổi kích thước (`a:xfrm`):** Chỉnh `<a:off x="..." y="..."/>` và `<a:ext cx="..." cy="..."/>` trong `<p:spPr><a:xfrm>` bằng đơn vị EMU (1 pt = `12700` EMU). Lưu ý: nếu shape là placeholder đang kế thừa `xfrm` từ `slideLayout` (tức `p:spPr` trên slide chưa có `<a:xfrm>` — xem [PptxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/pptx/PptxParser.kt#L248)), khi kéo/đổi cỡ phải **tạo mới thẻ `<a:xfrm>`** bên trong `p:spPr` của slide chứ không sửa vào `slideLayout`.

---

## 3. Lộ trình Phân tầng từ Đơn giản đến Phức tạp (Tier 0 → Tier 4)

```
Tier 0: Foundation (Save SAF/Atomic, Working Copy, Dirty State, Undo/Redo, Edit Mode API)
   │
   ├──► Tier 1: CSV / TSV Full Editor (Nhanh nhất, rủi ro thấp, tái dụng CfFormula)
   │
   ├──► Tier 2: Lightweight OOXML Editor (Surgical XML Patching — 0 vỡ layout)
   │       ├── 2A: XLSX (ô, công thức, hàng, style cơ bản, comment)
   │       ├── 2B: PPTX (sửa chữ shape/table/notes, move/resize, quản lý slide)
   │       └── 2C: DOCX (sửa đoạn/run, thêm/xoá đoạn, inline format, comment)
   │
   ├──► Tier 3: Structural & Rich Editing (Bảng, Ảnh, List/Style, Word WYSIWYG + IME TV)
   │
   └──► Tier 4: Enterprise & Legacy (DOC/XLS/PPT → Save as OOXML, Formula DAG, Agile Re-encrypt, Track Changes)
```

---

### Tier 0 — Nền tảng (Foundation)

| Thuộc tính | Đánh giá |
|---|---|
| **Độ phức tạp** | Trung bình |
| **Rủi ro chính** | Mất/hỏng tệp người dùng khi ghi đè qua Android SAF; rò rỉ tệp tạm trong `cacheDir`. |
| **Tác động codebase** | Mở rộng `OfficeReader`, thêm `OfficeEditorSession`, `OfficeWriter`, `EditCommand` stack, cập nhật `OfficeViewer` API. |

#### Thành phần bắt buộc ở Tier 0:
1. **Phiên làm việc (Working Copy & Session Lifecycle):**
   * Tạo `OfficeEditSession` (implement `Closeable`): khi mở ở chế độ chỉnh sửa, thay vì xoá tệp tạm ngay như [OfficeReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/OfficeReader.kt#L160-L162), giữ một bản **working copy** trong `cacheDir/office_sessions/<uuid>/source.bin` (dọn dẹp qua `DisposableEffect` và quét dọn file cũ >24h khi khởi động).
   * Lưu giữ ngữ cảnh nguồn: `sourceUri: Uri?`, `sourceFile: File?`, `format: OfficeFormat`, `canOverwrite: Boolean`, `encryptionMeta: EncryptionMeta?` (nếu mở bằng mật khẩu).
2. **Đường lưu tệp an toàn trên Android (SAF + Atomic Staging):**
   * Theo tài liệu chính thức [Android Storage Access Framework (SAF)](https://developer.android.com/training/data-storage/shared/documents-provider):
     * **Mở để sửa:** Host app dùng `ActivityResultContracts.OpenDocument` (`Intent.ACTION_OPEN_DOCUMENT`), và để ghi đè cần kiểm tra quyền `Intent.FLAG_GRANT_WRITE_URI_PERMISSION` (có thể gọi `takePersistableUriPermission` nếu app lưu lịch sử tệp gần đây). Lưu ý: [sample/MainActivity.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/sample/src/main/java/com/officeviewer/sample/MainActivity.kt#L81-L84) nhận `Intent.ACTION_VIEW` từ app khác thường **chỉ có quyền đọc** — khi đó thư viện phải tự nhận biết (`canOverwrite = false`) và điều hướng sang **"Lưu thành bản sao" (`Save As`)** dùng `ActivityResultContracts.CreateDocument` (`Intent.ACTION_CREATE_DOCUMENT`).
     * **Cạm bẫy ghi đè trên Android 10+ (API 29+):** Từ Android 10, `ContentResolver.openOutputStream(uri)` (mặc định mode `"w"`) **không còn tự động cắt ngắn (truncate)** tệp cũ ([Android ParcelFileDescriptor / ContentResolver behavior](https://developer.android.com/reference/android/content/ContentResolver#openOutputStream(android.net.Uri,%20java.lang.String))). Nếu tệp ZIP mới nhỏ hơn tệp cũ, byte rác ở cuối tệp cũ còn sót lại sẽ **làm hỏng hoàn toàn tệp Office/ZIP** (Central Directory bị sai vị trí!).
     * **Giải pháp bắt buộc:**
       1. **Bước 1 (Staging):** Luôn build toàn bộ tệp đích ra một tệp tạm hoàn chỉnh trong `cacheDir` trước (`staged.tmp`) và xác thực tệp không rỗng/đóng ZIP trọn vẹn. Nếu crash giữa chừng (OOM, mất pin, exception), tệp gốc của người dùng vẫn **an toàn 100%**.
       2. **Bước 2 (Commit):**
          * Với `File` cục bộ: ghi ra cùng thư mục rồi `atomic rename` (hoặc copy + sync + rename).
          * Với `content://` `Uri`: mở bằng `contentResolver.openOutputStream(uri, "wt")` (**Write + Truncate**). Một số DocumentProvider bên thứ ba (một vài nhà cung cấp cloud cũ) đôi khi ném lỗi với `"wt"` — cần fallback sang `openFileDescriptor(uri, "w")` + `FileChannel.truncate(0)` nếu `"wt"` không được provider hỗ trợ.
3. **Dirty State & Undo/Redo Command Stack:**
   * Thiết kế mẫu **Command Pattern** có khả năng đảo ngược (`interface EditCommand { fun apply(...); fun revert(...) }`) với giới hạn bộ nhớ (ví dụ tối đa 100 bước hoặc gộp các lần gõ chữ liên tiếp trong 500 ms thành 1 lệnh).
   * Trạng thái `isDirty: Boolean` (so sánh `revision != savedRevision`) để host app hiện dấu `*`, cảnh báo khi nhấn Back, hoặc bật/tắt nút Lưu.
4. **API Read-Only mặc định vs Edit Mode:**
   * Giữ nguyên 100% tương thích ngược cho `OfficeViewer(uri = ...)` ở chế độ chỉ-đọc (không tốn thêm RAM hay giữ file tạm).
   * Bổ sung tham số tuỳ chọn `editState: OfficeEditState? = null` (giống mẫu thiết kế `findState: OfficeFindState? = null` cực kỳ sạch sẽ đang có trong [OfficeViewer.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/OfficeViewer.kt#L92-L102)):
     ```kotlin
     val editState = rememberOfficeEditState(enabled = true)
     OfficeViewer(uri = uri, findState = find, editState = editState)
     // editState.isDirty, editState.canUndo, editState.canRedo, editState.save(context, targetUri)
     ```

---

### Tier 1 — Trình sửa CSV / TSV Đầy đủ (Quick Win)

| Thuộc tính | Đánh giá |
|---|---|
| **Độ phức tạp** | Thấp |
| **Thời gian / nỗ lực** | Rất ngắn; chứng minh được toàn bộ pipeline Tier 0 (SAF save, undo/redo, formula bar UI) |
| **Tái sử dụng codebase** | Tái dùng trực tiếp [CsvParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/csv/CsvParser.kt), [CfFormula.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/CfFormula.kt), [NumberFormatter.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/NumberFormatter.kt), và [SheetView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/sheet/SheetView.kt). |

#### Chi tiết kỹ thuật:
* **Bổ sung `CsvMetadata` khi parse:** Giữ lại `charset` (`UTF-8`, `UTF-16LE`, `UTF-16BE`, `Windows-1258`), `bomLength` (0 / 2 / 3), `separator` (`,` / `;` / `\t`), `hasSepDirective` (`sep=;`), `lineEnding` (`\r\n` vs `\n`), và bản đồ **`rawValues`** (giữ nguyên chuỗi gốc như `=SUM(A1:A10)` hay `"0901234567"` trước khi `evaluateFormulas` thay bằng kết quả hiển thị).
* **Chỉnh sửa dữ liệu & cấu trúc:**
  * Nhấn vào ô → hiện thanh nhập liệu / Formula Bar ở đỉnh màn hình (dùng `BasicTextField` với `TextFieldState`) để sửa giá trị hoặc công thức `=...`.
  * Hỗ trợ thêm/xoá hàng, thêm/xoá cột, nhập giá trị nhiều dòng (`\n` trong ô).
  * **Tính lại công thức trực tiếp:** Khi sửa 1 ô, chạy lại bộ đánh giá `CfFormula` ([CsvParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/csv/CsvParser.kt#L185-L249)) cho các ô công thức phụ thuộc và cập nhật ngay `Sheet` hiển thị + tự giãn độ rộng cột / chiều cao hàng.
* **Lưu theo chuẩn [RFC 4180](https://datatracker.ietf.org/doc/html/rfc4180) bảo toàn định dạng gốc:**
  * Ghi lại BOM gốc (nếu có), dòng `sep=<c>` gốc (nếu có), đúng `charset` (cảnh báo hoặc nâng lên `UTF-8 + BOM` nếu người dùng gõ ký tự ngoài `Windows-1258`), đúng dấu phân cách và ký tự xuống dòng.
  * Tự động bọc dấu ngoặc kép `"..."` và nhân đôi `""` cho mọi ô chứa `separator`, `"`, `\r`, hoặc `\n`.
  * Lưu chuỗi công thức gốc `=...` (từ `rawValues`) thay vì giá trị đã tính.
* **Lưu ý hiệu năng với CSV lớn (>2 MB, 150.000 dòng):** Không lưu toàn bộ bảng dưới dạng `List<MutableList<String>>` nặng bộ nhớ; lưu dạng thưa (`sparse overlay map: (row, col) -> editedRawText`) chồng lên dữ liệu đã đọc, hoặc chỉ giữ bảng đầy đủ cho phần ô có dữ liệu.

---

### Tier 2 — Chỉnh sửa OOXML Nhẹ bằng Surgical XML Patching (Giá trị cao nhất, 0 vỡ layout)

Đây là phần mang lại **80% giá trị thực tiễn cho người dùng di động** (sửa số liệu báo cáo Excel, sửa lỗi chính tả Word, chỉnh chữ/ghi chú PowerPoint, thêm nhận xét review) mà **không làm hỏng định dạng gốc**. Nên triển khai theo thứ tự từ dễ đến khó: **2A (XLSX) → 2B (PPTX) → 2C (DOCX)**.

#### Tier 2A — XLSX (Surgical Patching)
* **Độ phức tạp:** Trung bình.
* **Tính năng:**
  1. **Sửa giá trị ô (Text / Number / Boolean / Formula):**
     * Trong [XlsxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xlsx/XlsxParser.kt#L477-L550), khi mở ở chế độ edit, lưu thêm metadata tối thiểu cho mỗi ô: `styleIndex (s)`, `rawFormula (<f>)` (hiện đang bị bỏ qua hoàn toàn!), và cờ `isSharedFormula`/`isArrayFormula`.
     * Khi người dùng chọn ô, Formula Bar hiển thị công thức gốc `=...` (nếu có) hoặc giá trị thô chưa định dạng (`number` thay vì `"15,220,000 ₫"`).
     * Khi lưu: patch đúng thẻ `<c r="B5" s="...">` trong `xl/worksheets/sheetN.xml`:
       * Chuỗi mới → dùng `t="inlineStr"><is><t xml:space="preserve">...</t></is>` (hoặc append `sharedStrings.xml`).
       * Số mới → bỏ `t` (hoặc `t="n"`), ghi `<v>1234.56</v>`, giữ `s="..."`.
       * Công thức mới → ghi `<f>...</f>` + giá trị `<v>` tính được bằng `CfFormula` (nếu hỗ trợ) hoặc xoá `<v>` (nếu chưa hỗ trợ). **Bắt buộc xoá `xl/calcChain.xml` và đặt `fullCalcOnLoad="1"` trong `xl/workbook.xml`**.
       * **Cạm bẫy Shared Formula:** Trong Excel, nhiều ô kéo công thức dùng chung `<f t="shared" ref="C2:C100" si="0">A2+B2</f>` ở ô chủ (master) và `<f t="shared" si="0"/>` ở ô con. Nếu người dùng sửa hoặc xoá ô chủ `C2`, **phải promote công thức cho ô kế tiếp `C3` thành master mới** (hoặc bung tất cả ô con cùng `si="0"` thành công thức độc lập), nếu không toàn bộ cột `C3:C100` sẽ mất công thức!
  2. **Thêm / xoá hàng (và cập nhật tham chiếu):**
     * Chèn/xoá `<row r="...">` và đánh lại số `r` của tất cả `<row>` và `<c r="...">` phía dưới.
     * **Rủi ro dễ bỏ sót:** Phải cập nhật đồng bộ chỉ số hàng trong `<mergeCells>`, `<hyperlinks>`, `<conditionalFormatting sqref="...">`, `<dimension ref="...">`, `comments*.xml` / `threadedComments*.xml`, drawing anchors (`<xdr:from>/<xdr:to>`), và dịch chuyển tham chiếu ô tương đối trong `<f>` (ít nhất trong cùng sheet; cảnh báo nếu có công thức liên sheet phức tạp). Do đó, nên tách **sửa ô (2A.1)** ra trước, **thêm/xoá hàng (2A.2)** làm bước nối tiếp ngay sau.
  3. **Định dạng ô cơ bản (Đậm, Nghiêng, Màu chữ, Màu nền, Căn lề, Wrap):**
     * Không bao giờ sửa trực tiếp `<xf>` đang có trong `xl/styles.xml` vì hàng trăm ô khác dùng chung chỉ số `s`.
     * Cách làm chuẩn: Clone `<font>`/`<fill>`/`<xf>` tương ứng, tạo mục mới ở cuối `<fonts>`/`<fills>`/`<cellXfs>` (có khử trùng lặp — deduplicate — để tránh phình `styles.xml`), cập nhật thuộc tính `count`, rồi gán chỉ số `s` mới cho ô đó.
  4. **Thêm / sửa bình luận (Comments):**
     * Hỗ trợ ghi vào `xl/commentsN.xml` (classic notes — tương thích mọi phiên bản Excel) hoặc `xl/threadedComments/threadedCommentN.xml` + `xl/persons/person.xml` (Excel 365). Lưu ý: Excel yêu cầu tệp classic note mới phải có VML drawing tương ứng (`xl/drawings/vmlDrawingN.vml`) để hiển thị hộp note trên desktop; do đó với comment mới hoàn toàn, việc thêm `threadedComment` hoặc tạo kèm khung VML tối thiểu cần kiểm thử kỹ trên Microsoft Excel thật.

#### Tier 2B — PPTX (Surgical Patching)
* **Độ phức tạp:** Trung bình (dễ hơn Word rất nhiều vì mỗi shape là một hộp độc lập, không có phân trang liên trang!).
* **Tính năng:**
  1. **Sửa chữ trong Shape & ô Bảng hiện có (`a:t`) và Speaker Notes:**
     * Lưu `PptxShapeAddress(slidePart, spTreePath, shapeId)` trên các `ShapeElement` / `TableElement` xuất phát từ chính `slideN.xml` (không phải từ master/layout).
     * Khi chạm đúp vào shape hoặc ô bảng: mở overlay `BasicTextField` đặt khít vào bounding box của shape (hoặc bottom sheet trên màn hình nhỏ).
     * Patch trực tiếp vào `<p:txBody>` (hoặc `<a:txBody>` trong ô bảng `<a:tc>`): cập nhật `<a:p>/<a:r>/<a:t>` trong khi giữ nguyên `<a:pPr>`, `<a:rPr>`, `<a:bodyPr>`, `<a:lstStyle>`.
     * **Speaker Notes:** `SlideNotes.kt` hiện đã hiển thị ghi chú riêng dưới slide; sửa ghi chú chỉ cần patch `<p:txBody>` của placeholder `type="body"` trong `ppt/notesSlides/notesSlideN.xml` (nếu slide chưa có notesSlide thì tạo part tối thiểu + `.rels` + `[Content_Types].xml`).
  2. **Di chuyển & đổi kích thước Shape (`a:xfrm`):**
     * Kéo tay cầm trên `SlideView`, quy đổi delta pixel màn hình về EMU (`deltaPx / scale * 12700`), cập nhật `<a:off x="..." y="..."/>` và `<a:ext cx="..." cy="..."/>` trong `p:spPr/a:xfrm` (tạo mới `a:xfrm` nếu đang kế thừa từ layout).
     * Chưa cần hỗ trợ ngay cho shape nằm sâu trong `p:grpSp` (group transform) hoặc SmartArt — đánh dấu chỉ-đọc ở bước này.
  3. **Nhân bản / Đổi thứ tự / Xoá Slide:**
     * **Đổi thứ tự:** Chỉ cần đảo thứ tự các thẻ `<p:sldId id="..." r:id="..."/>` bên trong `<p:sldIdLst>` của `ppt/presentation.xml`! (Một thao tác XML cực nhỏ nhưng UX cực giá trị).
     * **Xoá slide:** Xoá `<p:sldId>` trong `presentation.xml`, xoá `<Relationship>` trong `ppt/_rels/presentation.xml.rels`, xoá part `slideN.xml` + `slideN.xml.rels` và `<Override>` tương ứng trong `[Content_Types].xml` (dọn thêm `notesSlide` nếu không dùng chung).
     * **Nhân bản slide:** Copy `slideN.xml` + `slideN.xml.rels` sang `slideM.xml` (loại bỏ relationship tới `notesSlide` cũ để tránh 2 slide trỏ chung 1 `notesSlide` — lỗi hay làm PowerPoint báo repair!), cấp `id` mới (`maxId + 1`, ≥ 256) trong `<p:sldIdLst>`, thêm `.rels` và `[Content_Types].xml`.

#### Tier 2C — DOCX (Surgical Patching)
* **Độ phức tạp:** Trung bình → Khá (phần XML ở mức trung bình; phần tương tác chọn đoạn & tái phân trang nhanh ở mức khá).
* **Tính năng:**
  1. **Sửa chữ trong đoạn (`w:p`) & run (`w:r`) hiện có:**
     * Gắn `DocxParaAddress` vào mỗi `WordParagraph` khi parse `word/document.xml`.
     * Patch text vào `<w:t xml:space="preserve">` của run tương ứng, giữ nguyên `<w:pPr>` và `<w:rPr>`. Xử lý cẩn thận các phần tử xen kẽ không phải chữ trong run (`<w:tab/>`, `<w:br/>`, `<w:drawing>`, `<w:footnoteReference>`): không bao giờ ghi đè làm mất chúng!
  2. **Chèn / xoá đoạn (`w:p`):**
     * Nhấn Enter giữa đoạn → tách `<w:p>` thành 2 thẻ `<w:p>`, sao chép `<w:pPr>` (bỏ `w:pageBreakBefore` ở đoạn thứ 2; nếu là Heading thường chuyển đoạn mới về `Normal` như Word) và giữ nguyên `w:rPr` cho các run bị tách.
     * Nhấn Backspace đầu đoạn → gộp run của đoạn sau vào cuối đoạn trước.
     * **Cảnh báo:** Khi xoá đoạn cuối cùng của một section có chứa `<w:pPr><w:sectPr>...</w:sectPr></w:pPr>`, phải chuyển `<w:sectPr>` sang đoạn đứng trước để không mất khổ giấy/lề/header của section!
  3. **Định dạng inline cơ bản (Đậm, Nghiêng, Gạch chân, Màu chữ, Cỡ chữ):**
     * Nếu vùng chọn cắt ngang giữa một `<w:r>`, tách `<w:r>` thành 2 hoặc 3 run cùng bản sao `<w:rPr>`, rồi bật/tắt `<w:b/>`, `<w:i/>`, `<w:u w:val="single"/>`, `<w:color w:val="RRGGBB"/>`, `<w:sz w:val="..."/>` (đơn vị half-point: 11pt = `22`) trên run ở giữa. (Lưu ý thêm `<w:szCs>` cho script phức tạp và đặt `w:b w:val="0"` khi tắt đậm trên style gốc vốn đang đậm!).
  4. **Thêm / sửa / đánh dấu đã giải quyết (Resolve) Comment:**
     * Thêm `<w:comment w:id="..." w:author="..." w:date="...">` vào `word/comments.xml` (tạo mới part + `.rels` + `[Content_Types].xml` nếu chưa có).
     * Chèn cặp `<w:commentRangeStart w:id="..."/>` … `<w:commentRangeEnd w:id="..."/>` và `<w:r><w:commentReference w:id="..."/></w:r>` bao quanh vùng chọn trong `word/document.xml`.
     * Resolve comment (Word 2013+): ghi `w15:done="1"` trong `word/commentsExtended.xml` (liên kết qua `w14:paraId`).

---

### Tier 3 — Chỉnh sửa Cấu trúc & Rich WYSIWYG Editing

| Thuộc tính | Đánh giá |
|---|---|
| **Độ phức tạp** | Cao → Rất cao |
| **Rủi ro lớn nhất** | Trải nghiệm gõ WYSIWYG trực tiếp trên trang Word + tương thích bộ gõ tiếng Việt (Telex/VNI/Gboard/Samsung Keyboard/Laban Key) và hiệu năng reflow đa trang. |

#### 3.1. Chỉnh sửa cấu trúc tài liệu (Bảng, Ảnh, Danh sách, Style)
* **Bảng (Tables):**
  * *DOCX:* Thêm/xoá hàng (`<w:tr>`), thêm/xoá cột (cập nhật `<w:tblGrid><w:gridCol w:w="..."/>` và `<w:tc>` từng hàng, xử lý ô có `w:gridSpan` và `w:vMerge`), gộp/tách ô.
  * *XLSX:* Gộp/tách ô (`<mergeCells><mergeCell ref="A1:C3"/></mergeCells>`, dọn giá trị các ô bị che trừ ô góc trên-trái như Excel), thay đổi độ rộng cột (`<col min max width customWidth="1"/>`) và chiều cao hàng (`<row ht="..." customHeight="1"/>`).
* **Chèn ảnh (Insert Image):**
  * Quy trình chung cả 3 định dạng OPC:
    1. Thêm file ảnh vào `word/media/imageN.png` (hoặc `xl/media/`, `ppt/media/`).
    2. Đảm bảo `[Content_Types].xml` có `<Default Extension="png" ContentType="image/png"/>` (hoặc `jpeg`, `webp`…).
    3. Thêm `<Relationship Id="rIdK" Type=".../relationships/image" Target="media/imageN.png"/>` vào `.rels` của part chứa ảnh.
    4. Chèn markup ảnh chuẩn DrawingML:
       * *DOCX:* `<w:drawing><wp:inline>...<a:blip r:embed="rIdK"/>...</wp:inline></w:drawing>` với `wp:docPr id` duy nhất trong toàn tài liệu.
       * *XLSX:* Tạo/cập nhật `xl/drawings/drawing1.xml` với `<xdr:twoCellAnchor>` (hoặc `oneCellAnchor`) và liên kết `<drawing r:id="..."/>` từ worksheet.
       * *PPTX:* Chèn `<p:pic>` vào `p:spTree` của slide với `p:cNvPr id` duy nhất.
* **Danh sách & Headings (DOCX):**
  * Gán `<w:pStyle w:val="Heading1"/>` (nếu `styles.xml` chưa định nghĩa `Heading1` thì chèn định nghĩa chuẩn vào `styles.xml`).
  * Bật/tắt bullet & numbering: tái dùng `abstractNum`/`num` trong `word/numbering.xml` (hoặc tạo `numbering.xml` tối thiểu + `.rels` + `[Content_Types].xml`).

#### 3.2. Phân tích chuyên sâu: Bài toán khó nhất trên Android — Soạn thảo Word phân trang WYSIWYG & Bộ gõ Tiếng Việt

Hiện tại, [WordView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/word/WordView.kt#L93-L97) gọi `WordLayoutEngine(doc, measurer).layout()` đo và phân trang **toàn bộ tài liệu từ trang 1 đến trang cuối** mỗi khi `doc` đổi, rồi vẽ lên `Canvas`. Để soạn thảo Word, có **3 phương án UI** cần cân nhắc kỹ:

| Phương án UI | Cơ chế | Ưu điểm | Nhược điểm & Rủi ro trên Android |
|---|---|---|---|
| **1. Gõ trực tiếp trên Custom `Canvas` của `WordLayout`** | Tự implement `PlatformTextInputModifierNode` / `InputConnection` (Android IME), tự quản lý con trỏ nhấp nháy, composing span (gạch chân), selection handles, bàn phím cứng, clipboard, accessibility, và incremental pagination. | Đúng chuẩn Print Layout từng pixel như Microsoft Word Desktop / Google Docs. | **Độ khó cực cao (6–12+ tháng công sức).** Hệ sinh thái IME trên Android rất phân mảnh (Gboard, Samsung Keyboard, Laban Key, Gõ Tiếng Việt, SwiftKey): mỗi bàn phím gọi tổ hợp khác nhau của `setComposingText`, `commitText`, `deleteSurroundingText`, `setComposingRegion`, `getTextBeforeCursor` khi bỏ dấu tiếng Việt (ví dụ gõ `t-i-e-e-n-g-s` → `tiếng`). Một sai lệch nhỏ về offset giữa `WordInline` runs và composing buffer sẽ gây **lặp chữ, mất dấu, nhảy con trỏ**. Ngoài ra, tái phân trang toàn bộ tài liệu 50 trang ở mỗi phím bấm sẽ giật khung hình trừ khi viết lại `WordLayoutEngine` theo kiểu **incremental dirty-page reflow**. |
| **2. Hybrid Overlay Editor (Đề xuất cho Tier 2C → Tier 3)** | Hiển thị trang bằng `WordView` như hiện nay. Khi người dùng chạm vào 1 đoạn văn (hoặc ô bảng), đặt một **`BasicTextField(state = TextFieldState)`** (hoặc `EditText` trong `AndroidView` nếu cần rich span phức tạp) **phủ đúng lên toạ độ đoạn đang sửa** (hoặc mở khung chỉnh sửa đoạn / **Mobile Reflow Mode** kiểu Microsoft Word Mobile "Mobile View"). Khi gõ xong / nhấn Enter / chuyển đoạn thì commit về XML và chỉ re-layout từ trang bị ảnh hưởng. | **Tận dụng 100% engine IME của Android & Compose!** Theo tài liệu chính thức [Jetpack Compose TextFieldState](https://developer.android.com/develop/ui/compose/text/user-input), `TextFieldState` quản lý đồng bộ vùng composing (IME composing region), lọc nhập liệu bằng `InputTransformation`, và có sẵn `UndoState` tích hợp — không bị race condition nhảy con trỏ khi gõ Telex/VNI nhanh. Thời gian phát triển giảm 5–10 lần. | Khi một đoạn dài tràn sang trang kế tiếp ngay trong lúc đang gõ, cần xử lý chuyển tiếp mượt (ví dụ tạm mở rộng chiều cao khung overlay hoặc tự động chuyển sang chế độ **Flow/Mobile View** không ngắt trang khi soạn thảo dài, rồi xem lại Print Layout khi tắt bàn phím). |
| **3. Chế độ Mobile/Flow View chuyên biệt khi Edit** (như Word Mobile / WPS Mobile) | Chế độ Xem (Read) dùng `WordView` phân trang y hệt bản in; chế độ Sửa (Edit) hiển thị danh sách khối (`LazyColumn` của các đoạn `BasicTextField` + bảng tương tác) vừa khít chiều rộng điện thoại, không cần pinch-zoom khi gõ. | Trải nghiệm gõ trên màn hình điện thoại 6 inch **tốt hơn hẳn** Print Layout (không phải phóng to/cuộn ngang từng dòng A4); dễ làm incremental update từng đoạn `O(1)`; hỗ trợ hoàn hảo Telex/VNI/talkback/selection. | Không thấy vị trí ngắt trang theo thời gian thực ngay từng ký tự (người dùng chuyển tab "Xem bản in" để kiểm tra ngắt trang). |

**Khuyến nghị kiến trúc UI cho `OfficeViewer`:**
* **Excel (`SheetView`) & PowerPoint (`SlideView`):** Dùng **Overlay `BasicTextField(state = TextFieldState)`** (kết hợp Formula Bar cố định trên đỉnh cho Excel). Không gặp bài toán ngắt trang xuyên đoạn.
* **Word (`WordView`):** Kết hợp **Phương án 2 + 3**:
  * Ở **Tier 2C**: Nhấn vào đoạn trên trang Print Layout → mở **Inline Overlay `BasicTextField`** (cho sửa ngắn 1 đoạn) hoặc chuyển sang **Flow Edit Mode** (`LazyColumn` các block với `TextFieldState`) cho soạn thảo dài, có nút chuyển nhanh sang xem Print Layout.
  * Ở **Tier 3**: Nâng cấp `WordLayoutEngine` hỗ trợ **incremental reflow** (lưu cache chiều cao từng `WordBlock` và chỉ phân trang lại từ trang chứa block bị sửa trở đi) và rich-text editing trên `TextFieldState` (tham khảo [Compose Style Rich Text Input](https://developer.android.com/develop/ui/compose/text/style-rich-text)).

---

### Tier 4 — Tính năng Phức tạp / Doanh nghiệp & Định dạng Nhị phân Cũ

#### 4.1. Chiến lược cho định dạng nhị phân cũ (`DOC`, `XLS`, `PPT`): Convert-on-Save vs Native Binary Writing

**Kết luận dứt khoát: KHÔNG viết bộ ghi nhị phân gốc cho DOC/XLS/PPT; áp dụng chiến lược chuẩn ngành — "Lưu bản sao dưới dạng `.docx` / `.xlsx` / `.pptx`"** (chính Microsoft Word/Excel/PowerPoint Mobile và Google Docs cũng áp dụng cách này).

Lý do kỹ thuật từ Microsoft Open Specifications:
1. **MS-DOC (`.doc`) — Hiệu ứng dây chuyền offset (Offset Cascade) khủng khiếp:**
   * Theo đặc tả [[MS-DOC]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/ccd7b486-7881-484c-a137-51170af7cc22) và [[MS-CFB]](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/53989ce4-7b05-4f8d-829b-d08d6148375b) (và có thể thấy trực tiếp ngay trong [DocParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/doc/DocParser.kt#L70-L96)):
     * Tài liệu được cắt mảnh qua nhiều stream OLE2 (`WordDocument`, `0Table`/`1Table`, `Data`), với **FIB (File Information Block)** chứa **hơn 90 cặp con trỏ `(fc, lcb)`** trỏ vào bảng vị trí byte trong Table stream.
     * Văn bản không lưu tuyến tính mà quản lý qua **Piece Table (`Clx` → `Pcdt` → `PlcfPcd`)**, trộn lẫn ANSI nén (CP1252) và UTF-16LE.
     * Mọi định dạng ký tự (`PlcfBteChpx` → FKP 512-byte pages), định dạng đoạn (`PlcfBtePapx` → FKP), bảng, header/footer (`PlcfHdd`), footnote (`PlcffndRef`/`PlcffndTxt`), endnote, comment (`PlcfandRef`/`PlcfandTxt`), bookmark (`Plcfbkf`/`Plcfbkl`), field (`PlcfFldMom`), hyperlink, hình vẽ (`PlcSpaMom`) đều định vị bằng **CP (Character Position)** hoặc **FC (File Offset)** tuyệt đối.
     * **Chỉ cần chèn 1 ký tự vào đầu văn bản:** Nếu viết lại bình thường, mọi `FC` và `CP` trong hàng chục bảng PLCF phải dịch chuyển đồng bộ; nếu dùng "complex fast-save piece" để nối mảnh cuối stream thì vẫn phải dịch chuyển tất cả `CP` trong mọi PLCF liên quan và tái xây dựng FKP 512-byte cùng cấu trúc FAT/MiniFAT của OLE2. Một sai lệch 1 byte làm Microsoft Word crash hoặc báo hỏng tệp.
2. **MS-XLS (`.xls`, BIFF8) & MS-PPT (`.ppt`):**
   * Trong [[MS-XLS]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/cd03cb5f-ca02-4934-a391-bb674cb8aa06), bản ghi BIFF8 bị giới hạn cứng 8.224 byte (phải chia `CONTINUE` theo quy tắc đặc biệt cho chuỗi UTF-16 trong `SST` + cập nhật `EXTSST` bucket offsets), `BOUNDSHEET` chứa byte offset tuyệt đối tới `BOF` của từng sheet, và công thức phải biên dịch ngược từ chuỗi text thành **bytecode RPN (`Ptg` tokens)**.
   * Trong [[MS-PPT]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/6be79a14-8364-4821-81a0-7229f53d280c), mọi đối tượng đều tham chiếu qua `PersistDirectoryAtom` (lưu byte offset tuyệt đối trong stream `PowerPoint Document`) và `Current User` stream trỏ tới `UserEditAtom` mới nhất.
3. **Phương án Convert-on-Save sang OOXML:**
   * Khi người dùng nhấn "Chỉnh sửa" trên tệp `.doc`/`.xls`/`.ppt`, thông báo rõ ràng: *"Tệp định dạng cũ sẽ được lưu thành bản sao `.docx`/`.xlsx`/`.pptx` để chỉnh sửa"*.
   * Viết một bộ exporter sạch từ `WordDocument` → `.docx`, `Workbook` → `.xlsx`, `Presentation` → `.pptx` (cùng chung codebase với tính năng **"Tạo tệp Office mới"** ở Kiến trúc B). Công sức ít hơn gấp 10 lần và mở ra luôn tính năng tạo tệp mới!

#### 4.2. Engine tính lại công thức Excel đầy đủ (Full Formula Recalculation Engine)
Hiện tại [CfFormula.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/CfFormula.kt#L129-L137) chỉ hỗ trợ ~35 hàm cơ bản trong cùng 1 sheet (không có tham chiếu chéo sheet, không có defined names, không có `VLOOKUP`/`XLOOKUP`/`INDEX`/`MATCH`/`SUMIF`/`SUMIFS`/`IFERROR`/`DATE`/`TEXT`…). Để trở thành trình sửa bảng tính thực thụ ở Tier 4 cần:
* **Dependency Graph (DAG) & Topological Sort:** Theo dõi chính xác ô nào phụ thuộc ô/vùng nào (bao gồm cả range dependency như `A1:A10000` dùng cấu trúc R-tree / interval index để không phải tạo 10.000 cạnh). Phát hiện vòng lặp tuần hoàn (`Circular Reference`).
* **Cross-sheet references & Defined Names:** Hỗ trợ `'Báo cáo'!B2:D10`, `Sheet1:Sheet3!A1` (3D ref), và `<definedNames>` trong `xl/workbook.xml`.
* **Volatile Functions:** Đánh dấu `TODAY()`, `NOW()`, `RAND()`, `RANDBETWEEN()`, `OFFSET()`, `INDIRECT()` là volatile để tính lại đúng lúc.
* **Thư viện hàm mở rộng (100–200 hàm phổ biến)** + xử lý kiểu lỗi chuẩn Excel (`#DIV/0!`, `#N/A`, `#NAME?`, `#REF!`, `#VALUE!`, `#NUM!`) + hỗ trợ array/dynamic array (`spill`) ở mức nâng cao.
* **Thực tế thực dụng:** Ngay cả ở Tier 2A, vẫn nên đặt `fullCalcOnLoad="1"` + xoá `calcChain.xml` để khi người dùng mở lại trên Excel desktop, Excel luôn tính chính xác 100% kể cả các hàm `OfficeViewer` chưa triển khai.

#### 4.3. Lưu lại tệp có mật khẩu (Re-encrypting Agile AES theo `[MS-OFFCRYPTO]`)
Hiện tại [AgileDecryptor.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/crypto/AgileDecryptor.kt) đã triển khai rất gọn quy trình giải mã Agile Encryption (Office 2010+, version `4.4`, AES-CBC, `spinCount`, 4096-byte segments). Tuy nhiên, để **lưu lại một tệp được bảo vệ bằng mật khẩu** đúng chuẩn [[MS-OFFCRYPTO] §2.3.4.10–15](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2895eba1-8194-4bbe-94b2-4025f3620751), cần thêm 3 mảnh ghép chưa có trong repo:
1. **Agile Encryptor:**
   * Sinh salt ngẫu nhiên (`SecureRandom`), dẫn xuất khoá từ mật khẩu với `spinCount` (mặc định 100.000 vòng SHA-512), mã hoá `encryptedVerifierHashInput`, `encryptedVerifierHashValue`, `encryptedKeyValue`.
   * Mã hoá gói ZIP mới theo từng phân đoạn **4.096 byte** bằng AES-CBC (IV mỗi đoạn = `H(keyData.salt + LE32(segmentIndex))`), gắn header 8-byte `StreamSize` ở đầu `EncryptedPackage`.
   * **Bắt buộc tính lại `<dataIntegrity>` (`encryptedHmacKey` & `encryptedHmacValue`):** Sinh HMAC key ngẫu nhiên, mã hoá bằng block key `0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6`, tính **HMAC-SHA trên toàn bộ stream `EncryptedPackage`** (gồm cả 8 byte `StreamSize`), rồi mã hoá kết quả HMAC bằng block key `0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33`. Nếu thiếu hoặc sai `<dataIntegrity>`, Office từ bản 2013 trở lên sẽ từ chối mở hoặc báo tệp bị giả mạo.
2. **OLE2 Compound File Writer:** [CompoundFile.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/ole/CompoundFile.kt) hiện chỉ đọc OLE2. Vì tệp OOXML mã hoá thực chất là một container **MS-CFB** chứa 2 stream (`EncryptionInfo` và `EncryptedPackage`), cần viết một `CompoundFileWriter` tối giản (chỉ cần hỗ trợ ghi 2–3 stream phẳng vào Root Entry + bảng FAT/MiniFAT — đơn giản hơn nhiều so với ghi `.doc` vì chỉ cần tạo container CFB mới ~200–300 dòng Kotlin).
3. **Phân quyền UX:** Cho phép người dùng chọn giữ nguyên mật khẩu cũ, đổi mật khẩu, hoặc lưu bản không mật khẩu.

#### 4.4. Track Changes (`w:ins` / `w:del`) & Xung đột (Conflict Handling)
* **Track Changes (DOCX):**
  * Khi bật chế độ Track Changes, thay vì sửa thẳng `<w:t>`:
    * Chèn chữ → bọc trong `<w:ins w:id="..." w:author="..." w:date="ISO-8601"><w:r>...</w:r></w:ins>`.
    * Xoá chữ → chuyển `<w:t>` thành `<w:delText xml:space="preserve">` và bọc trong `<w:del w:id="..." w:author="..." w:date="...">...</w:del>`.
    * Phải đảm bảo `w:id` duy nhất toàn tài liệu (tính cả ID của comment và revision hiện có).
  * Đồng thời cần nâng cấp [DocxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/docx/DocxParser.kt#L434) và `WordView` để hiển thị phân biệt chữ thêm (gạch chân màu) / chữ xoá (gạch ngang màu) và nút Accept/Reject.
* **Xử lý xung đột tệp cục bộ / Cloud SAF (Google Drive, OneDrive):**
  * Trước khi commit ghi đè qua `Uri`, kiểm tra `DocumentsContract.Document.COLUMN_LAST_MODIFIED` (hoặc kích thước/ETag nếu có) so với thời điểm mở. Nếu tệp đã bị thiết bị khác thay đổi trong lúc người dùng đang sửa, nhắc chọn **"Ghi đè"** hay **"Lưu thành bản sao"** để tránh mất dữ liệu thầm lặng.
  * *Lưu ý:* Cộng tác thời gian thực đa người dùng (CRDT/OT) nằm ngoài phạm vi một thư viện client đọc/sửa tệp cục bộ như `OfficeViewer` và đòi hỏi hạ tầng backend riêng.

---

## 4. So sánh Build-vs-Buy (Đánh đổi Phụ thuộc)

`OfficeViewer` có lợi thế cạnh tranh rất hiếm trên Android: **0 dependency Office ngoài, APK cực nhỏ, thuần Kotlin + Jetpack Compose, chạy offline hoàn toàn và đã tự có toàn bộ engine render + parser**. Bảng dưới so sánh việc tự xây **Pure-Kotlin Surgical OPC/XML Editor** với các phương án dùng thư viện ngoài:

| Tiêu chí | **Pure-Kotlin Surgical OPC/XML Editor** (Đề xuất cho `OfficeViewer`) | **Apache POI** (`poi-on-android` / shadow) | **docx4j** | **LibreOfficeKit (LOK)** | **ONLYOFFICE Mobile SDK** |
|---|---|---|---|---|---|
| **Nguồn chính thức** | Nội bộ repo `OfficeViewer` | [poi.apache.org](https://poi.apache.org/) / [poi-on-android](https://github.com/centic9/poi-on-android) | [docx4java.org](https://www.docx4java.org/) | [LibreOffice Android Wiki](https://wiki.documentfoundation.org/Development/Android) | [onlyoffice.com](https://www.onlyoffice.com/) |
| **Kích thước thêm vào APK** | **Rất nhỏ (~100–300 KB bytecode)** | **Lớn (~20–30 MB jars)**, dễ chạm giới hạn method, cần ProGuard/R8 nặng tay | **Rất lớn** (cây JAXB + MOXy/GlassFish + OOXML bindings) | **Khổng lồ (~50–100+ MB native `.so` cho mỗi ABI)** | **Lớn** (nhúng engine web/WASM hoặc native SDK) |
| **Tương thích Android Runtime (`java.awt` / JAXB / NDK)** | **100% tương thích** (chỉ dùng `java.util.zip`, `org.w3c.dom`, `javax.crypto` có sẵn trên Android) | **Kém:** POI phụ thuộc `java.awt.*`, `javax.imageio`, StAX — Android không có `java.awt`, phải dùng bản fork/shim như `poi-on-android` | **Kém:** Phụ thuộc nặng JAXB (không có sẵn trên Android) & một phần lớp desktop | Không dính AWT nhưng **tích hợp NDK/JNI rất phức tạp**, phải bảo đảm căn lề 16 KB page size cho Android 15+ | Đóng gói sẵn cho mobile nhưng đóng mã nguồn, khó tuỳ biến sâu |
| **Giấy phép (License)** | Toàn quyền sở hữu của dự án | Apache 2.0 | Apache 2.0 (thương mại cho tính năng nâng cao) | **MPL 2.0** (weak copyleft: mọi sửa đổi core phải mở mã) | **Thương mại trả phí** (hoặc **AGPLv3** — buộc mở mã nguồn app nếu dùng bản cộng đồng) |
| **Khả năng Rendering & UI** | Đã có sẵn UI Compose thuần trong `OfficeViewer` | **Không có UI / renderer** (chỉ đọc/ghi dữ liệu) | **Không có UI / renderer** trên Android | Có tiled renderer C++ (OpenGL), nhưng thay thế hoàn toàn Compose UI hiện có | Có sẵn UI editor hoàn chỉnh nhưng là hộp đen, mất bản sắc Compose của `OfficeViewer` |
| **Độ trung thực Round-Trip** | **Rất cao** cho Tier 1–3 nhờ ZIP pass-through + surgical XML patch | Tốt cho XLSX/DOCX nhưng tốn RAM lớn (DOM `XmlBeans` toàn phần) | Rất cao cho DOCX, nhưng nặng RAM trên thiết bị yếu | **Cao nhất** (tính công thức, bố cục, DOC/XLS/PPT) | **Cao nhất** (đầy đủ như bộ Office thương mại) |
| **Phù hợp với `OfficeViewer`?** | **Lựa chọn tối ưu cho Tier 0 → Tier 3 (và phần lớn Tier 4)** | **Không nên:** Phá vỡ giá trị cốt lõi "không dùng Apache POI" trong [README.md](file:///Volumes/SSD_DATA/projects/OfficeViewer/README.md#L5), tăng APK hàng chục MB mà vẫn phải tự làm UI | **Không nên:** Quá nặng cho Android, không giải quyết XLSX/PPTX tốt bằng | **Chỉ cân nhắc** nếu mục tiêu biến app thành đối thủ trực tiếp của Microsoft Office (chấp nhận APK >80 MB) | **Chỉ cân nhắc** nếu chấp nhận trả phí license thương mại và từ bỏ kiến trúc tự chủ |

---

## 5. Tổng hợp Rủi ro & Biện pháp Phòng ngừa

| Rủi ro | Mức độ | Biện pháp phòng ngừa kỹ thuật |
|---|---|---|
| **Hỏng tệp người dùng khi ghi đè qua SAF** (Android 10+ mode `"w"` không truncate, hoặc crash giữa chừng) | Nghiêm trọng | Luôn ghi ra `staged.tmp` trong `cacheDir`, verify ZIP/XML hợp lệ, rồi mới copy sang đích bằng `openOutputStream(uri, "wt")` (fallback `FileChannel.truncate(0)`). |
| **Excel báo lỗi "We found a problem with some content" sau khi lưu XLSX** | Cao | Bắt buộc xoá `xl/calcChain.xml` + `.rels` + `[Content_Types]` override; đặt `fullCalcOnLoad="1"`; xử lý promote/expand shared formulas khi sửa ô chủ; escape đúng XML & `_xHHHH_`. |
| **Mất dấu cách / vỡ style khi sửa DOCX** | Cao | Luôn đặt `xml:space="preserve"` trên `<w:t>` có khoảng trắng đầu/cuối; không ghi đè `XElement` mà dùng `org.w3c.dom` giữ nguyên prefix & `mc:AlternateContent`; giữ `<w:sectPr>` khi xoá đoạn cuối section. |
| **OOM trên điện thoại RAM thấp khi sửa XLSX 50.000 dòng** | Cao | Không load toàn bộ `sheet1.xml` >2 MB vào `org.w3c.dom`; dùng **Streaming XML Patcher** (pass-through byte các `<row>` sạch, chỉ ghi đè `<row>` bẩn). |
| **Lỗi bộ gõ tiếng Việt (Telex/VNI) lặp chữ, mất dấu, nhảy con trỏ** | Cao | Tuyệt đối không tự viết `InputConnection` trên Canvas ở các giai đoạn đầu; dùng `BasicTextField(state = TextFieldState)` của Compose làm lớp nhập liệu (Formula Bar / Overlay / Flow Edit Mode). |
| **Kiểm thử tương thích chéo (Interoperability)** | Trung bình | Xây dựng bộ **Round-Trip Golden Tests** trong `:officeviewer:testDebugUnitTest`: sửa từng tệp mẫu trong `src/test/resources/*.{docx,xlsx,pptx,csv}`, lưu ra tệp mới, mở lại bằng chính `OfficeReader`, đồng thời kiểm tra mở không báo lỗi Repair trên Microsoft Office Desktop & LibreOffice. |

---

## 6. Khuyến nghị Quyết định Kiến trúc & Thứ tự Triển khai

1. **Giữ vững định vị "Zero External Office Dependencies" của `OfficeViewer`:** Tự xây dựng **Surgical OPC/XML Patcher** bằng Kotlin thuần + `org.w3c.dom` / streaming XML (có sẵn trong Android SDK) thay vì kéo Apache POI hay LibreOfficeKit.
2. **Tách rõ Read Model và Edit Layer:** Không biến `WordDocument`/`Workbook`/`Presentation` thành mutable bừa bãi. Giữ mô hình bất biến cho Compose recomposition sạch sẽ, bổ sung `OfficeEditSession` chứa bản working copy + tập thay đổi (`PatchSet` / `CommandStack`) + ánh xạ địa chỉ ngược (`NodeAddress`), phát ra bản `OfficeDocument` cập nhật mỗi khi có thay đổi.
3. **Lộ trình bàn giao theo từng mốc kiểm chứng được ngay:**
   * **Mốc 1 (Tier 0 + Tier 1):** Save pipeline an toàn (SAF `"wt"` + staging), `OfficeEditState`, Undo/Redo, và **CSV/TSV Full Editor** (sửa ô, công thức `CfFormula`, thêm/xoá hàng cột, lưu giữ nguyên encoding/BOM/separator).
   * **Mốc 2 (Tier 2A — XLSX Lite):** Sửa ô text/number/boolean/formula, xóa `calcChain.xml` + `fullCalcOnLoad="1"`, style cơ bản (`cellXfs` append), thêm/sửa comment.
   * **Mốc 3 (Tier 2B — PPTX Lite):** Sửa chữ shape/table/speaker notes, di chuyển/đổi cỡ shape (`a:xfrm`), đổi thứ tự/nhân bản/xoá slide.
   * **Mốc 4 (Tier 2C — DOCX Lite):** Sửa chữ đoạn/run (dùng Hybrid Overlay / Flow Edit Mode với `TextFieldState` hỗ trợ chuẩn tiếng Việt), thêm/xoá đoạn, inline formatting, thêm/sửa comment.
   * **Mốc 5 (Tier 3 & Tier 4 chọn lọc):** Chèn ảnh, sửa bảng, convert-on-save cho DOC/XLS/PPT sang OOXML (+ tạo tệp mới), mở rộng `CfFormula` thành engine có DAG, và re-encrypt Agile AES + `CompoundFileWriter`.

---

## Tài liệu Tham khảo Sơ cấp

### Mã nguồn `OfficeViewer`
* [README.md](file:///Volumes/SSD_DATA/projects/OfficeViewer/README.md) — Tổng quan tính năng, giới hạn hiện tại và thiết kế không phụ thuộc Apache POI.
* [officeviewer/build.gradle.kts](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/build.gradle.kts) & [gradle/libs.versions.toml](file:///Volumes/SSD_DATA/projects/OfficeViewer/gradle/libs.versions.toml) — Cấu hình SDK, Compose BOM `2025.10.01`, dependencies.
* [OfficeReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/OfficeReader.kt) — Luồng đọc tệp, tạo/xoá temp file, nhận diện định dạng và giải mã.
* [OpcPackage.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/OpcPackage.kt) — Trình đọc gói ZIP/OPC và `.rels`.
* [XElement.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xml/XElement.kt) & [ByteXmlReader.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xml/ByteXmlReader.kt) — Bộ đọc XML DOM tối giản và streaming UTF-8.
* [CsvParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/csv/CsvParser.kt), [CfFormula.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/CfFormula.kt), [NumberFormatter.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/NumberFormatter.kt) — Xử lý CSV, công thức và định dạng số.
* [XlsxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xlsx/XlsxParser.kt), [DocxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/docx/DocxParser.kt), [PptxParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/pptx/PptxParser.kt) — Parser OOXML.
* [CompoundFile.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/ole/CompoundFile.kt), [DocParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/doc/DocParser.kt), [XlsParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/xls/XlsParser.kt), [PptParser.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/ppt/PptParser.kt), [AgileDecryptor.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/internal/crypto/AgileDecryptor.kt) — Định dạng nhị phân cũ & mã hoá Agile AES.
* [OfficeDocument.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/OfficeDocument.kt), [WordModel.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/WordModel.kt), [SheetModel.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SheetModel.kt), [SlideModel.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/model/SlideModel.kt) — Các display model bất biến.
* [OfficeViewer.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/OfficeViewer.kt), [WordView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/word/WordView.kt), [WordLayout.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/word/WordLayout.kt), [SheetView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/sheet/SheetView.kt), [SlideView.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/slide/SlideView.kt), [TextSelection.kt](file:///Volumes/SSD_DATA/projects/OfficeViewer/officeviewer/src/main/java/com/officeviewer/ui/TextSelection.kt) — Tầng UI Compose & chọn chữ.

### Đặc tả Chuẩn & Tài liệu Nền tảng Chính thức
* **ECMA-376 / ISO/IEC 29500 (Office Open XML):** https://ecma-international.org/publications-and-standards/standards/ecma-376/
* **Microsoft Learn — Open XML SDK & Schemas (WordprocessingML, SpreadsheetML, PresentationML):**
  * Shared String Table vs Inline String: https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-shared-string-table
  * SpreadsheetML Formulas & Cached Values: https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-formulas
  * CalculationChain (`calcChain.xml`): https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.calculationchain
  * WordprocessingML Structure & `w:t` (`xml:space="preserve"`): https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document
  * PresentationML Structure (`p:txBody`, `a:xfrm`): https://learn.microsoft.com/en-us/office/open-xml/presentation/structure-of-a-presentationml-document
* **Microsoft Open Specifications (Legacy Binary & Cryptography):**
  * `[MS-CFB]` Compound File Binary: https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/53989ce4-7b05-4f8d-829b-d08d6148375b
  * `[MS-DOC]` Word Binary File Format: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/ccd7b486-7881-484c-a137-51170af7cc22
  * `[MS-XLS]` Excel Binary File Format: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/cd03cb5f-ca02-4934-a391-bb674cb8aa06
  * `[MS-PPT]` PowerPoint Binary File Format: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ppt/6be79a14-8364-4821-81a0-7229f53d280c
  * `[MS-OFFCRYPTO]` Office Document Cryptography Structure (Agile Encryption & HMAC DataIntegrity): https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2895eba1-8194-4bbe-94b2-4025f3620751
* **Android Developers Official Docs:**
  * Storage Access Framework (SAF — `ACTION_OPEN_DOCUMENT`, `ACTION_CREATE_DOCUMENT`, persistable permissions): https://developer.android.com/training/data-storage/shared/documents-provider
  * `ContentResolver.openOutputStream(uri, mode)` & `ParcelFileDescriptor` (`"wt"` truncation trên Android 10+): https://developer.android.com/reference/android/content/ContentResolver#openOutputStream(android.net.Uri,%20java.lang.String)
  * Jetpack Compose Text Input (`BasicTextField`, `TextFieldState`, `InputTransformation`, `UndoState`, composing region): https://developer.android.com/develop/ui/compose/text/user-input
  * Jetpack Compose Rich Text Input: https://developer.android.com/develop/ui/compose/text/style-rich-text
* **So sánh Thư viện Ngoài:**
  * Apache POI: https://poi.apache.org/ và Android port notes: https://github.com/centic9/poi-on-android
  * docx4j: https://www.docx4java.org/
  * LibreOffice Android / LibreOfficeKit: https://wiki.documentfoundation.org/Development/Android
  * ONLYOFFICE Docs / Mobile SDK: https://www.onlyoffice.com/

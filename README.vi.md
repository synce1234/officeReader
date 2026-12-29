# OfficeViewer

Thư viện Android (Jetpack Compose) đọc và hiển thị tệp Office: **DOCX, XLSX, PPTX**, định dạng cũ **DOC, XLS, PPT**,
và bảng dữ liệu **CSV, TSV**.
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
| `PASSWORD_PROTECTED` | Tệp có mật khẩu mà chưa đưa mật khẩu |
| `WRONG_PASSWORD` | Mật khẩu không đúng |
| `ENCRYPTION_UNSUPPORTED` | Tệp có mật khẩu kiểu chưa hỗ trợ, như khoá bằng chứng thư số hoặc bằng thuật toán mà Office không dùng mặc định |
| `DAMAGED` | Tệp Office bị hỏng hoặc tải về chưa hết |
| `NOT_OFFICE` | Tệp không phải Word, Excel hay PowerPoint dù đuôi tên giống. `actualFormat` cho biết tệp thực chất là gì, ví dụ `"PDF"`, `"ODT"`, `"TXT"`, `"PNG"` |
| `OLD_VERSION` | Tệp lưu bằng Office 95 hoặc cũ hơn |
| `TOO_LARGE` | Tệp quá lớn so với bộ nhớ |
| `EMPTY` | Tệp trống |
| `CANNOT_OPEN` | Tệp đã bị xoá hoặc di chuyển, hoặc không có quyền đọc |

Giao diện lỗi mặc định hiện thông báo theo từng lý do, bằng ngôn ngữ của máy. Muốn tự làm giao diện lỗi mà vẫn dùng câu chữ này,
gọi `OfficeErrorText.describe(error)` để lấy `title` và `detail`.

### Ngôn ngữ giao diện

Giao diện có sẵn, cả phần xem lẫn phần sửa, dùng tiếng Việt khi máy hoặc ứng dụng đặt tiếng Việt, còn lại dùng tiếng Anh. Muốn đổi câu chữ hoặc thêm ngôn ngữ khác thì kế thừa `OfficeStrings` (tiếng Anh)
hoặc `VietnameseOfficeStrings`, ghi đè phần cần đổi, rồi đưa vào bằng `LocalOfficeStrings`:

```kotlin
object MyStrings : VietnameseOfficeStrings() {
    override val findHint get() = "Tìm trong hợp đồng"
}

CompositionLocalProvider(LocalOfficeStrings provides MyStrings) {
    OfficeViewer(uri)
}
```

`OfficeErrorText.describe(error)` không nằm trong giao diện nên không thấy `LocalOfficeStrings`: truyền thẳng
`OfficeErrorText.describe(error, MyStrings)`.

### Tệp có mật khẩu

`OfficeViewer` tự hiện ô nhập mật khẩu khi gặp tệp có mật khẩu: **DOCX, XLSX, PPTX** (mã hoá AES, cả kiểu
Agile từ Office 2010 lẫn kiểu Standard của Office 2007) và **DOC, XLS, PPT** cũ (mã hoá RC4, RC4 CryptoAPI và cách
XOR của Office 95 với DOC, XLS), rồi mở tệp khi nhập đúng. XLS, và XLSX kiểu Standard, khoá bằng mật khẩu mặc định của Excel thì mở luôn, không hỏi. Muốn tự làm giao diện thì truyền `passwordPrompt`:

```kotlin
OfficeViewer(uri, passwordPrompt = { request ->
    // request.wrongPassword: lần trước nhập sai; gọi request.submit(matKhau) để thử lại
})
```

Hoặc đọc trực tiếp: `OfficeReader.read(file, password = "...")`. Việc giải mã chạy ngay trên máy, không cần mạng.
Mật khẩu chỉ nằm trong bộ nhớ khi trình xem đang mở. Nội dung giải mã được ghi tạm vào thư mục cache của app
trong lúc đọc rồi xoá ngay (khi sửa thì xem mục Mật khẩu bên dưới). Tệp DOCX, XLSX, PPTX mã hoá mà nội dung không khớp mã kiểm tra
toàn vẹn (HMAC) đi kèm thì bị coi là hỏng (`DAMAGED`), như Office.

### Tìm chữ

Truyền `OfficeFindState` vào `OfficeViewer`, rồi gọi `open()` (ví dụ từ nút "Tìm" trên thanh tiêu đề) để hiện thanh
tìm kiếm. Mọi chỗ khớp được tô vàng, chỗ đang xem tô cam; nút ▲ ▼ hoặc phím Tìm trên bàn phím chuyển giữa các chỗ khớp
và cuộn tới chỗ đó. Tìm không phân biệt hoa thường và dấu: "tieng viet" tìm thấy "Tiếng Việt".

- Word: đoạn văn, bảng, đầu và chân trang, chú thích.
- Excel: chữ hiển thị của ô (số tìm theo dạng đã định dạng, ví dụ "5,000 ₫"), trên mọi sheet; tự chuyển sang sheet
  có kết quả. Bỏ qua hàng và cột bị ẩn.
- PowerPoint: chữ trong hình và trong bảng, trên mọi slide, và ghi chú của người thuyết trình (khi đang hiện).

```kotlin
val find = rememberOfficeFindState()
IconButton(onClick = { find.open() }) { /* ... */ }
OfficeViewer(uri, findState = find)   // findBar = { ... } để tự làm thanh tìm kiếm
```

`find.matchCount` và `find.current` cho biết số chỗ khớp và chỗ đang xem.

### Liên kết

Liên kết hiện màu xanh, gạch chân; chạm vào để mở.

- Liên kết tới trang web, thư (`mailto:`) hay địa chỉ khác mở bằng ứng dụng xử lý nó, ví dụ trình duyệt. Truyền
  `onLinkClick` để tự xử lý địa chỉ, ví dụ mở trong ứng dụng hoặc hỏi người dùng trước.
- Liên kết trong tài liệu được xử lý ngay trong trình xem: tới bookmark trong Word, tới ô (và sheet) trong Excel, tới
  slide khác trong PowerPoint.
- Word: liên kết thường và trường HYPERLINK, trong DOCX và DOC (DOC chưa có bookmark). Liên kết của mục lục giữ màu
  như Word. Chạm vào dấu chú thích để tới chú thích, chạm vào số đầu chú thích để quay lại chỗ tham chiếu.
- Excel: XLSX và XLS. Ô đích được đóng khung xanh lá như ô đang chọn trong Excel.
- PowerPoint: liên kết trên chữ trong hình và bảng của PPTX, và trong ghi chú.

```kotlin
OfficeViewer(uri, onLinkClick = { url -> /* mở url theo cách của ứng dụng */ })
```

### Chọn và chép chữ

Nhấn giữ để chọn, như ô chữ của Android; thanh nổi của hệ thống có Chép (và Chọn tất cả).

- Word (DOCX, DOC): nhấn giữ chọn một từ; kéo tiếp ngón tay hoặc kéo hai tay cầm ở hai đầu để chọn rộng ra, qua nhiều
  đoạn và nhiều trang. Kéo tới mép trên/dưới màn hình thì tài liệu tự cuộn. Chọn tất cả lấy toàn bộ thân tài liệu,
  không lấy đầu/chân trang. Chữ chép ra giữ xuống dòng giữa các đoạn và dấu tab; các ô cùng hàng của bảng cách nhau
  bằng tab, nên dán vào Excel vẫn thành bảng.
- PowerPoint (PPTX, PPT): như Word, trong một khung chữ hoặc một ô bảng (như PowerPoint, vùng chọn không vượt ra
  ngoài khung đó). Chọn tất cả lấy cả khung. Ghi chú dưới slide chọn như chữ thường của Android, mỗi lần một vùng
  chọn: chọn trên slide thì vùng chọn trong ghi chú mất, và ngược lại.
- Excel (XLSX, XLS, CSV): nhấn giữ một ô để chọn, kéo ngón tay để chuyển sang ô khác; Chép lấy giá trị đang hiển
  thị, đã định dạng (ví dụ `15,220,000 ₫`). Ô gộp được chọn cả vùng.
- Chạm vào chỗ khác để bỏ chọn; lần chạm đó không mở liên kết.

### CSV và TSV

Tệp CSV/TSV mở thành bảng tính một sheet, tên sheet là tên tệp, như Excel. Vì đây là văn bản thường, thư viện chỉ đọc
tệp là bảng khi tên tệp (`.csv`, `.tsv`, `.tab`) hoặc kiểu MIME (`text/csv`, `text/tab-separated-values`…) cho biết;
tệp `.txt` vẫn báo "tệp văn bản thường". Tệp Excel thật bị đặt nhầm đuôi `.csv` vẫn mở như bảng tính.

- Dấu phân cách `,` `;` hoặc tab được tự nhận ra (dòng `sep=;` của Excel cũng được hiểu). Tệp `.tsv` luôn tách bằng tab.
- Bảng mã: UTF-8 (có hoặc không có BOM), UTF-16 có BOM (kiểu "Unicode text" của Excel), còn lại coi là Windows-1258.
- Ô trong dấu ngoặc kép có thể chứa dấu phân cách, `""` và xuống dòng; hàng có ô nhiều dòng tự cao lên.
- Số, ngày, giờ căn phải; TRUE/FALSE căn giữa; chữ hiển thị đúng như trong tệp (không cắt số 0 đầu hay tự đổi
  định dạng làm hỏng mã/SĐT). Ô bắt đầu bằng `=` được tính với cùng bộ hàm như định dạng có điều kiện (SUM, AVERAGE,
  IF, MIN, MAX, COUNT, ngày…); công thức không hỗ trợ hoặc chuỗi giả công thức như `===` giữ nguyên văn. Độ rộng cột
  vừa với chữ của 2.000 dòng đầu (tối đa 60 ký tự).
- Tệp lớn hiện 200 dòng đầu ngay, kèm thanh tiến trình như bảng tính lớn. Tệp 14 MB, 150.000 dòng × 7 cột đọc xong
  sau khoảng 4 giây trên máy ảo (bản release, sau khi ứng dụng mở).

Khi đọc từ luồng, truyền tên hoặc kiểu MIME để thư viện biết đó là CSV:

```kotlin
OfficeReader.read(input, cacheDir, fileName = "bao_cao.csv")
```

### Bảng tính lớn

Trong lúc đọc, `OfficeViewer` hiện thanh tiến trình kèm phần trăm. `loading` nhận tiến độ từ 0 đến 1, hoặc `null`
khi chưa biết, để tự làm giao diện chờ:

```kotlin
OfficeViewer(uri, loading = { progress -> /* progress: Float? */ })
```

Với trang tính lớn (phần XML của trang trên 2 MB), trang đang mở được đọc trước, và 200 dòng đầu hiện ngay khi đọc xong.
Một thanh tiến trình mảnh nằm ở mép trên cho tới khi đọc hết. Khi bảng đầy đủ thay vào, vị trí cuộn và mức phóng
được giữ nguyên. Tệp 50.000 dòng × 10 cột hiện trang đầu sau khoảng 0,25 giây và đọc xong sau khoảng 1,6 giây trên
máy ảo (bản release).

Khi tự đọc, truyền `ReadProgress` để nhận tiến độ và bản xem trước. Ném lỗi trong `onProgress` để dừng đọc giữa chừng:

```kotlin
OfficeReader.read(file, progress = object : ReadProgress {
    override fun onProgress(fraction: Float) { /* luồng nền */ }
    override fun onPreview(document: OfficeDocument) { /* các dòng đầu của trang đang mở */ }
})
```

## Chỉnh sửa, tạo mới và chuyển đổi

Truyền `editState` để sửa được DOCX, XLSX, PPTX, CSV và TSV. Không truyền thì trình xem chỉ đọc.

```kotlin
val edit = rememberOfficeEditState(enabled = false)
OfficeViewer(uri, editState = edit)

edit.enabled = true                 // bật chế độ sửa
when (edit.save(context)) {         // gọi trong coroutine
    SaveResult.Saved -> …
    SaveResult.NeedsSaveAs -> …     // mở hộp thoại CreateDocument với edit.suggestedMimeType và
                                    // edit.suggestedFileName, rồi gọi edit.saveAs(context, uri)
    SaveResult.Conflict -> …        // tệp đã bị sửa ở nơi khác, xem dưới đây
    is SaveResult.Failed -> …
}
```

### Tệp bị sửa ở nơi khác

Trước khi ghi đè, `save` so thời điểm sửa đổi (`COLUMN_LAST_MODIFIED` với `content://`) và kích thước của tệp với lúc mở hoặc lần lưu
trước. Tệp nằm trên máy (Downloads, bộ nhớ, media) thì hỏi thẳng tệp thật, vì thông tin hệ thống lưu lại có thể đã cũ. Nếu khác, hoặc nơi chứa tệp không cho biết thời điểm, thì so tiếp nội dung, nên ổ đĩa đám mây chỉ đổi ngày sau khi tải lên
không bị báo nhầm. Nội dung đã khác thì `save` trả về `SaveResult.Conflict` và không ghi gì. App hỏi người dùng rồi gọi một trong hai:

```kotlin
edit.save(context, overwrite = true)   // ghi đè bản đang có
edit.saveAs(context, uri)              // lưu thành bản sao; các lần lưu sau ghi vào bản sao
```

`save` chỉ so sánh ngay trước khi ghi: bản sửa xảy ra đúng trong lúc đang ghi thì không phát hiện được.

### Ghi thay đổi (Track Changes) trong DOCX

```kotlin
edit.commentAuthor = "Lan"            // tên ghi trên thay đổi và bình luận
edit.trackChanges = true              // từ đây: w:ins, w:del, w:rPrChange, w:pPrChange, w:cellIns, w:cellDel
edit.changes                          // các thay đổi chưa xử lý: kind, author, date, text
edit.resolveChanges(edit.changes, accept = true)    // false để từ chối; hoàn tác được bằng một lần undo()
```

Chữ thêm hiện màu xanh gạch chân, chữ xoá màu đỏ gạch ngang, dấu xuống đoạn được thêm hoặc xoá hiện là ¶,
chữ đổi định dạng có nền tím nhạt, cả khi chỉ xem. Khi sửa,
thanh trên cùng có nút "Ghi thay đổi" và nút "± số thay đổi" để duyệt, chấp nhận hoặc từ chối từng cái hay tất cả.
Tệp có bật sẵn `w:trackRevisions` thì chế độ này tự bật khi mở; bật hay tắt trong app không ghi lại vào tệp.

- Xoá chữ do chính mình vừa thêm thì chữ mất hẳn, như Word. Xoá chữ người khác thêm thì được ghi là một thay đổi.
- Đổi đậm, nghiêng, gạch chân, màu, cỡ chữ, tiêu đề và danh sách được ghi kèm định dạng gốc, và mô tả khi duyệt (như "Đậm, cỡ 14").
  Sửa nhiều lần, kể cả bởi nhiều người, vẫn là một thay đổi giữ định dạng gốc đầu tiên và mang tên người sửa sau cùng; đổi lại như cũ thì
  thay đổi mất đi. Chữ do chính mình vừa thêm không ghi thay đổi định dạng.
- Thêm, xoá hàng, cột và xoá bảng được ghi thành thay đổi: ô thêm có nền xanh, ô xoá có nền đỏ và còn đó cho tới khi được chấp nhận.
  Cả hàng, cả cột hay cả bảng được duyệt như một thay đổi, kèm chữ bên trong. Xoá hàng, cột do chính mình vừa thêm thì mất hẳn.
- Bản thân Word không ghi lại việc xoá cột. App ghi bằng `w:cellIns`, `w:cellDel` của chuẩn OOXML; chưa thử mở các tệp này bằng Word thật.
  Mỗi ô chỉ giữ được một dấu: xoá cột do người khác vừa thêm thì dấu "đã xoá" thay cho dấu "đã thêm".
- Thay đổi định dạng của bảng có sẵn trong tệp được liệt kê là "định dạng bảng" và duyệt được. Thay đổi của khổ trang được giữ nguyên
  nhưng không hiện.
- Thay đổi trong đầu/chân trang, chú thích và vùng bị khoá không xử lý được trong app.
- Ô đang sửa không hiện chữ đã xoá; đóng ô sửa để thấy lại.

### Mật khẩu

DOCX, XLSX và PPTX mở bằng mật khẩu thì khi lưu vẫn được mã hoá bằng mật khẩu đó (kiểu Agile của Office 2010 trở lên: AES-256,
SHA-512). Tệp khoá kiểu Standard của Office 2007 cũng được lưu lại bằng kiểu Agile.
Muốn đổi, đặt mới hoặc gỡ:

```kotlin
edit.setPassword("mật khẩu mới")    // null để gỡ; có hiệu lực từ lần lưu tới
edit.hasPassword                    // lần lưu tới có mã hoá không
OfficePasswordDialog(edit, onDismiss = { … })   // hộp thoại có sẵn, dùng khi edit.canSetPassword
```

Hoàn tác không đổi lại mật khẩu. CSV và TSV không đặt được mật khẩu. Trong lúc sửa, bản đã giải mã nằm trong thư mục cache riêng của
app và được xoá khi đóng tệp; nếu app bị tắt đột ngột thì bản này có thể còn lại trong cache.

### Tính công thức khi sửa XLSX

Sau mỗi lần sửa, chỉ những công thức phụ thuộc vào ô vừa đổi (trực tiếp hay qua ô khác, kể cả ở sheet khác và sheet ẩn) được
tính lại, theo đúng thứ tự; kết quả hiện ngay trên lưới và được ghi vào tệp khi lưu. Các ô còn lại giữ giá trị của tệp.
Excel vẫn tự tính lại toàn bộ khi mở tệp đã lưu.

- Tham chiếu sang sheet khác (`'Tháng 1'!A1`), cả cột/hàng, tên vùng của cả tệp hoặc của riêng một sheet.
  Thêm hoặc xoá hàng, cột thì tham chiếu ở mọi sheet, trong tên vùng, định dạng có điều kiện, kiểm tra dữ liệu và vùng số liệu của biểu đồ dời theo.
- Hàm: điều kiện (IF, IFS, SWITCH, IFERROR, IFNA, AND, OR…), tổng hợp (SUM, AVERAGE, COUNT, SUBTOTAL, SUMPRODUCT, STDEV, RANK…),
  theo điều kiện (SUMIF(S), COUNTIF(S), AVERAGEIF(S), MAXIFS, MINIFS), tra cứu (VLOOKUP, HLOOKUP, XLOOKUP, LOOKUP, INDEX, MATCH, XMATCH, CHOOSE,
  OFFSET, INDIRECT kiểu A1 và R1C1),
  làm tròn và toán (ROUND, ROUNDUP, ROUNDDOWN, MOD…), chữ (LEFT, MID, SUBSTITUTE, TEXT, CONCAT, TEXTJOIN…), ngày giờ (DATE, YEAR,
  EDATE, DATEDIF, DAYS360, YEARFRAC, NETWORKDAYS…), tài chính (PMT, PV, FV, NPER, RATE, IPMT, PPMT, CUMIPMT, CUMPRINC, NPV, IRR, MIRR,
  XNPV, XIRR, SLN, SYD, DB, DDB, VDB, PRICE, YIELD, DURATION, MDURATION, DISC, TBILLPRICE, TBILLYIELD, EFFECT, NOMINAL). TODAY, NOW, RAND, RANDBETWEEN được tính lại sau mỗi lần sửa nội dung ô.
- Vùng chỉ biết lúc tính (OFFSET, INDIRECT, `A1:INDEX(A:A,5)`) dùng được trong hàm khác. Như trong Excel, công thức có vùng loại này
  được tính lại sau mỗi lần sửa nội dung ô, cùng những ô phụ thuộc vào nó.
- Mảng động: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY, TRANSPOSE, VSTACK, HSTACK, TOROW, TOCOL, TAKE, DROP, EXPAND, CHOOSEROWS, CHOOSECOLS, WRAPROWS, WRAPCOLS và mọi công thức cho nhiều giá trị (`=A1:A9*2`) tràn ra các ô
  bên cạnh, co giãn theo kết quả. `A1#` là cả vùng tràn, `@A1:A9` là một giá trị. Có ô khác, ô gộp, bảng hay mép sheet chặn thì hiện `#SPILL!`.
  Tệp lưu ra vẫn là mảng động trong Excel. Công thức gõ vào cho hơn 200.000 giá trị không được tính.
- Công thức mảng kiểu cũ (Ctrl+Shift+Enter) giữ nguyên vùng của nó: sửa được công thức, xoá trống ô đầu thì bỏ cả vùng, không thêm hay xoá hàng, cột
  cắt ngang vùng. Không tạo mới được loại này.
- Ô do công thức mảng điền vào không sửa riêng được; app báo ô nào chứa công thức.
- Tham chiếu bảng (Table): `Bang1[Tiền]`, `Bang1[[Đơn giá]:[Tiền]]`, `[@SL]`, `#Headers`, `#Data`, `#Totals`, `#All`. Gõ `[@SL]` trong bảng thì
  tên bảng được thêm vào. Công thức nhắc tới bảng hoặc cột không có được lưu thành chữ, vì Excel coi tệp như vậy là hỏng.
- Thêm, xoá hàng trong bảng thì phạm vi, bộ lọc và công thức của bảng theo đúng; hàng mới có sẵn công thức của cột. Hàng tiêu đề và hàng dữ liệu
  cuối cùng còn lại của bảng không xoá được. Hàng thêm ngay dưới bảng không thuộc về bảng.
- Thêm cột vào giữa bảng thì cột mới tên `Column1`, `Column2`…; thêm ngay bên phải bảng thì không thuộc về bảng. Xoá cột của bảng thì công thức
  dùng cột đó thành `#REF!`. Cột duy nhất còn lại của bảng không xoá được. Cột mới rộng bằng cột bên trái.
- Hàng mới có định dạng của hàng trên, cột mới của cột bên trái (phông, nền, viền, dạng số); hàng đầu tiên của bảng thì theo hàng dữ liệu bên dưới, không theo tiêu đề. Chiều cao hàng không được chép.
- Không thêm được cột khi cột cuối cùng của sheet (XFD) đang có dữ liệu. Thêm, xoá hàng hay cột trong tệp rất lớn cần nhiều bộ nhớ khi lưu hơn là chỉ sửa ô.
- Sửa ô tiêu đề là đổi tên cột, cả trong mọi công thức dùng cột đó; tên trùng được thêm số, tên trống thành `Column1`.
- Lỗi như Excel: `#DIV/0!`, `#N/A`, `#NAME?`, `#REF!`, `#VALUE!`, `#NUM!`, `#SPILL!`, `#CALC!` (hai lỗi sau được lưu là `#VALUE!`). Công thức tham chiếu vòng hiện `#REF!` (Excel hiện 0 kèm cảnh báo);
  tệp bật tính lặp thì giữ giá trị cũ.
- Công thức chưa tính được (hàm khác như BETA.DIST, IMSUM, GETPIVOTDATA; VDB bắt đầu giữa một kỳ; tệp khác) được giữ nguyên.
  Nếu có ô nó dùng đã đổi thì lưới vẫn hiện giá trị cũ, còn giá trị lưu trong tệp bị bỏ để Excel tính lại.
- DATEVALUE, TIMEVALUE và ngày nghỉ viết bằng chữ: đọc được `2024/3/15`, `22-May-2011`, `May 22, 2011` và ngày chỉ có một cách hiểu như `8/22/2011`. `3/4/2024` tuỳ cài đặt của từng máy nên không tính. DOLLAR luôn dùng `$` và kiểu số Mỹ; NUMBERVALUE mặc định dấu thập phân là `.`, dấu nhóm là `,`.
- ACCRINT: không tính khi ngày thanh toán sau kỳ lãi đầu, hoặc khi tắt tính từ ngày phát hành mà kỳ đầu dài hơn một kỳ lãi.
- TREND, GROWTH, LINEST, LOGEST: nhận nhiều biến (mỗi biến một cột hoặc một hàng). Không tính khi vùng có ô trống, khi một biến suy ra được từ các biến khác, hoặc khi hỏi thống kê mà mọi điểm nằm đúng trên đường.
- Phân phối xác suất (chuẩn, Student, khi bình phương, F, nhị thức, Poisson, mũ), hàm ngược, kiểm định, GAMMA, ERF: sai số tương đối dưới 1e-12 so với giá trị tham chiếu tính bằng mpmath, cả ở hai đuôi xa.
- CONVERT theo định nghĩa của từng đơn vị; "u", "eV", "mmHg" giữ giá trị cũ vì tài liệu không nói Excel dùng số nào. DSUM và cùng nhóm: điều kiện là chữ không có dấu khớp với mọi chữ bắt đầu như vậy, "=chữ" mới khớp đúng cả chữ; điều kiện là công thức dưới một tên cột khác thì chưa tính.
- LET: tên biến dùng được trong các biến sau và trong LET lồng nhau, giữ được số, chữ, lỗi, vùng ô và mảng.
- LAMBDA: gọi tại chỗ, qua tên trong LET hoặc qua tên đã đặt của tệp, kể cả tự gọi lại chính nó và tham số bỏ trống `[y]` với ISOMITTED. Không gọi thì ra #CALC!, sai số tham số ra #VALUE!, lồng quá 5.000 lần ra #NUM!. Ô cần hơn 500.000 lần gọi thì không được tính. Ứng dụng chưa có chỗ đặt tên mới.
- MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY: kết quả tràn ra các ô; quá 200.000 giá trị thì không tính. Nhận cả tên hàm thay cho LAMBDA, như `BYROW(A1:C2,SUM)` hay `LET(f,SUM,f(A1:A3))`.
- Công thức gõ dở (thiếu ngoặc, thiếu vế) và LET mà Excel không nhận (thiếu phần, tên biến giống ô như `A1`, `c`) được lưu thành chữ.

### Tệp DOC, XLS, PPT cũ

Tệp cũ được sửa trên một bản sao `.docx`, `.xlsx` hoặc `.pptx`; tệp gốc không bao giờ bị ghi. Khi `edit.enabled` bật lên
với tệp cũ (`edit.needsConversion`), trình xem hiện hộp thoại báo trước, và chỉ chuyển sang bản sao khi người dùng đồng ý.
Nếu `editState` tạo ra với `enabled = true` (mặc định) thì hộp thoại hiện ngay khi mở tệp cũ. Lần lưu đầu tiên luôn trả về
`NeedsSaveAs`. Muốn tự làm hộp thoại thì truyền `convertPrompt`:

```kotlin
OfficeViewer(uri, editState = edit, convertPrompt = { request ->
    // request.from, request.to, request.hasPassword, request.isConverting, request.error
    // request.macros khác null khi tệp có macro; request.macros.signed: macro có chữ ký số
    // gọi request.confirm() để tạo bản sao không macro, request.confirmWithMacros() để giữ macro, request.cancel() để ở lại chế độ đọc
})
```

Chuyển đổi không cần giao diện (gọi ở luồng nền): `OfficeWriter.convert(source, target, password)`.

Tệp có macro thì hộp thoại hỏi lưu bản không macro (mặc định) hay bản giữ macro, khi đó bản sao là `.docm`, `.xlsm` hoặc `.pptm`. Không qua giao diện
thì hỏi `OfficeWriter.macros(source)` rồi truyền `keepMacros = true`. Macro được chép nguyên vẹn, không bao giờ chạy; chữ ký số của macro bị bỏ. Mở, sửa và lưu
tệp `.docm`, `.xlsm`, `.pptm` cũng giữ nguyên macro. Chưa chuyển: nút bấm và điều khiển trên trang, trang macro Excel 4, thanh công cụ và phím tắt của Word.
Bản sao có macro chưa được mở thử bằng Microsoft Office thật.

Bản sao giữ chữ và định dạng, danh sách, bảng, ảnh, chú thích, bình luận, đầu/chân trang (Word); giá trị, công thức, định dạng
số, vùng gộp, định dạng có điều kiện, trang tính ẩn, tên vùng (Excel); hình, ảnh, nền và ghi chú (PowerPoint). Biểu đồ trong XLS vẫn là biểu đồ thật, nối với các ô (xem mục "Biểu đồ"). Biểu đồ trong DOC và PPT
cũng vậy, kèm sổ tính chứa số liệu; biểu đồ không đọc được số liệu thì thành ảnh lưu kèm. SmartArt vẫn là SmartArt sửa được trong Office nếu tệp cũ có lưu kèm bản vẽ của nó, không thì thành ảnh. Không giữ: hình vẽ và ảnh trên trang tính XLS (trừ biểu đồ, SmartArt), nhiều kiểu chữ trong cùng một ô XLS. Tệp cũ có mật khẩu thì bản sao giữ mật khẩu đó. Công thức mảng và công thức
trỏ sang tệp khác thành giá trị; ảnh, biểu đồ, SmartArt, hình vẽ và hộp chữ đặt nổi trong DOC vẫn nổi, đúng chỗ, giữ kiểu bao chữ và đường viền; hộp chữ thành hình của Word 2010 trở lên, sửa được chữ trong Word (Word cũ hơn không hiện); hình trang trí của slide master thành hình
trên từng slide.

### Tạo tệp mới

```kotlin
OfficeViewer(newDocument = OfficeFormat.DOCX, editState = edit)   // hoặc XLSX, PPTX
```

Tài liệu trắng mở thẳng vào chế độ sửa và chưa nằm trong tệp nào (`edit.hasFile` là `false`) cho tới khi lưu. Để ghi một tệp
trắng ra đĩa: `OfficeWriter.createBlank(OfficeFormat.XLSX, file)`.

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
| Word | Trang thật (khổ giấy, lề), đầu/chân trang, số trang, bảng, ảnh (kể cả EMF/WMF), biểu đồ, SmartArt, danh sách, tab stop, chú thích cuối trang và cuối tài liệu, bình luận, phóng to bằng hai ngón |
| Excel | Lưới ô, độ rộng cột/cao hàng, ô gộp, màu nền, viền, định dạng số/ngày, chữ tràn sang ô trống, nhiều sheet, ảnh (kể cả EMF/WMF), biểu đồ, SmartArt, cố định hàng/cột tiêu đề, định dạng có điều kiện, bình luận |
| PowerPoint | Vị trí chính xác, theme/master/layout, hình khối, bảng, ảnh (kể cả EMF/WMF), biểu đồ, SmartArt, gradient, xoay/lật, ghi chú của người thuyết trình |

### Chú thích cuối trang và cuối tài liệu (Word)

Đọc được trong cả DOCX và DOC.

- **Chú thích cuối trang (footnote):** nằm ở chân đúng trang có dấu tham chiếu, dưới một đường kẻ ngắn như Word.
  Dòng chữ có dấu tham chiếu được chuyển sang trang sau nếu chân trang không còn đủ chỗ cho chú thích của nó, kể cả
  dấu nằm trong bảng.
- **Chú thích cuối tài liệu (endnote):** nằm ngay sau đoạn cuối, cũng dưới một đường kẻ ngắn.
- **Đánh số:** theo thứ tự xuất hiện. Mặc định footnote đánh 1, 2, 3…, endnote đánh i, ii, iii… Với DOCX, kiểu số và số
  bắt đầu đặt trong tệp được áp dụng. Dấu do tác giả tự gõ (ví dụ `*`, `†`) hiện đúng như gõ và không chiếm số.

### Bình luận (Word và Excel)

Đọc được trong DOCX, DOC, XLSX và XLS. Chạm vào chỗ được đánh dấu để mở thẻ xem tên người viết, ngày (nếu có) và nội dung bình luận; chạm ra ngoài hoặc nút "Đóng" để tắt.

- **Word (DOCX, DOC):** đoạn chữ có bình luận được tô nhẹ màu vàng cam kèm gạch chân mảnh; đoạn có nhiều bình luận chồng nhau hiện tất cả trong cùng thẻ.
- **Excel (XLSX, XLS):** ô có bình luận hiện tam giác đỏ ở góc trên bên phải như Excel (kể cả ô trống và ô gộp). XLSX đọc cả ghi chú kiểu cũ (`comments`) và bình luận theo luồng của Excel 365 (`threadedComments`, hiện cả phản hồi). Khi một ô có cả liên kết lẫn bình luận, chạm góc trên bên phải để xem bình luận và chạm phần còn lại để mở liên kết.

### Ghi chú của người thuyết trình (PowerPoint)

Đọc được trong cả PPTX và PPT. Ghi chú hiện trong một ô có nhãn "Ghi chú" ngay dưới slide của nó, như chế độ Notes
Page của PowerPoint, nhưng là chữ đọc thường vừa màn hình điện thoại: giữ chữ đậm, nghiêng, gạch chân, gạch ngang, màu
chữ, tô nền, gạch đầu dòng, số thứ tự và thụt lề theo cấp; không giữ cỡ chữ và phông chữ. Slide không có ghi chú hoặc
ghi chú rỗng thì không hiện ô. Khi tìm được chữ nằm sâu trong một ghi chú dài, trình xem cuộn tới đúng đoạn đó.

Để chỉ xem slide, tắt ghi chú (tìm kiếm khi đó cũng bỏ qua ghi chú):

```kotlin
OfficeViewer(uri, showSlideNotes = false)
```

### Cố định hàng/cột tiêu đề

Trang tính đặt Freeze Panes trong Excel (XLSX và XLS) giữ các hàng trên cùng và cột bên trái đứng yên khi cuộn,
kèm đường chia màu xám như Excel. Chữ tràn không vượt qua đường chia. Ô tìm thấy và ô bấm vào liên kết được cuộn ra
phần nhìn thấy, không bị che dưới vùng cố định. Khi phóng to hoặc trên màn hình hẹp, nếu vùng cố định chiếm quá 60%
chiều rộng hoặc chiều cao thì phần đó cuộn như bình thường, để vẫn còn chỗ xem dữ liệu. Kiểu chia đôi cửa sổ (Split)
mà không cố định thì được hiển thị như trang tính thường.

### Định dạng có điều kiện

Luật định dạng có điều kiện của Excel được áp dụng khi mở tệp, theo thứ tự ưu tiên như Excel (luật trên đặt
trước từng thuộc tính, "Stop If True" dừng các luật dưới):

- So sánh giá trị ô (lớn hơn, nằm giữa…, kể cả so với một ô khác), chứa/không chứa/bắt đầu/kết thúc bằng chữ,
  ô trống, ô lỗi, trên/dưới trung bình, top/bottom N (số hoặc %), giá trị trùng/duy nhất, ngày trong khoảng
  (hôm nay, tuần này, tháng trước…).
- Luật bằng công thức: số, chữ, tham chiếu ô cùng trang (tương đối và tuyệt đối), phép tính, so sánh và các hàm
  AND, OR, NOT, IF, MOD, ROW, COLUMN, ISBLANK, ISNUMBER, ISTEXT, ISERROR, LEN, TRIM, LEFT, RIGHT, SEARCH, FIND,
  SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTIF, TODAY, WEEKDAY… Công thức dùng hàm khác, tham chiếu trang
  khác hoặc tên định nghĩa thì luật đó được bỏ qua, tệp vẫn mở bình thường.
- Thang màu 2 và 3 màu, thanh dữ liệu (kiểu Excel 2007 và Excel 2010: màu đặc, viền, giá trị âm với trục,
  ẩn số).
- Tệp XLS cũ: luật so sánh giá trị và luật công thức (hai loại định dạng này có).

### Biểu đồ

Vẽ biểu đồ cột, thanh ngang, đường, vùng, tròn, vành khuyên, phân tán, radar, bong bóng và bề mặt (cả kiểu cộng dồn và cộng dồn 100%,
trục phụ bên phải) trong sheet Excel, trong trang Word (cùng dòng chữ hoặc đặt nổi) và trên slide PowerPoint. Số liệu lấy từ giá
trị lưu sẵn trong tệp, nên biểu đồ giống lần lưu cuối. Màu, cỡ chữ, khoảng cách cột và thang trục theo tệp, còn chỗ
nào tệp không ghi thì theo mặc định của Office 2013 trở lên.

Radar có đủ ba kiểu: đường, có điểm và tô kín. Bong bóng tính cỡ theo diện tích hay đường kính, tỉ lệ cỡ và giá trị âm như tệp ghi;
bong bóng nhỏ luôn vẽ sau bong bóng lớn nên không bị che. Khi trộn với cột hoặc đường, điểm có tọa độ X theo trục X riêng nếu biểu đồ có trục đó,
không thì theo số thứ tự hạng mục, như Excel. Trộn với thanh ngang thì X của điểm theo trục giá trị của thanh (hoặc trục X riêng), còn Y theo trục dọc riêng bên phải,
không có trục đó thì theo số thứ tự hạng mục. Bong bóng 3-D vẽ phẳng, và thang trục tự động có thể lệch chút ít so với Excel.

Trong các loại có từ Office 2016, thư viện vẽ thác nước (cột tổng, đường nối), phễu, histogram, Pareto, treemap, sunburst và box-and-whisker. Histogram tự chia khoảng theo
quy tắc Scott như Excel, hoặc theo độ rộng, số khoảng và hai khoảng ở đầu, cuối ghi trong tệp. Tệp Excel không lưu sẵn số liệu cho các loại
này nên số liệu lấy từ ô lúc mở tệp; sửa ô thì biểu đồ chỉ đổi khi mở lại tệp.

Treemap và sunburst hiện phân cấp nhiều tầng, mỗi nhánh ngoài cùng một màu; ô nhãn trống lấy theo hàng trên, nhãn không đủ chỗ thì bỏ.
Box-and-whisker tính tứ phân vị theo kiểu ghi trong tệp (gồm hoặc không gồm trung vị), điểm cách hộp quá 1,5 lần chiều cao hộp là ngoại lai.

Biểu đồ bề mặt có đủ bốn kiểu: 3D tô màu, 3D khung dây, contour tô màu và contour chỉ có đường. Mỗi khoảng giữa hai vạch của trục giá trị
là một dải màu, chú giải ghi đúng các khoảng đó. Góc xoay, góc nghiêng, phối cảnh, chiều sâu và màu dải theo tệp; ô trống tính là 0 như Excel.
Lưới có hơn 100 hàng hoặc cột được lược bớt khi vẽ, nên một đỉnh rất hẹp có thể không hiện. Độ sáng tối của mặt 3D chỉ gần giống Office.

Biểu đồ trong tệp XLS (kể cả trang chỉ chứa biểu đồ) hiện như trong tệp XLSX, và khi chuyển sang XLSX thì vẫn nối với các ô: đổi số trong Excel thì
biểu đồ đổi theo. Màu để "tự động" lấy theo bảng màu của Excel 2003. Trang chỉ chứa biểu đồ thành trang tính thường có biểu đồ đó. Trong bản chuyển,
màu đường là màu gần nhất trong bảng màu của tệp cũ. Biểu đồ không đọc được thì hiện khung báo và không có trong bản chuyển.

Biểu đồ nhúng trong tệp DOC và PPT, làm bằng Microsoft Graph hoặc là trang biểu đồ của Excel, được vẽ từ số liệu của nó, đúng chỗ và đúng cỡ. Loại khác hoặc
dữ liệu hỏng thì hiện ảnh lưu kèm, không có ảnh thì hiện khung báo. Bảng tính Excel nhúng và đối tượng hiện bằng biểu tượng vẫn hiện bằng ảnh, vì đó không phải biểu đồ.
Biểu đồ bị cắt bớt trên slide cũng hiện bằng ảnh. Biểu đồ và SmartArt đặt nổi trong tệp DOC cũng hiện như vậy, đúng chỗ của chúng.
Khi chuyển sang DOCX hoặc PPTX, biểu đồ vẽ được từ số liệu vẫn là biểu đồ thật, cùng vị trí và cỡ, kèm sổ tính Excel để sửa số liệu trong Word hay PowerPoint. Hàng, cột
mà biểu đồ Graph bỏ qua thì ẩn trong sổ tính đó. Biểu đồ hiện bằng ảnh, hoặc bị xoay trên slide, thì bản sao giữ ảnh.

Trục logarit vẽ theo lũy thừa của cơ số ghi trong tệp. Biểu đồ 3-D (trừ bề mặt) vẽ phẳng.

Biểu đồ pie-of-pie và bar-of-pie có phần phụ bên cạnh, tách lát theo vị trí, giá trị, phần trăm hoặc tùy chỉnh như trong tệp. Khi tệp để tự động thì
khoảng một phần ba số điểm cuối nằm ở phần phụ; Excel không công bố cách nó tự chọn, nên có thể lệch một lát.

Đường xu hướng có đủ sáu kiểu (tuyến tính, mũ, logarit, đa thức, lũy thừa, trung bình trượt), kể cả hệ số chặn cố định, phần kéo dài, phương trình và R².
Biểu đồ cộng dồn và biểu đồ 3-D không vẽ đường này. Đường mà số liệu không cho phép, như kiểu mũ với số âm, thì bỏ, biểu đồ vẫn hiện.

Thanh sai số có đủ năm cách tính (cố định, phần trăm, độ lệch chuẩn, sai số chuẩn, tùy chỉnh), dọc và ngang, trừ trên biểu đồ 3-D. Thanh của tệp XLS, DOC và PPT được giữ khi chuyển đổi.

## Chưa hỗ trợ

Ảnh, biểu đồ và SmartArt nổi trong tệp DOC hiện đúng chỗ, kể cả trong đầu trang, chân trang và nhóm hình. Trong DOC và DOCX, chữ
chạy quanh khung hoặc đường viền của chúng (hai bên, một bên, hoặc trên và dưới). Bảng vừa chỗ trống bên cạnh vật thì đứng cạnh vật, không vừa thì xuống dưới. Hộp chữ và hình vẽ trong DOC và DOCX hiện đúng chỗ, cả nhóm, xoay, mũi tên và kiểu cũ VML; chữ trong đó tìm, chọn được, và trong DOCX thì sửa được như đoạn văn thường (kể cả ghi thay đổi); khi lưu, cả hai bản của hộp mà Word giữ trong tệp đều đổi theo. Word không có bình luận trong hộp chữ; chữ của WordArt kiểu cũ VML, của hộp trong đầu/chân trang và của hộp có hai bản khác nhau thì chỉ xem được. Chữ của các hộp nối nhau chảy từ hộp này sang hộp kế tiếp; trong DOC và bản đổi từ DOC thì chia ở chỗ tệp ghi. WordArt, gồm cả hình mờ của trang, lấp đầy khung với phông, màu và viền ghi trong tệp; kiểu uốn chỉ gần giống Word, kiểu nút và vòng nhẫn hiện chữ thẳng, bóng, phát sáng, phản chiếu và nổi khối 3 chiều chưa vẽ. Chữ có viền, chữ rỗng và chữ màu chuyển hiện đúng trên trang; WordArt cũ tô bằng ảnh hoặc hoa văn thì chưa hiện ảnh đó. Hình có sẵn vẽ theo định nghĩa của chuẩn Office Open XML, hình tự vẽ vẽ theo đường ghi trong tệp; hình có đường vẽ hỏng chỉ hiện chữ. Trong DOC và PPT, mũi tên gập, cong, tròn và dải băng cong đã chỉnh điểm điều khiển được vẽ ở dạng mặc định. Ảnh xoay, lật và cắt đúng như tệp, trừ ảnh cắt theo hình khác hình chữ nhật thì vẫn hiện đủ góc. Vật nổi trong ô của bảng lấy vị trí theo ô, hoặc theo trang khi tệp của Word 2010 trở về trước nói vậy.

Còn thiếu: biểu đồ bản đồ (hiện ảnh Office lưu sẵn trong DOCX/PPTX nếu có, không thì hiện khung
"Chưa hiển thị được biểu đồ"), SmartArt không có sẵn bản vẽ dự phòng (`drawing*.xml`; trong tệp DOC/XLS/PPT cũ thì hiện ảnh Office lưu sẵn), lệnh đồ họa GDI+ (EMF+) và tô hoa văn/gradient trong EMF/WMF,
hình vẽ trong XLS, tính lại công thức khi chỉ xem (dùng giá trị đã lưu trong tệp; xem mục "Tính công thức khi sửa XLSX"), liên kết trong tệp PPT cũ và liên kết gắn vào cả hình (không phải chữ) trên slide,
chọn một vùng nhiều ô trong Excel, chọn chữ qua nhiều khung trên một slide, bộ biểu tượng (icon set) và
định dạng số trong định dạng có điều kiện, luật kiểu Excel 2007 trở lên lưu trong tệp XLS. Với chú thích Word: đánh số lại
từ đầu mỗi trang hoặc mỗi phần, endnote đặt cuối mỗi phần thay vì cuối tài liệu, kiểu số chú thích tự chọn trong tệp DOC
(luôn dùng 1, 2… và i, ii…), và tách một chú thích quá dài sang trang sau (chú thích dài gần bằng cả trang được đặt
trọn ở trang có tham chiếu và có thể tràn xuống lề dưới). Với bình luận: trạng thái đã giải quyết (resolved) và phân cấp trả lời của Word, bình luận trong PowerPoint. Với ghi chú PowerPoint: hình, ảnh và bảng đặt trên trang ghi
chú (chỉ lấy chữ), liên kết trong ghi chú của tệp PPT cũ.

## Kiểm thử

```bash
./gradlew :officeviewer:testDebugUnitTest
```

## Giấy phép

[MIT](LICENSE). Định nghĩa hình có sẵn lấy từ Apache POI theo giấy phép Apache 2.0, xem [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).

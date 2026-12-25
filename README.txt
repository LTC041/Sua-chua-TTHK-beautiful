QUẢN LÝ SỬA CHỮA TTHK

Cấu trúc file:
- index.html / index.css / index.js: màn hình import Excel, danh sách hồ sơ, cửa sổ soạn & in, lịch sử.
- history-store.js: kho lưu lịch sử hồ sơ đã in (IndexedDB + nén gzip).
- history-legacy.css: định dạng cũ, chỉ để xem / in lại hồ sơ lưu trước 03/11/2026.
- docx-export.js: xuất hồ sơ ra file Word (.docx), không cần thư viện ngoài.
- A4.html: nội dung 5 biểu mẫu (tờ trình, BB kiểm tra trước/sau sửa chữa, phiếu báo hỏng, BB thu hồi).
- A4.css: định dạng biểu mẫu, giao diện soạn thảo (chỉ trên màn hình) và định dạng khi in.
- A4.js: bảng điều khiển soạn hồ sơ (cấu hình mặc định nằm ở đầu file).

TRANG DANH SÁCH (index.html)
- "Nhập Excel" ở góc trên, hoặc kéo thả file .xlsx vào bất kỳ đâu trên trang.
  Báo số đơn vị đã nhập và số dòng bị bỏ qua vì thiếu thông tin.
- 4 thẻ tổng quan: số đơn vị, số hồ sơ đã in, số hồ sơ in trong tháng, lần in gần nhất.
- Ô tìm kiếm (Ctrl+K hoặc phím /): tìm không cần gõ dấu; Esc để xoá.
- Cột "Lần in gần nhất" cho biết đơn vị nào đã in hồ sơ (theo lịch sử).
- "Soạn hồ sơ" (hoặc bấm đúp vào dòng) để mở cửa sổ soạn; các nút Lịch sử, Xuất Word,
  In hồ sơ nằm ở thanh trên cùng của cửa sổ. Esc để đóng.
- Trên điện thoại, danh sách hiện dạng thẻ.

SOẠN HỒ SƠ (bảng điều khiển bên trái trang A4)
- Thông tin đơn vị: lấy từ Excel, sửa được cho hồ sơ đang soạn.
  Bấm "Lưu vào danh sách" để giữ thay đổi cho các lần sau (nhập lại Excel sẽ ghi đè).
- Thiết bị sửa chữa: nhập một lần, tự hiện ở cả hai biên bản kiểm tra và phiếu báo hỏng.
- Ngày tháng & số văn bản: năm tự lấy năm hiện tại; để trống để chừa chỗ viết tay.
  Ngày < 10 và tháng 1, 2 tự thêm số 0 (theo Nghị định 30/2020).
- Viết tắt phòng: tự lấy theo tên phòng ban, điền sau "TTr-" (Số:    /TTr-KH) và ở dòng
  "- Lưu: KH (03b)." của tờ trình. Gõ vào ô "Viết tắt phòng" để đổi riêng cho hồ sơ này.
  Phòng chưa có trong danh sách thì ô "Cần kiểm tra" sẽ nhắc.
- Người ký cố định (Phòng KH, Phòng BĐKT, đại diện chức năng, kho, kế toán...):
  sửa cho hồ sơ này, hoặc bấm "Lưu làm mặc định" để dùng cho các hồ sơ sau.
- BB kiểm tra trước sửa chữa: Phòng BĐKT ký là Nguyễn Văn Toàn. Khi đơn vị là Phòng BĐKT,
  cột "Đơn vị sử dụng" tự đổi sang Nguyễn Đức Dũng (ô "Đơn vị sử dụng – BB trước sửa chữa,
  khi đơn vị là Phòng BĐKT"; để trống thì dùng tên trong Excel). BB sau sửa chữa không đổi.
- Quy tắc tự động (mỗi dòng một mục):
  + Lãnh đạo đơn vị luôn ẩn tên khi in.
  + Người đề nghị không cần cột ký đơn vị trên tờ trình.
  + Người đề nghị trùng kế toán tài sản thì bên giao BB thu hồi tự đổi sang người thay.
  + Chữ viết tắt phòng ban, mỗi dòng "Tên phòng: viết tắt" (vd. "Kế hoạch: KH").
    Không phân biệt hoa thường, có dấu hay không, có chữ "Phòng"/"Trung tâm" hay không.
    Thêm phòng mới thì thêm một dòng rồi bấm "Lưu làm mặc định".
- Văn bản cần in: bỏ chọn trang không cần in (ghi nhớ cho lần sau).
- Ô "Cần kiểm tra" liệt kê mục còn thiếu; khi bấm In cũng sẽ nhắc lại.

TRÊN TRANG A4
- Chữ tô xanh: dữ liệu tự điền, bấm vào để nhảy tới ô nhập bên trái.
- Ô viền nét đứt: gõ trực tiếp. Với đoạn soạn sẵn (Căn cứ, Kính gửi, Nơi nhận, kết luận,
  chức danh ký...) sẽ hiện thanh "Lưu làm mẫu" / "Về mẫu gốc" để đổi nội dung mặc định
  mà không cần sửa code.
- Bảng: rê chuột vào dòng để thêm (+) / xoá (×) đúng dòng đó; Ctrl+Enter thêm dòng bên dưới.
  Nút "+ Thêm dòng" hiện ngay dưới bảng khi rê chuột vào bảng.
  Bảng thu hồi tự điền tên, ĐVT, số lượng từ bảng vật tư của tờ trình (ô tô xanh lá);
  gõ vào ô thì ô đó thôi tự điền.
- Gộp ô như Word: kéo chuột từ ô này sang ô kia (hoặc bấm một ô rồi Shift + bấm ô khác)
  -> bấm "Gộp ô" trên thanh hiện ra. Gộp được theo dòng, theo cột hoặc cả khối.
  + Chữ trong các ô được gộp lại, bỏ ô trống và chữ trùng nhau.
  + Bấm vào ô đã gộp -> "Tách ô" để trả lại như cũ. Esc để bỏ chọn.
  + Không gộp cột STT (số thứ tự luôn đúng). Thêm dòng ở giữa vùng gộp thì ô gộp dài thêm;
    xoá dòng thì ô gộp ngắn lại, chữ vẫn giữ.
  + Gộp tên ở tờ trình: bảng thu hồi vẫn điền tên đó cho từng dòng.
  + Ô gộp giữ nguyên khi in, lưu lịch sử và xuất Word.
- Văn bản dài (nhiều thiết bị):
  + Tự thu gọn để vừa 1 trang: giảm dần khoảng cách, chỗ ký, lề ô bảng, rồi cỡ chữ bảng
    (nhỏ nhất 10) và cỡ chữ 13. Nhãn cạnh tên văn bản ghi "Đã thu gọn cho vừa 1 trang".
    Tắt ở mục "Tuỳ chọn trình bày" nếu muốn giữ trình bày chuẩn.
  + Thu gọn hết mức vẫn không vừa: giữ trình bày bình thường và chia trang ngay trên màn hình
    (nhãn "2 trang"). Trang sau có lề trên/dưới/trái/phải như trang đầu, bảng lặp lại
    dòng tiêu đề, không cắt đôi dòng bảng, ô gộp, đoạn văn; chữ ký luôn đi cùng dòng cuối.
  + Bản in sang trang đúng chỗ đang thấy trên màn hình.
- Ctrl+P: in hồ sơ (vẫn lưu vào lịch sử). Ở hộp thoại in để "Lề: Mặc định" (Margins: Default),
  "Tỷ lệ: Mặc định"; lề trang đã đặt sẵn trên 2cm, dưới 2cm, trái 3cm, phải 2cm.

XUẤT WORD
- Nút "Xuất Word" (cạnh nút In): tải file .docx gồm đúng các văn bản đang chọn in,
  với nội dung đang sửa trên trang A4. Mỗi văn bản là một trang riêng.
- File giữ nguyên bố cục: lề trang (trên/dưới/phải 2cm, trái 3cm), phông Times New Roman,
  cỡ chữ, bảng có viền, đầu trang và các cột chữ ký (dạng bảng không viền).
- Tên được ẩn khi in (vd. lãnh đạo đơn vị) nằm trong Word dưới dạng chữ ẩn:
  không hiện, không in; bật nút ¶ (Show/Hide) trong Word để xem.
- Trong cửa sổ Lịch sử, nút "Word" xuất lại file Word của hồ sơ đã in trước đó.

LỊCH SỬ HỒ SƠ ĐÃ IN
- Lưu trong IndexedDB của trình duyệt, mỗi hồ sơ được nén còn khoảng 10KB.
  Bản lưu chứa luôn định dạng (CSS) lúc in, nên sau này có sửa A4.css thì hồ sơ cũ
  vẫn xem / in lại đúng như bản đã in.
- In lại hồ sơ giống hệt bản gần nhất thì chỉ tăng "số lần in".
- "Sửa": mở lại hồ sơ đã in trong cửa sổ soạn, sửa được như lúc chưa in (thông tin bên trái,
  ngày tháng, số tờ trình, bảng kể cả ô gộp, đoạn đã sửa tay, văn bản đã chọn in).
  + "Lưu thay đổi": cập nhật vào đúng hồ sơ đó trong lịch sử (không in, không tạo bản mới).
  + "In hồ sơ": in và cập nhật hồ sơ đó, tăng số lần in. Lịch sử ghi "đã sửa lúc …".
  + Trong tab "Xem" có nút "Sửa hồ sơ này" (mở lại ở trang Quản lý sửa chữa).
  + Hồ sơ in trước bản này vẫn sửa được: thông tin được đọc lại từ chữ trên trang đã in.
    Riêng hồ sơ lưu theo mẫu cũ (trước 03/11/2026) chỉ xem / in lại được.
- "Xem": mở hồ sơ ở tab mới, có nút "In hồ sơ này" ở góc dưới (nút không in ra giấy).
- "In lại": mở thẳng hộp thoại in, không cần mở tab mới.
- Hồ sơ lưu trước bản nâng cấp 03/11/2026 dùng cấu trúc cũ: tự dùng định dạng cũ trong
  history-legacy.css (không sửa file này).
- "Xuất sao lưu" / "Nhập sao lưu" để backup hoặc chuyển sang máy khác.

Lưu ý:
- Mở index.html để chạy dự án; luôn mở theo cùng một cách (cùng trình duyệt, cùng
  đường dẫn / cổng Live Server) vì dữ liệu và cài đặt lưu theo trình duyệt.
- Thư viện XLSX tải qua CDN nên cần có mạng khi import Excel.

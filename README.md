# TNPro Web – Add-in Word tạo đề Toán (Office.js)

Bản viết lại và cải tiến từ add-in TNPro - Toán 12 (VSTO). Chạy trên **Word cho Windows, Mac và Word trên web** (Microsoft 365 / Office 2021 trở lên).

## Có gì mới so với TNPro cũ

| | TNPro cũ | TNPro Web |
|---|---|---|
| Nền tảng | VSTO, chỉ Word Windows, phải đặt ở `C:\TNPro-Toan 12` | Office.js, Windows / Mac / Web, không cần cài đặt vào ổ C |
| Dạng câu hỏi | Chỉ trắc nghiệm 4 lựa chọn | **Đủ 3 phần đề 2025**: trắc nghiệm, Đúng/Sai, Trả lời ngắn |
| Công thức | Cần MathType | **Equation gốc của Word** (tự chuyển LaTeX `$...$` sang Equation) |
| Ngân hàng | File Access (.accdb) | Lưu trong add-in, **xuất/nhập JSON** để sao lưu, chia sẻ; đã chuyển sẵn 2.766 câu của TNPro |
| Trộn đề | Trộn 1 đề | **Nhiều mã đề** cùng lúc, đảo câu (giữ thứ tự mức độ), đảo phương án, đảo ý Đúng/Sai, tự khóa câu kiểu "Cả A và B" |
| Đáp án | — | **Bảng đáp án tất cả mã đề** cuối file, xuất **CSV**, file đề kèm lời giải (tự sửa "Chọn B" theo phương án mới) |
| Trình bày | Chọn tay 1/2/4 dòng | Tự chọn 4 / 2 / 1 phương án mỗi dòng theo độ dài; mỗi mã đề đánh số trang riêng "Mã đề 101 - Trang 1/3" |
| Kiểm tra | Báo lỗi từng câu | Xem trước toàn bộ, đánh dấu câu thiếu đáp án/phương án, tìm câu trùng |
| Bản quyền | Khóa theo CPU | Không khóa |

## Cài đặt và chạy thử (Windows, cần Word Microsoft 365)

1. Cài [Node.js LTS](https://nodejs.org/).
2. Giải nén thư mục `tnpro-web`, mở **Terminal / PowerShell** trong thư mục đó và chạy:
   ```
   npm install
   npm start
   ```
   Lần đầu sẽ hỏi cài chứng chỉ HTTPS cho `localhost` (chọn **Yes**). Word mở ra với tab **TNPro** trên ribbon → bấm **Mở TNPro**.
3. Dừng: `npm run stop`.

Word trên web / Mac: chạy `npm run dev-server`, rồi trong Word chọn **Trang chủ → Add-in → Thêm add-in → Tải lên add-in của tôi** và chọn `manifest.xml`.

### Dùng lâu dài (không cần chạy `npm start` mỗi lần)
Đưa thư mục `dist/` lên một máy chủ HTTPS bất kỳ (GitHub Pages, máy chủ trường...), rồi tạo manifest trỏ đến địa chỉ đó:
```
node build.mjs --url=https://ten-mien-cua-ban/tnpro/
```
File `dist/manifest.xml` mới dùng để cài cho giáo viên khác (Admin Microsoft 365 có thể triển khai cho cả trường).

## Cách dùng

1. **⚙ → Nạp ngân hàng TNPro Toán 12** để có sẵn 2.766 câu (35 chủ đề) chuyển từ `Nganhang.accdb`.
2. **Nhập**: soạn câu hỏi trong Word theo quy ước rồi bấm **Đọc vùng chọn** / **Đọc cả tài liệu** / **Mở .docx** → xem trước → **Lưu vào ngân hàng**.
   - `Câu 1.` mở đầu câu; có thể chia `PHẦN I`, `PHẦN II`, `PHẦN III`.
   - Trắc nghiệm: `A. ... B. ... C. ... D. ...` (có thể nhiều phương án trên một dòng, cách bằng Tab); **gạch chân** hoặc **tô đỏ** chữ cái đáp án đúng (hoặc dòng `Đáp án: B`, hoặc `Chọn B` trong lời giải).
   - Đúng/Sai: `a) b) c) d)`; gạch chân chữ cái của ý đúng, hoặc dòng `Đáp án: ĐSĐS`.
   - Trả lời ngắn: dòng `Đáp án: 2,5`.
   - `Lời giải` / `Hướng dẫn giải` mở đầu phần lời giải.
   - Mức độ: thẻ `(NB) (TH) (VD) (VDC)` hoặc mã `[2D1-1.1-2]` (số cuối là mức độ).
   - **Chuẩn hóa vùng chọn**: đọc vùng chọn và thay bằng bản trình bày chuẩn (đánh số, căn phương án, giữ đáp án).
3. **Ngân hàng**: lọc theo chủ đề / dạng / loại / mức độ, tìm chữ; chọn câu → **Thêm vào đề**, **Chèn vào Word**, **Sửa thông tin**, **Xóa**; **Xuất/Nhập JSON**; **Tìm câu trùng**.
4. **Ma trận**: thêm dòng (chủ đề, dạng, loại, mức độ, số câu) hoặc **Khung đề 2025** (12 TN + 4 Đ/S + 6 TLN) → **Lấy câu vào đề**. Bảng thống kê cho biết số câu có sẵn.
5. **Tạo đề**: nhập tiêu đề, số mã đề, tùy chọn trộn → **Tạo đề (tài liệu mới)**, **Chèn vào tài liệu này** hoặc **Tải .docx**; **Tải đáp án .csv** cho phần mềm chấm.

## Chuyển ngân hàng Access khác
Cần `mdbtools` (Linux/macOS):
```
node tools/accdb-to-json.mjs Nganhang.accdb nganhang.json
```
Sau đó vào **Ngân hàng → Nhập JSON**.

## Phát triển
- `npm test` – kiểm thử (đọc câu hỏi, trộn đề, khứ hồi Word → ngân hàng → Word).
- `node test/render-sample.mjs mau.docx` – sinh đề mẫu từ ngân hàng.
- Mã nguồn: `src/importer.js` (đọc Word), `src/render.js` + `src/docx.js` (dựng Word), `src/math.js` (LaTeX → Equation), `src/exam.js` (ma trận, trộn đề), `src/taskpane.*` (giao diện).

Thư viện: temml (MIT), mathml2omml (LGPL-3.0), JSZip (MIT/GPL).

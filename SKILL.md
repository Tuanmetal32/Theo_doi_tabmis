---
name: theo-doi-tabmis
description: Theo dõi cấp dự toán đầu tư công trên TABMIS trong Excel - link các sheet "Thông báo duyệt dự toán" (DT_01, DT_02...) sang file biểu kèm theo quyết định phân bổ/ điều chỉnh vốn (1168, 306, 767, 1172, 1282, 1604, 1750...), đối chiếu và tô vàng ô lệch, sửa hàm SUM thừa, đổi tên sheet theo số thông báo, tổng hợp theo mã nguồn (42, 43, 44) ở sheet TONG HOP. Dùng khi người dùng yêu cầu link/ kiểm tra/ đối chiếu số liệu file "tabmis cap dau tu cong", thông báo duyệt dự toán, kế hoạch vốn đầu tư công, quyết định phân bổ hoặc điều chỉnh vốn.
---

# Theo dõi TABMIS - cấp dự toán đầu tư công

Nguồn: quy trình làm cùng người dùng ngày 2026-11-26 trên thư mục
`C:\Users\Tuanmetal32\Documents\theo doi dau tu 2026\` (file chính `2. tabmis cap dau tu cong 2026.xls`).

## 0. Nguyên tắc bắt buộc

1. **Không xóa, không lưu, không đóng file** khi người dùng chưa yêu cầu. Kết thúc mỗi đợt việc phải báo rõ **"chưa lưu"**.
2. **Không sửa file nguồn** (file quyết định). Lỗi trong file nguồn chỉ báo lại cho người dùng: ô nào, nội dung gì.
3. Số liệu trên sheet thông báo **phải được link** bằng công thức, không gõ số tay. Người dùng kiểm tra nhanh bằng **Ctrl+[** để nhảy tới ô nguồn.
4. **Ưu tiên sheet "Biểu kèm theo QĐ"**. Chỉ khi file không có biểu QĐ mới dùng "Biểu kèm theo Tờ trình". Muốn biết sheet nào là biểu QĐ, đọc dòng tiêu đề "(Kèm theo Quyết định số …)" hoặc "(Kèm theo Tờ trình số …)", không đoán theo tên sheet.
   - Ví dụ: file 1172 có sheet `biểu kèm theo QĐ  (3)` nhưng tiêu đề lại ghi Tờ trình 82, nên không dùng sheet này.
5. **Số quyết định ở cột ghi chú:** dự án đã có QĐ phê duyệt **quyết toán** thì lấy QĐ quyết toán (ưu tiên). Chưa có thì lấy QĐ phê duyệt dự án.
6. **Ghép dự án theo mã dự án (cột F)** hoặc tên công trình, **không ghép theo thứ tự dòng**. Thứ tự dòng ở file nguồn và ở sheet thông báo có thể khác nhau; ví dụ hai dòng SVĐ khu vực và đường bao bị đảo.
7. Gặp chỗ nhập nhằng thì hỏi người dùng, không tự quyết. Ví dụ:
   - hai sheet trùng số thông báo;
   - thiếu file quyết định;
   - số liệu khớp một QĐ khác với QĐ ghi ở dòng Lý do chi.
8. Ô bị lệch thì **tô vàng chỉ đúng ô đó** (`Interior.Color = 65535`), không tô cả dòng.
   - Không tô ô trước đây trống mà nay mới có link.
   - Không tô ô chỉ khác dấu cách hoặc dấu câu.
   - Khác biệt về tên công trình chỉ báo lại, không tô.
   - Dòng **mới thêm** vào TONG HOP thì tô vàng cả dòng (A:AE) để người dùng nhận biết.

## 1. Cấu trúc file `2. tabmis cap dau tu cong 2026.xls`

- **Sheet thông báo**: mỗi sheet là một "THÔNG BÁO DUYỆT DỰ TOÁN CẤP NĂM 2026".
  - Ô **A7** ghi "Số: 0x". Ô **A11** ghi "Lý do chi: … theo Quyết định số …". Ô A12 ghi nguồn.
  - Dòng 15 là tiêu đề cột: A Chương, B Loại, C Khoản, D Mã nguồn, E Nội dung, F Mã dự án, rồi đến các cột G/H/(I) theo từng mã nguồn.
  - Dòng 16 là tổng; có thể có thêm dòng tổng nhóm (I. Chuyển tiếp, II. Khởi công mới, A. Giảm, B. Tăng…).
  - Cột ghi số quyết định là **K**. Riêng sheet nào cột K đã có dữ liệu khác (hàm SUM kiểm tra, cột I…) thì dùng **L**.
- **Đặt tên sheet:** `DT_` + số thông báo ở ô A7 (DT_01, DT_02…). **Không đổi tên sheet nháp** (tên có chữ "nháp").
  - Nếu hai sheet trùng số, đọc ngày quyết định ở dòng Lý do chi: sheet nào ngày muộn hơn thì xếp sau (DT_07, DT_08).
  - Không tự sửa ô "Số:" nếu người dùng chưa đồng ý.
- **Sheet TONG HOP**: dòng 3–4 là tiêu đề.
  - Cột G–J: nguồn phân bổ. Cột K–N: đã nhập TABMIS; L = mã 43, M = mã 42, N = mã 44.
  - Mục I (Dự án chuyển tiếp) và mục II (Dự án khởi công mới) mỗi mục có dòng tổng nhóm.
- **Mã nguồn**:
  - 43 = nguồn tỉnh cấp bổ sung theo tiêu chí chấm điểm;
  - 44 = nguồn thu tiền sử dụng đất;
  - 42 = tăng thu, chuyển nguồn, 30% thuế phí, dự phòng ngân sách phường.

  Thứ tự cột G/H **không cố định**; ví dụ ở DT_02, G = 44 và H = 42. Luôn đọc tiêu đề dòng 15 để biết cột nào là mã nguồn nào.

## 2. Bảng nguồn đã xác định (năm 2026)

| Sheet | Lý do chi | File nguồn → sheet | Cột dữ liệu nguồn | Đơn vị nguồn |
|---|---|---|---|---|
| DT_01 | QĐ 1168 | `1168 QD Du toan 2026 (dau tu).xlsx` → `PL 3.1 chuyen tiep` (K=43, L=44, F=QĐ), `PL 3.2 khoi cong 26` (J=43, K=44, F=QĐ) | | triệu đồng (×1.000.000) |
| DT_02 | QĐ 306 | `306 QD bieu chuyen nguon.xlsx` → `PL01-phanbo tang thu` | B tên, L=44, M=42, F=QĐ | đồng |
| DT_04 | QĐ 1172 | `bieu QD 1172 dieu chinh von.xlsx` → `biểu kèm theo QĐ ` | B tên, J giao đầu năm, M giảm, N tăng, C=QĐ | đồng |
| DT_05 | QĐ 767 + 1282 (+657) | `1282 bieu kem theo QD.xlsx` → `b3 dau tu cong (QĐ)` (K=43, I=42, C=QĐ); `767 bieu kem theo quyet dinh.xls` → `QD Biểu 01` (H=44), `QD Biểu 2` (I=44) | | triệu đồng |
| DT_06 | QĐ 1282 | `1282…` → `b3 dau tu cong (QĐ)` | K=43, J=44, C=QĐ | triệu đồng |
| DT_07 | QĐ 767 + 1282 | `1604 QD bieu kem theo.xlsx` → `QĐ` (Q=43, P=44 sau điều chỉnh, C=QĐ) | | triệu đồng |
| DT_08 | QĐ 1750 | `1750 QD  điều chỉnh, bổ sung phân bổ vốn.xlsx` → `biểu kèm theo QĐ ` | L=43, M=44, C=QĐ | đồng |

Lưu ý:
- Tên sheet của file 1172 và 1750 **có dấu cách ở cuối**. Tên file 1750 có **hai dấu cách** sau "QD".
- **DT_07:** số liệu khớp QĐ 1604 (sau điều chỉnh), không khớp QĐ 1282, nên link sang 1604. Đã báo người dùng rằng dòng Lý do chi chưa nhắc tới 1604.
- **QĐ quyết toán:** 12 dự án chuyển tiếp có QĐ quyết toán ở file 1172 (dòng 12–14 và 19–27). 14 dự án khởi công mới có QĐ quyết toán ở file 1750 (dòng 12–14 và 24–34).

Năm khác, hoặc có quyết định mới: làm lại theo mục 3, rồi cập nhật bảng này khi người dùng đồng ý.

## 3. Quy trình link một sheet thông báo

1. **Kết nối Excel đang mở:** `[Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")`. Liệt kê các workbook và trạng thái `Saved`.
2. **Đọc sheet thông báo:** công thức và giá trị cột A–L, dòng 11 đến hết. Lấy số quyết định ở dòng Lý do chi.
3. **Tìm file nguồn** có số QĐ trong tên. Không có thì **dừng và báo người dùng** (người dùng sẽ chép file vào).
4. **Đọc file nguồn bằng một phiên Excel ẩn, chỉ đọc**, để không làm phiền cửa sổ người dùng đang dùng:
   `New-Object -ComObject Excel.Application; Visible=$false; Workbooks.Open(path, 0, $true)`.
   - Đọc xong phải `Close($false)` và `Quit()`.
   - Ghi kết quả ra file txt trong scratchpad rồi mới đọc. Đánh dấu các dòng đang ẩn.
5. **Ghép dòng** theo mã dự án hoặc tên (mục 0.6). Chú ý dự án xuất hiện trong nhóm giảm và nhóm tăng.
6. **Ghi công thức** (dùng đường dẫn đầy đủ để link vẫn chạy khi file nguồn đóng):
   - Tên: `=TRIM('<path>\[<file>]<sheet>'!B12)`
   - Giá trị: `='<path>\[<file>]<sheet>'!J12` (nguồn tính bằng triệu đồng thì thêm `*1000000`)
   - Quyết định: `="Quyết định số "&TRIM(SUBSTITUTE(SUBSTITUTE(<ref>,"Quyết định số",""),"Số ",""))`
7. **So giá trị cũ và mới:** số chênh hơn 0,5 thì tô vàng. Chữ thì so sau khi bỏ khoảng trắng và đưa về chữ thường.
8. **Sửa hàm SUM thừa:** tổng nhóm chỉ được cộng trong phạm vi dòng của nhóm, không cộng xuống dòng trống, dòng chữ ký hay dòng bằng chữ. Ví dụ `SUM(G31:G72)` → `SUM(G31:G59)`. Ghi lại công thức cũ và mới để báo cáo.
9. **Kiểm tra** tổng không đổi, không có `#REF!` hay `#VALUE!`. Riêng ô A có `MyExcel.xlam!vnd(...)` ra `#NAME?` là có sẵn từ trước, không đụng tới.

## 4. Sheet TONG HOP - tổng hợp nhiều lần cấp

- **Cột phụ** đặt từ **R** trở đi (cột Q để trống làm khoảng ngăn), một cột cho mỗi cặp sheet–mã nguồn, tên dạng `DT_01_43`, `DT_02_42`…
  - Dòng 3 ghi tên cột. Dòng 4 ghi mô tả (lấy từ cột nào của sheet nào).
  - Thứ tự hiện tại:
    R DT_01_43 · S DT_01_44 · T DT_02_44 · U DT_02_42 · V DT_04_44 (điều chỉnh) · W DT_05_43 · X DT_05_44 · Y DT_05_42 · Z DT_06_43 · AA DT_06_44 · AB DT_07_43 · AC DT_07_44 · AD DT_08_43 · AE DT_08_44.
- **Ô dự án:** `=SUMIF('DT_xx'!$F$16:$F$80,$F7,'DT_xx'!$G$16:$G$80)`. Ghép theo mã dự án nên một dự án được cấp nhiều lần sẽ tự cộng dồn.
- **L, M, N** = tổng các cột phụ cùng mã nguồn. Ví dụ `L=R+W+Z+AB+AD`, `M=U+Y`, `N=S+T+V+X+AA+AC+AE`.
- **Dòng tổng nhóm** (5, 6, 19) dùng SUM trong đúng phạm vi nhóm.
- **Dòng kiểm tra** đặt dưới phần chữ ký: "Tổng tại sheet DT" (SUMPRODUCT các dòng có mã dự án) và "Chênh lệch". Chênh lệch khác 0 nghĩa là còn dự án chưa có dòng trong TONG HOP.
- **Thêm sheet DT mới:** thêm 1 cột phụ cho mỗi mã nguồn của sheet đó, cộng cột mới vào L/M/N, rồi kiểm tra lại dòng chênh lệch.
- **Dự án mới chưa có trong TONG HOP:** hỏi người dùng trước, rồi chèn dòng ở **cuối mục II** và tô vàng A:AE.
  - A, B, C: ghi giá trị dạng text (giống các dòng có sẵn, ví dụ "070") để người dùng tự sửa.
  - E, F: link sang sheet DT.
  - Chép công thức L–N và R–AE từ dòng trên.
  - Mở rộng SUM của nhóm II cho cả các dòng mới.

## 5. Lỗi kỹ thuật đã gặp (PowerShell + Excel COM)

- **PowerShell không phân biệt hoa thường:** biến `$f` sẽ ghi đè biến `$F`. Đặt tên biến không trùng nhau, ví dụ `$FILES`, `$formula`.
- **`[ordered]@{19=…}` với khóa là số:** `$map[19]` bị hiểu là vị trí thứ 19, không phải khóa 19. Dùng hashtable thường rồi `Sort-Object` các khóa.
- **File `.ps1` có chữ tiếng Việt** phải lưu **UTF-8 có BOM**, nếu không PowerShell 5.1 đọc sai tên sheet. Sau khi Write, chạy: `[IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding $true))`.
- **Ô định dạng Text (`@`)** khi gán công thức sẽ hiện nguyên chữ công thức. Đổi NumberFormat trước, hoặc ghi thẳng giá trị.
- **Số âm hiển thị không có dấu trừ:** một số file nguồn (ví dụ 1172 cột M, nhóm điều chỉnh giảm) lưu số âm nhưng định dạng che dấu trừ. Kiểm tra `Value2`, đừng tin `Text`.
- **`foreach` không dùng được như biểu thức** bên trong `(...) -join`. Gom kết quả vào mảng trước rồi mới join.
- **Kết quả dài** thì ghi ra file txt (`Out-File -Encoding utf8`) rồi đọc bằng Bash hoặc Read.
- **Chạy script trong scratchpad** bằng `& $path`, bọc trong `try/catch` và in ra `$_.InvocationInfo.ScriptLineNumber` để biết dòng lỗi.

Hàm mẫu: [tabmis-helpers.ps1](tabmis-helpers.ps1). Dot-source file này trước khi dùng.

## 6. Báo cáo sau mỗi đợt

Mỗi lần báo cáo gồm:
- bảng sheet → file → cột nguồn;
- số ô đã link;
- danh sách ô tô vàng và lý do;
- hàm SUM đã sửa (công thức cũ → mới);
- tổng trước và sau;
- lỗi phát hiện trong file nguồn (file, sheet, ô);
- câu cuối: **"File tabmis chưa lưu."**

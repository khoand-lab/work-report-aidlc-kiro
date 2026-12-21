---
name: work-report
description: Lập báo cáo tiến độ và kết quả công việc gửi manager cho một project chạy AWS AI-DLC - thời gian làm việc thực tế theo phase, stage và từng ngày (từ ngày nào đến ngày nào, tổng giờ), bỏ qua thời gian nghỉ và phiên chat mở mà không dùng, kèm trạng thái hiện tại và các con số kết quả; xuất được dashboard HTML có biểu đồ và file PDF. Dùng khi người dùng muốn báo cáo cho manager, báo cáo tuần/tháng, dashboard, biểu đồ, PDF, hoặc hỏi mỗi stage/phase mất bao lâu. Chỉ đọc project; chỉ ghi file báo cáo khi được yêu cầu.
---

# Work report

Báo cáo tiến độ project AI-DLC cho manager, đọc từ audit log AI-DLC, `aidlc-state.md`
và lịch sử phiên Kiro trên máy (`~/.kiro/sessions`). Có ba dạng đầu ra:

- Markdown trong chat (luôn có).
- Dashboard HTML có biểu đồ: thẻ KPI, donut theo phase, thanh theo stage (có người / AI tự
  chạy, số vòng sửa), timeline stage theo lịch, cột theo ngày kèm đường lũy kế, bảng chi tiết.
- PDF A4 in từ dashboard đó (cần Microsoft Edge hoặc Google Chrome; Windows có sẵn Edge).

## Bước 1: Tính số liệu

Chạy đúng một lệnh dưới đây, thay `<workspace-root>` bằng đường dẫn tuyệt đối của thư mục
gốc workspace hiện tại. Luôn kèm `-DataFile` để bước 3 dùng lại, không phải tính lại.

Windows:

```powershell
powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$env:USERPROFILE\.kiro\skills\work-report\scripts\work-report.ps1" -ProjectRoot "<workspace-root>" -DataFile "$env:TEMP\work-report-data.json"
```

macOS / Linux (cần PowerShell 7, lệnh `pwsh`):

```bash
pwsh -NoProfile -NonInteractive -File "$HOME/.kiro/skills/work-report/scripts/work-report.ps1" -ProjectRoot "<workspace-root>" -DataFile "/tmp/work-report-data.json"
```

Thêm tham số theo yêu cầu của người dùng:

| Người dùng nói | Tham số |
|---|---|
| một kỳ cụ thể ("tuần này", "tháng 11", "từ 1/11 đến 15/11") | `-From yyyy-MM-dd -To yyyy-MM-dd` (tự quy đổi ra ngày cụ thể, tính cả hai đầu) |
| tên một intent (vd. `261005-room-booking`) | `-Intent <tên>` |
| ngưỡng nghỉ khác ("nghỉ quá 15 phút thì không tính") | `-IdleMinutes <số phút>` (mặc định 30) |
| múi giờ khác múi giờ máy | `-TimeZone <ID>` (vd. `Asia/Ho_Chi_Minh`, `SE Asia Standard Time`) |
| "lưu file markdown" | `-OutFile "<workspace-root>\reports\work-report-<yyyy-MM-dd>.md"` |
| "chỉ dùng audit", hoặc máy không có lịch sử Kiro | `-NoKiroSessions` |

Lệnh có thể chạy 1–3 phút khi lịch sử phiên lớn; đặt timeout ít nhất 600 giây. Không nối
lệnh với `Select-Object -First` (lệnh sẽ bị ngắt giữa chừng).

Không chạy lệnh `aidlc engine`, không sửa file nào trong `aidlc/` và không tự đọc file
phiên Kiro thay cho script.

## Bước 2: Trình bày trong chat

- Dán nguyên báo cáo Markdown script in ra. Không tự tính lại, làm tròn lại hay thêm số.
- Trước các bảng, viết đoạn "Tóm tắt cho manager" 3–5 gạch đầu dòng:
  - tiến độ: phase/stage hiện tại và số stage đã xong, lấy từ mục "Trạng thái hiện tại";
  - tổng giờ làm việc và số ngày làm việc trong kỳ;
  - phase và stage tốn nhiều thời gian nhất kèm tỷ lệ;
  - stage có nhiều "Vòng sửa" nhất, nếu có;
  - kết quả chính: đọc thêm danh sách stage trong `aidlc-state.md` của intent và các
    artifact tổng kết của stage cuối đã xong (vd. `build-and-test-summary.md`) để nêu sản
    phẩm đã giao và việc còn mở. Chỉ nêu điều có trong file, ghi rõ tên file làm nguồn.
- Nói rõ "Thời gian" gồm cả lúc AI tự chạy; "Có người" là phần có người dùng tương tác.
  Một ngày trên 12 giờ thường là do AI chạy autonomous qua đêm, không phải người làm.
- Nếu báo cáo có dòng "Lưu ý: lịch sử phiên Kiro trên máy này chỉ còn từ ...", nhắc lại.
- Trả lời bằng ngôn ngữ người dùng đang dùng; giữ nguyên tên stage, phase.

## Bước 3: Dashboard và PDF (khi người dùng nhắc "dashboard", "biểu đồ", "trực quan", "PDF", "gửi file cho manager")

1. Ghi đúng đoạn "Tóm tắt cho manager" vừa viết ở bước 2 vào `$env:TEMP\work-report-summary.md`
   (macOS/Linux: `/tmp/work-report-summary.md`) bằng công cụ ghi file. Mỗi ý một dòng bắt đầu
   bằng `- `, ý con bắt đầu bằng hai dấu cách rồi `- `; được dùng `**đậm**` và `` `code` ``.
2. Chạy (thay `<ngày>` bằng ngày hôm nay dạng `yyyy-MM-dd`; bỏ `-HtmlFile` hoặc `-PdfFile`
   nếu người dùng chỉ cần một dạng):

```powershell
powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$env:USERPROFILE\.kiro\skills\work-report\scripts\render-dashboard.ps1" -DataFile "$env:TEMP\work-report-data.json" -SummaryFile "$env:TEMP\work-report-summary.md" -HtmlFile "<workspace-root>\reports\work-report-<ngày>.html" -PdfFile "<workspace-root>\reports\work-report-<ngày>.pdf"
```

   macOS / Linux: `pwsh -NoProfile -NonInteractive -File "$HOME/.kiro/skills/work-report/scripts/render-dashboard.ps1" ...` với các đường dẫn tương ứng.
3. Báo người dùng đường dẫn các file đã tạo (script in ra "Đã ghi ..."). Không dán nội dung
   HTML vào chat. File HTML mở bằng trình duyệt nào cũng được, không cần internet.

Nếu người dùng xin dashboard ngay từ đầu, vẫn làm bước 1 và 2 trước rồi mới làm bước 3.
Nếu người dùng đổi kỳ báo cáo, intent hay ngưỡng nghỉ, chạy lại bước 1 trước khi dựng lại.

## Khi lỗi

- "Không thấy audit log AI-DLC": thư mục không phải project AI-DLC hoặc chưa chạy `/aidlc`.
- "Không có intent ...": báo lại danh sách intent script in ra và hỏi người dùng chọn.
- Lỗi đọc file phiên Kiro: chạy lại bước 1 với `-NoKiroSessions` và nói rõ số liệu chỉ dựa trên audit.
- "Không tìm thấy Microsoft Edge hoặc Google Chrome": hỏi người dùng đường dẫn trình duyệt
  rồi chạy lại với `-Browser "<đường dẫn>"`, hoặc chỉ tạo HTML và hướng dẫn mở file rồi
  dùng Print → Save as PDF.
- Các lỗi khác: báo nguyên văn cho người dùng, không tự sửa script.

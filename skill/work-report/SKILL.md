---
name: work-report
description: Lập báo cáo tiến độ và kết quả công việc gửi manager cho một project chạy AWS AI-DLC (trên Kiro hoặc Claude Code) - thời gian làm việc thực tế theo phase, stage và từng ngày (từ ngày nào đến ngày nào, tổng giờ), bỏ qua thời gian nghỉ và phiên chat mở mà không dùng, kèm trạng thái hiện tại và các con số kết quả; xuất được dashboard HTML có biểu đồ và file PDF. Dùng khi người dùng muốn báo cáo cho manager, báo cáo tuần/tháng, dashboard, biểu đồ, PDF, hoặc hỏi mỗi stage/phase mất bao lâu. Chỉ đọc project; chỉ ghi file báo cáo khi được yêu cầu.
---

# Work report

Báo cáo tiến độ project AI-DLC cho manager, đọc từ audit log AI-DLC, `aidlc-state.md`
và lịch sử phiên chat trên máy: Kiro (`~/.kiro/sessions`) và Claude Code
(`~/.claude/projects`). Project chạy xen kẽ hai công cụ vẫn được tính đủ. Có ba dạng đầu ra:

- Markdown trong chat (luôn có).
- Dashboard HTML có biểu đồ: thẻ KPI, nội dung công việc (mục tiêu intent, bảng Unit of work kèm tiến độ, kế hoạch), donut theo phase, thanh theo stage (có người / AI tự
  chạy, số vòng sửa), timeline stage theo lịch, cột theo ngày kèm đường lũy kế, bảng chi tiết.
- PDF A4 in từ dashboard đó (cần Microsoft Edge hoặc Google Chrome; Windows có sẵn Edge).

## Đường dẫn dùng trong các lệnh

- `<skill-dir>`: thư mục chứa file SKILL.md này, đường dẫn tuyệt đối. Kiro và Claude Code
  đều báo thư mục này khi nạp skill; thường là `~/.kiro/skills/work-report` (Kiro) hoặc
  `~/.claude/skills/work-report` (Claude Code), với `~` đổi thành thư mục home thật.
- `<workspace-root>`: đường dẫn tuyệt đối thư mục gốc workspace hiện tại.
- `<tmp>`: đường dẫn tuyệt đối thư mục tạm của máy (Windows: `%TEMP%`, vd.
  `C:\Users\<user>\AppData\Local\Temp`; macOS/Linux: `/tmp`).

Luôn thay bằng đường dẫn tuyệt đối trước khi chạy, không để biến môi trường trong lệnh:
lệnh có thể chạy trong PowerShell, cmd hoặc bash.

## Bước 1: Tính số liệu

Windows:

```
powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "<skill-dir>\scripts\work-report.ps1" -ProjectRoot "<workspace-root>" -DataFile "<tmp>\work-report-data.json"
```

macOS / Linux (cần PowerShell 7, lệnh `pwsh`):

```
pwsh -NoProfile -NonInteractive -File "<skill-dir>/scripts/work-report.ps1" -ProjectRoot "<workspace-root>" -DataFile "<tmp>/work-report-data.json"
```

Thêm tham số theo yêu cầu của người dùng:

| Người dùng nói | Tham số |
|---|---|
| một kỳ cụ thể ("tuần này", "tháng 11", "từ 1/11 đến 15/11") | `-From yyyy-MM-dd -To yyyy-MM-dd` (tự quy đổi ra ngày cụ thể, tính cả hai đầu) |
| tên một intent (vd. `261005-room-booking`) | `-Intent <tên>` |
| ngưỡng nghỉ khác ("nghỉ quá 15 phút thì không tính") | `-IdleMinutes <số phút>` (mặc định 30) |
| múi giờ khác múi giờ máy | `-TimeZone <ID>` (vd. `Asia/Ho_Chi_Minh`, `SE Asia Standard Time`) |
| "lưu file markdown" | `-OutFile "<workspace-root>\reports\work-report-<yyyy-MM-dd>.md"` |
| "chỉ tính phần chạy trên Kiro" / "chỉ Claude Code" | `-NoClaudeSessions` / `-NoKiroSessions` |
| "chỉ dùng audit" | `-NoKiroSessions -NoClaudeSessions` |

Lệnh có thể chạy 1–3 phút khi lịch sử phiên lớn; đặt timeout ít nhất 600 giây. Không nối
lệnh với `Select-Object -First`, `head` hay pipe khác (lệnh sẽ bị ngắt giữa chừng).

Không chạy lệnh `aidlc engine`, không sửa file nào trong `aidlc/` và không tự đọc file
phiên Kiro hay Claude Code thay cho script.

## Bước 2: Trình bày trong chat

- Dán nguyên báo cáo Markdown script in ra. Không tự tính lại, làm tròn lại hay thêm số.
- Ngay sau phần tóm tắt (xem dưới), viết mục "Nội dung công việc" cho từng intent trong báo
  cáo, đọc từ record của intent `aidlc/spaces/<space>/intents/<intent>/`. Chỉ đọc phần đầu và
  các tiêu đề của file lớn; không cần đọc hết. Gồm ba phần, mỗi phần ghi tên file làm nguồn:
  - **Mục tiêu intent** (2–4 câu, cộng tối đa 3 gạch đầu dòng): vấn đề cần giải quyết, sản
    phẩm làm ra, thước đo thành công, công nghệ chính. Nguồn: phần đầu
    `inception/requirements-analysis/requirements.md` (mục phân tích mục tiêu), nếu không có
    thì `project-description.json` hoặc `ideation/intent-capture/`.
  - **Unit of work**: một dòng cho mỗi Unit có trong bảng "Unit of work" của script, dạng
    `- <tên unit>: <mô tả ≤ 20 chữ>`, giữ đúng tên unit (vd. `u1-auth-foundation`). Nguồn:
    dòng "Mô tả" của từng Unit trong `inception/units-generation/unit-of-work.md`. Không tự
    thêm tiến độ: tiến độ đã có trong bảng của script.
  - **Kế hoạch** (3–5 gạch đầu dòng): số Bolt, số đợt, nguyên tắc xếp thứ tự, các rủi ro
    được kiểm sớm, tiêu chí xong chung. Nguồn: `inception/delivery-planning/bolt-plan.md` và
    `risk-and-sequencing-rationale.md`.
  - Thiếu artifact nào (scope bỏ qua stage đó) thì ghi một dòng "Không có <tên file>" cho phần
    đó, không suy đoán.
- Trước các bảng, viết đoạn "Tóm tắt cho manager" 3–5 gạch đầu dòng:
  - tiến độ: phase/stage hiện tại, số stage đã xong và stage bị bỏ qua, lấy từ mục
    "Trạng thái hiện tại";
  - tổng giờ làm việc và số ngày làm việc trong kỳ;
  - phase và stage tốn nhiều thời gian nhất kèm tỷ lệ;
  - stage có nhiều "Vòng sửa" nhất, nếu có;
  - kết quả chính: đọc thêm danh sách stage trong `aidlc-state.md` của intent và các
    artifact tổng kết của stage cuối đã xong (vd. `build-and-test-summary.md`) để nêu sản
    phẩm đã giao và việc còn mở. Chỉ nêu điều có trong file, ghi rõ tên file làm nguồn.
- Nói rõ "Thời gian" gồm cả lúc AI tự chạy; "Có người" là phần có người dùng tương tác.
  Một ngày trên 12 giờ thường là do AI chạy autonomous qua đêm, không phải người làm.
- Nếu báo cáo có dòng bắt đầu bằng "Lưu ý:", nhắc lại cho người dùng.
- Trả lời bằng ngôn ngữ người dùng đang dùng; giữ nguyên tên stage, phase.

## Bước 3: Dashboard và PDF (khi người dùng nhắc "dashboard", "biểu đồ", "trực quan", "PDF", "gửi file cho manager")

1. Ghi đúng đoạn "Tóm tắt cho manager" vừa viết ở bước 2 vào `<tmp>\work-report-summary.md`
   bằng công cụ ghi file. Mỗi ý một dòng bắt đầu bằng `- `, ý con bắt đầu bằng hai dấu cách
   rồi `- `; được dùng `**đậm**` và `` `code` ``.
   Ghi mục "Nội dung công việc" vào `<tmp>\work-report-scope.md`, mỗi phần mở đầu bằng một
   dòng tiêu đề `## ` (`## Mục tiêu intent`, `## Unit of work`, `## Kế hoạch`); dòng
   `- <tên unit>: <mô tả>` trong phần Unit được ghép vào bảng Unit trên dashboard.
2. Chạy (thay `<ngày>` bằng ngày hôm nay dạng `yyyy-MM-dd`; bỏ `-HtmlFile` hoặc `-PdfFile`
   nếu người dùng chỉ cần một dạng; macOS/Linux dùng `pwsh -NoProfile -NonInteractive -File`
   và dấu `/`):

```
powershell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "<skill-dir>\scripts\render-dashboard.ps1" -DataFile "<tmp>\work-report-data.json" -SummaryFile "<tmp>\work-report-summary.md" -ScopeFile "<tmp>\work-report-scope.md" -HtmlFile "<workspace-root>\reports\work-report-<ngày>.html" -PdfFile "<workspace-root>\reports\work-report-<ngày>.pdf"
```

3. Báo người dùng đường dẫn các file đã tạo (script in ra "Đã ghi ..."). Không dán nội dung
   HTML vào chat. File HTML mở bằng trình duyệt nào cũng được, không cần internet.

Nếu người dùng xin dashboard ngay từ đầu, vẫn làm bước 1 và 2 trước rồi mới làm bước 3.
Nếu người dùng đổi kỳ báo cáo, intent hay ngưỡng nghỉ, chạy lại bước 1 trước khi dựng lại.

## Khi lỗi

- "Không thấy audit log AI-DLC": thư mục không phải project AI-DLC hoặc chưa chạy `/aidlc`.
- "Không có intent ...": báo lại danh sách intent script in ra và hỏi người dùng chọn.
- Lỗi đọc file phiên Kiro hoặc Claude Code: chạy lại bước 1 với `-NoKiroSessions` hoặc
  `-NoClaudeSessions` tương ứng và nói rõ phần số liệu bị bỏ.
- "Không tìm thấy -SummaryFile" / "-ScopeFile" ngay sau khi vừa ghi file: chạy lại lệnh một lần.
- "Không tìm thấy Microsoft Edge hoặc Google Chrome": hỏi người dùng đường dẫn trình duyệt
  rồi chạy lại với `-Browser "<đường dẫn>"`, hoặc chỉ tạo HTML và hướng dẫn mở file rồi
  dùng Print → Save as PDF.
- Các lỗi khác: báo nguyên văn cho người dùng, không tự sửa script.

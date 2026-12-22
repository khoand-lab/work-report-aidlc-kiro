# kiro-work-report

Skill `/work-report` cho Kiro IDE và Claude Code: báo cáo tiến độ và kết quả công việc gửi
manager cho một project chạy AWS AI-DLC. Báo cáo gồm thời gian làm việc thực tế theo phase,
stage và từng ngày, trạng thái hiện tại và các con số kết quả. Xuất được ba dạng: Markdown
trong chat, dashboard HTML có biểu đồ, và PDF khổ A4. Dùng được ở mọi workspace sau khi cài
một lần. Project chạy xen kẽ Kiro và Claude Code được tính gộp thời gian của cả hai.

## Cài đặt

Yêu cầu:

- Kiro IDE và/hoặc Claude Code.
- Windows PowerShell 5.1 trở lên (macOS/Linux cần PowerShell 7, `pwsh`).
- Để xuất PDF: Microsoft Edge hoặc Google Chrome (Windows có sẵn Edge).

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1
```

Trên Windows có thể bấm đúp vào `install.cmd` thay cho lệnh trên. macOS/Linux:
`pwsh -NoProfile -File install.ps1`.

Mặc định installer cài cho mọi công cụ đã có trên máy (nhận ra qua thư mục `~/.kiro` và
`~/.claude`):

| Công cụ | Thư mục cài |
|---|---|
| Kiro IDE | `~/.kiro/skills/work-report` |
| Claude Code | `~/.claude/skills/work-report` (hoặc `$CLAUDE_CONFIG_DIR/skills/work-report`) |

Chỉ cài cho một công cụ: `install.ps1 -Target kiro` hoặc `install.ps1 -Target claude`
(`-Target all` để cài cả hai dù chưa có thư mục). Chạy lại để cập nhật bản mới. Gỡ bằng
`install.ps1 -Uninstall` (gỡ ở mọi nơi đang có) hoặc kèm `-Target`.

## Sử dụng

Mở một phiên chat mới (Kiro IDE) hoặc phiên Claude Code mới ở project AI-DLC cần báo cáo
rồi gõ:

| Lệnh | Kết quả |
|---|---|
| `/work-report` | Báo cáo toàn bộ dự án trong chat, kèm đoạn tóm tắt cho manager |
| `/work-report xuất PDF` | Thêm dashboard HTML và PDF trong thư mục `reports/` của project |
| `/work-report tháng 11` | Chỉ kỳ đó (agent quy đổi ra `-From`/`-To`) |
| `/work-report 261005-room-booking` | Chỉ một intent |
| `/work-report nghỉ quá 15 phút thì không tính` | Đổi ngưỡng nghỉ (mặc định 30 phút) |

Chạy trực tiếp không qua chat (Windows, bản cài cho Kiro):

```powershell
$s = "$env:USERPROFILE\.kiro\skills\work-report\scripts"
powershell -NoProfile -ExecutionPolicy Bypass -File "$s\work-report.ps1" -ProjectRoot "D:\projects\my-app" -DataFile "$env:TEMP\work-report-data.json"
powershell -NoProfile -ExecutionPolicy Bypass -File "$s\render-dashboard.ps1" -DataFile "$env:TEMP\work-report-data.json" -HtmlFile "D:\reports\dashboard.html" -PdfFile "D:\reports\dashboard.pdf"
```

Tham số của `work-report.ps1`: `-ProjectRoot` (mặc định thư mục hiện tại), `-Intent`,
`-From`/`-To` (`yyyy-MM-dd`, tính cả hai đầu), `-IdleMinutes` (mặc định 30), `-TimeZone`
(ID Windows hoặc IANA phổ biến), `-OutFile` (ghi Markdown), `-DataFile` (ghi số liệu JSON
cho dashboard), `-NoKiroSessions`, `-NoClaudeSessions`, `-SessionsDir` (mặc định
`~/.kiro/sessions`), `-ClaudeProjectsDir` (mặc định `~/.claude/projects`).

Tham số của `render-dashboard.ps1`: `-DataFile` (bắt buộc), `-HtmlFile`, `-PdfFile`,
`-SummaryFile` (Markdown gạch đầu dòng cho mục "Tóm tắt cho manager"), `-ScopeFile` (Markdown cho mục "Nội dung công việc": các tiêu đề `## `, dòng `- <tên unit>: <mô tả>` được ghép vào bảng Unit), `-Browser`
(đường dẫn Edge/Chrome nếu không tự tìm được).

## Nội dung báo cáo

- Khoảng thời gian từ ngày đến ngày, số ngày lịch, số ngày có làm việc.
- Tổng thời gian làm việc thực tế, tách phần có người tương tác và phần AI tự chạy.
- Trạng thái hiện tại từ `aidlc-state.md`: số stage đã xong trên kế hoạch, stage bị bỏ
  qua, phase và stage hiện tại, bước tiếp theo.
- Nội dung công việc: mục tiêu intent, các Unit of work và kế hoạch Bolt. Agent viết vắn tắt từ `requirements.md`, `unit-of-work.md`, `bolt-plan.md`; script dựng bảng Unit từ khối `units:` (phụ thuộc, stage xong gần nhất, ngày code vào `main` lần đầu, ngày sửa lại lần cuối).
- Bảng theo phase và theo stage: từ ngày, đến ngày, số ngày làm việc, thời gian, tỷ lệ,
  số vòng sửa ở approval gate.
- Bảng theo ngày: giờ bắt đầu, giờ kết thúc, số phiên, thời gian, các stage chính.
- Kết quả: stage xong, lần duyệt gate, câu hỏi đã trả lời, quyết định, unit đã code, Bolt, artifact.

Dashboard HTML có thêm thẻ KPI, biểu đồ tròn theo phase, thanh theo stage, timeline stage
theo lịch và cột theo ngày kèm đường lũy kế. Biểu đồ vẽ bằng SVG ngay trong file: không
cần internet, không chạy JavaScript.

## Cách tính

Dữ liệu lấy từ các nguồn trên máy, chỉ đọc:

1. Audit log AI-DLC của mọi intent: `aidlc/spaces/<space>/intents/<intent>/audit/*.md`.
   Audit này chung cho mọi công cụ, nên luôn là nguồn chính.
2. Lịch sử phiên Kiro trong `~/.kiro/sessions`. Phiên được gán cho project theo `rootPaths`
   trong `session.json`.
3. Lịch sử phiên Claude Code trong `~/.claude/projects/<thư mục mã hóa>/` (file `*.jsonl`
   của phiên chính và `subagents/*.jsonl`). Thư mục được gán cho project theo trường `cwd`
   ghi trong phiên (nằm trong thư mục project, kể cả worktree con).
4. `aidlc-state.md` của từng intent cho trạng thái hiện tại.

Không công cụ nào ghi lúc một phiên chat kết thúc, nên script lấy mọi mốc hoạt động có thật
(sự kiện audit, tin nhắn, tool call, kết quả tool) và chỉ tính khoảng giữa hai mốc liên tiếp
cách nhau không quá `-IdleMinutes` phút. Khoảng nghỉ dài hơn (qua đêm, ngày không làm, phiên
chat mở mà không dùng) bị bỏ. Mỗi khoảng thuộc stage mà workflow chính đang ở lúc đó (theo
`STAGE_STARTED` gần nhất). Agent chạy song song, hay chạy cùng lúc trên hai công cụ, chỉ tính
một lần theo đồng hồ thực.

"Có người" là phần thời gian trong vòng `-IdleMinutes` phút trước hoặc sau một lời nhắn
của người dùng (tin nhắn người dùng gõ trong Kiro hoặc Claude Code, hoặc sự kiện
`HUMAN_TURN` trong audit). Phần còn lại là AI tự chạy (chế độ autonomous, sub-agent chạy dài).

## Hạn chế

- Thời gian là ước lượng từ các mốc hoạt động, không phải chấm công.
- Lượt chạy lẻ một stage (`--single`) được tính vào stage mà workflow chính đang ở.
- Chỉ đếm được các phiên còn trên máy đang chạy. Claude Code mặc định xóa phiên cũ hơn
  30 ngày (`cleanupPeriodDays` trong `settings.json`); nếu lịch sử bị xóa, báo cáo có dòng
  "Lưu ý" và thời gian có thể thấp hơn thực tế.
- Mỗi người trong team chỉ thấy phiên của chính mình; audit thì chung cho cả repo.
- Script đọc định dạng nội bộ của Kiro và Claude Code, không phải API chính thức. Một bản
  cập nhật có thể làm script đọc sai; khi đó dùng `-NoKiroSessions` hoặc `-NoClaudeSessions`.
- Bước tính số liệu mất 1–3 phút khi lịch sử phiên lớn.
- Script chỉ đọc project. Nó chỉ ghi file khi có `-OutFile`, `-DataFile`, `-HtmlFile` hoặc `-PdfFile`.

# SAFETY CHECKLIST — D05 LOLBins Abuse Detection

| # | Hạng mục | Cách đảm bảo | Bằng chứng/kiểm chứng | Trạng thái |
|---|---|---|---|---|
| 1 | Chạy trong VM, có snapshot/rollback | VMware Workstation, VM `LOLBins`; snapshot `S0_CLEAN_BASE`, `S1_LOGGING_READY`, `S2_SCRIPTS_READY`; revert trước mỗi đợt thu dữ liệu | Snapshot Manager trong VMware | Đạt |
| 2 | Mạng cô lập, không Internet | Network Adapter = Host-only (VMnet1), dải `192.168.153.0/24`, VM không có Default Gateway | `Test-NetConnection 8.8.8.8 -Port 53` → `TcpTestSucceeded: False`, `ipconfig` không có Default Gateway | Đạt |
| 3 | Không payload phá hoại | File `.hta` marker chỉ chạy VBScript ghi 1 dòng text vào file (`mshta_marker.txt`); không tải/thực thi mã thực thi nhị phân nào | Xem nội dung `admin_tool.hta`, `helpdesk.hta` trong `samples/` | Đạt |
| 4 | Không C2 Internet | Server HTTP lab chỉ chạy trên host, bind đúng IP Host-only (`192.168.153.1:8000`), chỉ phục vụ 2 file tĩnh (`marker.txt`, `admin_tool.hta`) | Log `python -m http.server`; cấu hình `--bind 192.168.153.1` | Đạt |
| 5 | Không credential theft / exfiltration | Không có script nào đọc LSASS, trình duyệt, hay gửi dữ liệu thật ra ngoài; file "exfil" mô phỏng (`m.txt`, `m2.txt`) chỉ là bản sao của `marker.txt` vô hại | Xem code `runner.ps1`/`runner_fix.ps1` | Đạt |
| 6 | Không persistence ngoài phạm vi | Không tạo Run key, scheduled task, service; mọi thay đổi (file copy, registry test) bị xoá khi revert snapshot | So sánh `autoruns`/registry trước-sau (ngầm định qua revert snapshot) | Đạt |
| 7 | Không phát tán mẫu | Chỉ xuất log (`.jsonl`, `.csv`) ra khỏi VM qua shared folder; không copy `admin_tool.hta`/binary nào ra ngoài phạm vi lab | Nhật ký copy file trong quá trình làm việc | Đạt |
| 8 | Ghi rõ thay đổi bảo mật hệ thống | Windows Defender: tắt `RealTimeProtectionEnabled` và `BehaviorMonitorEnabled` để thu được dữ liệu P03/V02/V03 (bị chặn làm Trojan:Win32/Ceprolad.A); lý do và bằng chứng ghi trong `KET_QUA_CHI_TIET.md` mục 3 | `Get-MpComputerStatus`, `Get-MpThreatDetection` | Đạt |
| 9 | Dữ liệu test dùng IP/tên nội bộ lab | Toàn bộ URL dùng IP Host-only (`192.168.153.1`), không trỏ ra Internet thật; tên file/thư mục dùng quy ước lab (`D05_Lab`, `D05_srv`) | Xem `runner.ps1`, `correlate.py` | Đạt |

## Bổ sung

**Ai chạy, khi nào:** Một người thực hiện toàn bộ (VM + host cùng một máy), batch1-4 + background thu trong khoảng 15/11/2026, dataset hoàn thiện và detector xác nhận hoạt động đúng tới 19-26/11/2026.

**Hướng dẫn dọn dẹp:** Revert VM về `S0_CLEAN_BASE` sau khi hoàn tất đồ án để loại bỏ mọi thay đổi (bao gồm việc tắt Defender) khỏi hệ thống thử nghiệm. Xoá thư mục `C:\D05_srv` trên host nếu không còn cần server lab.

**Cam kết:** Toàn bộ thực nghiệm chỉ phục vụ mục đích học tập trong phạm vi đồ án D05 (NT230), thực hiện hoàn toàn trong máy ảo cô lập do chính người thực hiện sở hữu và kiểm soát.

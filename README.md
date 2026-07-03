\# 📊 Report Navigator Tools



Bộ công cụ Python tự động hóa quy trình kiểm tra tiến độ, tạo folder báo cáo, và kiểm tra trạng thái implementation - kết hợp với file Excel Command (`Report\_Navigator\_Cmd.xlsm`).



\## 📁 Cấu trúc dự án



| File | Mô tả |

|------|--------|

| `check\_progress.py` | Kiểm tra tiến độ báo cáo theo ngày, gửi thông báo lên Slack |

| `check\_imp\_status.py` | Kiểm tra trạng thái implementation của các task |

| `setup\_report\_folders.py` | Tự động tạo cấu trúc folder báo cáo từ file Command |

| `Report\_Navigator\_Cmd.xlsm` | File Excel chứa danh sách task và cấu hình |

| `.gitignore` | Danh sách file/folder bị loại khỏi Git |



\## 🚀 Cách sử dụng



\### 1. Kiểm tra tiến độ

```bash

python check\_progress.py                    # Xem tiến độ hôm nay

python check\_progress.py --date 20260525    # Xem tiến độ ngày cụ thể

python check\_progress.py --all              # Xem tất cả

python check\_progress.py --no-slack         # Chỉ xem console, không gửi Slack




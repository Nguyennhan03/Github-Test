"""
check_progress.py
=================
Đọc file Report_Navigator_Cmd.xlsm → lọc các task có 実行_Date = hôm nay
→ Báo cáo tiến độ dựa trên Folder_Create_status và Imp報告_Status.
→ Gửi thông báo tiến độ lên Slack (tuỳ chọn).

Cách chạy:
    python check_progress.py
    python check_progress.py --date 20260525      # Xem tiến độ ngày cụ thể
    python check_progress.py --all                 # Xem tất cả (không lọc ngày)
    python check_progress.py --no-slack            # Chỉ xem console, không gửi Slack
"""

import argparse
import datetime
import logging
import os
import sys
from pathlib import Path

# Fix encoding cho Windows terminal (cp932 không hỗ trợ emoji/unicode)
sys.stdout.reconfigure(encoding="utf-8", errors="replace")
sys.stderr.reconfigure(encoding="utf-8", errors="replace")

import openpyxl
import requests

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# Hằng số
# ─────────────────────────────────────────────────────────────────────────────
CMD_FILE = "Report_Navigator_Cmd.xlsm"
SHEET_NAME = "Check_Cmd"
HEADER_ROW = 11

# Các cột cần đọc
COL_EXEC_DATE = "実行_Date"
COL_PROJECT = "project"
COL_FOLDER_STATUS = "Folder_Create_status"
COL_IMP_STATUS = "Imp報告_Status"
COL_CHANNEL = "未実行_報告_chanel_id"

# ─────────────────────────────────────────────────────────────────────────────
# Slack
# ─────────────────────────────────────────────────────────────────────────────
SLACK_API_URL = "https://slack.com/api/chat.postMessage"


def load_slack_token(token_file="slack_token.txt"):
    """Đọc Slack Bot Token từ file văn bản cùng thư mục script."""
    script_dir = Path(os.path.abspath(os.path.dirname(__file__)))
    target = script_dir / token_file
    try:
        with open(target, "r", encoding="utf-8") as f:
            return f.read().strip()
    except FileNotFoundError:
        return ""


def send_slack_message(token, channel_id, text):
    """Gửi message text lên Slack channel."""
    if not token:
        logger.warning("Chưa có Slack Token (slack_token.txt). Bỏ qua gửi Slack.")
        return False
    if not channel_id:
        logger.warning("Chưa chỉ định --channel. Bỏ qua gửi Slack.")
        return False

    headers = {"Authorization": f"Bearer {token}"}
    data = {"channel": channel_id, "text": text}
    try:
        resp = requests.post(SLACK_API_URL, headers=headers, json=data)
        resp_json = resp.json()
        if not resp_json.get("ok"):
            logger.error(f"Lỗi gửi Slack: {resp_json.get('error', resp_json)}")
            return False
        logger.info(f"✅ Đã gửi báo cáo tiến độ lên Slack channel: {channel_id}")
        return True
    except Exception as e:
        logger.error(f"Ngoại lệ khi gọi Slack API: {e}")
        return False


def format_slack_report(tasks, target_date_str, show_all=False):
    """Format báo cáo tiến độ thành Slack message đơn giản, dễ đọc."""
    lines = []

    # Header
    if show_all:
        lines.append("📊 *BÁO CÁO TIẾN ĐỘ TASK*")
    else:
        lines.append(f"📊 *BÁO CÁO TIẾN ĐỘ TASK ({target_date_str})*")

    if not tasks:
        lines.append("ℹ️ Không có task nào cần thực hiện.")
        return "\n".join(lines)

    total = len(tasks)

    # Tính toán
    folder_done = sum(1 for t in tasks if t["folder_status"].upper() == "DONE")
    folder_error = sum(1 for t in tasks if t["folder_status"] and "LỖI" in t["folder_status"].upper())
    folder_pending = total - folder_done - folder_error

    imp_done = sum(1 for t in tasks if t["imp_status"].upper() == "DONE")
    imp_error = sum(1 for t in tasks if t["imp_status"] and "LỖI" in t["imp_status"].upper())
    imp_pending = total - imp_done - imp_error

    both_done = sum(1 for t in tasks if t["folder_status"].upper() == "DONE" and t["imp_status"].upper() == "DONE")

    # Danh sách đơn giản
    lines.append(f"📁 *Folder作成:*")
    lines.append(f"    1. 未作成 (chưa tạo): {folder_pending} / {total}")
    lines.append(f"    2. エラー (lỗi): {folder_error} / {total}")
    lines.append(f"    3. 作成済み (đã tạo): {folder_done} / {total}")

    lines.append(f"📋 *Imp報告:*")
    lines.append(f"    1. 未実行 (chưa chạy): {imp_pending} / {total}")
    lines.append(f"    2. エラー (lỗi): {imp_error} / {total}")
    lines.append(f"    3. 送信済み (đã gửi): {imp_done} / {total}")

    lines.append(f"🏁 *Tổng hợp:* {both_done} / {total} hoàn thành")

    # Lỗi chi tiết (nếu có)
    problem_tasks = [t for t in tasks if
                     ("LỖI" in t["folder_status"].upper() if t["folder_status"] else False) or
                     ("LỖI" in t["imp_status"].upper() if t["imp_status"] else False)]

    if problem_tasks:
        lines.append("")
        lines.append(f"⚠️ *Chi tiết lỗi ({len(problem_tasks)}):*")
        for t in problem_tasks:
            reasons = []
            if t["folder_status"] and "LỖI" in t["folder_status"].upper():
                reasons.append(t["folder_status"])
            if t["imp_status"] and "LỖI" in t["imp_status"].upper():
                reasons.append(t["imp_status"])
            lines.append(f"    • `{t['project']}` → {' · '.join(reasons)}")

    return "\n".join(lines)

# ─────────────────────────────────────────────────────────────────────────────
# Helpers hiển thị
# ─────────────────────────────────────────────────────────────────────────────
# Màu ANSI cho terminal
class Color:
    RESET   = "\033[0m"
    BOLD    = "\033[1m"
    RED     = "\033[91m"
    GREEN   = "\033[92m"
    YELLOW  = "\033[93m"
    BLUE    = "\033[94m"
    MAGENTA = "\033[95m"
    CYAN    = "\033[96m"
    DIM     = "\033[2m"


def colored(text, color):
    return f"{color}{text}{Color.RESET}"


def status_icon(value):
    """Trả về icon + màu tuỳ theo trạng thái."""
    if not value or str(value).strip() == "":
        return colored("⏳ Chưa xử lý", Color.YELLOW)
    val = str(value).strip().upper()
    if val == "DONE":
        return colored("✅ DONE", Color.GREEN)
    elif "LỖI" in val.upper() or "LỖI" in str(value):
        return colored(f"❌ {value}", Color.RED)
    else:
        return colored(f"⚠️  {value}", Color.MAGENTA)


def progress_bar(done, total, width=30):
    """Tạo thanh progress bar ASCII."""
    if total == 0:
        return "[" + "─" * width + "] 0/0"
    filled = int(width * done / total)
    bar = "█" * filled + "░" * (width - filled)
    pct = done / total * 100
    return f"[{bar}] {done}/{total} ({pct:.0f}%)"


# ─────────────────────────────────────────────────────────────────────────────
# Đọc dữ liệu
# ─────────────────────────────────────────────────────────────────────────────
def read_tasks(cmd_path, target_date=None, show_all=False):
    """
    Đọc file Excel và trả về danh sách task.
    
    Args:
        cmd_path: Đường dẫn file Excel lệnh
        target_date: datetime.datetime — ngày cần lọc (None = hôm nay)
        show_all: Nếu True, không lọc theo ngày
    
    Returns:
        list[dict] — danh sách task
    """
    wb = openpyxl.load_workbook(cmd_path, keep_vba=True, data_only=True)
    ws = wb[SHEET_NAME]

    # Map header → column index
    header_map = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=HEADER_ROW, column=c).value
        if val:
            header_map[str(val).strip()] = c

    # Kiểm tra cột bắt buộc
    required = [COL_EXEC_DATE, COL_PROJECT, COL_FOLDER_STATUS, COL_IMP_STATUS, COL_CHANNEL]
    missing = [col for col in required if col not in header_map]
    if missing:
        print(colored(f"\n❌ Thiếu cột trong Excel: {missing}", Color.RED))
        print(f"   Các cột hiện có: {list(header_map.keys())}")
        wb.close()
        sys.exit(1)

    if target_date is None:
        target_date = datetime.datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)

    tasks = []
    for r in range(HEADER_ROW + 1, ws.max_row + 1):
        exec_date = ws.cell(row=r, column=header_map[COL_EXEC_DATE]).value
        project = ws.cell(row=r, column=header_map[COL_PROJECT]).value

        if not project or str(project).strip() == "" or str(project).strip().lower() == "nan":
            continue

        # Lọc theo ngày (trừ khi --all)
        if not show_all:
            if not isinstance(exec_date, datetime.datetime):
                continue
            if exec_date.replace(hour=0, minute=0, second=0, microsecond=0) != target_date:
                continue

        folder_status = ws.cell(row=r, column=header_map[COL_FOLDER_STATUS]).value
        imp_status = ws.cell(row=r, column=header_map[COL_IMP_STATUS]).value
        channel_id = ws.cell(row=r, column=header_map[COL_CHANNEL]).value

        tasks.append({
            "row": r,
            "date": exec_date.strftime("%Y-%m-%d") if isinstance(exec_date, datetime.datetime) else str(exec_date),
            "project": str(project).strip(),
            "folder_status": str(folder_status).strip() if folder_status else "",
            "imp_status": str(imp_status).strip() if imp_status else "",
            "channel": str(channel_id).strip() if channel_id and str(channel_id).strip().lower() != "nan" else "",
        })

    wb.close()
    return tasks


# ─────────────────────────────────────────────────────────────────────────────
# Hiển thị báo cáo
# ─────────────────────────────────────────────────────────────────────────────
def print_report(tasks, target_date_str, show_all=False):
    """In ra báo cáo tiến độ đẹp mắt."""

    separator = "═" * 80
    thin_sep = "─" * 80

    print()
    print(colored(separator, Color.CYAN))
    if show_all:
        print(colored("  📊  BÁO CÁO TIẾN ĐỘ — TẤT CẢ NGÀY", Color.BOLD))
    else:
        print(colored(f"  📊  BÁO CÁO TIẾN ĐỘ — NGÀY: {target_date_str}", Color.BOLD))
    print(colored(separator, Color.CYAN))

    if not tasks:
        print(colored("\n  ℹ️  Không có task nào cần thực hiện.\n", Color.YELLOW))
        return

    total = len(tasks)
    print(colored(f"\n  📌 Tổng số task: {total}\n", Color.BOLD))

    # ── Thống kê Folder_Create_status ─────────────────────────────────────
    folder_done = sum(1 for t in tasks if t["folder_status"].upper() == "DONE")
    folder_error = sum(1 for t in tasks if t["folder_status"] and "LỖI" in t["folder_status"].upper())
    folder_pending = total - folder_done - folder_error

    print(colored("  ┌─ 📁 FOLDER CREATE STATUS ─────────────────────────────", Color.BLUE))
    print(f"  │  {progress_bar(folder_done, total)}")
    print(f"  │  ✅ DONE: {folder_done}   ❌ Lỗi: {folder_error}   ⏳ Chưa xử lý: {folder_pending}")
    print(colored("  └─────────────────────────────────────────────────────────", Color.BLUE))

    print()

    # ── Thống kê Imp報告_Status ────────────────────────────────────────────
    imp_done = sum(1 for t in tasks if t["imp_status"].upper() == "DONE")
    imp_error = sum(1 for t in tasks if t["imp_status"] and "LỖI" in t["imp_status"].upper())
    imp_pending = total - imp_done - imp_error

    print(colored("  ┌─ 📋 IMP報告 STATUS ───────────────────────────────────", Color.BLUE))
    print(f"  │  {progress_bar(imp_done, total)}")
    print(f"  │  ✅ DONE: {imp_done}   ❌ Lỗi: {imp_error}   ⏳ Chưa xử lý: {imp_pending}")
    print(colored("  └─────────────────────────────────────────────────────────", Color.BLUE))

    # ── Tổng hợp tiến độ chung ────────────────────────────────────────────
    both_done = sum(1 for t in tasks if t["folder_status"].upper() == "DONE" and t["imp_status"].upper() == "DONE")

    print()
    print(colored("  ┌─ 🏁 TIẾN ĐỘ TỔNG HỢP (cả 2 bước DONE) ─────────────", Color.MAGENTA))
    print(f"  │  {progress_bar(both_done, total)}")
    print(colored("  └─────────────────────────────────────────────────────────", Color.MAGENTA))

    # ── Bảng chi tiết ─────────────────────────────────────────────────────
    print()
    print(colored(thin_sep, Color.DIM))
    print(colored("  📝  CHI TIẾT TỪNG TASK:", Color.BOLD))
    print(colored(thin_sep, Color.DIM))

    # Header
    print(f"  {'#':<4} {'Row':<5} {'Project':<30} {'Folder':<20} {'Imp報告':<20}")
    print(f"  {'─'*4} {'─'*5} {'─'*30} {'─'*20} {'─'*20}")

    for i, t in enumerate(tasks, 1):
        folder_icon = status_icon(t["folder_status"])
        imp_icon = status_icon(t["imp_status"])

        project_display = t["project"]
        if len(project_display) > 28:
            project_display = project_display[:25] + "..."

        print(f"  {i:<4} {t['row']:<5} {project_display:<30} {folder_icon:<32} {imp_icon:<32}")

    # ── Danh sách task có vấn đề ──────────────────────────────────────────
    problem_tasks = [t for t in tasks if
                     ("LỖI" in t["folder_status"].upper() if t["folder_status"] else False) or
                     ("LỖI" in t["imp_status"].upper() if t["imp_status"] else False)]

    if problem_tasks:
        print()
        print(colored(thin_sep, Color.RED))
        print(colored(f"  🚨  CÓ {len(problem_tasks)} TASK GẶP LỖI:", Color.RED + Color.BOLD))
        print(colored(thin_sep, Color.RED))
        for t in problem_tasks:
            reasons = []
            if t["folder_status"] and "LỖI" in t["folder_status"].upper():
                reasons.append(f"Folder: {t['folder_status']}")
            if t["imp_status"] and "LỖI" in t["imp_status"].upper():
                reasons.append(f"Imp: {t['imp_status']}")
            print(colored(f"  ❌ Row {t['row']} — {t['project']}", Color.RED))
            for reason in reasons:
                print(colored(f"     └─ {reason}", Color.DIM))

    # ── Danh sách task chưa xử lý ────────────────────────────────────────
    pending_tasks = [t for t in tasks if
                     not t["folder_status"] or
                     (t["folder_status"].upper() != "DONE" and "LỖI" not in t["folder_status"].upper()) or
                     not t["imp_status"] or
                     (t["imp_status"].upper() != "DONE" and "LỖI" not in t["imp_status"].upper())]

    if pending_tasks and both_done < total:
        remaining = total - both_done
        print()
        print(colored(f"  ⏳ Còn {remaining} task chưa hoàn thành đầy đủ.", Color.YELLOW))

    print()
    print(colored(separator, Color.CYAN))
    print()


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Báo cáo tiến độ task hàng ngày từ file Excel lệnh."
    )
    parser.add_argument(
        "--date",
        help="Ngày cần kiểm tra (format: YYYYMMDD). Mặc định = hôm nay.",
        default=None,
    )
    parser.add_argument(
        "--all",
        action="store_true",
        dest="show_all",
        help="Hiển thị tất cả task (không lọc theo ngày).",
    )
    parser.add_argument(
        "--no-slack",
        action="store_true",
        dest="no_slack",
        help="Chỉ hiển thị trên console, không gửi Slack.",
    )
    args = parser.parse_args()

    script_dir = Path(os.path.abspath(os.path.dirname(__file__)))
    cmd_path = script_dir / CMD_FILE

    if not cmd_path.exists():
        print(colored(f"\n❌ Không tìm thấy file lệnh: {cmd_path}", Color.RED))
        sys.exit(1)

    # Xác định ngày cần lọc
    if args.show_all:
        target_date = None
        target_date_str = "TẤT CẢ"
    elif args.date:
        try:
            target_date = datetime.datetime.strptime(args.date, "%Y%m%d")
            target_date_str = target_date.strftime("%Y-%m-%d (%A)")
        except ValueError:
            print(colored(f"\n❌ Sai format ngày: '{args.date}'. Dùng YYYYMMDD (ví dụ: 20260525)", Color.RED))
            sys.exit(1)
    else:
        target_date = datetime.datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
        target_date_str = target_date.strftime("%Y-%m-%d (%A)")

    # Đọc và hiển thị trên console
    tasks = read_tasks(cmd_path, target_date, show_all=args.show_all)
    print_report(tasks, target_date_str, show_all=args.show_all)

    # Gửi Slack tự động (đọc channel từ cột 未実行_報告_chanel_id)
    if not args.no_slack and tasks:
        token = load_slack_token()
        slack_text = format_slack_report(tasks, target_date_str, show_all=args.show_all)

        # Lấy danh sách channel duy nhất từ các task
        channels = set(t["channel"] for t in tasks if t["channel"])

        if not channels:
            logger.warning("Không tìm thấy Channel ID nào trong cột 未実行_報告_chanel_id. Bỏ qua gửi Slack.")
        else:
            for ch in channels:
                send_slack_message(token, ch, slack_text)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        print(colored(f"\n❌ Lỗi nghiêm trọng: {e}", Color.RED))
        print(traceback.format_exc())
    finally:
        print()
        os.system("pause")

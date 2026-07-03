# =============================================================================
# Tool Name    : Report Navigator – Imp Flag Slack Notifier
# Version      : 2.0.0
# Author       : DX Team – CA Advance VN
# Last Updated : 2025-07-10
# Description  : Đọc file Excel lệnh, kiểm tra kết quả chạy báo cáo hàng ngày,
#                phân loại Imp_Flag từ CSV và gửi tổng hợp lên Slack.
# Usage        : python main.py [--dry-run]
# =============================================================================

import argparse
import datetime
import logging
import os
import re
import sys
import time
import glob
from pathlib import Path

import openpyxl
import pandas as pd
import requests
from dotenv import load_dotenv

# Chú ý: Vì get_app_dir() được định nghĩa ở dưới, ta sẽ gọi nó ở đây để lấy đúng file .env
# khi chạy từ ổ đĩa mạng (UNC path).
def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(os.path.dirname(sys.executable))
    return Path(os.path.abspath(os.path.dirname(__file__)))

env_path = get_app_dir() / ".env"
load_dotenv(dotenv_path=env_path)

# ---------------------------------------------------------------------------
# Logging Setup
# ---------------------------------------------------------------------------
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
CMD_FILE              = "Report_Navigator_Cmd.xlsm"
SHEET_NAME            = "Check_Cmd"
HEADER_ROW            = 11
HTTP_TIMEOUT_SECONDS  = 30
MAX_SLACK_RETRIES     = 3
SUPPORTED_ENCODINGS   = ["utf-8-sig", "utf-16", "cp932", "latin-1"]
SLACK_API_URL         = "https://slack.com/api/chat.postMessage"

# ---------------------------------------------------------------------------
# Runtime Config – đọc từ biến môi trường, KHÔNG hardcode
# ---------------------------------------------------------------------------
_token_path_str = os.getenv("SLACK_TOKEN_PATH", "")
SLACK_TOKEN_PATH = Path(_token_path_str) if _token_path_str else None


# ---------------------------------------------------------------------------
# Slack Token Loader
# ---------------------------------------------------------------------------
def load_slack_token() -> str:
    """
    Đọc Slack Bot Token từ đường dẫn được cấu hình qua biến môi trường
    SLACK_TOKEN_PATH. Không hardcode path chứa PII (mã NV, tên người).
    """
    if not SLACK_TOKEN_PATH:
        logger.warning("Chưa cấu hình SLACK_TOKEN_PATH trong .env hoặc biến môi trường.")
        return ""
    try:
        with open(SLACK_TOKEN_PATH, "r", encoding="utf-8") as f:
            return f.read().strip()
    except FileNotFoundError:
        logger.warning("Không tìm thấy file token. Kiểm tra biến SLACK_TOKEN_PATH trong .env")
        return ""
    except PermissionError:
        logger.warning("Không có quyền đọc file token. Kiểm tra quyền truy cập.")
        return ""


SLACK_TOKEN = load_slack_token()


# ---------------------------------------------------------------------------
# Slack Helpers
# ---------------------------------------------------------------------------
def is_valid_slack_channel(channel_id: str) -> bool:
    """
    Kiểm tra channel_id có đúng định dạng Slack không.
    Slack channel/DM/group bắt đầu bằng C, D hoặc G + 8 ký tự alphanumeric trở lên.
    """
    if not channel_id:
        return False
    return bool(re.match(r"^[CDG][A-Z0-9]{8,}$", str(channel_id).strip()))


def send_slack_message(channel_id: str, text: str, dry_run: bool = False) -> bool:
    """
    Gửi message tới Slack với timeout 30s và retry 3 lần (exponential backoff).
    Trả về True nếu thành công, False nếu thất bại.
    """
    if dry_run:
        logger.info("[DRY-RUN] Sẽ gửi tới %s:\n%s", channel_id, text[:200])
        return True

    if not SLACK_TOKEN:
        logger.warning("Chưa có Slack Token. Bỏ qua gửi tin tới: %s", channel_id)
        return False

    if not is_valid_slack_channel(channel_id):
        logger.warning("Channel ID không hợp lệ: '%s'. Bỏ qua.", channel_id)
        return False

    headers = {"Authorization": f"Bearer {SLACK_TOKEN}"}
    payload = {"channel": channel_id, "text": text}

    for attempt in range(1, MAX_SLACK_RETRIES + 1):
        try:
            resp = requests.post(
                SLACK_API_URL,
                headers=headers,
                json=payload,
                timeout=HTTP_TIMEOUT_SECONDS,
            )
            resp.raise_for_status()
            resp_json = resp.json()

            if not resp_json.get("ok"):
                logger.error(
                    "Lỗi Slack API tới %s: %s", channel_id, resp_json.get("error")
                )
                return False

            logger.info("Gửi Slack thành công tới %s", channel_id)
            return True

        except requests.exceptions.Timeout:
            wait = 2 ** attempt  # Exponential backoff: 2s, 4s, 8s
            logger.warning(
                "Timeout lần %d/%d. Thử lại sau %ds...",
                attempt, MAX_SLACK_RETRIES, wait
            )
            time.sleep(wait)

        except requests.exceptions.RequestException as e:
            logger.error("Lỗi kết nối Slack (lần %d/%d): %s", attempt, MAX_SLACK_RETRIES, e)
            time.sleep(2 ** attempt)

    logger.error(
        "Gửi Slack thất bại sau %d lần thử tới %s", MAX_SLACK_RETRIES, channel_id
    )
    return False


# ---------------------------------------------------------------------------
# Message Formatters
# ---------------------------------------------------------------------------
def format_clean_list(df: pd.DataFrame) -> str:
    """
    Định dạng DataFrame thành dạng text thuần, dùng khoảng trắng thay dấu |.
    Dùng để format danh sách Campaign/Ad gửi lên Slack.
    """
    if df.empty:
        return ""
    rows = ["    ".join(str(x) for x in row.values) for _, row in df.iterrows()]
    return "\n".join(rows)


def append_error(
    dic: dict, channel: str, slack_id: str, project: str, reason: str
) -> None:
    """Thêm một mục lỗi vào dict tổng hợp, nhóm theo channel."""
    if not channel:
        return
    mention = f"<@{slack_id}> " if slack_id else ""
    msg = f"• 📁 *Project:* `{project}`\n   └ {mention}❌ {reason}"
    dic.setdefault(channel, []).append(msg)


def append_data(
    dic: dict,
    channel: str,
    slack_id: str,
    greeting: str,
    project: str,
    list_str: str,
) -> None:
    """Thêm một block dữ liệu vào dict tổng hợp, nhóm theo channel."""
    if not channel:
        return
    mention = f"<@{slack_id}>\n" if slack_id else ""
    greet = f"{greeting}\n" if greeting and str(greeting).lower() != "nan" else ""
    block = f"{mention}{greet}{list_str}"
    dic.setdefault(channel, []).append(block)


# ---------------------------------------------------------------------------
# Excel COM Writer – ghi Status vào file .xlsm không mất Form Controls
# ---------------------------------------------------------------------------
def write_status_via_com(cmd_path: Path, header_map: dict, status_updates: dict) -> None:
    """
    Ghi cột Imp報告_Status vào file .xlsm qua win32com.
    Dùng try/finally để đảm bảo Excel process luôn được Quit dù có lỗi.
    """
    excel = None
    wb_com = None

    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False

        wb_com = excel.Workbooks.Open(str(cmd_path.resolve()))

        if wb_com.ReadOnly:
            logger.error(
                "File '%s' đang có người mở (chỉ đọc). Không thể lưu trạng thái!", CMD_FILE
            )
            return

        ws_com = wb_com.Sheets(SHEET_NAME)
        status_col_idx = header_map["Imp報告_Status"]

        for row_idx, status_msg in status_updates.items():
            ws_com.Cells(row_idx, status_col_idx).Value = status_msg

        wb_com.Save()
        logger.info("Đã cập nhật cột Imp報告_Status thành công.")

    except ImportError:
        logger.error("Thư viện pywin32 chưa cài. Chạy: pip install pywin32")
    except Exception as e:
        logger.error("Lỗi khi lưu file Excel qua COM: %s", e)

    finally:
        # Đảm bảo luôn đóng workbook và thoát Excel dù có lỗi
        try:
            if wb_com:
                wb_com.Close(SaveChanges=False)
            if excel:
                excel.Quit()
        except Exception:
            pass

        try:
            import pythoncom
            pythoncom.CoUninitialize()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# CSV Reader – thử nhiều encoding, tự nhận diện separator
# ---------------------------------------------------------------------------
def read_csv_auto(csv_path: str) -> pd.DataFrame | None:
    """
    Thử đọc file CSV với nhiều encoding khác nhau.
    Tự nhận diện separator (tab hoặc dấu phẩy) từ dòng đầu tiên.
    Trả về DataFrame nếu thành công, None nếu thất bại toàn bộ.
    """
    for enc in SUPPORTED_ENCODINGS:
        try:
            with open(csv_path, "r", encoding=enc) as f:
                first_line = f.readline()
            sep = "\t" if "\t" in first_line else ","
            df = pd.read_csv(csv_path, encoding=enc, sep=sep)
            logger.debug("Đọc CSV thành công với encoding: %s", enc)
            return df
        except (UnicodeDecodeError, UnicodeError) as e:
            logger.debug("Encoding %s không phù hợp cho %s: %s", enc, Path(csv_path).name, e)
        except Exception as e:
            logger.warning(
                "Lỗi không xác định khi đọc CSV với encoding %s: %s", enc, e
            )
    return None


# ---------------------------------------------------------------------------
# Nashi List Builder – xây danh sách imp_なし từ file cấu hình hoặc CSV
# ---------------------------------------------------------------------------
def build_nashi_list(
    project_dir: Path,
    project: str,
    df: pd.DataFrame,
    target_col: str,
    ari_items: set,
) -> list:
    """
    Xây danh sách Imp_なし theo thứ tự ưu tiên:
    1. Đọc từ sheet 'Category' trong file Excel cấu hình của project.
    2. Fallback: lọc trực tiếp từ DataFrame CSV nếu không có file cấu hình.
    """
    nashi_list = []
    check_setting_files = [
        f for f in project_dir.glob("*.xls*") if not f.name.startswith("~")
    ]

    if check_setting_files:
        setting_file = next(
            (f for f in check_setting_files if project.lower() in f.name.lower()),
            check_setting_files[0],
        )
        nashi_list = _read_nashi_from_setting(setting_file, ari_items)
    else:
        nashi_list = _read_nashi_from_df(df, target_col)

    return nashi_list


def _read_nashi_from_setting(setting_file: Path, ari_items: set) -> list:
    """Đọc danh sách Imp_なし từ sheet 'Category' trong file Excel cấu hình."""
    nashi_list = []
    try:
        setting_wb = openpyxl.load_workbook(setting_file, data_only=True)
        if "Category" not in setting_wb.sheetnames:
            setting_wb.close()
            return nashi_list

        ws_cat = setting_wb["Category"]
        start_reading = False
        HEADER_MARKERS = {"キャンペーン", "広告名", "広告 ID", "広告ID"}

        for row_idx in range(1, ws_cat.max_row + 1):
            val = ws_cat.cell(row=row_idx, column=3).value
            if val is None:
                continue
            val_str = str(val).strip()
            if val_str in HEADER_MARKERS:
                start_reading = True
                continue
            if start_reading and val_str:
                if val_str not in ari_items and val_str not in nashi_list:
                    nashi_list.append(val_str)

        setting_wb.close()
    except Exception as e:
        logger.error("Lỗi đọc file cấu hình '%s': %s", setting_file.name, e)

    return nashi_list


def _read_nashi_from_df(df: pd.DataFrame, target_col: str) -> list:
    """Fallback: lọc Imp_なし trực tiếp từ DataFrame CSV."""
    nashi_list = []
    df_nashi = df[df[target_col] == "imp_なし"]

    nashi_cols = []
    for col in ["キャンペーン", "広告名", "広告 ID", "広告ID"]:
        if col in df.columns:
            nashi_cols.append(col)
            break  # Chỉ lấy cột đầu tiên tìm thấy để tránh trùng lặp

    if not nashi_cols:
        return nashi_list

    for _, row_val in df_nashi.iterrows():
        val_str = " - ".join(
            str(row_val[c]).strip() for c in nashi_cols if pd.notna(row_val[c])
        )
        if val_str and val_str not in nashi_list:
            nashi_list.append(val_str)

    return nashi_list


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main() -> None:
    # --- CLI Arguments ---
    parser = argparse.ArgumentParser(description="Imp Report Navigator")
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Chạy thử – không gửi Slack thật, không ghi file Excel",
    )
    args = parser.parse_args()

    if args.dry_run:
        logger.info("🔸 Đang chạy ở chế độ DRY-RUN – không gửi Slack, không ghi Excel.")

    # --- Kiểm tra file lệnh ---
    script_dir = get_app_dir()
    cmd_path = script_dir / CMD_FILE

    if not cmd_path.exists():
        logger.error("Không tìm thấy file lệnh: %s", CMD_FILE)
        return

    # Kiểm tra file có đang bị mở không (lock check)
    try:
        with open(cmd_path, "r+b"):
            pass
    except PermissionError:
        logger.error(
            "File '%s' đang được mở. Vui lòng đóng file và chạy lại!", CMD_FILE
        )
        return
    except Exception as e:
        logger.error("Không thể mở file '%s': %s", CMD_FILE, e)
        return

    # --- Đọc file Excel lệnh ---
    today_dt = datetime.datetime.today().replace(
        hour=0, minute=0, second=0, microsecond=0
    )
    today_str = datetime.datetime.today().strftime("%Y%m%d")

    logger.info("Đang đọc file Excel lệnh...")
    wb = openpyxl.load_workbook(cmd_path, keep_vba=True, data_only=True)
    ws = wb[SHEET_NAME]

    # Map tên Header → số cột
    header_map: dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=HEADER_ROW, column=c).value
        if val:
            header_map[str(val).strip()] = c

    # Kiểm tra cột bắt buộc
    req_cols = [
        "実行_Date", "project",
        "Imp_あり_SlackID", "Imp_あり_chanel_id", "Imp_あり_送付内容",
        "Imp_なし_SlackID", "Imp_なし_chanel_id", "Imp_なし_送付内容",
        "未実行_報告_chanel_id", "未実行_報告_SlackID",
        "Imp報告_Status",
    ]
    for rq in req_cols:
        if rq not in header_map:
            logger.error("Cột '%s' không tồn tại trong Header dòng %d!", rq, HEADER_ROW)
            wb.close()
            return

    # --- Khởi tạo bộ tổng hợp ---
    errors_no_project: dict[str, list] = {}
    errors_no_today:   dict[str, list] = {}
    errors_no_uploaddata: dict[str, list] = {}
    imp_ari_data:      dict[str, list] = {}
    imp_nashi_data:    dict[str, list] = {}
    status_updates:    dict[int, str]  = {}

    processed_count = 0
    row_count = ws.max_row
    logger.info("Đang duyệt %d dòng công việc...", row_count - HEADER_ROW)

    # --- Duyệt từng dòng ---
    for r in range(HEADER_ROW + 1, row_count + 1):
        exec_date = ws.cell(row=r, column=header_map["実行_Date"]).value

        # Chỉ xử lý dòng có ngày hôm nay
        if not isinstance(exec_date, datetime.datetime) or exec_date != today_dt:
            continue

        # Bỏ qua nếu đã DONE
        current_status = ws.cell(row=r, column=header_map["Imp報告_Status"]).value
        if current_status and str(current_status).strip().upper() == "DONE":
            logger.info("Row %d: Imp報告_Status đã là DONE → skip", r)
            continue

        project = ws.cell(row=r, column=header_map["project"]).value
        if not project:
            continue

        processed_count += 1

        # Đọc thông tin Slack
        ch_ari   = ws.cell(row=r, column=header_map["Imp_あり_chanel_id"]).value
        sk_ari   = ws.cell(row=r, column=header_map["Imp_あり_SlackID"]).value
        gt_ari   = ws.cell(row=r, column=header_map["Imp_あり_送付内容"]).value
        ch_nashi = ws.cell(row=r, column=header_map["Imp_なし_chanel_id"]).value
        sk_nashi = ws.cell(row=r, column=header_map["Imp_なし_SlackID"]).value
        gt_nashi = ws.cell(row=r, column=header_map["Imp_なし_送付内容"]).value
        ch_err   = ws.cell(row=r, column=header_map["未実行_報告_chanel_id"]).value
        sk_err   = ws.cell(row=r, column=header_map["未実行_報告_SlackID"]).value

        # Kiểm tra thư mục project
        project_dir = script_dir / "Report" / project
        if not project_dir.exists():
            status_updates[r] = "Lỗi: Không có folder project"
            append_error(errors_no_project, ch_err, sk_err, project, "Không có folder project")
            continue

        # Kiểm tra thư mục ngày hôm nay
        today_dir = project_dir / today_str
        if not today_dir.exists():
            status_updates[r] = "Lỗi: Chưa thực hiện hôm nay"
            append_error(
                errors_no_today, ch_err, sk_err, project,
                "Chưa thực hiện hôm nay (không tìm thấy folder %s)" % today_str,
            )
            continue

        # Tìm file CSV UploadData
        output_dir = today_dir / "2_OutputC"
        csv_files = glob.glob(str(output_dir / "*UploadData*.csv"))
        if not csv_files:
            status_updates[r] = "Lỗi: Không tìm thấy file UploadData"
            append_error(
                errors_no_uploaddata, ch_err, sk_err, project,
                "Không tìm thấy file UploadData trong thư mục OutputC"
            )
            logger.warning("Không tìm thấy file UploadData cho project: %s", project)
            continue

        # Đọc CSV
        df = read_csv_auto(csv_files[0])
        if df is None:
            status_updates[r] = "Lỗi: Không thể đọc file CSV (encoding không hỗ trợ)"
            logger.error("Không thể đọc file CSV: %s", Path(csv_files[0]).name)
            continue

        # Tìm cột Flag
        target_col = None
        if "Imp_Flag" in df.columns:
            target_col = "Imp_Flag"
        elif "Flag" in df.columns:
            target_col = "Flag"

        if not target_col:
            status_updates[r] = "Lỗi: File CSV không có cột Imp_Flag hoặc Flag"
            logger.error("File CSV không có cột Imp_Flag hoặc Flag: %s", project)
            continue

        # Normalize về chữ thường để so sánh
        df[target_col] = df[target_col].astype(str).str.lower()
        df_ari = df[df[target_col] == "imp_あり"]

        # Tập hợp các item có Imp_あり (để loại trừ khi build nashi_list)
        ari_items: set[str] = set()
        for col in ["キャンペーン", "広告名", "広告 ID", "広告ID"]:
            if col in df.columns:
                ari_items.update(df_ari[col].dropna().astype(str).str.strip())

        # Xây danh sách Imp_なし
        nashi_list = build_nashi_list(project_dir, project, df, target_col, ari_items)

        # Xác định cột hiển thị
        cols_to_keep = []
        for col in ["キャンペーン", "広告名", "広告 ID", "広告ID"]:
            if col in df.columns:
                cols_to_keep.append(col)
        if not cols_to_keep:
            cols_to_keep.append(target_col)

        # Tổng hợp Imp_あり
        if not df_ari.empty and ch_ari:
            list_str = format_clean_list(df_ari[cols_to_keep])
            append_data(imp_ari_data, ch_ari, sk_ari, gt_ari, project, list_str)

        # Tổng hợp Imp_なし
        if nashi_list and ch_nashi:
            nashi_str = "\n".join(f"{camp}    imp_なし" for camp in nashi_list)
            append_data(imp_nashi_data, ch_nashi, sk_nashi, gt_nashi, project, nashi_str)

        status_updates[r] = "DONE"

    logger.info("Đã duyệt xong %d công việc hôm nay.", processed_count)
    wb.close()

    # --- Ghi trạng thái vào Excel ---
    if status_updates:
        if args.dry_run:
            logger.info(
                "[DRY-RUN] Bỏ qua ghi %d cập nhật trạng thái vào Excel.",
                len(status_updates),
            )
        else:
            write_status_via_com(cmd_path, header_map, status_updates)

    # --- Gửi Slack ---
    logger.info("Tiến hành gửi thống kê lên Slack...")

    for ch, msgs in errors_no_project.items():
        text = "🚨 *[CẢNH BÁO] Có %d Project CHƯA TẠO THƯ MỤC REPORT:*\n\n%s" % (
            len(msgs), "\n".join(msgs)
        )
        send_slack_message(ch, text, dry_run=args.dry_run)

    for ch, msgs in errors_no_today.items():
        text = "⚠️ *[CẢNH BÁO] Có %d Project CHƯA CHẠY BÁO CÁO HÔM NAY:*\n\n%s" % (
            len(msgs), "\n".join(msgs)
        )
        send_slack_message(ch, text, dry_run=args.dry_run)

    for ch, msgs in errors_no_uploaddata.items():
        text = "❌ *[CẢNH BÁO] Có %d Project THIẾU FILE UPLOAD DATA (CHƯA XUẤT CSV):*\n\n%s" % (
            len(msgs), "\n".join(msgs)
        )
        send_slack_message(ch, text, dry_run=args.dry_run)

    for ch, blocks in imp_ari_data.items():
        text = "*✅ [TỔNG HỢP] Dữ liệu có Imp_Flag: `imp_あり`:*\n\n" + "\n\n---\n\n".join(blocks)
        send_slack_message(ch, text, dry_run=args.dry_run)

    for ch, blocks in imp_nashi_data.items():
        text = "*✅ [TỔNG HỢP] Dữ liệu có Imp_Flag: `imp_なし`:*\n\n" + "\n\n---\n\n".join(blocks)
        send_slack_message(ch, text, dry_run=args.dry_run)

    logger.info("✅ Hoàn tất.")


# ---------------------------------------------------------------------------
# Entry Point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    try:
        main()
    except Exception:
        import traceback
        logger.error("Lỗi nghiêm trọng (Crash):")
        logger.error(traceback.format_exc())
    finally:
        print("\n" + "=" * 60)
        if sys.platform == "win32":
            input("\nNhấn Enter để thoát...")
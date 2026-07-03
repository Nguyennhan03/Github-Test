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

load_dotenv()  # Đọc từ file .env nếu có

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger(__name__)

CMD_FILE = "Report_Navigator_Cmd.xlsm"
SHEET_NAME = "Check_Cmd"
HEADER_ROW = 11
HTTP_TIMEOUT_SECONDS = 30
MAX_SLACK_RETRIES = 3
SUPPORTED_ENCODINGS = ["utf-8-sig", "utf-16", "cp932", "latin-1"]

def get_app_dir():
    """Trả về thư mục chứa script (.py) hoặc file exe (.exe) tuỳ theo cách chạy.
    Khi PyInstaller đóng gói thành .exe, __file__ trỏ tới thư mục tạm (_MEIxxxxx),
    nên ta phải dùng sys.executable để lấy đường dẫn thật của file .exe."""
    if getattr(sys, 'frozen', False):
        # Đang chạy dưới dạng exe (PyInstaller)
        return Path(os.path.dirname(sys.executable))
    else:
        # Đang chạy dưới dạng script .py
        return Path(os.path.abspath(os.path.dirname(__file__)))

# Đọc đường dẫn token từ biến môi trường hoặc file .env
# Không hardcode đường dẫn chứa PII (mã NV, tên người dùng)
_token_path_str = os.getenv("SLACK_TOKEN_PATH", "")
SLACK_TOKEN_PATH = Path(_token_path_str) if _token_path_str else None

def load_slack_token():
    """Đọc Slack Bot Token từ đường dẫn được cấu hình qua biến môi trường SLACK_TOKEN_PATH."""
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
SLACK_API_URL = "https://slack.com/api/chat.postMessage"

def is_valid_slack_channel(channel_id: str) -> bool:
    """Kiểm tra channel_id có đúng định dạng Slack (C... hoặc D... hoặc G...)."""
    if not channel_id:
        return False
    return bool(re.match(r'^[CDG][A-Z0-9]{8,}$', str(channel_id).strip()))


def send_slack_message(channel_id: str, text: str, dry_run: bool = False) -> bool:
    """Gửi message tới Slack với timeout và retry logic."""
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
                timeout=HTTP_TIMEOUT_SECONDS
            )
            resp.raise_for_status()
            resp_json = resp.json()

            if not resp_json.get("ok"):
                logger.error("Lỗi Slack API tới %s: %s", channel_id, resp_json.get("error"))
                return False

            logger.info("Gửi Slack thành công tới %s", channel_id)
            return True

        except requests.exceptions.Timeout:
            wait = 2 ** attempt  # Exponential backoff: 2s, 4s, 8s
            logger.warning("Timeout lần %d/%d. Thử lại sau %ds...", attempt, MAX_SLACK_RETRIES, wait)
            time.sleep(wait)
        except requests.exceptions.RequestException as e:
            logger.error("Lỗi kết nối Slack (lần %d): %s", attempt, e)
            time.sleep(2 ** attempt)

    logger.error("Gửi Slack thất bại sau %d lần thử tới %s", MAX_SLACK_RETRIES, channel_id)
    return False

def format_clean_list(df):
    """Định dạng pandas dataframe thành dạng danh sách text trơn, dùng khoảng trắng thay cho dấu |."""
    if df.empty:
        return ""
    rows = []
    for _, row in df.iterrows():
        # Dùng khoảng trắng để nối các giá trị
        rows.append("    ".join(str(x) for x in row.values))
    return "\n".join(rows)

def append_error(dic, channel, slack_id, project, reason):
    if not channel: return
    # Định dạng mention người phụ trách
    mention = f"<@{slack_id}> " if slack_id else ""
    # Sắp xếp lại nhìn cho đẹp và rõ ràng hơn
    msg = f"• 📁 *Project:* `{project}`\n   └ {mention}❌ {reason}"
    dic.setdefault(channel, []).append(msg)

def append_data(dic, channel, slack_id, greeting, project, list_str):
    if not channel: return
    mention = f"<@{slack_id}>\n" if slack_id else ""
    greet = f"{greeting}\n" if greeting and str(greeting).lower() != "nan" else ""
    # Đã xoá dòng ghi Project đi vì trong greeting đã có sẵn thông tin
    block = f"{mention}{greet}{list_str}"
    dic.setdefault(channel, []).append(block)

def main():
    # Parse CLI arguments
    parser = argparse.ArgumentParser(description="Imp Report Navigator")
    parser.add_argument("--dry-run", action="store_true",
                        help="Chạy thử – không gửi Slack thật, không ghi file Excel")
    args = parser.parse_args()

    if args.dry_run:
        logger.info("🔸 Đang chạy ở chế độ DRY-RUN – không gửi Slack, không ghi file Excel.")

    script_dir = get_app_dir()
    cmd_path = script_dir / CMD_FILE
    
    if not cmd_path.exists():
        logger.error("Không tìm thấy file lệnh: %s", cmd_path.name)
        return

    # Check xem file Excel có đang bị mở không
    try:
        with open(cmd_path, 'r+b') as f:
            pass
    except PermissionError:
        logger.error(f"❌ LỖI: File '{CMD_FILE}' đang được mở bởi ai đó. Không thể đọc hay cập nhật Imp報告_Status. Vui lòng đóng file và chạy lại!")
        return
    except Exception as e:
        logger.error(f"❌ LỖI không thể mở file '{CMD_FILE}': {e}")
        return

    today_dt = datetime.datetime.today().replace(hour=0, minute=0, second=0, microsecond=0)
    today_str = datetime.datetime.today().strftime("%Y%m%d")

    logger.info("Đang đọc file Excel...")
    wb = openpyxl.load_workbook(cmd_path, keep_vba=True, data_only=True)
    ws = wb[SHEET_NAME]

    # Map Header ra số cột
    header_map = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=HEADER_ROW, column=c).value
        if val:
            val_str = str(val).strip()
            # Bỏ ký tự xuống dòng hoặc khoảng trắng hỏng nếu có
            header_map[val_str] = c

    # Các cột bắt buộc (theo Header mới)
    req_cols = [
        "実行_Date", "project", 
        "Imp_あり_SlackID", "Imp_あり_chanel_id", "Imp_あり_送付内容",
        "Imp_なし_SlackID", "Imp_なし_chanel_id", "Imp_なし_送付内容",
        "未実行_報告_chanel_id", "未実行_報告_SlackID",
        "Imp報告_Status"
    ]
    for rq in req_cols:
        if rq not in header_map:
            logger.error(f"X Lỗi: Cột '{rq}' không tồn tại trong Header dòng 11!")
            return

    errors_no_project = {}
    errors_no_today = {}
    
    imp_ari_data = {}
    imp_nashi_data = {}

    status_updates = {} # Biến lưu lại trạng thái để ghi bằng COM

    processed_count = 0
    row_count = ws.max_row
    
    logger.info(f"Đang duyệt {row_count - HEADER_ROW} dòng công việc...")
    
    for r in range(HEADER_ROW + 1, row_count + 1):
        exec_date = ws.cell(row=r, column=header_map["実行_Date"]).value
        
        # Bỏ qua nếu dòng ngày tháng không thuộc định dạng Datetime hoặc khác hôm nay
        if not isinstance(exec_date, datetime.datetime) or exec_date != today_dt:
            continue
            
        # Kiểm tra Imp報告_Status xem đã xử lý xong hôm nay chưa
        current_status = ws.cell(row=r, column=header_map["Imp報告_Status"]).value
        if current_status and str(current_status).strip().upper() == "DONE":
            logger.info(f"Row {r}: Imp報告_Status đã là DONE cho ngày hôm nay → skip (không báo lại lên Slack)")
            continue

        project = ws.cell(row=r, column=header_map["project"]).value
        if not project:
            continue
            
        processed_count += 1
            
        # Đọc thông tin Slack cho từng trường hợp
        # 1. Trường hợp có Imp
        ch_ari = ws.cell(row=r, column=header_map["Imp_あり_chanel_id"]).value
        sk_ari = ws.cell(row=r, column=header_map["Imp_あり_SlackID"]).value
        gt_ari = ws.cell(row=r, column=header_map["Imp_あり_送付内容"]).value
        
        # 2. Trường hợp không Imp
        ch_nashi = ws.cell(row=r, column=header_map["Imp_なし_chanel_id"]).value
        sk_nashi = ws.cell(row=r, column=header_map["Imp_なし_SlackID"]).value
        gt_nashi = ws.cell(row=r, column=header_map["Imp_なし_送付内容"]).value

        # 3. Trường hợp lỗi/chưa chạy
        ch_err = ws.cell(row=r, column=header_map["未実行_報告_chanel_id"]).value
        sk_err = ws.cell(row=r, column=header_map["未実行_報告_SlackID"]).value

        project_dir = script_dir / "Report" / project
        if not project_dir.exists():
            status_updates[r] = "Lỗi: Không có folder project"
            append_error(errors_no_project, ch_err, sk_err, project, "Không có folder project")
            continue

        today_dir = project_dir / today_str
        if not today_dir.exists():
            status_updates[r] = "Lỗi: Chưa thực hiện hôm nay"
            append_error(errors_no_today, ch_err, sk_err, project, f"Chưa thực hiện hôm nay (không tìm thấy folder {today_str})")
            continue

        output_dir = today_dir / "2_OutputC"
        search_pattern = str(output_dir / "*UploadData*.csv")
        csv_files = glob.glob(search_pattern)

        if not csv_files:
            status_updates[r] = "Lỗi: Không tìm thấy file UploadData"
            # Bạn có thể cân nhắc gửi Slack cho trường hợp này nữa nếu cần thiết!
            continue

        # Thử đọc CSV với nhiều encoding và tự nhận diện dấu phân cách (\t hoặc ,)
        csv_path = csv_files[0]
        df = None
        for enc in SUPPORTED_ENCODINGS:
            try:
                with open(csv_path, "r", encoding=enc) as f:
                    first_line = f.readline()
                sep = "\t" if "\t" in first_line else ","
                df = pd.read_csv(csv_path, encoding=enc, sep=sep)
                break
            except (UnicodeDecodeError, UnicodeError) as e:
                logger.debug("Encoding %s không phù hợp cho %s: %s", enc, Path(csv_path).name, e)
                continue
            except Exception as e:
                logger.warning("Lỗi không xác định khi đọc CSV với encoding %s: %s", enc, e)
                continue
        
        if df is None:
            status_updates[r] = "Lỗi: Không thể đọc file CSV (encoding không hỗ trợ)"
            logger.error(f"  ❌  Không thể đọc file CSV: {csv_path}")
            continue

        # Tìm cột cờ (Imp_Flag hoặc Flag)
        target_col = None
        if "Imp_Flag" in df.columns:
            target_col = "Imp_Flag"
        elif "Flag" in df.columns:
            target_col = "Flag"

        if not target_col:
            status_updates[r] = "Lỗi: File Upload CSV không có cột Imp_Flag hoặc Flag"
            continue

        # Đưa về chữ thường để so sánh tránh phân biệt hoa thường (Imp_あり vs imp_あり)
        df[target_col] = df[target_col].astype(str).str.lower()
        df_ari = df[df[target_col] == "imp_あり"]
        
        # 1. Tập hợp các đối tượng (Campaign / Ad Name / Ad ID) có Imp_あり
        ari_items = set()
        for col in ["キャンペーン", "広告名", "広告 ID", "広告ID"]:
            if col in df.columns:
                ari_items.update(df_ari[col].dropna().astype(str).str.strip())
            
        # 2. Xây dựng danh sách Imp_なし dựa trên file excel cấu hình
        nashi_list = []
        check_setting_files = [f for f in project_dir.glob("*.xls*") if not f.name.startswith("~")]
        if check_setting_files:
            # Ưu tiên file có chứa tên project, nếu không lấy file đầu tiên
            setting_file = next((f for f in check_setting_files if project.lower() in f.name.lower()), check_setting_files[0])
            try:
                setting_wb = openpyxl.load_workbook(setting_file, data_only=True)
                if "Category" in setting_wb.sheetnames:
                    ws_cat = setting_wb["Category"]
                    start_reading = False
                    for row_idx in range(1, ws_cat.max_row + 1):
                        val = ws_cat.cell(row=row_idx, column=3).value
                        if val is not None:
                            val_str = str(val).strip()
                            # Kiểm tra header của danh sách đối tượng
                            if val_str in ["キャンペーン", "広告名", "広告 ID", "広告ID"]:
                                start_reading = True
                                continue
                            # Nếu bắt đầu đọc và có giá trị, và không nằm trong tập Imp_あり
                            if start_reading and val_str:
                                if val_str not in ari_items and val_str not in nashi_list:
                                    nashi_list.append(val_str)
                setting_wb.close()
            except Exception as e:
                logger.error(f"Lỗi đọc file cấu hình cho {project}: {e}")
        else:
            # Nếu không tìm thấy file excel cấu hình, lấy giá trị imp_なし có sẵn trong df
            df_nashi = df[df[target_col] == "imp_なし"]
            
            nashi_cols = []
            if "キャンペーン" in df.columns: nashi_cols.append("キャンペーン")
            if "広告名" in df.columns: nashi_cols.append("広告名")
            if "広告 ID" in df.columns: nashi_cols.append("広告 ID")
            elif "広告ID" in df.columns: nashi_cols.append("広告ID")

            if nashi_cols:
                for _, r_val in df_nashi.iterrows():
                    val_str = " - ".join(str(r_val[c]).strip() for c in nashi_cols if pd.notna(r_val[c]))
                    if val_str and val_str not in nashi_list:
                        nashi_list.append(val_str)

        # Lọc để hiển thị thông tin Campaign / Ad Name / Ad ID (thay vì chữ imp_あり)
        cols_to_keep = []
        if "キャンペーン" in df.columns:
            cols_to_keep.append("キャンペーン")
        if "広告名" in df.columns:
            cols_to_keep.append("広告名")
        if "広告 ID" in df.columns:
            cols_to_keep.append("広告 ID")
        elif "広告ID" in df.columns:
            cols_to_keep.append("広告ID")
            
        if not cols_to_keep:
            cols_to_keep.append(target_col)

        # Tổng hợp gửi cho imp_あり
        if not df_ari.empty and ch_ari:
            list_str = format_clean_list(df_ari[cols_to_keep])
            append_data(imp_ari_data, ch_ari, sk_ari, gt_ari, project, list_str)

        # Tổng hợp gửi cho imp_なし
        if nashi_list and ch_nashi:
            nashi_str = "\n".join([f"{camp}    imp_なし" for camp in nashi_list])
            append_data(imp_nashi_data, ch_nashi, sk_nashi, gt_nashi, project, nashi_str)

        status_updates[r] = "DONE"

    logger.info(f"Đã duyệt xong {processed_count} công việc chạy cho ngày hôm nay.")
    wb.close() # Đóng kết nối openpyxl lại

    # Tiến hành update & Lưu file bằng win32com để không làm mất Form Controls (nút bấm)
    if status_updates and not args.dry_run:
        try:
            import win32com.client
            import pythoncom
            
            pythoncom.CoInitialize()
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            
            cmd_file_abs = str(cmd_path.resolve())
            wb_com = excel.Workbooks.Open(cmd_file_abs)
            
            if wb_com.ReadOnly:
                logger.error("KHÔNG THỂ LƯU FILE TRẠNG THÁI: File '%s' đang có người mở (chỉ đọc)!", CMD_FILE)
                wb_com.Close(SaveChanges=False)
            else:
                ws_com = wb_com.Sheets(SHEET_NAME)
                status_col_idx = header_map["Imp報告_Status"]
                for row_idx, status_msg in status_updates.items():
                    ws_com.Cells(row_idx, status_col_idx).Value = status_msg
                    
                wb_com.Save()
                logger.info("Đã đánh dấu báo cáo vào cột Imp報告_Status thành công.")
                wb_com.Close(SaveChanges=False)
                
            excel.Quit()
            pythoncom.CoUninitialize()
            
        except ImportError:
            logger.error("Thư viện pywin32 chưa được cài đặt, vui lòng chạy: pip install pywin32")
        except Exception as e:
            logger.error("Lỗi khi lưu file Excel qua COM: %s", e)
    elif status_updates and args.dry_run:
        logger.info("[DRY-RUN] Bỏ qua ghi %d cập nhật trạng thái vào Excel.", len(status_updates))

    # Nhóm và gởi list lỗi (nếu có)
    logger.info("Tiến hành gửi thống kê Slack...")
    
    # 1. Gửi Cảnh báo lỗi
    for ch, msgs in errors_no_project.items():
        text = f"🚨 *[CẢNH BÁO] Có {len(msgs)} Project CHƯA TẠO THƯ MỤC REPORT:*\n\n" + "\n".join(msgs)
        send_slack_message(ch, text, dry_run=args.dry_run)
        
    for ch, msgs in errors_no_today.items():
        text = f"⚠️ *[CẢNH BÁO] Có {len(msgs)} Project CHƯA CHẠY BÁO CÁO HÔM NAY:*\n\n" + "\n".join(msgs)
        send_slack_message(ch, text, dry_run=args.dry_run)

    # 2. Gửi Cập nhật imp_あり
    for ch, blocks in imp_ari_data.items():
        text = "*✅ [TỔNG HỢP] Dữ liệu có Imp_Flag: `imp_あり`:*\n\n" + "\n\n---\n\n".join(blocks)
        send_slack_message(ch, text, dry_run=args.dry_run)

    # 3. Gửi Cập nhật imp_なし
    for ch, blocks in imp_nashi_data.items():
        text = "*✅ [TỔNG HỢP] Dữ liệu có Imp_Flag: `imp_なし`:*\n\n" + "\n\n---\n\n".join(blocks)
        send_slack_message(ch, text, dry_run=args.dry_run)

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        logger.error("Đã xảy ra lỗi nghiêm trọng (Crash) trong lúc chạy:")
        logger.error(traceback.format_exc())
    finally:
        print("\n" + "="*60)
        if sys.platform == "win32":
            input("\nNhấn Enter để thoát...")

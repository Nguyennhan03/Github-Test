"""
setup_report_folders.py
=======================
Đọc Report_Navigator_Cmd.xlsm (sheet: Check_Cmd, header row 11)

Logic thực thi:
1. Đọc cột Folder_Create_status và アカウントID.
2. Kiểm tra trạng thái: nếu chưa phải "DONE":
   - Nếu folder Project đã tồn tại: Bỏ qua tạo mới/cấu hình, đánh dấu "DONE".
   - Nếu chưa tồn tại: 
     + Copy folder RAW元 -> tên project
     + Hiện các sheet media, ẩn các sheet khác.
     + Ở các sheet media, tìm cột 'account_id'. Nếu có 1 Acc thì điền đè ngay dòng 2. Nếu có >=2, đè dòng 2, rồi copy format/data xuống dòng 3, 4... để điền các Account ID tiếp theo.
     + Đánh dấu "DONE".
3. Ghi lại trạng thái vào file Command (bỏ qua nếu file đang bị mở).
"""

import argparse
import logging
import os
import re
import shutil
import sys
from copy import copy
from pathlib import Path

import openpyxl
import pandas as pd

# ─────────────────────────────────────────────────────────────────────────────
# Logging
# ─────────────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────────────────
# Hằng số
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_CMD_FILE   = "Report_Navigator_Cmd.xlsm"
DEFAULT_SHEET_NAME = "Check_Cmd"
HEADER_ROW         = 11           # 1-indexed – dòng header trong file CMD

TEMPLATE_FOLDER    = "RAW元"      # folder template bên trong Report/
REPORT_SUBFOLDER   = "Report"     # thư mục Report cùng cấp với script

# 3 sheet luôn hiển thị (mặc định)
DEFAULT_VISIBLE_SHEETS = {"Mapping", "Category", "Validation"}

# Tên các cột cần đọc
COL_STATUS     = "Folder_Create_status"
COL_PROJECT    = "project"
COL_MEDIA      = "media"
COL_ACCOUNT_ID = "アカウントID"


# ─────────────────────────────────────────────────────────────────────────────
# Read CMD file
# ─────────────────────────────────────────────────────────────────────────────
def read_cmd_excel(cmd_file_path: str, sheet_name: str) -> pd.DataFrame:
    logger.info(f"Đọc lệnh từ: {cmd_file_path}  |  sheet: {sheet_name}")
    df = pd.read_excel(
        cmd_file_path,
        sheet_name=sheet_name,
        header=HEADER_ROW - 1,   # pandas 0-indexed
        engine="openpyxl",
        dtype=str,
    )
    df = df.dropna(how="all").reset_index(drop=True)
    return df


# ─────────────────────────────────────────────────────────────────────────────
# Step 1 - Folder logic
# ─────────────────────────────────────────────────────────────────────────────
def copy_template_folder(report_dir: Path, project_name: str, dry_run: bool) -> Path:
    src = report_dir / TEMPLATE_FOLDER
    dst = report_dir / project_name

    if not src.exists():
        logger.warning(f"  ⚠️  Không tìm thấy folder template: {src}")
        return dst

    logger.info(f"  📁  Đang tạo mới... Copy '{TEMPLATE_FOLDER}' → '{project_name}'")

    if not dry_run:
        shutil.copytree(src, dst)
        # Rename files chứa chữ RAW元 hoặc là file setting
        for item in list(dst.rglob("*")):
            if item.is_file():
                new_name = None
                if TEMPLATE_FOLDER in item.name:
                    new_name = item.name.replace(TEMPLATE_FOLDER, project_name)
                elif item.suffix in [".xlsm", ".xlsx"] and "setting" in item.name.lower():
                    # Đổi tên file setting thành tên project
                    new_name = f"{project_name}{item.suffix}"
                
                if new_name:
                    new_path = item.parent / new_name
                    logger.info(f"      ✏️  Rename: '{item.name}' → '{new_name}'")
                    item.rename(new_path)
    else:
        logger.info(f"  [DRY-RUN] Sẽ copy & rename template sang {project_name}")

    return dst


# ─────────────────────────────────────────────────────────────────────────────
# Step 2 - Sheet Visibility & Account ID Config
# ─────────────────────────────────────────────────────────────────────────────
def find_excel_file(project_folder: Path, project_name: str) -> Path | None:
    candidates = list(project_folder.rglob("*.xlsm")) + list(project_folder.rglob("*.xlsx"))
    if not candidates:
        return None
    for f in candidates:
        if project_name.lower() in f.name.lower():
            return f
    return candidates[0]

def copy_cell_style(source_cell, target_cell):
    """Copy value and style from source to target openpyxl cell."""
    target_cell.value = source_cell.value
    target_cell.data_type = source_cell.data_type
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = copy(source_cell.number_format)
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)

def configure_sheet_and_account(
    excel_path: Path,
    project_name: str,
    media_list: list[str],
    account_list: list[str],
    dry_run: bool,
):
    if not excel_path.exists():
        logger.warning(f"  ⚠️  Không tìm thấy file Excel config: {excel_path.name}")
        return

    logger.info(f"  📊  Cấu hình sheet: {excel_path.name}")
    logger.info(f"       Media cần hiện: {media_list}")

    visible_names_lower = {s.lower() for s in DEFAULT_VISIBLE_SHEETS}
    media_lower = {m.lower() for m in media_list if m}
    visible_names_lower |= media_lower

    if dry_run:
        wb = openpyxl.load_workbook(excel_path, read_only=True)
        for ws_name in wb.sheetnames:
            action = "HIỆN" if ws_name.lower() in visible_names_lower else "ẨN"
            logger.info(f"  [DRY-RUN]   Sheet '{ws_name}' → {action}")
            if ws_name.lower() in media_lower:
                logger.info(f"  [DRY-RUN]      + Sẽ điền Project='{project_name}' và {len(account_list)} account_ids: {account_list}")
        wb.close()
        return

    wb = openpyxl.load_workbook(excel_path, keep_vba=True)
    visible_count = hidden_count = 0

    for ws in wb.worksheets:
        title_lower = ws.title.lower()
        if title_lower in visible_names_lower:
            ws.sheet_state = "visible"
            logger.info(f"      ✅  HIỆN: '{ws.title}'")
            visible_count += 1
            
            # --- Điền Account ID và Project vào sheet media ---
            if title_lower in media_lower and account_list:
                # Tìm cột chứa account_id và Project (quét 12 dòng đầu)
                target_col = None
                project_col = None
                header_row_idx = 1
                for r in range(1, 13):
                    for c in range(1, ws.max_column + 1):
                        cell_val = str(ws.cell(row=r, column=c).value).strip().lower()
                        if "account_id" in cell_val:
                            target_col = c
                            header_row_idx = r
                        if cell_val == "project":
                            project_col = c
                    if target_col: break
                
                if target_col:
                    # Tìm dòng có dữ liệu cuối cùng dưới header
                    data_start_row = header_row_idx + 1
                    for r in range(header_row_idx + 1, ws.max_row + 1):
                        has_value = False
                        for c in range(1, ws.max_column + 1):
                            val = ws.cell(row=r, column=c).value
                            if val is not None and str(val).strip() != "":
                                has_value = True
                                break
                        if has_value:
                            data_start_row = r
                            
                    logger.info(f"          -> Tìm thấy header tại dòng {header_row_idx}. Dòng dữ liệu cuối cùng là {data_start_row}. Bắt đầu điền đè từ dòng {data_start_row}.")
                    
                    for i, acc in enumerate(account_list):
                        current_row = data_start_row + i
                        
                        if i > 0:
                            # Khác dòng đầu tiên: copy style và data từ dòng data_start_row xuống
                            for c in range(1, ws.max_column + 1):
                                copy_cell_style(ws.cell(row=data_start_row, column=c), ws.cell(row=current_row, column=c))
                        
                        # Điền dữ liệu Account ID và Project
                        ws.cell(row=current_row, column=target_col).value = acc
                        if project_col:
                            ws.cell(row=current_row, column=project_col).value = project_name
                else:
                    logger.warning(f"          -> ⚠️ Không tìm thấy cột 'account_id' trong sheet '{ws.title}'")

        else:
            ws.sheet_state = "hidden"
            logger.info(f"      🙈  ẨN:   '{ws.title}'")
            hidden_count += 1

    if visible_count == 0:
        wb.worksheets[0].sheet_state = "visible"
        wb.active = 0
    else:
        # Tìm index của sheet visible đầu tiên để set làm active sheet
        for idx, ws in enumerate(wb.worksheets):
            if ws.sheet_state == "visible":
                wb.active = idx
                break
    
    wb.save(excel_path)
    wb.close()
    logger.info(f"      💾  Đã lưu config ({visible_count} hiện, {hidden_count} ẩn)")


# ─────────────────────────────────────────────────────────────────────────────
# Write Status back to CMD Excel Safe mechanism
# ─────────────────────────────────────────────────────────────────────────────
def update_cmd_status_safely(cmd_file: Path, sheet_name: str, updates: dict):
    if not updates: 
        return
        
    try:
        import win32com.client
        import pythoncom
        
        # Khởi tạo COM
        pythoncom.CoInitialize()
        
        # Dùng DispatchEx để tạo 1 instance Excel mới độc lập, không ảnh hưởng đến Excel người dùng đang mở
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        
        cmd_file_abs = str(cmd_file.resolve())
        
        try:
            wb = excel.Workbooks.Open(cmd_file_abs)
            
            # Kiểm tra nếu file đang bị mở bởi người dùng khác (chế độ ReadOnly)
            if wb.ReadOnly:
                logger.error(f"\n  ❌❌❌ KHÔNG THỂ GHI TRẠNG THÁI VÀO EXCEL: File '{cmd_file.name}' đang được mở!")
                logger.error(f"  -> Script lần sau chạy sẽ tự động skip những folder đã tạo!")
                wb.Close(SaveChanges=False)
                return
            
            ws = wb.Sheets(sheet_name)
            
            # Tìm cột status
            status_col_idx = None
            for col in range(1, 101):
                cell_val = ws.Cells(HEADER_ROW, col).Value
                if cell_val and str(cell_val).strip() == COL_STATUS:
                    status_col_idx = col
                    break
                    
            if not status_col_idx:
                logger.error(f"  ❌  Không tìm thấy cột '{COL_STATUS}' để ghi. Vui lòng kiểm tra lại Header!")
            else:
                for row_idx, status_msg in updates.items():
                    ws.Cells(row_idx, status_col_idx).Value = status_msg
                    
            wb.Save()
            logger.info("  💾  Đã cập nhật trạng thái DONE vào file Excel lệnh thành công!")
            wb.Close(SaveChanges=False)
            
        except Exception as inner_e:
            logger.error(f"\n  ❌ Lỗi xử lý bên trong file Excel: {inner_e}")
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
                
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()
            
    except ImportError:
        logger.error(f"\n  ❌ Thư viện 'pywin32' chưa được cài đặt. Hãy chạy lệnh: pip install pywin32")
    except Exception as e:
        logger.error(f"\n  ❌ Lỗi khi ghi file Excel qua COM (win32com): {e}")


# ─────────────────────────────────────────────────────────────────────────────
# Main Process Loop
# ─────────────────────────────────────────────────────────────────────────────
def process_rows(df: pd.DataFrame, report_dir: Path, cmd_file: Path, sheet_name: str, dry_run: bool):
    processed = skipped = already_exists = 0
    status_updates = {}   # Lưu lại trạng thái để ghi luôn 1 lần {row: "DONE"}

    for idx, row in df.iterrows():
        excel_row = idx + HEADER_ROW + 1

        project_name = str(row.get(COL_PROJECT, "")).strip()
        if not project_name or project_name.lower() == "nan":
            logger.debug(f"Row {excel_row}: Không có tên project → bỏ qua")
            skipped += 1
            continue

        st_status = str(row.get(COL_STATUS, "")).strip()
        project_folder = report_dir / project_name
        
        # Tìm file setting nếu folder đã tồn tại
        setting_file = find_excel_file(project_folder, project_name) if project_folder.exists() else None

        # Logic kiểm tra skip: Folder và file setting đều tồn tại
        if project_folder.exists() and setting_file and setting_file.exists() and not dry_run:
            if st_status.upper() == "DONE":
                logger.info(f"Row {excel_row}: status=DONE và file setting đã tồn tại → bỏ qua")
                skipped += 1
            else:
                logger.info(f"  ℹ️  Row {excel_row}: Folder '{project_name}' và file setting ĐÃ TỒN TẠI. Bỏ qua bước copy, cập nhật -> DONE.")
                status_updates[excel_row] = "DONE"
                already_exists += 1
            continue
            
        # Nếu đang dry_run và status = DONE thì cũng skip log cho gọn
        if dry_run and st_status.upper() == "DONE":
            logger.info(f"Row {excel_row}: [DRY-RUN] status=DONE → bỏ qua")
            skipped += 1
            continue

        media_raw = str(row.get(COL_MEDIA, "")).strip() if COL_MEDIA in df.columns else ""
        media_list = [m.strip() for m in media_raw.split(",") if m.strip() and m.strip().lower() != "nan"]
        
        # ── Parse Account IDs ───────────────────────────────────────────────
        raw_account_id = str(row.get(COL_ACCOUNT_ID, "")).strip() if COL_ACCOUNT_ID in df.columns else ""
        if raw_account_id.lower() == "nan": raw_account_id = ""
        # Tách IDs bằng dấu phẩy, chấm phẩy, hoặc xuống dòng
        account_list = [a.strip() for a in re.split(r'[,;\n]+', raw_account_id) if a.strip()]

        logger.info(f"\n{'─'*60}\nRow {excel_row}: [{project_name}] | media={media_list} | AccList={account_list}")

        try:
            if project_folder.exists() and not dry_run:
                # ── Logic: Folder tồn tại nhưng THIẾU file setting ─────────────────────────
                logger.info(f"  ⚠️  Folder '{project_name}' ĐÃ TỒN TẠI nhưng thiếu file setting. Tiến hành tạo file setting mới.")
                
                template_folder_path = report_dir / TEMPLATE_FOLDER
                template_setting_file = find_excel_file(template_folder_path, TEMPLATE_FOLDER)
                
                if template_setting_file and template_setting_file.exists():
                    # Copy và đổi tên
                    new_file_name = template_setting_file.name.replace(TEMPLATE_FOLDER, project_name)
                    dst_file = project_folder / new_file_name
                    shutil.copy2(template_setting_file, dst_file)
                    logger.info(f"      📁  Đã copy '{template_setting_file.name}' → '{new_file_name}'")
                    
                    # Cấu hình sheet và account
                    configure_sheet_and_account(dst_file, project_name, media_list, account_list, dry_run)
                    status_updates[excel_row] = "DONE"
                else:
                    logger.warning(f"  ❌  LỖI: Không tìm thấy file template setting trong '{TEMPLATE_FOLDER}'")
                    status_updates[excel_row] = "Lỗi: Thiếu file template setting"
            else:
                # ── Logic: Nếu chưa tồn tại folder -> Copy toàn bộ RAW元 ─────────────────────────
                new_prj_folder = copy_template_folder(report_dir, project_name, dry_run)
                
                search_folder = new_prj_folder if not dry_run else (report_dir / TEMPLATE_FOLDER)
                search_name   = project_name if not dry_run else TEMPLATE_FOLDER
                
                excel_file = find_excel_file(search_folder, search_name)
                if excel_file:
                    configure_sheet_and_account(excel_file, project_name, media_list, account_list, dry_run)
                    status_updates[excel_row] = "DONE"
                else:
                    logger.warning(f"  ⚠️  LỖI: Không tìm thấy file Config Excel trong: {search_folder}")
                    status_updates[excel_row] = "Lỗi: File Config Excel bị thiếu"
        except Exception as e:
            logger.error(f"  ❌  Lỗi khi tạo thư mục/cấu hình: {e}")
            status_updates[excel_row] = f"Lỗi: {e}"

        processed += 1

    logger.info(f"\n{'='*70}")
    logger.info(f"✅  Hoàn tất: Xử lý OK={processed}, Có sẵn (skip)={already_exists}, Done từ trước={skipped}")
    
    # ── Logic 3: Ghi Update lên Excel Cmd ──────────────────────────────────
    if status_updates and not dry_run:
        logger.info(f"Tiến hành cập nhật trạng thái ({len(status_updates)} dòng) vào file Excel...")
        update_cmd_status_safely(cmd_file, sheet_name, status_updates)


# ─────────────────────────────────────────────────────────────────────────────
# Entry point
# ─────────────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(
        description="Tạo folder Report, điền Account ID và ghi trạng thái cập nhật."
    )
    parser.add_argument("--cmd-file", default=DEFAULT_CMD_FILE)
    parser.add_argument("--sheet", default=DEFAULT_SHEET_NAME)
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()

    script_dir = Path(os.path.abspath(os.path.dirname(sys.argv[0])))
    cmd_file   = Path(args.cmd_file) if os.path.isabs(args.cmd_file) else script_dir / args.cmd_file
    report_dir = script_dir / REPORT_SUBFOLDER

    if not cmd_file.exists():
        logger.error(f"Không tìm thấy file lệnh: {cmd_file}")
        sys.exit(1)

    template_dir = report_dir / TEMPLATE_FOLDER
    dry_run_mode = args.dry_run
    if not dry_run_mode:
        if not template_dir.exists():
            logger.error(f"Không tìm thấy template '{TEMPLATE_FOLDER}': {template_dir}")
            sys.exit(1)

    if dry_run_mode:
        logger.info("⚠️  DRY-RUN MODE — sẽ không thực hiện thay đổi thực sự\n")

    # Read and check Columns
    df = read_cmd_excel(str(cmd_file), args.sheet)
    missing = [c for c in [COL_STATUS, COL_PROJECT] if c not in df.columns]
    if missing:
        logger.error(f"File bị THIẾU CỘT: {missing}\nCác cột hiện có: {list(df.columns)}")
        sys.exit(1)

    process_rows(df, report_dir, cmd_file, args.sheet, dry_run_mode)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        import traceback
        logger.error("Đã xảy ra lỗi nghiêm trọng (Crash) trong lúc chạy:")
        logger.error(traceback.format_exc())
    finally:
        print("\n" + "="*60)
        os.system("pause")

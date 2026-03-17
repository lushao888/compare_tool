import os
import re
import sys
import json
import csv
import warnings
from datetime import datetime
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# 忽略 openpyxl 在打开“无默认样式”工作簿时的提示（模板可无 default style）
warnings.filterwarnings("ignore", message="Workbook contains no default style", module="openpyxl.styles.stylesheet")


def output_path_with_timestamp(path):
    """在输出文件名中插入时间戳，如 checkResult.xlsx -> checkResult_2025-03-16_143022.xlsx"""
    if not path:
        return path
    folder = os.path.dirname(path)
    base = os.path.basename(path)
    name, ext = os.path.splitext(base)
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    new_base = f"{name}_{ts}{ext}"
    return os.path.join(folder, new_base)


def natural_key(s):
    # 将字符串分割为数字和非数字部分
    parts = re.split(r"(\d+)", s)
    # 转换数字部分为整数，文本部分转小写
    return [int(t) if t.isdigit() else t.lower() for t in parts]


import hashlib
import difflib
from PIL import Image, ImageChops
import pytesseract

# Tesseract 路径将在 main 中配置
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

# 差异描述最大长度，避免 Remark 单元格过长
MAX_DIFF_SNIPPET = 40
MAX_DIFF_COUNT = 0  # 最多展示几处差异片段，0 表示不限制
# 短文本阈值：对于较短的区域文本，直接整体比较，避免被拆成多个差异片段
SHORT_FIELD_THRESHOLD = 30

# 调试：将图片 OCR 解析到的完整内容按行打印到控制台/日志；由 config.json 覆盖
PRINT_FULL_OCR_IMAGE = False
OCR_DEBUG_LOG_PATH = None  # 非空时同时写入该日志文件（追加）

# 区域层：将图片划分为网格，对每块单独 OCR 再比较（便于定位 Order No.、日期等字段）
GRID_ROWS = 3
GRID_COLS = 3
# 区域名顺序：先按行再按列，如 左上部、中上部、右上部、左中部、中部、右中部、左下部、中下部、右下部
GRID_REGION_NAMES = ("左上部", "中上部", "右上部", "左中部", "中部", "右中部", "左下部", "中下部", "右下部")


def _grid_region_name(row_index, col_index):
    """根据网格行列索引返回区域名（用于区域层描述）"""
    if 0 <= row_index < GRID_ROWS and 0 <= col_index < GRID_COLS:
        idx = row_index * GRID_COLS + col_index
        if idx < len(GRID_REGION_NAMES):
            return GRID_REGION_NAMES[idx]
    return "某区域"


def _ocr_regions(img, rows, cols):
    """
    将图片按 rows×cols 网格裁剪，对每块做 OCR，返回 [(区域名, 文本), ...]。
    顺序与 GRID_REGION_NAMES 一致。
    """
    w, h = img.size
    if w <= 0 or h <= 0:
        return []
    result = []
    for ri in range(rows):
        for ci in range(cols):
            x0 = int(ci * w / cols)
            y0 = int(ri * h / rows)
            x1 = int((ci + 1) * w / cols)
            y1 = int((ri + 1) * h / rows)
            crop = img.crop((x0, y0, x1, y1))
            try:
                text = pytesseract.image_to_string(crop).strip()
            except Exception:
                text = ""
            name = _grid_region_name(ri, ci)
            result.append((name, text))
    return result


def _get_region_name(left, top, width, height, img_width, img_height):
    """根据边界框占图片的位置返回区域描述（左上角/右上角/中部等）"""
    if not img_width or not img_height:
        return "某区域"
    cx = left + width / 2
    cy = top + height / 2
    third_w, third_h = img_width / 3, img_height / 3
    if cx < third_w:
        h_pos = "左"
    elif cx < 2 * third_w:
        h_pos = "中"
    else:
        h_pos = "右"
    if cy < third_h:
        v_pos = "上"
    elif cy < 2 * third_h:
        v_pos = "中"
    else:
        v_pos = "下"
    if h_pos == "中" and v_pos == "中":
        return "中部"
    return f"{v_pos}{h_pos}部"


def _format_text_diff_only(t1, t2):
    """只展示差异片段，避免整段 OCR 写入 Remark。返回简短描述。

    方案 C：若文本较短（例如一个字段），整体作为一个单元比较，避免拆成多个差异。
    """
    t1, t2 = " ".join(t1.split()), " ".join(t2.split())
    if t1 == t2:
        return None

    # 对于较短的字段，直接整体比较，避免 SequenceMatcher 拆成多个差异块
    if max(len(t1), len(t2)) <= SHORT_FIELD_THRESHOLD:
        exp = t2 or "(空)"
        act = t1 or "(空)"
        # 截断展示
        if len(exp) > MAX_DIFF_SNIPPET:
            exp = exp[: MAX_DIFF_SNIPPET - 2] + "…"
        if len(act) > MAX_DIFF_SNIPPET:
            act = act[: MAX_DIFF_SNIPPET - 2] + "…"
        return f"内容不同: 期望 '{exp}' 实际 '{act}'"

    # 文本较长时，仍按差异片段拆分，但“每个区域只保留第一处差异”
    matcher = difflib.SequenceMatcher(None, t1, t2)
    parts = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag != "equal" and (i2 - i1 or j2 - j1):
            s1 = t1[i1:i2].strip() or "(空)"
            s2 = t2[j1:j2].strip() or "(空)"
            # 过长则截断
            if len(s1) > MAX_DIFF_SNIPPET:
                s1 = s1[: MAX_DIFF_SNIPPET - 2] + "…"
            if len(s2) > MAX_DIFF_SNIPPET:
                s2 = s2[: MAX_DIFF_SNIPPET - 2] + "…"
            parts.append((s2, s1))  # 期望, 实际
            # 方案 A：对单个区域只输出第一条差异，后面的忽略
            break
    if not parts:
        return f"内容不同: 期望 \"{t2[:MAX_DIFF_SNIPPET]}…\" 实际 \"{t1[:MAX_DIFF_SNIPPET]}…\""
    lines = []
    for i, (exp, act) in enumerate(parts):
        if len(parts) > 1:
            lines.append(f"差异{i+1}: 期望 '{exp}' 实际 '{act}'")
        else:
            lines.append(f"期望 '{exp}' 实际 '{act}'")
    return "内容不同: " + "；".join(lines)


def _diff_lines_aligned(lines1, lines2, max_line_diffs=15, snippet_len=80):
    """
    用 SequenceMatcher 对两段行序列做对齐，只返回「有对应关系的差异行」。
    lines1=实际，lines2=期望。返回 [(期望行号, 实际行号, 期望片段, 实际片段), ...]
    避免按行号硬对齐时错位（如两边行数/空行不同导致行9对错行）。
    """
    def trunc(s):
        s = s or ""
        return s[:snippet_len] + ("…" if len(s) > snippet_len else "")

    matcher = difflib.SequenceMatcher(None, lines1, lines2)
    diffs = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "replace":
            n = min(i2 - i1, j2 - j1)
            for k in range(n):
                diffs.append((j1 + k + 1, i1 + k + 1, trunc(lines2[j1 + k]), trunc(lines1[i1 + k])))
                if len(diffs) >= max_line_diffs:
                    return diffs
            for k in range(n, i2 - i1):
                diffs.append((j1 + 1, i1 + k + 1, "(无对应行)", trunc(lines1[i1 + k])))
                if len(diffs) >= max_line_diffs:
                    return diffs
            for k in range(n, j2 - j1):
                diffs.append((j1 + k + 1, i1 + 1, trunc(lines2[j1 + k]), "(无对应行)"))
                if len(diffs) >= max_line_diffs:
                    return diffs
        elif tag == "delete":
            # 实际多出行（期望无对应）
            for k in range(i2 - i1):
                diffs.append((j1 + 1, i1 + k + 1, "(无对应行)", trunc(lines1[i1 + k])))
                if len(diffs) >= max_line_diffs:
                    return diffs
        elif tag == "insert":
            # 期望多出行（实际无对应）
            for k in range(j2 - j1):
                diffs.append((j1 + k + 1, i1 + 1, trunc(lines2[j1 + k]), "(无对应行)"))
                if len(diffs) >= max_line_diffs:
                    return diffs
    return diffs


def calculate_file_hash(file_path):
    """计算文件的MD5哈希值"""
    hash_md5 = hashlib.md5()
    try:
        with open(file_path, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    except Exception as e:
        print(f"无法读取文件 {file_path}: {e}")
        return None

def compare_images(file1, file2):
    """比较两张图片：先看像素是否不同，如不同则整图 OCR 按行对比。"""
    try:
        img1 = Image.open(file1).convert('RGB')
        img2 = Image.open(file2).convert('RGB')

        # 尺寸必须相同
        if img1.size != img2.size:
            return False, "图片尺寸不同"

        # 像素差异：整图 OCR 后按「行对齐」找差异，避免仅按行号逐行对比导致错位
        diff = ImageChops.difference(img1, img2)
        if diff.getbbox():
            try:
                text1 = pytesseract.image_to_string(img1) or ""
                text2 = pytesseract.image_to_string(img2) or ""
                lines1 = [l.strip() for l in text1.splitlines()]
                lines2 = [l.strip() for l in text2.splitlines()]
                if PRINT_FULL_OCR_IMAGE:
                    block = []
                    block.append("\n" + "=" * 60)
                    block.append(f"【实际】图片 OCR 全文(按行): {os.path.basename(file1)}")
                    block.append("=" * 60)
                    for idx, line in enumerate(lines1, 1):
                        block.append(f"  行{idx}: {line}")
                    block.append("\n" + "=" * 60)
                    block.append(f"【期望】图片 OCR 全文(按行): {os.path.basename(file2)}")
                    block.append("=" * 60)
                    for idx, line in enumerate(lines2, 1):
                        block.append(f"  行{idx}: {line}")
                    block.append("=" * 60 + "\n")
                    text = "\n".join(block)
                    print(text)
                    if OCR_DEBUG_LOG_PATH:
                        try:
                            with open(OCR_DEBUG_LOG_PATH, "a", encoding="utf-8") as logf:
                                logf.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " 对比: " + os.path.basename(file1) + " vs " + os.path.basename(file2) + "\n")
                                logf.write(text)
                                logf.write("\n")
                        except Exception as e:
                            print(f"写入 OCR 日志失败: {e}")
                diffs = _diff_lines_aligned(lines1, lines2, max_line_diffs=15, snippet_len=80)
                if not diffs:
                    return False, "图片像素不同但识别文本相同"
                parts = []
                for line_num_exp, line_num_act, expected, actual in diffs:
                    parts.append(f"行{line_num_exp} 期望: {expected}")
                    parts.append(f"行{line_num_act} 实际: {actual}")
                if len(diffs) >= 15:
                    parts.append("… 仅展示前 15 处行差异")
                return False, "\n".join(parts)
            except Exception as e:
                print(f"图片 OCR 失败: {e}")
                return False, "图片像素不同（无法识别文本）"

        return True, "相同"
    except Exception:
        # 如果不是图片或打开失败，回退到二进制哈希对比
        return compare_files_binary(file1, file2)

def _excel_cell_value_str(v):
    """将单元格值转为可比较的字符串（None/空视为 ''，数字统一格式）"""
    if v is None:
        return ""
    if isinstance(v, float):
        if v == int(v):
            return str(int(v))
        return str(v)
    return str(v).strip()


def _excel_cell_equal(v1, v2):
    """判断两个单元格值是否视为相等"""
    return _excel_cell_value_str(v1) == _excel_cell_value_str(v2)


def compare_excel_files(file1, file2):
    """
    比较两个 Excel 文件内容：逐工作表、逐单元格对比，并检查内嵌图片数量。
    返回 (是否相同, 差异说明)，差异说明中会列出具体单元格及期望/实际值。
    """
    if not os.path.exists(file1) or not os.path.exists(file2):
        return False, "文件不存在"
    try:
        wb1 = load_workbook(file1, data_only=True)
        wb2 = load_workbook(file2, data_only=True)
    except Exception as e:
        return False, f"Excel 无法打开: {e}"
    try:
        cell_diffs = []  # (sheet_name, cell_ref, value_actual, value_expected)
        other_diffs = []  # 工作表缺失、内嵌图片数量等
        sheets1 = {s.title: s for s in wb1.worksheets}
        sheets2 = {s.title: s for s in wb2.worksheets}
        all_sheets = sorted(set(sheets1) | set(sheets2))

        for sheet_name in all_sheets:
            ws1 = sheets1.get(sheet_name)
            ws2 = sheets2.get(sheet_name)
            if ws1 is None:
                other_diffs.append(f"工作表 '{sheet_name}' 仅存在于期望文件中")
                continue
            if ws2 is None:
                other_diffs.append(f"工作表 '{sheet_name}' 仅存在于实际文件中")
                continue
            max_row = max(ws1.max_row or 0, ws2.max_row or 0)
            max_col = max(ws1.max_column or 0, ws2.max_column or 0)
            for r in range(1, max_row + 1):
                for c in range(1, max_col + 1):
                    v1 = ws1.cell(row=r, column=c).value
                    v2 = ws2.cell(row=r, column=c).value
                    if not _excel_cell_equal(v1, v2):
                        ref = f"{get_column_letter(c)}{r}"
                        s1 = _excel_cell_value_str(v1) or "(空)"
                        s2 = _excel_cell_value_str(v2) or "(空)"
                        if len(s1) > MAX_DIFF_SNIPPET:
                            s1 = s1[: MAX_DIFF_SNIPPET - 2] + "…"
                        if len(s2) > MAX_DIFF_SNIPPET:
                            s2 = s2[: MAX_DIFF_SNIPPET - 2] + "…"
                        cell_diffs.append((sheet_name, ref, s1, s2))

        # 内嵌图片数量比较（.xlsx 为 zip，xl/media 下为图片）
        try:
            import zipfile
            def count_media(path):
                try:
                    with zipfile.ZipFile(path, "r") as z:
                        return len([n for n in z.namelist() if n.startswith("xl/media/")])
                except Exception:
                    return None
            n1, n2 = count_media(file1), count_media(file2)
            if n1 is not None and n2 is not None and n1 != n2:
                other_diffs.append(f"内嵌图片数量不同: 期望 {n2} 张 实际 {n1} 张")
        except Exception:
            pass

        if not cell_diffs and not other_diffs:
            return True, "相同"

        # 表格形式输出：Sheet | Cell | Value 1(实际) | Value 2(期望) | Change Description
        sep = " | "
        header = sep.join(["Sheet", "Cell", "Value 1(实际)", "Value 2(期望)", "Change Description"])
        lines = [header]
        max_cell_diffs = 15
        for sheet_name, ref, v_actual, v_expected in cell_diffs[:max_cell_diffs]:
            lines.append(sep.join([sheet_name, ref, v_actual, v_expected, "Entered Value Changed."]))
        if len(cell_diffs) > max_cell_diffs:
            lines.append(f"… 共 {len(cell_diffs)} 处单元格差异")
        for s in other_diffs:
            lines.append(s)
        return False, "\n".join(lines)
    finally:
        pass


def _pdf_get_lines(path):
    """从 PDF 按行提取文本，返回行列表。依赖 PyMuPDF (fitz)。"""
    try:
        import fitz
    except ImportError:
        return None
    try:
        doc = fitz.open(path)
        lines = []
        for i in range(len(doc)):
            page = doc.load_page(i)
            text = page.get_text("text") or ""
            lines.extend(text.splitlines())
        doc.close()
        return lines
    except Exception:
        return None


def compare_pdf_files(file1, file2):
    """
    比较两个 PDF 文件：按行提取文本并逐行对比，结果按「行N 期望 / 行N 实际」展示，便于直观查看差异。
    """
    if not os.path.exists(file1) or not os.path.exists(file2):
        return False, "文件不存在"
    lines1 = _pdf_get_lines(file1)
    lines2 = _pdf_get_lines(file2)
    if lines1 is None or lines2 is None:
        try:
            import fitz
        except ImportError:
            return False, "PDF 比较需要安装 pymupdf: pip install pymupdf"
        return False, "PDF 无法解析或读取失败"
    # 按行对齐比较，避免仅按行号逐行对比导致错位
    lines1 = [l.strip() for l in lines1]
    lines2 = [l.strip() for l in lines2]
    diffs = _diff_lines_aligned(lines1, lines2, max_line_diffs=15, snippet_len=80)
    if not diffs:
        return True, "相同"
    parts = []
    for line_num_exp, line_num_act, expected, actual in diffs:
        parts.append(f"行{line_num_exp} 期望: {expected}")
        parts.append(f"行{line_num_act} 实际: {actual}")
    if len(diffs) >= 15:
        parts.append("… 仅展示前 15 处行差异")
    return False, "\n".join(parts)


def _csv_cell(rows, r, c):
    """安全取 CSV 行 r 列 c（0-based），缺行/缺列返回空字符串。"""
    if r >= len(rows):
        return ""
    row = rows[r]
    if c >= len(row):
        return ""
    return (row[c] or "").strip()


def compare_csv_files(file1, file2):
    """
    比较两个 CSV 文件：逐行逐列对比，输出格式与 Excel 一致（Row | Col | Value 1(实际) | Value 2(期望) | Change Description）。
    """
    if not os.path.exists(file1) or not os.path.exists(file2):
        return False, "文件不存在"
    try:
        # utf-8-sig 自动去除 BOM，避免首单元格被误判为差异
        with open(file1, "r", encoding="utf-8-sig", newline="") as f1:
            rows1 = list(csv.reader(f1))
        with open(file2, "r", encoding="utf-8-sig", newline="") as f2:
            rows2 = list(csv.reader(f2))
    except Exception as e:
        return False, f"CSV 无法打开: {e}"
    max_row = max(len(rows1), len(rows2))
    max_col = 0
    for r in range(max_row):
        max_col = max(max_col, len(rows1[r]) if r < len(rows1) else 0, len(rows2[r]) if r < len(rows2) else 0)
    cell_diffs = []
    for r in range(max_row):
        for c in range(max_col):
            v1 = _csv_cell(rows1, r, c)
            v2 = _csv_cell(rows2, r, c)
            if v1 != v2:
                s1 = v1 or "(空)"
                s2 = v2 or "(空)"
                if len(s1) > MAX_DIFF_SNIPPET:
                    s1 = s1[: MAX_DIFF_SNIPPET - 2] + "…"
                if len(s2) > MAX_DIFF_SNIPPET:
                    s2 = s2[: MAX_DIFF_SNIPPET - 2] + "…"
                row_num = r + 1
                col_letter = get_column_letter(c + 1)
                cell_ref = f"{row_num}|{col_letter}"
                cell_diffs.append((cell_ref, s1, s2))
                if len(cell_diffs) >= 15:
                    break
        if len(cell_diffs) >= 15:
            break
    if not cell_diffs:
        return True, "相同"
    sep = " | "
    header = sep.join(["Row", "Col", "Value 1(实际)", "Value 2(期望)", "Change Description"])
    lines = [header]
    for cell_ref, v_actual, v_expected in cell_diffs:
        row_num, col_letter = cell_ref.split("|", 1)
        lines.append(sep.join([row_num, col_letter, v_actual, v_expected, "Entered Value Changed."]))
    if len(cell_diffs) >= 15:
        lines.append("… 仅展示前 15 处单元格差异")
    return False, "\n".join(lines)


def compare_files_binary(file1, file2):
    """比较两个文件的二进制哈希值"""
    hash1 = calculate_file_hash(file1)
    hash2 = calculate_file_hash(file2)
    
    if hash1 and hash2 and hash1 == hash2:
        return True, "相同"
    else:
        return False, "内容不同"


def compare_files(file1, file2):
    """智能比较文件：图片/Excel/CSV/PDF 按类型比较，其他比哈希"""
    if not os.path.exists(file1) or not os.path.exists(file2):
        return False, "文件不存在"
        
    ext = os.path.splitext(file1)[1].lower()
    image_extensions = {'.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tiff', '.webp'}
    excel_extensions = {'.xlsx', '.xlsm'}

    if ext in image_extensions:
        return compare_images(file1, file2)
    if ext in excel_extensions:
        return compare_excel_files(file1, file2)
    if ext == '.pdf':
        return compare_pdf_files(file1, file2)
    if ext == '.csv':
        return compare_csv_files(file1, file2)
    return compare_files_binary(file1, file2)

def get_compare_prefix(filename):
    """
    从文件名提取用于在 compare_dir 中匹配的前缀：组名-序号（前两段）。
    例如：case21-18-TTC Purchase Order Report(MJIA0212)_20260309033949.xlsx -> case21-18
    """
    base = os.path.splitext(filename)[0]
    parts = base.split("-")
    if len(parts) < 2:
        return None
    return f"{parts[0]}-{parts[1]}"


def find_comparison_file(compare_dir, filename):
    """
    在 compare_dir 中按「组名-序号」前缀查找对比文件，不要求文件名完全一致。
    例如 image_dir 中为 case21-18-TTC...MJIA0212_xxx.xlsx，
    compare_dir 中为 case21-18-TTC...MJIA0103_xxx.xlsx，只要前缀都是 case21-18 即可匹配。
    同前缀、同扩展名若有多个，取自然排序后的第一个。
    返回对比文件的完整路径，未找到返回 None。
    """
    prefix = get_compare_prefix(filename)
    if not prefix:
        return None
    ext = os.path.splitext(filename)[1].lower()
    if not os.path.isdir(compare_dir):
        return None
    candidates = []
    for f in os.listdir(compare_dir):
        path = os.path.join(compare_dir, f)
        if os.path.isdir(path):
            continue
        if get_compare_prefix(f) != prefix:
            continue
        if os.path.splitext(f)[1].lower() != ext:
            continue
        candidates.append(f)
    if not candidates:
        return None
    candidates.sort(key=natural_key)
    return os.path.join(compare_dir, candidates[0])


def list_groups(img_dir):
    print(f"正在扫描目录: {img_dir}")
    groups = defaultdict(list)
    # 获取所有文件名并排序
    all_files = sorted(os.listdir(img_dir), key=natural_key)
    print(f"找到 {len(all_files)} 个文件")
    
    processed_count = 0
    for name in all_files:
        # 跳过目录
        if os.path.isdir(os.path.join(img_dir, name)):
            continue
        
        # 处理所有文件类型（忽略后缀）
        base = os.path.splitext(name)[0]  # 移除文件扩展名
        parts = base.split("-")
        if len(parts) < 2:
            print(f"跳过文件 {name} - 文件名格式不符合要求")
            continue
        
        processed_count += 1
        g = parts[0]
        idx = parts[1]
        try:
            idx = int(idx)
        except Exception:
            pass
        groups[g].append((name, idx))
    
    print(f"处理了 {processed_count} 个有效文件")
    print(f"共分为 {len(groups)} 个组")
    
    ordered = []
    # 使用 natural_key 对组名进行排序
    sorted_keys = sorted(groups.keys(), key=natural_key)
    for g in sorted_keys:
        vals = groups[g]
        # 保存文件名而不仅仅是索引
        vals_sorted = sorted(vals, key=lambda x: (0, x[1]) if isinstance(x[1], int) else (1, str(x[1])))
        ordered.append((g, vals_sorted))
        print(f"组 {g}: {len(vals_sorted)} 个条目")
    
    total_items = sum(len(v) for _, v in ordered)
    print(f"总共 {total_items} 个数据条目")
    return ordered


def copy_row_style(ws, src_row, dst_row, max_col):
    for col in range(1, max_col + 1):
        s = ws.cell(row=src_row, column=col)
        d = ws.cell(row=dst_row, column=col)
        if s.font:
            d.font = s.font.__copy__()
        if s.border:
            d.border = s.border.__copy__()
        if s.fill:
            d.fill = s.fill.__copy__()
        d.number_format = s.number_format
        if s.protection:
            d.protection = s.protection.__copy__()
        if s.alignment:
            d.alignment = s.alignment.__copy__()


def extend_validation(ws, start_row, end_row):
    if ws.data_validations is None or not ws.data_validations.dataValidation:
        return
    
    # 定义需要扩展的列和起始单元格
    validations_to_extend = {
        'C': 'C2',
        'D': 'D2'
    }
    
    for col_letter, start_cell in validations_to_extend.items():
        rng = f"{col_letter}{start_row}:{col_letter}{end_row}"
        print(f"正在扩展列 {col_letter} 的数据验证到 {rng}")
        
        for dv in ws.data_validations.dataValidation:
            found = False
            for r in list(dv.ranges):
                # 检查验证范围是否包含起始单元格
                r_str = str(r)
                if r_str == start_cell or r_str == f"{start_cell}:{start_cell}" or r_str.startswith(f"{start_cell}:"):
                    found = True
                    break
            if found:
                dv.add(rng)


def write_excel(template_path, img_dir, output_path, compare_dir=None):
    print(f"正在加载模板文件: {template_path}")
    wb = load_workbook(template_path)
    ws = wb.active
    max_col = 5
    
    print("清理现有数据行...")
    if ws.max_row >= 3:
        ws.delete_rows(3, ws.max_row - 2)
    
    data = list_groups(img_dir)
    
    print("开始写入数据到Excel...")
    row = 3
    stat_total = 0
    stat_same = 0
    stat_diff = 0
    stat_cannot = 0
    for g, indices in data:
        print(f"正在处理组 {g}, 共 {len(indices)} 个条目")
        for i, (name, idx) in enumerate(indices, 0):
            r = row + i
            copy_row_style(ws, 2, r, max_col)
            ws.cell(row=r, column=2).value = idx
            ws.cell(row=r, column=3).value = "Yes"
            ws.cell(row=r, column=4).value = "ok"
            stat_total += 1

            # 比较文件内容（按「组名-序号」前缀在 compare_dir 中查找对比文件，文件名不必完全一致）
            if compare_dir:
                file1 = os.path.join(img_dir, name)
                file2 = find_comparison_file(compare_dir, name)

                if file2 and os.path.exists(file2):
                    try:
                        same, msg = compare_files(file1, file2)
                        if same:
                            stat_same += 1
                            ws.cell(row=r, column=5).value = ""
                        else:
                            stat_diff += 1
                            cell = ws.cell(row=r, column=5)
                            cell.value = msg
                            cell.alignment = cell.alignment.copy(wrap_text=True)
                    except Exception:
                        stat_cannot += 1
                        ws.cell(row=r, column=5).value = "比较过程出错"
                else:
                    stat_cannot += 1
                    ws.cell(row=r, column=5).value = "对比文件不存在"

        if indices:
            start = row
            end = row + len(indices) - 1
            ws.merge_cells(start_row=start, start_column=1, end_row=end, end_column=1)
            ws.cell(row=start, column=1).value = g
        row += len(indices)
    
    last_row = row - 1
    print(f"数据写入完成，共 {last_row - 2} 行")
    
    if last_row >= 3:
        print("扩展列C和D的数据验证...")
        extend_validation(ws, 3, last_row)
    
    print(f"创建输出目录并保存文件: {output_path}")
    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(output_path)
    print("文件保存成功!")

    # 输出比较统计
    if compare_dir:
        print("\n" + "=" * 50)
        print("比较统计：")
        print(f"  总共: {stat_total} 个")
        print(f"  相同: {stat_same} 个")
        print(f"  有差异: {stat_diff} 个")
        print(f"  无法比较: {stat_cannot} 个")
        print("=" * 50 + "\n")
    else:
        print(f"\n未配置对比目录，未进行对比；共 {stat_total} 个条目。\n")

    total_items = sum(len(v) for _, v in data)
    return total_items


def main():
    try:
        global PRINT_FULL_OCR_IMAGE, OCR_DEBUG_LOG_PATH
        cfg_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "config.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        template_path = cfg["template_path"]
        img_dir = cfg["image_dir"]
        output_path = output_path_with_timestamp(cfg["output_path"])
        compare_dir = cfg.get("compare_dir")
        PRINT_FULL_OCR_IMAGE = bool(cfg.get("print_full_ocr_image", False))
        log_path = cfg.get("print_full_ocr_image_log", "").strip()
        if log_path:
            OCR_DEBUG_LOG_PATH = os.path.join(os.path.dirname(__file__), log_path) if not os.path.isabs(log_path) else log_path
        else:
            OCR_DEBUG_LOG_PATH = None

        # 配置Tesseract路径
        tesseract_path = cfg.get("tesseract_path")
        
        # 常见默认路径列表
        default_paths = [
            r'C:\Program Files\Tesseract-OCR\tesseract.exe',
            r'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe',
            r'D:\Program Files\Tesseract-OCR\tesseract.exe'
        ]
        
        found_tesseract = False
        
        # 1. 优先使用配置文件中的路径
        if tesseract_path and os.path.exists(tesseract_path):
            pytesseract.pytesseract.tesseract_cmd = tesseract_path
            found_tesseract = True
            print(f"使用配置的Tesseract路径: {tesseract_path}")
        else:
            if tesseract_path:
                print(f"警告: 配置文件中的Tesseract路径无效: {tesseract_path}")
            
            # 2. 尝试自动查找
            for p in default_paths:
                if os.path.exists(p):
                    pytesseract.pytesseract.tesseract_cmd = p
                    found_tesseract = True
                    print(f"自动找到并使用Tesseract路径: {p}")
                    break
        
        if not found_tesseract:
            print("\n" + "="*50)
            print("警告: 未找到 Tesseract-OCR 软件！")
            print("OCR 文字对比功能将不可用，仅能对比图片像素差异。")
            print("请确保已安装 Tesseract-OCR 并在 config.json 中配置正确路径。")
            print("下载地址: https://github.com/UB-Mannheim/tesseract/wiki")
            print("="*50 + "\n")
        
        expected = write_excel(template_path, img_dir, output_path, compare_dir)
        ok = os.path.exists(output_path)
        result = False
        if ok:
            wb = load_workbook(output_path)
            ws = wb.active
            data_rows = max(0, ws.max_row - 2)
            result = data_rows == expected
        print("TEST PASS" if result else "TEST FAIL")
    except Exception as e:
        if isinstance(e, PermissionError):
            print(f"\n错误：无法写入文件 {cfg.get('output_path', '')}")
            print("原因：文件可能已被 Excel 打开。")
            print("请关闭 Excel 文件后重试。")
        else:
            print(f"ERROR: {e}")
            import traceback
            traceback.print_exc()


if __name__ == "__main__":
    main()


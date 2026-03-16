import os
import re
from datetime import datetime
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import sys
import json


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
    """只展示差异片段，避免整段 OCR 写入 Remark。返回简短描述。"""
    t1, t2 = " ".join(t1.split()), " ".join(t2.split())
    if t1 == t2:
        return None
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
            if MAX_DIFF_COUNT > 0 and len(parts) >= MAX_DIFF_COUNT:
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
    """比较两张图片的像素内容，如果不同则尝试OCR识别文字"""
    try:
        img1 = Image.open(file1).convert('RGB')
        img2 = Image.open(file2).convert('RGB')
        
        # 尺寸必须相同
        if img1.size != img2.size:
            return False, "图片尺寸不同"
            
        # 比较像素差异
        diff = ImageChops.difference(img1, img2)
        if diff.getbbox():
            # 像素不同，尝试OCR对比文字
            try:
                text1 = pytesseract.image_to_string(img1).strip()
                text2 = pytesseract.image_to_string(img2).strip()
                
                if text1 != text2:
                    # 精简差异：只展示差异片段，并尽量标出区域（如“图片左上角区域”）
                    msg = _format_text_diff_only(text1, text2)
                    region_desc = ""
                    try:
                        # 使用 image_to_data 获取每个词的位置，定位首处差异所在区域
                        out_type = getattr(pytesseract, "Output", None)
                        if out_type is None:
                            out_type = getattr(__import__("pytesseract").pytesseract, "Output", None)
                        if out_type is not None:
                            data1 = pytesseract.image_to_data(img1, output_type=out_type.DICT)
                            data2 = pytesseract.image_to_data(img2, output_type=out_type.DICT)
                            # DICT 格式: {"text": [...], "left": [...], "top": [...], "width": [...], "height": [...]}
                            texts1 = data1.get("text") or []
                            texts2 = data2.get("text") or []
                            lefts = data1.get("left") or []
                            tops = data1.get("top") or []
                            widths = data1.get("width") or []
                            heights = data1.get("height") or []
                            for i in range(len(texts1)):
                                w1 = (texts1[i] or "").strip()
                                w2 = (texts2[i] or "").strip() if i < len(texts2) else ""
                                if w1 != w2:
                                    left = int(lefts[i]) if i < len(lefts) else 0
                                    top = int(tops[i]) if i < len(tops) else 0
                                    ww = int(widths[i]) if i < len(widths) else 0
                                    hh = int(heights[i]) if i < len(heights) else 0
                                    region_desc = _get_region_name(left, top, ww, hh, img1.size[0], img1.size[1])
                                    break
                    except Exception:
                        pass
                    if region_desc:
                        msg = f"图片{region_desc}区域内容不同: {msg}"
                    return False, msg or f"内容不同: 期望 \"{text2[:50]}…\" 实际 \"{text1[:50]}…\""
                else:
                    return False, "像素不同但文字相同"
            except Exception as e:
                # OCR失败（可能未安装Tesseract），回退到仅报告像素不同
                print(f"OCR识别失败: {e}")
                return False, "像素内容不同"
                
        return True, "相同"
    except Exception as e:
        # 如果不是图片或打开失败，回退到二进制哈希对比
        # print(f"图片对比失败，转为二进制对比: {e}")
        return compare_files_binary(file1, file2)

def compare_files_binary(file1, file2):
    """比较两个文件的二进制哈希值"""
    hash1 = calculate_file_hash(file1)
    hash2 = calculate_file_hash(file2)
    
    if hash1 and hash2 and hash1 == hash2:
        return True, "相同"
    else:
        return False, "内容不同"

def compare_files(file1, file2):
    """智能比较文件：图片比像素，其他比哈希"""
    if not os.path.exists(file1) or not os.path.exists(file2):
        return False, "文件不存在"
        
    ext = os.path.splitext(file1)[1].lower()
    image_extensions = {'.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tiff', '.webp'}
    
    if ext in image_extensions:
        return compare_images(file1, file2)
    else:
        return compare_files_binary(file1, file2)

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
    for g, indices in data:
        print(f"正在处理组 {g}, 共 {len(indices)} 个条目")
        for i, (name, idx) in enumerate(indices, 0):
            r = row + i
            copy_row_style(ws, 2, r, max_col)
            ws.cell(row=r, column=2).value = idx
            ws.cell(row=r, column=3).value = "Yes"
            ws.cell(row=r, column=4).value = "ok"
            
            # 比较文件内容
            if compare_dir:
                file1 = os.path.join(img_dir, name)
                file2 = os.path.join(compare_dir, name)
                
                # 如果对比文件存在
                if os.path.exists(file2):
                    same, msg = compare_files(file1, file2)
                    if not same:
                        cell = ws.cell(row=r, column=5)
                        cell.value = msg
                        cell.alignment = cell.alignment.copy(wrap_text=True)
                    else:
                        ws.cell(row=r, column=5).value = ""
                else:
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
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb.save(output_path)
    print("文件保存成功!")
    
    total_items = sum(len(v) for _, v in data)
    return total_items


def main():
    try:
        cfg_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), "config.json")
        with open(cfg_path, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        template_path = cfg["template_path"]
        img_dir = cfg["image_dir"]
        output_path = output_path_with_timestamp(cfg["output_path"])
        compare_dir = cfg.get("compare_dir")
        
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


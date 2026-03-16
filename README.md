# Excel Check Result Generator

这是一个用于自动化生成测试检查结果 Excel 文件的 Python 工具。它扫描指定目录下的文件，根据文件名进行分组，并将信息写入 Excel 模板中。

## 功能特点

- **自动扫描与分组**：扫描目录下的所有文件（忽略子目录），按 `CaseName-Index` 格式解析并分组。
- **智能排序**：支持自然排序（例如 `case1`, `case2`, `case10`），确保顺序符合人类直觉。
- **Excel 样式复制**：完整复制模板第 2 行的样式（字体、边框、填充、对齐、保护等）到所有新生成的行。
- **数据验证扩展**：自动将模板中 C 列和 D 列的下拉框/数据验证规则应用到所有新行。
- **自动填充**：
  - 列 A：分组名称（合并单元格）
  - 列 B：序号
  - 列 C：默认填充 "Yes"
  - 列 D：默认填充 "ok"
- **配置灵活**：通过 `config.json` 配置文件管理路径。
- **自动测试**：脚本运行后会自动验证生成的文件行数是否正确。
- **精简比较结果**：图片对比时 Remark 列不再整段输出 OCR 全文，只展示**差异片段**（期望 vs 实际）；若可用，会标出**区域**（如「图片左上部区域内容不同」），便于快速定位。

## 快速开始

### 1. 环境准备

确保已安装 Python 3.x，并安装必要的依赖库：

```bash
pip install openpyxl Pillow pytesseract
```

**重要：OCR 功能依赖**

如果需要识别图片中的文字差异（如 "期望: Success, 实际: Error"），必须安装 **Tesseract-OCR** 软件。

> ⚠️ **注意**：Tesseract 是一个独立的 .exe 软件，**不能**通过 `pip install` 安装在 Python 虚拟环境中。

**安装方法（二选一）：**

**方法 A：使用 Winget 自动安装（推荐）**
打开 PowerShell（管理员模式），运行：
```powershell
winget install -e --id UB-Mannheim.TesseractOCR
```
*安装完成后，请重启终端或 IDE 以使环境变量生效。*

**方法 B：手动下载安装**
1. 下载并安装 Tesseract-OCR (Windows版)。
   - 下载地址：https://github.com/UB-Mannheim/tesseract/wiki
2. 安装时请记住安装路径（默认是 `C:\Program Files\Tesseract-OCR`）。
3. 如果安装路径不是默认路径，请将该路径配置到 `config.json` 的 `tesseract_path` 字段中。

### 2. 配置文件

在脚本同级目录下创建或修改 `config.json`，配置以下路径：

```json
{
  "template_path": "E:\\ST测试\\ST012\\templeate.xlsx",
  "image_dir": "E:\\ST测试\\ST012\\102",
  "compare_dir": "E:\\ST测试\\ST012\\DT2",
  "tesseract_path": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
  "output_path": "E:\\ST测试\\ST012\\checkResult.xlsx"
}
```

- `template_path`: Excel 模板文件路径
- `image_dir`: 需要扫描的文件/图片目录
- `compare_dir`: (可选) 用于对比的基准文件目录
- `tesseract_path`: (可选) Tesseract-OCR 安装路径，用于文字识别
- `output_path`: 结果文件保存路径

### 3. 运行脚本

在终端中运行以下命令：

```bash
python generate_check_excel.py
```

或者指定自定义配置文件路径：

```bash
python generate_check_excel.py "D:\path\to\your\config.json"
```

## 在虚拟环境（沙箱）中运行

如果你希望在一个干净的隔离环境中运行此脚本（避免依赖冲突），可以按照以下步骤操作：

1. **创建虚拟环境**（仅首次运行需要）：
   ```powershell
   python -m venv venv
   ```

2. **激活虚拟环境**：
   - PowerShell: `.\venv\Scripts\Activate.ps1`
   - CMD: `.\venv\Scripts\activate.bat`

3. **安装依赖**：
   ```bash
   pip install openpyxl Pillow pytesseract
   ```

4. **运行脚本**：
   ```bash
   python generate_check_excel.py
   ```

5. **退出虚拟环境**（完成后）：
   ```bash
   deactivate
   ```

## 运行结果

脚本会在控制台输出详细的处理日志，包括：
- 扫描到的文件数量
- 分组统计信息
- 写入进度
- 测试结果（TEST PASS / TEST FAIL）

生成的 Excel 文件将保存在 `output_path` 指定的位置。

## 文件命名规范

待扫描的文件应遵循以下命名格式：
```
组名-序号.扩展名
```
例如：
- `case1-1.png`
- `case1-2.jpg`
- `case10-1.csv`

如果不符合该格式（如缺少横杠），脚本将在日志中提示跳过。

# Excel Check Result Generator

这是一个用于自动化生成测试检查结果 Excel 文件的 Python 工具。它扫描指定目录下的文件，根据文件名进行分组，并将信息写入 Excel 模板中；可选地与基准目录中的文件逐项比较（图片/Excel/PDF/二进制），把差异写入 Remark 列。

---

## 功能特点

### 扫描与输出

- **自动扫描与分组**：扫描 `image_dir` 下所有文件（忽略子目录），按 `组名-序号` 格式（如 `case1-1`）解析并分组。
- **智能排序**：自然排序（`case1`, `case2`, `case10`），确保顺序符合直觉。
- **配置灵活**：通过 `config.json` 管理模板路径、扫描目录、对比目录、输出路径、Tesseract 路径等。
- **输出带时间戳**：结果文件名自动加时间戳（如 `checkResult_2026-03-16_143022.xlsx`），避免覆盖旧结果；若 `output_path` 仅文件名（无目录），则保存到当前目录。
- **自动测试**：脚本结束后根据生成行数做自检，输出 TEST PASS / TEST FAIL。

### Excel 模板与样式

- **Excel 样式复制**：将模板第 2 行样式（字体、边框、填充、对齐、保护等）复制到所有新行。
- **数据验证扩展**：将模板 C、D 列的下拉/数据验证扩展到所有新行。
- **自动填充**：列 A 分组名（合并单元格），列 B 序号，列 C 默认 "Yes"，列 D 默认 "ok"，列 E 为比较结果或空。

### 对比文件匹配（compare_dir）

- **按前缀匹配，不要求同名**：不要求 `compare_dir` 与 `image_dir` 文件名完全一致，只按「**组名-序号**」前缀（如 `case21-18`）在 `compare_dir` 中查找**同扩展名**文件；前缀按“前两段用 `-` 拼接”解析，避免误匹配（如 `case21-18` 不会匹配 `case21-180`）。多个同前缀时取自然排序后的第一个。

  ```mermaid
  flowchart LR
    A[当前文件名<br>case21-18-...MJIA0212_xxx.xlsx] --> B[get_compare_prefix]
    B --> C[前缀: case21-18]
    C --> D[在 compare_dir 中列出同扩展名文件]
    D --> E[get_compare_prefix 与 前缀 相等?]
    E -->|是| F[加入候选]
    E -->|否| G[跳过]
    F --> H[自然排序取第一个]
    H --> I[file2: case21-18-...MJIA0103_xxx.xlsx]
  ```

### 图片比较

- **像素差异**：先做像素 diff，有差异时再对整图做 OCR，按**行对齐**比较（使用 SequenceMatcher 对齐两边的行序列，避免仅按行号逐行对比导致错位）。
- **按行展示**：差异以「行N 期望 / 行N 实际」形式输出，只列出有差异的整行，不输出比较结论句；最多 15 处行差异，每行过长截断至 80 字。
- **可选调试**：`config.json` 中 `print_full_ocr_image` 为 true 时，控制台会打印两张图的完整 OCR 全文（按行）；`print_full_ocr_image_log` 指定路径时同时追加写入该日志文件。

### Excel 文件比较

- **逐工作表、逐单元格**：当对比文件为 `.xlsx`/`.xlsm` 时，按单元格值比较（空与数字格式统一处理）。

### CSV 文件比较

- **查找规则**：与 Excel 相同，按「组名-序号」前缀 + 同扩展名在 `compare_dir` 中查找对比文件。
- **逐行逐列**：当对比文件为 `.csv` 时，按行、列逐格比较（UTF-8 编码），输出格式与 Excel 一致：表头 `Row | Col | Value 1(实际) | Value 2(期望) | Change Description`，每行一条差异，描述为 "Entered Value Changed."；最多 15 条，超出提示「… 仅展示前 15 处单元格差异」。
- **表格化 Remark**：差异以表格形式写入 Remark，列名为：`Sheet | Cell | Value 1(实际) | Value 2(期望) | Change Description`，每行一条差异，描述为 "Entered Value Changed."；最多 15 条单元格差异，超出部分汇总为「… 共 N 处单元格差异」。
- **内嵌图片数量**：比较两工作簿 `xl/media` 下文件数量，不一致时追加「内嵌图片数量不同: 期望 N 张 实际 M 张」。
- **工作表缺失**：若某表仅在一侧存在，会单独提示「工作表 'xxx' 仅存在于期望/实际文件中」。

### PDF 文件比较

- **查找规则**：与 Excel 相同，按「组名-序号」前缀 + 同扩展名在 `compare_dir` 中查找对比文件。
- **按行比较**：使用 PyMuPDF 按行提取两 PDF 文本，经 **行对齐**（SequenceMatcher）后只输出有差异的整行，以「行N 期望 / 行N 实际」形式展示，不输出比较结论句。最多展示 15 处行差异，每行过长时截断至 80 字。
- **依赖**：需安装 `pymupdf`；未安装时 Remark 会提示安装说明。

### 其他工具

- **批量重命名 `rename_files_by_amp.py`**：按 `config.json` 的 `image_dir`、`compare_dir` 将含 `&` 的文件按「前缀 + 最后一个 `&` 后片段」重命名（如 `case1&2&3-1.png` → `case3-1.png`），详见下文。

---

## 整体流程图

以下为 `generate_check_excel.py` 的完整处理流程（从读取配置到生成结果并自检）。

```mermaid
flowchart TB
    subgraph 启动
        A([开始]) --> B[读取 config.json]
        B --> C{配置有效?}
        C -->|否| Z([报错退出])
        C -->|是| D[可选: 配置 Tesseract 路径]
        D --> E[output_path 加上时间戳]
    end

    subgraph 扫描与分组
        E --> F[list_groups: 扫描 image_dir]
        F --> G[按 组名-序号 解析文件名]
        G --> H[自然排序分组]
        H --> I[清空模板第 3 行及以后]
    end

    subgraph 逐行写入
        I --> J[对每组、每组内每条]
        J --> K[复制第 2 行样式到当前行]
        K --> L[写入 A=组名, B=序号, C=Yes, D=ok]
        L --> M{配置了 compare_dir?}
        M -->|否| S[E 列留空]
        M -->|是| N[file1 = image_dir/当前文件名]
        N --> O[find_comparison_file: 按 组名-序号 前缀+扩展名 在 compare_dir 查找]
        O --> P{找到 file2?}
        P -->|否| Q[E 列: 对比文件不存在]
        P -->|是| R[compare_files(file1, file2)]
        R --> T{扩展名?}
        T -->|图片| U[compare_images]
        T -->|.xlsx/.xlsm| V[compare_excel_files]
        T -->|.csv| CSV[compare_csv_files 逐格表格化]
        T -->|.pdf| PDF[compare_pdf_files 按行比较]
        T -->|其他| W[compare_files_binary]
        CSV --> X
        PDF --> X
        U --> U1[整图 OCR → 按行 splitlines]
        U1 --> U2[_diff_lines_aligned 行对齐]
        U2 --> U3{有差异行?}
        U3 -->|是| U4[输出 行N 期望 / 行N 实际]
        U3 -->|否| U5[图片像素不同但识别文本相同]
        U4 --> X[得到 相同? 与 说明文案]
        U5 --> X
        V --> V1[逐表逐格比较 + xl/media 图片数]
        V1 --> V2[表格化 Remark]
        V2 --> X
        W --> X
        X --> S[写 E 列: 文案或空]
    end

    subgraph 收尾
        S --> Y[合并 A 列同组单元格]
        Y --> Y2[扩展 C/D 列数据验证]
        Y2 --> Y3[若 output_path 含目录则 makedirs]
        Y3 --> Y4[保存工作簿]
        Y4 --> Y5[自检: 数据行数 == 预期条目数]
        Y5 --> Y6[打印 TEST PASS / TEST FAIL]
        Y6 --> A2([结束])
    end
```

**流程要点简述：**

| 阶段 | 说明 |
|------|------|
| 启动 | 读配置 → 可选配置 Tesseract → 给输出路径加时间戳 |
| 扫描与分组 | 扫描 `image_dir`，按 `组名-序号` 解析并自然排序，清空模板数据行 |
| 逐行写入 | 每行复制样式、填 A/B/C/D；若配置了 `compare_dir` 则按**前缀**在 compare_dir 中找对比文件并调用 `compare_files`，结果写 E 列 |
| 文件比较 | 按扩展名分支：**图片** → 整图 OCR 按行对齐；**Excel** → 逐格+表格化+内嵌图数量；**CSV** → 逐行逐列，表格化输出（同 Excel 格式）；**PDF** → 按行提取、行对齐；**其他** → 二进制哈希 |
| 收尾 | 合并 A 列、扩展验证、按需创建目录、保存、行数自检并输出 TEST 结果 |

---

## 快速开始

### 1. 依赖安装

**环境**：需要 Python 3.x。

**一键安装（推荐）**：在项目根目录执行：

```bash
pip install -r requirements.txt
```

**依赖说明**（均已在 `requirements.txt` 中）：

| 包名 | 用途 |
|------|------|
| openpyxl | Excel 模板读写、样式复制、单元格比较 |
| Pillow | 图片打开、像素比较、裁剪 |
| pytesseract | 调用 Tesseract 做图片内文字识别（OCR） |
| pymupdf | PDF 按行提取与比较 |

- 若不比较 **PDF**，可不装 `pymupdf`；若不使用**图片 OCR 文字对比**，可不装 `pytesseract`（图片仍可做像素差异比较）。
- 按功能最小安装、虚拟环境步骤等详见 **[DEPENDENCIES.md](DEPENDENCIES.md)**。

**非 pip 依赖：Tesseract-OCR**

图片文字差异比较需系统安装 **Tesseract-OCR**（不能通过 pip 安装）：

- **Winget（推荐）**：PowerShell 管理员运行 `winget install -e --id UB-Mannheim.TesseractOCR`
- **手动安装**：从 [Tesseract 官网](https://github.com/UB-Mannheim/tesseract/wiki) 下载安装，非默认路径时在 `config.json` 中配置 `tesseract_path`。

安装后请重启终端或 IDE。

### 2. 配置文件

在脚本同级目录下创建或修改 `config.json`，配置以下路径：

```json
{
  "template_path": "E:\\ST测试\\ST012\\templeate.xlsx",
  "image_dir": "E:\\ST测试\\ST012\\102",
  "compare_dir": "E:\\ST测试\\ST012\\DT2",
  "tesseract_path": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
  "output_path": "E:\\ST测试\\ST012\\checkResult.xlsx",
  "print_full_ocr_image": false,
  "print_full_ocr_image_log": "ocr_debug.log"
}
```

- `template_path`: Excel 模板文件路径
- `image_dir`: 需要扫描的文件/图片目录
- `compare_dir`: (可选) 用于对比的基准文件目录。**匹配规则**：不要求与 `image_dir` 中文件名完全一致，只按「**组名-序号**」前缀（如 `case21-18`）在 `compare_dir` 中查找**同扩展名**的文件；若存在多个同前缀文件，取自然排序后的第一个。例如实际文件 `case21-18-TTC Purchase Order Report(MJIA0212)_20260309033949.xlsx` 可与期望文件 `case21-18-TTC Purchase Order Report(MJIA0103)_20260309025933.xlsx` 成对比较。
- `tesseract_path`: (可选) Tesseract-OCR 安装路径，用于文字识别
- `output_path`: 结果文件保存路径
- `print_full_ocr_image`: (可选) 为 true 时，图片比较时在控制台打印完整 OCR 全文（按行），便于排查「行N」对应关系
- `print_full_ocr_image_log`: (可选) 当 `print_full_ocr_image` 为 true 时，可填写日志文件路径（相对路径相对于脚本目录），将上述 OCR 内容同时追加写入该文件

### 3. 运行脚本

在终端中运行以下命令：

```bash
python generate_check_excel.py
```

或者指定自定义配置文件路径：

```bash
python generate_check_excel.py "D:\path\to\your\config.json"
```

> 提示：`generate_check_excel.py` 会在 `config.json` 中配置的 `output_path` 基础上自动加上时间戳前缀，例如 `checkResult.xlsx` 会生成为 `checkResult_2026-03-16_143022.xlsx`，避免覆盖旧结果。

### 4. 批量重命名工具：`rename_files_by_amp.py`

有些测试截图的文件名可能类似：

- `case1&2&3-1.png`
- `case29&30-6.png`

为了便于分组和排序，可以使用 `rename_files_by_amp.py` 工具脚本，按照以下规则批量改名：

- **作用目录**：使用 `config.json` 中的 `image_dir`（必填）；若配置了 `compare_dir` 也会一并处理。
- **改名规则**：
  - 只处理文件名中**包含 `&`** 的文件；
  - 对原始文件名（不含扩展名）按 `&` 分割：
    - 取第一个片段中的字母前缀作为“case 前缀”（如 `case29` → `case`）；
    - 取**最后一个 `&` 后面的片段**作为新的编号部分（如 `30-6`）；
    - 新文件名为：`前缀 + 最后片段 + 原扩展名`，例如：  
      - `case1&2&3-1.png` → `case3-1.png`  
      - `case29&30-6.png` → `case30-6.png`
  - 同名文件会被覆盖，请在确认无用旧文件后使用。

**使用方法：**

在项目根目录（本 README 所在目录）下运行：

```bash
python tool/rename_files_by_amp.py
```

脚本会依次处理 `image_dir` 和 `compare_dir`（若已配置）这两个目录，并在控制台打印每一个重命名操作，例如：

```text
处理目录: E:\ST测试\ST006\102
case29&30-6.png  ->  case30-6.png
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
   pip install -r requirements.txt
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

生成的 Excel 文件将保存在 `output_path` 指定的位置（含时间戳；若路径仅文件名则保存到当前目录）。

### Excel 比较结果示例（Remark 列）

当对比文件为 **Excel** 时，E 列（Remark）为表格形式，便于查看具体差异单元格：

| Sheet | Cell | Value 1(实际) | Value 2(期望) | Change Description |
|-------|------|----------------|----------------|---------------------|
| File - DP060P01 | P5 | MJIA0212 | MJIA0103 | Entered Value Changed. |

多行差异会依次列出，最多 15 条单元格差异；若存在工作表缺失或内嵌图片数量不同，会追加在表格下方。

### CSV 比较结果示例（Remark 列）

当对比文件为 **CSV** 时，E 列格式与 Excel 一致（Row/Col 代替 Sheet/Cell）：

| Row | Col | Value 1(实际) | Value 2(期望) | Change Description |
|-----|-----|----------------|----------------|---------------------|
| 2 | B | 100 | 200 | Entered Value Changed. |

### PDF / 图片比较结果示例（Remark 列）

当对比文件为 **PDF** 或**图片**时，E 列只列出有差异的整行，便于逐行对照：

```text
行1 期望: SUPPLIER DELIVERY PLAN ... Order No. MIOP0103 ... Order Reference 06-Mar-2026
行1 实际: SUPPLIER DELIVERY PLAN ... Order No. MIOP0213 ... Order Reference 06-Mar-2026
```

多行差异会继续以「行N 期望 / 行N 实际」的形式列出，最多 15 处行差异。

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

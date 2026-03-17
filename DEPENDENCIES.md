# 依赖包安装说明

本项目的 Python 依赖已写在 `requirements.txt` 中，可按需选用「一键安装」或「分项说明」两种方式。

---

## 一键安装（推荐）

在项目根目录下执行：

```bash
pip install -r requirements.txt
```

若使用虚拟环境，建议先创建并激活环境后再安装：

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

---

## 依赖列表与用途

| 包名 | 用途 | 备注 |
|------|------|------|
| **openpyxl** | Excel 模板读写、样式复制、数据验证、单元格比较 | 必需 |
| **Pillow** | 图片打开、像素差异比较（ImageChops）、区域裁剪 | 必需（图片比较） |
| **pytesseract** | 调用 Tesseract 做图片内文字识别（OCR） | 图片比较时需装；另需安装 Tesseract-OCR 程序 |
| **pymupdf** | PDF 按行提取文本、逐行比较 | 仅在进行 PDF 对比时需要 |

---

## 非 pip 依赖：Tesseract-OCR

**图片文字差异比较**依赖系统安装的 **Tesseract-OCR**，不能通过 `pip` 安装。

- **Windows（Winget）**：`winget install -e --id UB-Mannheim.TesseractOCR`
- **手动安装**：从 [Tesseract 官网](https://github.com/UB-Mannheim/tesseract/wiki) 下载安装，并将安装路径（如 `C:\Program Files\Tesseract-OCR\tesseract.exe`）填入 `config.json` 的 `tesseract_path`（若非默认路径）。

若不安装 Tesseract，图片比较仍可进行像素差异判断，但无法输出「期望/实际」文字片段。

---

## 按功能最小安装

- **仅生成 Excel、不比较文件**：`pip install openpyxl`
- **生成 Excel + 图片/二进制比较（不做 OCR）**：`pip install openpyxl Pillow`
- **生成 Excel + 图片 OCR 比较**：`pip install openpyxl Pillow pytesseract`，并安装 Tesseract-OCR
- **生成 Excel + PDF 比较**：`pip install openpyxl pymupdf`
- **全部功能**：`pip install -r requirements.txt`，并安装 Tesseract-OCR

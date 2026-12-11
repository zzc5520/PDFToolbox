# PDF 工具箱（PDFToolbox）

Windows 桌面 PDF 工具箱：文件转 PDF、PDF 拆分、PDF 合并、PDF 转图片、PDF 转 Excel、PDF 转 Word，支持 OCR 文字识别与公章、骑缝章盖章。

## 功能

| 功能 | 说明 |
| --- | --- |
| 文件转 PDF | 将 Excel、Word 或图片转为 PDF，可同时加盖公章和骑缝章 |
| PDF 拆分 | 按指定页码范围拆分，或将每一页另存为一个 PDF |
| PDF 合并 | 按列表从上到下的顺序合并多个 PDF |
| PDF 转图片 | 将 PDF 的每一页导出为 PNG 或 JPG |
| PDF 转 Excel | 识别原 PDF 的表格边框和单元格，每页对应一个工作表 |
| PDF 转 Word | 重建段落、表格和分页，输出可编辑的 Word 文档 |

附加功能：OCR 文字识别（支持中文）、公章设置与预览定位、批量处理、输出目录可选。

## 运行环境

- Windows 10 / 11（64 位）
- .NET Framework 4.5 或更高版本（建议 4.8；系统自带 csc.exe 编译器）
- Microsoft Excel / Word 或 WPS（文件转 PDF 与原格式盖章需要本机安装）

## 编译

在项目根目录用 PowerShell 运行：

```powershell
.\Build.ps1
```

编译完成后在项目根目录生成 `PDFToolbox.exe`，双击即可使用，无需安装。

## 目录结构

```
PDFToolbox/
├─ MainForm.cs          # 主界面与六大功能入口
├─ Toolbox.cs           # 转换任务引擎
├─ ExcelPdf.cs          # Excel 转 PDF
├─ WordPdf.cs           # Word 转 PDF / PDF 转 Word
├─ Pdfium.cs            # PDFium 渲染封装
├─ PdfSeal.cs           # 公章、骑缝章
├─ ...                  # 其余 11 个 .cs 源文件
├─ Build.ps1            # 一键编译脚本
├─ lib/                 # PdfSharp 及依赖库
├─ native/              # PDFium 本地库
├─ README.md
└─ LICENSE
```

## 第三方组件

- [PdfSharp](https://docs.pdfsharp.net/)（MIT）：PDF 创建与处理
- [PDFium](https://pdfium.googlesource.com/pdfium/)（BSD）：PDF 渲染
- 完整声明见 `lib/ThirdPartyNotices.txt` 与 `native/Notices.txt`

## 许可证

MIT License，见 [LICENSE](LICENSE)。

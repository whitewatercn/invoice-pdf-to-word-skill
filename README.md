# 发票 PDF 转 Word

默认使用 **A4 竖版，每页 4 张发票**。按两行两列排版，横向发票顺时针旋转 90°，长边竖排，页中带浅灰色十字裁切虚线。每张发票都可在 Word 中单独选中。

例如，11 张发票生成 3 页，前两页各 4 张，末页 3 张，右下角留空。

## 在 Codex 中安装

```text
安装 skill https://github.com/whitewatercn/invoice-pdf-to-word-skill
```

## 在 Codex 中使用

```text
$invoice-pdf-to-word 将发票文件夹里的所有发票整理成 Word
```

## 命令行使用

安装 Pillow 9.1 或更高版本、python-docx 和 Poppler（提供 pdftoppm）。macOS 优先使用系统自带的 sips。

```bash
python scripts/build_invoice_word.py --source ./invoices --output ./发票打印版.docx
```

脚本按文件名排序，每个 .pdf 文件只读取首页。请先将合并文件中的每张发票单独保存为一个单页 PDF。

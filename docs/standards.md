# 排版规范与构建说明

## 1. 设计目标

“尽可能与标准试卷保持一致”包含四个层面：

1. **内容一致**：题干、选项、条件、设问、分值、答题提示与官方试卷一致；
2. **插图一致**：几何图、方格图、示意图按原卷位置与标注保留；
3. **字体一致**：中文宋体 / 黑体，西文与公式 Times New Roman，接近中国数学会试卷的 Word 排版风格；
4. **版式一致**：A4、标题居中、题号左对齐、填空横线、解答题分值标注、页脚页码。

## 2. 2023–2026 年重排试卷规范

模板文件：`templates/reference.docx`（由 `scripts/make_reference_docx.py` 生成）。

| 元素 | 字号 / 字体 | 段落 |
| --- | --- | --- |
| 主标题 | 黑体 17.5 pt，加粗，居中 | 段后 3 pt，1.15 倍行距 |
| 副标题 | 宋体 13.5 pt，加粗，居中 | 段后 4 pt |
| 日期与时间 | 宋体 11 pt，居中 | 段后 4 pt |
| 一级标题（一、填空题…） | 黑体 12.5 pt，加粗，左对齐 | 段前 10 pt，段后 5 pt，与下段同页 |
| 正文 | 宋体 / Times New Roman 11.5 pt | 1.36 倍行距，段后 5 pt |
| 公式 | Word 原生 OMML，数学字体映射为 Times New Roman | 行内 / 独立公式 |
| 插图 | 依据图幅宽 5–7 cm 或 11.5 cm（多图组合），居中 | 图题 9.5 pt 居中 |
| 页脚 | 页码，居中，Times New Roman / 宋体 9 pt | — |
| 页边距 | 上下 1.9 / 1.8 cm，左右 2.0 cm | A4 |

### 公式转换流程

1. Markdown 中使用 `$...$`、`$$...$$` 书写 LaTeX；
2. Pandoc 将 LaTeX 转为 OMML 原生 Word 公式，可在 Word 中继续编辑；
3. 后处理 `word/document.xml`，为每个 `<m:r>` 添加 Times New Roman 字体，避免默认 Cambria Math 与中文试卷风格不一致；
4. Word COM 导出 PDF，保留字体嵌入、分页与图片压缩。

### 题号与分值

- 填空题 / 解答题使用加粗题号 + 全角空格，如 `**9.**　（16 分）`；
- 加试四道大题使用 `**一、（本题满分 40 分）**` 至 `**四、（本题满分 50 分）**`；
- 填空横线使用 `\_\_\_\_\_\_\_\_` 或数学下划线；解答题保留分值标注。

## 3. 1981–2022 年原始 PDF 归档规范

- **PDF**：直接保留来源 PDF 的页面内容与字体，按年份 / 卷别复制并命名；
- **逐页图**：`assets/pages-*/page-XX.jpg`，100 dpi 灰度、JPEG 质量 70，用于版式保真 DOCX 与 MD 预览；
- **版式保真 DOCX**：A4，页边距 0.5 cm，页脚页码；每页一张原图，宽度 19.8 cm；页间插入分页符；
- **Markdown**：YAML 元数据 + 逐页原图 + `<details>` 文字层附录；文字层来自 PyMuPDF 自动提取，仅用于检索，公式残损以原图和 PDF 为准。

## 4. 复现步骤

```powershell
# 依赖
pip install pymupdf pillow python-docx pywin32
# 安装 Pandoc 3.x 并加入 PATH，或设置 $env:PANDOC

# 生成模板
python scripts/make_reference_docx.py

# 编译 content/ 下所有试卷（可按 年份 卷别 场次 名称 过滤）
python scripts/build_content.py
python scripts/build_content.py 2024 A卷 一试 试题

# 重新生成索引
python scripts/make_index.py
```

## 5. 校验建议

- 用 Word 打开任意 `archive/2023–2026/.../试题.docx`，确认公式可编辑、页脚页码连续；
- 用 PDF 阅读器打开同名 PDF，对照 `docs/coverage.md` 和原卷检查题号、分值、插图；
- 随机抽查 1981–2022 年 `真题与详解.pdf` 与 `manifest.json` 的页数、sha1；
- 运行 `python scripts/validate_archive.py` 检查三种格式成对出现与文件非空。

# sop-outline-to-docx

将 **SOP / 培训大纲（.docx）** 一键转成带目录域、多级标题、品牌配色、表格落地的**成品 Word 文档**。

面向读者是新手（如外贸新人、Gen-Z 大学生）时，自动注入生活化比喻和通俗讲解。已用它生产 3 本完整教学手册。

## 特性

- **Word TOC 域**：生成可更新的目录（`Ctrl+A → F9` 刷新）
- **多级标题**：模块=H1 / 节=H2 / 子节=H3
- **源表 100% 落地**：每个表格都是真实 Word 表格，含斑马纹 + 全边框
- **品牌配色**：钢蓝 `#1B3A5C` + 橙 `#E8712C`，正文 `Noto Sans CJK SC`
- **CJK 字体修复**：每个 run 写 `w:eastAsia`，避免中文变方框
- **易混淆点提示框**：橙色左边框 callout（`add_tip`）

## 安装

```bash
pip install python-docx
```

## 快速开始

```python
from references.docx_helpers import (Document, add_cover, add_toc, add_heading,
    add_para, add_bullet, add_table, add_tip, set_normal_font)

doc = Document()
set_normal_font(doc)
add_cover(doc, "标题", "Title EN", "副标题", ["讲师 / 整理人", "公司 · 2026"])
add_toc(doc)   # 必须调用，否则 TOC 域缺失

add_heading(doc, "一、模块名", 1)
add_para(doc, "正文段落……")
add_table(doc, [["列1", "列2"], ["值1", "值2"]])
add_tip(doc, "易混淆点：……", label="易混淆")

doc.save("成品.docx")
```

## 工作流

1. **提取大纲**：`python3 scripts/extract_docx.py <大纲.docx>` → 生成结构 `.txt`（段落标 `[H1]`/`[H2]`，表格标 `--- TABLE N (RxC) ---`）
2. **读结构**：读 txt，不读 docx 二进制
3. **判类型**：
   - 流程型 SOP（模块 + 步骤 + 表格 + 邮件模板）
   - 术语型手册（分类 → 编号术语 → 定义/解释/案例/易混淆）
4. **构建**：用 `references/docx_helpers.py` 的 helper 函数
5. **校验**：断言 TOC 域存在、H1 数 = 模块数、表格数 = 源表数
6. **交付**：提醒用户 `Ctrl+A → F9` 更新目录

## 目录结构

```
sop-outline-to-docx/
├── references/
│   ├── docx_helpers.py      # 核心 helper 库（已验证，直接复用）
│   └── worked_examples.md   # 两类文档实战 + 比喻库
└── scripts/
    └── extract_docx.py      # docx → 结构化 txt
```

## License

MIT

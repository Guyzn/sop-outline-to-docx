# Worked Examples (real runs that validated this skill)

Both were built from a Feishu temp `.docx` outline → finished `.docx`.

## Example A — Process SOP (谷歌开发客户实战指南)
- **Shape**: 10 modules + 7 appendices. Modules have step lists, search-syntax tables, client-type tables, keyword-matrix tables, and **9 email templates**.
- **Key decisions**:
  - 9 English email templates → rendered as **2-column tables** (模块 / Subject / 正文 / 写法心得), NOT one 4x1 giant cell. More readable.
  - Analogies used: search engine = 图书馆管理员; cold email = 搭讪; 3 client types = 三种饭局对象; keyword matrix = 拼乐高; spam folder = 门卫扔信; GDPR = 小区门禁.
  - All 39 source tables landed as real Word tables (42 total because 4 were reused as cross-reference).
- **Gotcha hit**: TABLE 7 (中文意图搜索) and TABLE 18 (开发信范式) had merged cells → extracted with wrong dims (4x4 / 6x4). Fixed by hardcoding correct rows in the build script.

## Example B — Term Glossary (钢贸常见术语教学手册)
- **Shape**: 8 categories → numbered terms (1.01, 1.02 … 7.x). Each term = **4-part block**: 定义 → 解释 → 案例 → 易混淆.
- **Key decisions**:
  - 34 易混淆 points → orange-bordered callout via `add_tip(label='易混淆')`.
  - 8th category (缩写速查) was itself 3 grouped tables in the body; full A–Z index rebuilt in Appendix E.
  - **Appendices A–E reconstructed** from手册 content (user approved): A=term index, B=grade cross-ref card, C=hardness conversion, D=Incoterms 2020 responsibility split, E=abbreviation A–Z index. This is "fulfilling declared appendices", not inventing chapters.
- **Result**: 109 terms, 15 H1, 6 tables, TOC field present, 0.1 MB.

## Reusable analogies bank (copy into any SOP for newcomers)
- 牌号 = 钢材身份证号
- MTC = 钢材体检报告
- 信用证(L/C) = 银行当担保人
- 理计 vs 实计 = 菜谱估重 vs 上秤称
- 公差 = 尺寸弹性空间
- 搜索引擎 = 图书馆管理员（爬虫=逛书架贴标签，索引=卡片目录，排名=按受欢迎度排）
- 开发信 = 搭讪（不是发传单）
- 客户三类 = 三种饭局对象（终端=自己下厨 / 中间商=倒卖食材 / 库存商=开小卖部）
- 关键词矩阵 = 拼乐高（产品/行业/动作/地区四块拼）
- 邮件进垃圾箱 = 信被门卫直接扔了
- GDPR/SPAM = 小区门禁规矩
- SEO = 擦亮招牌

## Verification snippet (adapt per doc)
```python
from docx import Document
from docx.oxml.ns import qn
d = Document('M-xxx SOP成品.docx')
toc = any(p._p.find(qn('w:pPr')) is not None and
          p._p.find(qn('w:pPr')).find(qn('w:fldChar')) is not None
          for p in d.paragraphs)
print('TOC field present:', toc)
print('tables:', len(d.tables))
print('paragraphs:', len(d.paragraphs))
```

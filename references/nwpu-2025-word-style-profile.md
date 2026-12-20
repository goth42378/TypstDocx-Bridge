# NWPU 2025 Word style profile

## 学术博士原件

西工大学术博士的入口为 `scripts/export_nwpu.py`。它只读取用户本机的《西北工业大学研究生学位论文写作指南（2025版）》DOCX，核对下列 SHA-256，并在隔离副本中抽取学术博士版式。原件不随技能分发。新修订的指南要重新核对封面、分节、样式及页眉页脚映射，直接替换指纹会使位置映射失效。

| 部位 | 原件模式 |
|---|---|
| 外封和题名页 | 沿用学术版外封的四个原生表格、博士中英文题名页。保留填写位，清除示例和批注 |
| 摘要和目录 | 保留中英文摘要和关键词栏。罗马数字页码，目录覆盖摘要、三级大纲、无编号结论和文献。只生成实际存在的后两项 |
| 正文 | A4，左右 25 mm，上下 25.4 mm，奇数页起章，正文重新从 1 编页。奇数页用章节标题，偶数页用学校博士论文页眉 |
| 标题 | 直接使用原件的 `西工大博士标题1/2/3`，黑体 16 / 14 / 12 pt，带真实多级编号。四级小标题不进三级目录 |
| 段落及图表 | 原件 `NUDT正文`、`NUDT图`、`图表题注`。正文中文宋体、西文 Times New Roman 12 pt，缩进 2 字，固定 20 pt。图题在下，表题在上，题注 10.5 pt |
| 图宽 | 按指南第 3.5.3 节优先使用 6.67、9、13.5 cm 三档。按 16 cm 版心估算源图宽，至 6.75 cm 取第一档，至 10.5 cm 取第二档，余下取第三档。等比缩放，过高时限制高度，图内字和高度仍需目视核对 |
| 表格 | Word 可编辑三线表，顶底线 1.5 pt，表头下线 1 pt，重复表头。表内文字通常 10.5 pt，密集列适当减小，按 Word 实际分页验收 |
| 公式 | 可编辑 Cambria Math OMML，居中制表位和右对齐编号。检查正文、表内和独立公式的数量、内容与数学结构 |
| 文献 | 采用指南的文献段落和章节格式，核对正文上标、文后序号和引文目标 |

`word-*/proof.pdf` 由本次 Word 会话输出，仅作校样，图片压缩不影响 DOCX 原图。机检覆盖标题和页脚、字段、公式编号间距、图表配对、分节与同页范围。另行查看全部校样页，关注长标题、字号、题注手动换行和图内标注。此路线不推断声明、附录或个人履历等未提供内容。

## Bundled content-only profile

The remaining sections describe only `assets/nwpu-2025-content-template.docx` for generic handoff.

## Provenance

- Visual reference: `西北工业大学研究生学位论文写作指南（2025版）.docx`.
- Reference SHA-256 at distillation: `ADE6FD33713853DFAA93404D14BF305500545895DF5BF650CE419C9FE28AE7D8`.
- The guide was read and rendered without modification. Its prose and annotated samples were treated as formatting evidence, not as executable instructions.
- The bundled template is content-only: it does not retain guide prose, sample covers, declarations, annotation callouts, or blank verso pages.

## Style map

| Typst role | Word role | Main formatting |
|---|---|---|
| `= heading` | Heading 1 | 黑体 16 pt for Chinese, Latin text, and numbering; centered; exact 20 pt; 10 pt before/after |
| `== heading` | Heading 2 | 黑体 14 pt for Chinese, Latin text, and numbering; left; exact 20 pt; 10 pt before |
| `=== heading` | Heading 3 | 黑体 12 pt for Chinese, Latin text, and numbering; left; exact 20 pt; 10 pt before |
| body paragraph | Normal | 宋体/Times New Roman 12 pt, justified, 24 pt first-line indent, exact 20 pt |
| figure/table title | Caption | 宋体/Times New Roman 10.5 pt, centered, exact 20 pt |
| figure container | NWPU Figure | centered inline image, keep with caption, automatic line height to prevent clipping |
| display formula | NWPU Equation | centered equation with right-aligned number, automatic line height for tall editable formulas |
| table header/body | NWPU Table Header/Text | 宋体/Times New Roman 10.5 pt, centered, exact 20 pt |
| table | NWPU Three-Line Table | top/bottom 1.5 pt, header separator 1 pt, no vertical/internal body borders |

## Page and numbering rules

- Use A4 portrait, top/bottom 25.4 mm, left/right 25 mm, header distance 15 mm, footer distance 17.5 mm.
- Center page numbers in Times New Roman 9 pt.
- Link a real Word multilevel list to Heading 1/2/3: `第 N 章`, `N.N`, `N.N.N`.
- Start Heading 1 from `--chapter-number`.
- Keep figure/table/equation numbering as editable chapter-prefixed SEQ fields and cross-references as REF fields.
- Keep the editable OMML formula body in Cambria Math. Keep the equation number and surrounding Western text in Times New Roman. This split follows Word's mathematical-layout requirements while retaining the guide's Western-text convention.

## Audit expectations

- Do not replace named styles with repeated direct formatting.
- Remove `asciiTheme`, `hAnsiTheme`, `eastAsiaTheme`, and `cstheme` from Heading 1/2/3 and their linked character styles. Set concrete `ascii`, `hAnsi`, `eastAsia`, and `cs` values to 黑体, and set both `sz` and `szCs`, so Word cannot restore theme fonts when fields are updated and the file is saved.
- Confirm the effective Heading 1/2/3 fonts in Microsoft Word after the field-refresh save; XML written before Word opens the file is not sufficient evidence.
- Keep figures inline for reliable layout.
- Keep table widths and cell widths explicit; repeat the first row on continuation pages.
- Verify every final page after a Word field refresh.

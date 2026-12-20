# 选择入口与运行条件

| 需求 | 入口 | 成果 |
|---|---|---|
| 西工大 2025 学术博士全文、选章、单章套原件 | `scripts/export_nwpu.py` | 原件中的外封、题名、摘要、目录、正文和章节分节，引用与参考文献 |
| 明确要求一般内容交接、现有自定义样式或原来脚本的静态前置信息 JSON | `scripts/export_thesis.py` | 通用命名样式、编辑域和文献键。其模板只含正文样式 |
| 仅一章正文，不需要前置页 | `scripts/build_docx.py` | 内置或自备的空白样式模板，章号由 `--chapter-number` 指定 |

## 原件入口

运行 `python -B scripts/export_nwpu.py --help` 可查全部参数。选取已确认的学术博士稿，按 `SKILL.md` 的 PowerShell 例子运行。只想调整章节时，替换 `$InputArgs`。多入口示例为两个虚构的连续章节。

```powershell
$InputArgs = @(
  '--part', 'D:\path\to\edition-a', 'chapter2/chapter.typ',
  '--part', 'D:\path\to\edition-b', 'chapter3/chapter.typ',
  '--start-chapter', '2', '--expect-chapters', '2-3',
  '--cache-dir', (Join-Path $Export 'private-cache')
)
& $Python -B scripts/export_nwpu.py @InputArgs --mode prepare --work-dir $Job
if ($LASTEXITCODE -ne 0) { throw '预览失败' }
& $Python -B scripts/export_nwpu.py --mode finish --work-dir $Job --output $Output
if ($LASTEXITCODE -ne 0) { throw 'Word 核验失败' }
```

- `--source-root` 要覆盖所有相对依赖。`--entry` 或每个 `--part` 的文件相对于各自源根。原件模式的首章默认从 `#counter(heading).update(n)` 读为 n+1，缺省为 1。仅从某章正文开始时明确指明 `--start-chapter`。`--expect-chapters 2-5` 校验起止章和数量，仍需核对章名和来源。
- 先使用显式 `--bib`，再使用入口中静态的 `#bibliography`，无声明时查 `template/bib/graduate.bib`。可重复 `--bib` 指定相对各源根的文献库。使用 Tinymist 的 GB 7714—2015 数字制，按首次引文排序，相同文献键复用同一编号。逐个核对引文目标和条目。引文为 Word REF 上标域，文后编号为 SEQ，文献著录内容为可编辑文本。修改文献库后重新导出。
- 已覆盖嵌套静态包含、三级目录、四级小标题、无编号结论、单层 `+` 列表、已知 `formula-note` 和 `detail-heading`、`#block(breakable: false)`、部分 `#par` 与 `#box`、`capfig`、`captab`、项目中有明确签名的 `result-table`、`result-figure`、`revision-figure` 和 `coupling-figure`。普通表格支持每行一个完整管道行，保留显式列宽和三线表结构。编号公式允许标签在下一行，`<->` 不编号。图表公式引用使用 `REF`，前缀使用 `STYLEREF`，序号使用 `SEQ`。
- PNG、JPEG 直接嵌入，SVG 经 sharp 转成 PNG，单页 PDF 经 Poppler 转成 PNG。受支持的组合图在隔离目录单独排出，作为整幅图片嵌入。图内文字和数学标记属于图片，正文与表内公式是可编辑 OMML。
- 解析范围为项目的静态子集。动态包含、任意计算宏、脚注、复杂合并单元格、跨多行单元格、嵌套列表、计算型标题、特殊引文格式及未覆盖的自定义宏需另行检查。禁用猜测性删除或直接粘贴 Typst 源码。遇到不能确认的结构，定位原行并在隔离副本验证。合并、删除或重排整章后要重新导出，单靠刷新域无法重新指定各章的起始章号。
- `--compare-to` 读取上次原件模式报告。`changes` 给出装配与正文文件内容的增删改。`same_snapshot` 比较包含资源、路径、修改时间及哈希的整份依赖清单。它只说明版本是否变化，不能证明作者已批准某一稿。
- `--cache-dir` 支持本机跨轮次复用。独立公式与行内公式分开，键包括输入内容、转换脚本和渲染器信息。SVG 以文件内容、字体环境和渲染器区分。首次运行可能并行准备公式与图形，`formula_s` 和 `images_s` 不可直接相加，耗时看 `resources_wall_s`。`--batch-size` 从 1 到 500，默认 160。省略缓存参数时不复用磁盘缓存。换机或字体变更后可用全新缓存目录重验。
- `--mode finish` 从工作目录的 `prepared.json` 恢复。仅使用可信的本轮本机作业。Word 会在独立的 `word-*` 目录处理副本。输出不可覆盖已有文件，交付文件仅在核验完成后生成。如遇公式靠近编号、表格或内容组跨页、模板结构变化或图注分离，检查报告、校样及出错位置，修复后重跑，不能通过关闭检查交付。

## 环境

使用已有环境。脚本需要 Python 3.10+ 和 `requirements.txt` 中的依赖。正式核验另需本机 Word 及 PowerShell 7，启用额外书签复验时传 `--check-bookmarks`。不要在用户不知情时安装软件或改动全局 Office 选项。

| 参数 | 环境变量或查找方式 |
|---|---|
| `--guide` | `TYPSTDOCX_GUIDE`，或当前用户 Downloads 内经哈希验证的 2025 版原件 |
| `--tinymist` | `TYPSTDOCX_TINYMIST`、PATH、VS Code 扩展内的 tinymist.exe |
| `--mml2omml` | `TYPSTDOCX_MML2OMML`，或 Office16 下的 MML2OMML.XSL |
| `--node` | `TYPSTDOCX_NODE`、与 Python 同套的 Node 或 PATH。处理 SVG 时检查 sharp 及 `NODE_PATH` |
| PDF 插图 | PATH 中的 `pdfinfo` 和 `pdftoppm`，仅限单页 |
| Word 核验 | PowerShell 7 可从 PATH 启动，`--word-timeout` 默认 1200 秒 |

## 通用内容交接

内置 `assets/nwpu-2025-content-template.docx` 是独立制作的正文样式载体。通用多章入口用 `--source-root`、`--entry`、`--work-dir`、`--output`、`--tinymist`、`--mml2omml`、`--node` 和可选的 `--cache-dir`。默认保留空白前置页。若用户指定通用模板或静态元数据，分别使用 `--template` 或 `--populate-front-matter --front-matter-json`。通用入口不内置文后著录和正式校样检查。

单章正文先在外部目录运行 `stage_project.py`，核对 `export-manifest.json`，再对实际正文文件运行 `preflight_typst.py --strict`、`build_docx.py` 和 `audit_docx.py`。对输出副本用 `refresh_word_fields.ps1` 刷新域，多章另用 `verify_word_toc.ps1` 核查目录。最后用 `verify_source_manifest.py` 验证两棵文件树。参数见 [README](../README.md)。通用入口需要 `Heading 1/2/3`、`Normal`、`Caption` 和图表公式命名样式，不适合把整本学校指南当作空白 DOCX 打开。

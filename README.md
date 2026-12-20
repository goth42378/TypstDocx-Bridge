# TypstDocx Bridge

把 Typst 论文导出为可继续编辑的 Word 文档。标题使用 Word 多级编号，表格是原生三线表，正文公式可用公式编辑器修改。移动图表后，可以更新 Word 域来刷新编号和交叉引用。

## 让 Codex 直接安装

把下面整段复制到 Codex 对话框并发送，无需提前克隆仓库。

```text
请用 $skill-installer 从以下 GitHub 仓库安装用户级技能 export-typst-to-docx。
https://github.com/goth42378/TypstDocx-Bridge

技能位于仓库根目录，请使用 --path . --name export-typst-to-docx。
如果已安装同名技能，请先核对版本，保留本地修改。

1. 检查 Python、Node.js、Tinymist、PowerShell 7、桌面版 Word 和 MML2OMML.XSL。
2. 优先复用已有环境，按 requirements.txt 和 package.json 配置依赖。
   如需安装系统软件，请先说明用途并征得我的同意。
3. 只用仓库自带的两章虚构样稿测试，输出放在仓库外。
   若本机有匹配的西工大 2025 版 Word 指南原件，请完整导出并核验目录。
   没有原件时，请运行通用导出示例，并说明哪些检查尚未完成。
4. 告诉我安装位置、实际版本、测试结果和仍缺少的依赖。
```

**0.5.0** 新增西北工业大学 2025 年版学术博士论文导出流程。可以先生成预览，确认内容后再让桌面 Word 刷新目录、检查页码和输出校样。修改一章后再次导出时，程序会重新读取正文，并可复用未变化的公式和插图。

> **学校 Word 原件由使用者在本机提供。** 仓库仅附独立生成的空白正文样式和虚构样例，不含学校指南原件、真实论文或个人资料。通用正文导出无需学校指南。

## 选哪个入口

| 要做的事 | 运行脚本 | 导出结果 |
|---|---|---|
| 按西工大学术博士版式导出全文或指定章节 | [export_nwpu.py](scripts/export_nwpu.py) | 外封、中英文题名页、摘要、目录、正文和文献。填写栏默认留空 |
| 把多章正文交给其他人继续编辑 | [export_thesis.py](scripts/export_thesis.py) | 通用 Word 样式、自动编号和跨章引用，文献键保留为文本 |
| 只转换一章正文或使用自己的空白样式模板 | [build_docx.py](scripts/build_docx.py) | 读取已暂存的正文文件，按指定章号生成 DOCX |

本项目独立维护，最初用于 [modern-npu-thesis](https://github.com/1195343015/modern-npu-thesis) 写作流程。转换器支持静态 Typst 内容的一个子集。使用计算宏、复杂合并单元格、动态路径或特殊文献格式前，请先看[兼容范围](references/compatibility.md)。

## 准备环境

以下命令在 Windows 的 PowerShell 7 中执行。先克隆仓库或下载解压，然后进入包含 `SKILL.md` 的目录。可以直接运行脚本，也可以把这个目录放到 `$HOME\.codex\skills\export-typst-to-docx`，按 [SKILL.md](SKILL.md) 使用。

| 依赖 | 用途 |
|---|---|
| Python 3.10+，以及 [requirements.txt](requirements.txt) 中的包 | 读写 DOCX、检查 XML 和 Word 输出的 PDF |
| Tinymist、Microsoft Office 的 `MML2OMML.XSL` | 将 Typst 数学表达式转换为可编辑的 OMML 公式 |
| Node.js 和 sharp（版本须相互兼容） | 处理 SVG 图片，仓库样稿使用了 SVG |
| Poppler 的 `pdfinfo` 和 `pdftoppm` | 仅在正文插入单页 PDF 图片时需要 |
| Windows 桌面版 Microsoft Word、PowerShell 7 | 刷新域、重新分页并核验正式稿 |

已有兼容环境时，直接指定 Python 路径。新环境可按以下命令准备。

```powershell
py -3 -m venv .venv
if ($LASTEXITCODE -ne 0) { throw '创建环境失败' }
$Python = (Resolve-Path -LiteralPath '.\.venv\Scripts\python.exe').Path
& $Python -m pip install -r requirements.txt
if ($LASTEXITCODE -ne 0) { throw '安装 Python 依赖失败' }
npm install
if ($LASTEXITCODE -ne 0) { throw '安装 sharp 失败' }
```

## 用学校版式试跑两章虚构样稿

### 1. 生成预览

学校版式需使用本机的《西北工业大学研究生学位论文写作指南（2025版）》Word 原件。程序在下载目录查找并校验文件。也可以用 `--guide` 或环境变量 `TYPSTDOCX_GUIDE` 指定路径。若指纹或结构不匹配，程序会停止，详见[版式说明](references/nwpu-2025-word-style-profile.md)。

```powershell
$Python = (Resolve-Path -LiteralPath '.\.venv\Scripts\python.exe').Path
$Export = Join-Path $HOME 'TypstDocx-exports'
$Stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$Job = Join-Path $Export "job-$Stamp"
$Output = Join-Path $Export "example-$Stamp.docx"
$InputArgs = @(
  '--source-root', 'examples',
  '--entry', 'synthetic-thesis/main.typ',
  '--expect-chapters', '1-2',
  '--cache-dir', (Join-Path $Export 'private-cache')
)
& $Python -B scripts/export_nwpu.py @InputArgs --mode prepare --work-dir $Job
if ($LASTEXITCODE -ne 0) { throw '预览失败，请检查工作目录中的报告' }
Join-Path $Job 'preview-unrefreshed.docx'
```

打开 `preview-unrefreshed.docx` 检查正文、3 处插图、2 张正文表格和 7 处可编辑公式。预览阶段还没有调用 Word 刷新目录。若要继续使用这份预览，请保持文件不变。

### 2. 从预览生成正式稿

在同一个 PowerShell 会话中继续运行。程序会再次核对源文件和预览，再让 Word 处理独立副本。若期间修改了正文，请用新的工作目录重跑第一步。

```powershell
& $Python -B scripts/export_nwpu.py --mode finish --work-dir $Job --output $Output
if ($LASTEXITCODE -ne 0) { throw 'Word 核验未通过，请检查 conversion-report.json' }
Get-Item -LiteralPath $Output
```

成功时，`conversion-report.json` 中的 `status` 为 `verified`。工作目录内保留 Word 导出的 `proof.pdf` 和逐条目录记录 `toc-verified.json`。自动检查覆盖目录与实际页脚、公式和编号、图表与题注、表格分页及同页要求。交付前请再目视检查校样，尤其是长公式和图内小字。

### 3. 查看页面变化

```powershell
& $Python -B scripts/review_pages.py --work-dir $Job
if ($LASTEXITCODE -ne 0) { throw '生成页面总览失败' }
```

脚本生成逐页 PNG、带页码的总览和 `review-index.json`。下次可用 `--previous` 指向上一次的索引，对比同一页位的渲染结果。前文增删造成的分页移动也会被标记。

## 换成自己的项目

- `--source-root` 指向覆盖所有依赖的项目根目录，`--entry` 使用相对路径。传入 `--expect-chapters` 核对预期章号。多个独立目录可按顺序重复传入 `--part ROOT ENTRY`。
- **一次完成导出**时，用新的 `$Job` 和 `$Output` 运行 `& $Python -B scripts/export_nwpu.py @InputArgs --work-dir $Job --output $Output`。默认执行 `final`。只检查来源、标签及文献时，使用 `--mode check` 并省略 `--output`。
- **反复改稿**时，每轮使用新目录，复用同一个私有 `--cache-dir`。公式和 SVG 会批量转换。`--compare-to` 可读取上次的 `conversion-report.json`，列出装配和正文文件的增删改。
- **文献和前置页**。学校版式按首次引用顺序生成 GB 7714—2015 数字制文献。可用 `--bib` 指定项目内的文献库。只有明确需要填入封面和摘要时才使用 `--populate-front-matter`。
- 图内标注随图片嵌入。正文、题注和表格中的受支持公式保留为 Word 公式。新增、移除或调换整章后请重新导出，以更新各章的编号起点。

## 无学校原件时试用通用导出

[两章虚构样稿](examples/synthetic-thesis/main.typ) 也能用通用入口导出。先按[环境说明](references/compatibility.md)设置 `TYPSTDOCX_TINYMIST`、`TYPSTDOCX_MML2OMML` 和 `TYPSTDOCX_NODE`，分别指向对应的可执行文件或 XSL 文件。

```powershell
$Python = (Resolve-Path -LiteralPath '.\.venv\Scripts\python.exe').Path
$Export = Join-Path $HOME 'TypstDocx-exports'
$Stamp = Get-Date -Format 'yyyyMMdd-HHmmss-fff'
$Tools = @(
  '--tinymist', $env:TYPSTDOCX_TINYMIST,
  '--mml2omml', $env:TYPSTDOCX_MML2OMML,
  '--node', $env:TYPSTDOCX_NODE
)
$GenericArgs = @(
  '--source-root', 'examples', '--entry', 'synthetic-thesis/main.typ',
  '--work-dir', (Join-Path $Export "generic-$Stamp"),
  '--output', (Join-Path $Export "generic-$Stamp.docx")
)
& $Python -B scripts/export_thesis.py @GenericArgs @Tools
if ($LASTEXITCODE -ne 0) { throw '通用正文导出失败' }
```

<details>
<summary>只导出一章正文，或使用自己的空白 Word 样式模板</summary>

在同一会话沿用上面的 `$Python`、`$Export` 和 `$Tools`。示例使用[虚构单章](examples/synthetic-project/content.typ)。若替换 `--template`，请选没有示例正文且具备 `Heading 1/2/3`、`Normal`、`Caption` 等命名样式的空白 DOCX。

```powershell
$Run = Join-Path $Export ("chapter-" + (Get-Date -Format 'yyyyMMdd-HHmmss-fff'))
$Stage = Join-Path $Run 'source'
$Content = Join-Path $Stage 'content.typ'
$Docx = Join-Path $Run 'chapter.docx'
& $Python -B scripts/stage_project.py --source-root examples/synthetic-project --entry content.typ --destination $Stage
if ($LASTEXITCODE -ne 0) { throw '暂存失败' }
& $Python -B scripts/preflight_typst.py $Content --strict
if ($LASTEXITCODE -ne 0) { throw '单章预检失败' }
$ChapterArgs = @(
  '--content', $Content, '--chapter-number', '1',
  '--template', 'assets/nwpu-2025-content-template.docx',
  '--output', $Docx, '--report', (Join-Path $Run 'conversion-report.json'),
  '--cache', (Join-Path $Run 'cache')
)
& $Python -B scripts/build_docx.py @ChapterArgs @Tools
if ($LASTEXITCODE -ne 0) { throw '单章转换失败' }
& $Python -B scripts/audit_docx.py $Docx --json (Join-Path $Run 'docx-audit.json')
if ($LASTEXITCODE -ne 0) { throw '无法读取文档结构' }
& $Python -B scripts/verify_source_manifest.py (Join-Path $Stage 'export-manifest.json')
if ($LASTEXITCODE -ne 0) { throw '源文件或暂存文件发生变化' }
```

通用入口保留可编辑域。交付前请核对结构报告中的公式、图片、表格和引用数量，在 Word 中更新域并检查实际分页。

</details>

## 本地文件与隐私

转换过程只读源项目，将所需文件复制到新工作目录。工作目录、缓存和交付路径应位于源项目及本仓库之外。学校版式的交付文件只在核验通过后生成，同名文件不会被覆盖。

**工作目录和缓存可能包含正文、图片、公式、文献、绝对路径和个人资料。** 分享问题时请使用虚构样例，或只提供脱敏后的报错片段。请勿将真实稿件、学校原件、工作目录、缓存、报告或校样提交到公开仓库。

## 测试与许可

```powershell
& $Python -B -m unittest discover -s tests -v
if ($LASTEXITCODE -ne 0) { throw '测试失败' }
```

完整测试需设置 `TYPSTDOCX_TINYMIST`、`TYPSTDOCX_MML2OMML`、`TYPSTDOCX_NODE`、`TYPSTDOCX_GUIDE`，并使 Node 能找到 sharp。单页 PDF 测试还需 Poppler 和 reportlab。依赖不足时部分测试会跳过。正式 Word 分页需另行试跑上述示例。

代码采用 [MIT License](LICENSE)。使用者自行准备具备使用权限的学校原件、字体、源文件和第三方软件。

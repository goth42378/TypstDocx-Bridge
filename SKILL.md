---
name: export-typst-to-docx
description: 将 Typst 论文导出为可编辑 Word，尤其适用于西工大、西北工业大学、NWPU 2025 学术博士学位论文的全文、章节阅读稿、改稿后更新 Word、套用原版模板及更新核验目录。支持只读源库、空白封面和中英文摘要、可编辑公式、三线表、文献及跨章引用。Use for Typst to DOCX conversion, source checks and Word template QA.
---

# TypstDocx Bridge

先确定用户要的版本和操作。只问能否转换、只读检查或要求先确认时，先答相应问题，等授权后再生成文档。已经要求导出或更新时，直接执行。本技能只做格式转换，不润色正文，不改研究结论。

## 选稿

1. 读项目入口说明、写作分支说明和本轮明确指定的路径。对“今天”“最新”检查本地日期、实际工作区文件、未提交或未跟踪的正文、装配入口和上次报告。不要用最近生成的 PDF、Word、缓存或单一时间戳决定版本。遇到两个内容不同且均有依据的候选稿，列出差异，请作者决定。
2. 只读核对装配文件中的 `#include` 和章号。选章时优先核对项目说明指向的阅读稿入口，全文则核对包含 `#show: nwpu-thesis.with` 的总入口。它们可能位于不同工作树。以当前项目实际入口为准，不能把阅读稿自动混入正式全文。多个独立入口按明确的章序重复 `--part ROOT ENTRY`，不拼接旧 DOCX。
3. 使用独立的短工作路径。源库、学校原件、已有交付件和技能目录保持只读。禁止在源库中编译、保存缓存或改稿。每次用新的工作目录和文件名。只复用同一作者私有的资源缓存，里面有论文内容。设置 `PYTHONDONTWRITEBYTECODE=1`，不要把用户资料、校样、原件或缓存放入技能包。

## 西工大学术博士默认流程

使用 `scripts/export_nwpu.py`。默认留空外封、中文及英文题名页的填写栏和中英文摘要，保留学校代码、固定标签和关键词栏。仅在作者明确要求、且单一入口含静态元数据时加 `--populate-front-matter`。学术博士原件必须匹配[模板说明](references/nwpu-2025-word-style-profile.md)。缺原件或版本变化时说明原因并定位正确的原件，禁止改用内置正文样式冒充学校模板。

优先用已有的 Python 环境，需 python-docx、lxml 和 PyMuPDF。脚本自动查找下载目录的原件、Tinymist、Office XSL、Node 和 sharp。缺项时按[兼容性及依赖](references/compatibility.md)显式传入。正式核验使用 Windows、PowerShell 7 和本机 Microsoft Word。

下例从技能根目录运行仓库自带的两章虚构样稿。导出实际论文时，换成实际的解释器、源根、入口、章号和导出目录。先核实源根，运行脚本即会自动暂存，勿另跑一次暂存。整个正式流程只需一次调用。

```powershell
$env:PYTHONDONTWRITEBYTECODE = '1'
$env:PYTHONUTF8 = '1'
$Python = (Resolve-Path -LiteralPath '.\.venv\Scripts\python.exe').Path
# 使用其他环境时，指定已具备所需依赖的 Python。
$Export = Join-Path $HOME 'TypstDocx-exports'
$Stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$Job = Join-Path $Export "job-$Stamp"
$Output = Join-Path $Export "example-$Stamp.docx"
$InputArgs = @(
  '--source-root', 'examples',
  '--entry', 'synthetic-thesis/main.typ',
  '--expect-chapters', '1-2',
  '--cache-dir', (Join-Path $Export 'private-cache')
)
& $Python -B scripts/export_nwpu.py @InputArgs --work-dir $Job --output $Output
if ($LASTEXITCODE -ne 0) { throw '导出未通过，检查工作目录内的 conversion-report.json' }
```

- **仅核对来源和结构**。在新目录运行 `--mode check`，不带 `--output`。它检查静态依赖、章号、标签、交叉引用和文献，未转换全部公式或调用 Word。
- **快速预览**。在新目录运行 `--mode prepare`，不带 `--output`。得到 `preview-unrefreshed.docx`，明确告知目录未刷新。不要把预览当正式版交付。
- **从预览继续**。对刚才的工作目录运行 `& $Python -B scripts/export_nwpu.py --mode finish --work-dir $Job --output $Output`。无需再传源参数或重新转换。若先前 Word 未启动或权限不足，先核实 `prepared.json`，在取得运行 Word 所需的权限后继续。源稿、技能脚本或预览有变化时，用新工作目录重新生成。
- **本轮改动清单**。加 `--compare-to '上一轮的 conversion-report.json'`，查看正文和装配文件的增删改以及完整快照是否一致。需要额外的 Word 逐书签复查时加 `--check-bookmarks`。同一版本通常只需一次完整域更新，有前向引用故障时可用 `--second-pass` 重试。

## 交付前

1. 读取 `conversion-report.json`。确认 `status=verified`、`parts` 与 `contents` 的源根、入口、时间和章号正确，所有 `source_verification` 的原件与暂存件均通过。缓存仅复用资源，每轮都重建正文。
2. 复核 `word_audit` 和 `word-*/toc-verified.json`。程序会比较 Word 保存前后的正文、表格、公式、图片及字段，核对目录条目、书签顺序、实际标题、页脚、图表题注、编号及同页要求。任何失败都不能发布交付件。
3. 用 `& $Python -B scripts/review_pages.py --work-dir $Job` 输出逐页 PNG 和带页码总览。加 `--previous 上轮的review-index.json` 可标出相同页位的画面变化，前后两版的 DPI 与渲染器须一致。打开本轮 Word 生成的 `word-*/proof.pdf` 检查排版。逐页查看成图，重点看封面、空白摘要、目录分级、每章首页、密集公式、跨页风险、图注和文献。空白偶数页可能来自奇数页起章。自动核验不能代替目视检查。发现问题只修改转换逻辑或独立工作副本，重新核验后交付。
4. 给出最终 DOCX 的绝对路径链接、实际用稿和核验摘要，说明未覆盖事项。报告、缓存、测试样本和校样留在本地。未通过 Word 核验时，明确报告阻塞环节。

## 其他 Word 需求

仅当用户明确要求通用内容交接、内置正文样式或其他模板时，按[兼容性说明](references/compatibility.md)使用 `export_thesis.py` 或 `build_docx.py`。它们保留原有命名样式和命令行接口，文献键按普通文本保留。学校模板导出始终走上述原件入口。

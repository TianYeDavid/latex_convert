# Word 手写公式转可编辑公式

这个项目把 Word 文档里手动输入的线性公式文本转换为 Word 原生可编辑公式（OMML）。输入支持 `.doc`、`.docx`、`.wps`，输出为 `.docx`。

## 使用

### 一步转换

```bash
python3 -m latex_convert.cli convert raw_file.doc \
  -o artifacts/results/raw_file_converted.docx \
  --report artifacts/results/raw_file_report.json
```

仓库附带一个轻量示例，可用来快速检查本地环境：

```bash
python3 -m latex_convert.cli convert example_files/example.docx \
  -o artifacts/results/example_converted.docx \
  --report artifacts/results/example_report.json
```

旧写法仍然可用：`python3 -m latex_convert.cli raw_file.doc -o output.docx` 会自动走 `convert`。

默认 `--engine auto`：`.doc/.wps` 会优先尝试本地 Microsoft Word 静默转换为 `.docx`，失败后 fallback 到 LibreOffice。macOS 下会优先把临时文件放到 Word 自己的 sandbox container，避免 Word 直接访问项目目录触发文件夹权限弹框。Windows 下通过 Word COM 后台实例调用 `SaveAs2`，并关闭可见窗口、弹窗和最近文档记录；Linux 下没有 Word 自动化接口，会直接使用 LibreOffice。

默认会跳过 `参考文献` / `References` / `Bibliography` 之后的段落，并跳过典型参考文献条目，避免 DOI、URL、卷号和页码区间被误判为公式。如果确实需要转换参考文献之后的公式，可加：

```bash
python3 -m latex_convert.cli raw_file.doc \
  -o artifacts/results/raw_file_converted.docx \
  --no-skip-bibliography
```

### 审计后回填

推荐长文或重要稿件先扫描，再审计，再回填：

```bash
python3 -m latex_convert.cli scan raw_file.doc \
  --out artifacts/results/raw_file_candidates.json \
  --review-doc artifacts/results/raw_file_candidates.docx \
  --placeholder-docx artifacts/results/raw_file_placeholders.docx

python3 -m latex_convert.cli decide artifacts/results/raw_file_candidates.json \
  -o artifacts/results/raw_file_decisions.json --provider rule

python3 -m latex_convert.cli apply raw_file.doc \
  --decisions artifacts/results/raw_file_decisions.json \
  -o artifacts/results/raw_file_converted.docx \
  --report artifacts/results/raw_file_apply_report.json
```

`scan` 会先合并相邻且格式完全相同的文本 run，再抽取候选公式，输出候选 JSON、审计 Word 表格和可选占位符 Word。`apply` 只在候选公式所在的最小 OOXML 文本节点回填转换结果。

英文技术文档中类似 `RET_1`、`MAR_5`、`Train/Validation/Testing Split` 的特征名、标题和普通英文句子默认只进入复核，不会自动转成公式。

如果希望用 OpenAI-compatible API 辅助判断候选公式：

```bash
python3 -m latex_convert.cli decide artifacts/results/raw_file_candidates.json \
  -o artifacts/results/raw_file_ai_decisions.json \
  --provider ai \
  --api-key "$OPENAI_API_KEY" \
  --base-url "https://api.openai.com/v1" \
  --model "gpt-4.1-mini"
```

也可以在项目根目录放 `.env`，CLI 会自动读取：

```dotenv
API_KEY=...
BASE_URL=https://api.openai.com/v1
MODEL=gpt-4.1-mini
```

兼容的变量名包括 `OPENAI_API_KEY/API_KEY`、`OPENAI_BASE_URL/BASE_URL`、`OPENAI_MODEL/MODEL`。AI 决策时默认逐条打印进度，例如当前候选原文和 AI 输出动作；如需静默可加 `--no-ai-progress`。默认 `--ai-batch-size 10`、`--ai-max-workers 5`，用于降低本地并发导致的 TPM/QPS 限制风险。默认 `--ai-timeout 60`、`--ai-retries 1`，一次请求 60 秒未返回即视为失败，并重试一次。若某个 AI batch 重试后仍失败，默认 `--ai-failure-fallback rule`，即使用本地规则决策继续运行；若希望失败候选全部保留原文，可设为 `--ai-failure-fallback keep` 或 `review`。

严格度可选：`--mode aggressive`、`--mode balanced`、`--mode conservative`、`--mode display-only`。

如果希望完全避开 Word 自动化权限：

```bash
python3 -m latex_convert.cli raw_file.doc \
  -o artifacts/results/raw_file_converted.docx \
  --engine libreoffice
```

## 项目结构

- `latex_convert/document_converter.py`：调用 Word 或 LibreOffice 将 `.doc/.wps` 转为 `.docx`
- `latex_convert/ooxml_transform.py`：直接修改 OOXML，只替换公式文本节点
- `latex_convert/candidate_pipeline.py`：候选扫描、审计、AI/规则决策、回填
- `latex_convert/math_parser.py`：解析常见手写线性公式
- `latex_convert/omml.py`：生成 Word 原生 OMML 公式
- `skills/word-latex-formula/SKILL.md`：可复制安装的 Codex skill
- `services/api/app/main.py`：Web 工作台后端 API
- `apps/web/`：快速审计和下载用的前端界面
- `example_files/`：可用于本地验证的示例文档

`artifacts/`、`storage/`、`apps/web/dist/` 和 `apps/web/node_modules/` 都是运行或构建产物，默认不会进入 GitHub。

## 当前转换范围

已支持常见学术写作公式：上下标、分式、括号/方括号、希腊字母、求和/乘积符号、关系符号、简单函数名和内联公式片段。复杂矩阵、分段函数、积分上下限的版式细化可以继续扩展 parser 与 OMML 生成器。

## Web 工作台

Web 版是当前 CLI/skill 的快速交互层，核心转换仍由 `latex_convert` 包完成，CLI、Agent 后台调用方式不受影响。它提供：

- 在预览区点击或拖拽上传 `.doc/.docx/.wps`，自动扫描疑似公式。
- 左侧 Word/PDF 页面预览；右侧公式列表滚动时会同步跳转到候选所在页。
- 右侧三栏审计：原文公式片段、算法转换结果、AI 转换结果。
- 批量选择：`全用原文`、`全用算法`、`全用 AI`。
- 顶部集中设置转换引擎和算法严谨度；每个参数提供说明按钮。
- `AI模型配置` 会读取/写入项目根目录 `.env`，并提供模型握手测试；AI batch、AI workers 和失败策略也在该弹窗中配置，默认分别为 `10`、`5`、`本地规则接管`。
- 生成并下载转换后的 `.docx`。

Web 不再提供目录、任务列表或历史版本管理。刷新浏览器会保留当前任务，便于误刷新后继续下载；点击 `新任务/清空` 或在已有任务上上传新文档时，会先提示“当前任务及所有历史文件将被删除”，确认后清空 `storage/tasks` 和版本索引。macOS/Windows 下，`.doc/.wps` 转 `.docx` 和预览 PDF 都优先调用 Microsoft Word；仅当 Word 调用失败时回退到 LibreOffice，因此页码更接近用户在 MS Office 中看到的结果。

首次安装 Web 依赖：

```bash
python3 -m pip install -r services/api/requirements.txt
cd apps/web && npm install
```

Windows 下如需优先调用 Microsoft Word，请确保安装 Microsoft Word 和 `pywin32`；上面的 `services/api/requirements.txt` 已包含 Windows 平台依赖。Linux 下没有 Word 自动化接口，请安装 LibreOffice。

启动：

```bash
./scripts/start_web.sh
```

跨平台前台启动方式（Windows / macOS / Linux 均可用，按 `Ctrl+C` 停止）：

```bash
python scripts/start_web.py
```

浏览器打开：

```text
http://127.0.0.1:5173
```

查看和停止：

```bash
./scripts/status_web.sh
./scripts/stop_web.sh
```

Web 运行数据保存在 `storage/`，包括上传文件、预览页、任务状态和历史版本；该目录是本地生成物，不用于分发。

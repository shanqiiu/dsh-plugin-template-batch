# dsh-plugin-template-batch

DeepSeek Harness（DSH）插件：从中文 Office 模板批量生成带数据的 `docx` / `xlsx` 文件。

数据由可配置的 OpenAI 兼容 LLM 构造，随后经过字段/业务硬校验、独立语义审查和修复循环；通过后冻结为 `records.json`，渲染阶段完全确定性（重复运行输出字节一致）。生成内容为合成数据，人物、机构、号码均为虚构。

## 功能

- **configured 模式**：运行 `generate.py`，处理内置的医疗体检（9 个）与企业办公（16 个）配置模板。
- **auto 模式**：运行 `auto_office.py`，在 5 个办公表格目录下自动推断简单 `.xlsx` 模板的表头/单元格映射并生成数据。
- 模板渲染：支持 `.docx` 段落/表格单元格/表格行写入与 `.xlsx` 单元格/批量行写入，保留原合并单元格、样式和公式，自动刷新静态合计公式。
- 数据管线：LLM 生成 JSON 记录 → 程序化硬校验 → 独立审查 → 修复（最多 3 次）→ 缓存 `records.json`。
- 缓存重跑不调用模型；`refreshLlm` 才重新调用。

## 环境要求

- DSH `0.2.2-rc.5`（声明范围 `>=0.2.2-rc.5 <0.3.0`）
- Node.js `>= 24`
- Python `3.10+`
- Python 依赖：

```bash
pip install -r requirements.txt
```

## 安装

本地开发安装（推荐先用独立 profile 验证）：

```bash
dsh plugin --profile demo add ./dsh-plugin-template-batch
dsh --profile demo --dump-config
```

从 GitHub 安装：

```bash
dsh plugin --profile demo add github:shanqiiu/dsh-plugin-template-batch
```

> `desktop` profile 由 Electron 管理，npm CLI 的 `dsh plugin` 会拒绝直接操作；请在 DSH Desktop 的插件管理中安装/启用。

插件通过 `cordis.patch.yml` 插入 `template-batch` 行。可在 profile 的 `cordis.patch.yml` 中按 id 覆盖配置：

```yaml
- id: template-batch
  name: dsh-plugin-template-batch
  config:
    pythonPath: python
    defaultSourceRoot: D:/workspace/code/dcy/new/文件库模板
    defaultOutputRoot: D:/workspace/code/dcy/new/文件库生成样例
    timeoutMs: 3600000
```

| 配置项 | 默认值 | 说明 |
|---|---|---|
| `pythonPath` | Windows `python`，其他 `python3` | Python 可执行文件 |
| `defaultSourceRoot` | 空 | 模板源目录；也可由工具参数传入 |
| `defaultOutputRoot` | 空 | 输出目录；缺省为 `<cwd>/template-batch-output` |
| `timeoutMs` | `3600000` | 单次 Python 子进程超时（毫秒） |

## 工具：`template_batch_generate`

在 DSH 会话中由模型调用，也可以用 PTC `await tools.template_batch_generate({...})`。

参数：

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `mode` | `configured` \| `auto` | 是 | `configured` 运行 `generate.py`；`auto` 运行 `auto_office.py` |
| `sourceRoot` | string | 否 | 模板源目录，默认取插件配置或 `ATF_TEMPLATE_SOURCE_ROOT` |
| `outputRoot` | string | 否 | 输出目录，默认取插件配置、`ATF_TEMPLATE_OUTPUT_ROOT` 或 `./template-batch-output` |
| `refreshLlm` | boolean | 否 | configured 模式忽略缓存，重新调用 LLM |
| `only` | string | 否 | configured 模式逗号分隔的 `slug` 或 `category/slug` |
| `folder` | string | 否 | auto 模式按源路径子串过滤 |
| `jobs` | integer | 否 | auto 模式并行线程数 |
| `limit` | integer | 否 | auto 模式最多处理模板数 |
| `planOnly` | boolean | 否 | auto 模式仅推断映射并写 `_plans.json` |

返回规范 JSON：`ok`、`mode`、`exitCode`、`sourceRoot`、`outputRoot`、`indexPath`、`summary`、`stdout`、`stderr`，失败时附带 `error`。

## 模板源目录结构

模板不随插件分发，需要用户提供源目录：

```text
<sourceRoot>/
  登记表模板/...
  体检表模板/...                 # 由 templates.py 的 source 字段引用
  报告单模板/...
  excel表格模板大全/办公excel表格模板大全/
    02-人事行政表格/
    04-财务管理表格/
    07-会议管理表格/
    12-档案管理表格/
    13-各种通知书单/
```

生成产物写入 `<outputRoot>/<category>/<slug>/` 或 `<outputRoot>/办公自动/<folder>/<slug>/`，包含 `template.*`、`records.json`、`mapping.json`、`data.xlsx`、`output/`、`report.json`；汇总在 `index.json`。

## LLM 配置

数据构造/修复/审查通过 OpenAI 兼容接口调用，不读取任何仓库外路径或密钥文件。使用环境变量或 `ATF_LLM_CONFIG` 指向的 JSON 文件：

```bash
export ATF_LLM_BASE_URL=https://api.deepseek.com/v1
export ATF_LLM_API_KEY=sk-...
export ATF_LLM_MODEL=deepseek-chat
# 可选
export ATF_LLM_TIMEOUT=300
export ATF_LLM_MAX_TOKENS=32768
```

- 也接受 `OPENAI_BASE_URL` / `OPENAI_API_KEY` / `OPENAI_MODEL`；仅设置 `DEEPSEEK_API_KEY` 时默认 base URL 为 `https://api.deepseek.com/v1`。
- `ATF_LLM_CONFIG` 可指向 JSON：`{"base_url":"...","api_key":"...","model":"..."}`（或放在 `llm` 字段下）。
- `refreshLlm=false` 且已有 `records.json` 时不调用 LLM；`planOnly=true` 也不调用 LLM。
- 不要把真实密钥写入模板、`records.json` 或提交到仓库。

## 安全与限制

- 插件在 DSH Host 侧启动 Python 子进程，具有当前用户权限，不受 shell 沙箱约束；请只对可信模板和受控输出目录使用。
- `auto` 模式的字段语义/业务规则由表头自动推断，复杂排版（竖排、多级合并标签）可能只映射部分字段，建议人工抽检。
- `.xls` / `.doc` 旧二进制格式、含图表/图片/VBA/外部链接的模板不在自动处理范围内。
- 模板源目录可能很大，插件包本身不包含任何模板文件，也不包含生成的样例数据。
- LLM 请求会将模板字段说明与业务规则发送到你配置的模型服务；请遵守所在环境的数据合规要求。

## 开发

```bash
npm run check          # node --check + python py_compile
python -m unittest discover -s tests -p "test_*.py" -v
```

测试不调用模型；`auto_office` 推断测试使用临时生成的 xlsx fixture。

## 许可证

MIT

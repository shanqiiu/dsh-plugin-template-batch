# dsh-plugin-template-batch

DeepSeek Harness（DSH）插件：从任意领域的中文 Office 模板批量生成带数据的 `docx` / `xlsx` 文件。

每个模板先由 LLM 自动分析领域（domain）、用途、字段语义、场景、业务规则和可机器校验的约束，冻结为 `domain_profile.json`；随后 LLM 按领域 profile 构造记录，经过硬校验、独立审查和修复循环后缓存为 `records.json`，最终确定性渲染。重复运行输出字节一致，不重复调用模型。

## 任意领域自动适配

### 1. auto 模式：从任意 `.xlsx` 模板自动适配

`auto_office.py` 会递归扫描 `sourceRoot` 下任意目录的简单 `.xlsx` 模板（单工作表、无图表/图片/VBA/外部链接/透视表，默认可配置的行列/合并/公式上限），按以下顺序处理：

1. 推断布局：表头行、数据行、列字段、公式列，或表单标签与填写单元格；
2. **LLM 领域分析**：结合模板标题、字段标签、样例值、布局结构和启发式提示，输出：
   - `domain`、`purpose`、`review_focus`
   - `field_hints`（每个字段的含义/格式/范围/关系）
   - `scenario`、`rules`
   - `constraints`（可被程序确定性校验的硬约束）
3. 将领域 profile 合并进模板规则，生成/审查 prompt 自动使用该领域语境（不再固定“企业办公”）；
4. LLM 生成记录 → 硬校验（字段 + 领域 constraints）→ 独立审查 → 修复（最多 3 次）；
5. 冻结 `domain_profile.json` 和 `records.json`，确定性渲染模板并生成 `report.json`、`data.xlsx`。

领域分析结果按模板上下文哈希缓存；模板变化或使用 `refreshLlm` 时重新分析。可在 `_plans.json` 中先预览布局推断（`planOnly`，不调用模型）。

### 2. configured 模式：已登记模板 / 任意 docx、xlsx 映射

`generate.py` 处理在 `templates.py` / `office_templates*.py` 中登记的模板（已有医疗体检 9 个、企业办公 16 个）：

- 已有 `data_rules`/`SLUG_RULES` 的模板沿用原规则；
- 没有 `data_rules` 的模板会自动走上面的 LLM 领域分析，补齐领域、字段说明、场景、规则和 constraints；
- `autoDomain=true`（CLI `--auto-domain`）可强制对所有选中模板重新做 LLM 领域分析；
- 支持任意领域的 `.docx` / `.xlsx` 模板映射（`ops` / `row_ops`），领域 prompt 和校验自动适配；复杂版式只需提供字段映射。

### 3. 领域无关的硬约束

`constraint_engine.py` 不执行任意代码，支持以下约束类型（LLM 产出后先做白名单与字段校验）：

| type | 示例 | 说明 |
|---|---|---|
| `required` | `{"type":"required","fields":["a","b"]}` | 必填非空 |
| `range` | `{"type":"range","field":"score","min":0,"max":100}` | 数值范围 |
| `enum` | `{"type":"enum","field":"status","values":["正常","异常"]}` | 枚举值 |
| `unique` | `{"type":"unique","fields":["student_no"]}` | 跨记录不重复 |
| `regex` | `{"type":"regex","field":"code","pattern":"^S\\d{4}$"}` | 整串正则匹配 |
| `formula` | `{"type":"formula","target":"total","expr":"chinese + math","tolerance":0.01}` | 等式/公式，仅支持字段、数字、`+ - * /` 和括号 |
| `sum` | `{"type":"sum","target":"total","fields":["a","b"],"tolerance":0.01}` | 求和 |
| `ratio` | `{"type":"ratio","target":"rate","numerator":"a","denominator":"b","tolerance":0.01}` | 比值 |
| `date_order` | `{"type":"date_order","earlier":"start_date","later":"end_date"}` | 日期先后 |
| `count` | `{"type":"count","field":"result","equals":"异常","min":1,"max":3}` | 场景覆盖数量 |

模板存在 LLM domain profile 时，`validate_records` 跳过医疗/中文手机号等旧模板专属假设，使用通用字段完整性 + profile constraints + 模板自身 validator（如有）。

## 环境要求

- DSH `0.2.2-rc.5`（声明范围 `>=0.2.2-rc.5 <0.3.0`）
- Node.js `>= 24`
- Python `3.10+`
- Python 依赖：

```bash
pip install -r requirements.txt
```

## 安装

本地安装（先用独立 profile 验证）：

```bash
dsh plugin --profile demo add ./dsh-plugin-template-batch
dsh --profile demo --dump-config
```

从 GitHub 安装：

```bash
dsh plugin --profile demo add github:shanqiiu/dsh-plugin-template-batch
```

> `desktop` profile 由 Electron 管理，npm CLI 的 `dsh plugin` 会拒绝直接操作；请在 DSH Desktop 插件管理中安装/启用。

插件通过 `cordis.patch.yml` 插入 `template-batch` 行。可在 profile 的 `cordis.patch.yml` 按 id 覆盖配置：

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

| 参数 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `mode` | `configured` \| `auto` | 是 | `configured` 运行 `generate.py`；`auto` 运行 `auto_office.py` |
| `sourceRoot` | string | 否 | 模板源目录，默认取插件配置或 `ATF_TEMPLATE_SOURCE_ROOT` |
| `outputRoot` | string | 否 | 输出目录，默认取插件配置、`ATF_TEMPLATE_OUTPUT_ROOT` 或 `./template-batch-output` |
| `refreshLlm` | boolean | 否 | 忽略 domain/records 缓存，重新调用 LLM（两种模式） |
| `autoDomain` | boolean | 否 | configured 模式：强制 LLM 分析所有选中模板的领域并覆盖领域规则 |
| `only` | string | 否 | configured 模式逗号分隔的 `slug` 或 `category/slug` |
| `folder` | string | 否 | auto 模式按源路径子串过滤 |
| `jobs` | integer | 否 | auto 模式并行线程数 |
| `limit` | integer | 否 | auto 模式最多处理模板数 |
| `planOnly` | boolean | 否 | auto 模式：只推断布局并写 `_plans.json`，不调用 LLM、不渲染 |

返回规范 JSON：`ok`、`mode`、`exitCode`、`sourceRoot`、`outputRoot`、`indexPath`、`summary`、`stdout`、`stderr`，失败时附带 `error`。

## 命令行直接使用

```bash
# auto 模式：先只推断布局
python py/auto_office.py --source-root <模板目录> --output-root <输出目录> --plan-only
# auto 模式：生成（自动领域分析 + 数据生成 + 校验 + 渲染）
python py/auto_office.py --source-root <模板目录> --output-root <输出目录> --jobs 4
# 强制重新分析领域与数据
python py/auto_office.py --source-root <模板目录> --output-root <输出目录> --refresh-llm

# configured 模式
python py/generate.py --source-root <模板目录> --output-root <输出目录> --only 检验报告单
python py/generate.py --source-root <模板目录> --output-root <输出目录> --auto-domain
```

`auto_office.py` 还支持 `--max-rows`、`--max-cols`、`--max-merges`、`--max-formulas` 调整结构筛选上限。

## 输出结构

```text
<outputRoot>/
  index.json                         # configured 汇总
  <category>/<slug>/                 # configured 模板
    template.docx|xlsx
    domain_profile.json              # 无内置规则时由 LLM 生成
    records.json
    mapping.json
    data.xlsx
    output/
    report.json
  自动生成/
    _plans.json                      # auto 布局推断/失败清单
    index.json                       # auto 汇总（含 by_domain）
    <相对父目录>/<slug>/             # auto 模板，保留 sourceRoot 下的相对目录
      template.xlsx
      domain_profile.json            # 自动领域分析结果（domain/purpose/rules/constraints）
      records.json
      mapping.json
      data.xlsx
      output/
      report.json
```

## LLM 配置

使用 OpenAI 兼容接口，不读取任何仓库外路径或密钥文件。环境变量或 `ATF_LLM_CONFIG` 指向的 JSON 文件：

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
- `refreshLlm=false` 且已有 `domain_profile.json` / `records.json` 缓存时不调用 LLM；`planOnly=true` 也不调用 LLM。
- 不要把真实密钥写入模板、`records.json` 或提交到仓库。

## 安全与限制

- 插件在 DSH Host 侧启动 Python 子进程，具有当前用户权限，不受 shell 沙箱约束；请只对可信模板和受控输出目录使用。
- 领域分析由 LLM 完成，可能判断偏差；`domain_profile.json` 可供人工检查/修改，`review_focus` 和 `constraints` 只作为辅助，不替代人工抽检。
- `auto` 的结构自动推断目前只覆盖简单单工作表 `.xlsx`；复杂模板、多工作表、图表/图片/VBA，以及 `.docx` 需要 configured 映射（`ops`/`row_ops`），但同样可以自动做领域分析和约束校验。
- `.xls` / `.doc` 旧二进制格式不支持。
- 模板源目录可能很大，插件包本身不包含任何模板文件，也不包含生成的样例数据。
- LLM 请求会将模板字段说明、样例值和业务规则发送到你配置的模型服务；请遵守所在环境的数据合规要求。

## 开发

```bash
npm run check          # node --check + python compileall
python -m unittest discover -s tests -p "test_*.py" -v
```

测试不调用真实模型；端到端测试使用本地假 OpenAI HTTP 服务验证任意领域（教育成绩）的自动分析、约束校验、渲染和缓存。

## 许可证

MIT

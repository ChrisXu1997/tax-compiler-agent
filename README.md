# TaxCompiler-Agent · 企业申报工作台

[![GitHub Release](https://img.shields.io/github/v/release/ChrisXu1997/tax-compiler-agent)](https://github.com/ChrisXu1997/tax-compiler-agent/releases/latest)
[![License](https://img.shields.io/github/license/ChrisXu1997/tax-compiler-agent)](LICENSE)
[![CI](https://github.com/ChrisXu1997/tax-compiler-agent/actions/workflows/ci.yml/badge.svg)](https://github.com/ChrisXu1997/tax-compiler-agent/actions/workflows/ci.yml)

把已申报税表、同期账表、会计笔记和本期账表一起导入，生成 **Excel 税表草稿、复核底稿和模型审阅记录**。下期只需补充新资料。工作台面向单个企业、单台电脑使用，最终申报由财务人员复核后自行提交。本项目以 Apache-2.0 协议开源，欢迎[参与贡献](CONTRIBUTING.md)。

**[下载 Windows 64 位解压版](https://github.com/ChrisXu1997/tax-compiler-agent/releases/latest/download/TaxCompiler-Windows-x64.zip)** · [版本说明与 SHA-256](https://github.com/ChrisXu1997/tax-compiler-agent/releases/latest) · [账表格式](docs/REFERENCE.md#支持的输入) · [支持的正式表式](docs/REFERENCE.md#正式表单覆盖) · [路线图](ROADMAP.md) · [参与贡献](CONTRIBUTING.md) · [社区讨论](https://github.com/ChrisXu1997/tax-compiler-agent/discussions)

运行包自带 Python 和依赖。**出表需要企业获准使用的模型服务、模型名称和 API Key**，密钥由使用方提供。原始文件留在电脑上，模型服务会收到候选公式、栏位、科目名称、历史期间和回测摘要。请先确认企业的数据外发要求。

想在导入真实资料前先体验流程，可下载[合成数据体验包](https://github.com/ChrisXu1997/tax-compiler-agent/releases/latest/download/TaxCompiler-Demo-Data.zip)，配合解压版直接走一次「导入并生成草稿」。体验同样会调用你配置的模型服务并产生少量费用。

## Windows 首次使用

1. 下载 `TaxCompiler-Windows-x64.zip`，右键选择「全部解压」。建议放到可写的本地短路径，例如 `D:\TaxCompiler`，并为每家企业使用独立目录。GitHub 的 `Source code` 压缩包仅含源码。
2. 打开解压目录，双击 **`start.cmd`**，保持命令行窗口开启。若浏览器未自动打开，访问 [http://127.0.0.1:8510](http://127.0.0.1:8510)。退出时回到命令行窗口按 `Ctrl+C`，按提示结束。
3. 在左侧填写服务地址、模型名称和 API Key，点击 **验证并启用**。看到「会话已验证」后即可导入。本次密钥只保留在当前会话。长期使用可按下方说明配置 `.env`。
4. 在「申报资料」选择文件或拖入 ZIP，点击 **导入并生成草稿**。核对所属期、提示和空白栏位，再点 **下载全部草稿与复核资料**。请在刷新或关闭页面前保存下载包。

![工作台初始界面，左侧配置模型，右侧导入企业资料](docs/workbench.png)

## 第一次要准备哪些文件

以生成 2026 年第一季度草稿为例，假设企业按季度申报。

| 资料 | 示例 | 要点 |
| --- | --- | --- |
| 已申报税表 | 2025Q1 至 2025Q4 | 每个税种至少 4 期，系统最多使用最近 12 期。请保留所属期、栏次和金额 |
| 对应账表 | 2025Q1 至 2025Q4 | 从套账导出科目余额表。标准税种也可用单体利润表。保留科目编码及本期借贷发生额 |
| 待生成期间账表 | 2026Q1 | 提供本期账表，暂不导入该期已申报税表。按月合成季度时需完整三个月 |
| 会计习惯，可选 | `会计口径.txt` | UTF-8 的 TXT 或 Markdown，每行一条。每批最多 8 份，共 128 KiB |

可以分批补齐或混合导入 XLSX、XLS、CSV、TSV、JSON 和已适配的文字层 PDF。每个文件最多 10 MiB。ZIP 最多 128 个条目、解压总量最多 64 MiB。请先将扫描件和财务软件数据库备份导出为支持的表格。金额单位为元，保留至多两位小数，明确区分空白与零。

**首次验收建议**　在独立目录用一期已有结果的真实业务做对照。先留出这一期的申报表，仅导入此前至少 4 期历史和留出期账表。逐栏比较实际申报与草稿，检查预警、未覆盖项和政策变化，再决定是否用于日常业务。不要把验收资料混入正式目录。

## 历史学习与每期复核

- **取数规则**　程序先在本地按税种和所属期验证候选公式，模型审阅候选，本机用十进制金额复算。标准税表优先复用仍通过回测的既有规则。笔记可单独写一行 `服务等销售额 取科目 6001.02`，用来区分符合历史的直接取数候选。普通说明作为复核线索。默认只在本机检索笔记，逐次勾选后才向模型发送命中片段。
- **核对差异**　检查新增科目、金额变化和留空原因。标准草稿可登记复核金额、修改原因并选「仅当期」或「长期建议」。复核意见保留备查，不直接改写已报金额。下载包中的 `模型审阅记录.json` 可追溯模型名、时间、提示词摘要值和逐栏判断。
- **下期使用**　正式申报后导入真实已申报表，系统就会将该期作为历史资料，不再为其出草稿。后续只需补充新账表。请勿把草稿或底稿回传为已申报事实。相同明细可以重复导入，金额冲突会停止本批保存。

### 增值税、印花税与其他税种

增值税与印花税按[已适配的表单和栏次](docs/REFERENCE.md#正式表单覆盖)处理。其他税种可整理成单工作表 Excel 或 UTF-8 CSV，每期每栏一行。以下为格式示例，栏位编码请存为文本，可在最后追加「纳税人识别号」。

```csv
期间,税种,栏位编码,栏位名称,申报金额
2025Q1,房产税,001,应纳房产税,1200.00
2025Q2,房产税,001,应纳房产税,1300.00
2025Q3,房产税,001,应纳房产税,1100.00
2025Q4,房产税,001,应纳房产税,1450.00
```

通用税表需要单期科目余额表，季报可由完整的三个月合成。当前可学习单科目借方或贷方发生额、发生额乘以固定比例。历史样本须至少有三种金额且三期非零，比例须通过留一回测。无稳定匹配、取数有歧义或来源缺失时，相应金额留空并说明原因。通用工作簿包含逐期对照，复杂优惠、阶梯税率和专用官方表式仍需人工核验或单独适配。所有输出均供复核，程序不会提交申报。

## 企业部署与备份

### 固定模型服务

在 `app.py` 同级目录复制 `.env.example` 并改名为 `.env`，保存为 UTF-8。填入服务商提供的实际值。以下地址以 OpenAI 为例，其他服务请换成对应的接口根地址。

```dotenv
OPENAI_BASE_URL=https://api.openai.com/v1
MODEL_NAME=填写模型标识
OPENAI_API_KEY=填写企业密钥
```

重启后侧栏显示「部署已配置」，点击 **验证服务连接**。进程环境变量优先于 `.env`。验证只发送合成栏位，生成时按税种分批请求，验证和生成都可能计费。刷新只显示资料概况，重新生成会再次调用模型。

服务必须支持 OpenAI Chat Completions、`temperature=0` 和严格 `json_schema`。远程地址要求 HTTPS，本机回环地址允许 HTTP。客户端不使用系统代理，不跟随重定向。连接超时 5 秒，读写超时 45 秒，单次请求最多重试一次。连接验证只检查基础兼容性。

### 保护历史资料

- 默认工作区为「默认企业」。需要指定名称时，在 PowerShell 中先执行 `$env:TAX_COMPANY = '企业名称'`，再从同一窗口执行 `.\start.cmd`。此项只读取进程环境变量。每次启动沿用同一名称和目录。
- 企业账表、规则、申报记录、笔记及复核意见保存在 `data/workspaces/<工作区标识>/memory.json`，上限 64 MiB。资料与 `.env` 在本机明文保存。限制目录权限并妥善保管导出包，勿提交到 GitHub。请核对导出表头并补填缺少的身份信息。
- 升级前先停止服务，备份整个 `data/workspaces` 和模型配置。解压新版到新目录，恢复备份和工作区名称，启动并核对记录数。回退时使用旧版和与之配套的备份。
- 仅限本机使用。应用依赖操作系统账户权限，未提供多人登录、角色权限或加密存储。请勿直接开放给局域网或公网。

## 常见问题

| 现象 | 处理方法 |
| --- | --- |
| 双击后打不开 | 先完整解压并确认存在 `runtime\python.exe`。检查 8510 端口是否被占用和目录写权限 |
| 验证失败或生成中止 | 确认接口地址、密钥权限、模型名与结构化输出支持。服务拒绝、响应截断或返回无效候选时，本批不会保存 |
| 资料已保存但没有草稿 | 核对至少 4 期历史与账表是否配对，以及本期是否已导入实报。缺少可验证候选的税种会暂停 |
| 部分金额为空 | 查看底稿中的来源、预警和候选歧义。检查本期科目、账表口径及政策是否变化，勿直接补零 |
| 更换电脑后历史为空 | 停止服务，核对 `data/workspaces` 是否完整恢复，以及 `TAX_COMPANY` 名称是否一致 |

## 参与贡献

项目以开源方式维护，欢迎三类角色参与，详见[贡献指南](CONTRIBUTING.md)。

- **会计与税务人员（无需编程）**　通过[表样适配请求](https://github.com/ChrisXu1997/tax-compiler-agent/issues/new?template=tax-form-adapter.yml)分享税种栏次、申报口径和企业实际场景，或[提交问题](https://github.com/ChrisXu1997/tax-compiler-agent/issues/new/choose)。一线业务经验是本项目最重要的输入。
- **开发者**　领取带 `good first issue` / `help wanted` 标签的[任务](https://github.com/ChrisXu1997/tax-compiler-agent/issues)，或按[路线图](ROADMAP.md)认领方向，按贡献指南的测试要求提交 PR。
- **企业用户**　在独立目录用本企业历史数据验收，把对照结果与改进建议反馈到[讨论区](https://github.com/ChrisXu1997/tax-compiler-agent/discussions)。

公开渠道请勿粘贴真实企业账表、纳税人识别号或密钥；举例请使用[合成体验数据包](https://github.com/ChrisXu1997/tax-compiler-agent/releases/latest/download/TaxCompiler-Demo-Data.zip)或脱敏样例。交流规范见[行为准则](CODE_OF_CONDUCT.md)。

## 开源协议

本项目以 [Apache-2.0](LICENSE) 协议开源：允许商业使用、修改与分发，需保留版权与许可声明。提交到本仓库的贡献默认按同一协议授权，协议本身不提供任何担保。

程序输出均为待复核草稿，不构成税务意见，请由财务人员结合企业实际与最新政策复核。

## 源码部署

在仓库根目录使用 PowerShell 和 Python 3.12。下列命令适用于 Windows x64，依赖版本与发行包一致。其他平台可用 `requirements.txt` 安装兼容依赖，需自行验证平台兼容性。

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --require-hashes -r windows.lock
.\.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501
```

源码版访问 [http://127.0.0.1:8501](http://127.0.0.1:8501)。开发控制台、命令行、离线回放、盲测和非标表头映射见[开发参考](docs/REFERENCE.md)。正式工作台与开发工具使用独立资料目录。

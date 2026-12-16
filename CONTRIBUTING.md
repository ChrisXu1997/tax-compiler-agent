# 贡献指南

感谢你考虑为 TaxCompiler-Agent 做贡献。这个项目服务一线财务人员，任何形式的参与都有价值：报告问题、适配新表样、改进文档或直接写代码。

## 参与方式

| 你是谁 | 推荐入口 |
| --- | --- |
| 会计 / 税务人员 | [表样适配请求](https://github.com/ChrisXu1997/tax-compiler-agent/issues/new?template=tax-form-adapter.yml) —— 分享你所在税种的申报表栏次与口径；[问题反馈](https://github.com/ChrisXu1997/tax-compiler-agent/issues/new?template=bug_report.yml) |
| 开发者 | 认领带 [good first issue](https://github.com/ChrisXu1997/tax-compiler-agent/labels/good%20first%20issue) / [help wanted](https://github.com/ChrisXu1997/tax-compiler-agent/labels/help%20wanted) 标签的任务，方向参考[路线图](ROADMAP.md) |
| 企业用户 | 在[讨论区](https://github.com/ChrisXu1997/tax-compiler-agent/discussions)分享验收结果与使用场景 |

提问请到[讨论区](https://github.com/ChrisXu1997/tax-compiler-agent/discussions)；安全漏洞请按[安全策略](SECURITY.md)私下报告。

## 环境准备

需要 Windows x64 与 Python 3.12：

```powershell
git clone https://github.com/ChrisXu1997/tax-compiler-agent.git
cd tax-compiler-agent
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --require-hashes -r windows.lock
```

`windows.lock` 与发行包使用同一组带哈希的依赖。无法使用锁定文件时可改用 `pip install -r requirements.txt`，但提交前请确认全量测试通过。

运行工作台：`.\.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501`

## 测试要求

```powershell
.\.venv\Scripts\python.exe -X utf8 -m unittest discover -s tests -q
```

全量通过（当前 320 项）是合并前提。新行为请先在 `tests/` 写出失败用例再实现（红绿节奏）。若本机临时目录受限，先设置可写的 `TEMP` / `TMP` 再运行。

## 代码结构

- `app.py` —— Streamlit 工作台（申报资料导入、草稿与复核）
- `core/` —— 领域逻辑：资料解析、规则编译、申报工作流、复核与审阅记录
- `mock_data_generator.py` —— 合成资料生成，测试与演示数据的唯一来源
- `tests/` —— 全量单测，不依赖网络与真实模型服务
- `docs/REFERENCE.md` —— 开发参考：控制台、离线回放、盲测与非标表头映射

依赖零新增：引入新依赖需要给出充分理由，并同步更新 `windows.lock` 与 `requirements.txt`。

## 数据安全红线

公开渠道（issue、PR、讨论、截图）**不得出现真实企业数据**：纳税人识别号、真实科目余额、申报金额、API Key 一律脱敏后再提交。示例数据请使用 `mock_data_generator.py` 生成或复用 `tests/fixtures/` 中的合成夹具。违反数据安全的 PR 会被直接关闭。

## 提交与评审

- 一个 PR 只做一件事；提交信息说明动机与影响。
- PR 需通过模板清单与 CI（Windows 全量测试）。
- 评审关注：测试覆盖、金额计算精度（`Decimal`）、错误提示是否面向财务人员。

## 许可

提交到本仓库的贡献默认按 [Apache-2.0](LICENSE) 授权，无需额外协议；如需保留专有权，请先在 issue 中讨论。

行为准则见 [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)。

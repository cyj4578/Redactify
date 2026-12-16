# 数据脱敏工具 v4 / Data Desensitization Tool v4

**本地运行 · 免登录 · 不联网 · 按 Sheet 自选列脱敏**  
**Local · No login · No network · Per-sheet column selection**

![version](https://img.shields.io/badge/version-v4.0.0-blue)
![python](https://img.shields.io/badge/python-3.8%2B-3776AB)
![platform](https://img.shields.io/badge/platform-macOS%20%7C%20Windows-lightgrey)
[![license](https://img.shields.io/badge/license-MIT-green)](LICENSE)

[简体中文](#简体中文) | [English](#english)

---

## 简体中文

### 适用场景

需要把订单、客户名单、预约/就诊记录、优惠券名单、银行/证券账户、物流运单等 Excel/CSV 文件**发给 AI 大模型做数据分析**，
但又担心其中的姓名、手机号、身份证、邮箱、就诊卡号、银行卡号、金融账号、收件信息等用户信息泄露时，可以**先在本地用本工具脱敏**，
再把脱敏后的文件交给 AI。

这个工具刻意保持小而单一：

- **免登录**：不需要账号，不接任何平台，不依赖任何服务；
- **本地化、不联网**：数据只在本机读写，不上传云端，不调用外部 API；
- **轻量化脱敏**：不做数据仓库、不做平台、不做审批流，只做“选文件 → 选列 → 脱敏 → 输出”；
- **自选列**：按 Sheet 展示表头，只处理你勾选的列；未勾选的列原样保留，避免误杀不需要脱敏的字段；
- **没有繁杂多余的功能**：没有登录、用户系统、数据库、仪表盘、云端同步或 AI 调用，减少使用负担。

> 适用边界：本工具用于“资料发出前的脱敏”，不能替代数据库权限控制、访问审计、堡垒机/网关、密钥管理等企业级安全措施。
> 对高敏数据，仍建议配合权限审批和人工复核。

### 功能特点

- **输入具体文件**：支持 `.xlsx`、`.xlsm`、`.xls`、`.csv`、`.tsv`；`.xls` 读取后转成 `.xlsx` 输出。
- **按 Sheet 分组勾选**：每个 Sheet 一个标签页，列出表头字段及其脱敏方式。
- **自由选择字段**：默认勾选自动识别到的敏感列；普通列、员工列可手动勾选或取消。
- **金融字段**：银行卡号用 13–19 位数字 + Luhn 校验自动识别；银行、证券、基金、期货、支付等账号通过表头识别。
- **物流字段**：运单号、收件人/寄件人、收件电话/地址、车牌号、司机姓名/电话等。
- **字段级掩码**：
  - 手机号隐藏中间 4 位；
  - 身份证隐藏后 8 位；
  - 邮箱隐藏 `@` 前用户名最后 4 位；
  - 姓名 / 就诊卡号 / ID / 地址 / 银行卡 / 金融账号 / 物流单号 / 车牌号 / 其他字段用编号 token。
- **同源保持**：同一原值得到同一 token；同一客户的多行、跨 Sheet 仍可关联。
- **预演模式**：先看将替换多少次，不写文件。
- **报告**：输出每个 Sheet 选中的字段、替换次数、回退 token、token 复用等。
- **图形界面 + 命令行**：`gui.py` 面向日常使用，`desensitize_generic.py` 支持脚本/自动化。
- **预编译包**：macOS 通用 `.app`（Intel + Apple 芯片）和 Windows 免安装文件夹。

### 推荐工作流

```text
本地选择文件 → 按 Sheet 勾选需要脱敏的列 → 预演（可选） → 开始脱敏
             → 得到 文件名_脱敏.xlsx → 再发给 AI 做数据分析
```

### 掩码规则

| 字段类型 | 处理方式 | 示例 |
|---|---|---|
| 手机号 | 保留前 3 后 4，中间 4 位替换为 `****` | `13800138001` → `138****8001` |
| 身份证 | 保留前 10 位，后 8 位替换为 `********` | `110101199001011237` → `1101011990********` |
| 邮箱 | 保留 `@` 和域名，`@` 前最后 4 位替换为 `****` | `zhangsan@example.com` → `zhan****@example.com` |
| 姓名 / 就诊卡号 / ID / 地址 / 银行卡 / 金融账号 / 物流单号 / 车牌号 / 通用 | 同值同编号 token | `张三` → `[姓名_1]` |

未勾选的字段保持原样。

V4 的金融/物流规则：

- 银行卡：13–19 位数字（可含空格/短横线）+ Luhn 校验；表头含“银行卡/储蓄卡/信用卡/借记卡”时也会识别。
- 金融账号：证券、基金、期货、支付、银行账号、收款/付款/贷款/还款账号，以及以“账号/账户”结尾的通用账号列。
- 物流：运单号 / 快递单号 / 物流单号、收件人 / 寄件人、收件电话 / 地址、车牌号、司机姓名 / 电话等。

完整的字段关键词、正则和格式转换规则见 [docs/V4_FIELDS.md](docs/V4_FIELDS.md)。

> 部分隐藏会保留格式和可读性，但不同原值可能产生相同掩码（例如身份证前 10 位相同）。
> 如果需要严格区分个体，请同时使用姓名 / ID / 卡号 token。

### 快速开始

#### 使用预编译包

预编译包不放进 Git 仓库（避免仓库包含几十 MB 的运行时和二进制）。发布后请从 **GitHub Releases** 下载：

- macOS：通用 `.app`，Apple 芯片与 Intel 均可运行，最低 macOS 11；
- Windows：免安装文件夹（自带 Python 运行时和界面，不是单文件 `.exe`），解压后双击 `启动数据脱敏工具.bat`。
- v4.0.0 的 Release 附件：`Redactify-v4.0.0-Mac-Win.zip`（约 39 MB）。

macOS 首次打开如被 Gatekeeper 拦截：右键 App → 打开，或到“系统设置 → 隐私与安全性 → 仍要打开”。

#### 从源码运行

要求 Python 3.8+：

```bash
python3 -m pip install -r requirements.txt
python3 gui.py
```

也可以直接使用命令行：

```bash
python3 desensitize_generic.py sample_data/示例多Sheet.xlsx -o out
```

- 输出文件：`out/示例多Sheet_脱敏.xlsx`
- 报告：`out/示例多Sheet_脱敏_报告.json`
- 命令行文件模式默认勾选自动识别到的敏感列；要在每个 Sheet 精细勾选字段，请用图形界面。

### 图形界面怎么用

1. 点击“选择文件…”，选一个 `.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv` 文件。
2. 下方按 Sheet 出现标签页，列出每个表头字段。
3. 勾选/取消要脱敏的字段：
   - 自动识别到的敏感列默认勾选；
   - 员工列（列名含 `邀请人 / 推荐人 / 咨询人 / 陪诊人 / 员工`）默认不勾选，可手动勾选；
   - 普通列默认不勾选，可手动勾选为“整格编号替换”。
4. 每个 Sheet 顶部提供“全选敏感列 / 全选所有列 / 全部不选”。
5. 选择输出文件夹，点“开始脱敏”；也可以先点“预演（不写文件）”。

输出文件名通常为 `原文件名_脱敏.扩展名`（`.xls` 输入统一输出 `.xlsx`）；报告为 `原文件名_脱敏_报告.json`。原文件不修改。

### 命令行

```bash
# 按自动识别到的敏感列脱敏一个文件
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹

# .xls 输入也可以，输出会自动转成 .xlsx
python3 desensitize_generic.py 示例金融物流.xls -o 输出文件夹

# 只预演，不写文件
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --dry-run

# 按表头排除某些列
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --exclude-cols 用户ID,预约人

# 生成含原值的对照表（敏感，慎用）
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --keep-mapping
```

输入文件（`.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv`）时使用 v4 文件模式；输入目录仍兼容旧的批量模式：

```bash
python3 desensitize_generic.py 输入目录 -o 输出目录
```

旧的目录模式会自动识别敏感列并跳过员工列，不使用手工勾选；新格式建议使用文件模式。

### 示例数据

`sample_data/` 下均为**纯假数据**，不含任何真实客户信息：

| 文件 | 内容 |
|---|---|
| `示例订单.xlsx` | 单 Sheet 订单表：用户ID、姓名、身份证、诊疗卡号、手机号、邮箱、预约人、员工邀请人 |
| `示例优惠券.xlsx` | 单 Sheet 优惠券领取表：客户姓名、客户卡号、手机号、邮箱 |
| `示例多Sheet.xlsx` | 含“订单”“优惠券”两个 Sheet，适合验证按 Sheet 分组与跨表同源 |
| `示例金融物流.xlsx` | 物流字段 + 金融账号字段：运单号、收件信息、车牌号、银行卡、证券/基金/期货/支付账号 |
| `示例金融物流.xls` | 旧版 `.xls` 样例，验证读取后转为 `.xlsx` 输出 |

示例输出：

```text
13800138001        → 138****8001
110101199001011237 → 1101011990********
zhangsan@example.com → zhan****@example.com
张三                → [姓名_1]
```

### 项目结构

```text
data-desensitize-tool/
├── README.md
├── CHANGELOG.md
├── LICENSE
├── requirements.txt
├── desensitize_generic.py   # 核心逻辑 + 命令行
├── gui.py                   # Tkinter 图形界面
├── .github/workflows/       # GitHub Actions 测试
├── sample_data/             # 假数据样例
├── docs/
│   ├── BUILD.md             # 构建与打包说明
│   ├── V4_FIELDS.md         # V4 字段与格式支持说明
│   └── RELEASE_v4.0.0.md    # 发布说明 / 发布资产清单
├── packaging/
│   └── windows/             # Windows 免安装包的启动批处理
└── tests/
    ├── test_smoke.py        # 基础冒烟测试
    └── test_v4.py           # 金融/物流字段与 xls/xlsm/tsv 测试
```

### 构建与发布

构建细节见 [docs/BUILD.md](docs/BUILD.md)，v4 发布说明见 [docs/RELEASE_v4.0.0.md](docs/RELEASE_v4.0.0.md)。

构建产物（`.app`、Windows 便携目录、交付 zip）**不会提交到 Git**，应作为 GitHub Release 附件上传。
`.gitignore` 已忽略构建产物、运行输出和敏感对照表。

### 测试

```bash
python3 -m unittest discover -s tests -v
```

测试会用 `示例多Sheet.xlsx`、`示例金融物流.xlsx` 和 `示例金融物流.xls` 验证：
多 Sheet 读取、默认勾选、手机号/身份证/邮箱/银行卡/金融账号/物流字段掩码、员工列保持、
跨表 token 同源、手动取消字段、`.xls` 转 `.xlsx`、`.xlsm` 宏保留路径、`.tsv` 往返等。
`.github/workflows/tests.yml` 会在 push / pull request 时自动运行同样的测试。

### 数据安全与使用边界

- 工具**运行时不联网**，数据只在本机读取和写出。
- 原文件不修改；默认只生成副本。
- “生成对照表”会写出**含原值**的敏感文件，默认关闭；如开启请隔离保存。
- 本工具解决的是“副本外流前的数据脱敏”，**不能替代**数据库访问控制、权限审计、堡垒机/网关、密钥管理。
- 不要在 Issue、PR、截图或测试数据中放入真实个人信息；使用 `sample_data/` 或自造假数据。
- `sample_data/` 全部为假数据，不代表任何真实业务。

### 已知限制

- 支持 `.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv`；不支持 `.xlsb`、`.ods` 和加密工作簿。
- `.xls` 的读取结果统一输出为 `.xlsx`；`.xls` 中的格式、图片、图表、公式不会保留，公式按缓存值写入。
- `.xlsm` 通过 `keep_vba` 尽量保留宏；复杂工作簿仍可能丢失部分图表、图片或格式。
- 公式单元格会跳过（保留公式），不参与脱敏；`.xls` 输入没有公式文本可保留。
- 仅建议处理纯数据表；含图片、图表、宏的复杂工作簿，保存时可能丢失部分元素。
- 手机号 / 身份证 / 邮箱是部分隐藏，不同原值可能显示为相同结果；需要唯一性时配合 token 字段使用。
- token 仅在本次运行内稳定；跨批次、跨月保持一致需要另加固定密钥哈希或持久化映射表。
- 字段类型识别基于表头关键词和值模式（默认样本的 60% 规则）；银行卡额外做 Luhn 校验；识别结果可以在界面里手动调整。
- `.xls` 里的银行卡号如果被 Excel 存成数值，可能已经发生精度损失；建议源文件使用文本格式。

### 版本与许可证

- 当前版本：`v4.0.0`，变更见 [CHANGELOG.md](CHANGELOG.md)。
- 本仓库采用 [MIT License](LICENSE)。

---

## English

### Use case

You need to send spreadsheets — order lists, customer lists, appointment/visit records, coupon lists,
financial accounts, logistics waybills, etc. — to **an AI / LLM for data analysis**, but you are worried
about leaking names, phone numbers, ID-card numbers, email addresses, medical-card numbers, bank cards,
financial account numbers, delivery addresses, or other personal information.

Use this tool to mask the file **locally first**, then send the masked copy to the AI.

The tool is intentionally small and single-purpose:

- **No login**: no account, no platform, no service dependency;
- **Local and offline**: data is read and written only on your machine — no uploads, no cloud, no external API calls;
- **Lightweight masking**: no data warehouse, no platform, no approval workflow — only
  “choose file → choose columns → mask → export”;
- **Manual column selection**: headers are listed per sheet; only ticked columns are processed, and unchecked
  columns stay untouched, avoiding over-masking;
- **No bloated features**: no login/user system, database, dashboard, cloud sync, or AI integration.

> Scope: this tool is for masking copies before sharing. It does **not** replace database access control,
> audit logging, bastion hosts/gateways, or key management. For highly sensitive data, combine it with
> permission review and manual spot checks.

### Features

- **File-level input**: `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`; `.xls` is converted to `.xlsx` on output.
- **Per-sheet tabs**: every sheet lists its header fields and masking method.
- **Flexible selection**: sensitive columns are selected by default; ordinary and employee columns can be toggled.
- **Financial fields**: bank cards are recognized by 13–19 digits + Luhn; bank, securities, fund, futures,
  and payment accounts are recognized by column headers.
- **Logistics fields**: waybill numbers, sender/receiver names, phone numbers/addresses, license plates,
  driver names/phones, and more.
- **Field-level masking**:
  - phone numbers: hide the middle 4 digits;
  - ID-card numbers: hide the last 8 characters;
  - emails: hide the last 4 characters of the local part before `@`;
  - names / medical-card numbers / IDs / addresses / bank cards / financial accounts / waybills /
    license plates / other fields: stable numbered tokens.
- **Same-source consistency**: the same original value gets the same token, across rows and sheets.
- **Dry run**: preview replacement counts without writing a file.
- **Report**: per-sheet selected columns, replacement counts, fallback tokens, token reuse.
- **GUI + CLI**: `gui.py` for daily use; `desensitize_generic.py` for scripting.
- **Prebuilt packages**: macOS universal `.app` (Intel + Apple silicon) and a Windows portable folder.

### Recommended workflow

```text
select a local file → tick columns per sheet → preview (optional) → run masking
                    → 文件名_脱敏.xlsx → send the masked copy to the AI
```

### Masking rules

| Field type | Rule | Example |
|---|---|---|
| Phone | keep first 3 and last 4, replace middle 4 with `****` | `13800138001` → `138****8001` |
| ID card | keep first 10, replace last 8 with `********` | `110101199001011237` → `1101011990********` |
| Email | keep `@` and domain, replace last 4 characters before `@` | `zhangsan@example.com` → `zhan****@example.com` |
| Name / card / ID / address / bank card / financial account / waybill / license plate / generic | same value → same numbered token | `张三` → `[姓名_1]` |

Unchecked columns are left untouched.

V4 financial/logistics rules:

- Bank cards: 13–19 digits (spaces/hyphens allowed) + Luhn validation; headers containing
  `银行卡/储蓄卡/信用卡/借记卡` are also recognized.
- Financial accounts: bank, securities, fund, futures, payment, receiving/paying, loan/repayment accounts,
  plus generic headers ending in `账号/账户`.
- Logistics: waybill / courier / logistics numbers, sender/receiver names, phone numbers/addresses,
  license plates, driver names/phones, etc.

See [docs/V4_FIELDS.md](docs/V4_FIELDS.md) for full header keywords, regex rules, and format-conversion behavior.

> Partial masking preserves format and readability, but different original values may produce the same mask
> (for example, two ID cards with the same first 10 characters). Use token fields when strict uniqueness is needed.

### Quick start

#### Prebuilt packages

Prebuilt packages are not committed to Git (to avoid storing tens of MB of runtime and binaries).
Download them from **GitHub Releases** once published:

- macOS: universal `.app`, runs on Apple silicon and Intel, macOS 11+;
- Windows: no-install portable folder (bundled Python runtime and GUI; not a single `.exe`).
  Unzip and double-click `启动数据脱敏工具.bat`.
- v4.0.0 release asset: `Redactify-v4.0.0-Mac-Win.zip` (about 39 MB).

On first macOS launch, if Gatekeeper blocks the app: right-click the app → Open, or use
System Settings → Privacy & Security → Open Anyway.

#### Run from source

Requires Python 3.8+:

```bash
python3 -m pip install -r requirements.txt
python3 gui.py
```

Or use the CLI:

```bash
python3 desensitize_generic.py sample_data/示例多Sheet.xlsx -o out
```

- Output: `out/示例多Sheet_脱敏.xlsx`
- Report: `out/示例多Sheet_脱敏_报告.json`
- In file mode the CLI selects automatically detected sensitive columns by default; use the GUI for
  per-sheet, per-column selection.

### GUI usage

1. Click “选择文件…” and choose one `.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv` file.
2. Sheet tabs appear below, each listing that sheet's header columns.
3. Tick/untick fields:
   - automatically detected sensitive columns are ticked by default;
   - employee columns (headers containing `邀请人 / 推荐人 / 咨询人 / 陪诊人 / 员工`) are unticked by default and can be ticked;
   - ordinary columns are unticked by default and can be ticked as “whole-cell token replacement”.
4. Each sheet has “全选敏感列 / 全选所有列 / 全部不选” buttons.
5. Choose an output folder and click “开始脱敏”; click “预演（不写文件）” to preview first.

Outputs: `<original name>_脱敏.<ext>` and `<original name>_脱敏_报告.json` (`.xls` input produces
an `.xlsx` output). The original file is not modified.

### CLI

```bash
# Mask one file using automatically detected sensitive columns
python3 desensitize_generic.py order.xlsx -o output_folder

# .xls is supported; output is converted to .xlsx
python3 desensitize_generic.py sample_data/示例金融物流.xls -o output_folder

# Dry run, write nothing
python3 desensitize_generic.py order.xlsx -o output_folder --dry-run

# Exclude selected column headers
python3 desensitize_generic.py order.xlsx -o output_folder --exclude-cols 用户ID,预约人

# Generate an original-value mapping table (sensitive; use with care)
python3 desensitize_generic.py order.xlsx -o output_folder --keep-mapping
```

Passing a file (`.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv`) uses v4 file mode. Passing a directory keeps the legacy batch mode:

```bash
python3 desensitize_generic.py input_dir -o output_dir
```

The legacy directory mode auto-detects sensitive columns and skips employee columns; it does not use manual selection.
Use file mode for the new formats.

### Sample data

Everything under `sample_data/` is **fake data** with no real customer information:

| File | Contents |
|---|---|
| `示例订单.xlsx` | Single-sheet order table: user ID, name, ID card, medical card, phone, email, booker, inviting employee |
| `示例优惠券.xlsx` | Single-sheet coupon list: customer name, customer card, phone, email |
| `示例多Sheet.xlsx` | Two sheets, “订单” and “优惠券”, for per-sheet and cross-sheet token tests |
| `示例金融物流.xlsx` | Logistics + financial columns: waybills, receiver info, license plates, bank cards, securities/fund/futures/payment accounts |
| `示例金融物流.xls` | Legacy `.xls` sample for `.xls` → `.xlsx` conversion |

Example output:

```text
13800138001        → 138****8001
110101199001011237 → 1101011990********
zhangsan@example.com → zhan****@example.com
张三                → [姓名_1]
```

### Project layout

```text
data-desensitize-tool/
├── README.md
├── CHANGELOG.md
├── LICENSE
├── requirements.txt
├── desensitize_generic.py   # core logic + CLI
├── gui.py                   # Tkinter GUI
├── .github/workflows/       # GitHub Actions tests
├── sample_data/             # fake sample data
├── docs/
│   ├── BUILD.md             # build and packaging instructions
│   ├── V4_FIELDS.md         # V4 field and format rules
│   └── RELEASE_v4.0.0.md    # release notes / asset list
├── packaging/
│   └── windows/             # Windows portable launchers
└── tests/
    ├── test_smoke.py        # smoke tests
    └── test_v4.py           # financial/logistics fields and xls/xlsm/tsv tests
```

### Build and release

See [docs/BUILD.md](docs/BUILD.md) for build instructions and [docs/RELEASE_v4.0.0.md](docs/RELEASE_v4.0.0.md)
for v4 release notes.

Build artifacts (`.app`, Windows portable folder, delivery zip) are **not committed to Git**; upload them as
GitHub Release assets. `.gitignore` excludes build outputs, generated files, and sensitive mapping tables.

### Tests

```bash
python3 -m unittest discover -s tests -v
```

The tests use `示例多Sheet.xlsx`, `示例金融物流.xlsx`, and `示例金融物流.xls` to cover multi-sheet reading,
default selection, phone/ID/email/bank-card/financial/logistics masking, employee-column preservation,
cross-sheet token consistency, manual deselection, `.xls` → `.xlsx`, `.xlsm` macro-preserving path,
and `.tsv` round-trips.
`.github/workflows/tests.yml` runs the same tests on push / pull request.

### Security and scope

- The tool **does not make network calls**; data is read and written locally.
- The original file is never modified; masking writes a copy.
- “Generate mapping table” writes a file containing original values; disabled by default.
- This masks copies before sharing; it does **not** replace database access control, audit logging,
  bastion hosts/gateways, or key management.
- Never put real personal data in Issues, PRs, screenshots, or test data. Use `sample_data/` or your own fake data.
- All files under `sample_data/` are fake.

### Known limitations

- Supported: `.xlsx` / `.xlsm` / `.xls` / `.csv` / `.tsv`; `.xlsb`, `.ods`, and encrypted workbooks are not supported.
- `.xls` output is always `.xlsx`; original `.xls` formatting, images, charts, and formulas are not preserved
  (formula values are read as cached values).
- `.xlsm` uses `keep_vba` to preserve macros where possible; complex workbooks may still lose some charts, images, or formatting.
- Formula cells are skipped (formulas are preserved); `.xls` inputs have no formula text to preserve.
- Intended for plain data tables; complex workbooks with images, charts, or macros may lose some elements on save.
- Partial masking can cause collisions; use token fields when uniqueness is required.
- Tokens are stable only within one run; cross-batch consistency requires a fixed-key hash or a persistent mapping.
- Column type detection uses header keywords and a 60% value-pattern rule; bank cards additionally use Luhn;
  results can be adjusted in the GUI.
- Bank card numbers stored as numeric in Excel may already have lost precision; use text format for such columns.

### Version and license

- Current version: `v4.0.0` — see [CHANGELOG.md](CHANGELOG.md).
- This repository is licensed under the [MIT License](LICENSE).

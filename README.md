# 数据脱敏工具 v3

离线 Excel / CSV **字段级**脱敏工具：选择一个文件 → 按 Sheet 读取表头 → 勾选要脱敏的字段 → 输出到指定文件夹。

面向“导出、分享、分析前的脱敏”场景：不联网、原文件不改动，**按 Sheet 分组、自由勾选字段**，手机号 / 身份证 / 邮箱使用部分隐藏，姓名 / 卡号 / ID 等使用稳定编号 token。

![version](https://img.shields.io/badge/version-v3.0.0-blue)
![python](https://img.shields.io/badge/python-3.8%2B-3776AB)
![platform](https://img.shields.io/badge/platform-macOS%20%7C%20Windows-lightgrey)

## 功能特点

- **输入具体文件**：支持 `.xlsx`（多 Sheet）和 `.csv`，不再只能处理整个文件夹。
- **按 Sheet 分组勾选**：每个 Sheet 一个标签页，列出表头字段及其脱敏方式。
- **自由选择字段**：默认勾选自动识别到的敏感列；普通列、员工列可手动勾选或取消。
- **字段级掩码**：
  - 手机号隐藏中间 4 位；
  - 身份证隐藏后 8 位；
  - 邮箱隐藏 `@` 前用户名最后 4 位；
  - 姓名 / 就诊卡号 / ID / 地址 / 银行卡 / 其他字段用编号 token。
- **同源保持**：同一原值得到同一 token；同一客户的多行、跨 Sheet 仍可关联。
- **预演模式**：先看将替换多少次，不写文件。
- **报告**：输出每个 Sheet 选中的字段、替换次数、回退 token、token 复用等。
- **图形界面 + 命令行**：`gui.py` 面向日常使用，`desensitize_generic.py` 支持脚本/自动化。
- **预编译包**：macOS 通用 `.app`（Intel + Apple 芯片）和 Windows 免安装文件夹。

## 掩码规则

| 字段类型 | 处理方式 | 示例 |
|---|---|---|
| 手机号 | 保留前 3 后 4，中间 4 位替换为 `****` | `13800138001` → `138****8001` |
| 身份证 | 保留前 10 位，后 8 位替换为 `********` | `110101199001011237` → `1101011990********` |
| 邮箱 | 保留 `@` 和域名，`@` 前最后 4 位替换为 `****` | `zhangsan@example.com` → `zhan****@example.com` |
| 姓名 / 就诊卡号 / ID / 地址 / 银行卡 / 通用 | 同值同编号 token | `张三` → `[姓名_1]` |

未勾选的字段保持原样。

> 部分隐藏会保留格式和可读性，但不同原值可能产生相同掩码（例如身份证前 10 位相同）。
> 如果需要严格区分个体，请同时使用姓名 / ID / 卡号 token。

## 快速开始

### 使用预编译包

预编译包不放进 Git 仓库（避免仓库包含几十 MB 的运行时和二进制）。  
发布后请从 **GitHub Releases** 下载：

- macOS：通用 `.app`，Apple 芯片与 Intel 均可运行，最低 macOS 11；
- Windows：免安装文件夹（自带 Python 运行时和界面，不是单文件 `.exe`），解压后双击 `启动数据脱敏工具.bat`。

macOS 首次打开如被 Gatekeeper 拦截：右键 App → 打开，或到“系统设置 → 隐私与安全性 → 仍要打开”。

### 从源码运行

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

## 图形界面怎么用

1. 点击“选择文件…”，选一个 `.xlsx` 或 `.csv` 文件。
2. 下方按 Sheet 出现标签页，列出每个表头字段。
3. 勾选/取消要脱敏的字段：
   - 自动识别到的敏感列默认勾选；
   - 员工列（列名含 `邀请人 / 推荐人 / 咨询人 / 陪诊人 / 员工`）默认不勾选，可手动勾选；
   - 普通列默认不勾选，可手动勾选为“整格编号替换”。
4. 每个 Sheet 顶部提供“全选敏感列 / 全选所有列 / 全部不选”。
5. 选择输出文件夹，点“开始脱敏”；也可以先点“预演（不写文件）”。

输出文件名为 `原文件名_脱敏.扩展名`；报告为 `原文件名_脱敏_报告.json`。原文件不修改。

## 命令行

```bash
# 按自动识别到的敏感列脱敏一个文件
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹

# 只预演，不写文件
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --dry-run

# 按表头排除某些列
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --exclude-cols 用户ID,预约人

# 生成含原值的对照表（敏感，慎用）
python3 desensitize_generic.py 订单.xlsx -o 输出文件夹 --keep-mapping
```

输入文件（`.xlsx` / `.csv`）时使用 v3 文件模式；输入目录仍兼容旧的批量模式：

```bash
python3 desensitize_generic.py 输入目录 -o 输出目录
```

旧的目录模式会自动识别敏感列并跳过员工列，不使用手工勾选。

## 示例数据

`sample_data/` 下均为**纯假数据**，不含任何真实客户信息：

| 文件 | 内容 |
|---|---|
| `示例订单.xlsx` | 单 Sheet 订单表：用户ID、姓名、身份证、诊疗卡号、手机号、邮箱、预约人、员工邀请人 |
| `示例优惠券.xlsx` | 单 Sheet 优惠券领取表：客户姓名、客户卡号、手机号、邮箱 |
| `示例多Sheet.xlsx` | 含“订单”“优惠券”两个 Sheet，适合验证按 Sheet 分组与跨表同源 |

示例输出：

```text
13800138001        → 138****8001
110101199001011237 → 1101011990********
zhangsan@example.com → zhan****@example.com
张三                → [姓名_1]
```

## 项目结构

```text
data-desensitize-tool/
├── README.md
├── CHANGELOG.md
├── requirements.txt
├── desensitize_generic.py   # 核心逻辑 + 命令行
├── gui.py                   # Tkinter 图形界面
├── .github/workflows/       # GitHub Actions 测试
├── sample_data/             # 假数据样例
├── docs/
│   ├── BUILD.md             # 构建与打包说明
│   └── RELEASE_v3.0.0.md    # 发布说明 / 发布资产清单
├── packaging/
│   └── windows/             # Windows 免安装包的启动批处理
└── tests/
    └── test_smoke.py        # 冒烟测试
```

## 构建与发布

构建细节见 [docs/BUILD.md](docs/BUILD.md)，v3 发布说明见 [docs/RELEASE_v3.0.0.md](docs/RELEASE_v3.0.0.md)。

构建产物（`.app`、Windows 便携目录、交付 zip）**不会提交到 Git**，应作为 GitHub Release 附件上传。
`.gitignore` 已忽略构建产物、运行输出和敏感对照表。

## 测试

```bash
python3 -m unittest discover -s tests -v
```

测试会用 `sample_data/示例多Sheet.xlsx` 验证：多 Sheet 读取、默认勾选、手机号/身份证/邮箱掩码、
员工列保持、跨表 token 同源、手动取消字段等。
`.github/workflows/tests.yml` 会在 push / pull request 时自动运行同样的测试。

## 数据安全与使用边界

- 工具**运行时不联网**，数据只在本机读取和写出。
- 原文件不修改；默认只生成副本。
- “生成对照表”会写出**含原值**的敏感文件，默认关闭；如开启请隔离保存。
- 本工具解决的是“副本外流前的数据脱敏”，**不能替代**数据库访问控制、权限审计、堡垒机/网关、密钥管理。
- 不要在 Issue、PR、截图或测试数据中放入真实个人信息；使用 `sample_data/` 或自造假数据。
- `sample_data/` 全部为假数据，不代表任何真实业务。

## 已知限制

- 仅支持 `.xlsx` / `.csv`；不支持 `.xls`、`.xlsm` 和加密的 `.xlsx`。
- 公式单元格会跳过（保留公式），不参与脱敏。
- 仅建议处理纯数据表；含图片、图表、宏的复杂工作簿，保存时可能丢失部分元素。
- 手机号 / 身份证 / 邮箱是部分隐藏，不同原值可能显示为相同结果；需要唯一性时配合 token 字段使用。
- token 仅在本次运行内稳定；跨批次、跨月保持一致需要另加固定密钥哈希或持久化映射表。
- 字段类型识别基于表头关键词和值模式（默认样本的 60% 规则）；识别结果可以在界面里手动调整。

## 版本与许可证

- 当前版本：`v3.0.0`，变更见 [CHANGELOG.md](CHANGELOG.md)。
- 本仓库尚未附带开源许可证（LICENSE）。公开使用或再分发前，请先确认所在组织的合规要求并补充许可证。

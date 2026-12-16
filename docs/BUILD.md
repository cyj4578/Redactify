# 构建与打包说明

> 构建产物（`.app`、Windows 便携运行时、交付 zip）不提交到 Git；它们应作为 GitHub Release 附件上传。
> 本文记录 v4.0.0 的构建方式，便于复现。

## 1. 从源码运行

```bash
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
python -m pip install -r requirements.txt
python gui.py
```

运行测试：

```bash
python -m unittest discover -s tests -v
```

## 2. macOS 通用 App

v4.0.0 使用 macOS 上已安装的 **Python 3.10.7（universal2，Tk 8.6）** +
**PyInstaller 6.22.3** + **openpyxl 3.1.5** + **xlrd 2.0.2** 构建。

> 要生成同时支持 Apple 芯片和 Intel 的 `universal2` 包，用于构建的 Python 必须是 universal2 版本
> （python.org 的 macOS 安装包通常是 universal2）。普通单架构 Python 只能生成对应架构的 App。

```bash
python3 -m venv .venv-build
source .venv-build/bin/activate
python -m pip install --upgrade pip
python -m pip install pyinstaller openpyxl xlrd

pyinstaller \
  --noconfirm --clean --windowed --onedir --target-arch universal2 \
  --name "数据脱敏工具" \
  --osx-bundle-identifier com.example.desensitize \
  --paths . \
  --distpath dist --workpath build --specpath build \
  gui.py
```

产物：`dist/数据脱敏工具.app`。

如遇构建缓存目录不可写，可指定：

```bash
export PYINSTALLER_CONFIG_DIR="$PWD/build/pyinstaller-cache"
```

签名（无 Apple Developer ID 时使用 ad-hoc 签名）：

```bash
codesign --force --deep --sign - "dist/数据脱敏工具.app"
```

说明：

- 未做 Apple 公证，首次打开需要在 Gatekeeper 中放行。
- 如需发布给外部用户，建议申请 Developer ID 并完成公证。
- 打包前清理 `dist/` 内旧 App，避免留下带编号的旧副本（如 `数据脱敏工具 2.app`）。

## 3. Windows 免安装便携版

v4.0.0 的 Windows 版本采用**便携 Python 运行时 + 同一 GUI**，而不是单文件 `.exe`。
原因：PyInstaller 不支持在 macOS 上交叉编译 Windows `.exe`，而本次构建机是 macOS。

运行时来源：

- 项目：`astral-sh/python-build-standalone`
- 版本：`20261211`
- 文件：`cpython-3.12.16+20261211-x86_64-pc-windows-msvc-install_only_stripped.tar.gz`
- 该运行时的 Windows 构建包含 Tcl/Tk 8.6，并带 `pythonw.exe`。

组装步骤：

1. 解压上面的 tar.gz，得到 `python/` 运行时目录。
2. 安装 openpyxl、et_xmlfile 和 xlrd 到 `python/Lib/site-packages`：
   - 可在 Windows 上执行：
     ```bat
     python\python.exe -m pip install openpyxl xlrd
     ```
   - 或在其他机器下载 wheel 后解压到 `python\Lib\site-packages`。
3. 把以下文件放到交付目录根部：
   - `gui.py`
   - `desensitize_generic.py`
   - `packaging/windows/启动数据脱敏工具.bat`
   - `packaging/windows/调试启动_显示控制台.bat`
   - `packaging/windows/命令行版_把文件拖到本文件上.bat`
   - `packaging/windows/使用说明.txt`
4. 在最外层 `数据脱敏工具/` 目录放 `python/`、上述脚本和批处理文件。
5. 压缩该目录，作为 GitHub Release 的 Windows 资产。

Windows 上的单文件 `.exe` 备选方案（需要 Windows 构建机）：

```bat
py -m pip install pyinstaller openpyxl xlrd
py -m PyInstaller --noconfirm --clean --windowed --onefile ^
  --name "数据脱敏工具" --paths . gui.py
```

产物在 `dist\数据脱敏工具.exe`。注意：该方案未包含在 v4.0.0 的交付包中。

## 4. 交付包与发布

`v4.0.0` 的本地交付包文件名为 `数据脱敏工具_交付包_Mac+Win_v4.zip`；上传到 GitHub Release 后，
资产名使用 `Redactify-v4.0.0-Mac-Win.zip`（GitHub 会对中文附件名做规范化）。结构：

```text
数据脱敏工具_交付包_Mac+Win_v4/
├── 先读我.txt
├── 01_脚本工具/          # 源码、使用说明、示例数据
├── 02_免安装程序_Mac/    # 数据脱敏工具.app + 首次打开说明
└── 03_免安装程序_Windows/
    └── 数据脱敏工具/      # python 运行时 + 批处理启动器
```

该 zip 属于构建产物，不提交到 Git。发布时在 GitHub 创建一个 Release（见
`docs/RELEASE_v4.0.0.md`），把 zip 作为附件上传即可。

校验值：

```bash
shasum -a 256 数据脱敏工具_交付包_Mac+Win_v4.zip
```

## 5. 测试数据

仓库里只有假数据：

- `sample_data/示例订单.xlsx`
- `sample_data/示例优惠券.xlsx`
- `sample_data/示例多Sheet.xlsx`
- `sample_data/示例金融物流.xlsx`
- `sample_data/示例金融物流.xls`

切勿把真实客户数据、真实订单或对照表提交到仓库。

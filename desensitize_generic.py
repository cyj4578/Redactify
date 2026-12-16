#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
通用脱敏脚本 v4

推荐入口（GUI / 文件模式）：
  - inspect_file(file) 按 sheet 读取表头和每列类型；
  - run_file(file, output_dir, selections) 只脱敏已勾选的列。
  - 文件模式支持 .xlsx / .xlsm / .xls / .csv / .tsv；
    .xls 读取后统一转为 .xlsx 输出；CSV / TSV 各作为单个 sheet。

掩码规则：
  - 手机号：保留前3位和后4位，中间4位替换为 ****（138****5678）
  - 身份证：保留前10位，后8位替换为 ********
  - 邮箱：保留 @ 和域名，@ 前用户名最后4位替换为 ****
  - 姓名 / 卡号 / ID / 地址 / 银行卡 / 金融账号 / 物流单号 /
    车牌号 / 通用：同值同编号 token
  - 银行/证券/基金/期货/支付等账号列默认按金融账号处理
  - 员工角色列（邀请人/推荐人/咨询人/陪诊人/员工）默认不勾选，可手动勾选

命令行（输入文件走 v4 文件模式，默认勾选自动识别到的敏感列）：
  python3 desensitize_generic.py 文件.xlsx -o 输出文件夹
  python3 desensitize_generic.py 文件.xls -o 输出文件夹
  python3 desensitize_generic.py 文件.xlsx -o 输出文件夹 --dry-run
  python3 desensitize_generic.py 文件.xlsx -o 输出文件夹 --keep-mapping
  python3 desensitize_generic.py 文件.xlsx --exclude-cols 用户ID

旧目录批量模式（保留，仍然可用）：
  python3 desensitize_generic.py 输入目录 -o 输出目录
"""
import argparse
import csv
import json
import re
import sys
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils import get_column_letter
except ImportError:          # 没装 openpyxl 时 txt/csv 仍可用
    Workbook = None
    load_workbook = None
    get_column_letter = None

try:
    import xlrd
except ImportError:          # 没装 xlrd 时仍可处理 xlsx/csv/tsv
    xlrd = None

TOKEN_RE = re.compile(r"^\[[^\[\]]+_\d+\]$")
SUPPORTED_FILE_SUFFIXES = {".xlsx", ".xlsm", ".xls", ".csv", ".tsv"}

# ---------------- 规则表 ----------------
# 顺序敏感：先匹配更具体的规则（如“就诊卡”要排在通用“卡号”之前）
COLUMN_RULES = [
    ("身份证",   [r"身份证", r"证件号", r"证件号码"]),
    ("就诊卡号", [r"诊疗卡", r"就诊卡", r"客户卡号", r"患者卡号", r"病人卡号",
                  r"医保卡", r"社保卡", r"病历号", r"门诊号", r"住院号", r"病案号"]),
    ("银行卡",   [r"银行卡", r"储蓄卡", r"信用卡", r"借记卡"]),
    # 证券/基金/期货/支付/银行账号等；列名以“账号/账户”结尾的通用账号也纳入
    ("金融账号", [r"(账号|帐号|账户|帐户)(号码|号|ID)?$"]),
    # 物流面单号、快递单号等
    ("物流单号", [r"运单号", r"快递单号", r"物流单号", r"包裹号", r"面单号",
                  r"签收单号", r"配送单号", r"发货单号", r"物流订单号"]),
    ("车牌号",   [r"车牌号", r"车牌", r"车辆号牌"]),
    ("手机号",   [r"手机", r"电话", r"联系方式"]),
    ("邮箱",     [r"邮箱", r"e-?mail"]),
    ("地址",     [r"地址", r"住址"]),
    ("ID",       [r"(用户|客户|会员|患者|病人|医生|员工|就诊人)\s*ID",
                  r"(用户|客户|会员|患者|病人|医生|员工|就诊人)\s*编号",
                  r"user_?id", r"patient_?id", r"member_?id"]),
    ("姓名",     [r"姓名", r"名字", r"联系人", r"预约人", r"邀请人", r"推荐人",
                  r"咨询人", r"陪诊人", r"收件人", r"收货人", r"寄件人", r"发件人",
                  r"发货人", r"签收人", r"司机", r"配送员", r"快递员", r"骑手",
                  r"户名", r"开户名"]),
    ("卡号",     [r"卡号"]),
]

# 值模式：在任意字符串里查找，自动替换
VALUE_RULES = [
    ("身份证", re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")),
    ("手机号", re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")),
    ("邮箱",   re.compile(r"[\w.+-]+@[\w.-]+\.\w+")),
]

# 员工角色列：这些列里的姓名是内部员工，按业务要求不脱敏
EMPLOYEE_COLUMN_KEYWORDS = [r"邀请人", r"推荐人", r"咨询人", r"陪诊人", r"员工"]


# ---------------- token 管理 ----------------
class TokenStore:
    """同一原值 → 同一 token；token = [类型_序号]，如 [姓名_1]。"""

    def __init__(self):
        self.maps = {}      # 类型 -> {原值: token}
        self.counts = {}    # 类型 -> 替换次数
        self.uses = {}      # 类型 -> {token: 出现次数}
        self.fallbacks = {} # 类型 -> 未匹配模式、整格回退为 token 的次数

    def token(self, kind, value):
        kind_map = self.maps.setdefault(kind, {})
        key = str(value).strip()
        if key not in kind_map:
            kind_map[key] = f"[{kind}_{len(kind_map) + 1}]"
        token = kind_map[key]
        uses = self.uses.setdefault(kind, {})
        uses[token] = uses.get(token, 0) + 1
        return token

    def hit(self, kind, counter):
        self.counts[kind] = self.counts.get(kind, 0) + 1
        counter[kind] = counter.get(kind, 0) + 1


def mask_whole(store, counter, kind, value):
    """整格替换：用于已识别为敏感列的值。"""
    if value is None:
        return None
    if str(value).strip() == "":
        return value
    if isinstance(value, str) and TOKEN_RE.match(value.strip()):
        return value          # 已经是 token，避免二次脱敏
    if kind == "银行卡":
        # 同一张卡带/不带空格、短横线，应得到同一个 token
        value = re.sub(r"[ -]", "", str(value).strip())
    store.hit(kind, counter)
    return store.token(kind, value)


def mask_text(store, counter, text):
    """旧目录批量模式用：文本内的手机号/身份证/邮箱做部分隐藏。"""
    if not isinstance(text, str):
        return text
    for kind, pattern, repl in (
        ("身份证", ID_CARD_PATTERN, _mask_id_card_match),
        ("手机号", PHONE_PATTERN, _mask_phone_match),
        ("邮箱", EMAIL_PATTERN, _mask_email_match),
    ):
        def sub(match, kind=kind, repl=repl):
            store.counts[kind] = store.counts.get(kind, 0) + 1
            counter[kind] = counter.get(kind, 0) + 1
            return repl(match)
        text = pattern.sub(sub, text)
    return text


# ---------------- 表头识别 ----------------
def is_employee_column(header):
    text = str(header or "").strip()
    return any(re.search(p, text) for p in EMPLOYEE_COLUMN_KEYWORDS)


def classify_header(header):
    text = str(header or "").strip()
    for kind, patterns in COLUMN_RULES:
        for p in patterns:
            if re.search(p, text, flags=re.IGNORECASE):
                return kind, p
    return None, None


def detect_columns(header, exclude=()):
    """返回 {列号(1-based): {"列名","类型","匹配规则"}}"""
    found = {}
    for i, h in enumerate(header, start=1):
        if str(h or "").strip() in exclude:
            continue
        if is_employee_column(h):
            continue
        kind, rule = classify_header(h)
        if kind:
            found[i] = {"列名": str(h), "类型": kind, "匹配规则": rule}
    return found


def employee_columns(header):
    rows = []
    for i, h in enumerate(header, start=1):
        if is_employee_column(h):
            rows.append({"列号": i, "列名": str(h), "处理": "未替换（员工列）"})
    return rows


# ---------------- 疑似编号列 ----------------
def suspicious_columns(header, data_rows, detected, skip_cols=()):
    """未识别、但 ≥60% 非空值像 6-20 位纯数字的列，提示人工确认。"""
    result = []
    for i, h in enumerate(header, start=1):
        if i in detected or i in skip_cols:
            continue
        values = [str(r[i - 1]).strip() for r in data_rows
                  if i - 1 < len(r) and r[i - 1] not in (None, "")]
        if len(values) < 5:
            continue
        digitish = sum(1 for v in values if re.fullmatch(r"\d{6,20}", v))
        if digitish / len(values) >= 0.6:
            result.append({"列号": i, "列名": str(h), "疑似比例": round(digitish / len(values), 2)})
    return result


# ---------------- 各格式处理 ----------------
def process_xlsx(path, out_path, store, exclude, dry_run):
    wb = load_workbook(path)
    file_info = {"文件": path.name, "格式": "xlsx", "工作表": []}
    for ws in wb.worksheets:
        header = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        detected = detect_columns(header, exclude)
        employee_idx = {c["列号"] for c in employee_columns(header)}
        counter = {}
        rows_data = []
        for row in ws.iter_rows(min_row=2):
            rows_data.append([c.value for c in row])

        if not dry_run:
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.value is None:
                        continue
                    if cell.column in employee_idx:
                        continue
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        continue
                    info = detected.get(cell.column)
                    if info:
                        new = _apply_selected(cell.value, info["类型"], store, counter)
                    elif isinstance(cell.value, str):
                        new = mask_text(store, counter, cell.value)
                    else:
                        continue
                    if new != cell.value:
                        cell.value = new

        sheet_info = {
            "工作表": ws.title,
            "行数": max(ws.max_row - 1, 0),
            "列数": ws.max_column,
            "识别到": [
                {"列号": i, **info} for i, info in sorted(detected.items())
            ],
            "员工列_未替换": employee_columns(header),
            "疑似编号列_未处理": suspicious_columns(header, rows_data, detected, employee_idx),
            "替换统计": counter,
        }
        if not dry_run:
            sheet_info["输出"] = str(out_path.name)
        file_info["工作表"].append(sheet_info)

    if not dry_run:
        wb.save(out_path)
    return file_info


def process_csv(path, out_path, store, exclude, dry_run):
    with path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.reader(f))
    file_info = {"文件": path.name, "格式": "csv", "工作表": []}
    if not rows:
        return file_info
    header = rows[0]
    detected = detect_columns(header, exclude)
    employee_idx = {c["列号"] for c in employee_columns(header)}
    counter = {}
    out_rows = [header]
    for row in rows[1:]:
        new_row = list(row)
        if not dry_run:
            for i, value in enumerate(row, start=1):
                if i in employee_idx:
                    continue
                info = detected.get(i)
                if info:
                    new_row[i - 1] = _apply_selected(value, info["类型"], store, counter)
                else:
                    new_row[i - 1] = mask_text(store, counter, value)
        out_rows.append(new_row)
    if not dry_run:
        with out_path.open("w", encoding="utf-8-sig", newline="") as g:
            csv.writer(g).writerows(out_rows)
    file_info["工作表"].append({
        "工作表": "(csv)",
        "行数": max(len(rows) - 1, 0),
        "列数": len(header),
        "识别到": [{"列号": i, **info} for i, info in sorted(detected.items())],
        "员工列_未替换": employee_columns(header),
        "疑似编号列_未处理": suspicious_columns(header, rows[1:], detected, employee_idx),
        "替换统计": counter,
    })
    return file_info


def process_txt(path, out_path, store, dry_run):
    text = path.read_text(encoding="utf-8", errors="ignore")
    counter = {}
    if not dry_run:
        out = mask_text(store, counter, text)
        out_path.write_text(out, encoding="utf-8")
    return {
        "文件": path.name, "格式": "txt", "工作表": [],
        "说明": "无表头，仅按值模式替换手机号/身份证/邮箱",
        "替换统计": counter,
    }


# ---------------- 残留自检 ----------------
def residual_scan(out_dir):
    counts = {}
    for p in sorted(out_dir.iterdir()):
        if not p.is_file() or p.name.startswith("_") or p.name.startswith("~$"):
            continue
        suffix = p.suffix.lower()
        if suffix == ".txt":
            texts = [p.read_text(encoding="utf-8", errors="ignore")]
        elif suffix == ".csv":
            texts = ["\n".join(row) for row in csv.reader(
                p.open(encoding="utf-8-sig", errors="ignore", newline=""))]
        elif suffix == ".xlsx" and load_workbook is not None:
            wb = load_workbook(p, read_only=True, data_only=True)
            texts = []
            for ws in wb.worksheets:
                for row in ws.iter_rows(values_only=True):
                    texts.extend(str(v) for v in row if v is not None)
            wb.close()
        else:
            continue
        for kind, pattern in VALUE_RULES:
            for t in texts:
                counts[kind] = counts.get(kind, 0) + len(pattern.findall(t))
    return counts


def print_plan(files_info):
    for fi in files_info:
        print(f"\n文件：{fi['文件']}（{fi['格式']}）")
        if not fi.get("工作表"):
            print("  ", fi.get("说明", ""))
            continue
        for sh in fi["工作表"]:
            print(f"  工作表「{sh['工作表']}」：{sh['行数']} 行 × {sh['列数']} 列")
            if sh["识别到"]:
                print("    识别到敏感列：")
                for c in sh["识别到"]:
                    print(f"      [{c['列号']}] {c['列名']} → {c['类型']}（匹配 {c['匹配规则']}）")
            else:
                print("    未识别到敏感列")
            if sh["员工列_未替换"]:
                print("    员工列（按要求不替换）：")
                for c in sh["员工列_未替换"]:
                    print(f"      [{c['列号']}] {c['列名']}")
            if sh["疑似编号列_未处理"]:
                print("    疑似编号列（未自动处理，请人工确认）：")
                for c in sh["疑似编号列_未处理"]:
                    print(f"      [{c['列号']}] {c['列名']}（{c['疑似比例']:.0%} 为 6-20 位纯数字）")


def run(input_path, output_path=None, dry_run=False, keep_mapping=False, exclude_cols=""):
    """旧目录批量模式（保留）；新的文件/字段勾选流程用 run_file()。"""
    base = Path(input_path).expanduser().resolve()
    if not base.is_dir():
        raise FileNotFoundError(f"输入目录不存在：{base}")
    out = Path(output_path).expanduser().resolve() if output_path else base.with_name(base.name + "_脱敏")
    if out == base:
        raise ValueError("输出目录不能和输入目录相同（防止覆盖原文件）")
    if isinstance(exclude_cols, str):
        exclude = {c.strip() for c in exclude_cols.split(",") if c.strip()}
    else:
        exclude = {str(c).strip() for c in exclude_cols if str(c).strip()}

    store = TokenStore()
    files_info = []
    if not dry_run:
        out.mkdir(parents=True, exist_ok=True)

    for p in sorted(base.iterdir()):
        if not p.is_file() or p.name.startswith("~$"):
            continue
        suffix = p.suffix.lower()
        target = out / (p.stem + "_脱敏" + p.suffix)
        if suffix == ".xlsx":
            if load_workbook is None:
                print(f"[跳过] {p.name}：需要安装 openpyxl（pip3 install openpyxl）", file=sys.stderr)
                continue
            files_info.append(process_xlsx(p, target, store, exclude, dry_run))
        elif suffix == ".csv":
            files_info.append(process_csv(p, target, store, exclude, dry_run))
        elif suffix == ".txt":
            files_info.append(process_txt(p, target, store, dry_run))
        else:
            print(f"[忽略] {p.name}：不支持的格式", file=sys.stderr)

    print_plan(files_info)
    if dry_run:
        print("\n[dry-run] 未写入任何文件。确认识别结果后可去掉 --dry-run 执行。")
        return {
            "dry_run": True,
            "input": str(base),
            "output": str(out),
            "files_info": files_info,
            "report": None,
            "mapping_path": None,
        }

    report = {
        "生成时间": datetime.now().isoformat(timespec="seconds"),
        "输入目录": str(base),
        "输出目录": str(out),
        "文件": files_info,
        "汇总": {"替换次数": store.counts, "token 种类": {k: len(v) for k, v in store.maps.items()}},
        "token复用（按字段类型，不等于客户数）": {
            k: {
                "token 数": len(v),
                "多次出现的 token 数": sum(1 for n in v.values() if n > 1),
                "最大出现次数": max(v.values()),
            }
            for k, v in store.uses.items()
        },
        "残留模式扫描": residual_scan(out),
        "说明": "仅处理了识别的列/模式；请人工抽检，尤其是“疑似编号列”与自由文本中的姓名。",
    }
    (out / "_脱敏报告.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    mapping_file = None
    if keep_mapping:
        mapping = {}
        for kind_map in store.maps.values():
            for original, token in kind_map.items():
                mapping[token] = original
        mapping_file = out.parent / (out.name + "_对照表_敏感_勿外传.json")
        mapping_file.write_text(
            json.dumps(mapping, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n[注意] 已生成对照表：{mapping_file}（含原值，务必隔离保存）")

    print(f"\n完成：{out}")
    print(f"替换统计：{json.dumps(store.counts, ensure_ascii=False)}")
    print(f"残留模式扫描：{json.dumps(report['残留模式扫描'], ensure_ascii=False)}")
    return {
        "dry_run": False,
        "input": str(base),
        "output": str(out),
        "files_info": files_info,
        "report": report,
        "mapping_path": str(mapping_file) if mapping_file else None,
    }


def main():
    ap = argparse.ArgumentParser(description="通用脱敏（v4 文件勾选模式 / 旧目录自动模式）")
    ap.add_argument("input", help="输入文件（.xlsx/.xlsm/.xls/.csv/.tsv）或输入目录")
    ap.add_argument("-o", "--output", default=None, help="输出文件夹")
    ap.add_argument("--dry-run", action="store_true", help="只打印识别结果，不写文件")
    ap.add_argument("--keep-mapping", action="store_true", help="在输出目录外生成对照表（敏感）")
    ap.add_argument("--exclude-cols", default="", help="不脱敏的列名，逗号分隔")
    args = ap.parse_args()
    exclude = {c.strip() for c in args.exclude_cols.split(",") if c.strip()}
    input_path = Path(args.input).expanduser()
    try:
        if input_path.is_file():
            info = inspect_file(input_path)
            selections = {}
            for sheet in info["sheets"]:
                cols = [
                    col["index"] for col in sheet["columns"]
                    if col["default_selected"] and col["header"] not in exclude
                ]
                if cols:
                    selections[sheet["name"]] = cols
            out_dir = (
                Path(args.output).expanduser().resolve()
                if args.output
                else input_path.resolve().parent / (input_path.stem + "_脱敏")
            )
            result = run_file(
                input_path,
                out_dir,
                selections,
                dry_run=args.dry_run,
                keep_mapping=args.keep_mapping,
            )
            if args.dry_run:
                print("预演完成（未写文件）")
            else:
                print(f"输出文件：{result['output']}")
            print("替换统计：" + json.dumps(
                result["report"]["汇总"]["替换次数"], ensure_ascii=False))
            if not args.dry_run:
                print("报告文件：" + str(
                    Path(result["output"]).parent /
                    (Path(result["output"]).stem + "_报告.json")))
            return
        run(
            args.input,
            output_path=args.output,
            dry_run=args.dry_run,
            keep_mapping=args.keep_mapping,
            exclude_cols=exclude,
        )
    except (FileNotFoundError, ValueError, RuntimeError) as exc:
        sys.exit(str(exc))


# ======================================================================
# v4：按文件 + 按 sheet + 按字段勾选脱敏
# ======================================================================

PHONE_PATTERN = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
ID_CARD_PATTERN = re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)")
EMAIL_PATTERN = re.compile(r"[\w.+-]+@[\w.-]+\.\w+")
BANK_CARD_PATTERN = re.compile(r"(?<!\d)(?:\d[ -]?){12,18}\d(?!\d)")

KIND_LABELS = {
    "手机号": "手机号 · 隐藏中间4位",
    "身份证": "身份证 · 隐藏后8位",
    "邮箱": "邮箱 · 隐藏@前最后4位",
    "姓名": "姓名 · 编号替换",
    "就诊卡号": "就诊卡号 · 编号替换",
    "ID": "ID · 编号替换",
    "地址": "地址 · 编号替换",
    "银行卡": "银行卡 · 编号替换",
    "金融账号": "金融账号 · 编号替换",
    "物流单号": "物流单号 · 编号替换",
    "车牌号": "车牌号 · 编号替换",
    "卡号": "卡号 · 编号替换",
    "通用": "通用 · 整格编号替换",
}

# 默认勾选的敏感类型（员工列除外）
DEFAULT_SELECTED_KINDS = {
    "手机号", "身份证", "邮箱", "姓名", "就诊卡号", "ID", "地址",
    "银行卡", "金融账号", "物流单号", "车牌号", "卡号",
}


def _column_letter(index):
    return get_column_letter(index) if get_column_letter else str(index)


def _value_text(value):
    """把单元格值转成稳定文本；整数型浮点不要变成 13800000000.0。"""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _luhn_valid(digits):
    total = 0
    parity = len(digits) % 2
    for i, ch in enumerate(digits):
        n = int(ch)
        if i % 2 == parity:
            n *= 2
            if n > 9:
                n -= 9
        total += n
    return total % 10 == 0


def is_bank_card_text(value):
    """判断文本是否像银行卡号：13-19 位数字（可有空格/短横线）+ Luhn 校验。"""
    text = _value_text(value).strip()
    if not text or not BANK_CARD_PATTERN.fullmatch(text):
        return False
    digits = re.sub(r"[ -]", "", text)
    if not (13 <= len(digits) <= 19):
        return False
    if digits[0] not in "23456":
        return False
    return _luhn_valid(digits)


def _value_kind(values):
    """根据样本值判断手机号/身份证/邮箱/银行卡类型；至少 60% 非空值命中。"""
    vals = []
    for value in values:
        if value is None:
            continue
        text = _value_text(value)
        if not text or text.startswith("="):
            continue
        vals.append(text)
    if not vals:
        return None
    for kind, pattern in (
        ("身份证", ID_CARD_PATTERN),
        ("手机号", PHONE_PATTERN),
        ("邮箱", EMAIL_PATTERN),
    ):
        hits = sum(1 for text in vals if pattern.search(text))
        if hits / len(vals) >= 0.6:
            return kind
    bank_hits = sum(1 for text in vals if is_bank_card_text(text))
    if bank_hits / len(vals) >= 0.6:
        return "银行卡"
    return None


def _detect_columns(header, sample_rows):
    """返回 sheet 的列信息：列号、表头、类型、默认是否勾选。"""
    header = list(header or [])
    ncols = max(len(header), max((len(row) for row in sample_rows), default=0))
    if ncols == 0:
        return []

    last = -1
    for i in range(ncols):
        raw_header = header[i] if i < len(header) else None
        if raw_header is not None and str(raw_header).strip():
            last = i
            continue
        for row in sample_rows:
            if i < len(row) and row[i] not in (None, ""):
                last = i
                break
    if last < 0:
        return []

    columns = []
    for i in range(last + 1):
        raw_header = header[i] if i < len(header) else None
        values = [
            row[i] for row in sample_rows
            if i < len(row) and row[i] not in (None, "")
        ]
        kind, _rule = classify_header(raw_header)
        employee = is_employee_column(raw_header)
        detected_by = "header" if kind else None
        if kind is None:
            kind = _value_kind(values)
            detected_by = "value" if kind else None
        if kind is None:
            kind = "通用"
            detected_by = "none"

        label = KIND_LABELS.get(kind, kind)
        if employee:
            label += "（员工列，默认不脱敏）"
        display_header = str(raw_header).strip() if raw_header is not None else ""
        if not display_header:
            display_header = "（空白列名）"

        columns.append({
            "index": i + 1,
            "letter": _column_letter(i + 1),
            "header": display_header,
            "kind": kind,
            "label": label,
            "employee": employee,
            "default_selected": (kind in DEFAULT_SELECTED_KINDS) and not employee,
            "detected_by": detected_by,
            "sample_count": len(values),
        })
    return columns


def output_suffix_for(input_file):
    """输出扩展名：.xls 读取后统一转成现代 .xlsx；其他格式保持原扩展名。"""
    suffix = Path(input_file).suffix.lower()
    return ".xlsx" if suffix == ".xls" else suffix


def output_path_for(input_file, output_dir):
    input_path = Path(input_file)
    return Path(output_dir) / (input_path.stem + "_脱敏" + output_suffix_for(input_path))


def _xls_cell_value(cell, datemode):
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate_as_datetime(cell.value, datemode)
        except Exception:
            return cell.value
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_NUMBER:
        value = cell.value
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return getattr(xlrd, "error_text_from_code", {}).get(cell.value, "#ERROR")
    return cell.value


def _xls_sheet_state(sheet):
    return "hidden" if getattr(sheet, "visibility", 0) else "visible"


def _read_xls_sheets(path, max_rows=None):
    """读取 .xls 为普通行列表；xlrd 读出的公式是缓存值，格式不保留。"""
    if xlrd is None:
        raise RuntimeError("处理 .xls 需要安装 xlrd（pip install xlrd）")
    try:
        book = xlrd.open_workbook(str(path))
    except Exception as exc:
        raise ValueError(f"读取 .xls 失败：{exc}") from exc

    sheets = []
    try:
        for sheet in book.sheets():
            row_count = max(sheet.nrows - 1, 0)
            read_rows = sheet.nrows if max_rows is None else min(sheet.nrows, max_rows)
            rows = []
            for r in range(read_rows):
                rows.append([
                    _xls_cell_value(sheet.cell(r, c), book.datemode)
                    for c in range(sheet.ncols)
                ])
            sheets.append({
                "name": sheet.name,
                "rows": rows,
                "row_count": row_count,
                "ncols": sheet.ncols,
                "state": _xls_sheet_state(sheet),
            })
    finally:
        book.release_resources()
    return sheets


def _write_xlsx_rows(ws, rows):
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row, start=1):
            if value is None:
                continue
            cell = ws.cell(row=r, column=c, value=value)
            if isinstance(value, datetime):
                if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
                    cell.number_format = "yyyy-mm-dd"
                else:
                    cell.number_format = "yyyy-mm-dd hh:mm:ss"


def inspect_file(input_file):
    """读取文件里的 sheet、表头和每列类型，给 GUI 做勾选项。"""
    path = Path(input_file).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在：{path}")
    suffix = path.suffix.lower()

    if suffix in (".xlsx", ".xlsm"):
        if load_workbook is None:
            raise RuntimeError("处理 Excel 需要安装 openpyxl（pip install openpyxl）")
        wb = load_workbook(path, read_only=True, data_only=False)
        sheets = []
        try:
            for ws in wb.worksheets:
                rows = ws.iter_rows(values_only=True)
                header = next(rows, None)
                if header is None:
                    sheets.append({
                        "name": ws.title,
                        "columns": [],
                        "row_count": 0,
                        "empty": True,
                        "state": ws.sheet_state,
                    })
                    continue
                header = list(header)
                sample = []
                for row in rows:
                    sample.append(row)
                    if len(sample) >= 200:
                        break
                try:
                    row_count = max((ws.max_row or 1) - 1, len(sample))
                except Exception:
                    row_count = len(sample)
                sheets.append({
                    "name": ws.title,
                    "columns": _detect_columns(header, sample),
                    "row_count": row_count,
                    "empty": False,
                    "state": ws.sheet_state,
                })
        finally:
            wb.close()
        return {"path": str(path), "format": suffix.lstrip("."), "sheets": sheets}

    if suffix == ".xls":
        return {
            "path": str(path),
            "format": "xls",
            "sheets": [
                {
                    "name": sheet["name"],
                    "columns": _detect_columns(
                        list(sheet["rows"][0]) if sheet["rows"] else [],
                        sheet["rows"][1:201],
                    ),
                    "row_count": sheet["row_count"],
                    "empty": not sheet["rows"],
                    "state": sheet["state"],
                }
                for sheet in _read_xls_sheets(path, max_rows=201)
            ],
        }

    if suffix in (".csv", ".tsv"):
        delimiter = "," if suffix == ".csv" else "\t"
        sheet_name = "CSV" if suffix == ".csv" else "TSV"
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f, delimiter=delimiter)
            header = next(reader, None)
            if header is None:
                return {
                    "path": str(path), "format": suffix.lstrip("."),
                    "sheets": [{"name": sheet_name, "columns": [], "row_count": 0,
                                "empty": True, "state": "visible"}],
                }
            sample = []
            row_count = 0
            for row in reader:
                row_count += 1
                if len(sample) < 200:
                    sample.append(row)
        return {
            "path": str(path), "format": suffix.lstrip("."),
            "sheets": [{
                "name": sheet_name,
                "columns": _detect_columns(header, sample),
                "row_count": row_count,
                "empty": False,
                "state": "visible",
            }],
        }

    raise ValueError("仅支持 .xlsx / .xlsm / .xls / .csv / .tsv 文件")


def _mask_phone_match(match):
    value = match.group(0)
    return value[:3] + "****" + value[-4:]


def _mask_id_card_match(match):
    value = match.group(0)
    return value[:10] + "********"


def _mask_email_match(match):
    value = match.group(0)
    local, sep, domain = value.partition("@")
    if len(local) > 4:
        local = local[:-4] + "****"
    else:
        local = "****"
    return local + sep + domain


def _bump(store, counter, kind, n=1):
    store.counts[kind] = store.counts.get(kind, 0) + n
    counter[kind] = counter.get(kind, 0) + n


def _partial_mask(value, pattern, repl, kind, store, counter):
    """对手机号/身份证/邮箱做部分隐藏；没有匹配时按需回退为整格 token。"""
    if value is None:
        return None
    if str(value).strip() == "":
        return value
    if isinstance(value, str) and TOKEN_RE.match(value.strip()):
        return value

    text = value if isinstance(value, str) else str(value)
    new_text, n = pattern.subn(repl, text)
    if n:
        _bump(store, counter, kind, n)
        return new_text

    # 未匹配：占位内容（无数字/无 @）原样保留，其他非标准内容整格替换为 token
    if kind in ("手机号", "身份证") and not re.search(r"\d", text):
        return value
    if kind == "邮箱" and "@" not in text:
        return value
    store.fallbacks[kind] = store.fallbacks.get(kind, 0) + 1
    return mask_whole(store, counter, kind, value)


def _apply_selected(value, kind, store, counter):
    if value is None:
        return None
    if str(value).strip() == "":
        return value
    if isinstance(value, str) and TOKEN_RE.match(value.strip()):
        return value
    if kind == "手机号":
        return _partial_mask(value, PHONE_PATTERN, _mask_phone_match, kind, store, counter)
    if kind == "身份证":
        return _partial_mask(value, ID_CARD_PATTERN, _mask_id_card_match, kind, store, counter)
    if kind == "邮箱":
        return _partial_mask(value, EMAIL_PATTERN, _mask_email_match, kind, store, counter)
    return mask_whole(store, counter, kind, value)


def run_file(input_file, output_dir, selections, dry_run=False, keep_mapping=False):
    """按 sheet/列勾选结果脱敏单个文件。

    selections: {sheet_name: [列号, ...]}，列号 1-based；CSV/TSV 的 sheet 名分别为 "CSV" / "TSV"。
    只替换选中的列，其余列和 sheet 原样保留。.xls 输入统一输出 .xlsx。
    """
    path = Path(input_file).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"文件不存在：{path}")
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_FILE_SUFFIXES:
        raise ValueError("仅支持 .xlsx / .xlsm / .xls / .csv / .tsv 文件")

    out_dir = Path(output_dir).expanduser().resolve()
    if not dry_run:
        out_dir.mkdir(parents=True, exist_ok=True)
    out_path = output_path_for(path, out_dir)
    if not dry_run and out_path.resolve() == path:
        raise ValueError("输出文件和输入文件不能是同一个文件")

    normalized = {
        str(sheet): {int(col) for col in (cols or [])}
        for sheet, cols in (selections or {}).items()
    }
    if not any(normalized.values()):
        raise ValueError("请至少勾选一个要脱敏的字段")

    store = TokenStore()
    sheet_reports = []
    skipped_formula = 0

    if suffix in (".xlsx", ".xlsm"):
        if load_workbook is None:
            raise RuntimeError("处理 Excel 需要安装 openpyxl（pip install openpyxl）")
        wb = load_workbook(path, keep_vba=(suffix == ".xlsm"))
        for ws in wb.worksheets:
            selected = normalized.get(ws.title, set())
            header = [c.value for c in ws[1]] if ws.max_row >= 1 else []
            if not selected:
                sheet_reports.append({
                    "工作表": ws.title,
                    "已选脱敏列": [],
                    "替换统计": {},
                })
                continue

            sample = []
            for row in ws.iter_rows(
                min_row=2,
                max_row=min(ws.max_row, 201) if ws.max_row else 2,
                values_only=True,
            ):
                sample.append(row)
            columns = _detect_columns(header, sample)
            kind_by_index = {c["index"]: c["kind"] for c in columns}
            info_by_index = {c["index"]: c for c in columns}

            selected_info = []
            for idx in sorted(selected):
                info = info_by_index.get(idx)
                if info is None:
                    selected_info.append({
                        "列号": idx,
                        "列名": "（未识别列）",
                        "类型": "通用",
                        "方式": KIND_LABELS["通用"],
                    })
                else:
                    selected_info.append({
                        "列号": idx,
                        "列名": info["header"],
                        "类型": info["kind"],
                        "方式": info["label"],
                    })

            counter = {}
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.column not in selected or cell.value is None:
                        continue
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        skipped_formula += 1
                        continue
                    kind = kind_by_index.get(cell.column, "通用")
                    new_value = _apply_selected(cell.value, kind, store, counter)
                    if new_value != cell.value:
                        cell.value = new_value

            sheet_reports.append({
                "工作表": ws.title,
                "已选脱敏列": selected_info,
                "替换统计": counter,
            })

        if not dry_run:
            wb.save(out_path)
        wb.close()

    elif suffix == ".xls":
        if Workbook is None:
            raise RuntimeError("处理 .xls 需要安装 openpyxl（用于输出 .xlsx）")
        xls_sheets = _read_xls_sheets(path)
        out_wb = Workbook()
        out_wb.remove(out_wb.active)

        for sheet in xls_sheets:
            name = sheet["name"]
            rows = sheet["rows"]
            header = rows[0] if rows else []
            selected = normalized.get(name, set())
            ws = out_wb.create_sheet(title=name)
            if sheet["state"] == "hidden":
                ws.sheet_state = "hidden"

            if not selected:
                sheet_reports.append({
                    "工作表": name,
                    "已选脱敏列": [],
                    "替换统计": {},
                })
                _write_xlsx_rows(ws, rows)
                continue

            columns = _detect_columns(list(header), rows[1:201])
            kind_by_index = {c["index"]: c["kind"] for c in columns}
            info_by_index = {c["index"]: c for c in columns}
            selected_info = []
            for idx in sorted(selected):
                info = info_by_index.get(idx)
                selected_info.append({
                    "列号": idx,
                    "列名": info["header"] if info else "（未识别列）",
                    "类型": info["kind"] if info else "通用",
                    "方式": info["label"] if info else KIND_LABELS["通用"],
                })

            counter = {}
            masked_rows = []
            if rows:
                masked_rows.append(list(header))
            for row in rows[1:]:
                new_row = list(row)
                for i, value in enumerate(row, start=1):
                    if i not in selected or value is None:
                        continue
                    if isinstance(value, str) and value.startswith("="):
                        skipped_formula += 1
                        continue
                    kind = kind_by_index.get(i, "通用")
                    new_value = _apply_selected(value, kind, store, counter)
                    if new_value != value:
                        new_row[i - 1] = new_value
                masked_rows.append(new_row)

            _write_xlsx_rows(ws, masked_rows)
            sheet_reports.append({
                "工作表": name,
                "已选脱敏列": selected_info,
                "替换统计": counter,
            })

        if not dry_run:
            out_wb.save(out_path)

    else:
        sheet_name = "CSV" if suffix == ".csv" else "TSV"
        delimiter = "," if suffix == ".csv" else "\t"
        with path.open(encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f, delimiter=delimiter))
        if not rows:
            raise ValueError(f"{sheet_name} 文件为空")
        header = rows[0]
        selected = normalized.get(sheet_name, set())
        if not selected:
            raise ValueError(f"{sheet_name} 没有勾选任何字段")
        columns = _detect_columns(header, rows[1:201])
        kind_by_index = {c["index"]: c["kind"] for c in columns}
        info_by_index = {c["index"]: c for c in columns}
        selected_info = []
        for idx in sorted(selected):
            info = info_by_index.get(idx)
            selected_info.append({
                "列号": idx,
                "列名": info["header"] if info else "（未识别列）",
                "类型": info["kind"] if info else "通用",
                "方式": info["label"] if info else KIND_LABELS["通用"],
            })

        counter = {}
        for row in rows[1:]:
            for i, value in enumerate(row, start=1):
                if i not in selected or value is None:
                    continue
                if isinstance(value, str) and value.startswith("="):
                    skipped_formula += 1
                    continue
                kind = kind_by_index.get(i, "通用")
                new_value = _apply_selected(value, kind, store, counter)
                if new_value != value:
                    row[i - 1] = new_value

        if not dry_run:
            with out_path.open("w", encoding="utf-8-sig", newline="") as f:
                csv.writer(f, delimiter=delimiter).writerows(rows)
        sheet_reports.append({
            "工作表": sheet_name,
            "已选脱敏列": selected_info,
            "替换统计": counter,
        })

    mapping_file = None
    if keep_mapping and not dry_run:
        mapping = {}
        for kind_map in store.maps.values():
            for original, token in kind_map.items():
                mapping[token] = original
        mapping_file = out_dir.parent / (out_path.stem + "_对照表_敏感_勿外传.json")
        mapping_file.write_text(
            json.dumps(mapping, ensure_ascii=False, indent=2), encoding="utf-8"
        )

    report = {
        "版本": "v4",
        "生成时间": datetime.now().isoformat(timespec="seconds"),
        "输入文件": str(path),
        "输入格式": suffix.lstrip("."),
        "输出文件": str(out_path),
        "输出格式": out_path.suffix.lstrip("."),
        "工作表": sheet_reports,
        "汇总": {
            "替换次数": store.counts,
            "token种类": {k: len(v) for k, v in store.maps.items()},
            "回退整格token": store.fallbacks,
            "跳过公式单元格": skipped_formula,
        },
        "token复用": {
            k: {
                "token数": len(v),
                "多次出现token数": sum(1 for n in v.values() if n > 1),
                "最大出现次数": max(v.values()),
            }
            for k, v in store.uses.items()
        },
        "对照表": str(mapping_file) if mapping_file else None,
        "掩码规则": {
            "手机号": "保留前3位和后4位，中间4位替换为****",
            "身份证": "保留前10位，后8位替换为********",
            "邮箱": "保留@及域名，@前用户名最后4位替换为****",
            "姓名/卡号/ID/地址/银行卡/金融账号/物流单号/车牌号/通用": "同值同编号 token",
            "银行卡自动识别": "13-19位数字（可含空格/短横线）+ Luhn 校验",
        },
    }
    if suffix == ".xls":
        report["格式说明"] = (
            "输入为 .xls，输出为 .xlsx；读取的是 .xls 的单元格值（公式为缓存值），"
            "不保留原格式、图片、图表等 Excel 元素。"
        )
    if not dry_run:
        (out_dir / (path.stem + "_脱敏_报告.json")).write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    return {
        "dry_run": dry_run,
        "input": str(path),
        "output": str(out_path),
        "report": report,
        "mapping_path": str(mapping_file) if mapping_file else None,
    }


if __name__ == "__main__":
    main()

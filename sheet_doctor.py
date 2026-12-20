#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""sheet-doctor — 脏表格清洗与对账命令行工具

零第三方依赖，只用 Python 标准库。三个子命令：

  dedupe      按指定列（或整行）去重
  normalize   统一手机号 / 日期 / 金额 / 空白
  reconcile   两张表按主键对账，输出差在哪一行

用法见 `python sheet_doctor.py -h`。
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

ENCODINGS = ("utf-8-sig", "utf-8", "gb18030")
PHONE_RE = re.compile(r"^(\+?86)?[\s\-()]*1[3-9]\d{9}$")
MONEY_STRIP_RE = re.compile(r"[¥￥,，\s]")
DATE_PATTERNS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d", "%Y年%m月%d日")


# ---------------------------------------------------------------- 读写

def read_rows(path: str) -> tuple[list[str], list[dict[str, str]]]:
    """读 CSV（自动试几种编码），返回 (表头, 行列表)。"""
    raw = Path(path).read_bytes()
    text = None
    for enc in ENCODINGS:
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise SystemExit(f"读不了 {path}：不是 UTF-8 / GBK 编码的文本文件")

    if text.startswith("\ufeff"):
        text = text[1:]

    # 自动判断分隔符：逗号还是制表符
    head = text.splitlines()[0] if text.splitlines() else ""
    delimiter = "\t" if head.count("\t") > head.count(",") else ","

    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
    fields = [f.strip() for f in (reader.fieldnames or [])]
    rows = []
    warned = 0
    for row in reader:
        clean: dict[str, str] = {}
        overflow = False
        for k, v in row.items():
            if k is None:
                # 多出来的列：通常是金额里带千分位逗号却没加引号
                overflow = True
                continue
            if isinstance(v, list):
                v = ",".join(str(x) for x in v)
            clean[(k or "").strip()] = (v or "").strip()
        if overflow and warned < 3:
            print(
                f"[警告] 第 {reader.line_num} 行列数超过表头，"
                "可能是金额/备注里含英文逗号但没有用引号包住（Excel 另存 CSV 时勾选“带引号”可避免）",
                file=sys.stderr,
            )
            warned += 1
        rows.append(clean)
    if warned:
        print(f"[警告] 共 {warned}+ 行存在列错位，清洗结果可能不准，建议先修源表", file=sys.stderr)
    return fields, rows


def write_rows(path: str, fields: list[str], rows: list[dict[str, str]]) -> None:
    """写 CSV（UTF-8 带 BOM，Excel 双击不乱码）。"""
    out = Path(path)
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


# ---------------------------------------------------------------- 归一化

def norm_phone(value: str) -> str:
    v = value.strip()
    if not v:
        return ""
    digits = re.sub(r"[^\d]", "", v)
    if digits.startswith("86") and len(digits) == 13:
        digits = digits[2:]
    return digits


def norm_date(value: str) -> str:
    v = value.strip()
    if not v:
        return ""
    for pattern in DATE_PATTERNS:
        try:
            return datetime.strptime(v, pattern).strftime("%Y-%m-%d")
        except ValueError:
            continue
    # 2024-1-5 这种不补零的
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$", v)
    if m:
        y, mo, d = map(int, m.groups())
        try:
            return datetime(y, mo, d).strftime("%Y-%m-%d")
        except ValueError:
            return v
    return v


def norm_money(value: str) -> str:
    v = MONEY_STRIP_RE.sub("", value.strip())
    if not v:
        return ""
    # 括号表示负数：(120.00)
    negative = v.startswith("(") and v.endswith(")")
    v = v.strip("()")
    try:
        d = Decimal(v)
    except InvalidOperation:
        return value.strip()
    if negative:
        d = -d
    return f"{d.quantize(Decimal('0.01'))}"


def guess_kind(field_name: str) -> str:
    name = field_name.lower()
    if "phone" in name or "手机" in name or "电话" in name or "tel" in name:
        return "phone"
    if "date" in name or "日期" in name or "时间" in name or name.endswith("time"):
        return "date"
    if any(k in name for k in ("金额", "价格", "费用", "amount", "price", "total", "money", "运费", "扣款")):
        return "money"
    return ""


# ---------------------------------------------------------------- 子命令

def cmd_normalize(args: argparse.Namespace) -> int:
    fields, rows = read_rows(args.input)
    kinds = {}
    for f in fields:
        kind = guess_kind(f)
        if kind:
            kinds[f] = kind

    changed: list[tuple[str, str, str]] = []  # (行号, 列, 变化说明)
    for idx, row in enumerate(rows, start=2):
        for field, kind in kinds.items():
            before = row.get(field, "")
            if kind == "phone":
                after = norm_phone(before)
            elif kind == "date":
                after = norm_date(before)
            else:
                after = norm_money(before)
            if after != before:
                changed.append((str(idx), field, f"{before!r} -> {after!r}"))
                row[field] = after

    write_rows(args.output, fields, rows)
    print(f"处理 {len(rows)} 行，改动 {len(changed)} 处 -> {args.output}")
    if changed and not args.quiet:
        for line_no, field, note in changed[:20]:
            print(f"  第{line_no}行 {field}: {note}")
        if len(changed) > 20:
            print(f"  ...另有 {len(changed) - 20} 处")
    return 0


def cmd_dedupe(args: argparse.Namespace) -> int:
    fields, rows = read_rows(args.input)
    keys = [k.strip() for k in args.key.split(",")] if args.key else fields
    missing = [k for k in keys if k not in fields]
    if missing:
        raise SystemExit(f"这些列不存在：{missing}\n实际列：{fields}")

    seen: dict[tuple[str, ...], int] = {}
    kept: list[dict[str, str]] = []
    dropped: list[tuple[int, int]] = []
    for idx, row in enumerate(rows, start=2):
        sig = tuple(row.get(k, "") for k in keys)
        if sig in seen:
            dropped.append((idx, seen[sig]))
        else:
            seen[sig] = idx
            kept.append(row)

    write_rows(args.output, fields, kept)
    print(f"原 {len(rows)} 行 -> 去重后 {len(kept)} 行，删除 {len(dropped)} 行 -> {args.output}")
    if dropped and not args.quiet:
        for line_no, first in dropped[:15]:
            print(f"  第{line_no}行 与第{first}行重复，已删")
        if len(dropped) > 15:
            print(f"  ...另有 {len(dropped) - 15} 行")
    return 0


def cmd_reconcile(args: argparse.Namespace) -> int:
    left_fields, left = read_rows(args.left)
    right_fields, right = read_rows(args.right)
    amount_right = args.amount_right or args.amount

    for name, fields, amt in (
        (args.left, left_fields, args.amount),
        (args.right, right_fields, amount_right),
    ):
        for need in (args.key, amt):
            if need not in fields:
                raise SystemExit(f"{name} 里没有列 {need!r}，实际列：{fields}")

    def total(rows: list[dict[str, str]], amount_col: str) -> dict[str, Decimal]:
        acc: dict[str, Decimal] = defaultdict(lambda: Decimal("0"))
        for row in rows:
            k = row.get(args.key, "").strip()
            raw = norm_money(row.get(amount_col, ""))
            try:
                acc[k] += Decimal(raw or "0")
            except InvalidOperation:
                acc[k] += Decimal("0")
        return acc

    lt, rt = total(left, args.amount), total(right, amount_right)
    keys = sorted(set(lt) | set(rt))
    diffs = [(k, lt.get(k, Decimal("0")), rt.get(k, Decimal("0"))) for k in keys]
    diffs = [d for d in diffs if d[1] != d[2]]

    lines = [
        f"# 对账报告：{Path(args.left).name} vs {Path(args.right).name}",
        "",
        f"- 左表 {len(left)} 行，合计 {sum(lt.values()):.2f}",
        f"- 右表 {len(right)} 行，合计 {sum(rt.values()):.2f}",
        f"- 主键列 `{args.key}`，金额列 `{args.amount}`",
        f"- 差异条目 **{len(diffs)}** 条",
        "",
    ]
    if diffs:
        lines += ["| 主键 | 左表 | 右表 | 差额 |", "| --- | ---: | ---: | ---: |"]
        for k, l, r in diffs:
            lines.append(f"| {k} | {l:.2f} | {r:.2f} | {r - l:+.2f} |")
        lines += ["", f"**总差额 {sum(rt.values()) - sum(lt.values()):+.2f}**"]
    else:
        lines.append("两张表完全一致。")

    Path(args.output).write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"对账完成：{len(diffs)} 条差异 -> {args.output}")
    return 0


# ---------------------------------------------------------------- 自测

def selftest() -> int:
    checks = []

    def check(name: str, got, want) -> None:
        checks.append((name, got, want, got == want))

    check("手机号-带+86", norm_phone("+86 175-0902-9779"), "17509029779")
    check("手机号-带括号", norm_phone("(86)17509029779"), "17509029779")
    check("手机号-空", norm_phone("  "), "")
    check("日期-斜杠", norm_date("2024/1/5"), "2024-01-05")
    check("日期-中文", norm_date("2024年1月5日"), "2024-01-05")
    check("日期-点号", norm_date("2024.12.20"), "2024-12-20")
    check("日期-非法", norm_date("下周一"), "下周一")
    check("金额-货币符号", norm_money("¥1,234.50"), "1234.50")
    check("金额-负数括号", norm_money("(120.00)"), "-120.00")
    check("金额-多余小数", norm_money("99.999"), "100.00")
    check("金额-空", norm_money(""), "")
    check("列名识别-手机号", guess_kind("手机号"), "phone")
    check("列名识别-金额", guess_kind("运费合计"), "money")
    check("列名识别-普通", guess_kind("备注"), "")

    passed = sum(1 for c in checks if c[3])
    for name, got, want, ok in checks:
        print(f"{'PASS' if ok else 'FAIL'}  {name}: {got!r} (期望 {want!r})")
    print(f"\n{passed}/{len(checks)} 通过")
    return 0 if passed == len(checks) else 1


# ---------------------------------------------------------------- 入口

def main() -> int:
    parser = argparse.ArgumentParser(
        prog="sheet-doctor",
        description="脏表格清洗与对账：去重、统一格式、两表核对。零依赖，只用标准库。",
    )
    parser.add_argument("--selftest", action="store_true", help="跑内置自测")
    sub = parser.add_subparsers(dest="cmd")

    p = sub.add_parser("normalize", help="统一手机号/日期/金额格式")
    p.add_argument("input")
    p.add_argument("-o", "--output", required=True)
    p.add_argument("-q", "--quiet", action="store_true", help="只输出汇总")
    p.set_defaults(func=cmd_normalize)

    p = sub.add_parser("dedupe", help="按列去重")
    p.add_argument("input")
    p.add_argument("-k", "--key", help="按这些列去重，逗号分隔；不填则整行比对")
    p.add_argument("-o", "--output", required=True)
    p.add_argument("-q", "--quiet", action="store_true")
    p.set_defaults(func=cmd_dedupe)

    p = sub.add_parser("reconcile", help="两表按主键对账")
    p.add_argument("left")
    p.add_argument("right")
    p.add_argument("--key", required=True, help="主键列名（两表列名需一致）")
    p.add_argument("--amount", required=True, help="左表金额列名")
    p.add_argument("--amount-right", dest="amount_right", help="右表金额列名（默认同 --amount）")
    p.add_argument("-o", "--output", default="reconcile-report.md")
    p.set_defaults(func=cmd_reconcile)

    args = parser.parse_args()
    if args.selftest:
        return selftest()
    if not getattr(args, "func", None):
        parser.print_help()
        return 1
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())

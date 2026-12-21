# -*- coding: utf-8 -*-
"""读取 业绩表.xlsx，归一化日期/数值并生成拼音索引，输出 app/data/records.json。
用法: python seed_export.py <xlsx路径> <输出json路径>
"""
import sys, os, re, json, datetime, collections
import openpyxl
from pypinyin import lazy_pinyin, Style

COLS = ["单位名称", "设备型号", "数量", "订货时间", "行业", "总价", "地址", "签署人", "备注"]
TEXT_COLS = ["单位名称", "设备型号", "行业", "地址", "签署人", "备注"]


def norm_date(v):
    """返回 (排序用日期键 YYYY-MM-DD 或 '', 原始展示文本)。"""
    if v is None:
        return "", ""
    raw = str(v).strip()
    if not raw:
        return "", ""
    # Excel 日期序列号（1900 日期体系）
    if isinstance(v, (int, float)) and not isinstance(v, bool) and 30000 <= v <= 60000:
        d = datetime.datetime(1899, 12, 30) + datetime.timedelta(days=int(v))
        return d.strftime("%Y-%m-%d"), raw
    s = raw.replace("/", ".").replace("-", ".").replace("：", ".").replace(" ", "")
    parts = [p for p in s.split(".") if p != ""]
    nums = []
    for p in parts:
        if re.fullmatch(r"\d+", p):
            nums.append(int(p))
        else:
            return "", raw
    if len(nums) >= 3:
        y, m, dd = nums[0], nums[1], nums[2]
    elif len(nums) == 2:
        y, m, dd = nums[0], nums[1], 0
    elif len(nums) == 1:
        y, m, dd = nums[0], 0, 0
    else:
        return "", raw
    if not (1990 <= y <= 2035):
        return "", raw
    if m == 0:
        m = 1
    if dd == 0:
        dd = 1
    if not (1 <= m <= 12 and 1 <= dd <= 31):
        return "", raw
    return f"{y:04d}-{m:02d}-{dd:02d}", raw


def to_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).replace(",", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def py_of(text):
    if not text:
        return ""
    full = "".join(lazy_pinyin(text, style=Style.NORMAL)).lower()
    head = "".join(p[0] for p in lazy_pinyin(text, style=Style.FIRST_LETTER)).lower()
    return f"{full} {head}"


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def main(src, dst):
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = []
    header = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_col=len(COLS), values_only=True)):
        if i == 0:
            header = [str(x).strip() if x is not None else "" for x in row]
            continue
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        rec = {}
        for c, name in enumerate(COLS):
            rec[name] = clean(row[c])
        date_key, raw_date = norm_date(row[3])
        rec["订货时间"] = raw_date
        rec["订货时间_key"] = date_key
        rec["数量_num"] = to_num(row[2])
        rec["总价_num"] = to_num(row[5])
        py_parts = [py_of(rec[c]) for c in TEXT_COLS]
        rec["_py"] = " ".join(p for p in py_parts if p)
        rows.append(rec)
    wb.close()

    # 稳定 ID
    for idx, rec in enumerate(rows, 1):
        rec["id"] = f"R{idx:06d}"

    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    with open(dst, "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False)
    print(f"records: {len(rows)} -> {dst}")
    # 抽样与质量统计
    dated = sum(1 for r in rows if r["订货时间_key"])
    priced = sum(1 for r in rows if r["总价_num"] is not None)
    print(f"date parsed: {dated}/{len(rows)}; price parsed: {priced}/{len(rows)}")
    print("sample:", rows[0])
    print("sample:", rows[-1])


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])

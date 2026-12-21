# -*- coding: utf-8 -*-
"""历史导入数据列对齐诊断 / 保守归位脚本。

默认 dry-run（只打印候选与统计，不改库）；加 --apply 才写回。

判定原则（保守、可解释、可回滚）：
- 验收报告类表：若“项目名称”列值是标准日期、而“验收时间”列为空，
  则把该日期移到“验收时间”列，清空“项目名称”列。其余情况一律不动。
- 业绩表类表：仅统计“行业为空”“总价列非纯数字”等源数据缺失/备注情况，
  不做任何列位搬移（无法由规则可靠还原，强行搬移会破坏真实备注）。

用法：
  python tools/audit_data_alignment.py --db /app/data/oa.db            # dry-run
  python tools/audit_data_alignment.py --db /app/data/oa.db --apply    # 写回
"""
import argparse, json, os, re, sqlite3, sys

DATE_RE = re.compile(r"^\s*20\d{2}[.\-/年]\d{1,2}[.\-/月]\d{1,2}\s*$")
NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")


def col_map(conn, board_id):
    """返回 {列名: 列id(str)}。"""
    out = {}
    for r in conn.execute(
        "SELECT id, name FROM columns WHERE board_id=?", (board_id,)
    ):
        out[r["name"]] = str(r["id"])
    return out


def audit_board(conn, board_id, apply=False):
    cols = col_map(conn, board_id)
    rows = conn.execute(
        "SELECT id, data FROM records WHERE board_id=?", (board_id,)
    ).fetchall()
    total = 0
    moves = []

    # 验收报告类：项目名称 / 验收时间
    proj_c, time_c = cols.get("项目名称"), cols.get("验收时间")
    if proj_c and time_c:
        for r in rows:
            try:
                d = json.loads(r["data"] or "{}")
            except Exception:
                continue
            proj = str(d.get(proj_c, "") or "").strip()
            timev = str(d.get(time_c, "") or "").strip()
            if not any(str(x).strip() for x in d.values()):
                continue
            total += 1
            if DATE_RE.match(proj) and not timev:
                moves.append((r["id"], proj, timev))

    # 业绩表类：仅统计缺失 / 备注，不改
    ind_c, price_c = cols.get("行业"), cols.get("总价")
    ind_empty = price_text = 0
    if ind_c and price_c:
        for r in rows:
            try:
                d = json.loads(r["data"] or "{}")
            except Exception:
                continue
            if not any(str(x).strip() for x in d.values()):
                continue
            if not str(d.get(ind_c, "") or "").strip():
                ind_empty += 1
            pv = str(d.get(price_c, "") or "").strip()
            if pv and not NUM_RE.match(pv):
                price_text += 1

    print(f"[board {board_id}] 非空记录: {total or len(rows)}")
    if proj_c and time_c:
        print(f"  日期串位候选(项目名→验收时间): {len(moves)}")
        for rid, proj, _ in moves:
            print(f"    - {rid}: 项目名称='{proj}' 验收时间=空")
        if apply and moves:
            for rid, proj, _ in moves:
                row = conn.execute(
                    "SELECT data FROM records WHERE id=?", (rid,)
                ).fetchone()
                d = json.loads(row["data"] or "{}")
                d[time_c] = proj
                d[proj_c] = ""
                conn.execute(
                    "UPDATE records SET data=? WHERE id=?",
                    (json.dumps(d, ensure_ascii=False), rid),
                )
            print(f"  已归位 {len(moves)} 条")
    if ind_c and price_c:
        print(f"  行业为空(源数据缺失, 不改): {ind_empty}")
        print(f"  总价列为文本/备注(不改): {price_text}")
    return len(moves)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default=os.environ.get("OA_DB", "data/oa.db"))
    ap.add_argument("--apply", action="store_true")
    args = ap.parse_args()

    conn = sqlite3.connect(args.db)
    conn.row_factory = sqlite3.Row
    boards = [r["id"] for r in conn.execute("SELECT id FROM boards ORDER BY id")]
    total_moves = 0
    for bid in boards:
        total_moves += audit_board(conn, bid, apply=args.apply)
    if args.apply:
        conn.commit()
        print(f"[apply] 提交完成，共归位 {total_moves} 条")
    else:
        print("[dry-run] 未写库；确认无误后加 --apply 执行")
    conn.close()


if __name__ == "__main__":
    main()

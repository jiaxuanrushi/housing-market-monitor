# -*- coding: utf-8 -*-
"""
warehouse/dq_check.py
数据契约校验：读取 config/dq_rules.yaml，对每个数据集执行规则，
输出 output/数据质量检查报告.md、output/dq_results.csv，并写入库表 dq_results。

用法：python warehouse/dq_check.py
"""
from __future__ import annotations

import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import yaml

MODULE_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(MODULE_DIR / "etl"))
from common import load_sources, rel  # noqa: E402

RULES_PATH = MODULE_DIR / "config" / "dq_rules.yaml"
OUT_DIR = MODULE_DIR / "output"


def _load(path_str: str) -> pd.DataFrame:
    if "::" in path_str:
        p, table = path_str.split("::")
        conn = sqlite3.connect(rel(p))
        df = pd.read_sql(f"SELECT * FROM {table}", conn)
        conn.close()
        return df
    return pd.read_csv(rel(path_str))


def _month_range(start: str, end: str) -> list[str]:
    s = pd.Period(start, freq="M")
    e = pd.Period(end, freq="M")
    return [str(p) for p in pd.period_range(s, e, freq="M")]


def run_rules(cfg: dict | None = None) -> pd.DataFrame:
    rules = yaml.safe_load(RULES_PATH.read_text(encoding="utf-8"))
    dim_region = pd.read_csv(MODULE_DIR / "config" / "dim_region.csv", dtype=str)
    valid_regions = set(dim_region["region_name"].str.strip())
    for a in dim_region["aliases"].dropna():
        valid_regions.update(x.strip() for x in str(a).split("|") if x.strip())

    out: list[dict] = []

    def add(ds, rule, status, detail, metric=""):
        out.append({"dataset": ds, "rule": rule, "status": status, "detail": detail, "metric": metric})

    for ds, spec in rules["datasets"].items():
        label = spec.get("label", ds)
        try:
            df = _load(spec["path"])
        except Exception as e:  # noqa: BLE001
            add(ds, "数据加载", "FAIL", f"无法读取：{e}")
            continue

        # 1 主键唯一
        if spec.get("pk_unique"):
            pk = spec["pk_unique"]
            n = int(df.duplicated(subset=pk).sum())
            add(ds, f"主键唯一 {pk}", "PASS" if n == 0 else "FAIL", f"重复 {n} 行", f"{n}")

        # 2 必填非空
        for col in spec.get("required", []):
            if col not in df.columns:
                add(ds, f"必填列 {col}", "FAIL", "列不存在")
                continue
            n = int(df[col].isna().sum())
            add(ds, f"必填非空 {col}", "PASS" if n == 0 else "FAIL", f"缺失 {n} 行", f"{n}")

        # 3 非负
        for col in spec.get("non_negative", []):
            n = int((pd.to_numeric(df[col], errors="coerce") < 0).sum())
            add(ds, f"非负 {col}", "PASS" if n == 0 else "FAIL", f"负值 {n} 行", f"{n}")

        # 4 值域
        for col, (lo, hi) in (spec.get("ranges") or {}).items():
            s = pd.to_numeric(df[col], errors="coerce")
            n = int(((s < lo) | (s > hi)).sum())
            add(ds, f"值域 {col} ∈ [{lo}, {hi}]", "PASS" if n == 0 else "FAIL", f"越界 {n} 行", f"{n}")

        # 5 枚举
        for col, allowed in (spec.get("allowed_values") or {}).items():
            vals = set(df[col].dropna().astype(str).str.strip().unique())
            if allowed == "from_dim_region":
                bad = sorted(vals - valid_regions)
            else:
                bad = sorted(vals - set(map(str, allowed)))
            add(ds, f"枚举 {col}", "PASS" if not bad else "FAIL",
                "全部命中 dim_region" if not bad else f"未登记取值：{bad}", f"{len(bad)}")

        # 6 时间覆盖
        if spec.get("coverage"):
            cv = spec["coverage"]
            exp = _month_range(cv["start"], cv["end"])
            got = set(df[cv["time_col"]].dropna().astype(str).str[:7].unique())
            missing = [m for m in exp if m not in got]
            add(ds, f"时间覆盖 {cv['start']}~{cv['end']}", "PASS" if not missing else "WARN",
                f"应有 {len(exp)} 个月，实有 {len(got & set(exp))} 个" + (f"，缺 {missing}" if missing else ""),
                f"{len(missing)}")

        # 7 行数
        if spec.get("row_count"):
            rc = spec["row_count"]
            n = len(df)
            ok = rc.get("min", 0) <= n <= rc.get("max", 10 ** 9)
            add(ds, "行数区间", "PASS" if ok else "WARN", f"{n} 行（期望 {rc.get('min')}~{rc.get('max')}）", f"{n}")

        # 8+ 自定义检查
        for chk in spec.get("checks", []) or []:
            t = chk["type"]
            name = chk.get("name", t)
            sub = df.query(chk["subset"]) if chk.get("subset") else df
            if t == "sum_equals_other":
                right = _load(chk["right_path"])
                key = chk.get("by") or chk.get("on")
                l = df.groupby(key)[chk["left"]].sum()
                r = right.groupby(key)[chk["right"]].sum()
                j = pd.concat([l.rename("l"), r.rename("r")], axis=1).dropna()
                diff = (j["l"] - j["r"]).abs()
                bad = diff[diff > float(chk.get("tol", 0.01))]
                add(ds, name, "PASS" if len(bad) == 0 else "FAIL",
                    f"比对 {len(j)} 个月，最大差异 {diff.max():.4f}（容差 {chk.get('tol', 0.01)}）",
                    f"{len(bad)}")
            elif t == "mom_outlier":
                d = df.sort_values(chk["time"]).copy()
                d["_v"] = pd.to_numeric(d[chk["col"]], errors="coerce")
                d["_chg"] = d.groupby(chk["group"])["_v"].pct_change()
                bad = d[d["_chg"].abs() > float(chk["threshold"])]
                add(ds, name, "PASS" if len(bad) == 0 else "WARN",
                    f"异常 {len(bad)} 条" + (f"：{'、'.join(bad[chk['group']].astype(str).unique()[:6])}" if len(bad) else ""),
                    f"{len(bad)}")
            elif t == "completeness":
                pct = sub[chk["col"]].notna().mean() if len(sub) else 0.0
                ok = pct >= float(chk["min_pct"])
                add(ds, name, "PASS" if ok else "WARN", f"完整度 {pct:.1%}（阈值 {chk['min_pct']:.0%}）", f"{pct:.3f}")
            elif t == "compare":
                a = pd.to_numeric(sub[chk["left"]], errors="coerce")
                b = pd.to_numeric(sub[chk["right"]], errors="coerce")
                m = a.notna() & b.notna()
                if chk["op"] == ">=":
                    n = int((a[m] < b[m]).sum())
                elif chk["op"] == "<=":
                    n = int((a[m] > b[m]).sum())
                else:
                    n = 0
                add(ds, name, "PASS" if n == 0 else "FAIL", f"违反 {n} 行", f"{n}")
            elif t == "max_jump":
                s = pd.to_numeric(df.sort_values("period")[chk["col"]], errors="coerce")
                mx = s.diff().abs().max()
                ok = (pd.isna(mx)) or mx <= float(chk["max_abs"])
                add(ds, name, "PASS" if ok else "WARN", f"最大单期变动 {mx:.2f}", f"{mx:.3f}")
            elif t == "recompute_ratio":
                a = pd.to_numeric(sub[chk["a"]], errors="coerce")
                b = pd.to_numeric(sub[chk["b"]], errors="coerce")
                c = pd.to_numeric(sub[chk["c"]], errors="coerce")
                calc = b * chk.get("factor", 1) / c
                m = a.notna() & calc.notna() & (a > 0)
                err = ((a[m] - calc[m]).abs() / a[m])
                bad = err[err > float(chk["tol_pct"])]
                add(ds, name, "PASS" if len(bad) == 0 else "WARN",
                    f"可比 {int(m.sum())} 条，最大误差 {err.max():.2%}" if len(err) else "无可比样本",
                    f"{len(bad)}")
            elif t == "non_negative_strict":
                n = int((pd.to_numeric(sub[chk["col"]], errors="coerce") <= 0).sum())
                add(ds, name, "PASS" if n == 0 else "WARN", f"≤0 共 {n} 行", f"{n}")
            else:
                add(ds, name, "WARN", f"未实现的规则类型 {t}")
    return pd.DataFrame(out)


def main():
    cfg = load_sources()
    res = run_rules(cfg)
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    # 落盘 csv
    res.to_csv(OUT_DIR / "dq_results.csv", index=False, encoding="utf-8-sig")

    # 写库
    db = rel(cfg["paths"]["db"])
    if db.exists():
        conn = sqlite3.connect(db)
        conn.execute("DELETE FROM dq_results")
        res[["dataset", "rule", "status", "detail", "metric"]].to_sql("dq_results", conn, if_exists="append", index=False)
        conn.commit()
        conn.close()

    # 报告
    n_all, n_pass, n_warn, n_fail = len(res), (res.status == "PASS").sum(), (res.status == "WARN").sum(), (res.status == "FAIL").sum()
    lines = [
        "# 数据质量检查报告（数据契约自动校验）",
        "",
        f"- 生成时间：{datetime.now():%Y-%m-%d %H:%M}",
        f"- 规则文件：`config/dq_rules.yaml`；校验引擎：`warehouse/dq_check.py`",
        f"- 结果：**{n_all} 项检查：PASS {n_pass} / WARN {n_warn} / FAIL {n_fail}**",
        "",
        "| 数据集 | 检查项 | 结果 | 说明 |",
        "|---|---|---|---|",
    ]
    for _, r in res.iterrows():
        icon = {"PASS": "✅ PASS", "WARN": "⚠️ WARN", "FAIL": "❌ FAIL"}[r["status"]]
        lines.append(f"| {r['dataset']} | {r['rule']} | {icon} | {str(r['detail']).replace('|', '/')} |")
    lines += ["", "> 说明：WARN 不阻断流程，但需在看板/报告中披露；FAIL 表示违反数据契约，必须先修复数据或规则再出报告。"]
    (OUT_DIR / "数据质量检查报告.md").write_text("\n".join(lines), encoding="utf-8")

    print(f"DQ checks: {n_all} | PASS {n_pass} | WARN {n_warn} | FAIL {n_fail}")
    if n_fail:
        print(res[res.status == "FAIL"][["dataset", "rule", "detail"]].to_string())
    if n_warn:
        print(res[res.status == "WARN"][["dataset", "rule", "detail"]].to_string())


if __name__ == "__main__":
    main()
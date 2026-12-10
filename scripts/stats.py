# -*- coding: utf-8 -*-
"""数据处理常用计算：均值/RSD、线性回归、标准加入、回收率、LOD/LOQ、有效数字。

既能当库 import，也能在命令行直接算，结果按有效数字一次修约。

    python scripts/stats.py describe 1.023 1.031 1.018
    python scripts/stats.py regress --x 0,1,2,4 --y 0.02,0.21,0.40,0.79
    python scripts/stats.py stdadd --json stdadd.json
    python scripts/stats.py sigfig 0.0123456 --sig 3
"""
from __future__ import annotations

import argparse
import json
import math
from decimal import Decimal, ROUND_HALF_UP

import numpy as np

from _common import use_utf8_stdout


# 有效数字
def round_sig(x, sig=3):
    """按有效数字修约（四舍五入）。"""
    if x == 0 or not math.isfinite(x):
        return x
    exp = math.floor(math.log10(abs(x)))
    q = Decimal(10) ** (exp - sig + 1)
    return float(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP))


def fmt_sig(x, sig=3):
    """按有效数字格式化成字符串，保留整数位与小数位，不丢尾零。"""
    if x == 0:
        return "0"
    exp = math.floor(math.log10(abs(x)))
    decimals = max(0, sig - 1 - exp)
    return "%.*f" % (decimals, round_sig(x, sig))


# 描述统计
def describe(values):
    """返回均值、样本标准差（ddof=1）、RSD%。n<2 时 sd/rsd 为 None。"""
    v = np.asarray(values, dtype=float)
    n = len(v)
    mean = float(v.mean()) if n else float("nan")
    sd = float(v.std(ddof=1)) if n > 1 else None
    rsd = (sd / abs(mean) * 100.0) if (sd is not None and mean != 0) else None
    return {"n": n, "mean": mean, "sd": sd, "rsd": rsd,
            "min": float(v.min()) if n else None, "max": float(v.max()) if n else None}


# 回归
def regress(x, y, through_origin=False):
    """普通最小二乘 y = a + b x。返回斜率、截距、R²、残差、残差标准差。"""
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    if through_origin:
        b = float((x * y).sum() / (x * x).sum())
        a = 0.0
        resid = y - b * x
        ss_tot = float((y * y).sum())
    else:
        b, a = np.polyfit(x, y, 1)
        b, a = float(b), float(a)
        resid = y - (a + b * x)
        ss_tot = float(((y - y.mean()) ** 2).sum())
    ss_res = float((resid ** 2).sum())
    r2 = 1.0 - ss_res / ss_tot if ss_tot else float("nan")
    dof = len(x) - (1 if through_origin else 2)
    sy = math.sqrt(ss_res / dof) if dof > 0 else None
    return {"slope": b, "intercept": a, "r2": r2,
            "residuals": resid.tolist(), "sy": sy, "n": len(x)}


def lod_loq(sigma, slope):
    """LOD = 3σ/k，LOQ = 10σ/k；σ 需说明来源（空白或低浓度样品的标准差）。"""
    return 3.0 * sigma / slope, 10.0 * sigma / slope


# 回收率
def recovery(measured, original, spiked):
    """R = (加标样测定值 − 原样测定值) / 加标量 × 100%。"""
    return (measured - original) / spiked * 100.0


# 标准加入
def standard_addition(v0, c_std, v_std, signals, dilution=1.0):
    """考虑体积变化的标准加入法。

    v0 是**加标前的总体积**（试液 + 缓冲液 + 其它添加，不是取样体积）。
    逐点：V_i = v0 + v_std_i，Y_i = S_i·V_i，X_i = c_std·v_std_i
    回归 Y = k·c0·v0 + k·X  →  c0 = 截距 / (斜率 · v0)
    c0 是 v0 这份试液中的浓度；再乘 dilution 得到原样浓度。

    v_std 全为 0 或加标体积占比 <2% 时体积修正影响很小，但仍按逐点总体积算。
    """
    v_std = np.asarray(v_std, dtype=float)
    signals = np.asarray(signals, dtype=float)
    v_tot = v0 + v_std
    x = c_std * v_std
    y = signals * v_tot
    reg = regress(x, y)
    c0 = reg["intercept"] / (reg["slope"] * v0)
    return {"c0": c0, "c_sample": c0 * dilution, "slope": reg["slope"],
            "intercept": reg["intercept"], "r2": reg["r2"],
            "v_total": v_tot.tolist(), "x": x.tolist(), "y": y.tolist()}


# CLI
def _print_describe(d):
    print("n = %d" % d["n"])
    print("均值 = %s" % fmt_sig(d["mean"], 4))
    if d["sd"] is not None:
        print("SD = %s" % fmt_sig(d["sd"], 3))
        print("RSD = %.1f%%" % d["rsd"] if d["rsd"] >= 1 else "RSD = %.2f%%" % d["rsd"])
    print("范围 = %s ~ %s" % (fmt_sig(d["min"], 4), fmt_sig(d["max"], 4)))


def main():
    use_utf8_stdout()
    ap = argparse.ArgumentParser(description="实验数据常用计算")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("describe", help="均值 / SD / RSD")
    p.add_argument("values", nargs="+", type=float)

    p = sub.add_parser("regress", help="线性回归")
    p.add_argument("--x", required=True, help="逗号分隔")
    p.add_argument("--y", required=True, help="逗号分隔")
    p.add_argument("--through-origin", action="store_true")
    p.add_argument("--sig", type=int, default=3)

    p = sub.add_parser("stdadd", help="标准加入法（含体积修正）")
    p.add_argument("--json", required=True,
                   help='{"v0": 50.1, "c_std": 1e-3, "v_std": [...], '
                        '"signals": [...], "dilution": 1.0}；'
                        'v0 为加标前总体积（试液+缓冲+其它添加）')

    p = sub.add_parser("sigfig", help="按有效数字修约")
    p.add_argument("value", type=float)
    p.add_argument("--sig", type=int, default=3)

    args = ap.parse_args()

    if args.cmd == "describe":
        _print_describe(describe(args.values))
    elif args.cmd == "regress":
        x = [float(v) for v in args.x.split(",")]
        y = [float(v) for v in args.y.split(",")]
        r = regress(x, y, args.through_origin)
        print("斜率 = %s" % fmt_sig(r["slope"], args.sig))
        print("截距 = %s" % fmt_sig(r["intercept"], args.sig))
        print("R² = %.4f" % r["r2"])
        print("残差 = %s" % [round(v, 6) for v in r["residuals"]])
        if r["sy"] is not None:
            print("残差标准差 = %s" % fmt_sig(r["sy"], args.sig))
        if r["slope"]:
            lod, loq = lod_loq(r["sy"] or 0.0, r["slope"])
            print("若 σ 取残差标准差：LOD = %s，LOQ = %s" % (fmt_sig(lod, args.sig),
                                                        fmt_sig(loq, args.sig)))
    elif args.cmd == "stdadd":
        with open(args.json, encoding="utf-8") as f:
            d = json.load(f)
        v0 = d.get("v0", d.get("v_sample"))
        if v0 is None:
            raise SystemExit('JSON 缺 "v0"（加标前的总体积）')
        r = standard_addition(v0, d["c_std"], d["v_std"], d["signals"],
                              d.get("dilution", 1.0))
        print("回归 R² = %.4f" % r["r2"])
        print("试液浓度 c0 = %s" % fmt_sig(r["c0"], 3))
        print("原样浓度 = %s（稀释倍数 %s）" % (fmt_sig(r["c_sample"], 3), d.get("dilution", 1.0)))
        print("逐点总体积 = %s" % [round(v, 3) for v in r["v_total"]])
    elif args.cmd == "sigfig":
        print(fmt_sig(args.value, args.sig))


if __name__ == "__main__":
    main()

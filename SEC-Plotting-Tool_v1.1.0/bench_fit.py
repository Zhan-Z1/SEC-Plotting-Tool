#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
bench_fit.py — 对比 scipy.curve_fit 与自实现 LM 拟合的数值差异
==============================================================

这个项目早期用 scipy 做双高斯分解，后来换成自实现的 Levenberg-Marquardt
（`lmfit_self.py`），把 scipy 从依赖里去掉、exe 小了约 24 MB。

换内核这种事不能凭感觉，所以留了这个对照脚本：

  1. scipy.optimize.curve_fit（带边界约束）
  2. 自实现 LM + sin 变换边界映射（lmfit_self.fit_two_gauss）

逐项对比主峰 mu/sigma、肩 mu/sigma、肩/主面积比，**并且比较残差平方和（SSE）**。

用法
----
    python bench_fit.py                        # 用 sample/ 里的合成数据
    python bench_fit.py 你的数据.csv 你的数据2.xlsx
    python bench_fit.py 你的数据.csv --zero 24.5

需要装 scipy（只有这个对照脚本需要，主程序不需要）：

    python -m pip install scipy

判据说明
--------
双高斯对这类峰形的拟合平面非常平坦：参数可以在 1e-4 量级内自由滑动，
而残差几乎不变。所以**参数相对差本身不能作为判据**。

真正该看的是 SSE —— 谁的残差平方和更小，谁的解就更好。
"""
from __future__ import annotations

import argparse
import os
import sys

import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import sec_plot as S
from lmfit_self import fit_two_gauss

DEFAULT = [os.path.join(HERE, "sample", "demo_sec_trace.csv")]


def scipy_fit(t, a, apex, base):
    """scipy 版实现，作为对照基准。"""
    from scipy.optimize import curve_fit

    m = (t >= apex - 7) & (t <= apex + 6)
    x, y = t[m], a[m] - base
    if len(x) < 30:
        return None

    def g(x, A, mu, s):
        return A * np.exp(-0.5 * ((x - mu) / s) ** 2)

    def two(x, A1, m1, s1, A2, m2, s2):
        return g(x, A1, m1, s1) + g(x, A2, m2, s2)

    p0 = [y.max(), apex, 0.9, 0.35 * y.max(), apex - 2.5, 1.2]
    lo = [0, apex - 2, 0.2, 0, apex - 9, 0.3]
    hi = [1e4, apex + 2, 4.0, 1e4, apex - 0.5, 4.0]
    p, _ = curve_fit(two, x, y, p0=p0, maxfev=80000, bounds=(lo, hi))
    A1, m1, s1, A2, m2, s2 = p
    return dict(m1=m1, s1=s1, m2=m2, s2=s2,
                ratio=(A2 * s2) / (A1 * s1) if A1 * s1 else np.nan)


def _sse(x, y, r):
    """给定 mu/sigma，对幅度做线性最小二乘，返回残差平方和。"""
    G1 = np.exp(-0.5 * ((x - r["m1"]) / r["s1"]) ** 2)
    G2 = np.exp(-0.5 * ((x - r["m2"]) / r["s2"]) ** 2)
    M = np.vstack([G1, G2]).T
    amp, *_ = np.linalg.lstsq(M, y, rcond=None)
    return float(np.sum((M @ amp - y) ** 2))


def _load(path, zero):
    """读文件并按给定零点归一化，返回 (t, a280, apex, base)。"""
    raw = S.load(path)
    if zero is None:
        z, note, conf, usable = S.detect_zero(raw, verbose=False)
        if not usable:
            raise SystemExit(f"{os.path.basename(path)}：判不出上样位置，"
                             f"请用 --zero 指定")
        print(f"  （自动判定上样位置 {z:.2f} mL）")
    else:
        z = float(zero)
    d = S.normalize(raw, z, 24.0, 8.0)
    st = S.peak_stats(d["t"], d["a280"])
    return d["t"], d["a280"], st["apex_t"], st["base"]


def main():
    ap = argparse.ArgumentParser(description="scipy 与自实现 LM 的拟合对照")
    ap.add_argument("files", nargs="*", help="数据文件（默认用 sample/ 里的合成数据）")
    ap.add_argument("--zero", default=None,
                    help="上样位置 mL；不给则自动判定")
    args = ap.parse_args()

    files = args.files or DEFAULT
    files = [f for f in files if os.path.exists(f)]
    if not files:
        raise SystemExit("没有可用的数据文件")

    print("=" * 74)
    print("双高斯分解：scipy.curve_fit  vs  自实现 LM")
    print("=" * 74)

    rows = []
    sse_gain = []
    for path in files:
        print(f"\n{os.path.basename(path)}")
        try:
            t, a, apex, base = _load(path, args.zero)
        except SystemExit as e:
            print(f"  跳过：{e}")
            continue
        except Exception as e:                       # noqa: BLE001
            print(f"  读入失败：{e}")
            continue

        print(f"  主峰 {apex:.2f} mL   基线 {base:+.2f} mAU")
        r1 = scipy_fit(t, a, apex, base)
        r2 = fit_two_gauss(t, a, apex, base)
        if r1 is None or r2 is None:
            print("  拟合失败")
            continue

        print(f"  {'参数':<10}{'scipy':>14}{'自实现':>14}{'相对差':>12}")
        for k in ("m1", "s1", "m2", "s2", "ratio"):
            v1, v2 = r1[k], r2[k]
            rel = abs(v2 - v1) / (abs(v1) + 1e-12)
            print(f"  {k:<10}{v1:14.8f}{v2:14.8f}{rel:12.2e}")
            rows.append(rel)

        m = (t >= apex - 7) & (t <= apex + 6)
        x, y = t[m], a[m] - base
        s1_ = _sse(x, y, r1)
        s2_ = _sse(x, y, r2)
        print(f"  SSE       {s1_:18.6f}{s2_:14.6f}"
              f"{'   自实现更优' if s2_ < s1_ else '   两解等价'}")
        sse_gain.append((s1_ - s2_) / s1_)

        a1, a2 = r1["ratio"] * 100, r2["ratio"] * 100
        print(f"  报告显示：肩/主  scipy {a1:.1f}%  自实现 {a2:.1f}%  "
              f"{'一致' if f'{a1:.1f}' == f'{a2:.1f}' else '★不一致★'}")

    if not rows:
        raise SystemExit("没有成功拟合的数据")

    worst = max(rows)
    print("\n" + "=" * 74)
    print(f"参数最大相对偏差 {worst:.3e}")
    print("  注：这个值在 1e-4 量级是正常的。双高斯对这类峰形的拟合平面很平坦，")
    print("      参数可以滑动而残差几乎不变，所以参数偏差本身不说明问题。")

    g = min(sse_gain)
    print(f"拟合优度：自实现 SSE 相对改善 {g:+.3e}"
          f"（{'不劣于' if g >= -1e-9 else '劣于'} scipy）")
    print("\n结论：" + ("数值等价，可以不用 scipy"
                      if g >= -1e-9 else "拟合变差，建议保留 scipy"))
    print("=" * 74)


if __name__ == "__main__":
    main()

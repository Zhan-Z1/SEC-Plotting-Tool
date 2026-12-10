#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
lmfit_self.py — 自实现的 Levenberg-Marquardt 双高斯拟合
=======================================================

目的：替代 `scipy.optimize.curve_fit`，从而把 scipy 整个从打包里去掉
（scipy + scipy.libs 约 24 MB，占当前 exe 体积的三分之一）。

只实现本项目用得到的那一点功能：
- 双高斯模型（主峰 + 左肩）
- 带边界约束（用 sin 变换把无界变量映射进区间，不用仿射缩放）
- LM 迭代 + 数值雅可比

用法：

    from lmfit_self import fit_two_gauss
    r = fit_two_gauss(t, a, apex, base)
    # r: dict(main={mu,sigma,area}, shoulder={...}, ratio, apex_ratio)

数值是否与 scipy 一致，用 `bench_fit.py` 验证。
"""
from __future__ import annotations

import numpy as np


def _gauss(x, A, mu, s):
    return A * np.exp(-0.5 * ((x - mu) / s) ** 2)


def _two_gauss(x, p):
    A1, m1, s1, A2, m2, s2 = p
    return _gauss(x, A1, m1, s1) + _gauss(x, A2, m2, s2)


def _to_internal(p, lo, hi):
    """把带界变量映射到 (-inf, inf)：p = lo + (hi-lo)*(sin(u)+1)/2。"""
    frac = (p - lo) / (hi - lo)
    frac = np.clip(frac, 1e-9, 1 - 1e-9)
    return np.arcsin(2 * frac - 1)


def _to_external(u, lo, hi):
    return lo + (hi - lo) * (np.sin(u) + 1) / 2


def _jacobian(f, u, lo, hi, r0, eps=1e-7):
    """数值雅可比（中心差分）。"""
    n = len(u)
    J = np.empty((r0.size, n))
    for i in range(n):
        du = np.zeros(n)
        step = eps * max(1.0, abs(u[i]))
        du[i] = step
        fp = f(_to_external(u + du, lo, hi))
        fm = f(_to_external(u - du, lo, hi))
        J[:, i] = (fp - fm) / (2 * step)
    return J


def fit_two_gauss(t, a, apex, base, max_iter=600, tol=1e-14):
    """双高斯分解，返回结构与 sec_plot.shoulder_fit 一致。

    失败（点数太少、非有限值）返回 None，调用方需自行处理。
    """
    m = (t >= apex - 7) & (t <= apex + 6)
    x, y = np.asarray(t[m], float), np.asarray(a[m], float) - base
    if x.size < 30 or not np.isfinite(y).all():
        return None

    p0 = np.array([y.max(), apex, 0.9, 0.35 * y.max(), apex - 2.5, 1.2], float)
    lo = np.array([1e-6, apex - 2, 0.2, 1e-6, apex - 9, 0.3], float)
    hi = np.array([1e4, apex + 2, 4.0, 1e4, apex - 0.5, 4.0], float)
    p0 = np.clip(p0, lo + 1e-9, hi - 1e-9)

    u = _to_internal(p0, lo, hi)

    def resid(uu):
        return _two_gauss(x, _to_external(uu, lo, hi)) - y

    r = resid(u)
    cost = float(r @ r)
    lam = 1e-3

    for _ in range(max_iter):
        J = _jacobian(lambda pp: _two_gauss(x, pp), u, lo, hi, r)
        # LM 正规方程： (JᵀJ + λ·diag(JᵀJ)) δ = −Jᵀr
        JTJ = J.T @ J
        g = J.T @ r
        diag = np.maximum(np.diag(JTJ), 1e-12)
        A = JTJ + lam * np.diag(diag)
        try:
            delta = np.linalg.solve(A, -g)
        except np.linalg.LinAlgError:
            break

        u_new = u + delta
        r_new = resid(u_new)
        cost_new = float(r_new @ r_new)

        if cost_new < cost:
            # 接受：收敛判据看「梯度范数」和「步长」，
            # 只看 cost 相对变化会过早停在大约 1e-4 的精度上
            u, r, cost = u_new, r_new, cost_new
            lam = max(lam * 0.3, 1e-14)
            gnorm = float(np.linalg.norm(g))
            if gnorm < 1e-12 or np.linalg.norm(delta) < 1e-13:
                break
        else:
            # 拒绝：加大阻尼重试
            lam *= 10.0
            if lam > 1e12:
                break

    p = _to_external(u, lo, hi)
    A1, m1, s1, A2, m2, s2 = p
    area1 = A1 * s1 * np.sqrt(2 * np.pi)
    area2 = A2 * s2 * np.sqrt(2 * np.pi)
    return dict(A1=float(A1), A2=float(A2),
                m1=float(m1), s1=float(s1), m2=float(m2), s2=float(s2),
                area1=float(area1), area2=float(area2),
                ratio=float(area2 / area1) if area1 else float("nan"),
                apex_ratio=float(A2 / A1) if A1 else float("nan"))

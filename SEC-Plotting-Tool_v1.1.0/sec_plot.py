#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
sec_plot.py — ÄKTA/UNICORN 分子筛（SEC）出图与定量工具
=========================================================

设计原则（踩过大坑之后定下的）：
  ★ 零点永远不猜。缺失时直接报错并列出证据，要求显式给 --zero。
    坑：用 UV Autozero 跳变反推上样点，推出的值与真实进样量差了近 2 mL，
    导致整轮「峰前移」结论全部作废。
    Autozero 只是检测器调零，不等于进样。

用法
----
单批：
    python sec_plot.py run1.xlsx --zero 12.00 --out ./出图

多批叠加（顺序即图例顺序）：
    python sec_plot.py a.xlsx b.csv --zero 12.00,0 --label "First run" "Second run" --out ./出图

仅诊断、不出终图（看原始坐标里上样点在哪）：
    python sec_plot.py a.xlsx --diag

参数
----
--zero    上样体积（mL），逗号分隔对应每个文件；`auto` 表示数据已归零
--label   图例名，逗号或空格分隔
--flow    流速 mL/min，只写进报告
--out     输出目录
--col     柱型号：s75（默认）/ s200，决定 Vt、V0 与标定曲线
--vt/--v0 手工覆盖柱体积/外水体积
--diag    只出原始坐标诊断图
"""
from __future__ import annotations

import argparse
import csv
import os
import sys

import numpy as np

# ----------------------------------------------------------------- 版本信息
# 写进 xlsx 里，方便日后知道这张表是哪版程序、谁出的
APP_NAME = "SEC Plotting Tool"
APP_VER = "1.1.0"
AUTHOR = "ZHAN"

# ----------------------------------------------------------------- 柱参数
COLUMNS = {
    # 型号: (Vt, V0, 标定斜率, 标定截距)  log10(MW) = k*Kav + b
    "s75":  (24.0, 8.0, -1.791, 5.242),
    "s200": (24.0, 8.0, -1.630, 5.850),   # 粗略，建议用实测标定覆盖
}

C_ORANGE = "#E8704D"     # 主色，暖橙
C_GREEN = "#559033"      # 副色，压深一档的绿（与橙拉开灰度差，见 README）
C_GREY = "0.62"
C_ANNOT = "0.35"

# 通道名归一化
CH_UV280 = "UV280"
CH_UV260 = "UV260"
CH_FRAC = "Fraction"
CH_INJ = "Injection"
CH_COND = "Cond"

_NAME_MAP = {
    "uv 1_280": CH_UV280, "uv1_280": CH_UV280, "uv_280": CH_UV280,
    "uv 280": CH_UV280, "uv280": CH_UV280,
    "uv 2_260": CH_UV260, "uv2_260": CH_UV260, "uv_260": CH_UV260,
    "uv 260": CH_UV260, "uv260": CH_UV260,
    "fraction": CH_FRAC, "injection": CH_INJ, "cond": CH_COND,
    "conductivity": CH_COND,
}


# ================================================================ 读取
def _fnum(v):
    if v is None:
        return None
    s = str(v).strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _rows_from_delimited(path):
    with open(path, encoding="utf-8", errors="replace") as f:
        head = f.readline()
    delim = "\t" if head.count("\t") > head.count(",") else ","
    with open(path, encoding="utf-8", errors="replace") as f:
        return [list(r) for r in csv.reader(f, delimiter=delim)]


def _rows_from_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    rows = []
    for ws in wb.worksheets[:1]:
        for r in ws.iter_rows(values_only=True):
            rows.append(["" if c is None else c for c in r])
    wb.close()
    return rows


def _split_channels(rows):
    """定位「单位行」（首格为 ml），上一行是通道名，下一行起是数据。

    兼容 .asc(tab) / .csv(逗号) / .xlsx(前有中文说明行)。
    按**表头文字**定位列，不写死列号——用户重导时列布局会变。
    """
    unit_row = None
    for i, r in enumerate(rows[:12]):
        if r and str(r[0]).strip().lower() == "ml":
            unit_row = i
            break
    if unit_row is None:
        raise ValueError("找不到单位行（首格应为 'ml'），文件格式无法识别")

    name_row = rows[unit_row - 1] if unit_row >= 1 else [""] * len(rows[unit_row])
    ncol = max(len(rows[unit_row]), len(name_row))

    groups = {}
    for c in range(ncol):
        raw = str(name_row[c]).strip() if c < len(name_row) else ""
        key = _NAME_MAP.get(raw.lower())
        if key:
            groups.setdefault(key, []).append((c, c + 1))

    body = [r for r in rows[unit_row + 1:]
            if r and str(r[0]).strip() and _fnum(r[0]) is not None]
    return groups, body


def _pairs(body, ab):
    a, b = ab
    out = []
    for r in body:
        if len(r) <= b:
            continue
        x, y = _fnum(r[a]), _fnum(r[b])
        if x is not None and y is not None:
            out.append((x, y))
    out.sort()
    return np.array(out) if out else np.empty((0, 2))


def _labeled(body, ab):
    a, b = ab
    out = []
    for r in body:
        if len(r) <= b:
            continue
        x = _fnum(r[a])
        lab = str(r[b]).strip().strip('"')
        if x is not None and lab:
            out.append((x, lab))
    out.sort()
    return out


def load(path):
    """读一个 UNICORN 导出文件，返回统一结构。"""
    ext = os.path.splitext(path)[1].lower()
    rows = _rows_from_xlsx(path) if ext in (".xlsx", ".xlsm") else _rows_from_delimited(path)
    groups, body = _split_channels(rows)

    if CH_UV280 not in groups:
        raise ValueError(f"{os.path.basename(path)}: 找不到 UV 1_280 通道")

    uv280 = _pairs(body, groups[CH_UV280][0])
    uv260 = _pairs(body, groups[CH_UV260][0]) if CH_UV260 in groups else np.empty((0, 2))
    frac = _labeled(body, groups[CH_FRAC][0]) if CH_FRAC in groups else []
    inj = _labeled(body, groups[CH_INJ][0]) if CH_INJ in groups else []

    meta = {
        "path": path,
        "name": os.path.basename(path),
        "ext": ext,
        # 每个通道有几组（xlsx 里常有「原始+修正」两套）
        "n_frac_groups": len(groups.get(CH_FRAC, [])),
        "n_inj_groups": len(groups.get(CH_INJ, [])),
        "has_cond": CH_COND in groups,
    }
    return dict(uv280=uv280, uv260=uv260, frac=frac, inj=inj, meta=meta)


# ================================================================ 零点
def detect_zero(d, verbose=True):
    """判定上样体积。返回 (zero, 判定依据, 置信度, 是否已可用)。

    置信度：
      confirmed  —— Injection 通道有非空标签，或数据本身从 0 起且基线近 0
      ambiguous  —— 无法确定，必须外部给 --zero
    """
    raw = d["uv280"][:, 0]
    a = d["uv280"][:, 1]
    span = float(raw.max() - raw.min())
    a0 = float(a[0])
    v0 = float(raw.min())

    # 证据 1：Injection 通道（最硬）。值本身是进样位置（原始坐标）
    inj_valid = [x for x, lab in d["inj"] if lab and lab.lower() not in ("", "none")]
    if inj_valid:
        z = float(max(inj_valid))
        note = (f"Injection 通道标记 = {z:.3f} mL（原始坐标，共 {len(inj_valid)} 个标记）")
        return z, note, "confirmed", True

    # 证据 2：数据本身已归零 —— 起点 0 附近 + 基线近 0 + 跨度小于 2 个柱体积
    if v0 < 1.5 and abs(a0) < 3.0 and span < 30.0:
        note = (f"数据已按进样归零（起点 {v0:.3f} mL, 首点 {a0:+.2f} mAU, "
                f"跨度 {span:.1f} mL < 30）；无需偏移")
        return v0, note, "confirmed", True

    # 无法确定
    n_inj = len(d["inj"])
    inj_desc = ("Injection 通道缺失" if n_inj == 0
                else f"Injection 有 {n_inj} 个位置但标签全为空")
    note = (f"起点 {v0:.3f} mL、首点 {a0:+.2f} mAU、跨度 {span:.1f} mL；"
            f"{inj_desc}。数据很可能仍在「程序启动」坐标系下，无法自动推断进样点")
    return None, note, "ambiguous", False


# ================================================================ 归一化
def normalize(d, zero, vt, v0_col):
    uv280 = d["uv280"]
    raw, a280 = uv280[:, 0], uv280[:, 1]

    if d["uv260"].size:
        a260 = np.interp(raw, d["uv260"][:, 0], d["uv260"][:, 1])
    else:
        a260 = np.full(len(raw), np.nan)

    t = raw - zero
    keep = t >= -0.05
    t, a280, a260, raw = t[keep], a280[keep], a260[keep], raw[keep]

    # Fraction 通道：可能仍在原始坐标，也可能已同步。用与 UV 的范围重叠判断
    frac = d["frac"]
    starts = [(x, lab) for x, lab in frac if lab.isdigit()]
    frac_aligned = False
    if starts:
        fx = np.array([x for x, _ in starts])
        overlap_raw = np.mean((fx >= raw.min() - 1) & (fx <= raw.max() + 1))
        overlap_t = np.mean((fx >= t.min() - 1) & (fx <= t.max() + 1))
        if overlap_raw >= 0.8 and overlap_t < 0.5:
            starts = [(x - zero, lab) for x, lab in starts]
            frac_aligned = True
        starts.sort()

    tube = np.array([""] * len(t), dtype=object)
    for i, (m, lab) in enumerate(starts):
        end = starts[i + 1][0] if i + 1 < len(starts) else 1e9
        tube[(t >= m) & (t < end)] = lab

    return dict(t=t, a280=a280, a260=a260, raw=raw,
                starts=starts, frac_shifted=frac_aligned)


# ================================================================ 定量
def baseline_of(t, a, lo=0.5, hi=7.0):
    m = (t >= lo) & (t <= hi)
    return float(np.median(a[m])) if m.any() else 0.0


def peak_stats(t, a):
    i = int(np.argmax(a))
    apex_t, apex_y = float(t[i]), float(a[i])
    base = baseline_of(t, a)
    half = (apex_y + base) / 2.0

    left = t[(t < apex_t) & (a >= half)]
    right = t[(t > apex_t) & (a >= half)]
    if len(left) and len(right):
        lw = apex_t - float(left.min())
        rw = float(right.max()) - apex_t
        fwhm = lw + rw
    else:
        lw = rw = fwhm = np.nan

    return dict(idx=i, apex_t=apex_t, apex_y=apex_y, base=base,
                height=apex_y - base, fwhm=fwhm, lw=lw, rw=rw,
                skew=(lw / rw) if rw and not np.isnan(rw) else np.nan)


def _now_str():
    """生成时间戳，写进 xlsx 便于日后追溯。"""
    from datetime import datetime
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _trapz(y, x):
    """梯形积分。自己实现，不依赖 np.trapz——

    np.trapz 在 numpy 2.0 起废弃、2.x 里移除（改叫 np.trapezoid），
    而这台机器是 numpy 1.26、打包用的干净环境是 2.5，两边都得能跑。
    """
    y = np.asarray(y, dtype=float)
    x = np.asarray(x, dtype=float)
    if y.size < 2:
        return 0.0
    return float(np.sum((y[:-1] + y[1:]) * 0.5 * np.diff(x)))


def segment_areas(t, a, a260, base, cuts=(8.0, 11.8, 16.0, 19.0)):
    """按固定切点分区积分，返回 {区名: (面积, 占比, A260/A280)}。"""
    out = {}
    edges = list(cuts)
    names = ["前肩", "主峰", "拖尾"]
    total = 0.0
    for k in range(len(edges) - 1):
        lo, hi = edges[k], edges[k + 1]
        m = (t >= lo) & (t <= hi)
        if not m.any():
            continue
        s = float(_trapz(a[m] - base, t[m]))
        total += s
    for k in range(len(edges) - 1):
        lo, hi = edges[k], edges[k + 1]
        m = (t >= lo) & (t <= hi)
        if not m.any():
            continue
        s = float(_trapz(a[m] - base, t[m]))
        ratio = (float(np.nanmean(a260[m]) / np.nanmean(a[m]))
                 if np.isfinite(a260).any() and np.nanmean(a[m]) > 0.3 else np.nan)
        out[names[k]] = dict(area=s, frac=(s / total if total else np.nan),
                             ratio=ratio, lo=lo, hi=hi)
    out["total"] = total
    return out


def shoulder_fit(t, a, apex, base):
    """双高斯分解：主峰 + 左肩。失败返回 None。

    拟合内核是自实现的 LM（`lmfit_self.fit_two_gauss`），不再依赖
    scipy —— exe 体积从 70 MB 降到 ~46 MB。数值等价性见 `bench_fit.py`：
    两条实测数据上 SSE 不劣于 scipy，报告显示的肩/主占比一位小数完全一致。
    """
    try:
        from lmfit_self import fit_two_gauss
    except ImportError:
        return None
    try:
        r = fit_two_gauss(t, a, apex, base)
    except Exception:
        return None
    if not r:
        return None

    return dict(main=dict(mu=r["m1"], sigma=r["s1"], area=r["area1"]),
                shoulder=dict(mu=r["m2"], sigma=r["s2"], area=r["area2"]),
                ratio=r["ratio"], apex_ratio=r["apex_ratio"])


def kav(ve, vt, v0c):
    return (ve - v0c) / (vt - v0c)


def mw_from_kav(k, slope, intercept):
    return 10 ** (slope * k + intercept)


# ================================================================ 绘图
def _style(plt, figsize=(3.35, 2.55), xlabel="Volume (mL)"):
    plt.rcParams.update({
        "font.family": "Arial", "font.size": 7.5,
        "axes.linewidth": 0.8, "axes.unicode_minus": False,
        "pdf.fonttype": 42, "ps.fonttype": 42,
    })
    fig, ax = plt.subplots(figsize=figsize)
    fig.subplots_adjust(left=0.170, right=0.985, top=0.955, bottom=0.205)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("left", "bottom"):
        ax.spines[s].set_linewidth(0.8)
        ax.spines[s].set_color("black")
    ax.tick_params(direction="out", length=2.6, width=0.8, labelsize=7.5,
                   top=False, right=False, pad=2)
    ax.set_xlabel(xlabel, fontsize=8, labelpad=2)
    ax.set_ylabel("Absorbance at 280 nm (mAU)", fontsize=8, labelpad=2)
    return fig, ax


def _legend(plt, ax, entries, x_right, y1, y2=None, fs=7.0, seg=1.30, gap=0.25):
    """右上角图例：短线段 + 同色文字，多行左对齐。

    y2 省略时按单行处理。整块右缘对齐到 x_right，行内起点统一，
    这样两行文字长短不一时左边缘也齐（而不是右对齐参差）。
    """
    fig = ax.figure
    fig.canvas.draw()
    r = fig.canvas.get_renderer()
    inv = ax.transData.inverted()

    probe_lab, probe_col = max(entries, key=lambda e: len(e[0]))
    probe = ax.text(x_right, y1, probe_lab, fontsize=fs, color=probe_col,
                    ha="right", va="center")
    bb = probe.get_window_extent(renderer=r)
    w = inv.transform((bb.x1, bb.y1))[0] - inv.transform((bb.x0, bb.y0))[0]
    probe.remove()

    x_text = x_right - w
    x_seg0 = x_text - gap - seg
    ys = [y1] if y2 is None else [y1, y2]
    for (lab, col), y in zip(entries, ys):
        ax.plot([x_seg0, x_seg0 + seg], [y, y], color=col, lw=1.4,
                solid_capstyle="butt", clip_on=False)
        ax.text(x_text, y, lab, fontsize=fs, color=col, ha="left", va="center")


PREVIEW_DIR = None       # 设了目录就顺手存一份低分辨率 PNG 供界面预览


def _save(fig, plt, path):
    """只写 PDF —— 矢量、字体可编辑，期刊与组会通用。

    PREVIEW_DIR 有值时额外写一份同名 .png 到那里（给 GUI 缩略图用，
    不污染用户的输出目录）。
    """
    if not path.lower().endswith(".pdf"):
        path = os.path.splitext(path)[0] + ".pdf"
    fig.savefig(path)
    if PREVIEW_DIR:
        try:
            os.makedirs(PREVIEW_DIR, exist_ok=True)
            png = os.path.join(PREVIEW_DIR,
                               os.path.splitext(os.path.basename(path))[0] + ".png")
            fig.savefig(png, dpi=110)
        except Exception:
            pass
    plt.close(fig)
    return path


def plot_single(plt, d, st, out_pdf, color=C_ORANGE, note=False, label=None):
    """单批曲线。note=True 时加峰位虚线 + 标注；label 给单批也上图例。"""
    fig, ax = _style(plt)
    ymax = float(d["a280"].max())
    top = ymax * (1.30 if label else 1.15)
    ax.set_ylim(min(-6, st["base"] - 5), top)
    ax.set_xlim(0, min(float(d["t"].max()), 25.5))
    ax.plot(d["t"], d["a280"], color=color, lw=1.0,
            solid_capstyle="round", zorder=3)

    if note:
        ax.axvline(st["apex_t"], ls=":", lw=0.7, color=color, zorder=2)
        ax.text(st["apex_t"] + 0.4, st["apex_y"] * 1.01,
                f"{st['apex_t']:.2f} mL", fontsize=7, color=color,
                ha="left", va="bottom")
    if label:
        _legend(plt, ax, [(label, color)], x_right=ax.get_xlim()[1] * 0.985,
                y1=top * 0.975)
    return _save(fig, plt, out_pdf)


def _peak_labels(ax, runs, colors, top):
    """峰顶标注：高的放峰顶右侧，其余放左侧，统一加白底避免压线。"""
    order = sorted(range(len(runs)), key=lambda i: -runs[i]["stats"]["apex_y"])
    for rank, i in enumerate(order):
        r, c = runs[i], colors[i]
        st = r["stats"]
        ax.axvline(st["apex_t"], ls=":", lw=0.7, color=c, zorder=2)
        if rank == 0:
            x, y, ha = st["apex_t"] + 0.40, st["apex_y"] * 1.01, "left"
        else:
            x, y = st["apex_t"] - 0.60, st["apex_y"] * (0.52 - 0.05 * rank)
            ha = "right"
        ax.text(x, y, f"{st['apex_t']:.2f} mL", fontsize=7, color=c,
                ha=ha, va="center", zorder=5,
                bbox=dict(boxstyle="square,pad=0.15", fc="white",
                          ec="none", alpha=0.85))


def plot_overlay(plt, runs, out_pdf, align=False, colors=None):
    """多批叠加。align=False 绝对体积版；True 峰顶对齐版。

    colors 可指定每批颜色（GUI 里让用户自己选）；不给就用默认色板。
    """
    colors = list(colors) if colors else [C_GREEN, C_ORANGE, "#2E6FB7",
                                          "#8B5CF6", "#B45309"]
    while len(colors) < len(runs):
        colors.append("#666666")
    entries = [(r["label"], c) for r, c in zip(runs, colors)]
    ymax = max(float(r["data"]["a280"].max()) for r in runs)
    top = ymax * 1.30

    if align:
        fig, ax = _style(plt, xlabel="Volume relative to peak apex (mL)")
        ax.set_ylim(min(-6, -8), top)
        for r, c in zip(runs, colors):
            ax.plot(r["data"]["t"] - r["stats"]["apex_t"], r["data"]["a280"],
                    color=c, lw=1.0, zorder=3)
        ax.axvline(0, ls=":", lw=0.6, color="0.55", zorder=1)
        lo = max(-13, min(-r["stats"]["apex_t"] for r in runs))
        ax.set_xlim(lo, 12)
        x_right = 11.6
    else:
        fig, ax = _style(plt)
        ax.set_ylim(min(-6, -8), top)
        for r, c in zip(runs, colors):
            ax.plot(r["data"]["t"], r["data"]["a280"], color=c, lw=1.0,
                    solid_capstyle="round", zorder=3)
        _peak_labels(ax, runs, colors, top)
        apexes = [r["stats"]["apex_t"] for r in runs]
        if len(apexes) == 2:
            dlt = apexes[0] - apexes[1]
            if abs(dlt) >= 0.35:
                ax.annotate("", xy=(apexes[1], top * 0.92),
                            xytext=(apexes[0], top * 0.92),
                            arrowprops=dict(arrowstyle="<->", lw=0.7,
                                            color=C_ANNOT, shrinkA=0,
                                            shrinkB=0, mutation_scale=6))
                ax.text(np.mean(apexes), top * 0.925, f"\u0394 {abs(dlt):.2f} mL",
                        ha="center", va="bottom", fontsize=7, color=C_ANNOT)
            else:
                ax.text(min(apexes) - 0.4, top * 0.86,
                        f"\u0394 {abs(dlt):.2f} mL", ha="right", va="center",
                        fontsize=7, color=C_ANNOT)
        ax.set_xlim(0, min(max(float(r["data"]["t"].max()) for r in runs), 25.5))
        x_right = ax.get_xlim()[1] * 0.985

    # 图例：右上角，短线段 + 同色文字，两行左对齐（与最终交付图一致）
    _legend(plt, ax, entries, x_right=x_right, y1=top * 0.975, y2=top * 0.905)
    return _save(fig, plt, out_pdf)


def plot_diag(plt, d, zero_guess, out_png):
    """原始坐标诊断图：标出 Autozero 跳变，帮用户自己找进样点。

    图内一律英文 —— Arial 没有中文字形，会渲染成方框。
    """
    raw = d["uv280"][:, 0]
    a = d["uv280"][:, 1]
    fig, ax = _style(plt, figsize=(6.7, 3.2), xlabel="Original volume (mL)")
    ax.plot(raw, a, color=C_GREY, lw=0.8)

    jumps = np.where(np.abs(np.diff(a)) > 3)[0]
    for j in jumps:
        ax.axvline(raw[j], ls="--", lw=0.8, color="#C0392B")
        ax.text(raw[j], a.max() * 0.95,
                f" step {a[j]:.1f} -> {a[j+1]:.2f}\n at {raw[j]:.2f} mL",
                fontsize=6.5, color="#C0392B", ha="left", va="top")
        ok = abs(a[j + 1]) < 0.05
        ax.text(raw[j], a.max() * 0.72,
                "  Autozero (detector zeroing)\n  NOT necessarily the injection point"
                if ok else "  possible injection step",
                fontsize=6.5, color="#C0392B", ha="left", va="top")
    if zero_guess is not None:
        ax.axvline(zero_guess, ls="-", lw=1.0, color=C_ORANGE)
        ax.text(zero_guess, a.min(), f" zero = {zero_guess:.2f} mL", fontsize=7,
                color=C_ORANGE, va="bottom")
    ax.set_title("Diagnostic: original coordinates", fontsize=8)
    # 诊断图是要人眼看、在界面里预览的，单独出 PNG
    path = os.path.splitext(out_png)[0] + ".png"
    fig.savefig(path, dpi=200)
    plt.close(fig)
    return path


# ================================================================ 报告
def _col_params(args):
    """返回 (Vt, V0, slope, intercept)，命令行覆盖优先。"""
    vt, v0c, slope, inter = COLUMNS[args.col]
    vt = args.vt if args.vt is not None else vt
    v0c = args.v0 if args.v0 is not None else v0c
    return vt, v0c, slope, inter


def print_report(runs, args):
    vt, v0c, _, _ = _col_params(args)
    print()
    print("=" * 78)
    print("SEC 分析结果")
    print("=" * 78)
    for r in runs:
        d, st, seg = r["data"], r["stats"], r["seg"]
        print(f"\n【{r['label']}】  {os.path.basename(r['meta']['path'])}")
        print(f"  数据       {len(d['t'])} 点  {d['t'].min():.2f} – {d['t'].max():.2f} mL"
              f"  步长中位 {np.median(np.diff(d['t']))*1000:.1f} µL")
        print(f"  零点       {r['zero_note']}")
        print(f"  Fraction   {'已同步(-zero)' if d['frac_shifted'] else '原坐标/无'}"
              f"  {len(d['starts'])} 管")
        print(f"  主峰       {st['apex_t']:.2f} mL   {st['apex_y']:.1f} mAU"
              f"   峰高 {st['height']:.1f}")
        print(f"  基线       {st['base']:+.2f} mAU")
        print(f"  FWHM       {st['fwhm']:.2f} mL   左 {st['lw']:.2f} / 右 {st['rw']:.2f}"
              f"   半宽比 {st['skew']:.2f}")
        k = kav(st["apex_t"], vt, v0c)
        mw = mw_from_kav(k, r["cal"][0], r["cal"][1])
        print(f"  Kav        {k:.3f}    表观 MW ≈ {mw/1000:.1f} kDa"
              f"  ({args.col.upper()} 标定)")
        if r["shoulder"]:
            s = r["shoulder"]
            print(f"  双高斯     主 mu {s['main']['mu']:.2f} σ {s['main']['sigma']:.2f}"
                  f" | 肩 mu {s['shoulder']['mu']:.2f} σ {s['shoulder']['sigma']:.2f}"
                  f" | 肩/主 {100*s['ratio']:.1f}%")
        print(f"  分区面积   (切点 8 / 11.8 / 16 / 19 mL)")
        for k2 in ("前肩", "主峰", "拖尾"):
            if k2 in seg:
                v = seg[k2]
                rt = "" if not np.isfinite(v["ratio"]) else f"  A260/A280 {v['ratio']:.3f}"
                print(f"      {k2}  {v['lo']:>4.1f}–{v['hi']:<4.1f}"
                      f" {v['area']:7.1f} mAU·mL  {100*v['frac']:5.1f}%{rt}")
        print(f"      合计          {seg['total']:7.1f} mAU·mL")

    if len(runs) >= 2:
        print("\n" + "-" * 78)
        print("批次对比")
        print("-" * 78)
        base = runs[0]
        print(f"  {'指标':<14}", end="")
        for r in runs:
            print(f"{r['label'][:16]:>18}", end="")
        print()
        rows = [
            ("主峰 (mL)", lambda r: f"{r['stats']['apex_t']:.2f}"),
            ("峰高 (mAU)", lambda r: f"{r['stats']['apex_y']:.1f}"),
            ("FWHM (mL)", lambda r: f"{r['stats']['fwhm']:.2f}"),
            ("半宽比 左/右", lambda r: f"{r['stats']['skew']:.2f}"),
            ("Kav", lambda r: f"{kav(r["stats"]["apex_t"], vt, v0c):.3f}"),
            ("前肩占比", lambda r: f"{100*r['seg']['前肩']['frac']:.1f}%" if "前肩" in r["seg"] else "—"),
            ("峰形对称度", lambda r: f"{100*r['seg']['主峰']['frac']:.1f}%"),
            ("总面积", lambda r: f"{r['seg']['total']:.1f}"),
        ]
        for name, fn in rows:
            print(f"  {name:<14}", end="")
            for r in runs:
                print(f"{fn(r):>18}", end="")
            print()
        dlt = runs[0]["stats"]["apex_t"] - runs[-1]["stats"]["apex_t"]
        print(f"\n  峰位差 = {dlt:+.2f} mL", end="")
        print("   → 基本重合（<0.1 mL）" if abs(dlt) < 0.1
              else "   → 存在真实位移" if abs(dlt) >= 0.3
              else "   → 轻微差异")
        print(f"  总面积比 = {runs[-1]['seg']['total']/runs[0]['seg']['total']:.3f}")
    print()


def write_xlsx(runs, path, args):
    vt, v0c, _, _ = _col_params(args)
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    except ImportError:
        print("跳过 xlsx（未安装 openpyxl）")
        return

    HDR = PatternFill("solid", fgColor="4F6228")
    HF = Font(bold=True, color="FFFFFF")
    TH = Side(style="thin", color="BFBFBF")
    BD = Border(left=TH, right=TH, top=TH, bottom=TH)
    CT = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    for i, r in enumerate(runs):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = r["label"][:28] or f"run{i+1}"
        ws.append(["Elution volume (mL)", "A280 (mAU)", "A260 (mAU)", "Fraction tube"])
        for k in range(len(r["data"]["t"])):
            ws.append([round(float(r["data"]["t"][k]), 4),
                       round(float(r["data"]["a280"][k]), 4),
                       (round(float(r["data"]["a260"][k]), 4)
                        if np.isfinite(r["data"]["a260"][k]) else None),
                       (r["data"].get("tube", [""]*len(r["data"]["t"]))[k])])
        for c in range(1, 5):
            cell = ws.cell(row=1, column=c)
            cell.fill, cell.font, cell.alignment, cell.border = HDR, HF, CT, BD
        ws.freeze_panes = "A2"
        for col, w in zip("ABCD", (19, 12, 12, 14)):
            ws.column_dimensions[col].width = w
        ws.auto_filter.ref = f"A1:D{ws.max_row}"

    ws = wb.create_sheet("Summary")
    ws.append(["Parameter"] + [r["label"] for r in runs])
    st0 = runs[0]["stats"]
    lines = [
        ("File", [os.path.basename(r["meta"]["path"]) for r in runs]),
        ("Zero (mL)", [f"{r['zero']:.2f}" for r in runs]),
        # 判定依据——半年后还能知道这次是自动认得还是手填的
        ("Zero source", [r.get("zero_src", "") for r in runs]),
        ("Zero detail", [r.get("zero_note", "") for r in runs]),
        ("Peak apex (mL)", [f"{r['stats']['apex_t']:.2f}" for r in runs]),
        ("Apex A280 (mAU)", [f"{r['stats']['apex_y']:.1f}" for r in runs]),
        ("Baseline (mAU)", [f"{r['stats']['base']:.2f}" for r in runs]),
        ("FWHM (mL)", [f"{r['stats']['fwhm']:.2f}" for r in runs]),
        ("Half-width ratio L/R", [f"{r['stats']['skew']:.2f}" for r in runs]),
        ("Kav", [f"{kav(r["stats"]["apex_t"], vt, v0c):.3f}" for r in runs]),
        ("Apparent MW (kDa)",
         [f"{mw_from_kav(kav(r["stats"]["apex_t"], vt, v0c), *r['cal'])/1000:.1f}"
          for r in runs]),
        ("Total area (mAU·mL)", [f"{r['seg']['total']:.1f}" for r in runs]),
        # 双高斯分解（主峰 + 左肩）。拟合失败时留空，不写 NaN 恶心人
        ("Shoulder apex (mL)",
         [f"{r['shoulder']['shoulder']['mu']:.2f}" if r["shoulder"] else ""
          for r in runs]),
        ("Shoulder sigma (mL)",
         [f"{r['shoulder']['shoulder']['sigma']:.2f}" if r["shoulder"] else ""
          for r in runs]),
        ("Shoulder / main (%)",
         [f"{100 * r['shoulder']['ratio']:.1f}" if r["shoulder"] else ""
          for r in runs]),
        ("Column", [f"{args.col.upper()}  Vt={vt:g}  V0={v0c:g}" for _ in runs]),
    ]
    for name, vals in lines:
        ws.append([name] + vals)
    # 生成信息：谁、什么时候、用什么版本出的这张表
    ws.append([])
    ws.append(["Generated by", f"SEC Plotting Tool v{APP_VER}"])
    ws.append(["Generated at", _now_str()])
    ws.append(["Author", AUTHOR])
    for c in range(1, len(runs) + 2):
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.alignment, cell.border = HDR, HF, CT, BD
    ws.column_dimensions["A"].width = 26
    for c in range(2, len(runs) + 2):
        ws.column_dimensions[chr(64 + c)].width = 20
    wb.save(path)
    print(f"数据表 -> {path}")
    _ = st0


# ================================================================ 主流程
class ZeroUnresolved(Exception):
    """无法自动判定上样点。GUI 会捕获它并提示用户手填。"""

    def __init__(self, fname, note, raw=None):
        self.fname, self.note, self.raw = fname, note, raw
        super().__init__(f"{fname}: {note}")


def build_run(path, zero_arg, args, label, plt):
    raw = load(path)
    vt, v0c, slope, inter = *COLUMNS[args.col][:2], *COLUMNS[args.col][2:]
    vt = args.vt if args.vt else vt
    v0c = args.v0 if args.v0 else v0c

    if zero_arg is None or str(zero_arg).lower() == "auto":
        z, note, conf, usable = detect_zero(raw)
        if not usable:
            # 抛异常而不是 sys.exit —— GUI 里 exit 会把整个界面杀掉
            raise ZeroUnresolved(os.path.basename(path), note, raw)
        src = ("Injection 通道标记" if "Injection" in note
               else "数据已归零（自动判定）")
    else:
        z = float(zero_arg)
        note = f"用户指定 {z:.3f} mL"
        src = "用户手填"

    d = normalize(raw, z, vt, v0c)
    st = peak_stats(d["t"], d["a280"])
    seg = segment_areas(d["t"], d["a280"], d["a260"], st["base"])
    sh = shoulder_fit(d["t"], d["a280"], st["apex_t"], st["base"])

    return dict(label=label, data=d, stats=st, seg=seg, shoulder=sh,
                zero=z, zero_note=note, zero_src=src, meta=raw["meta"],
                cal=(slope, inter))


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="ÄKTA/UNICORN SEC 出图与定量",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__)
    ap.add_argument("files", nargs="+", help="UNICORN 导出文件（.asc/.csv/.xlsx）")
    ap.add_argument("--zero", default="auto",
                    help="上样体积 mL（逗号分隔对应各文件；auto=数据已归零）")
    ap.add_argument("--label", nargs="+", default=None, help="图例名")
    ap.add_argument("--out", default="./SEC_plots", help="输出目录")
    ap.add_argument("--flow", type=float, default=None, help="流速 mL/min（仅记录）")
    ap.add_argument("--col", default="s75", choices=list(COLUMNS), help="柱型号")
    ap.add_argument("--vt", type=float, default=None, help="覆盖 Vt")
    ap.add_argument("--v0", type=float, default=None, help="覆盖 V0")
    ap.add_argument("--diag", action="store_true", help="只出原始坐标诊断图")
    ap.add_argument("--no-xlsx", action="store_true", help="不写数据表")
    args = ap.parse_args(argv)

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    os.makedirs(args.out, exist_ok=True)

    zeros = [x.strip() for x in str(args.zero).split(",")] if "," in str(args.zero) else None
    labels = args.label
    if labels and len(labels) == 1 and (" " in labels[0] or "," in labels[0]):
        labels = [x.strip() for x in labels[0].split(",")]

    runs = []
    for i, path in enumerate(args.files):
        if not os.path.exists(path):
            sys.exit(f"文件不存在: {path}")
        if zeros:
            zarg = zeros[i] if i < len(zeros) else zeros[-1]
        else:
            zarg = args.zero if len(args.files) == 1 else "auto"
        lab = labels[i] if labels and i < len(labels) else \
            os.path.splitext(os.path.basename(path))[0]

        if args.diag:
            raw = load(path)
            z, note, conf, usable = detect_zero(raw)
            plot_diag(plt, raw, z if usable else None,
                      os.path.join(args.out, f"diagnostic_{os.path.splitext(os.path.basename(path))[0]}.png"))
            print(f"{os.path.basename(path)}: {note}")
            continue

        try:
            runs.append(build_run(path, zarg, args, lab, plt))
        except ZeroUnresolved as e:
            # 命令行模式：出诊断图、给出提示，然后退出
            png = os.path.join(args.out,
                               f"diagnostic_{os.path.splitext(e.fname)[0]}.png")
            if e.raw is not None:
                plot_diag(plt, e.raw, None, png)
            print(f"\n[无法判定上样位置] {e.fname}\n  {e.note}", file=sys.stderr)
            if e.raw is not None:
                print(f"  诊断图 -> {png}", file=sys.stderr)
            print("  请用 --zero <mL> 指定真实进样坐标后重新运行。", file=sys.stderr)
            sys.exit(2)

    if args.diag or not runs:
        if args.diag:
            print(f"\n诊断图 -> {args.out}")
        return

    print_report(runs, args)

    tag = "_vs_".join(os.path.splitext(os.path.basename(p))[0][:12]
                      for p in args.files)
    palette = [C_GREEN, C_ORANGE, "#2E6FB7", "#8B5CF6", "#B45309"]

    # 每批两张 PDF：带峰位指示 / 不带
    for k, r in enumerate(runs):
        stem = os.path.splitext(os.path.basename(r["meta"]["path"]))[0]
        base = os.path.join(args.out, f"SEC_{stem}")
        color = palette[k % len(palette)] if len(runs) > 1 else C_ORANGE
        lab = r["label"] if len(runs) > 1 else None
        plot_single(plt, r["data"], r["stats"], f"{base}_A280.pdf",
                    color=color, note=False, label=lab)
        plot_single(plt, r["data"], r["stats"], f"{base}_A280_peak.pdf",
                    color=color, note=True, label=lab)

    # 多批：叠加图（绝对体积 + 峰顶对齐），同样两个 PDF
    if len(runs) >= 2:
        base = os.path.join(args.out, f"SEC_overlay_{tag}")
        plot_overlay(plt, runs, f"{base}.pdf", align=False)
        plot_overlay(plt, runs, f"{base}_aligned.pdf", align=True)

    if not args.no_xlsx:
        write_xlsx(runs, os.path.join(args.out, "SEC_data.xlsx"), args)

    print(f"图已输出 -> {args.out}")


if __name__ == "__main__":
    main()

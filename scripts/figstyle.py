# -*- coding: utf-8 -*-
"""数据图统一风格与常用图型（matplotlib）。

约定：Times New Roman + 宋体、300 dpi、无右上边框、刻度向外、刻度字约 11 pt、
标注约 10 pt；图太挤时放大画布而不是缩小字号。

    from figstyle import apply_style, calibration_curve, save
    apply_style()
    fig, ax, reg = calibration_curve(x, y, "c/(mol/L)", "A")
    save(fig, "cv_assets/cal.png", width_cm=12)
"""
from __future__ import annotations

import re

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

from stats import fmt_sig, regress  # noqa: E402

CM_PER_INCH = 2.54

_TOKEN = re.compile(r"\*([^*]+)\*|\^\{([^}]+)\}|_\{([^}]+)\}")
_BASE = re.compile(r"[A-Za-z0-9\u0370-\u03FF]+$")


def to_mathtext(text):
    """把本 skill 的标记（*斜体*、^{上标}、_{下标}）转成 matplotlib mathtext。

    与 docx_kit.parse 用同一套写法，图和正文可以用同一份字符串：

        "*v*^{1/2}/(V^{1/2}/s^{1/2})" -> "$v^{1/2}$/($\\mathrm{V}^{1/2}$/$\\mathrm{s}^{1/2}$)"
        "*i*_{p}/μA"                  -> "$i_{\\mathrm{p}}$/μA"
        "2.5×10^{-3} mol/L"           -> "2.5×$\\mathrm{10}^{-3}$ mol/L"

    没写 *…* 的底数按正体处理（单位、化学式、数字），所以物理量要显式加星号。
    纯字母下标按规范取正体（p、pa、pc 等）。已含 $ 的字符串原样返回。
    """
    if not text or "$" in text:
        return text
    out = []
    pending = ""
    pos = 0

    def flush():
        nonlocal pending
        if pending:
            out.append("$" + pending + "$")
            pending = ""

    while True:
        m = _TOKEN.search(text, pos)
        if m is None:
            flush()
            out.append(text[pos:])
            break
        before = text[pos:m.start()]
        if m.group(1) is not None:
            flush()
            out.append(before)
            pending = m.group(1)
        else:
            is_sup = m.group(2) is not None
            arg = m.group(2) if is_sup else m.group(3)
            op = "^" if is_sup else "_"
            if not is_sup and re.fullmatch(r"[A-Za-z]+", arg):
                arg = "\\mathrm{%s}" % arg
            if pending:
                pending += "%s{%s}" % (op, arg)
            else:
                base = _BASE.search(before)
                if base is None:
                    flush()
                    out.append(before)
                    out.append(m.group(0))
                else:
                    out.append(before[:base.start()])
                    pending = "\\mathrm{%s}%s{%s}" % (base.group(0), op, arg)
        pos = m.end()
        nxt = _TOKEN.match(text, pos)
        if nxt is None or nxt.group(1) is not None:
            flush()
    return "".join(out)


def apply_style():
    plt.rcParams.update({
        "font.family": ["Times New Roman", "SimSun"],
        "font.size": 11,
        "axes.unicode_minus": False,
        "axes.labelsize": 12,
        "axes.titlesize": 12,
        "xtick.labelsize": 11,
        "ytick.labelsize": 11,
        "xtick.direction": "out",
        "ytick.direction": "out",
        "xtick.top": False,
        "ytick.right": False,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "legend.frameon": False,
        "legend.fontsize": 10,
        "figure.dpi": 300,
        "savefig.dpi": 300,
        "lines.linewidth": 1.2,
        "lines.markersize": 4,
    })


def new_fig(width_cm=13.0, height_cm=None):
    w = width_cm / CM_PER_INCH
    h = (height_cm / CM_PER_INCH) if height_cm else w * 0.62
    fig, ax = plt.subplots(figsize=(w, h))
    return fig, ax


def save(fig, path, width_cm=None, height_cm=None):
    if width_cm:
        w = width_cm / CM_PER_INCH
        h = (height_cm / CM_PER_INCH) if height_cm else fig.get_figheight() / fig.get_figwidth() * w
        fig.set_size_inches(w, h)
    fig.savefig(path, dpi=300, bbox_inches="tight")
    plt.close(fig)
    return path


def _finish(ax, xlabel, ylabel):
    if xlabel:
        ax.set_xlabel(to_mathtext(xlabel))
    if ylabel:
        ax.set_ylabel(to_mathtext(ylabel))
    ax.tick_params(direction="out", top=False, right=False)
    return ax


def calibration_curve(x, y, xlabel="", ylabel="", width_cm=12.0, sig=3):
    """标准曲线：散点 + 回归线 + 方程与 R²。返回 (fig, ax, 回归结果)。"""
    reg = regress(x, y)
    fig, ax = new_fig(width_cm)
    ax.plot(x, y, "o", color="#1f4e79", label="实测点")
    xs = [min(x), max(x)]
    ax.plot(xs, [reg["intercept"] + reg["slope"] * v for v in xs], "-",
            color="#c00000", label="回归线")
    eq = "y = %s + %sx\nR² = %.4f" % (fmt_sig(reg["intercept"], sig),
                                      fmt_sig(reg["slope"], sig), reg["r2"])
    ax.annotate(eq, xy=(0.04, 0.96), xycoords="axes fraction", va="top",
                ha="left", fontsize=10)
    ax.legend(loc="lower right")
    _finish(ax, xlabel, ylabel)
    return fig, ax, reg


def residual_plot(x, residuals, xlabel="", ylabel="残差", width_cm=12.0):
    """残差图：R² 高不等于线性好，截距异常时先看这张。"""
    fig, ax = new_fig(width_cm, height_cm=width_cm * 0.45)
    ax.axhline(0, color="#808080", linewidth=0.8)
    ax.plot(x, residuals, "o", color="#1f4e79")
    _finish(ax, xlabel, ylabel)
    return fig, ax


def bar_with_error(categories, values, errors=None, xlabel="", ylabel="",
                   width_cm=12.0, annotate=True):
    """柱状图 + 误差棒（SD 或 RSD，n 写进图题）。"""
    fig, ax = new_fig(width_cm)
    xs = range(len(categories))
    ax.bar(xs, values, yerr=errors, capsize=3, color="#1f4e79", width=0.6)
    ax.set_xticks(list(xs))
    ax.set_xticklabels(categories)
    if annotate:
        for i, v in enumerate(values):
            ax.annotate(fmt_sig(v, 3), (i, v), ha="center", va="bottom", fontsize=10)
    _finish(ax, xlabel, ylabel)
    return fig, ax


def line_series(series, xlabel="", ylabel="", width_cm=13.0, legend_loc="best"):
    """多条曲线（series = [(x, y, label), ...]），用于不同扫描速率/浓度/温度的对比。"""
    fig, ax = new_fig(width_cm)
    for x, y, label in series:
        ax.plot(x, y, label=to_mathtext(label))
    ax.legend(loc=legend_loc)
    _finish(ax, xlabel, ylabel)
    return fig, ax

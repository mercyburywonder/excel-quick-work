"""可视化：把统一的 chart spec 渲染为 PNG（matplotlib）。"""
from __future__ import annotations

import uuid
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib import font_manager

from .utils import is_text_series, safe_float, to_jsonable

DEFAULT_THEME = {
    "name": "ocean",
    "bg": "#ffffff",
    "panel": "#f8fafc",
    "text": "#0f172a",
    "muted": "#64748b",
    "grid": "#e2e8f0",
    "accent": "#0ea5e9",
    "palette": ["#2563eb", "#0ea5e9", "#14b8a6", "#f59e0b", "#ef4444",
                "#8b5cf6", "#ec4899", "#84cc16", "#f97316", "#06b6d4"],
    "font": "Microsoft YaHei",
}


def _font_available(name: str) -> bool:
    try:
        names = {f.name for f in font_manager.fontManager.ttflist}
        return name in names
    except Exception:
        return False


def _style(theme: dict | None = None) -> dict:
    t = dict(DEFAULT_THEME)
    if theme:
        t.update(theme)
    font = t.get("font", "Microsoft YaHei")
    candidates = [font, "Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "Arial Unicode MS", "DejaVu Sans"]
    chosen = next((f for f in candidates if _font_available(f)), "DejaVu Sans")
    plt.rcParams["font.sans-serif"] = [chosen]
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["font.size"] = 10
    return t


def _colors(theme: dict) -> list[str]:
    p = theme.get("palette") or DEFAULT_THEME["palette"]
    return p if isinstance(p, list) and p else DEFAULT_THEME["palette"]


def _fig(theme: dict, figsize=(8.6, 4.8)):
    fig, ax = plt.subplots(figsize=figsize, facecolor=theme["bg"])
    ax.set_facecolor(theme["bg"])
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax.spines[spine].set_color(theme["grid"])
    ax.tick_params(colors=theme["muted"], labelsize=9)
    ax.grid(True, color=theme["grid"], linewidth=0.7, alpha=0.7)
    ax.set_axisbelow(True)
    return fig, ax


def _title(ax, text: str, theme: dict) -> None:
    ax.set_title(text or "", color=theme["text"], fontsize=13, fontweight="bold", loc="left", pad=12)


def _finish(ax, theme: dict, legend: bool = False) -> None:
    if legend:
        leg = ax.legend(frameon=False, fontsize=8, ncol=3, loc="upper right")
        for text in leg.get_texts():
            text.set_color(theme["muted"])


def render(spec: dict, df: pd.DataFrame | None = None, out_dir: str | Path = "app/static/generated",
           theme: dict | None = None, filename: str | None = None) -> str:
    """渲染图表并返回相对 URL 路径（/static/generated/xxx.png）。"""
    t = _style(theme)
    df = df if df is not None else pd.DataFrame()
    kind = (spec.get("type") or "bar").lower()
    title = spec.get("title", "")
    colors = _colors(t)
    fig, ax = _fig(t)

    if kind in ("histogram", "hist"):
        vals = spec.get("values")
        if vals is None and spec.get("x") in df.columns:
            vals = pd.to_numeric(df[spec["x"]], errors="coerce").dropna().tolist()
        vals = [safe_float(x) for x in (vals or []) if safe_float(x) is not None]
        if not vals:
            raise ValueError("直方图没有可用数值")
        ax.hist(vals, bins=int(spec.get("bins", min(30, max(8, int(len(vals) ** 0.5))))),
                color=colors[0], alpha=0.86, edgecolor=t["bg"])
        ax.set_ylabel("频数", color=t["muted"])
        _title(ax, title or "分布", t)

    elif kind in ("bar", "column", "funnel"):
        labels = [str(x) for x in spec.get("labels", [])]
        series = spec.get("series", [])
        if not series and spec.get("values") is not None:
            series = [{"name": title or "数值", "values": spec.get("values")}]
        if not labels and spec.get("x") in df.columns:
            labels = df[spec["x"]].astype(str).tolist()
            series = [{"name": c, "values": df[c].tolist()} for c in spec.get("y", []) if c in df.columns]
        n = max(1, len(series))
        x = np.arange(len(labels))
        w = 0.8 / n
        for i, s in enumerate(series):
            vals = [safe_float(v) or 0 for v in s.get("values", [])]
            offset = (i - (n - 1) / 2) * w
            bars = ax.bar(x + offset, vals[:len(labels)], width=w, label=str(s.get("name", "")),
                          color=colors[i % len(colors)], alpha=0.92)
            if len(labels) <= 12:
                ax.bar_label(bars, fmt="%.3g", fontsize=7, color=t["muted"], padding=2)
        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=35 if max((len(x) for x in labels), default=0) > 8 else 0,
                           ha="right" if max((len(x) for x in labels), default=0) > 8 else "center")
        _title(ax, title, t)
        _finish(ax, t, legend=n > 1 or len(series) > 1)

    elif kind in ("line", "area"):
        labels = [str(x) for x in spec.get("labels", [])]
        series = spec.get("series", [])
        if not labels and spec.get("x") in df.columns:
            labels = df[spec["x"]].astype(str).tolist()
        if not series and spec.get("x") in df.columns:
            series = [{"name": c, "values": df[c].tolist()} for c in spec.get("y", []) if c in df.columns]
        x = np.arange(len(labels))
        for i, s in enumerate(series):
            vals = [safe_float(v) for v in s.get("values", [])]
            arr = np.array([np.nan if v is None else v for v in vals], dtype=float)
            if kind == "area":
                ax.fill_between(x[:len(arr)], arr, color=colors[i % len(colors)], alpha=0.22)
            ax.plot(x[:len(arr)], arr, label=str(s.get("name", "")), color=colors[i % len(colors)],
                    linewidth=2.2, marker="o" if len(arr) <= 14 else None, markersize=4)
        marker = spec.get("marker")
        if marker and marker.get("x") in labels:
            idx = labels.index(str(marker["x"]))
            ax.scatter([idx], [marker.get("y")], color=colors[4], zorder=5, s=52)
            ax.annotate(str(marker.get("label", "")), (idx, marker.get("y")), textcoords="offset points",
                        xytext=(8, 8), fontsize=8, color=t["text"])
        step = max(1, len(labels) // 10)
        ax.set_xticks(x[::step])
        ax.set_xticklabels(labels[::step], rotation=30, ha="right")
        _title(ax, title, t)
        _finish(ax, t, legend=True)

    elif kind == "step":
        for i, s in enumerate(spec.get("series", [])):
            x = s.get("x", [])
            y = s.get("y", [])
            ax.step(x, y, where="post", label=str(s.get("name", "")),
                    color=colors[i % len(colors)], linewidth=2.2)
        ax.set_ylim(0, 1.05)
        ax.set_xlabel(spec.get("x_label", ""), color=t["muted"])
        ax.set_ylabel(spec.get("y_label", ""), color=t["muted"])
        _title(ax, title, t)
        _finish(ax, t, legend=len(spec.get("series", [])) > 1)

    elif kind == "scatter":
        pts = spec.get("points")
        groups = spec.get("groups")
        if pts:
            arr = np.array([[safe_float(a), safe_float(b)] for a, b in pts if safe_float(a) is not None and safe_float(b) is not None])
            if groups and len(groups) == len(arr):
                for i, g in enumerate(sorted(set(map(str, groups)))):
                    mask = np.array([str(x) == g for x in groups])
                    ax.scatter(arr[mask, 0], arr[mask, 1], s=26, alpha=0.72,
                               color=colors[i % len(colors)], label=g)
                _finish(ax, t, legend=True)
            else:
                ax.scatter(arr[:, 0], arr[:, 1], s=24, alpha=0.65, color=colors[0])
        else:
            xcol, ycol = spec.get("x"), spec.get("y")
            if xcol not in df.columns or ycol not in df.columns:
                raise ValueError("散点图字段不存在")
            ax.scatter(pd.to_numeric(df[xcol], errors="coerce"), pd.to_numeric(df[ycol], errors="coerce"),
                       s=24, alpha=0.65, color=colors[0])
        ax.set_xlabel(spec.get("x_label", spec.get("x", "")), color=t["muted"])
        ax.set_ylabel(spec.get("y_label", spec.get("y", "")), color=t["muted"])
        _title(ax, title, t)

    elif kind == "heatmap":
        matrix = spec.get("matrix") or []
        arr = np.array(matrix, dtype=float)
        if arr.size == 0:
            raise ValueError("热力图矩阵为空")
        im = ax.imshow(arr, cmap="RdBu_r" if spec.get("diverging", True) else "YlGnBu", aspect="auto")
        ax.set_xticks(range(len(spec.get("x_labels", []))))
        ax.set_xticklabels(spec.get("x_labels", []), rotation=35, ha="right")
        ax.set_yticks(range(len(spec.get("y_labels", []))))
        ax.set_yticklabels(spec.get("y_labels", []))
        ax.grid(False)
        if arr.size <= 144:
            for i in range(arr.shape[0]):
                for j in range(arr.shape[1]):
                    ax.text(j, i, f"{arr[i, j]:.2f}", ha="center", va="center", fontsize=7,
                            color="#111827" if abs(arr[i, j]) < (np.nanmax(np.abs(arr)) * 0.6 or 1) else "white")
        fig.colorbar(im, ax=ax, fraction=0.035, pad=0.02)
        _title(ax, title, t)

    elif kind == "box":
        xcol, ycol = spec.get("x"), spec.get("y")
        if ycol not in df.columns:
            raise ValueError("箱线图字段不存在")
        if xcol and xcol in df.columns:
            groups = [g[1].dropna().tolist() for _, g in df.groupby(xcol, observed=True)]
            labels = [str(k) for k, _ in df.groupby(xcol, observed=True)]
            ax.boxplot(groups, tick_labels=labels, patch_artist=True,
                       boxprops={"facecolor": colors[0], "alpha": 0.5, "edgecolor": colors[0]},
                       medianprops={"color": colors[4], "linewidth": 2},
                       whiskerprops={"color": t["muted"]}, capprops={"color": t["muted"]})
            ax.set_xticklabels(labels, rotation=25, ha="right")
        else:
            ax.boxplot(pd.to_numeric(df[ycol], errors="coerce").dropna().tolist(), patch_artist=True,
                       boxprops={"facecolor": colors[0], "alpha": 0.5, "edgecolor": colors[0]})
        _title(ax, title, t)

    elif kind in ("pie", "donut"):
        labels = [str(x) for x in spec.get("labels", [])]
        vals = [safe_float(v) or 0 for v in spec.get("values", [])]
        if not labels and spec.get("x") in df.columns:
            counts = df[spec["x"]].astype(str).value_counts().head(8)
            labels, vals = counts.index.tolist(), counts.values.tolist()
        if not vals:
            raise ValueError("饼图没有可用数值")
        ax.pie(vals, labels=labels, autopct="%1.1f%%", startangle=90,
               colors=colors[:len(vals)], textprops={"color": t["text"], "fontsize": 8},
               wedgeprops={"width": 0.42 if kind == "donut" else 1, "edgecolor": t["bg"]})
        ax.set_aspect("equal")
        _title(ax, title, t)

    elif kind == "pareto":
        labels = [str(x) for x in spec.get("labels", [])]
        vals = [safe_float(v) or 0 for v in spec.get("values", [])]
        order = np.argsort(vals)[::-1][:15]
        labels = [labels[i] for i in order]
        vals = [vals[i] for i in order]
        cum = np.cumsum(vals) / (sum(vals) or 1) * 100
        ax.bar(labels, vals, color=colors[0], alpha=0.85)
        ax2 = ax.twinx()
        ax2.plot(labels, cum, color=colors[4], marker="o", linewidth=2)
        ax2.set_ylim(0, 105)
        ax2.set_ylabel("累计%", color=colors[4])
        ax2.tick_params(axis="y", colors=colors[4])
        ax.tick_params(axis="x", rotation=35)
        _title(ax, title or "帕累托图", t)

    else:
        raise ValueError(f"不支持的图表类型：{kind}")

    fig.tight_layout()
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    name = filename or f"chart_{uuid.uuid4().hex[:12]}.png"
    path = out / name
    fig.savefig(path, dpi=150, bbox_inches="tight", facecolor=t["bg"])
    plt.close(fig)
    return f"/static/generated/{name}"


def theme_from_file(name: str, themes_dir: str | Path = "app/static/themes") -> dict:
    import json
    path = Path(themes_dir) / f"{name}.json"
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            pass
    return dict(DEFAULT_THEME)


def suggest_charts(df: pd.DataFrame) -> list[dict]:
    """根据字段类型给出图表建议。"""
    out = []
    nums = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
    cats = [c for c in df.columns if (is_text_series(df[c]))
            and 1 < df[c].nunique() <= 30]
    dates = [c for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    if cats:
        out.append({"type": "bar", "x": cats[0], "title": f"{cats[0]} 分布",
                    "why": "分类计数"})
    if nums:
        out.append({"type": "histogram", "x": nums[0], "title": f"{nums[0]} 分布", "why": "看分布与异常"})
    if len(nums) >= 2:
        out.append({"type": "scatter", "x": nums[0], "y": nums[1],
                    "title": f"{nums[0]} vs {nums[1]}", "why": "看相关关系"})
    if dates and nums:
        out.append({"type": "line", "x": dates[0], "y": nums[0],
                    "title": f"{nums[0]} 随时间变化", "why": "看趋势"})
    if cats and nums:
        out.append({"type": "box", "x": cats[0], "y": nums[0],
                    "title": f"{nums[0]} 按 {cats[0]} 分组", "why": "看组间差异"})
    return out[:5]

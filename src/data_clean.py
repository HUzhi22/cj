# -*- coding: utf-8 -*-
"""
可视化脚本：读取清洗结果，输出三张图表

1. 各科目平均分与及格率
2. 学生平均分分布
3. 各科目缺考人次

用法：
    python src/visualize.py --input data/output/学生成绩_清洗结果.xlsx --outdir data/output/charts
"""

import argparse
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei"]
plt.rcParams["axes.unicode_minus"] = False

MAIN = "#3f6f7f"     # 主色
ACCENT = "#c9a227"   # 强调色
LIGHT = "#a9c3cb"


def load(input_path):
    detail = pd.read_excel(input_path, sheet_name="清洗明细")
    summary = pd.read_excel(input_path, sheet_name="科目汇总")
    return detail, summary


def chart_subject_avg(summary, outdir):
    """各科目平均分 + 及格率"""
    s = summary.sort_values("平均分", ascending=True)
    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    bars = ax.barh(s["科目"], s["平均分"], color=LIGHT, height=0.6)
    bars[-1].set_color(MAIN)

    for b, (_, row) in zip(bars, s.iterrows()):
        ax.text(row["平均分"] + 1.2, b.get_y() + b.get_height() / 2,
                f"{row['平均分']:.1f}（及格率 {row['及格率'] * 100:.0f}%）",
                va="center", fontsize=9, color="#44525a")

    ax.set_xlim(0, 100)
    ax.axvline(60, color=ACCENT, linestyle="--", linewidth=1)
    ax.text(61, -0.9, "及格线 60", color=ACCENT, fontsize=8)
    ax.set_xlabel("平均分")
    ax.set_title("各科目平均分与及格率", fontsize=13, color="#22343c", pad=12)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(axis="x", color="#e6ebee", linewidth=0.8)
    ax.set_axisbelow(True)
    fig.tight_layout()
    path = os.path.join(outdir, "01_科目平均分.png")
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def chart_score_distribution(detail, outdir):
    """学生平均分分布"""
    valid = detail.loc[detail["记录有效"] == "是", "平均分"].dropna()
    bins = np.arange(40, 101, 10)
    counts, edges = np.histogram(valid, bins=bins)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    bars = ax.bar(edges[:-1] + 5, counts, width=7.5, color=MAIN)
    for b, c in zip(bars, counts):
        if c:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.25, str(int(c)),
                    ha="center", fontsize=9, color="#44525a")

    ax.set_xticks(bins)
    ax.set_xlabel("平均分区间")
    ax.set_ylabel("人数")
    ax.set_title(f"学生平均分分布（有效学生 {len(valid)} 人，均值 {valid.mean():.1f} 分）",
                 fontsize=13, color="#22343c", pad=12)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(axis="y", color="#e6ebee", linewidth=0.8)
    ax.set_axisbelow(True)
    fig.tight_layout()
    path = os.path.join(outdir, "02_平均分分布.png")
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def chart_absent(summary, outdir):
    """各科目缺考人次"""
    s = summary.sort_values("缺考人数", ascending=True)
    fig, ax = plt.subplots(figsize=(8.6, 5.0))
    bars = ax.barh(s["科目"], s["缺考人数"], color=LIGHT, height=0.6)
    bars[-1].set_color(ACCENT)
    for b, (_, row) in zip(bars, s.iterrows()):
        ax.text(row["缺考人数"] + 0.25, b.get_y() + b.get_height() / 2,
                f"{int(row['缺考人数'])} 人次", va="center", fontsize=9, color="#44525a")

    ax.set_xlabel("缺考人次")
    ax.set_title("各科目缺考人次", fontsize=13, color="#22343c", pad=12)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.grid(axis="x", color="#e6ebee", linewidth=0.8)
    ax.set_axisbelow(True)
    ax.set_xlim(0, s["缺考人数"].max() * 1.25)
    fig.tight_layout()
    path = os.path.join(outdir, "03_缺考人次.png")
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def main():
    parser = argparse.ArgumentParser(description="成绩数据可视化")
    parser.add_argument("--input", default="data/output/学生成绩_清洗结果.xlsx")
    parser.add_argument("--outdir", default="data/output/charts")
    args = parser.parse_args()

    if not os.path.exists(args.input):
        raise SystemExit(f"❌ 找不到清洗结果：{args.input}，请先运行 data_clean.py")
    os.makedirs(args.outdir, exist_ok=True)

    detail, summary = load(args.input)
    paths = [
        chart_subject_avg(summary, args.outdir),
        chart_score_distribution(detail, args.outdir),
        chart_absent(summary, args.outdir),
    ]

    print("=" * 60)
    print(f"有效学生：{int((detail['记录有效'] == '是').sum())} / {len(detail)}")
    print(f"整体平均分：{detail.loc[detail['记录有效'] == '是', '平均分'].mean():.2f}")
    print(f"最高平均分：{detail['平均分'].max():.2f}    最低：{detail['平均分'].min():.2f}")
    print("-" * 60)
    for i, p in enumerate(paths, 1):
        print(f"  ✅ 图表{i}：{p}")
    print("=" * 60)


if __name__ == "__main__":
    main()

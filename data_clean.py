# -*- coding: utf-8 -*-
"""
数据清洗主脚本：学生成绩表

流程：
1. 读取 Excel 原始表，校验表头
2. 字段类型规范化（分数列转数值，异常值转 NaN）
3. 无效记录识别（全部科目为 0 / 空 → 未录入或缺考整学期）
4. 缺考处理（单科 0 分标记为缺考，不计入均分）
5. 缺失值填补（真空白单元格按同科目中位数填补）
6. 重复记录删除（按学号）
7. 派生指标（有效科目数、平均分、及格科目数、排名、前 10%）
8. 导出清洗结果（明细 / 科目汇总 / 处理日志）

用法：
    python src/data_clean.py --input data/sample/学生成绩_原始_脱敏.xlsx --outdir data/output
"""

import argparse
import os
import sys

import numpy as np
import pandas as pd

# 表头中固定的三列，其余列统一按“科目”处理
ID_COLS = ["序号", "姓名", "学号"]
SUBJECTS_DEFAULT = [
    "红色文化", "图形图像处理", "大学体育", "计算机网络", "Linux基础",
    "中国共产党党史", "神经网络应用开发实战", "高级语言程序设计", "大学生创新创业基础",
]
PASS_LINE = 60


def load_table(path):
    """读取原始表并返回 (df, 科目列表, 日志)"""
    log = []
    if not os.path.exists(path):
        sys.exit(f"❌ 找不到输入文件：{path}")
    df = pd.read_excel(path, dtype={c: str for c in ID_COLS})
    df.columns = [str(c).strip() for c in df.columns]

    missing_cols = [c for c in ID_COLS if c not in df.columns]
    if missing_cols:
        sys.exit(f"❌ 表头缺少必需列：{missing_cols}")

    subjects = [c for c in df.columns if c not in ID_COLS]
    if not subjects:
        sys.exit("❌ 未识别到科目列（除序号/姓名/学号外的列都按科目处理）")
    log.append(f"读取文件：{os.path.basename(path)}，共 {len(df)} 条记录，{len(subjects)} 个科目")
    return df, subjects, log


def normalize_types(df, subjects, log):
    """分数列转数值；非数字内容置空并计数"""
    bad_cells = 0
    for c in subjects:
        before_na = df[c].isna().sum()
        df[c] = pd.to_numeric(df[c], errors="coerce")
        bad_cells += int(df[c].isna().sum() - before_na)
    if bad_cells:
        log.append(f"非数字内容 {bad_cells} 处，已置为缺失值")
    return df


def check_id_format(df, log):
    """学号格式校验：标准为 12 位数字"""
    ids = df["学号"].astype(str).str.strip()
    abnormal = ids[~ids.str.fullmatch(r"\d{12}")]
    if len(abnormal):
        log.append(f"学号格式异常 {len(abnormal)} 条：{', '.join(abnormal.head(5))}")
    else:
        log.append("学号格式校验通过（均为 12 位数字）")
    return df


def mark_invalid_rows(df, subjects, log):
    """全部科目为 0 或空 → 无效记录（未录入 / 整学期缺考）"""
    all_zero = (df[subjects].fillna(0) == 0).all(axis=1)
    df["记录有效"] = np.where(all_zero, "否", "是")
    n_invalid = int(all_zero.sum())
    log.append(f"识别到无效记录 {n_invalid} 条（全部科目 0 分或空）")
    return df, n_invalid


def handle_absent(df, subjects, log, outdir):
    """单科 0 分按缺考处理：保留原分列，另存清洗后列（0 → NaN）"""
    data = df.copy()
    for c in subjects:
        data[f"{c}_清洗后"] = data[c].replace(0, np.nan)
    valid_rows = data["记录有效"] == "是"
    absent_counts = {c: int((data.loc[valid_rows, c] == 0).sum()) for c in subjects}
    total_absent = sum(absent_counts.values())
    log.append(f"单科 0 分（按缺考计，仅统计有效记录）共 {total_absent} 人次")

    report = pd.DataFrame(
        {"科目": list(absent_counts.keys()), "缺考人次": list(absent_counts.values())}
    ).sort_values("缺考人次", ascending=False)
    report.to_excel(os.path.join(outdir, "缺考人次统计.xlsx"), index=False)
    return data


def fill_missing(df, subjects, log):
    """仅对真正的空白单元格按同科目中位数填补（不动缺考造成的 0）"""
    filled = 0
    for c in subjects:
        col = f"{c}_清洗后"
        # 只填补“原始单元格确实为空”的位置，缺考产生的 0 不动
        mask = df[col].isna() & df[c].isna()
        valid = df[col].notna() & (df[c] > 0)
        median = df.loc[valid, col].median()
        if pd.isna(median):
            continue
        n = int(mask.sum())
        if n > 0:
            df.loc[mask, col] = median
            filled += n
    log.append(f"空白单元格按科目中位数填补 {filled} 处；缺考记录保持为空，不参与均分")
    return df


def drop_duplicates(df, log, outdir):
    """按学号去重"""
    dup = df[df.duplicated(subset=["学号"], keep=False)]
    if len(dup):
        dup.to_excel(os.path.join(outdir, "重复记录.xlsx"), index=False)
    before = len(df)
    df = df.drop_duplicates(subset=["学号"], keep="first").reset_index(drop=True)
    log.append(f"按学号去重：删除 {before - len(df)} 条重复记录")
    return df


def build_metrics(df, subjects, log):
    """派生指标"""
    score_cols = [f"{c}_清洗后" for c in subjects]
    df["有效科目数"] = df[score_cols].notna().sum(axis=1)
    df["总分"] = df[score_cols].sum(axis=1, min_count=1)
    df["平均分"] = df[score_cols].mean(axis=1).round(2)
    df["及格科目数"] = (df[score_cols] >= PASS_LINE).sum(axis=1)
    df["及格率"] = (df["及格科目数"] / df["有效科目数"]).round(3)

    valid = df["记录有效"] == "是"
    df["班级排名"] = np.nan
    df.loc[valid, "班级排名"] = df.loc[valid, "平均分"].rank(ascending=False, method="min").astype(int)
    top_n = max(1, int(np.ceil(valid.sum() * 0.1)))
    df["前10%"] = np.where(df["班级排名"] <= top_n, "是", "否")
    actual = int((df["前10%"] == "是").sum())
    log.append(f"有效学生 {int(valid.sum())} 人，前 10% 名额 {top_n} 人，因并列实际标记 {actual} 人")
    return df


def summarize(df, subjects, log):
    """科目维度汇总"""
    rows = []
    valid_rows = df["记录有效"] == "是"
    for c in subjects:
        col = f"{c}_清洗后"
        valid = df.loc[valid_rows, col]
        rows.append({
            "科目": c,
            "参与人数": int(valid.notna().sum()),
            "缺考人数": int((df.loc[valid_rows, c] == 0).sum()),
            "平均分": round(float(valid.mean()), 1) if valid.notna().any() else np.nan,
            "中位数": round(float(valid.median()), 1) if valid.notna().any() else np.nan,
            "最高分": float(valid.max()) if valid.notna().any() else np.nan,
            "最低分": float(valid.min()) if valid.notna().any() else np.nan,
            "及格率": round(float((valid >= PASS_LINE).mean()), 3) if valid.notna().any() else np.nan,
        })
    summary = pd.DataFrame(rows).sort_values("平均分", ascending=False)
    log.append("科目汇总完成：按平均分排序")
    return summary


def main():
    parser = argparse.ArgumentParser(description="学生成绩数据清洗")
    parser.add_argument("--input", default="data/sample/学生成绩_原始_脱敏.xlsx")
    parser.add_argument("--outdir", default="data/output")
    args = parser.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    print("=" * 60)
    print("开始处理：", args.input)

    df, subjects, log = load_table(args.input)
    print(f"  科目：{', '.join(subjects)}")

    df = normalize_types(df, subjects, log)
    df = check_id_format(df, log)
    df, n_invalid = mark_invalid_rows(df, subjects, log)
    df = drop_duplicates(df, log, args.outdir)
    df = handle_absent(df, subjects, log, args.outdir)
    df = fill_missing(df, subjects, log)
    df = build_metrics(df, subjects, log)
    summary = summarize(df, subjects, log)

    # 明细列顺序：原始列 + 派生指标
    cols = ID_COLS + subjects + [f"{c}_清洗后" for c in subjects] + [
        "记录有效", "有效科目数", "总分", "平均分", "及格科目数", "及格率", "班级排名", "前10%"
    ]
    detail = df[[c for c in cols if c in df.columns]]

    out_xlsx = os.path.join(args.outdir, "学生成绩_清洗结果.xlsx")
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        detail.to_excel(writer, sheet_name="清洗明细", index=False)
        summary.to_excel(writer, sheet_name="科目汇总", index=False)
        pd.DataFrame({"处理步骤": range(1, len(log) + 1), "说明": log}).to_excel(
            writer, sheet_name="处理日志", index=False
        )

    print("-" * 60)
    for i, item in enumerate(log, 1):
        print(f"  {i}. {item}")
    print("-" * 60)
    print(f"✅ 清洗结果：{out_xlsx}")
    print(f"   有效学生 {int((detail['记录有效'] == '是').sum())} 人 / 共 {len(detail)} 条记录")
    print("=" * 60)


if __name__ == "__main__":
    main()

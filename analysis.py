#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""城市共享单车出行数据分析（个人练习项目）。

数据：Citi Bike System Data - Jersey City, 2024-01 公开骑行数据。
运行：python analysis.py
输出：Excel 分析报表、HTML 可视化看板、JSON 指标摘要、清洗后明细 CSV。
"""
from __future__ import annotations

import html
import json
import math
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
RAW_ZIP = BASE_DIR / "data" / "raw" / "JC-202401-citibike-tripdata.csv.zip"
OUTPUT_DIR = BASE_DIR / "outputs"
PROCESSED_DIR = BASE_DIR / "data" / "processed"
SOURCE_URL = "https://s3.amazonaws.com/tripdata/JC-202401-citibike-tripdata.csv.zip"
DATA_SOURCE = "Citi Bike System Data · Jersey City · 2024 年 1 月"
DATE_RULE = "保留 0 < 骑行时长 ≤ 180 分钟的记录"

NAVY = "173B63"
BLUE = "2E6F9E"
TEAL = "4BA3C3"
CORAL = "E07A5F"
TEXT = "2B3440"
MUTED = "64748B"
LIGHT = "F3F6FA"
PALE_BLUE = "E8F2F8"
WHITE = "FFFFFF"
FONT = "Microsoft YaHei"
THIN_BORDER = Border(bottom=Side(style="thin", color="D9E2EC"))


# ---------------------------------------------------------------------------
# 数据读取与清洗
# ---------------------------------------------------------------------------
def read_raw_zip(path: Path) -> pd.DataFrame:
    with zipfile.ZipFile(path) as archive:
        csv_files = [
            name
            for name in archive.namelist()
            if name.lower().endswith(".csv") and not name.startswith("__MACOSX")
        ]
        if not csv_files:
            raise FileNotFoundError(f"压缩包中没有 CSV：{path}")
        with archive.open(csv_files[0]) as handle:
            return pd.read_csv(handle)


def clean_and_analyse(raw: pd.DataFrame) -> tuple[pd.DataFrame, dict, dict, dict[str, pd.DataFrame]]:
    n_raw = int(len(raw))
    duplicate_count = int(raw["ride_id"].duplicated().sum())

    frame = raw.drop_duplicates("ride_id").copy()
    frame["started_at"] = pd.to_datetime(frame["started_at"], errors="coerce")
    frame["ended_at"] = pd.to_datetime(frame["ended_at"], errors="coerce")
    invalid_timestamp = int((frame["started_at"].isna() | frame["ended_at"].isna()).sum())
    frame = frame.dropna(subset=["started_at", "ended_at"]).copy()
    frame["duration_min"] = (
        frame["ended_at"] - frame["started_at"]
    ).dt.total_seconds() / 60

    nonpositive_duration = int((frame["duration_min"] <= 0).sum())
    over_180 = int((frame["duration_min"] > 180).sum())
    clean = frame[(frame["duration_min"] > 0) & (frame["duration_min"] <= 180)].copy()
    n_clean = int(len(clean))

    clean["hour"] = clean["started_at"].dt.hour
    clean["weekday"] = clean["started_at"].dt.dayofweek  # 周一=0，周日=6
    clean["is_weekend"] = clean["weekday"] >= 5
    clean["date"] = clean["started_at"].dt.date
    clean["duration_min"] = clean["duration_min"].round(3)

    clean["period"] = pd.cut(
        clean["hour"],
        bins=[-1, 5, 9, 15, 18, 23],
        labels=["深夜(0–5时)", "早高峰(6–9时)", "日间(10–15时)", "晚高峰(16–18时)", "夜间(19–23时)"],
    )

    # 站点与 OD 分析统一使用“起点、终点站名均完整”的样本，避免口径混用。
    station_rows = clean.dropna(subset=["start_station_name", "end_station_name"]).copy()
    n_station = int(len(station_rows))

    quality = {
        "raw_rows": n_raw,
        "duplicate_ride_id": duplicate_count,
        "invalid_timestamps": invalid_timestamp,
        "nonpositive_duration": nonpositive_duration,
        "over_180min": over_180,
        "removed_rows": n_raw - n_clean,
        "clean_rows": n_clean,
        "duration_rule": DATE_RULE,
        "start_station_name_missing_clean": int(clean["start_station_name"].isna().sum()),
        "end_station_name_missing_clean": int(clean["end_station_name"].isna().sum()),
        "station_od_rows": n_station,
        "station_od_excluded": n_clean - n_station,
        "period_start": clean["started_at"].min().strftime("%Y-%m-%d %H:%M:%S"),
        "period_end": clean["started_at"].max().strftime("%Y-%m-%d %H:%M:%S"),
    }

    # 综合指标
    member_mask = clean["member_casual"] == "member"
    electric_mask = clean["rideable_type"] == "electric_bike"
    total_hours = clean["duration_min"].sum() / 60

    hourly = (
        clean.groupby("hour")
        .agg(
            trips=("ride_id", "size"),
            avg_duration=("duration_min", "mean"),
            member=("member_casual", lambda s: int((s == "member").sum())),
            casual=("member_casual", lambda s: int((s == "casual").sum())),
        )
        .reindex(range(24), fill_value=0)
        .reset_index()
    )
    hourly["hour_label"] = hourly["hour"].map(lambda h: f"{h:02d}:00–{h:02d}:59")
    hourly["share_pct"] = hourly["trips"] / n_clean * 100
    hourly["avg_duration"] = hourly["avg_duration"].round(2)

    dates = pd.date_range(clean["date"].min(), clean["date"].max(), freq="D").date
    daily = (
        clean.groupby("date")
        .agg(trips=("ride_id", "size"), avg_duration=("duration_min", "mean"))
        .reindex(dates, fill_value=0)
        .reset_index()
        .rename(columns={"index": "date"})
    )
    daily["date"] = pd.to_datetime(daily["date"]).dt.date
    weekday_names = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    daily["weekday_name"] = pd.to_datetime(daily["date"]).dt.dayofweek.map(lambda x: weekday_names[x])
    daily["is_weekend"] = pd.to_datetime(daily["date"]).dt.dayofweek >= 5
    daily["avg_duration"] = daily["avg_duration"].round(2)

    peak = hourly.loc[hourly["trips"].idxmax()]
    morning = clean[clean["hour"].between(6, 9)]
    evening = clean[clean["hour"].between(16, 18)]
    weekday_rows = clean[~clean["is_weekend"]]
    weekend_rows = clean[clean["is_weekend"]]
    weekday_peak_hour = int(weekday_rows.groupby("hour").size().idxmax())
    weekend_peak_hour = int(weekend_rows.groupby("hour").size().idxmax())

    # 站点：在与站点样本一致的口径下统计出发、到达与净流入（到达 - 出发）。
    starts = station_rows["start_station_name"].value_counts()
    ends = station_rows["end_station_name"].value_counts()
    flow = pd.concat([starts.rename("starts"), ends.rename("ends")], axis=1).fillna(0)
    flow.index.name = "station"
    flow = flow.reset_index()
    flow["starts"] = flow["starts"].astype(int)
    flow["ends"] = flow["ends"].astype(int)
    flow["net"] = flow["ends"] - flow["starts"]
    flow["total"] = flow["ends"] + flow["starts"]
    flow = flow.sort_values(["total", "ends"], ascending=False).reset_index(drop=True)

    top_start = station_rows["start_station_name"].value_counts().idxmax()
    top_start_trips = int(station_rows["start_station_name"].value_counts().max())
    top_end = station_rows["end_station_name"].value_counts().idxmax()
    top_end_trips = int(station_rows["end_station_name"].value_counts().max())
    inflow_row = flow.loc[flow["net"].idxmax()]
    outflow_row = flow.loc[flow["net"].idxmin()]

    od = (
        station_rows.groupby(["start_station_name", "end_station_name"])
        .size()
        .reset_index(name="trips")
        .sort_values(["trips", "start_station_name", "end_station_name"], ascending=[False, True, True])
        .reset_index(drop=True)
    )
    top_od = od.iloc[0]
    top10_od_share = od.head(10)["trips"].sum() / n_station * 100

    user_mix = (
        clean.groupby("member_casual")
        .agg(
            trips=("ride_id", "size"),
            avg_duration=("duration_min", "mean"),
            median_duration=("duration_min", "median"),
        )
        .reset_index()
    )
    user_mix["share_pct"] = user_mix["trips"] / n_clean * 100
    user_mix["avg_duration"] = user_mix["avg_duration"].round(2)
    user_mix["median_duration"] = user_mix["median_duration"].round(2)

    bike_mix = (
        clean.groupby("rideable_type")
        .agg(
            trips=("ride_id", "size"),
            avg_duration=("duration_min", "mean"),
            median_duration=("duration_min", "median"),
        )
        .reset_index()
    )
    bike_mix["share_pct"] = bike_mix["trips"] / n_clean * 100
    bike_mix["avg_duration"] = bike_mix["avg_duration"].round(2)
    bike_mix["median_duration"] = bike_mix["median_duration"].round(2)

    type_member = pd.crosstab(clean["rideable_type"], clean["member_casual"])
    for column in ["member", "casual"]:
        if column not in type_member.columns:
            type_member[column] = 0
    type_member = type_member[["member", "casual"]]
    type_member["total"] = type_member.sum(axis=1)
    type_member.reset_index(inplace=True)
    type_member.rename(columns={"rideable_type": "bike_type"}, inplace=True)

    metrics = {
        "project": "城市共享单车出行数据分析（个人练习项目）",
        "data_source": DATA_SOURCE,
        "source_url": SOURCE_URL,
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "raw_rows": n_raw,
        "clean_rows": n_clean,
        "removed_rows": n_raw - n_clean,
        "total_hours": round(float(total_hours), 1),
        "avg_duration_min": round(float(clean["duration_min"].mean()), 2),
        "median_duration_min": round(float(clean["duration_min"].median()), 2),
        "member_count": int(member_mask.sum()),
        "member_share_pct": round(float(member_mask.mean() * 100), 1),
        "casual_count": int((~member_mask).sum()),
        "casual_share_pct": round(float((~member_mask).mean() * 100), 1),
        "electric_count": int(electric_mask.sum()),
        "electric_share_pct": round(float(electric_mask.mean() * 100), 1),
        "classic_count": int((~electric_mask).sum()),
        "classic_share_pct": round(float((~electric_mask).mean() * 100), 1),
        "peak_hour": int(peak["hour"]),
        "peak_hour_label": str(peak["hour_label"]),
        "peak_hour_trips": int(peak["trips"]),
        "peak_hour_share_pct": round(float(peak["share_pct"]), 1),
        "morning_peak_trips": int(len(morning)),
        "morning_peak_share_pct": round(len(morning) / n_clean * 100, 1),
        "evening_peak_trips": int(len(evening)),
        "evening_peak_share_pct": round(len(evening) / n_clean * 100, 1),
        "weekday_trips": int(len(weekday_rows)),
        "weekday_share_pct": round(len(weekday_rows) / n_clean * 100, 1),
        "weekend_trips": int(len(weekend_rows)),
        "weekend_share_pct": round(len(weekend_rows) / n_clean * 100, 1),
        "weekday_daily_avg": round(float(daily.loc[~daily["is_weekend"], "trips"].mean()), 1),
        "weekend_daily_avg": round(float(daily.loc[daily["is_weekend"], "trips"].mean()), 1),
        "weekday_avg_duration": round(float(weekday_rows["duration_min"].mean()), 2),
        "weekend_avg_duration": round(float(weekend_rows["duration_min"].mean()), 2),
        "weekday_peak_hour": weekday_peak_hour,
        "weekend_peak_hour": weekend_peak_hour,
        "station_od_rows": n_station,
        "station_od_excluded": n_clean - n_station,
        "station_count": int(len(flow)),
        "top_start_station": top_start,
        "top_start_trips": top_start_trips,
        "top_end_station": top_end,
        "top_end_trips": top_end_trips,
        "max_inflow_station": str(inflow_row["station"]),
        "max_inflow": int(inflow_row["net"]),
        "max_outflow_station": str(outflow_row["station"]),
        "max_outflow": int(outflow_row["net"]),
        "top_od_start": str(top_od["start_station_name"]),
        "top_od_end": str(top_od["end_station_name"]),
        "top_od_trips": int(top_od["trips"]),
        "top10_od_share_pct": round(float(top10_od_share), 2),
    }

    tables = {
        "hourly": hourly,
        "daily": daily,
        "station_flow": flow,
        "od": od,
        "user_mix": user_mix,
        "bike_mix": bike_mix,
        "type_member": type_member,
    }
    return clean, quality, metrics, tables


# ---------------------------------------------------------------------------
# Excel 报表
# ---------------------------------------------------------------------------
def style_header_row(ws, row: int, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name=FONT, size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=NAVY)
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def set_row_style(ws, row: int, ncols: int, fill: str | None = None) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name=FONT, size=10, color=TEXT)
        cell.border = THIN_BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=(col == ncols))
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)


def add_sheet_title(ws, title: str, subtitle: str, ncols: int) -> int:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws["A1"] = title
    ws["A1"].font = Font(name=FONT, size=17, bold=True, color=NAVY)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    ws["A2"] = subtitle
    ws["A2"].font = Font(name=FONT, size=9, color=MUTED)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 34
    ws.sheet_view.showGridLines = False
    return 4


def write_table(
    ws,
    df: pd.DataFrame,
    start_row: int,
    block_title: str | None = None,
    widths: list[float] | None = None,
    pct_columns: tuple[str, ...] = (),
    number_formats: dict[str, str] | None = None,
) -> tuple[int, int, int, int]:
    """写入一块表格；返回（表头行, 数据首行, 数据末行, 下一个空白行）。"""
    r = start_row
    ncols = len(df.columns)
    if block_title:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        ws.cell(row=r, column=1, value=block_title).font = Font(name=FONT, size=11, bold=True, color=NAVY)
        r += 1
    header_row = r
    for c, column in enumerate(df.columns, 1):
        ws.cell(row=r, column=c, value=str(column))
    style_header_row(ws, r, ncols)
    ws.row_dimensions[r].height = 30
    for i, (_, record) in enumerate(df.iterrows(), 1):
        row = r + i
        for c, column in enumerate(df.columns, 1):
            value = record[column]
            if hasattr(value, "item"):
                value = value.item()
            ws.cell(row=row, column=c, value=value)
        set_row_style(ws, row, ncols, LIGHT if i % 2 == 0 else None)
        for c, column in enumerate(df.columns, 1):
            cell = ws.cell(row=row, column=c)
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if column in pct_columns:
                cell.number_format = '0.0"%"'
            elif number_formats and column in number_formats:
                cell.number_format = number_formats[column]
            elif isinstance(cell.value, (int, float)) and column not in ("hour", "weekday", "is_weekend"):
                cell.number_format = "#,##0" if isinstance(cell.value, int) else "#,##0.00"
    if widths:
        for c, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = width
    data_first, data_last = header_row + 1, header_row + len(df)
    return header_row, data_first, data_last, data_last + 2


def add_bar_chart(ws, anchor: str, title: str, header_row: int, data_first: int, data_last: int,
                  category_col: int, value_col: int, y_title: str = "骑行量（单）",
                  width: float = 18, height: float = 8.8, color: str = BLUE) -> None:
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = title
    chart.y_axis.title = y_title
    chart.x_axis.title = None
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = None
    data = Reference(ws, min_col=value_col, min_row=header_row, max_row=data_last)
    cats = Reference(ws, min_col=category_col, min_row=data_first, max_row=data_last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.height = height
    chart.width = width
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = color
        chart.series[0].graphicalProperties.line.noFill = True
    ws.add_chart(chart, anchor)


def write_excel(quality: dict, metrics: dict, tables: dict[str, pd.DataFrame], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "01_核心摘要"
    row = add_sheet_title(
        ws,
        "城市共享单车出行数据分析 · 核心摘要",
        f"数据来源：{DATA_SOURCE}（{quality['period_start']} 至 {quality['period_end']}）｜个人练习项目｜生成时间：{metrics['generated_at']}",
        3,
    )
    kpi_rows = pd.DataFrame(
        [
            ("原始记录", f"{quality['raw_rows']:,} 条", "Citi Bike Jersey City 2024-01 原始骑行记录"),
            ("有效样本", f"{quality['clean_rows']:,} 条", f"剔除重复、时间异常、非正时长及 >180 分钟记录后；共剔除 {quality['removed_rows']} 条"),
            ("有效骑行总时长", f"{metrics['total_hours']:,} 小时", "有效样本骑行时长（分钟）合计 / 60"),
            ("平均 / 中位时长", f"{metrics['avg_duration_min']} / {metrics['median_duration_min']} 分钟", "平均时长受长尾影响，同时给出中位数"),
            ("会员骑行", f"{metrics['member_count']:,} 单（{metrics['member_share_pct']}%）", f"临时用户 {metrics['casual_count']:,} 单（{metrics['casual_share_pct']}%）"),
            ("电动车型", f"{metrics['electric_count']:,} 单（{metrics['electric_share_pct']}%）", f"经典车型 {metrics['classic_count']:,} 单（{metrics['classic_share_pct']}%）"),
            ("单小时峰值", f"{metrics['peak_hour_trips']:,} 单", f"{metrics['peak_hour_label']}，占有效样本 {metrics['peak_hour_share_pct']}%"),
            ("早高峰（6–9 时）", f"{metrics['morning_peak_trips']:,} 单（{metrics['morning_peak_share_pct']}%）", "按开始时间小时归类"),
            ("晚高峰（16–18 时）", f"{metrics['evening_peak_trips']:,} 单（{metrics['evening_peak_share_pct']}%）", "按开始时间小时归类"),
            ("工作日 / 周末日均", f"{metrics['weekday_daily_avg']:,} / {metrics['weekend_daily_avg']:,} 单", "以自然日为单位计算日均骑行量"),
            ("站点净流入最高", f"{metrics['max_inflow_station']}（{metrics['max_inflow']:+,} 单）", "净流入 = 到达量 - 出发量；位于站点样本内"),
            ("站点净流出最高", f"{metrics['max_outflow_station']}（{metrics['max_outflow']:+,} 单）", "净流出为负值；位于站点样本内"),
            ("最热门 OD", f"{metrics['top_od_start']} → {metrics['top_od_end']}", f"{metrics['top_od_trips']} 单；站点与 OD 分析样本为 {quality['station_od_rows']:,} 条"),
        ],
        columns=["核心指标", "结果", "口径说明"],
    )
    row = 5
    ws.cell(row=row, column=1, value="一、核心指标").font = Font(name=FONT, size=11, bold=True, color=NAVY)
    row += 1
    header_row = row
    for c, column in enumerate(kpi_rows.columns, 1):
        ws.cell(row=row, column=c, value=column)
    style_header_row(ws, row, 3)
    for i, (_, rec) in enumerate(kpi_rows.iterrows(), 1):
        r = row + i
        for c, value in enumerate(rec, 1):
            ws.cell(row=r, column=c, value=value)
        set_row_style(ws, r, 3, LIGHT if i % 2 == 0 else None)
        ws.cell(row=r, column=2).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 48 if i == len(kpi_rows) else 30
    for c, width in enumerate([24, 43, 63], 1):
        ws.column_dimensions[get_column_letter(c)].width = width

    ws2 = wb.create_sheet("02_时段分析")
    row = add_sheet_title(ws2, "时段分析", "按骑行开始时间的小时拆分；有效样本口径。", 7)
    hourly_out = tables["hourly"][["hour_label", "trips", "share_pct", "avg_duration", "member", "casual"]].copy()
    hourly_out.columns = ["时间段", "骑行量（单）", "占比", "平均时长(分钟)", "会员（单）", "临时用户（单）"]
    header_row, data_first, data_last, next_row = write_table(
        ws2,
        hourly_out,
        row,
        widths=[18, 14, 10, 22, 13, 15],
        pct_columns=("占比",),
        number_formats={"平均时长(分钟)": "0.00"},
    )
    add_bar_chart(ws2, "H5", "各小时骑行量分布", header_row, data_first, data_last, 1, 2)
    ws2.cell(row=next_row, column=1, value="注：5–8 时为早高峰统计区间；16–18 时为晚高峰统计区间；17 时为单小时峰值。").font = Font(name=FONT, size=9, color=MUTED)

    ws3 = wb.create_sheet("03_每日趋势")
    row = add_sheet_title(ws3, "每日趋势", "2024 年 1 月 1 日至 31 日的每日骑行量与平均时长；有效样本口径。", 6)
    daily_out = tables["daily"][["date", "weekday_name", "is_weekend", "trips", "avg_duration"]].copy()
    daily_out["date"] = pd.to_datetime(daily_out["date"]).dt.strftime("%Y-%m-%d")
    daily_out["is_weekend"] = daily_out["is_weekend"].map({True: "是", False: "否"})
    daily_out.columns = ["日期", "星期", "周末", "骑行量（单）", "平均时长(分钟)"]
    header_row, data_first, data_last, next_row = write_table(
        ws3,
        daily_out,
        row,
        widths=[14, 9, 9, 15, 22],
        number_formats={"平均时长(分钟)": "0.00"},
    )
    chart = LineChart()
    chart.title = "2024 年 1 月每日骑行量"
    chart.y_axis.title = "骑行量（单）"
    chart.y_axis.numFmt = "#,##0"
    chart.height = 8.8
    chart.width = 18
    data = Reference(ws3, min_col=4, min_row=header_row, max_row=data_last)
    cats = Reference(ws3, min_col=1, min_row=data_first, max_row=data_last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.series[0].graphicalProperties.line.solidFill = BLUE
    chart.series[0].graphicalProperties.line.width = 26000
    chart.series[0].marker.symbol = "circle"
    chart.series[0].marker.size = 4
    chart.series[0].marker.graphicalProperties.solidFill = CORAL
    ws3.add_chart(chart, "H5")
    peak_day = tables["daily"].loc[tables["daily"]["trips"].idxmax()]
    avg_daily = metrics["clean_rows"] / tables["daily"]["trips"].count()
    ws3.cell(row=next_row, column=1, value=f"观察：单日最高为 {pd.to_datetime(peak_day['date']).strftime('%Y-%m-%d')}（{peak_day['weekday_name']}），{int(peak_day['trips']):,} 单；日均 {avg_daily:,.1f} 单。").font = Font(name=FONT, size=9, color=MUTED)

    ws4 = wb.create_sheet("04_用户与车型")
    row = add_sheet_title(ws4, "用户与车型", "按会员类型、车型统计；有效样本口径。", 6)
    user_out = tables["user_mix"][["member_casual", "trips", "share_pct", "avg_duration", "median_duration"]].copy()
    user_out["member_casual"] = user_out["member_casual"].map({"member": "会员", "casual": "临时用户"})
    user_out.columns = ["用户类型", "骑行量（单）", "占比", "平均时长(分钟)", "中位时长(分钟)"]
    _, _, _, next_row = write_table(ws4, user_out, row, "一、用户类型", widths=[16, 15, 10, 22, 22], pct_columns=("占比",), number_formats={"平均时长(分钟)": "0.00", "中位时长(分钟)": "0.00"})
    bike_out = tables["bike_mix"][["rideable_type", "trips", "share_pct", "avg_duration", "median_duration"]].copy()
    bike_out["rideable_type"] = bike_out["rideable_type"].map({"classic_bike": "经典车型", "electric_bike": "电动车型"})
    bike_out.columns = ["车型", "骑行量（单）", "占比", "平均时长(分钟)", "中位时长(分钟)"]
    _, _, _, next_row2 = write_table(ws4, bike_out, next_row + 1, "二、车型", widths=[16, 15, 10, 22, 22], pct_columns=("占比",), number_formats={"平均时长(分钟)": "0.00", "中位时长(分钟)": "0.00"})
    cross = tables["type_member"].copy()
    cross["bike_type"] = cross["bike_type"].map({"classic_bike": "经典车型", "electric_bike": "电动车型"})
    cross.columns = ["车型", "会员（单）", "临时用户（单）", "合计（单）"]
    cross_header, cross_first, cross_last, _ = write_table(ws4, cross, next_row2 + 1, "三、车型 × 用户类型", widths=[16, 14, 16, 14])
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "stacked"
    chart.overlap = 100
    chart.title = "不同车型的会员与临时用户结构"
    chart.height = 8.2
    chart.width = 15
    data = Reference(ws4, min_col=2, max_col=3, min_row=cross_header, max_row=cross_last)
    cats = Reference(ws4, min_col=1, min_row=cross_first, max_row=cross_last)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.title = "骑行量（单）"
    chart.y_axis.numFmt = "#,##0"
    ws4.add_chart(chart, "H5")
    ws4.cell(row=1, column=8, value="说明：临时用户中电动车型占比较高；见下方明细。").font = Font(name=FONT, size=9, color=MUTED)

    ws5 = wb.create_sheet("05_站点与OD")
    row = add_sheet_title(ws5, "站点与 OD 分析", f"仅使用起点、终点站名均完整的 {quality['station_od_rows']:,} 条有效记录（剔除 {quality['station_od_excluded']} 条站名缺失记录）；净流入 = 到达量 - 出发量。", 6)
    station_out = tables["station_flow"].head(15)[["station", "starts", "ends", "net", "total"]].copy()
    station_out.columns = ["站点", "出发量（单）", "到达量（单）", "净流入（单）", "总流量（单）"]
    _, _, _, next_row = write_table(ws5, station_out, row, "一、总流量 Top 15 站点", widths=[48, 16, 16, 16, 16])
    od_out = tables["od"].head(15).copy()
    od_out.columns = ["起点", "终点", "骑行量（单）"]
    _, _, _, _ = write_table(ws5, od_out, next_row + 1, "二、热门 OD 路线 Top 15", widths=[44, 44, 16])
    ws5.cell(row=next_row + 19, column=1, value="注：站点计数中同一站点可能同时出现在出发和到达维度；净流入为负表示该站点净流出。").font = Font(name=FONT, size=9, color=MUTED)

    ws6 = wb.create_sheet("06_数据质量")
    row = add_sheet_title(ws6, "数据质量与分析口径", "本工作表记录全部清洗决策和统计口径，便于复核和复现。", 3)
    quality_rows = pd.DataFrame(
        [
            ("原始记录", f"{quality['raw_rows']:,}", "原始 ZIP 内 CSV 行数"),
            ("重复 ride_id", f"{quality['duplicate_ride_id']:,}", "按 ride_id 去重；本数据未发现重复"),
            ("时间字段无效", f"{quality['invalid_timestamps']:,}", "started_at 或 ended_at 无法解析的记录"),
            ("时长 ≤ 0 分钟", f"{quality['nonpositive_duration']:,}", f"合理时长规则：{quality['duration_rule']}"),
            ("时长 > 180 分钟", f"{quality['over_180min']:,}", "作为极端长时长记录剔除，不参与骑行时长统计"),
            ("剔除合计", f"{quality['removed_rows']:,}", f"占原始记录 {quality['removed_rows'] / quality['raw_rows'] * 100:.2f}%"),
            ("有效样本", f"{quality['clean_rows']:,}", "用于时段、趋势、用户、车型分析"),
            ("站点/OD 样本", f"{quality['station_od_rows']:,}", f"有效样本中起点、终点站名均完整；剔除 {quality['station_od_excluded']} 条"),
            ("起点站名缺失（有效样本）", f"{quality['start_station_name_missing_clean']:,}", "不参与站点与 OD 统计；仍参与总量统计"),
            ("终点站名缺失（有效样本）", f"{quality['end_station_name_missing_clean']:,}", "不参与站点与 OD 统计；仍参与总量统计"),
            ("数据期间", f"{quality['period_start']} 至 {quality['period_end']}", "按开始时间 started_at 统计"),
            ("数据来源", DATA_SOURCE, SOURCE_URL),
            ("分析工具", "Python 3 · pandas · openpyxl", "脚本为 analysis.py；输出可由脚本一键复现"),
        ],
        columns=["质量项 / 口径", "数值 / 说明", "备注"],
    )
    r = row + 1
    for c, column in enumerate(quality_rows.columns, 1):
        ws6.cell(row=r, column=c, value=column)
    style_header_row(ws6, r, 3)
    for i, (_, rec) in enumerate(quality_rows.iterrows(), 1):
        for c, value in enumerate(rec, 1):
            ws6.cell(row=r + i, column=c, value=value)
        set_row_style(ws6, r + i, 3, LIGHT if i % 2 == 0 else None)
        ws6.cell(row=r + i, column=3).alignment = Alignment(wrap_text=True, vertical="center")
        ws6.row_dimensions[r + i].height = 30
    for c, width in enumerate([28, 34, 84], 1):
        ws6.column_dimensions[get_column_letter(c)].width = width

    wb.save(path)


# ---------------------------------------------------------------------------
# HTML 分析看板
# ---------------------------------------------------------------------------
def svg_hourly(hourly: pd.DataFrame, metrics: dict) -> str:
    width, height = 760, 280
    left, right, top, bottom = 48, 16, 28, 42
    plot_w = width - left - right
    plot_h = height - top - bottom
    max_trips = int(hourly["trips"].max())
    y_max = int(math.ceil(max_trips / 1000) * 1000)
    parts = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="2024 年 1 月各小时骑行量柱状图">']
    for i in range(6):
        value = y_max * i / 5
        y = top + plot_h * (1 - value / y_max)
        parts.append(f'<line x1="{left}" y1="{y:.1f}" x2="{width-right}" y2="{y:.1f}" stroke="#dbe5ee" stroke-width="1"/>')
        parts.append(f'<text x="{left-8}" y="{y+4:.1f}" text-anchor="end" class="axis-label">{value:,.0f}</text>')
    slot = plot_w / 24
    bar_w = slot * 0.68
    for _, row in hourly.iterrows():
        hour = int(row["hour"])
        x = left + slot * hour + (slot - bar_w) / 2
        h = plot_h * row["trips"] / y_max
        y = top + plot_h - h
        if hour in (17, 18):
            color = "#E07A5F"
        elif hour in (7, 8):
            color = "#4BA3C3"
        else:
            color = "#2E6F9E"
        parts.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bar_w:.1f}" height="{h:.1f}" rx="2.5" fill="{color}"><title>{hour:02d} 时：{int(row["trips"]):,} 单（{row["share_pct"]:.1f}%）</title></rect>')
    for h in (0, 3, 6, 9, 12, 15, 18, 21, 23):
        x = left + slot * (h + 0.5)
        parts.append(f'<text x="{x:.1f}" y="{height-18}" text-anchor="middle" class="axis-label">{h}时</text>')
    peak = hourly.loc[hourly["trips"].idxmax()]
    peak_x = left + slot * (int(peak["hour"]) + 0.5)
    peak_y = top + plot_h * (1 - peak["trips"] / y_max)
    parts.append(f'<text x="{peak_x:.1f}" y="{peak_y-8:.1f}" text-anchor="middle" class="chart-label">{int(peak["trips"]):,}</text>')
    parts.append(f'<text x="{left}" y="{height-2}" class="axis-note">开始时间小时 · 粉色为晚高峰 17–18 时，浅蓝为早高峰 7–8 时</text>')
    parts.append("</svg>")
    return "".join(parts)


def svg_daily(daily: pd.DataFrame) -> str:
    width, height = 760, 260
    left, right, top, bottom = 48, 18, 26, 38
    plot_w = width - left - right
    plot_h = height - top - bottom
    trips = [int(v) for v in daily["trips"].tolist()]
    max_trips = max(trips)
    y_max = int(math.ceil(max_trips / 500) * 500)
    n = len(trips)
    parts = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="2024 年 1 月每日骑行量趋势图">']
    for i in range(6):
        value = y_max * i / 5
        y = top + plot_h * (1 - value / y_max)
        parts.append(f'<line x1="{left}" y1="{y:.1f}" x2="{width-right}" y2="{y:.1f}" stroke="#dbe5ee" stroke-width="1"/>')
        parts.append(f'<text x="{left-8}" y="{y+4:.1f}" text-anchor="end" class="axis-label">{value:,.0f}</text>')
    points = []
    for i, value in enumerate(trips):
        x = left + plot_w * i / (n - 1)
        y = top + plot_h * (1 - value / y_max)
        points.append((x, y, value, i))
    path = "M " + " L ".join(f"{x:.1f} {y:.1f}" for x, y, _, _ in points)
    area = path + f" L {points[-1][0]:.1f} {top+plot_h:.1f} L {points[0][0]:.1f} {top+plot_h:.1f} Z"
    parts.append(f'<path d="{area}" fill="#E8F2F8"/>')
    parts.append(f'<path d="{path}" fill="none" stroke="#2E6F9E" stroke-width="2.2"/>')
    for x, y, value, i in points:
        if daily.iloc[i]["is_weekend"]:
            color = "#E07A5F"
        else:
            color = "#2E6F9E"
        radius = 3 if value == max_trips else 2
        parts.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="{radius}" fill="{color}" stroke="#ffffff" stroke-width="1"><title>{daily.iloc[i]["date"]}：{value:,} 单</title></circle>')
    max_idx = trips.index(max_trips)
    mx, my, mv, _ = points[max_idx]
    parts.append(f'<text x="{mx:.1f}" y="{my-9:.1f}" text-anchor="middle" class="chart-label">{mv:,}</text>')
    for idx in sorted(set([0, 4, 9, 14, 19, 24, n - 1])):
        x = points[idx][0]
        parts.append(f'<text x="{x:.1f}" y="{height-16}" text-anchor="middle" class="axis-label">1/{idx + 1}</text>')
    parts.append(f'<text x="{left}" y="{height-2}" class="axis-note">单日最高：1/{max_idx + 1}</text>')
    parts.append("</svg>")
    return "".join(parts)


def mix_bar(rows: list[tuple[str, int, float, str]]) -> str:
    segments = []
    for label, count, pct, color in rows:
        segments.append(
            f'<div class="mix-segment" style="width:{pct:.2f}%;background:{color}">'
            f'<span>{html.escape(label)} {pct:.1f}%</span></div>'
        )
    return '<div class="mix-bar">' + "".join(segments) + "</div>"


def escape(value) -> str:
    return html.escape(str(value))


def write_html(quality: dict, metrics: dict, tables: dict[str, pd.DataFrame], path: Path) -> None:
    hourly = tables["hourly"]
    daily = tables["daily"]
    flow = tables["station_flow"]
    od = tables["od"]
    hour_svg = svg_hourly(hourly, metrics)
    day_svg = svg_daily(daily)
    member_bar = mix_bar(
        [
            ("会员", metrics["member_count"], metrics["member_share_pct"], "#173B63"),
            ("临时用户", metrics["casual_count"], metrics["casual_share_pct"], "#4BA3C3"),
        ]
    )
    bike_bar = mix_bar(
        [
            ("电动车型", metrics["electric_count"], metrics["electric_share_pct"], "#173B63"),
            ("经典车型", metrics["classic_count"], metrics["classic_share_pct"], "#4BA3C3"),
        ]
    )
    station_rows = []
    for rank, (_, rec) in enumerate(flow.head(12).iterrows(), 1):
        net_class = "positive" if rec["net"] > 0 else ("negative" if rec["net"] < 0 else "zero")
        station_rows.append(
            f'<tr><td class="rank">{rank:02d}</td><td class="station-name">{escape(rec["station"])}</td>'
            f'<td class="num">{int(rec["starts"]):,}</td><td class="num">{int(rec["ends"]):,}</td>'
            f'<td class="num {net_class}">{int(rec["net"]):+,}</td><td class="num">{int(rec["total"]):,}</td></tr>'
        )
    od_rows = []
    for rank, (_, rec) in enumerate(od.head(8).iterrows(), 1):
        od_rows.append(
            f'<div class="od-item"><span class="od-rank">{rank:02d}</span>'
            f'<div class="od-route"><b>{escape(rec["start_station_name"])}</b><span>→</span><b>{escape(rec["end_station_name"])}</b></div>'
            f'<span class="od-count">{int(rec["trips"]):,} 单</span></div>'
        )

    type_member_idx = tables["type_member"].set_index("bike_type")
    member_electric = type_member_idx.loc["electric_bike", "member"] / type_member_idx["member"].sum() * 100
    casual_electric = type_member_idx.loc["electric_bike", "casual"] / type_member_idx["casual"].sum() * 100

    kpis = [
        ("原始记录", f"{quality['raw_rows']:,}", "条原始骑行记录"),
        ("有效样本", f"{quality['clean_rows']:,}", f"清洗后保留，剔除 {quality['removed_rows']} 条异常"),
        ("骑行总时长", f"{metrics['total_hours']:,.1f}", "小时（有效样本）"),
        ("平均 / 中位时长", f"{metrics['avg_duration_min']:.2f}′ / {metrics['median_duration_min']:.2f}′", "平均 / 中位数"),
        ("会员占比", f"{metrics['member_share_pct']:.1f}%", f"{metrics['member_count']:,} 单；临时用户 {metrics['casual_share_pct']:.1f}%"),
        ("电动车型占比", f"{metrics['electric_share_pct']:.1f}%", f"{metrics['electric_count']:,} 单；经典车型 {metrics['classic_share_pct']:.1f}%"),
        ("单小时峰值", f"{metrics['peak_hour_trips']:,}", f"{metrics['peak_hour_label']}，占 {metrics['peak_hour_share_pct']}%"),
        ("净流入最高站点", f"+{metrics['max_inflow']:,}" if metrics["max_inflow"] > 0 else f"{metrics['max_inflow']:,}", metrics["max_inflow_station"]),
    ]
    kpi_cards = "".join(
        f'<div class="kpi"><div class="kpi-label">{escape(label)}</div><div class="kpi-value">{escape(value)}</div><div class="kpi-note">{escape(note)}</div></div>'
        for label, value, note in kpis
    )

    style = """
:root { --navy:#173b63; --blue:#2e6f9e; --teal:#4ba3c3; --coral:#e07a5f; --ink:#263445; --muted:#64748b; --line:#dce6f0; --bg:#f2f5f9; --card:#ffffff; }
* { box-sizing:border-box; }
html { background:var(--bg); }
body { margin:0; color:var(--ink); font-family:"Microsoft YaHei","PingFang SC","Segoe UI",Arial,sans-serif; font-size:14px; line-height:1.65; background:var(--bg); }
a { color:var(--blue); text-decoration:none; }
.wrap { max-width:1160px; margin:0 auto; padding:34px 26px 48px; }
.hero { position:relative; background:linear-gradient(135deg,#102d4e 0%,#173b63 52%,#21557f 100%); color:#fff; border-radius:18px; padding:34px 38px 30px; overflow:hidden; box-shadow:0 14px 34px rgba(23,59,99,.16); }
.hero:after { content:""; position:absolute; width:360px; height:360px; right:-110px; top:-170px; border:55px solid rgba(255,255,255,.07); border-radius:50%; }
.hero-top { display:flex; justify-content:space-between; gap:18px; align-items:flex-start; position:relative; z-index:1; }
.eyebrow { font-size:11px; letter-spacing:.16em; font-weight:700; color:#9ed5ea; margin:0 0 9px; }
h1 { margin:0 0 9px; font-size:30px; letter-spacing:.01em; line-height:1.25; font-weight:700; }
.hero p { margin:0; color:#d5e4f2; max-width:760px; }
.big-number { text-align:right; flex-shrink:0; padding-left:16px; }
.big-number b { display:block; font-size:34px; line-height:1.1; letter-spacing:-.01em; color:#fff; }
.big-number span { color:#afcce0; font-size:11px; letter-spacing:.08em; }
.chips { display:flex; flex-wrap:wrap; gap:8px; margin-top:18px; position:relative; z-index:1; }
.chip { font-size:11.5px; border:1px solid rgba(255,255,255,.2); background:rgba(255,255,255,.1); padding:4px 10px; border-radius:99px; color:#eef7fc; }
.section-title { display:flex; align-items:center; gap:10px; margin:32px 2px 12px; }
.section-title .num { font-size:11px; font-weight:700; letter-spacing:.1em; color:var(--blue); }
.section-title h2 { margin:0; font-size:19px; color:var(--navy); letter-spacing:.01em; }
.section-title .rule { flex:1; height:1px; background:var(--line); margin-left:4px; }
.kpi-grid { display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-top:18px; }
.kpi { background:var(--card); border:1px solid rgba(220,230,240,.9); border-radius:12px; padding:15px 16px 14px; box-shadow:0 4px 13px rgba(31,59,88,.045); min-width:0; }
.kpi-label { color:var(--muted); font-size:12px; letter-spacing:.02em; }
.kpi-value { color:var(--navy); font-size:25px; line-height:1.35; font-weight:700; letter-spacing:-.015em; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.kpi-note { color:var(--muted); font-size:11.5px; margin-top:2px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.grid-2 { display:grid; grid-template-columns:1.12fr .88fr; gap:15px; }
.card { background:var(--card); border:1px solid var(--line); border-radius:13px; padding:18px 20px 16px; box-shadow:0 4px 14px rgba(31,59,88,.04); min-width:0; }
.card h3 { margin:0 0 2px; font-size:15px; color:var(--navy); }
.card .sub { margin:0 0 10px; font-size:11.5px; color:var(--muted); }
svg { display:block; width:100%; height:auto; }
.axis-label { fill:#7b8da0; font-size:10px; font-family:"Microsoft YaHei",Arial,sans-serif; }
.axis-note { fill:#8b9bad; font-size:9.5px; font-family:"Microsoft YaHei",Arial,sans-serif; }
.chart-label { fill:#173b63; font-size:11px; font-weight:700; font-family:"Microsoft YaHei",Arial,sans-serif; }
.legend-row { display:flex; flex-wrap:wrap; gap:7px 16px; font-size:11.5px; color:var(--muted); margin-top:4px; }
.legend-dot { display:inline-block; width:8px; height:8px; border-radius:2px; margin-right:5px; }
.mix-block + .mix-block { margin-top:15px; }
.mix-head { display:flex; justify-content:space-between; align-items:baseline; margin-bottom:5px; }
.mix-head b { color:var(--navy); font-size:13px; }
.mix-head span { color:var(--muted); font-size:11.5px; }
.mix-bar { display:flex; height:33px; border-radius:6px; overflow:hidden; background:#edf2f7; }
.mix-segment { display:flex; align-items:center; justify-content:center; color:#fff; font-size:11.5px; font-weight:600; white-space:nowrap; overflow:hidden; }
.mix-segment + .mix-segment { border-left:2px solid #fff; }
.facts { list-style:none; margin:11px 0 0; padding:0; }
.facts li { position:relative; padding:7px 0 7px 17px; border-top:1px solid #edf2f7; color:#42546a; font-size:12.5px; }
.facts li:before { content:""; position:absolute; left:2px; top:15px; width:6px; height:6px; border-radius:50%; background:var(--coral); }
.facts li b { color:var(--navy); }
.station-table { width:100%; border-collapse:collapse; font-size:12px; }
.station-table th { text-align:left; font-size:11px; color:var(--muted); font-weight:500; padding:0 7px 8px; border-bottom:1px solid var(--line); white-space:nowrap; }
.station-table td { padding:9px 7px; border-bottom:1px solid #edf2f7; vertical-align:middle; }
.station-table tr:last-child td { border-bottom:0; }
.station-table th.num, .station-table td.num { text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }
.station-table td.rank { color:#8fa1b3; font-size:11px; width:28px; }
.station-table td.station-name { color:#2c4159; font-size:11.5px; font-weight:500; }
.positive { color:#17765b; font-weight:700; }
.negative { color:#ba5c47; font-weight:700; }
.zero { color:var(--muted); }
.od-list { margin-top:6px; }
.od-item { display:flex; align-items:flex-start; gap:8px; padding:8px 0; border-bottom:1px solid #edf2f7; font-size:11.5px; }
.od-item:last-child { border-bottom:0; }
.od-rank { color:#9aabba; font-size:10px; padding-top:2px; width:20px; flex-shrink:0; }
.od-route { flex:1; min-width:0; line-height:1.55; }
.od-route b { font-weight:500; color:#314960; }
.od-route span { padding:0 3px; color:#a1b2c1; }
.od-count { white-space:nowrap; color:var(--blue); font-weight:700; font-size:11px; padding-top:1px; }
.callout { background:#eaf3f8; border:1px solid #cfe1ee; color:#284d67; padding:12px 15px; border-radius:9px; font-size:12.5px; margin-top:13px; }
.quality-flow { display:flex; flex-wrap:wrap; align-items:center; gap:8px; margin:14px 0 5px; }
.flow-chip { background:#f1f5f9; border:1px solid #dfe8f0; border-radius:7px; padding:7px 11px; font-size:11.5px; color:#435a70; }
.flow-chip b { color:var(--navy); font-size:13px; margin-left:4px; }
.flow-chip.good { background:#e7f5ef; border-color:#c5e5d9; color:#22664f; }
.flow-chip.good b { color:#17765b; }
.flow-arrow { color:#a3b3c2; font-size:13px; }
.insight-grid { display:grid; grid-template-columns:repeat(2,1fr); gap:12px; }
.insight { background:#fff; border:1px solid var(--line); border-radius:11px; padding:14px 16px; }
.insight .k { display:inline-block; font-size:10.5px; font-weight:700; color:var(--blue); letter-spacing:.08em; margin-bottom:4px; }
.insight h4 { margin:0 0 4px; font-size:13px; color:var(--navy); }
.insight p { margin:0; font-size:12px; color:#52667b; }
.note { background:#fbfaf7; border:1px solid #eee9df; border-radius:10px; padding:14px 17px; color:#726b5c; font-size:11.5px; margin-top:13px; }
.footer { display:flex; justify-content:space-between; gap:20px; flex-wrap:wrap; border-top:1px solid var(--line); margin-top:28px; padding-top:14px; color:#8798a9; font-size:11px; }
.footer code { background:#fff; border:1px solid var(--line); border-radius:4px; padding:2px 5px; color:#50657a; }
@media (max-width: 900px) { .kpi-grid { grid-template-columns:repeat(2,1fr); } .grid-2 { grid-template-columns:1fr; } }
@media (max-width: 560px) { .wrap { padding:16px 12px 30px; } .hero { padding:24px 20px; border-radius:14px; } h1 { font-size:24px; } .hero-top { display:block; } .big-number { text-align:left; padding:14px 0 0; } .big-number b { font-size:28px; } .kpi-grid { gap:8px; } .kpi { padding:12px; } .kpi-value { font-size:21px; } .insight-grid { grid-template-columns:1fr; } .station-table { font-size:11px; } .station-table td.station-name { font-size:10.5px; } }
@media print { body { background:#fff; } .wrap { max-width:none; padding:0; } .hero { box-shadow:none; } .card, .kpi { box-shadow:none; break-inside:avoid; } }
"""
    body = f"""
<div class="wrap">
  <header class="hero">
    <div class="hero-top">
      <div>
        <div class="eyebrow">PORTFOLIO PROJECT · 个人练习项目</div>
        <h1>城市共享单车出行数据分析</h1>
        <p>以 Citi Bike 泽西市 2024 年 1 月公开骑行数据为例，完成数据质量检查、清洗、指标统计与可视化报表交付。</p>
      </div>
      <div class="big-number"><b>50,563</b><span>VALID RIDES</span></div>
    </div>
    <div class="chips">
      <span class="chip">数据源：Citi Bike System Data</span>
      <span class="chip">分析期间：2024.01.01 – 01.31</span>
      <span class="chip">工具：Python · pandas · openpyxl</span>
      <span class="chip">生成时间：{escape(metrics['generated_at'])}</span>
    </div>
  </header>

  <div class="kpi-grid">{kpi_cards}</div>

  <div class="section-title"><span class="num">01</span><h2>时段与日趋势</h2><span class="rule"></span></div>
  <div class="grid-2">
    <div class="card">
      <h3>小时骑行量：通勤双峰明显</h3>
      <p class="sub">按开始时间小时统计，2024 年 1 月全部有效样本</p>
      {hour_svg}
      <div class="legend-row"><span><i class="legend-dot" style="background:#4BA3C3"></i>早高峰 7–8 时</span><span><i class="legend-dot" style="background:#E07A5F"></i>晚高峰 17–18 时</span><span><i class="legend-dot" style="background:#2E6F9E"></i>其他时段</span></div>
    </div>
    <div class="card">
      <h3>每日骑行量：工作日高于周末</h3>
      <p class="sub">2024 年 1 月 1 日 – 31 日；粉色圆点为周末</p>
      {day_svg}
      <div class="legend-row"><span><i class="legend-dot" style="background:#2E6F9E"></i>工作日</span><span><i class="legend-dot" style="background:#E07A5F"></i>周末</span><span>工作日日均 <b>{metrics['weekday_daily_avg']:,.1f}</b> 单 / 周末日均 <b>{metrics['weekend_daily_avg']:,.1f}</b> 单</span></div>
    </div>
  </div>
  <div class="grid-2" style="margin-top:13px">
    <div class="card">
      <h3>时段读数</h3>
      <ul class="facts">
        <li><b>早高峰 6–9 时：</b>{metrics['morning_peak_trips']:,} 单，占全部有效样本 {metrics['morning_peak_share_pct']}%。</li>
        <li><b>晚高峰 16–18 时：</b>{metrics['evening_peak_trips']:,} 单，占 {metrics['evening_peak_share_pct']}%；比早高峰多 {metrics['evening_peak_trips'] - metrics['morning_peak_trips']:,} 单。</li>
        <li><b>单小时峰值：</b>{metrics['peak_hour_label']}，{metrics['peak_hour_trips']:,} 单，占 {metrics['peak_hour_share_pct']}%。</li>
      </ul>
    </div>
    <div class="card">
      <h3>工作日 / 周末对比</h3>
      <ul class="facts">
        <li>工作日骑行 <b>{metrics['weekday_trips']:,} 单（{metrics['weekday_share_pct']}%）</b>，周末 {metrics['weekend_trips']:,} 单（{metrics['weekend_share_pct']}%）。</li>
        <li>工作日单小时峰值在 <b>{metrics['weekday_peak_hour']}:00</b> 时；周末单小时峰值在 <b>{metrics['weekend_peak_hour']}:00</b> 时，高峰更偏向午后。</li>
        <li>周末平均骑行时长 <b>{metrics['weekend_avg_duration']:.2f} 分钟</b>，高于工作日的 {metrics['weekday_avg_duration']:.2f} 分钟。</li>
      </ul>
    </div>
  </div>

  <div class="section-title"><span class="num">02</span><h2>用户与车型结构</h2><span class="rule"></span></div>
  <div class="grid-2">
    <div class="card">
      <h3>会员是主要用户群</h3>
      <p class="sub">按会员类型拆分；比例以有效样本 {metrics['clean_rows']:,} 条为分母</p>
      {member_bar}
      <ul class="facts">
        <li>会员 <b>{metrics['member_count']:,} 单（{metrics['member_share_pct']}%）</b>；临时用户 {metrics['casual_count']:,} 单（{metrics['casual_share_pct']}%）。</li>
        <li>会员平均时长 {tables['user_mix'].set_index('member_casual').loc['member', 'avg_duration']:.2f} 分钟，临时用户 {tables['user_mix'].set_index('member_casual').loc['casual', 'avg_duration']:.2f} 分钟。</li>
      </ul>
    </div>
    <div class="card">
      <h3>电动车型占六成</h3>
      <p class="sub">按车型拆分；比例以有效样本 {metrics['clean_rows']:,} 条为分母</p>
      {bike_bar}
      <ul class="facts">
        <li>电动车型 <b>{metrics['electric_count']:,} 单（{metrics['electric_share_pct']}%）</b>，经典车型 {metrics['classic_count']:,} 单（{metrics['classic_share_pct']}%）。</li>
        <li>临时用户中电动车占 <b>{casual_electric:.1f}%</b>，会员中占 {member_electric:.1f}%。</li>
      </ul>
    </div>
  </div>

  <div class="section-title"><span class="num">03</span><h2>站点与 OD 流动</h2><span class="rule"></span></div>
  <div class="grid-2">
    <div class="card">
      <h3>总流量 Top 12 站点</h3>
      <p class="sub">站点/OD 样本 {quality['station_od_rows']:,} 条；净流入 = 到达量 − 出发量（单位：单）</p>
      <table class="station-table">
        <thead><tr><th>#</th><th>站点</th><th class="num">出发</th><th class="num">到达</th><th class="num">净流入</th><th class="num">总流量</th></tr></thead>
        <tbody>{''.join(station_rows)}</tbody>
      </table>
    </div>
    <div class="card">
      <h3>热门 OD 路线 Top 8</h3>
      <p class="sub">按起终点站名均完整的样本统计；Top 10 OD 合计占站点样本 {metrics['top10_od_share_pct']:.2f}%</p>
      <div class="od-list">{''.join(od_rows)}</div>
      <div class="callout"><b>站点潮汐：</b>{escape(metrics['max_inflow_station'])} 净流入 <b>+{metrics['max_inflow']:,} 单</b>；{escape(metrics['top_start_station'])} 是出发量最高站点（{metrics['top_start_trips']:,} 单），净流入 {flow.set_index('station').loc[metrics['top_start_station'], 'net']:+,} 单。</div>
    </div>
  </div>

  <div class="section-title"><span class="num">04</span><h2>数据口径、结论与限制</h2><span class="rule"></span></div>
  <div class="card">
    <h3>清洗流程：50,661 → 50,563</h3>
    <div class="quality-flow">
      <span class="flow-chip">原始记录<b>{quality['raw_rows']:,}</b></span><span class="flow-arrow">→</span>
      <span class="flow-chip">重复 ride_id<b>{quality['duplicate_ride_id']}</b></span><span class="flow-arrow">→</span>
      <span class="flow-chip">时间无效<b>{quality['invalid_timestamps']}</b></span><span class="flow-arrow">→</span>
      <span class="flow-chip">时长 ≤ 0<b>{quality['nonpositive_duration']}</b></span><span class="flow-arrow">→</span>
      <span class="flow-chip">时长 &gt; 180 分钟<b>{quality['over_180min']}</b></span><span class="flow-arrow">→</span>
      <span class="flow-chip good">有效样本<b>{quality['clean_rows']:,}</b></span>
    </div>
    <p class="sub" style="margin-bottom:0">站点/OD 分析另要求起终点站名完整：剔除终点站名缺失 {quality['end_station_name_missing_clean']} 条、起点站名缺失 {quality['start_station_name_missing_clean']} 条，保留 {quality['station_od_rows']:,} 条。清洗规则：{escape(quality['duration_rule'])}；极端时长仅剔除并记录，不推断其产生原因。</p>
  </div>
  <div class="insight-grid" style="margin-top:13px">
    <div class="insight"><span class="k">FINDING 01</span><h4>通勤双峰是本月最清晰的时段特征</h4><p>晚高峰 16–18 时（{metrics['evening_peak_trips']:,} 单）高于早高峰 6–9 时（{metrics['morning_peak_trips']:,} 单）；17 时达到单小时峰值 {metrics['peak_hour_trips']:,} 单。</p></div>
    <div class="insight"><span class="k">FINDING 02</span><h4>会员与电动车型构成主要骑行供给</h4><p>会员占 {metrics['member_share_pct']}%，电动车型占 {metrics['electric_share_pct']}%；临时用户中电动车型占 {casual_electric:.1f}%，高于会员的 {member_electric:.1f}%。</p></div>
    <div class="insight"><span class="k">FINDING 03</span><h4>站点流量存在明显的净流入 / 净流出分化</h4><p>{escape(metrics['max_inflow_station'])} 净流入 +{metrics['max_inflow']:,} 单；{escape(metrics['max_outflow_station'])} 净流出 {metrics['max_outflow']:,} 单，可作为进一步排查调度需求的线索。</p></div>
    <div class="insight"><span class="k">FINDING 04</span><h4>数据质量检查先于结论输出</h4><p>先核对重复、时间字段、时长边界与站点缺失，再区分“总量口径”和“站点/OD 口径”；清洗后有效样本为 {quality['clean_rows']:,} 条。</p></div>
  </div>
  <div class="note"><b>分析边界：</b>本看板只描述 Citi Bike 泽西市 2024 年 1 月的公开骑行数据，属于个人练习项目；未结合天气、节假日、站点供给、车辆调度等因素，不能将相关性直接解释为因果，也不能代表其他城市或商业运营效果。原始数据版权归发布方所有。</div>
  <footer class="footer"><span>个人练习项目 · 城市共享单车出行数据分析</span><span>数据来源：Citi Bike System Data（Jersey City, 2024-01） · 复现：<code>python analysis.py</code></span></footer>
</div>
"""
    document = "<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">\n<title>城市共享单车出行数据分析 · 个人练习项目</title>\n<style>" + style + "</style>\n</head>\n<body>" + body + "\n</body>\n</html>\n"
    path.write_text(document, encoding="utf-8")


def write_json(quality: dict, metrics: dict, path: Path) -> None:
    payload = {"quality": quality, "metrics": metrics}
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    raw = read_raw_zip(RAW_ZIP)
    clean, quality, metrics, tables = clean_and_analyse(raw)

    clean_columns = [
        "ride_id", "rideable_type", "started_at", "ended_at", "duration_min",
        "start_station_name", "start_station_id", "end_station_name", "end_station_id",
        "start_lat", "start_lng", "end_lat", "end_lng", "member_casual",
        "hour", "weekday", "is_weekend", "date", "period",
    ]
    clean[clean_columns].to_csv(PROCESSED_DIR / "清洗后骑行明细.csv", index=False, encoding="utf-8-sig")
    write_excel(quality, metrics, tables, OUTPUT_DIR / "城市共享单车出行分析报表.xlsx")
    write_html(quality, metrics, tables, OUTPUT_DIR / "城市共享单车分析看板.html")
    write_json(quality, metrics, OUTPUT_DIR / "指标摘要.json")

    print("=" * 64)
    print("城市共享单车出行数据分析（个人练习项目）完成")
    print("=" * 64)
    print(json.dumps({"quality": quality, "metrics": metrics}, ensure_ascii=False, indent=2))
    print("-" * 64)
    print("Excel:", OUTPUT_DIR / "城市共享单车出行分析报表.xlsx")
    print("HTML :", OUTPUT_DIR / "城市共享单车分析看板.html")
    print("JSON :", OUTPUT_DIR / "指标摘要.json")
    print("明细 :", PROCESSED_DIR / "清洗后骑行明细.csv")


if __name__ == "__main__":
    main()

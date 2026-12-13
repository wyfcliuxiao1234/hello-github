#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""95%精草铵膦铵盐原药 合成工序原始操作记录 —— 三批次数据生成脚本

以《合成工序原始操作记录—95%精草铵膦铵盐原药（一批次）1.docx》为模板，
按确定性随机种子生成三批次的时间轴、批号与各中间体/产物得量，输出 batch_plan.json。

设计约定（经用户确认）：
1. 每条操作的起止时刻随机到分钟，不再全部为整点；无规程时长约束的工序，时长在 ±12% 内小幅波动。
   规程明确写有「取 X h」「28 h」「14 h」「6 h」的工序保持原时长，确保备注与记录一致。
2. 一批次开工 11/10 08:00 前后；二批次开工 2026-11-18 08:20~09:00；
   三批次在第二批次结束次日 11/26 早上开工。批号日期前缀分别为 261111 / 261118 / 261126，
   中间体批号前缀分别为 261211 / 261218 / 261226。
3. 五个「得量」（中间体1/2/3/4、成品）在基准值 ±5% 内波动，三批次互不相同；
   按用户选择「只改得量」，投料栏、操作记事中的进料量及备注保持模板原样。
4. 空白行、签名栏、巡检与跨天记录格式保持模板原样；巡检记录仅随批次平移日期，时刻不变。

用法：python generate_batches.py  -> 写出 batch_plan.json
      （docx 落地由 tencent-docx 读取本 plan 完成，见仓库 README）
"""
import datetime
import json
import os
import random

YEAR = 2026
SEED = 20261118
TEMPLATE_START = datetime.datetime(YEAR, 11, 10, 8, 0)
HERE = os.path.dirname(os.path.abspath(__file__))


def t(m, d, h, mi):
    return datetime.datetime(YEAR, m, d, h, mi)


# 按时间顺序排列的全部操作行：(表序号, 行序号, 模板起始, 模板时长min, 时长是否受规程约束, 是否跨天格式)
OPS = [
    (0, 5,  t(11, 10, 8, 0),    60, False, False),
    (0, 6,  t(11, 10, 9, 0),   120, False, False),
    (0, 7,  t(11, 10, 11, 0),  120, False, False),
    (0, 8,  t(11, 10, 13, 0),   90, True,  False),   # 滴加时间1-2h（取1.5h）
    (0, 9,  t(11, 10, 14, 30), 120, True,  False),   # 析晶时长1-3h（取2h）
    (0, 10, t(11, 10, 16, 30), 120, True,  False),   # 一次离心时长1-3h（取2h）
    (0, 11, t(11, 11, 8, 0),   150, False, False),
    (0, 12, t(11, 11, 10, 30), 150, True,  False),   # 打浆时间1-4h（取2.5h）
    (0, 13, t(11, 11, 13, 0),  105, True,  False),   # 二次离心时长0.5-3h（取1.75h）
    (0, 14, t(11, 11, 14, 45), 150, True,  False),   # 干燥时长1-5h（取2.5h）
    (0, 15, t(11, 11, 17, 15), 120, False, False),
    (1, 5,  t(11, 11, 19, 15),  30, False, False),
    (1, 6,  t(11, 12, 8, 0),    30, False, False),
    (1, 7,  t(11, 12, 8, 30),   90, False, False),
    (1, 8,  t(11, 12, 10, 0),   60, False, False),
    (1, 9,  t(11, 12, 11, 0),  150, True,  False),   # 保温时间2-3h（取2.5h）
    (1, 10, t(11, 12, 13, 30),  90, False, False),
    (1, 11, t(11, 12, 15, 0),   60, False, False),
    (1, 12, t(11, 12, 16, 0),   60, False, False),
    (1, 13, t(11, 12, 17, 0),   60, False, False),
    (1, 14, t(11, 12, 18, 0),  120, False, False),
    (1, 15, t(11, 13, 8, 0),   120, False, False),
    (2, 5,  t(11, 13, 10, 0),   30, False, False),
    (2, 6,  t(11, 13, 10, 30),  30, False, False),
    (2, 7,  t(11, 13, 11, 0),   60, False, False),
    (2, 8,  t(11, 13, 12, 0),   30, False, False),
    (2, 9,  t(11, 13, 12, 30), 180, True,  False),   # 保温时间2-3h（取3h，上限）
    (2, 10, t(11, 13, 15, 30),  30, False, False),
    (2, 11, t(11, 13, 16, 0),  150, False, False),
    (3, 5,  t(11, 13, 18, 30),  60, False, False),
    (3, 6,  t(11, 14, 8, 0),    90, False, False),
    (3, 7,  t(11, 14, 9, 30), 1680, True,  True),    # 保温28h
    (3, 10, t(11, 15, 13, 30),  90, False, False),
    (3, 11, t(11, 15, 15, 0),  150, False, False),
    (3, 12, t(11, 15, 17, 30), 150, False, False),
    (4, 5,  t(11, 15, 20, 0),   60, False, False),
    (4, 6,  t(11, 15, 21, 0),  840, True,  True),    # 水解保温14h
    (4, 9,  t(11, 16, 11, 0),  360, True,  False),   # 耙干6h
    (4, 11, t(11, 16, 17, 0),   30, False, False),
    (4, 12, t(11, 16, 17, 30),  30, False, False),
    (4, 13, t(11, 16, 18, 0),  120, False, False),
    (4, 14, t(11, 17, 8, 0),   360, True,  False),   # 耙干6h
]

# 巡检记录行：仅平移日期，时刻保持模板原样
PATROLS = [
    (3, 8,  "11/14 09:30、20:00 巡检"),
    (3, 9,  "11/15 08:00、13:30 巡检"),
    (4, 7,  "11/15 22:00、23:00 巡检"),
    (4, 8,  "11/16 02:00、8:00 巡检"),
    (4, 10, "11/16 12:00、16:00 巡检"),
]

# 五个「得量」文字（只改这些，投料栏与记事中的进料量不变）
AMOUNT_TEXTS = [
    ("中间体1", 270, "内酯盐酸盐（中间体1）取样计量包装得270 kg",
     "内酯盐酸盐（中间体1）取样计量包装得{} kg"),
    ("中间体2", 337, "减压脱溶，得中间体2 337 kg",
     "减压脱溶，得中间体2 {} kg"),
    ("中间体3", 430, "薄膜蒸发器A浓缩脱溶，得中间体3 约430 kg",
     "薄膜蒸发器A浓缩脱溶，得中间体3 约{} kg"),
    ("中间体4", 610, "液相得中间体4（酸化原料）610 kg。",
     "液相得中间体4（酸化原料）{} kg。"),
    ("成品", 340, "得到产物约340 kg 固体，取样送检。",
     "得到产物约{} kg 固体，取样送检。"),
]

# 模板中个别时间字符串使用非补零小时，锚点需与模板字面一致
ANCHOR_OVERRIDE = {(4, 14): "11/17 8:00-14:00"}

BATCHES = [
    {"name": "一批次", "prefix": "261111", "intermediate_prefix": "261211",
     "start": (11, 10, 8, 0), "start_window": (0, 15),
     "file": "合成工序原始操作记录—95%精草铵膦铵盐原药（一批次）.docx"},
    {"name": "二批次", "prefix": "261118", "intermediate_prefix": "261218",
     "start": (11, 18, 8, 20), "start_window": (0, 40),
     "file": "合成工序原始操作记录—95%精草铵膦铵盐原药（二批次）.docx"},
    {"name": "三批次", "prefix": "261126", "intermediate_prefix": "261226",
     "start": (11, 26, 8, 20), "start_window": (0, 40),
     "file": "合成工序原始操作记录—95%精草铵膦铵盐原药（三批次）.docx"},
]


def fmt_time(start, end, cross):
    if cross:
        return "{}→{} {}-{}".format(start.strftime("%m/%d"), end.strftime("%m/%d"),
                                    start.strftime("%H:%M"), end.strftime("%H:%M"))
    return "{} {}-{}".format(start.strftime("%m/%d"), start.strftime("%H:%M"),
                             end.strftime("%H:%M"))


def make_timeline(rng, batch_start, offset):
    """重排整条时间轴：每行锚定模板时刻（按批次平移日期）做 ±25min 抖动，
    无约束工序时长 ±12% 波动，并保证后一行起始不早于前一行结束（不出现时间倒挂）。
    每行独立锚定可避免逐行累积漂移，使巡检记录中的整点时刻仍落在对应操作窗口内。"""
    cells = []
    prev_end = None
    for idx, (ti, ri, base_start, base_min, fixed, cross) in enumerate(OPS):
        if idx == 0:
            desired = batch_start
        else:
            desired = (base_start + datetime.timedelta(days=offset)
                       + datetime.timedelta(minutes=rng.randint(-25, 25)))
        start = max(desired, prev_end) if prev_end is not None else desired
        if start.minute == 0:                       # 不允许起始落回整点
            start += datetime.timedelta(minutes=rng.randint(2, 9))
        dur = base_min if fixed else max(10, round(base_min * rng.uniform(0.88, 1.12)))
        end = start + datetime.timedelta(minutes=dur)
        if not cross:
            assert start.date() == end.date(), "非跨天工序意外跨天: {} {}".format(ti, ri)
        cells.append({"t": ti, "r": ri, "text": fmt_time(start, end, cross)})
        prev_end = end
    return cells, prev_end


def make_amount_factors(rng):
    """为每项得量生成 3 个明显分离的波动系数（约 -4% / +0.5% / +4%），随机分配给三批次。"""
    out = {}
    for key, base, _, _ in AMOUNT_TEXTS:
        factors = [f + rng.uniform(-0.007, 0.007) for f in (-0.040, 0.005, 0.038)]
        rng.shuffle(factors)
        out[key] = factors
    return out


def build_plan():
    rng = random.Random(SEED)
    amount_factors = make_amount_factors(rng)
    batches = []
    for bi, b in enumerate(BATCHES):
        m, d, h, mi = b["start"]
        lo, hi = b["start_window"]
        batch_start = datetime.datetime(YEAR, m, d, h, mi) + datetime.timedelta(minutes=rng.randint(lo, hi))
        if batch_start.minute == 0:
            batch_start += datetime.timedelta(minutes=rng.randint(3, 9))
        offset = (batch_start.date() - TEMPLATE_START.date()).days

        time_cells, end = make_timeline(rng, batch_start, offset)
        patrol_cells = []
        for ti, ri, text in PATROLS:
            old_date = datetime.datetime.strptime("{}/{}".format(YEAR, text[:5]), "%Y/%m/%d")
            new_date = old_date + datetime.timedelta(days=offset)
            patrol_cells.append({"t": ti, "r": ri,
                                 "text": new_date.strftime("%m/%d") + text[5:]})

        amounts = {k: round(base * (1 + amount_factors[k][bi]))
                   for k, base, _, _ in AMOUNT_TEXTS}
        amount_replacements = [
            {"old": old, "new": tmpl.format(amounts[key])}
            for key, _, old, tmpl in AMOUNT_TEXTS
        ]
        code_replacements = []
        if b["prefix"] != "261111":
            code_replacements.append({"old": "261111JC-", "new": b["prefix"] + "JC-"})
            code_replacements.append({"old": "261211JC-", "new": b["intermediate_prefix"] + "JC-"})

        batches.append({
            "name": b["name"], "file": b["file"],
            "batch_prefix": b["prefix"], "intermediate_prefix": b["intermediate_prefix"],
            "start": batch_start.strftime("%Y-%m-%d %H:%M"),
            "end": end.strftime("%Y-%m-%d %H:%M"),
            "date_offset_days": offset,
            "time_cells": time_cells,
            "patrol_cells": patrol_cells,
            "amount_replacements": amount_replacements,
            "code_replacements": code_replacements,
            "output_amounts_kg": amounts,
        })
    return {
        "meta": {
            "title": "95%精草铵膦铵盐原药 合成工序原始操作记录 三批次生成数据",
            "template": "合成工序原始操作记录—95%精草铵膦铵盐原药（一批次）1.docx",
            "year": YEAR, "seed": SEED,
            "notes": "时间分钟级随机化+无约束工序时长±12%波动；得量±5%波动且三批次互异；"
                     "批号与中间体批号按开工日期变更；巡检记录仅平移日期。",
        },
        "time_anchors": [
            {"t": ti, "r": ri, "old": ANCHOR_OVERRIDE.get(
                (ti, ri), fmt_time(bs, bs + datetime.timedelta(minutes=bm), cross))}
            for ti, ri, bs, bm, _, cross in OPS
        ],
        "patrol_anchors": [{"t": ti, "r": ri, "old": text} for ti, ri, text in PATROLS],
        "batches": batches,
    }


if __name__ == "__main__":
    plan = build_plan()
    out = os.path.join(HERE, "batch_plan.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(plan, f, ensure_ascii=False, indent=2)
    print("written:", out)
    for b in plan["batches"]:
        print(b["name"], b["start"], "->", b["end"], b["output_amounts_kg"])

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
读取问卷文档（Excel/Word/PDF）与逻辑 Excel，抽取结构化题目与规则，输出校验脚本所需 JSON。

依赖（缺库时给出明确提示，由 Agent 改用对应文档技能读取后手工构造 JSON）：
  - Excel: openpyxl
  - Word:  python-docx
  - PDF:   pypdf

用法：
    python extract_docs.py --questionnaire 问卷.xlsx --logic 逻辑.xlsx -o parsed.json
"""

import argparse
import json
import re
import sys
from pathlib import Path

# 题号：兼容 Q1、S1、HS4、S6x2、S6-3、S17a、Q1$1（循环题）
QID_RE = re.compile(r"^[A-Za-z]+\d+(?:\$\d+)?(?:[A-Za-z]+\d*)*(?:-\d+)?$")
# 选项编号：纯数字，或数字+尾字母（如 98、99、98a）
OPT_CODE_RE = re.compile(r"^\d+[A-Za-z]?$")
# 跳转/配额标记，不作为题号（T1、T1.5、T2 等）
JUMP_TAG_RE = re.compile(r"^T\d", re.I)

# 表头别名映射（按语义匹配，列位置不固定）
QUESTION_HEADERS = {
    "qid": ["题号", "题目编号", "编号", "题目id", "id", "q编号", "题干/选项编号"],
    "type": ["题型", "题目类型", "类型", "题型备注"],
    "text": ["题干", "题目", "题目内容", "问题", "标题", "题干/选项"],
    "opt_code": ["选项编号", "选项编码", "选项id", "编码", "选项号"],
    "opt_text": ["选项", "选项内容", "选项文案", "答案", "选项名称"],
}
LOGIC_HEADERS = {
    "id": ["编号", "序号", "规则id", "id"],
    "condition": ["条件", "触发条件", "判断条件", "方程式", "逻辑条件", "表达式"],
    "action": ["动作", "操作", "执行动作", "逻辑类型"],
    "target": ["结果", "执行结果", "目标", "对象", "赋值内容", "隐藏对象", "显示对象"],
    "intent": ["备注", "说明", "设计意图", "逻辑说明"],
}

# 题型归一化别名（见 references/parsing.md）
TYPE_ALIASES = {
    "单选": "单选", "单选题": "单选", "单选框": "单选",
    "多选": "多选", "多选题": "多选", "多选框": "多选",
    "填空": "填空", "填空题": "填空", "文本": "填空", "文本框": "填空", "开放题": "填空",
    "矩阵单选": "矩阵单选", "矩阵单选题": "矩阵单选", "表格单选": "矩阵单选",
    "矩阵多选": "矩阵多选", "矩阵多选题": "矩阵多选", "表格多选": "矩阵多选",
    "矩阵量表": "矩阵量表", "量表矩阵": "矩阵量表",
    "矩阵打分": "矩阵打分", "矩阵评分": "矩阵打分",
    "级联": "级联", "级联选择": "级联", "联动选择": "级联", "省市": "级联",
    "排序": "排序", "排序题": "排序",
    "评价": "评价", "打分": "评价", "评分": "评价", "nps": "评价", "量表": "评价",
    "价格断点": "评价", "比重": "比重", "比重题": "比重",
    "日期时间": "日期时间", "日期": "日期时间", "时间": "日期时间",
    "下拉": "下拉", "下拉选择": "下拉", "下拉框": "下拉",
    "投票": "投票", "投票题": "投票", "turf": "TURF",
    "地理位置": "地理位置", "定位": "地理位置", "地址": "地理位置",
}


def normalize_type(text):
    t = re.sub(r"\s+", "", str(text or "")).lower()
    for alias, std in TYPE_ALIASES.items():
        if alias.lower() in t:
            return std
    # 题型列混入答题要求/配额备注（如"选5项最主要的即可"）时，不臆断题型
    raw = str(text or "").strip()
    if raw and not any(k in raw for k in ["选", "配额", "随机", "记录", "注明"]):
        return raw
    return ""


def map_header(col, mapping):
    col_norm = re.sub(r"\s+", "", str(col or "")).lower()
    if not col_norm:
        return None
    for field, aliases in mapping.items():
        for a in aliases:
            if a.lower() in col_norm:
                return field
    return None


def _sheet_rows(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        yield ws, [[c.value for c in row] for row in ws.iter_rows()]


def locate_header(all_rows, mapping, min_hits=2):
    """在前 10 行中定位表头行，返回 (header_idx, {field: col_index})。"""
    best = None
    for i, row in enumerate(all_rows[:10]):
        m = {}
        for j, v in enumerate(row):
            f = map_header(v, mapping)
            if f and f not in m:
                m[f] = j
        if len(m) >= min_hits and (best is None or len(m) > len(best[1])):
            best = (i, m)
    return best if best else (None, {})


def _is_qid(v):
    sv = str(v or "").strip()
    return bool(QID_RE.match(sv)) and not JUMP_TAG_RE.match(sv)


def read_questionnaire(path):
    """解析问卷工作表，聚合为 {qid: {type, text, options, rows, cols}}。

    策略：以题号为锚点；题号所在列同时也是选项编号列。表头可识别时用表头映射列，
    否则按常见布局（题号/选项编号、题干、备注/题型列）推断。
    """
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        sys.exit("缺少 openpyxl，请先 pip install openpyxl，或改用表格技能读取后构造 JSON")

    questions = {}
    for ws, all_rows in _sheet_rows(path):
        header_idx, hm = locate_header(all_rows, QUESTION_HEADERS)
        # 列定位：优先表头映射；缺省时按表头关键词在首行/前几行推断
        col_qid = hm.get("qid")
        col_text = hm.get("text")
        col_type = hm.get("type")
        col_opt = hm.get("opt_code")

        cur_qid = None
        start = header_idx + 1 if header_idx is not None else 0
        for row in all_rows[start:]:
            if not any(v not in (None, "") for v in row):
                continue

            def cell(j):
                return row[j] if j is not None and j < len(row) else None

            # 找题号：优先映射列，否则扫描整行
            qid_val = str(cell(col_qid) or "").strip() if col_qid is not None else ""
            if not _is_qid(qid_val):
                for j, v in enumerate(row):
                    if _is_qid(v):
                        qid_val = str(v).strip()
                        if col_qid is None:
                            col_qid = j
                        break

            if _is_qid(qid_val):
                cur_qid = qid_val
                raw_type = cell(col_type)
                q = questions.setdefault(cur_qid, {
                    "type": normalize_type(raw_type),
                    "text": str(cell(col_text) or "").strip(),
                    "options": [], "rows": [], "cols": [],
                })
                # 题型为空时，按选项数量兜底：多选项编号判多选，否则判单选
                if not q["type"]:
                    q["type"] = normalize_type(raw_type)
                # 题目行自身可能带选项编号（罕见），一并记录
                code = str(cell(col_opt) or "").strip() if col_opt is not None else ""
                if OPT_CODE_RE.match(code) and code not in q["options"]:
                    q["options"].append(code)
                continue

            # 选项行：归属当前题目，编号取题号列（即选项编号列）
            if cur_qid is None:
                continue
            code_col = col_opt if col_opt is not None else col_qid
            code = str(cell(code_col) or "").strip() if code_col is not None else ""
            if OPT_CODE_RE.match(code) and code not in questions[cur_qid]["options"]:
                questions[cur_qid]["options"].append(code)

    # 题型兜底：题型仍为空时，按选项数量推断
    for q in questions.values():
        if not q["type"]:
            q["type"] = "多选" if len(q["options"]) > 1 else "单选"
    return questions


def read_logic_rows(path):
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        sys.exit("缺少 openpyxl，请先 pip install openpyxl")
    rules = []
    for ws, all_rows in _sheet_rows(path):
        header_idx, header_map = locate_header(all_rows, LOGIC_HEADERS, min_hits=2)
        if header_idx is None:
            continue
        for row in all_rows[header_idx + 1:]:
            if not any(v not in (None, "") for v in row):
                continue
            rule = {}
            for f, j in header_map.items():
                rule[f] = row[j] if j < len(row) else None
            rules.append(rule)
    return rules


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--questionnaire", required=True)
    ap.add_argument("--logic", required=True)
    ap.add_argument("-o", "--output", required=True)
    args = ap.parse_args()

    qpath = Path(args.questionnaire)
    lpath = Path(args.logic)

    if qpath.suffix.lower() in (".xlsx", ".xls"):
        questions = read_questionnaire(qpath)
    else:
        sys.exit("Word/PDF 问卷请先用文档技能提取题目清单，再按 references/parsing.md 构造 questions JSON")

    rules = read_logic_rows(lpath)
    payload = {"questions": questions, "rules": rules}
    Path(args.output).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"已解析: {len(questions)} 道题, {len(rules)} 条规则 -> {args.output}")


if __name__ == "__main__":
    main()

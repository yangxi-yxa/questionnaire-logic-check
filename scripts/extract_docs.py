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

QID_RE = re.compile(r"Q\d+(?:\$\d+)?")

# 表头别名映射
QUESTION_HEADERS = {
    "qid": ["题号", "题目编号", "编号", "id", "q编号"],
    "type": ["题型", "题目类型", "类型"],
    "text": ["题干", "题目", "题目内容", "问题", "标题"],
    "opt_code": ["选项编号", "选项编码", "选项id", "编码"],
    "opt_text": ["选项", "选项内容", "选项文案", "答案"],
}
LOGIC_HEADERS = {
    "id": ["编号", "序号", "规则id", "id"],
    "condition": ["条件", "触发条件", "判断条件", "方程式", "逻辑条件", "表达式"],
    "action": ["动作", "操作", "执行动作", "逻辑类型"],
    "target": ["结果", "执行结果", "目标", "对象", "赋值内容", "隐藏对象", "显示对象"],
    "intent": ["备注", "说明", "设计意图", "逻辑说明"],
}


def map_header(col, mapping):
    col_norm = re.sub(r"\s+", "", str(col)).lower()
    for field, aliases in mapping.items():
        for a in aliases:
            if a.lower() in col_norm:
                return field
    return None


def read_excel_rows(path):
    try:
        import openpyxl
    except ImportError:
        sys.exit("缺少 openpyxl，请先 pip install openpyxl，或改用表格技能读取后构造 JSON")
    wb = openpyxl.load_workbook(path, data_only=True)
    rows = []
    for ws in wb.worksheets:
        all_rows = [[c.value for c in row] for row in ws.iter_rows()]
        # 找表头行
        header_idx, header_map = None, {}
        for i, row in enumerate(all_rows[:10]):
            m = {}
            for j, v in enumerate(row):
                f = map_header(v, QUESTION_HEADERS) if QUESTION_HEADERS else None
                if f:
                    m[f] = j
            if len(m) >= 2:
                header_idx, header_map = i, m
                break
        if header_idx is None:
            continue
        for row in all_rows[header_idx + 1:]:
            if not any(v not in (None, "") for v in row):
                continue
            item = {}
            for f, j in header_map.items():
                item[f] = row[j] if j < len(row) else None
            rows.append(item)
    return rows


def read_logic_rows(path):
    try:
        import openpyxl
    except ImportError:
        sys.exit("缺少 openpyxl，请先 pip install openpyxl")
    wb = openpyxl.load_workbook(path, data_only=True)
    rules = []
    for ws in wb.worksheets:
        all_rows = [[c.value for c in row] for row in ws.iter_rows()]
        header_idx, header_map = None, {}
        for i, row in enumerate(all_rows[:10]):
            m = {}
            for j, v in enumerate(row):
                f = map_header(v, LOGIC_HEADERS)
                if f:
                    m[f] = j
            if len(m) >= 2:
                header_idx, header_map = i, m
                break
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


def normalize_questions(rows):
    """把问卷行聚合为 {qid: {type, options, rows, cols}}。"""
    questions = {}
    for row in rows:
        qid = str(row.get("qid") or "").strip()
        if not QID_RE.fullmatch(qid):
            m = QID_RE.search(qid)
            if m:
                qid = m.group(0)
            else:
                continue
        q = questions.setdefault(qid, {"type": str(row.get("type") or "").strip(),
                                       "text": str(row.get("text") or "").strip(),
                                       "options": [], "rows": [], "cols": []})
        code = row.get("opt_code")
        if code not in (None, ""):
            q["options"].append(str(code).strip())
    return questions


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--questionnaire", required=True)
    ap.add_argument("--logic", required=True)
    ap.add_argument("-o", "--output", required=True)
    args = ap.parse_args()

    qpath = Path(args.questionnaire)
    lpath = Path(args.logic)

    if qpath.suffix.lower() in (".xlsx", ".xls"):
        q_rows = read_excel_rows(qpath)
        questions = normalize_questions(q_rows)
    else:
        sys.exit("Word/PDF 问卷请先用文档技能提取题目清单，再按 references/parsing.md 构造 questions JSON")

    rules = read_logic_rows(lpath)
    payload = {"questions": questions, "rules": rules}
    Path(args.output).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"已解析: {len(questions)} 道题, {len(rules)} 条规则 -> {args.output}")


if __name__ == "__main__":
    main()

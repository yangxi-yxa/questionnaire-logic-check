#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
问卷方程式逻辑校验脚本。

输入：JSON 文件，结构见 references/parsing.md：
{
  "questions": {
    "Q1": {"type": "单选", "options": ["1","2","3"]},
    "Q2": {"type": "矩阵单选", "rows": ["1","2"], "cols": ["1","2","3"]}
  },
  "rules": [
    {"id": "R1", "condition": "Q1_1 == true", "action": "显示", "target": "Q2", "intent": "..."},
    {"id": "R2", "condition": "...", "action": "隐藏", "target": "..."}
  ]
}

输出：JSON 问题清单，按规则分组；同时打印汇总。
问题级别：error（确定错误）、warn（存疑/不规范）、info（提示）。

用法：
    python validate_logic.py input.json [-o report.json]
"""

import json
import re
import sys
from pathlib import Path

# ---------- 题型分组（对应 equation-rules.md） ----------

OPTION_STATE_TYPES = {
    "单选", "多选", "投票", "下拉", "排序", "TURF",
}
MATRIX_OPTION_STATE_TYPES = {"矩阵单选", "矩阵多选"}
MATRIX_SCALE_TYPES = {"矩阵量表", "矩阵打分"}
MATRIX_ROW_VALUE_TYPES = {"矩阵量表", "比重"}
VALUE_TEXT_TYPES = {"填空", "文本", "备注说明", "地理位置"}
VALUE_NUMERIC_TYPES = {
    "评价", "打分", "NPS", "量表", "价格断点", "排序", "比重", "日期时间", "时间", "日期",
}
CASCADE_TYPES = {"级联"}

COMPARATORS = ["==", "!=", ">=", "<=", ">", "<"]
FUNCTIONS = {
    "COUNT", "SUM", "MAX", "MIN", "ABS", "AVG", "URLC", "IP",
    "ROWS", "OPTS", "OPTNUM", "ROWVS", "EQ",
}
ACTIONS = {
    "赋值", "隐藏", "显示", "跳转", "弹框",
    "提前结束-不计入结果", "提前结束-计入结果",
    "指定题目顺序", "选项随机赋值", "题目顺序随机",
}

# 题号：Q1、S1、HS4、S6x2、S6-3、S14x1、S17a、Q1$1（循环题）
QID_RE = re.compile(r"[A-Za-z]+\d+(?:\$\d+)?(?:[A-Za-z]+\d*)*(?:-\d+)?")
# 完整引用：题号 + 下划线分段，如 Q1_1、S6x2_14、S17c_1
REF_RE = re.compile(r"([A-Za-z]+\d+(?:\$\d+)?(?:[A-Za-z]+\d*)*(?:-\d+)?)(?:_(\d+(?:_\d+)*))?")
# 旧点号写法
DOT_REF_RE = re.compile(r"[A-Za-z]+\d+\.\d+(?:\.\d+)*")
# 纯字母/数字题号部件（用于排除 true/false/函数名被误识别）
def _qid_token(tok):
    return bool(re.match(r"^[A-Za-z]+\d", tok))
# 函数名(
FUNC_RE = re.compile(r"([A-Z]+)\s*\{")
# 文本属性
ATTR_RE = re.compile(r"Q\d+(?:\$\d+)?\.(upperCase|lowerCase|clearBlank|blankLower)")


def split_refs(expr):
    """提取表达式中所有题号引用及其分段编号。"""
    refs = []
    for m in REF_RE.finditer(expr):
        qid = m.group(1)
        if not _qid_token(qid):
            continue
        segments = m.group(2).split("_") if m.group(2) else []
        refs.append({"qid": qid, "segments": segments, "raw": m.group(0)})
    return refs


def check_brackets(expr, issues, rule_id):
    """括号成对与函数括号检查。"""
    pairs = {")": "(", "]": "[", "}": "{"}
    opens = set(pairs.values())
    stack = []
    for ch in expr:
        if ch in opens:
            stack.append(ch)
        elif ch in pairs:
            if not stack or stack[-1] != pairs[ch]:
                issues.append({"level": "error", "rule": rule_id, "type": "括号不匹配",
                               "expr": expr, "detail": f"字符 '{ch}' 缺少对应左括号"})
                return
            stack.pop()
    if stack:
        issues.append({"level": "error", "rule": rule_id, "type": "括号未闭合",
                       "expr": expr, "detail": f"未闭合的括号: {''.join(stack)}"})


def check_functions(expr, issues, rule_id):
    """函数名、函数括号、函数外逻辑运算符检查。"""
    for m in FUNC_RE.finditer(expr):
        fname = m.group(1)
        if fname not in FUNCTIONS:
            issues.append({"level": "warn", "rule": rule_id, "type": "未知函数",
                           "expr": expr, "detail": f"函数 {fname}{{}} 不在内置函数列表中，请核对"})
    # 函数外部 && / ||：粗略检测——去掉 { ... } 函数体后剩余部分是否含逻辑运算符
    stripped = re.sub(r"\{[^{}]*\}", "", expr)
    if ("&&" in stripped or "||" in stripped):
        # 普通条件允许 &&/||；仅当存在函数时才报函数外逻辑连接错误
        if re.search(r"[A-Z]+\{", expr):
            issues.append({"level": "error", "rule": rule_id, "type": "函数外逻辑运算符",
                           "expr": expr,
                           "detail": "函数外部不支持 && / ||，请调整优先级写法"})


def check_dot_notation(expr, issues, rule_id):
    if DOT_REF_RE.search(expr):
        issues.append({"level": "error", "rule": rule_id, "type": "旧点号写法",
                       "expr": expr,
                       "detail": "题号/选项须用下划线 _ 连接，禁止使用点号 .（如 Q1.1 应改为 Q1_1）"})


def check_boolean(expr, issues, rule_id):
    for bad in re.findall(r"\b(TRUE|FALSE)\b", expr):
        issues.append({"level": "error", "rule": rule_id, "type": "布尔值不规范",
                       "expr": expr, "detail": f"布尔值须小写 true/false，发现 {bad}"})


def check_refs_exist(refs, questions, issues, rule_id, expr, side):
    """题号/选项编号是否在问卷题目表中存在。"""
    for ref in refs:
        qid = ref["qid"]
        q = questions.get(qid)
        if q is None:
            issues.append({"level": "error", "rule": rule_id, "type": "题号不存在",
                           "expr": expr, "detail": f"{side}引用的题号 {qid} 在问卷题目表中不存在"})
            continue
        segs = ref["segments"]
        qtype = q.get("type", "")
        if not segs:
            continue
        if qtype in OPTION_STATE_TYPES or qtype == "TURF":
            opt = segs[0]
            opts = q.get("options", [])
            if opts and opt not in opts:
                issues.append({"level": "error", "rule": rule_id, "type": "选项编号不存在",
                               "expr": expr, "detail": f"{qid} 选项 {opt} 不存在；可用选项: {opts}"})
        elif qtype in MATRIX_OPTION_STATE_TYPES:
            if len(segs) < 2:
                issues.append({"level": "error", "rule": rule_id, "type": "矩阵编号缺失",
                               "expr": expr,
                               "detail": f"{qid} 为矩阵题，须写成 行_列 两段编号，当前 {ref['raw']}"})
            else:
                row, col = segs[0], segs[1]
                rows, cols = q.get("rows", []), q.get("cols", [])
                if rows and row not in rows:
                    issues.append({"level": "error", "rule": rule_id, "type": "矩阵行不存在",
                                   "expr": expr, "detail": f"{qid} 矩阵行 {row} 不存在"})
                if cols and col not in cols:
                    issues.append({"level": "error", "rule": rule_id, "type": "矩阵列不存在",
                                   "expr": expr, "detail": f"{qid} 矩阵列 {col} 不存在"})
        elif qtype in MATRIX_SCALE_TYPES:
            if qtype == "矩阵打分" and len(segs) < 2:
                issues.append({"level": "error", "rule": rule_id, "type": "矩阵编号缺失",
                               "expr": expr, "detail": f"{qid} 矩阵打分须含行_列编号"})
        elif qtype in MATRIX_ROW_VALUE_TYPES:
            opt = segs[0]
            opts = q.get("options", [])
            if opts and opt not in opts:
                issues.append({"level": "error", "rule": rule_id, "type": "选项编号不存在",
                               "expr": expr, "detail": f"{qid} 选项 {opt} 不存在；可用选项: {opts}"})


def check_type_match(expr, questions, issues, rule_id):
    """题型与条件写法是否匹配。"""
    for ref in split_refs(expr):
        q = questions.get(ref["qid"])
        if not q:
            continue
        qtype = q.get("type", "")
        segs = ref["segments"]
        # 截取该引用所在的小片段判断运算符
        idx = expr.find(ref["raw"])
        snippet = expr[idx: idx + len(ref["raw"]) + 12]
        tail = expr[idx + len(ref["raw"]): idx + len(ref["raw"]) + 15]
        has_state = ("true" in tail or "false" in tail)
        if qtype in OPTION_STATE_TYPES:
            if segs and not has_state and not re.search(r"[=<>!]=?", snippet):
                issues.append({"level": "warn", "rule": rule_id, "type": "题型写法存疑",
                               "expr": expr,
                               "detail": f"{ref['raw']} 为{qtype}，通常用 == true/false 判断选项状态"})
        elif qtype in VALUE_TEXT_TYPES:
            if segs:
                issues.append({"level": "error", "rule": rule_id, "type": "题型写法不匹配",
                               "expr": expr,
                               "detail": f"{qtype}无选项编号，不应写 {ref['raw']}；应对题干 {ref['qid']} 做文本比较"})
        elif qtype in CASCADE_TYPES:
            if len(segs) != 3:
                issues.append({"level": "warn", "rule": rule_id, "type": "级联编号存疑",
                               "expr": expr,
                               "detail": f"级联题 {ref['raw']} 通常为 题号_级别_0/1 三段（0 编号、1 名称）"})


def check_condition(condition, questions, issues, rule_id):
    if not condition or not condition.strip():
        issues.append({"level": "warn", "rule": rule_id, "type": "条件为空",
                       "expr": condition or "", "detail": "条件表达式为空，请确认是否无需触发条件"})
        return
    check_dot_notation(condition, issues, rule_id)
    check_brackets(condition, issues, rule_id)
    check_boolean(condition, issues, rule_id)
    check_functions(condition, issues, rule_id)
    refs = split_refs(condition)
    check_refs_exist(refs, questions, issues, rule_id, condition, "条件")
    check_type_match(condition, questions, issues, rule_id)

    # 条件中赋值号 = 误用作判断（非 ==、!=、>=、<=）
    for m in re.finditer(r"(?<![=!<>])=(?![=])", condition):
        issues.append({"level": "error", "rule": rule_id, "type": "条件判断符号错误",
                       "expr": condition, "detail": "条件判断须用 ==，单个 = 为赋值"})

    # URLC / IP 须配合其他条件
    if re.search(r"\b(URLC|IP)\s*\{", condition):
        if not re.search(r"Q\d+", re.sub(r"(URLC|IP)\s*\{[^}]*\}", "", condition)):
            issues.append({"level": "warn", "rule": rule_id, "type": "函数使用不完整",
                           "expr": condition,
                           "detail": "URLC / IP 须配合其他题目条件联合使用"})


def check_target(action, target, questions, issues, rule_id, condition):
    if not target or not str(target).strip():
        if action in {"隐藏", "显示", "赋值", "跳转", "指定题目顺序", "题目顺序随机"}:
            issues.append({"level": "error", "rule": rule_id, "type": "结果为空",
                           "expr": target or "", "detail": f"动作「{action}」必须填写生效对象"})
        return
    target = str(target)
    check_dot_notation(target, issues, rule_id)
    refs = split_refs(target)
    check_refs_exist(refs, questions, issues, rule_id, target, "结果")

    if action == "赋值":
        # 赋值结果中 true/false 选项赋值，数值/文本赋值
        for part in [p.strip() for p in target.split(",") if p.strip()]:
            if "=" not in part:
                issues.append({"level": "warn", "rule": rule_id, "type": "赋值格式存疑",
                               "expr": target, "detail": f"赋值项「{part}」缺少 = 号"})
    elif action in {"指定题目顺序", "题目顺序随机"}:
        qids = [r["qid"] for r in refs]
        if len(qids) < 2:
            issues.append({"level": "warn", "rule": rule_id, "type": "顺序对象存疑",
                           "expr": target, "detail": f"「{action}」通常列出多个题号，逗号分隔"})


def check_conflicts(rules, questions, issues):
    """同一对象被同时要求隐藏与显示；相互跳转/循环。"""
    hide_map, show_map = {}, {}
    jump_map = {}
    for rule in rules:
        rid = rule.get("id", "")
        action = rule.get("action", "")
        target = str(rule.get("target", "") or "")
        refs = [r["qid"] for r in split_refs(target)]
        if action == "隐藏":
            for q in refs:
                hide_map.setdefault(q, []).append(rid)
        elif action == "显示":
            for q in refs:
                show_map.setdefault(q, []).append(rid)
        elif action == "跳转":
            for q in refs:
                jump_map.setdefault(rid, []).append(q)

    for q, hides in hide_map.items():
        if q in show_map:
            issues.append({"level": "error", "rule": f"{hides[0]}/{show_map[q][0]}",
                           "type": "显示隐藏冲突", "expr": q,
                           "detail": f"题目 {q} 同时被规则 {hides} 隐藏、规则 {show_map[q]} 显示，存在冲突"})

    # 简单循环：A 跳 B 且 B 跳 A
    for rid, targets in jump_map.items():
        for t in targets:
            for other, others in jump_map.items():
                if other != rid and t in others and any(o in jump_map.get(rid, []) for o in others):
                    issues.append({"level": "warn", "rule": f"{rid}/{other}",
                                   "type": "跳转循环存疑", "expr": f"{rid}->{t}",
                                   "detail": "两条跳转规则可能相互循环，请核对跳转链路"})


def validate(data):
    questions = data.get("questions", {})
    rules = data.get("rules", [])
    issues = []

    for rule in rules:
        rid = rule.get("id") or rule.get("序号") or f"rule-{len(issues)+1}"
        condition = str(rule.get("condition", "") or "")
        action = str(rule.get("action", "") or "").strip()
        target = str(rule.get("target", "") or "")

        if action and action not in ACTIONS:
            issues.append({"level": "warn", "rule": rid, "type": "动作未识别",
                           "expr": action, "detail": f"动作「{action}」不在标准动作列表中，请核对"})

        check_condition(condition, questions, issues, rid)
        check_target(action, target, questions, issues, rid, condition)

    check_conflicts(rules, questions, issues)

    summary = {
        "total_rules": len(rules),
        "total_questions": len(questions),
        "error": sum(i["level"] == "error" for i in issues),
        "warn": sum(i["level"] == "warn" for i in issues),
        "info": sum(i["level"] == "info" for i in issues),
    }
    return {"summary": summary, "issues": issues}


def main():
    if len(sys.argv) < 2:
        print("用法: python validate_logic.py input.json [-o report.json]")
        sys.exit(1)
    in_path = Path(sys.argv[1])
    data = json.loads(in_path.read_text(encoding="utf-8"))
    report = validate(data)

    out = None
    if "-o" in sys.argv:
        out = Path(sys.argv[sys.argv.index("-o") + 1])
        out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report["summary"], ensure_ascii=False))
    for i in report["issues"]:
        print(f"[{i['level'].upper()}] {i['rule']} | {i['type']} | {i['detail']}")
    if out:
        print(f"\n报告已写入: {out}")


if __name__ == "__main__":
    main()

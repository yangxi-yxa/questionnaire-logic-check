# questionnaire-logic-check

校验问卷系统（CEM Pro）中编写的**方程式逻辑**是否正确。给定问卷题目文档与逻辑规则表，逐条检查语法规范、题号/选项存在性、题型写法匹配、意图一致性以及显示隐藏冲突与跳转循环。

## 触发场景

- 用户提供问卷题目文档（Excel / Word / PDF）和逻辑规则 Excel，要求检查逻辑写法是否正确。
- 需要核对表达式引用的题号、选项编号是否真实存在。
- 需要排查条件写反、显示隐藏冲突、跳转死循环等问题。

## 目录结构

```
questionnaire-logic-check/
├── SKILL.md                        # 技能主文件：触发条件、校验工作流、输出表格规范
├── README.md                        # 本文件
├── references/
│   ├── equation-rules.md            # 方程式规则依据：题型对照表、函数表、动作结果写法、错误清单
│   └── parsing.md                   # 文档字段识别、题型归一化、输入 JSON 结构
└── scripts/
    ├── extract_docs.py              # 解析 Excel 问卷 + 逻辑表，输出结构化 JSON
    └── validate_logic.py            # 规则自动校验，输出问题清单与汇总
```

## 校验能力

1. **语法规范**：下划线/点号写法、布尔值大小写、函数 `{}` 括号、函数外禁用 `&&`/`||`、运算符、括号配对、数组与模糊匹配格式。
2. **题号/选项存在性**：对照题目表检查条件与结果引用的题号、选项编号、矩阵行/列是否存在。
3. **题型匹配**：按题型核对写法（选择题判状态、文本题对题干比较、矩阵题带行_列编号、级联 0/1 含义等）。
4. **意图一致性与冲突**：条件是否写反、动作结果是否匹配设计意图、同一对象被同时隐藏/显示、跳转链路循环存疑、必答题被误隐藏。

## 安装（接入到其他 Agent 环境）

1. 克隆仓库：

   ```bash
   git clone <仓库地址>
   ```

2. 将 `questionnaire-logic-check` 文件夹放入目标环境的技能目录：
   - 用户级：`<workspace>/.user_skills/questionnaire-logic-check`
   - 内置级：`<workspace>/.skills/questionnaire-logic-check`

3. 安装脚本依赖（读取 Excel 用）：

   ```bash
   pip install openpyxl
   ```

   Word / PDF 问卷由对应文档技能提取题目清单后，再按 `references/parsing.md` 构造输入。

## 使用

准备好问卷文档与逻辑 Excel 后，交给 Agent 即可；也可手动跑脚本：

```bash
# 1. 抽取结构化题目与规则
python scripts/extract_docs.py --questionnaire 问卷.xlsx --logic 逻辑.xlsx -o parsed.json

# 2. 校验并输出报告
python scripts/validate_logic.py parsed.json -o report.json
```

输入 JSON 结构见 `references/parsing.md`。

## 输出

校验结果为一张表格：规则编号 | 条件表达式 | 动作 | 结果/对象 | 问题级别（错误/存疑/提示）| 问题类型 | 定位说明 | 修改建议；表前附规则总数、错误数、存疑数、通过数汇总。

## 规则来源

方程式规则依据公司问卷系统逻辑文档（CEM Pro），内置方法接口文档：https://cempro.cn/docs/index.html

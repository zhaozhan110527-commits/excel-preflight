# 🩺 Excel Preflight · Excel 导入前体检

**把 Excel 导入业务系统之前，先在本地体检一遍，把错误定位到具体行列。**

教务系统导入成绩、ERP 导入订单、CRM 导入客户、电商后台导入商品——
最烦的不是导入失败，而是系统只报一句「导入失败，请检查数据」，
几千行数据不知道哪一行、哪一列错了，只能一行一行猜。

Excel Preflight 在上传前按规则检查你的文件，直接告诉你：
**第几行、哪一列、什么值、错在哪**。改好再上传，一次成功。

![工作流程](assets/workflow.svg)

## ✨ 它能查什么

| 检查项 | 说明 | 例子 |
|---|---|---|
| 必填 | 不能空的列有没有空值 | 学号为空 |
| 唯一性 | 编号/学号有没有重复，并指出首次出现行 | 学号 2026001 重复 |
| 类型 | 数字、日期、手机号、邮箱、身份证（含校验码） | 手机号少一位 |
| 数值范围 | 最小值/最大值 | 成绩 105 超过 100 |
| 枚举值 | 只允许固定选项 | 性别填了「未知」 |
| 表头问题 | 表头为空、表头重复 | 两列都叫「姓名」 |
| 隐形坑 | 值前后空格、科学计数法、16 位以上纯数字丢精度 | 身份证号后几位变成 0 |

![体检结果示例](assets/example.svg)

## 🚀 三种用法

### 1. 网页版（不用安装）

**在线直接用：https://zhaozhan110527-commits.github.io/excel-preflight/**

也可以下载后打开 `web.html`，拖入 Excel/CSV 文件，按列设置规则，点「开始体检」。
错误单元格标红，可导出错误报告和带错误标记的数据。
**纯本地运行，文件不上传任何服务器**，敏感数据也能放心查。

### 2. 命令行

零依赖，只用 Python 标准库：

```bash
# 按列名自动猜测规则（成绩 0-100、性别男/女、学号必填唯一……）
python3 scripts/excel_preflight.py 数据.xlsx

# 用自己的规则模板，并导出报告
python3 scripts/excel_preflight.py 数据.xlsx --rules examples/rules.json --out 报告.csv

# 表头不在第一行（前面有标题行）/ 指定工作表
python3 scripts/excel_preflight.py 数据.xlsx --header-row 3 --sheet 成绩表
```

退出码 `0` = 全部通过，`1` = 有错误，可以接进脚本或 CI 做导入前门禁。

### 3. Agent Skill

把本仓库作为 Skill 安装给你的 AI Agent（见 `SKILL.md`），
然后直接说「帮我检查这个 Excel 能不能导入」，Agent 会本地运行检查并汇报。

## 📋 规则模板

规则是 JSON，按列名匹配，写一次可以反复用在同类文件上：

```json
[
  {"header": "学号", "required": true, "unique": true, "type": "text"},
  {"header": "成绩", "type": "number", "min": 0, "max": 100},
  {"header": "性别", "enum": ["男", "女"]},
  {"header": "手机号", "type": "phone"}
]
```

支持类型：`text` / `number` / `date` / `phone` / `email` / `idcard`。
行业模板（教务成绩/电商订单/CRM客户）见 [`templates/`](templates/)，网页版可一键套用。
完整示例见 [`examples/`](examples/)，其中 `demo.csv` 故意埋了 7 处错误，
可以直接拿来试。

## 🔒 隐私

所有检查都在本地完成：网页版不上传文件，命令行版零依赖、不联网。
你的数据不出你的电脑。

## ⚠️ 说明

- 自动猜测的规则只是起点，正式导入前请按目标系统的真实规则调整模板。
- 命令行版支持 `.xlsx` / `.csv`；老式 `.xls` 请另存为 `.xlsx` 或用网页版。

## 📄 License

MIT

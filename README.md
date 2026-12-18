# Origin 智能科研绘图助手

A Codex skill for preparing experimental data and generating editable OriginPro graphs on Windows.

将 Excel、CSV 或 TXT 数据整理成绘图表格，调用本地 Origin 批量生成可编辑的 OPJU 工程、600 dpi PNG 和 PDF。适合实验室批量绘图、复用模板和线性拟合。

## 安装

1. 在已安装并激活 Origin 的 Windows 电脑上准备 PowerShell 7 和 Python 3.10 或更新版本。
2. 下载并解压仓库，将包含 SKILL.md 的文件夹命名为 origin-scientific-plotting，放入用户主目录下的 .codex/skills/。
3. 在该文件夹运行以下命令安装依赖，然后新建 Codex 对话。

~~~powershell
python -m pip install -r requirements.txt
~~~

## 使用示例

将表格放入工作目录，向 Codex 发送以下指令。请按实际列名修改。

> $origin-scientific-plotting 用 Time (s) 作横轴，把 A、B、C 三组电压画在同一张图上，纵轴标为 Voltage (V)。每份表单独保存 Origin 工程，并导出 600 dpi PNG 和 PDF。

## 使用范围

- 内置脚本支持共用数值横轴的折线、散点、点线和柱图，以及单个因变量的普通最小二乘线性回归。回归由 NumPy 计算，改动数据后需重新运行。
- 使用可信的 Origin 模板副本。简单换数要求工作表结构、数据行列数及图形绑定匹配。
- 复杂分峰、非线性模型和多图层排版需要针对具体实验扩展。提交论文前请复核单位、统计假设和原始数据。
- 任务文件包含完整绘图数据和本地路径，分享前请检查隐私。

[执行指南](references/workflow.md) · [Skill 指令](SKILL.md)

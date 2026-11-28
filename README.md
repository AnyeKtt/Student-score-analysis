# 学生成绩数据可视化分析系统

> **Windows 免安装版下载**：[Releases › 1.0.0 界面版](https://github.com/AnyeKtt/Student-score-analysis/releases/tag/v1.0.0)（约 51 MB，双击即用）

基于 Python 的学生成绩数据可视化分析工具，可作为毕业设计 / 课程实训项目。程序支持导入 Excel、CSV 成绩单，也支持手动录入或直接使用内置示例数据，自动完成数据清洗、统计指标计算，并绘制七类统计图表，同时支持导出统计报表。

![启动界面](docs/screenshots/welcome.png)

## 功能特性

- **三种数据来源**：启动时弹出选择窗口，可选「导入成绩单」「手动输入数据」「示例数据体验」，进入主界面后还能随时更换。
- **字段自动识别**：自动匹配学号、姓名、班级、课程、平时成绩、期末成绩、总评成绩等列名，支持中英文同义词（如 ID / Student / Class / Subject）。
- **数据清洗**：去除重复记录、删除关键字段缺失行、把越界成绩截断到 0—100 分，并按 0—59 / 60—69 / 70—79 / 80—89 / 90—100 划分数段。
- **统计指标**：总体平均分、最高分、最低分、标准差、及格率、优秀率，以及分课程、分班级的分组统计与分数段人数。
- **七类图表**：成绩分数段分布直方图、成绩等级占比饼图、课程平均分柱状图、班级分数段堆叠图、平时期末成绩散点图、学生成绩雷达图、课程分数段热力图。
- **结果导出**：图片可保存为 PNG，统计数据可导出为多工作表 Excel 报表。

![主界面](docs/screenshots/main.png)

![雷达图](docs/screenshots/radar.png)

## 快速开始

### 方式一：直接下载 exe（推荐，无需 Python）

到 [Releases 页面](https://github.com/AnyeKtt/Student-score-analysis/releases) 下载 `GradeAnalyzer-Windows-x64.exe`（约 51 MB，Windows 10/11 64 位，免安装），双击即用，下载后可自行重命名为 `成绩分析系统.exe`。

### 方式二：源码运行

```bash
pip install -r requirements.txt
python grade_analyzer_gui.py
```

命令行演示版（自动生成模拟数据、输出全部图表）：

```bash
python score_analysis.py
```

## 成绩数据格式

表格首行为列名，每行一条记录，建议字段如下：

| 字段 | 说明 |
| --- | --- |
| 学号 | 学生唯一编号，如 20230001 |
| 姓名 | 学生姓名 |
| 班级 | 所属班级，如 计应3241班 |
| 课程 | 课程名称，如 计算机应用技术 |
| 平时成绩 | 0—100 |
| 期末成绩 | 0—100 |
| 总评成绩 | 可选，缺失时按「平时 30% + 期末 70%」自动补算 |

支持的列名同义词包括：`ID/学号/编号`、`Student/姓名/名字`、`Class/班级`、`Subject/Course/课程/科目`、`平时/平时成绩`、`期末/期末成绩`、`总评/总评成绩/成绩`。文件支持 `.xlsx`、`.xlsm`、`.xls`、`.csv`（CSV 自动尝试 UTF-8 与 GBK 编码）。

`data/` 目录下提供两份示例成绩单，可直接导入体验字段识别效果。

## 项目结构

```
成绩分析程序/
├─ grade_analyzer_gui.py     # 图形界面版主程序（默认入口）
├─ analyzer_core.py          # 字段识别、数据清洗、统计与绘图核心
├─ score_analysis.py         # 命令行演示版（模拟数据 + 全部图表）
├─ data/                     # 示例成绩单与统计结果 CSV
├─ charts/                   # 输出的统计图表与界面截图
├─ docs/screenshots/         # README 使用的界面截图
├─ requirements.txt
├─ 运行程序.bat              # 双击启动（优先调用 exe）
└─ 运行命令行版.bat          # 命令行演示版启动脚本
```

## 打包为 exe

```bash
pip install pyinstaller
pyinstaller --noconfirm --clean --onefile --windowed ^
  --name "成绩分析系统" grade_analyzer_gui.py
```

生成的文件位于 `dist/成绩分析系统.exe`。

## 技术栈

Python 3.13、Pandas、NumPy、Matplotlib、Seaborn、openpyxl、Tkinter

## 说明

项目中使用的成绩数据为模拟生成，姓名、学号均为虚构，仅用于演示分析流程。如需接入真实成绩，请自行对个人信息做匿名化处理。

## License

MIT License，详见 [LICENSE](LICENSE)。

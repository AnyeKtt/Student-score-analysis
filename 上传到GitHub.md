# 上传到 GitHub 操作指南

本目录已经整理成一个可以直接上传的仓库结构，包含源码、示例数据、分析图表、界面截图、说明文档与打包好的 exe。

```
成绩分析程序/
├─ grade_analyzer_gui.py     界面版主程序（默认入口）
├─ analyzer_core.py          数据分析与绘图核心
├─ score_analysis.py         命令行演示版
├─ 成绩分析系统.exe          打包好的可执行程序（53 MB）
├─ data/                     示例成绩单与统计结果
├─ charts/                   七张分析图 + 五张界面截图
├─ docs/screenshots/         README 用图
├─ README.md
├─ requirements.txt
├─ LICENSE
├─ .gitignore
├─ 运行程序.bat
└─ 运行命令行版.bat
```

> 注意：GitHub 网页上传单个文件上限是 25 MB，`成绩分析系统.exe` 有 53 MB，无法直接拖到仓库文件列表里，请按下面「方式一」用 Release 上传，或用「方式二」命令行推送。

## 方式一：网页操作（不需要安装 Git）

### 第 1 步：新建仓库

1. 打开 https://github.com 并登录
2. 右上角 `+` → `New repository`
3. Repository name 填 `student-score-visualization`（或你想要的名字）
4. 选择 `Public`（或 Private），勾选 `Add a README file` 不用勾，直接点 `Create repository`

### 第 2 步：上传代码与资料（不含 exe）

1. 进入刚创建的仓库，点 `Add file` → `Upload files`
2. 打开本目录，选中除 `成绩分析系统.exe`、`build`、`dist`、`__pycache__` 之外的所有文件和文件夹，直接拖到网页上传区
   - 拖入文件夹时浏览器会自动保留目录结构（Chrome、Edge 均支持）
   - 文件多时可以分几次提交：先传源码与 README，再传 `data`、`charts`、`docs`
3. 下方 Commit changes 填写说明，例如 `初始化：学生成绩数据可视化分析系统`，点 `Commit changes`

### 第 3 步：把 exe 发到 Release

1. 仓库首页右侧点 `Releases` → `Create a new release`
2. Tag 填 `v1.0.0`，Release title 填 `学生成绩数据可视化分析系统 v1.0.0`
3. 在附件区把 `成绩分析系统.exe` 拖进去（Release 单个文件上限 2 GB，53 MB 没问题）
4. 点 `Publish release`
5. 之后在仓库首页右侧会出现 Releases 入口，别人点进去就能下载 exe

### 第 4 步：确认 README 显示

仓库首页会自动渲染 `README.md`，其中的界面截图来自 `docs/screenshots/`，如果图片没显示，检查该目录是否已上传成功。

## 方式二：命令行推送（需要先安装 Git）

### 安装 Git

- 下载地址：https://git-scm.com/download/win
- 安装时一路默认即可，安装完成后重新打开一个 PowerShell 窗口

### 配置身份（只需一次）

```powershell
git config --global user.name "你的GitHub用户名"
git config --global user.email "你的邮箱"
```

### 初始化并推送

在本目录（`成绩分析程序`）打开 PowerShell，依次执行：

```powershell
git init
git add .
git commit -m "初始化：学生成绩数据可视化分析系统"
git branch -M main
git remote add origin https://github.com/你的用户名/student-score-visualization.git
git push -u origin main
```

首次 push 会弹窗要求登录 GitHub，登录授权后即可上传。53 MB 的 exe 文件小于 100 MB 的单文件限制，可以直接推送，只是首次上传会稍慢。

如果之后修改了代码，再次提交只需：

```powershell
git add .
git commit -m "说明这次改了什么"
git push
```

## 常见问题

- **网页上传提示文件过大**：说明单个文件超过 25 MB，改用 Release 上传，或改用命令行推送。
- **push 被拒绝（rejected）**：远程仓库里已有 README 等文件，先执行 `git pull --rebase origin main` 再 push。
- **图片在 README 中不显示**：确认 `docs/screenshots/` 目录连同文件一起上传，且大小写与 README 中的路径一致。
- **想换仓库名**：直接在 GitHub 仓库 Settings 里重命名，本地执行 `git remote set-url origin 新地址` 即可。

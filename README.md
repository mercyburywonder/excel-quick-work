# DataForge · Excel 数据工作台

DataForge 是一套本地运行的 Excel 数据分析工具：**Excel 原生模板负责透视与交付，Web/桌面工作台负责清洗、统计、优化、多表建模和语义层**。数据不离开本机。

当前版本 **1.2.1**，只保证 Windows + Microsoft Excel 365。

## 目录

| 目录 | 内容 | 入口 |
| --- | --- | --- |
| `软件/` | 源码、安装包、运行入口 | [软件/源码/README.md](软件/源码/README.md) |
| `数据/` | 合成样例、生成脚本、运行数据 | [数据/README.md](数据/README.md) |
| `演示素材/` | 网页作品集、功能截图 | [演示素材/网页作品集/index.html](演示素材/网页作品集/index.html) |
| `skills/` | 两个可复用 Skill 与完整指南 | [skills/SKILLS_GUIDE.md](skills/SKILLS_GUIDE.md) |

## 快速开始

### 1. 直接运行桌面版

```text
软件\安装包\DataForge-Setup-1.2.1.exe     # 按用户安装，推荐
软件\安装包\DataForge-portable.zip        # 便携包，解压后双击 DataForge.exe
```

安装版位于 `%LOCALAPPDATA%\Programs\DataForge`。首次启动会在 `%LOCALAPPDATA%\DataForge` 建立运行工作区；卸载不会删除该目录。

### 2. 运行源码版

```powershell
cd 软件\源码
python -m pip install -r requirements.txt
python start_workbench.py
```

打开 <http://127.0.0.1:5000>。源码版的运行数据默认在 `数据\运行数据`，可用环境变量 `DATAFORGE_WORKSPACE` 覆盖。

### 3. 看网页作品集

```powershell
python -m http.server 8080 --directory "演示素材/网页作品集"
```

打开 <http://127.0.0.1:8080/>。作品集含三个可复现案例、11 张功能截图、架构与简历条目；所有数字来自 `数据\样例数据` 的合成数据。

### 4. 用 Excel 原生模板

打开 `软件\安装包\Excel数据工作台-1.2.1.xlsm`，或 `软件\源码\app\static\template\Excel数据工作台.xlsm`。移动模板后若 Power Query 失效，点首页「设置数据路径」重新选择 `data` 文件夹。

## 两个 Skill

- [`skills/excel-data-workbench/SKILL.md`](skills/excel-data-workbench/SKILL.md)：从导入、清洗、透视、统计、优化到多表模型、P0/P1 与导出。
- [`skills/industry-dataset-generator/SKILL.md`](skills/industry-dataset-generator/SKILL.md)：合成事实/维表、脏数据、关系校验与行业包生成。
- 完整选型、流程、参数、验收与排错见 [`skills/SKILLS_GUIDE.md`](skills/SKILLS_GUIDE.md)。

## 验证

```powershell
cd 软件\源码
python -m unittest tests.test_engine -q      # 32 项
python -m py_compile app/server.py engine/pivot.py engine/docs.py
node --check app/static/js/app.js
node --check app/static/js/p0.js
node --check app/static/js/p1.js
```

## 能力

- Excel 模板：Power Query、数据模型、DAX、OLAP 透视、切片器、VBA、Solver。
- Web/桌面：11 页工作台；连接器、字段契约、质量规则、定时任务、指标字典、场景版本、权限审计脱敏、文档理解、导出。
- 行业样例：11 个 UI 入口，6 个一键多表包，15 个行业 CSV，全部合成数据。
- 统计分析：21 种方法；优化：线性/整数/非线性/蒙特卡洛。
- 桌面：PyWebView 原生窗口、单实例、Excel 模板一键打开、Office Add-in 任务窗格。

## 已知边界

- 只保证 Microsoft Excel 365；WPS/Excel 2016 不保证模型透视与 VBA 行为。
- Excel 模板 Power Query 使用绝对路径，移动后需重新设置数据路径。
- P1 权限是单机本地角色，不是多用户服务端。
- PDF/Word 无 OCR；AI 为可选 OpenAI 兼容接口，无 key 时使用本地检索。
- 定时任务仅在桌面程序运行时执行。
- Add-in 首次信任证书需要 Windows 确认；未确认时使用源码/桌面版主界面。
- 安装包/便携包/源码包在 `软件\安装包`；网页作品集只放轻量模板和源码，不直接放 100MB 级安装包。

# 制度索引工具

一个本地运行的中文制度检索工具：将制度 PDF 放入指定文件夹，即可逐页建立全文索引，并按关键词查找原文、查看上下文和复制定位信息。若同时提供职责梳理表，还可以按事项、职责、适用对象等内容进行速查。

项目使用 Python、tkinter 和 SQLite，主要面向 Windows 桌面场景。所有文档解析、索引和检索均在本地完成，不需要上传制度文件。

## 下载

Windows x64 用户可直接下载可执行文件，无需安装 Python：

**[下载制度索引工具 v1.0.0](https://github.com/star-perx/system_regime_indexing_tool/releases/download/v1.0.0/system_regime_indexing_tool-windows-x64.exe)**

查看[版本说明与历史 Releases](https://github.com/star-perx/system_regime_indexing_tool/releases)。下载后请按照下方“快速开始”准备制度文件。

## 功能特点

- **PDF 全文检索**：逐页提取文本，显示文件名、页码、命中次数和约 100 字的上下文摘要。
- **职责速查**：可检索事项类别、职责内容、适用对象、重要性、所在制度、章节条款及红线提示。
- **增量更新**：根据文件大小、修改时间和 SHA1 判断变化，只重建新增或变更的 PDF；已删除文件的索引会自动清理。
- **结果分组展示**：左侧按“职责匹配 / 原文命中”分组，右侧查看详情，底部显示索引状态。
- **便捷定位**：可打开 PDF，或复制“文件名 + 页码 + 命中信息 + 上下文”后自行翻页。
- **本地缓存**：索引保存在 SQLite 数据库中，重启后无需重复扫描未变更的文件。

## 快速开始

### 1. 准备制度文件

在项目根目录按以下结构放置自己的文件：

```text
system_regime_indexing_tool/
├─ 玻色制度发布版本-PDF/                  # 必需，放入一个或多个 PDF
├─ 玻色量子制度-研发团队职责梳理-V2.xlsx  # 可选，用于职责速查
├─ main.py
└─ dist/
   └─ 制度索引工具.exe
```

> PDF 文件夹名称和职责表文件名需要与上面完全一致。未提供职责表时，PDF 原文检索仍可使用。

### 2. 选择运行方式

#### 方式 A：直接运行 Windows 可执行文件

无需安装 Python，双击 `dist\制度索引工具.exe` 即可启动。程序会自动扫描上级项目目录中的制度文件并建立索引。

#### 方式 B：从源码运行

需要 Python 和 tkinter。Windows 官方 Python 安装包通常已包含 tkinter。

```bash
git clone https://github.com/star-perx/system_regime_indexing_tool.git
cd system_regime_indexing_tool
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python main.py
```

也可以在安装依赖后双击 `启动工具.bat`。

## 使用方法

1. **等待扫描完成**：启动时会自动进行增量扫描；更新 PDF 或职责表后，也可点击“重新扫描”。
2. **输入关键词**：例如“样机外出”“立项”或“预算”。多个关键词用空格分隔，任一关键词命中即返回结果，并按命中次数排序。
3. **查看结果**：在左侧选择一条结果，右侧会显示职责详情或 PDF 原文摘要。
4. **定位原文**：点击“打开PDF”调起系统默认阅读器，或点击“复制定位信息”复制文件名、页码和上下文。

职责匹配与原文命中各自最多显示 200 条结果，每个命中页面最多展示 3 段摘要。

## 职责表格式

职责速查功能要求 Excel 文件满足以下条件：

- 文件名：`玻色量子制度-研发团队职责梳理-V2.xlsx`
- 工作表名称：`研发团队职责总表`
- 第一行为表头，数据从第二行开始
- 前 8 列依次为：序号、所在制度、章节/条款、事项类别、职责内容、适用对象、重要性、备注/红线提示

职责表变更后，程序会根据文件签名自动重新加载。

## 索引机制

索引缓存默认保存在程序所在目录的 `index_cache` 文件夹中，数据库文件为 `index.db`，主要包括：

| 数据表 | 内容 |
| --- | --- |
| `files` | PDF 文件大小、修改时间和 SHA1 签名 |
| `pages` | 每个 PDF 的逐页全文文本 |
| `duties` | 从职责表读取的职责条目 |
| `meta` | 最后扫描时间、职责表签名等元数据 |

更新规则如下：

- 文件大小和修改时间均未变化：跳过。
- 文件签名发生变化：进一步比较 SHA1；内容相同则只更新签名，内容不同才重建索引。
- PDF 被删除：同步删除对应索引。
- 需要完整重建时：关闭程序，删除 `index_cache` 文件夹后重新启动。

## 冒烟测试

放入自己的制度文件后，可运行：

```bash
python main.py --selftest
```

或：

```bash
dist\制度索引工具.exe --selftest
```

测试会建立索引，并查询“样机”“立项”。只有存在已索引 PDF 且测试关键词有命中时才返回通过，因此它适合用于已有制度数据的完整检查，而不是空仓库的自动化测试。

## 重新打包 exe

在项目根目录执行：

```bash
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm 制度索引工具.spec
```

打包产物为 `dist\制度索引工具.exe`。如需查看启动错误，可将 spec 文件中的 `console=False` 改为 `console=True` 后重新打包。

## 项目结构

```text
├─ main.py                 # 索引、检索与 tkinter 界面
├─ requirements.txt        # Python 依赖
├─ 启动工具.bat            # Windows 源码启动器
├─ 制度索引工具.spec       # PyInstaller 打包配置
├─ dist/制度索引工具.exe   # Windows 可执行文件
├─ 存档说明.txt            # 原始版本存档记录
└─ README.md               # 项目说明
```

## 已知限制

- 扫描件或图片型 PDF 没有文字层，当前版本不支持 OCR，无法检索其中的文字。
- 检索采用字面匹配，不支持同义词、语义搜索或模糊匹配；英文关键词区分大小写。
- 系统默认 PDF 阅读器的跳页行为不可控，建议使用“复制定位信息”记录页码。
- 可执行文件仅适用于 Windows；其他操作系统未做完整验证。

## 数据与隐私

制度文件和索引缓存仅保存在本机，程序本身不会主动上传这些数据。本仓库不包含制度 PDF、职责表或索引缓存，相关路径已加入 `.gitignore`。

向 Issues 或 Pull Requests 提交内容时，请勿附上内部制度原文、职责表、索引数据库或其他敏感信息。

## 参与贡献

欢迎提交 Issue 或 Pull Request，改进 PDF 解析、检索体验、界面交互和测试。提交前请完成基础语法检查，并在有测试文档的环境中运行冒烟测试。

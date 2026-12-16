# DOCX Template Formatter（Word 模板智能格式化工具）

面向 Windows 桌面的本地 Word 文档格式化工具：上传一份标准 `.docx` 模板，即可将任意目标 Word 文档（即便是全篇无样式手排、混合格式或带宽表横向分节的文档）按模板规范统一重排，并输出自动化格式质检报告。

## 核心特点

1. **中间语义角色层（解决“目标 Word 样式不对应”问题）**
   - 不依赖脆弱的“样式名一对一硬映射”，而是先通过 **OOXML 结构规则 + 排版启发式特征**将目标文档聚类为 10~20 个易读分组（封面、各级标题、无编号附录标题、正文、缺缩进表前导语、手动/自动列表、表/图题注、表注、表格、参考文献、分节符等），再映射到模板样式。
   - 桌面端支持在**分组级**与**单段特例级**可视化微调映射。
2. **模板底壳重建（Template-First OOXML Rebuilder）**
   - 以模板 `.docx` 为底壳保留完整 `styles.xml`、`numbering.xml`（含标题顶格编号、第二行顶格列表）、`theme1.xml`、封面表格与 Logo、页脚页码，再将目标正文、图片、书签、内部引用超链接与外部超链接安全搬运并重映射 `rId` / `bookmarkId`。
3. **精准格式清理与冲突策略**
   - 自动剥离重复手写编号（如 `4.1.3 实时与时序数据库层`）、清除标题段落标记残留字号覆写、修复图片负缩进、清理多余空段，同时保留**局部加粗、上标文献引用、超链接与嵌入图片**。
   - 内置策略开关：宽表自适应字号 vs 严格模板字号、保留横向分节、页眉取舍、表头底纹取舍、封面附加信息保留等。
   - **目录重建**：识别原文「目 录」与 Word 目录域，按 1–3 级标题重建自动目录（模板有 `toc 1` 样式则沿用，否则补齐默认目录样式）；目录紧跟封面时单独成节（页码 Ⅰ、Ⅱ…，正文从 1 开始）。可选“原文无目录时自动插入”。Windows 上生成后会静默调用本机 Word/WPS 刷新目录页码，打开文档时不会弹出“更新域”提示。
4. **零依赖核心引擎 + Windows 原生高保真预览**
   - 核心引擎（`docx_formatter/core/`）及命令行模式**仅依赖 Python 标准库**，跨平台开箱即用。
   - Windows 桌面端基于 `PySide6 (Qt6)`，预览优先调用本机 **Microsoft Word / WPS COM 接口**静默转 PDF 并通过 `PyMuPDF` 分页渲染（无则降级 LibreOffice）。

## 目录结构

```text
.
├── app.py                              # Windows 桌面端入口
├── pyproject.toml                      # 项目元数据
├── requirements.txt                    # Windows GUI / 预览依赖
├── docx_formatter/
│   ├── cli.py                          # 零依赖命令行工具 (profile / analyze / format / lint / gui)
│   ├── core/
│   │   ├── schema.py                   # 中间语义角色 IR、TemplateProfile、MappingPlan
│   │   ├── xml_utils.py                # 严格遵守 ECMA-376 元素顺序与命名空间的 OOXML 工具
│   │   ├── template_profiler.py        # 模板自动解析器
│   │   ├── doc_analyzer.py             # 目标文档强规则 + 启发式角色识别与封面槽位抽取
│   │   ├── style_mapper.py             # 样式特征聚类与映射方案生成
│   │   ├── inline_cleaner.py           # 脏直设格式清理 + 编号去重（保留语义行内样式）
│   │   ├── ooxml_rebuilder.py          # 模板底壳重建与资源/关系重映射引擎
│   │   ├── linter.py                   # 生成后 OOXML 完整性与模板规范质检器
│   │   ├── template_store.py           # 本地模板库持久化 (~/.docx_formatter/templates/)
│   │   └── preview.py                  # Word/WPS COM -> LibreOffice 降级转 PDF/PNG 预览
│   └── ui/
│       ├── main_window.py              # 三步式桌面主窗口 + 模板库侧边栏 + 拖拽导入
│       ├── mapping_panel.py            # 样式分组映射表 + 单段覆写 + 封面槽位校对
│       └── preview_panel.py            # 质检报告 + 自动修复记录 + 本地分页预览
├── scripts/
│   ├── build_windows.ps1               # Windows 一键打包 .exe 脚本 (PyInstaller)
│   └── run_windows.bat                 # Windows 快速启动脚本
└── tests/
    └── test_core.py                    # 单元测试与真实文档回归测试
```

## 快速使用

### 1. Windows 桌面端运行

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

或一键打包成免安装 `.exe`：

```powershell
powershell -ExecutionPolicy Bypass -File scripts\build_windows.ps1
# 产物位于 dist\DocxFormatter\DocxFormatter.exe
```

### 2. 零依赖命令行模式（Linux / macOS / Windows 通用）

```bash
# 解析模板规范
python3 -m docx_formatter profile template.docx

# 分析目标文档样式分组与封面槽位
python3 -m docx_formatter analyze template.docx target.docx

# 按模板格式化目标文档并自动质检
python3 -m docx_formatter format template.docx target.docx -o output.docx

# 对任意文档按模板执行格式质检
python3 -m docx_formatter lint target.docx -t template.docx
```

## 运行测试

```bash
python3 -m unittest discover -s tests -v
```

# 踩坑记录（讲义生成）

按“症状 → 原因 → 处理”记录。遇到同类问题先照这里改，不要重新试错。

## 1. PPT / PDF 抽取

### 1.1 `ModuleNotFoundError: pypdf`

**原因**：运行环境只自带 python-docx / python-pptx，没有 PDF 库。

**处理**：

- `extract_slides.py` 会自动从 PyPI 下载纯 Python wheel 到 `<out-parent>/.pylibs`，再 `sys.path.insert`。
- 不要 `pip install` 到系统环境；沙箱常拒绝 pip 的临时目录。
- 若网络不通，让用户把 PDF 另存为 PPTX，或提供文字版。

### 1.2 PDF 是扫描件，抽不出文字

**原因**：PDF 只有图片层。

**处理**：

- 用 `office-render` 渲染页面，逐页看图抄要点；
- 或让用户提供 PPTX/文字版；
- 不要把空白抽取结果当成“PPT 没内容”。

### 1.3 旧 `.ppt`

**原因**：python-pptx 只支持 `.pptx`。

**处理**：请用户另存为 `.pptx`，或用 PowerPoint/LibreOffice 转换；不要尝试解析 OLE 二进制。

## 2. DOCX 生成

### 2.1 每页只有几个字，文档突然 100+ 页

**原因**：`B(items)` 收到的是**字符串**而不是列表，`for item in "长度固定..."` 把每个汉字当成一个 bullet。

**处理**：

```python
if isinstance(items, str):
    items = [items]
```

这是最隐蔽的版式炸弹；生成后先看页数，异常大就查 bullet。

### 2.2 标题/提示框里出现反引号

**原因**：`H2/H3/BOX` 的标题是直接 `add_run(title)`，没有走富文本解析；`_rich` 只处理正文。

**处理**：

- 标题里不要写反引号；或让标题也走 `_rich`。
- 生成后用 `check_docx.py` 查残留 `` ` ``。

### 2.3 正文出现 `\\0`（两个反斜杠）

**原因**：raw string 里写了 `r"'\\0'"`，实际输出两个反斜杠；普通字符串 `"'\\0'"` 才是一个。

**处理**：

- 正文统一用普通字符串写 `'\\0'`；
- 生成后检查 `\\\\0`（两个反斜杠 + 0）；
- 代码块里则用 raw string 写 `r"'\0'"`，只产生一个反斜杠。

### 2.4 `'\0'` 看起来像 `'\e'`

**原因**：Consolas / Lucida Console 的零是**斜线零**，小字号下像字母 e；不是编码错误。

**处理**：

- 正文里的 `'\0'` 用宋体/正文颜色（`_rich` 里对 `'\0'` 特判），不要用等宽字体；
- 代码块保留 Consolas（斜线零在代码里是优点）；
- 不要为了这个把全文改成 Courier New：字变宽，页数会增加。

### 2.5 代码围栏 ``` 出现在提示框里

**原因**：`BOX` 的正文按普通段落渲染，不解析 Markdown 代码围栏。

**处理**：

- 提示框里不要放 ```；用 `code` 行内代码或单独 `CODE()`；
- 生成后 `check_docx.py` 会报 fences。

### 2.6 表格/代码块被拦腰截断

**原因**：Word 默认允许表格行跨页；长代码块必然跨页。

**处理**：

- 短表/短代码：`prevent_row_split(row)`；
- 长代码：拆成两个 `CODE()`，或接受跨页但在页首加“（续）”；
- 不要为了不跨页把字号缩到 8pt 以下。

### 2.7 整页只剩一个提示框

**原因**：每个 H1 都 `page_break=True`，前一节最后一点内容被推到新页，后面又立刻分页。

**处理**：

- 只给封面后、正文开始、练习、答案、结尾分页；
- 中间章节让内容自然流动；
- 生成后看页数分布，出现半页空白就调整分页，不要硬加内容。

### 2.8 `python-docx` 设置 `paragraph.text` 后格式全没了

**原因**：`paragraph.text = ...` 会清空所有 run。

**处理**：用 `add_run` 逐段写；需要富文本时用 `_rich`。编辑已有文档时定位 run，不要整体赋值。

### 2.9 中文变成方框/字体不对

**原因**：只设了 `run.font.name`，没有设 `w:eastAsia`。

**处理**：

```python
rFonts.set(qn("w:eastAsia"), "宋体")
```

`docx_helpers.set_run_font` 已处理。

## 3. GCC 编译验证

### 3.1 gcc 静默失败，退出码 1，没有报错

**原因**：工作区路径含中文，gcc/cc1 的临时路径被编码成乱码；或 `TMP/TEMP` 指向中文路径。

**处理**：

- 把源文件复制到纯 ASCII 目录（如 `C:\Temp\c_handout_verify`）编译；
- 设置 `TMP`/`TEMP` 到同一 ASCII 目录；
- 加 `-pipe`，减少临时文件；
- 用 `verify_c.py` 的默认行为。

### 3.2 `cc1.exe` 退出码 `-1073741515` / `0xC0000135`

**原因**：缺 DLL（MinGW 的 bin 不在 PATH）。

**处理**：

```powershell
$env:PATH = "C:\Program Files (x86)\Dev-Cpp\MinGW32\bin;" + $env:PATH
```

`verify_c.py` 会自动把 gcc 所在目录加进 PATH。

### 3.3 `assert` 宏报 “passed 5 arguments, but takes just 1”

**原因**：`assert(a[i] == (int[]){1,2,3}[i])` 里的逗号被预处理器当成宏参数分隔。

**处理**：先把期望数组存到变量，再 `assert(a[i] == e[i])`。

### 3.4 编译通过但运行输出不对

**处理**：

- 用 `verify_c.py` 的 `.expected` 逐字比对；
- 注意中文 Windows 控制台编码；测试数据尽量用 ASCII；
- 检查换行、空格、末尾空行；`norm()` 只忽略行尾空白，不忽略中间空格。

### 3.5 故意示错的代码不要放进 `code_tests/`

`a = b;`、`a++`、`char s[5] = "hello";`、`int a[2][]` 都是“错误示范”，放进验证目录会让 `verify_c.py` 失败。它们应留在讲义里，并标注“错误”。

## 4. 渲染与版式检查

### 4.1 `office-render` 的页数和 Word 不一致

**原因**：LibreOffice 与 Word/WPS 的分页算法不同。

**处理**：以 Word 导出的 PDF 页数为准；渲染只看“有没有溢出/截断”，不要纠结差 1–2 页。

### 4.2 `convert` 报 EEXIST

**原因**：输出 PDF 已存在。

**处理**：先删旧 PDF，再转。

### 4.3 Word COM 导出 PDF 后 `Quit()` 报 RPC failed

**原因**：Word 进程忙/已退出，COM 调用超时。

**处理**：

- PDF 通常已经生成，先检查文件大小/页数；
- 用 `Get-Process WINWORD` 看是否有残留，必要时结束；
- 不要因为 `Quit` 报错就重复导出。

### 4.4 渲染出来是空白/透明

**原因**：LibreOffice 渲染失败或页面未加载。

**处理**：按 `office-render` 的失败规则，不要连续重试；保留 DOCX，报告“视觉检查未完成”，用 `check_docx.py` 做结构与文字检查。

### 4.5 图片被裁/表格串列

**处理**：

- 图片宽度 ≤ 16.2 cm（A4 左右边距 2.1/2.0）；
- 表格列宽总和 ≤ 16.6 cm；
- 合并单元格后重新设列宽；
- 不要用 `autofit=True` 指望 Word 自动排好。

## 5. 技能/文件系统

### 5.1 写入 `.dsh/skills` 被沙箱拒绝

**原因**：技能目录在会话工作区之外，`workspace-write` 不允许。

**处理**：用 `danger-full-access` 重跑**同一条**写入命令，并说明“用户要求把 skill 放到 DSH 技能目录”。不要改写到工作区冒充技能。

### 5.2 清理临时目录被拒

**原因**：pip/临时文件在沙箱临时区，ACL 不允许删除。

**处理**：只清理自己创建的工作区 `work/`；不要删除系统临时目录；必要时用 `danger-full-access` 清理 `work/`。

### 5.3 技能名大小写/下划线

**约定**：目录名与 frontmatter `name` 完全一致。本技能为 `c-handouts-generator`（连字符）。DSH 的 `skill` 工具不接受下划线，`c_handouts_generator` 会被判为 invalid skill name；不要再用下划线命名。

## 6. 内容层面的“假通过”

- `check_docx.py` 通过 ≠ 内容正确；它只查结构/文字卫生。
- 代码编译通过 ≠ 答案正确；必须跑样例，对 `.expected`。
- 渲染好看 ≠ 教学有效；必须检查覆盖矩阵、难点、练习梯度。
- 页数多 ≠ 讲得全；重复、无解释的代码越多，学生越不看。

# C 语言课程讲义生成器

> 把课程 PPT / PDF / PPTX 重新组织成可打印、可练习、可复习的 C 语言讲义。

`c-handouts-generator` 是一个 DeepSeek Harness（DSH）skill，也是一套可以直接运行的 Python / DOCX 生成脚本。

它不是把 PPT 逐页翻译成文字，而是先建立知识点地图和覆盖矩阵，再按“为什么 → 基础 → 算法 → 易错点 → 课堂任务 → 分层练习 → 参考答案”的顺序重新组织内容。

仓库同时收录了目前已经生成的 7 份讲义，可以直接下载使用。

## 讲义一览

> GitHub 页面不能直接预览 DOCX。点击文件名后选择 **Download raw file**，下载后用 Word / WPS 打开。

| 章节 | 讲义文件 | 主要内容 |
|---|---|---|
| C07 | [C07 数组](handouts/C07_数组_预习讲义.docx) | 一维 / 二维数组、字符串、排序、查找、计数、双指针 |
| C08 | [C08 指针](handouts/C08_指针_预习讲义.docx) | 地址与指针、指针运算、函数参数、指针与数组、冒泡排序 |
| C08（下） | [C08 指针 8.4–8.5](handouts/C08_指针_8.4-8.5_预习讲义.docx) | 字符指针、字符串函数、字符串压缩、`malloc` / `calloc` / `realloc` / `free` |
| C09 | [C09 结构](handouts/C09_结构_预习讲义.docx) | 结构定义、结构数组、结构指针、`typedef`、内存对齐、链表预备 |
| C10 | [C10 函数与程序结构](handouts/C10_函数与程序结构_预习讲义.docx) | 嵌套调用、递归与汉诺塔、分治、宏、条件编译、多文件工程 |
| C11 | [C11 指针进阶](handouts/C11_指针进阶_预习讲义.docx) | 指针数组、二级指针、数组指针、函数指针、`qsort`、链表、约瑟夫环 |
| C12 | [C12 文件](handouts/C12_文件_预习讲义.docx) | 文本 / 二进制文件、`FILE`、缓冲、`EOF`、随机访问 |

C08 分为两份：一份覆盖指针基础，另一份专门覆盖 8.4–8.5 的字符指针与动态内存，可按课程进度分开使用。

## 一份讲义包含什么

默认按下面的 0–11 节组织，具体内容会随章节特点调整：

| 部分 | 内容 |
|---|---|
| 封面 + 写在前面 | 课程信息、使用说明、符号约定、本讲导航 |
| 学习目标与知识地图 | 6 条可检查目标，重点 / 难点 / 盲点预览 |
| 0 课前诊断 | 5 道题，先暴露先验知识缺口 |
| 1–5 知识主线 | 为什么需要、基础概念、核心算法、二维 / 结构 / 字符串等内容 |
| 6 易错点与初学者盲点 | “现象 → 根因 → 修正”，附高频错误总表和调试顺序 |
| 7 算法思维 | 复杂度直觉、循环不变量、算法选择、后续章节衔接 |
| 8 课堂任务 | 6 个 3–5 分钟任务 + 3 分钟随堂测 + 疑问清单 |
| 9 分层练习 | A 判断、B 单选、C 填空、D 程序阅读、E 代码填空、F 编程、G 挑战 |
| 10 参考答案 | 客观题答案与解析、编程题参考代码、挑战题思路、错因归类 |
| 11 自查与下一步 | 知识自查、代码自检、复习路线、后续章节预告 |

版式默认使用 A4、宋体正文、微软雅黑标题、Consolas 代码字体，并包含封面、页眉页脚和至少 3 张自制示意图（内存图、算法过程图、结构对比图）。

## 仓库结构

```text
c-handouts-generator/
├── README.md
├── SKILL.md                         # skill 入口与完整工作流程
├── .gitignore                       # 忽略中间产物和临时文件
├── requirements.txt                 # Python 依赖
├── references/
│   ├── handout-blueprint.md         # 0–11 节内容规范
│   └── pitfalls.md                  # 抽取、DOCX、GCC、渲染踩坑
├── scripts/
│   ├── build_handout.py             # 加载内容模块并生成 DOCX
│   ├── check_docx.py                # 结构与文字卫生检查
│   ├── docx_helpers.py              # 样式、代码块、提示框、表格等
│   ├── extract_slides.py            # 从 PDF / PPTX / DOCX 抽取文字
│   ├── handout_template.py          # 讲义内容骨架
│   └── verify_c.py                  # 批量编译 / 运行 C 测试
└── handouts/
    ├── C07_数组_预习讲义.docx
    ├── C08_指针_预习讲义.docx
    ├── C08_指针_8.4-8.5_预习讲义.docx
    ├── C09_结构_预习讲义.docx
    ├── C10_函数与程序结构_预习讲义.docx
    ├── C11_指针进阶_预习讲义.docx
    └── C12_文件_预习讲义.docx
```

## 安装与使用

### 1. 安装到 DSH

把整个文件夹放到 DSH 的 skills 目录，并确保 `SKILL.md` 直接位于 `c-handouts-generator` 文件夹内。

**Windows（PowerShell）**

```powershell
git clone https://github.com/<你的 GitHub 用户名>/c-handouts-generator.git "$env:USERPROFILE\.dsh\skills\c-handouts-generator"
```

如果本机没有 Git，也可以在 GitHub 页面下载 ZIP，解压后把文件夹重命名为 `c-handouts-generator`，再复制到：

```text
%USERPROFILE%\.dsh\skills\c-handouts-generator\
```

如果 skills 目录下已经有同名文件夹，先备份或重命名原文件夹，再执行 clone / 复制。

**macOS / Linux**

```bash
git clone https://github.com/<你的 GitHub 用户名>/c-handouts-generator.git ~/.dsh/skills/c-handouts-generator
```

安装后新开一个 DSH 会话，即可在技能列表中使用 `c-handouts-generator`。

### 2. 安装 Python 依赖

需要 Python 3.10 或更高版本：

```bash
python -m pip install -r requirements.txt
```

### 3. 在对话中调用

安装完成后，可以直接对 DSH 说：

```text
把 C07 的课件整理成一份预习讲义
按这份 PPT 生成 C08 指针的预习讲义，重点讲地址和数组
把第 8 章 8.4–8.5 整理成一份字符指针与动态内存讲义
```

skill 会读取 `SKILL.md` 中的流程：抽取课件、建立覆盖矩阵、设计骨架、填写内容、生成 DOCX、检查结构、验证 C 代码、渲染检查版式。

### 4. 手动运行脚本

如果不想通过 agent，也可以按 `SKILL.md` 的流程手动执行。核心命令如下：

```bash
# 1. 抽取课件文字
python scripts/extract_slides.py --input <课件.pptx> --out work/slides.md

# 2. 从模板开始写内容
cp scripts/handout_template.py work/handout_content.py

# 3. 生成 DOCX
python scripts/build_handout.py --content work/handout_content.py --out "上课讲义/C13_xxx_预习讲义.docx"

# 4. 检查讲义结构
python scripts/check_docx.py "上课讲义/C13_xxx_预习讲义.docx" --require-sections 0,1,2,3,4,5,6,7,8,9,10,11

# 5. 编译并运行讲义里需要验证的 C 程序
python scripts/verify_c.py --dir work/code_tests --gcc "C:/Program Files (x86)/Dev-Cpp/MinGW32/bin/gcc.exe"
```

预览版式的命令依赖 DSH 自带的 LibreOffice Kit，具体写法见 [SKILL.md](SKILL.md) 第 7 步。

如果 `python` 或 `gcc` 不在 PATH 中，请把命令里的可执行文件路径替换为本机实际路径；`build_handout.py` 需要的 `work/handout_content.py` 可从 `scripts/handout_template.py` 开始填写。

## 依赖与平台

| 项目 | 说明 |
|---|---|
| DSH | 推荐使用；skill 通过 `%USERPROFILE%\.dsh\skills`（Windows）或 `~/.dsh/skills`（macOS / Linux）加载 |
| Python | 3.10+，用于运行生成、抽取和校验脚本 |
| Python 包 | `python-docx`、`python-pptx`、`Pillow`；PDF 抽取使用 `pypdf` |
| GCC | 用于 `verify_c.py` 编译验证；Windows 可用 MinGW-w64 / Dev-C++，非默认位置用 `--gcc` 指定 |
| LibreOffice Kit | DSH 自带，用于把 DOCX 转成 PDF / 图片检查版式 |
| 字体 | 版式默认使用 Windows 常见中文字体（宋体 / 微软雅黑 / Consolas）；其他系统可能出现字体替换 |

`SKILL.md` 中的路径是作者环境的示例，换机器使用时请改成自己的实际路径，或在调用脚本时通过参数传入。

## 维护与扩展

新增一份讲义时：

1. 按 `SKILL.md` 的流程生成并检查 DOCX；
2. 把成品放到 `handouts/`；
3. 在本文档的“讲义一览”表格中登记章节、文件名和主要内容。

不建议把原始课程 PPT 直接提交到仓库。仓库只保留经过重新整理的讲义，避免把授课教师的原始课件一并公开。

## 说明与版权

- 本仓库只包含**重新整理后的讲义**，不包含课程原始 PPT / PDF 文件；讲义中的知识点、例题、练习和图片为重新组织或重绘。
- 课程名称、课件内容及相关素材的版权归原课程组或授课教师所有。讲义仅供学习交流使用，请勿用于商业用途；如权利人认为内容不便公开，请通过 Issue 联系删除。
- 欢迎将 `c-handouts-generator` 的脚本、模板和说明用于个人学习、备课与二次开发；转载或再分发请注明来源。
- 仓库暂未附正式的 `LICENSE` 文件。如果计划以开源许可证发布，可以自行添加（例如 MIT），并在此处补充说明。

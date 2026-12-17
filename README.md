# 国防科技大学学报 LaTeX 模板

按《国防科技大学学报》2027 版论文模板整理的 LaTeX 文档类与投稿辅助脚本。

仓库提供两条输出路径：

- 用 XeLaTeX 直接编译出与官方 Word 模板版式一致的 PDF，用于排版检查与投稿前预览。
- 用 mathtype-rs 把 LaTeX 公式转换成 MathType 嵌入对象，生成符合学报公式格式要求的投稿 docx。

官方 Word 模板保存在 reference/nudt-journal-template-2027.doc，版式依据来自这份文件。

## 目录结构

    nudtjournal.cls            LaTeX 文档类，版式与命令定义
    main.tex                   示例论文，覆盖题名区、双栏正文、图表、算法、定理、参考文献与英文长摘要
    figures/curve.tex          示例插图源码
    figures/curve.pdf          示例插图 PDF，供 LaTeX 编译使用
    figures/curve.png          示例插图 PNG，供 docx 嵌入使用
    scripts/build-docx.py      LaTeX 转投稿 docx 的入口脚本
    scripts/docx_layout.py     docx 版式后处理模块
    reference/                 官方 Word 模板存档
    Makefile                   常用编译命令

## 环境要求

编译 PDF：

- TeX Live，包含 xelatex、ctex、unicode-math、geometry、fancyhdr、titlesec、booktabs、tabularx、eso-pic、stfloats、enumitem、cite 与 hyperref。
- 中文字体宋体、黑体、楷体与西文字体 Times New Roman。缺少这些字体时，文档类会回退到 TeX Live 自带的 Fandol 与 TeX Gyre Termes，版式保持不变，字形略有差异。

生成投稿 docx：

- Python 3，以及 python-docx 与 lxml，可用 pip 安装。
- mathtype-rs 1.3 及以上。它负责调用 pandoc 并把 Office 公式替换为 MathType 嵌入对象。
- pandoc。默认从 PATH 查找，找不到时通过 mathtype-rs 的 --pandoc 指定路径，build-docx.py 也提供了 --pandoc 转发参数。

## 快速开始

编译示例 PDF：

    make pdf

生成示例投稿 docx：

    make docx

也可以直接运行：

    latexmk -xelatex main.tex
    python3 scripts/build-docx.py main.tex -o main.docx

脚本默认把中间文件放在 build 目录，成功后清理。需要保留中间 LaTeX 与 mathtype-rs 原始 docx 时加 --keep-build。公式字号默认 10 磅，与正文五号匹配，需要其他字号时加 --equation-size。完整参数见 python3 scripts/build-docx.py --help。

插图重新生成：

    make figure

## 编写论文

主文件使用 nudtjournal 文档类，题目、作者、摘要与稿件信息写在 \begin{document} 之后、\maketitle 之前。

    \documentclass{nudtjournal}
    \begin{document}
    \doi{10.11887/j.issn.1001-2486.20270000}
    \title{论文中文标题}
    \author{李\quad 雷\textsuperscript{1}，张小红\textsuperscript{1,2*}}
    \affiliation{（1. 国防科技大学 空天科学学院，湖南 长沙 410073）}
    \begin{abstract}
    中文摘要。
    \end{abstract}
    \keywords{关键词1；关键词2}
    \clc{V512}
    \documentcode{A}
    \articlenumber{1001-2486(2027)00-0000-00}
    \received{2027-01-01}
    \fund{国家自然科学基金资助项目（00000000）}
    \firstauthor{李雷（1995—），女，湖南长沙人，博士研究生，E-mail：lilei@example.edu.cn}
    \correspondingauthor{张小红（1980—），男，山东青岛人，教授，博士，博士生导师，E-mail：zhangxh@example.edu.cn}
    \citation{李雷, 张小红. 论文中文标题[J]. 国防科技大学学报, 2027.}
    \citationen{Li Lei, Zhang Xiaohong. English title[J]. Journal of National University of Defense Technology, 2027.}
    \maketitle
    正文。
    \end{document}

各命令含义如下：

| 命令 | 含义 |
| --- | --- |
| \doi | 左上角 DOI 行，留空则不输出 |
| \title | 中文标题，黑体三号居中 |
| \author | 作者署名，宋体小四居中，上标用 \textsuperscript |
| \affiliation | 作者单位，宋体小五居中 |
| abstract 环境 | 中文摘要，宋体小五，首行缩进 2 字符 |
| \keywords | 中文关键词，宋体小五 |
| \clc、\documentcode、\articlenumber | 中图分类号、文献标志码与文章编号，黑体小五标签 |
| \received、\fund、\firstauthor、\correspondingauthor、\citation、\citationen | 首页底部全宽作者信息脚注的各段 |
| \englishtitle、\englishauthor、\englishaffiliation、\englishkeywords | 文末英文长摘要的题目、作者、单位与关键词 |
| englishabstract 环境 | 英文长摘要正文，单栏单独起页 |

### 标题层级

正文用 \section、\subsection、\subsubsection、\paragraph 四级标题，编号自动生成。\section* 用于致谢等不编号标题。

一级标题为小四黑体，二级标题为五号黑体，三级标题为五号楷体，四级标题与正文同字号，编号写作（1）。各级标题段前段后各 0.5 行。

### 图与表

图题与表题都写中英文两份，由 \caption 的两个参数给出，编号自动生成：

    \begin{figure}[htbp]
    \centering
    \includegraphics[width=0.86\columnwidth]{figures/curve.pdf}
    \caption{不同温度下的工程应力应变曲线}{Engineering stress-strain curves at different temperatures}
    \label{fig:curve}
    \end{figure}

    \begin{table}[htbp]
    \centering
    \caption{试验件材料参数}{Material parameters of specimens}
    \label{tab:material}
    \begin{tabular}{ccc}
    \toprule
    材料名称 & 弹性模量/MPa & 密度/$(\mathrm{kg/m^3})$ \\
    \midrule
    7075铝合金 & 70 000 & 2 700 \\
    \bottomrule
    \end{tabular}
    \end{table}

图题居中排在图片下方，表题居中排在表格上方。图题中文为宋体小五，表题中文为黑体小五，英文题注使用 Times New Roman 小五。表格使用 booktabs 三线表。

### 算法

算法环境接收中英文标题两个参数。正文各行以 \\ 结尾，最后一行末尾不加 \\。输入输出与算法正文之间用 \nudtalgomid 分隔：

    \begin{nudtalgorithm}{可控内存区域搜索}{Searching for controllable memory area}
    \label{alg:search}
    输入：源程序内存空间 memory\\
    输出：可控内存区域集合 memSet\\
    \nudtalgomid
    \textbf{for} byte $\in$ memory\\
    \hspace*{1em}\textbf{if} byte 是符号值\\
    \textbf{end for}
    \end{nudtalgorithm}

算法使用三线表，上下粗线，输入输出与正文之间细线，文字为小五。

### 定理与证明

定理使用 theorem 环境，编号为定理 1、定理 2。证明使用 proof 环境，自动在证明末尾右对齐输出空心方块。

    \begin{theorem}
    若函数 $f(x)$ 在闭区间 $[a,b]$ 上连续，则 $f(x)$ 在该区间上有界。
    \end{theorem}
    \begin{proof}
    由闭区间上连续函数的性质，函数在区间上取得最大值与最小值，因此有界。
    \end{proof}

### 参考文献

参考文献写在 thebibliography 环境内。文中引用用 \upcite 生成上标序号，正文叙述文献序号时用 \cite。多篇文献用逗号分隔，两条命令都会先按参考文献顺序排序，连续三篇及以上压缩为用连接号“–”连接的范围。例如 \upcite{ref2,ref3,ref4} 输出上标 [2–4]，\cite{ref1,ref2} 输出 [1,2]，重复引用同一键时编号只出现一次。中文文献的英文著录用 \bibtrans 另起一行：

    \begin{thebibliography}{99}
    \bibitem{ref1} 冯伟杰, 强洪夫, 王学仁, 等. HTPB推进剂/衬层单轴拉伸及损伤特性试验研究[J]. 固体火箭技术, 2024, 47(4): 478-484.
    \bibtrans{Feng Weijie, Qiang Hongfu, Wang Xueren, et al. Experimental study on uniaxial tensile and damage characteristics of HTPB propellant/liner[J]. Journal of Solid Rocket Technology, 2024, 47(4): 478-484. (in Chinese)}
    \end{thebibliography}

参考文献标题不编号，条目为小五号，悬挂缩进。

### 英文长摘要

英文长摘要写在文档末尾的 englishabstract 环境内，单独起页，单栏排版。研究性论文与综述性论文共用同一个环境，分段用 \ea 命令：

    \englishtitle{English title}
    \englishauthor{Li Lei\textsuperscript{1}, Zhang Xiaohong\textsuperscript{1,2*}}
    \englishaffiliation{(1. College of Aerospace Science and Engineering, National University of Defense Technology, Changsha 410073, China)}
    \begin{englishabstract}
    \ea{Objective:}{研究目的。}
    \ea{Methods:}{研究方法。}
    \ea{Results:}{研究结果。}
    \ea{Conclusions:}{结论。}
    \end{englishabstract}
    \englishkeywords{solid propellant; confining pressure}

综述性论文把 Objective、Methods、Results、Conclusions 换成 Significance、Progress、Conclusions and Prospects 即可。

### 字体与版式参数

| 项目 | 取值 |
| --- | --- |
| 纸张与页边距 | A4，上下左右各 2.5 cm |
| 正文 | 双栏，栏间距 0.74 cm，宋体与 Times New Roman 五号，行距 15.2 pt，首行缩进 2 字符 |
| 题名区 | 首页单栏，标题黑体三号，作者宋体小四，单位与摘要小五 |
| 作者信息脚注 | 首页底部全宽，小五，行距 13.5 pt |
| 页眉 | 两行居中小五，下方 0.75 pt 细线 |
| 页码 | 页脚居中，小五 |
| 图题与表题 | 小五，中英文两行居中 |
| 参考文献 | 小五，行距 1.25 倍，悬挂缩进 2 字符 |
| 英文长摘要 | 单栏单独起页，标题三号加粗，作者小四，正文小五 |

## 投稿 docx 的生成方式

直接运行 mathtype-rs docx 只能得到 pandoc 的默认版式。build-docx.py 分三步处理：

1. 展开 \input，提取题名区元数据、中文摘要、英文长摘要、参考文献与图表，生成仅含标准 LaTeX 的中间文件。文献引用 \upcite 与 \cite 按参考文献顺序替换为编号，公式、图、表、算法标签的 \ref 与 \eqref 替换为对应序号，双语图题、表题与算法题注改写为带标记的段落。
2. 调用 mathtype-rs docx 生成原始 docx。行内公式与行间公式都转换成 MathType 嵌入对象，对象使用 Equation.DSMT4 格式并带预览图，可用 mathtype-rs 编辑器或 MathType 重新编辑。
3. 用 python-docx 与 lxml 套用学报版式：A4 页面，首页单栏题名区，正文双栏，参考文献保留在双栏内，英文长摘要单独起页；写入两行页眉、居中页码、首页作者信息脚注与自定义星号标记；设置标题层级、图表题注、三线表、算法三线表、公式居中与右侧编号，以及参考文献悬挂缩进。

生成结果中的公式是 MathType 原生对象，文档里没有任何 Office Math 公式残留。用 LibreOffice 转 PDF 检查时，公式以 MathType 嵌入的预览图显示。需要双击编辑公式时，使用安装有 mathtype-rs 的 Word 或 WPS。

当前边界：

- 插图须是在源文件中用 \includegraphics 引入的图片。行内 tikzpicture 不会进入 docx，建议像示例一样把图单独编译成 figures/curve.pdf，同时导出同名 figures/curve.png。脚本遇到 PDF 图片时会优先使用同名 PNG。
- \ref 与 \eqref 目前解析公式、图、表、算法四类标签，章节标签引用请直接写字面编号。
- 算法环境中用 \hspace*{...} 表示缩进，docx 会转成等量不换行空格。
- 文献引用按 thebibliography 顺序编号，不支持 BibTeX 自动排序。

## 验证

本地已用 TeX Live 与 mathtype-rs 1.3.2 验证：

    make pdf
    make docx
    libreoffice --headless --convert-to pdf --outdir /tmp/check main.docx

示例 PDF 为 3 页，docx 经 LibreOffice 转换后同样为 3 页，marker 标记全部清除，15 条公式全部为 MathType 嵌入对象。

## 许可

仓库内代码与文档采用 MIT 许可，见 LICENSE。reference 目录中的官方模板版权归《国防科技大学学报》编辑部所有，仅作版式对照使用。

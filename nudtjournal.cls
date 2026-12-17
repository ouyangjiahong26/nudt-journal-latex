\NeedsTeXFormat{LaTeX2e}
\ProvidesClass{nudtjournal}[2026/12/17 v1.0 NUDT Journal LaTeX template]

\PassOptionsToClass{\CurrentOption}{ctexart}
\DeclareOption*{\PassOptionsToClass{\CurrentOption}{ctexart}}
\ProcessOptions\relax
\LoadClass[a4paper,zihao=5,fontset=none,twocolumn]{ctexart}

\RequirePackage{fontspec}
\RequirePackage{amsmath}
\RequirePackage{unicode-math}
\RequirePackage{geometry}
\RequirePackage{fancyhdr}
\RequirePackage{titlesec}
\RequirePackage{graphicx}
\RequirePackage{booktabs}
\RequirePackage{tabularx}
\RequirePackage{array}
\RequirePackage{multirow}
\RequirePackage{xcolor}
\RequirePackage{enumitem}
\RequirePackage{stfloats}
\RequirePackage{eso-pic}
\RequirePackage[hidelinks]{hyperref}
% 参考文献引用：按编号排序，连续三篇及以上用连接号“–”压缩为范围，逗号分隔不加空格。
\RequirePackage[sort,compress,nospace,noadjust]{cite}
\ExplSyntaxOn
\cs_new_eq:NN \nudtciteoriginal \cite
\NewDocumentCommand{\nudtcite}{o m}
  {
    \clist_set:Nn \l_tmpa_clist {#2}
    \clist_remove_duplicates:N \l_tmpa_clist
    \IfNoValueTF {#1}
      { \nudtciteoriginal { \clist_use:Nn \l_tmpa_clist {,} } }
      { \nudtciteoriginal [#1] { \clist_use:Nn \l_tmpa_clist {,} } }
  }
\ExplSyntaxOff
\let\cite\nudtcite

% 字体：本机存在 Windows 字体时优先使用，缺失时回退到 TeX Live 自带的 Fandol 与 Termes。
\IfFontExistsTF{Times New Roman}{%
  \setmainfont{Times New Roman}%
}{%
  \setmainfont{TeX Gyre Termes}%
}
\IfFontExistsTF{SimSun}{%
  \setCJKmainfont{SimSun}[AutoFakeBold=2.5]%
  \newCJKfontfamily\songti{SimSun}[AutoFakeBold=2.5]%
}{%
  \setCJKmainfont{FandolSong-Regular.otf}[BoldFont=FandolSong-Bold.otf]%
  \newCJKfontfamily\songti{FandolSong-Regular.otf}[BoldFont=FandolSong-Bold.otf]%
}
\IfFontExistsTF{SimHei}{%
  \setCJKsansfont{SimHei}[AutoFakeBold=2.5]%
  \newCJKfontfamily\heiti{SimHei}[AutoFakeBold=2.5]%
}{%
  \setCJKsansfont{FandolHei-Regular.otf}[BoldFont=FandolHei-Bold.otf]%
  \newCJKfontfamily\heiti{FandolHei-Regular.otf}[BoldFont=FandolHei-Bold.otf]%
}
\IfFontExistsTF{KaiTi}{%
  \setCJKmonofont{KaiTi}[AutoFakeBold=2.5]%
  \newCJKfontfamily\kaishu{KaiTi}[AutoFakeBold=2.5]%
  \newCJKfontfamily\kaiti{KaiTi}[AutoFakeBold=2.5]%
}{%
  \setCJKmonofont{FandolKai-Regular.otf}%
  \newCJKfontfamily\kaishu{FandolKai-Regular.otf}%
  \newCJKfontfamily\kaiti{FandolKai-Regular.otf}%
}
\IfFontExistsTF{STIX Two Math}{%
  \setmathfont{STIX Two Math}%
}{%
  \IfFontExistsTF{XITS Math}{%
    \setmathfont{XITS Math}%
  }{%
    \setmathfont{Latin Modern Math}%
  }%
}

% 页面：A4，四边 2.5 cm，双栏，栏间距 0.74 cm。
\geometry{
  a4paper,
  left=2.5cm,
  right=2.5cm,
  top=2.5cm,
  bottom=2.5cm,
  columnsep=0.74cm,
  headheight=24pt,
  headsep=4pt,
  footskip=21pt,
}

% 页眉与页码：页眉两行，下方一条细线；页码居中。
\newcommand{\nudt@header}{%
  \begin{minipage}{\textwidth}
    \centering
    \fontsize{9pt}{9.6pt}\selectfont
    \songti 国防科技大学学报\par
    \rmfamily JOURNAL OF NATIONAL UNIVERSITY OF DEFENSE TECHNOLOGY\par
    \vspace{1pt}
    \hrule height 0.75pt
  \end{minipage}%
}
\pagestyle{fancy}
\fancyhf{}
\fancyhead[C]{\nudt@header}
\fancyfoot[C]{\fontsize{9pt}{10.8pt}\selectfont\thepage}
\fancypagestyle{nudtfirst}{%
  \fancyhf{}%
  \fancyhead[C]{\nudt@header}%
  \fancyfoot[C]{}%
  \renewcommand{\headrulewidth}{0pt}%
  \renewcommand{\footrulewidth}{0pt}%
}
\renewcommand{\headrulewidth}{0pt}
\renewcommand{\footrulewidth}{0pt}

% 正文：五号，宋体与 Times New Roman，单倍行距按模板网格 15.2 pt 排。
\AtBeginDocument{%
  \linespread{1}\selectfont
  \renewcommand{\normalsize}{\fontsize{10.5pt}{15.2pt}\selectfont}%
  \normalsize
  \setlength{\parindent}{2em}%
  \setlength{\parskip}{0pt}%
  \setlength{\columnsep}{0.74cm}%
  \setcounter{secnumdepth}{4}%
}

% 题名区与稿件信息。
\gdef\nudt@doi{}
\gdef\nudt@title{}
\gdef\nudt@author{}
\gdef\nudt@affiliation{}
\gdef\nudt@abstract{}
\gdef\nudt@keywords{}
\gdef\nudt@clc{}
\gdef\nudt@documentcode{A}
\gdef\nudt@articlenumber{}
\gdef\nudt@received{}
\gdef\nudt@fund{}
\gdef\nudt@firstauthor{}
\gdef\nudt@corresponding{}
\gdef\nudt@citation{}
\gdef\nudt@citationen{}
\gdef\nudt@englishtitle{}
\gdef\nudt@englishauthor{}
\gdef\nudt@englishaffiliation{}
\gdef\nudt@englishkeywords{}
\gdef\nudt@engabstract{}

\newcommand{\doi}[1]{\gdef\nudt@doi{#1}}
\renewcommand{\title}[1]{\gdef\nudt@title{#1}}
\renewcommand{\author}[1]{\gdef\nudt@author{#1}}
\newcommand{\affiliation}[1]{\gdef\nudt@affiliation{#1}}
\newcommand{\keywords}[1]{\gdef\nudt@keywords{#1}}
\newcommand{\clc}[1]{\gdef\nudt@clc{#1}}
\newcommand{\documentcode}[1]{\gdef\nudt@documentcode{#1}}
\newcommand{\articlenumber}[1]{\gdef\nudt@articlenumber{#1}}
\newcommand{\received}[1]{\gdef\nudt@received{#1}}
\newcommand{\fund}[1]{\gdef\nudt@fund{#1}}
\newcommand{\firstauthor}[1]{\gdef\nudt@firstauthor{#1}}
\newcommand{\correspondingauthor}[1]{\gdef\nudt@corresponding{#1}}
\renewcommand{\citation}[1]{\gdef\nudt@citation{#1}}
\newcommand{\citationen}[1]{\gdef\nudt@citationen{#1}}
\newcommand{\englishtitle}[1]{\gdef\nudt@englishtitle{#1}}
\newcommand{\englishauthor}[1]{\gdef\nudt@englishauthor{#1}}
\newcommand{\englishaffiliation}[1]{\gdef\nudt@englishaffiliation{#1}}
\newcommand{\englishkeywords}[1]{\gdef\nudt@englishkeywords{#1}}

\RenewDocumentEnvironment{abstract}{+b}{%
  \long\gdef\nudt@abstract{#1}%
}{}
\NewDocumentEnvironment{englishabstract}{+b}{%
  \long\gdef\nudt@engabstract{#1}%
}{}

% 作者信息与引用格式：首页底部全宽脚注块，压缩首页两栏高度后叠加到页底。
\newsavebox{\nudt@fnbox}
\newlength{\nudt@fnheight}
\newcommand{\nudt@authorinfotext}{%
  \fontsize{9pt}{13.5pt}\selectfont
  \setlength{\parindent}{0pt}%
  \noindent\rule{144pt}{0.5pt}\par\vspace{4pt}%
  \ifx\nudt@received\@empty\else
    \textbf{*收稿日期：}\nudt@received\par
  \fi
  \ifx\nudt@fund\@empty\else
    \textbf{基金项目：}\nudt@fund\par
  \fi
  \ifx\nudt@firstauthor\@empty\else
    \textbf{第一作者：}\nudt@firstauthor\par
  \fi
  \ifx\nudt@corresponding\@empty\else
    \textbf{*通信作者：}\nudt@corresponding\par
  \fi
  \ifx\nudt@citation\@empty\else
    \textbf{引用格式：}\nudt@citation\par
  \fi
  \ifx\nudt@citationen\@empty\else
    \textbf{Citation: }\nudt@citationen\par
  \fi
}
\newcommand{\nudt@build@authorfootnote}{%
  \sbox{\nudt@fnbox}{%
    \begin{minipage}[b]{\textwidth}
    \nudt@authorinfotext
    \end{minipage}%
  }%
  \setlength{\nudt@fnheight}{\dimexpr\ht\nudt@fnbox+\dp\nudt@fnbox\relax}%
}
\newcommand{\nudt@frontmatter}{%
  \fontsize{10.5pt}{15.2pt}\selectfont
  \ifx\nudt@doi\@empty\else
    {\noindent\bfseries doi: \nudt@doi\par}%
    \vspace{0.6em}%
  \fi
  {\centering
    {\heiti\fontsize{16pt}{19.2pt}\selectfont \nudt@title\par}%
    \ifx\nudt@author\@empty\else
      \vspace{0.7em}%
      {\songti\fontsize{12pt}{15.2pt}\selectfont \nudt@author\par}%
    \fi
    \ifx\nudt@affiliation\@empty\else
      \vspace{0.35em}%
      {\songti\fontsize{9pt}{15.2pt}\selectfont \nudt@affiliation\par}%
    \fi
  \par}
  \vspace{0.25em}%
  \begingroup
    \fontsize{9pt}{15.2pt}\selectfont
    \setlength{\parindent}{21pt}%
    \ifx\nudt@abstract\@empty\else
      \indent{\heiti 摘\quad 要：}\nudt@abstract\par
    \fi
    \ifx\nudt@keywords\@empty\else
      \indent{\heiti 关键词：}\nudt@keywords\par
    \fi
    \noindent\indent{\heiti 中图分类号：}\nudt@clc
    \hspace{1.5em}{\heiti 文献标志码：}\nudt@documentcode
    \hspace{1.5em}{\heiti 文章编号：}\nudt@articlenumber\par
  \endgroup
  \vspace{32pt}%
}

\renewcommand{\maketitle}{%
  \nudt@build@authorfootnote
  \twocolumn[\nudt@frontmatter]%
  \global\advance\@colht by -\nudt@fnheight
  \global\advance\@colht by -8pt
  \global\advance\@colroom by -\nudt@fnheight
  \global\advance\@colroom by -8pt
  \global\advance\vsize by -\nudt@fnheight
  \global\advance\vsize by -8pt
  \edef\nudt@fny{\strip@pt\dimexpr70.866pt+\dp\nudt@fnbox\relax}%
  \edef\nudt@firstpage{\thepage}%
  \AddToShipoutPictureFG*{%
    \put(70.866,\nudt@fny){\usebox{\nudt@fnbox}}%
    \put(297.64,49.87){\makebox[0pt][c]{\fontsize{9pt}{10.8pt}\selectfont\nudt@firstpage}}%
  }%
  \thispagestyle{nudtfirst}%
  \fontsize{10.5pt}{15.2pt}\selectfont
}

% 标题：一级小四黑体，二级五号黑体，三级五号楷体，四级与正文同。
\titleformat{\section}{\heiti\fontsize{12pt}{15.2pt}\selectfont}{\thesection}{0.8em}{}
\titlespacing*{\section}{0pt}{7.6pt}{7.6pt}
\titleformat{\subsection}{\heiti\fontsize{10.5pt}{15.2pt}\selectfont}{\thesubsection}{0.8em}{}
\titlespacing*{\subsection}{0pt}{7.6pt}{7.6pt}
\titleformat{\subsubsection}{\kaishu\fontsize{10.5pt}{15.2pt}\selectfont}{\thesubsubsection}{0.8em}{}
\titlespacing*{\subsubsection}{0pt}{7.6pt}{7.6pt}
\renewcommand{\theparagraph}{（\arabic{paragraph}）}
\titleformat{\paragraph}[block]{\songti\fontsize{10.5pt}{15.2pt}\selectfont}{\hspace*{2em}\theparagraph}{0.5em}{}
\titlespacing*{\paragraph}{0pt}{0pt}{0pt}

% 定理与证明。
\newcounter{theorem}
\renewcommand{\thetheorem}{\arabic{theorem}}
\newenvironment{theorem}[1][]{%
  \par\refstepcounter{theorem}%
  \noindent\hspace*{2em}{\xeCJKsetup{CJKecglue={}}\bfseries 定理\thetheorem}%
  \ifx&#1&\else（#1）\fi
  \hspace{0.5em}\ignorespaces
}{\par}
\newenvironment{proof}[1][证明]{%
  \par\noindent\hspace*{2em}#1：\ignorespaces
}{%
  \par\noindent\hfill{\fontsize{10.5pt}{15.2pt}\selectfont\symbol{"25A1}}\par
}

% 图题与表题：中英文两行，小五，居中。图题宋体，表题黑体。
\newcommand{\nudt@figcaption}[2]{%
  \par\vspace{3pt}%
  \refstepcounter{figure}%
  \begin{center}
    \fontsize{9pt}{11.5pt}\selectfont
    {\xeCJKsetup{CJKecglue={}}\songti 图\thefigure}\quad #1\par
    \rmfamily Fig.\thefigure\quad #2\par
  \end{center}%
}
\newcommand{\nudt@tabcaption}[2]{%
  \refstepcounter{table}%
  \begin{center}
    \fontsize{9pt}{11.5pt}\selectfont
    \heiti 表\,\thetable\quad #1\par
    \rmfamily Tab.\thetable\quad #2\par
  \end{center}%
  \vspace{2pt}%
}
\let\nudt@origfigure\figure
\let\nudt@endorigfigure\endfigure
\RenewDocumentEnvironment{figure}{O{htbp}}{%
  \nudt@origfigure[#1]%
  \centering
  \def\caption{\nudt@figcaption}%
}{%
  \nudt@endorigfigure
}
\let\nudt@origtable\table
\let\nudt@endorigtable\endtable
\RenewDocumentEnvironment{table}{O{htbp}}{%
  \nudt@origtable[#1]%
  \centering
  \fontsize{9pt}{11.5pt}\selectfont
  \renewcommand{\arraystretch}{1.2}%
  \def\caption{\nudt@tabcaption}%
}{%
  \nudt@endorigtable
}

% 算法：三线表，上下粗线，输入输出与正文之间细线。
\newcounter{algorithm}
\renewcommand{\thealgorithm}{\arabic{algorithm}}
\newcommand{\nudtalgomid}{%
  \par\vspace{2pt}\noindent\rule{\linewidth}{0.5pt}\par\vspace{2pt}%
}
\NewDocumentEnvironment{nudtalgorithm}{m m +b}{%
  \par\vspace{4pt}%
  \refstepcounter{algorithm}%
  \noindent\begin{minipage}{\columnwidth}
  \setlength{\parindent}{0pt}%
  \centering
  \fontsize{9pt}{11.5pt}\selectfont
  {\xeCJKsetup{CJKecglue={}}\heiti 算法\thealgorithm}\quad #1\par
  {\rmfamily Alg.\thealgorithm\quad #2\par}
  \vspace{2pt}%
  \raggedright
  \noindent\rule{\linewidth}{1.5pt}\par
  \vspace{1pt}%
  #3%
  \par\vspace{1pt}\noindent\rule{\linewidth}{1.5pt}\par
  \end{minipage}\par\vspace{4pt}%
}{}

% 参考文献：章节标题不编号，条目小五，悬挂缩进，可附英文著录。
\renewcommand{\refname}{参考文献（References）}
\newcommand{\bibtrans}[1]{\par\noindent #1}
\renewenvironment{thebibliography}[1]{%
  \section*{\refname}%
  \begingroup
  \fontsize{9pt}{12.15pt}\selectfont
  \setlength{\parindent}{0pt}%
  \list{\@biblabel{\@arabic\c@enumiv}}%
    {\settowidth{\labelwidth}{\@biblabel{#1}}%
     \setlength{\labelsep}{3pt}%
     \setlength{\leftmargin}{\labelwidth}%
     \addtolength{\leftmargin}{\labelsep}%
     \setlength{\itemindent}{0pt}%
     \setlength{\listparindent}{0pt}%
     \setlength{\parsep}{0pt}%
     \setlength{\itemsep}{0pt}%
     \setlength{\topsep}{2pt}%
     \usecounter{enumiv}%
     \let\p@enumiv\@empty
     \renewcommand{\theenumiv}{\@arabic\c@enumiv}}%
  \sloppy
  \clubpenalty4000 \@clubpenalty \clubpenalty \widowpenalty4000%
}{%
  \endlist
  \endgroup
}

% 上标引用与正文中提及文献序号。
\newcommand{\upcite}[1]{\textsuperscript{\cite{#1}}}

% 英文长摘要条目。
\newcommand{\ea}[2]{\par\noindent{\bfseries #1}\quad #2\par}

% 文档末尾输出英文长摘要，单栏起新页。
\newcommand{\nudt@printenglishabstract}{%
  \clearpage
  \onecolumn
  \linespread{1}\selectfont
  \fontsize{9pt}{15.2pt}\selectfont
  \setlength{\parindent}{0pt}%
  \begin{center}
    \ifx\nudt@englishtitle\@empty\else
      {\fontsize{16pt}{19.2pt}\selectfont\bfseries \nudt@englishtitle\par}
    \fi
    \ifx\nudt@englishauthor\@empty\else
      \vspace{0.9em}%
      {\fontsize{12pt}{15.2pt}\selectfont \nudt@englishauthor\par}
    \fi
    \ifx\nudt@englishaffiliation\@empty\else
      \vspace{0.45em}%
      {\fontsize{9pt}{12pt}\selectfont \nudt@englishaffiliation\par}
    \fi
  \end{center}
  \vspace{0.6em}%
  {\bfseries Abstract\par}
  \vspace{0.3em}%
  \nudt@engabstract
  \ifx\nudt@englishkeywords\@empty\else
    \par\vspace{0.3em}%
    {\bfseries Keywords: }\nudt@englishkeywords\par
  \fi
}
\AtEndDocument{%
  \ifx\nudt@engabstract\@empty\else
    \nudt@printenglishabstract
  \fi
}

\endinput

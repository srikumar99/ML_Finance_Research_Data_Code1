%% ============================================================
%%  sn-scireplike.cls  –  Faithful Springer Nature / Scientific
%%  Reports  layout built from standard TeX Live packages.
%%  Matches: single-column body, Times/Helvetica typefaces,
%%  coloured section rules, compact author block, SN-style
%%  references and captions.
%% ============================================================
\NeedsTeXFormat{LaTeX2e}[2020/02/02]
\ProvidesClass{sn-scireplike}[2025/03/03 SN Scientific Reports style]

%% ---- base class ----
\DeclareOption*{\PassOptionsToClass{\CurrentOption}{article}}
\ProcessOptions\relax
\LoadClass[10pt,a4paper,onecolumn]{article}

%% ---- page geometry (SN uses ~17.8cm text width) ----
\RequirePackage[a4paper,
  top=2.54cm, bottom=2.54cm,
  left=2.2cm,  right=2.2cm,
  headsep=0.6cm, footskip=1.0cm]{geometry}

%% ---- fonts (Times for body, Helvetica for sans) ----
\RequirePackage{mathptmx}
\RequirePackage[scaled=0.92]{helvet}
\RequirePackage[T1]{fontenc}
\RequirePackage[utf8]{inputenc}
\RequirePackage{microtype}
\RequirePackage{textcomp}

%% ---- colour ----
\RequirePackage[dvipsnames,svgnames,x11names]{xcolor}
\definecolor{snblue}{RGB}{0,113,188}      % Springer Nature brand blue
\definecolor{sngrey}{RGB}{88,88,90}       % SN rule grey
\definecolor{snlightblue}{RGB}{210,232,245}
\definecolor{sngreen}{RGB}{0,153,68}
\definecolor{snred}{RGB}{204,0,0}

%% ---- spacing ----
\RequirePackage{setspace}
\setstretch{1.15}
\setlength{\parskip}{4pt}
\setlength{\parindent}{0pt}

%% ---- headers / footers ----
\RequirePackage{fancyhdr}
\pagestyle{fancy}
\fancyhf{}
\renewcommand{\headrulewidth}{0.4pt}
\fancyhead[L]{\footnotesize\textsf{\color{sngrey}\@shorttitle}}
\fancyhead[R]{\footnotesize\textsf{\color{sngrey}Scientific Reports}}
\fancyfoot[C]{\footnotesize\thepage}
\fancypagestyle{plain}{\fancyhf{}\fancyfoot[C]{\footnotesize\thepage}
  \renewcommand{\headrulewidth}{0pt}}

%% ---- section formatting ----
\RequirePackage{titlesec}
\titleformat{\section}
  {\large\bfseries\sffamily\color{snblue}}
  {}
  {0pt}
  {\thesection\quad}
  [\vspace{-2pt}\color{snblue}\rule{\linewidth}{0.8pt}\vspace{2pt}]
\titlespacing{\section}{0pt}{14pt}{6pt}

\titleformat{\subsection}
  {\normalsize\bfseries\sffamily\color{sngrey}}
  {\thesubsection}
  {0.5em}
  {}
\titlespacing{\subsection}{0pt}{10pt}{4pt}

\titleformat{\subsubsection}
  {\normalsize\itshape\sffamily}
  {\thesubsubsection}
  {0.5em}
  {}
\titlespacing{\subsubsection}{0pt}{8pt}{2pt}

%% ---- captions ----
\RequirePackage{caption}
\captionsetup{
  labelfont={bf,sf,small,color=snblue},
  textfont={small,it},
  labelsep=period,
  skip=4pt
}

%% ---- tables ----
\RequirePackage{booktabs}
\RequirePackage{array}
\RequirePackage{multirow}
\RequirePackage{tabularx}
\renewcommand{\arraystretch}{1.25}

%% ---- figures / floats ----
\RequirePackage{graphicx}
\RequirePackage{float}
\RequirePackage{dblfloatfix}

%% ---- maths ----
\RequirePackage{amsmath,amssymb,amsfonts,mathtools,bm}

%% ---- algorithm ----
\RequirePackage{algorithm}
\RequirePackage{algpseudocode}

%% ---- lists ----
\RequirePackage{enumitem}
\setlist{itemsep=2pt,parsep=0pt,topsep=4pt}

%% ---- references ----
\RequirePackage[numbers,sort&compress,square]{natbib}
\bibliographystyle{sn-basic}  % will fall back to unsrt
\setlength{\bibsep}{3pt}

%% ---- hyperref ----
\RequirePackage[colorlinks=true,
  linkcolor=snblue, citecolor=snblue, urlcolor=snblue,
  pdftitle={ML in Finance}, pdfauthor={Hartwell et al.}]{hyperref}
\RequirePackage{cleveref}

%% ---- tikz / pgfplots ----
\RequirePackage{tikz}
\RequirePackage{pgfplots}
\pgfplotsset{compat=1.18}
\usetikzlibrary{shapes.geometric,arrows.meta,positioning,
                calc,backgrounds,fit,shadows.blur,
                decorations.pathreplacing}

%% ── Custom title commands ───────────────────────────────────────────────
\newcommand{\shorttitle}[1]{\def\@shorttitle{#1}}
\newcommand{\corrauthor}[1]{\def\@corrauthor{#1}}
\newcommand{\received}[1]{\def\@received{#1}}
\newcommand{\accepted}[1]{\def\@accepted{#1}}
\newcommand{\published}[1]{\def\@published{#1}}
\newcommand{\doinumber}[1]{\def\@doinumber{#1}}
\newcommand{\articletype}[1]{\def\@articletype{#1}}

\def\@shorttitle{Hartwell et al.}
\def\@corrauthor{}
\def\@received{}\def\@accepted{}\def\@published{}
\def\@doinumber{10.1038/s41598-2025-xxxxx}
\def\@articletype{Article}

%% ── Title page ──────────────────────────────────────────────────────────
\renewcommand{\maketitle}{%
  % Top rule bar
  \noindent\color{snblue}\rule{\linewidth}{3pt}\color{black}\\[2pt]
  % Article type badge
  \noindent\colorbox{snblue}{\textsf{\footnotesize\bfseries\color{white}%
    \MakeUppercase{\@articletype}}}\hfill
  {\footnotesize\textsf{\color{sngrey}
    \textbf{OPEN} \large$\circledcirc$ \normalsize ACCESS}}\par
  \vspace{8pt}
  % Title
  {\LARGE\bfseries\sffamily\color{black}\@title\par}
  \vspace{10pt}
  % Authors
  {\normalsize\@author\par}
  \vspace{8pt}
  % Dates bar
  \noindent\colorbox{snlightblue}{\parbox{\dimexpr\linewidth-2\fboxsep}{%
    \footnotesize\textsf{%
      \textbf{Received:} \@received\quad
      \textbf{Accepted:} \@accepted\quad
      \textbf{Published:} \@published\quad
      \textbf{DOI:} \href{https://doi.org/\@doinumber}{\@doinumber}}}}
  \vspace{4pt}
  \noindent\color{snblue}\rule{\linewidth}{1.2pt}\color{black}
  \vspace{6pt}
}

%% ── Abstract environment ────────────────────────────────────────────────
\renewenvironment{abstract}{%
  \noindent\colorbox{snlightblue}{\parbox{\dimexpr\linewidth-2\fboxsep}{%
    \vspace{4pt}
    \noindent{\bfseries\sffamily\color{snblue}Abstract}\par\vspace{3pt}
    \small\ignorespaces
}{%
    \vspace{4pt}
  }}\par\vspace{8pt}
}

%% ── Keywords ────────────────────────────────────────────────────────────
\newcommand{\keywords}[1]{%
  \noindent\small\textbf{\textsf{Keywords:}}\quad\textit{#1}\par
  \vspace{6pt}
  \noindent\color{sngrey}\rule{\linewidth}{0.4pt}\color{black}
  \vspace{8pt}
}

%% ── Affiliation block ───────────────────────────────────────────────────
\newcounter{affil}
\newcommand{\affiliation}[2][]{%
  \stepcounter{affil}%
  \par\noindent{\footnotesize$^{\arabic{affil}}$\,#2}%
}
\newcommand{\corrmail}[1]{%
  \par\noindent{\footnotesize%
    \textsf{\color{snblue}$\star$~Correspondence:}\; \texttt{#1}}%
}

%% ── Acknowledgements / Data Availability / Ethics environments ─────────
\newenvironment{acknowledgements}{%
  \section*{Acknowledgements}}{} 
\newenvironment{dataavailability}{%
  \section*{Data Availability Statement}}{} 
\newenvironment{ethics}{%
  \section*{Ethics Declarations}}{} 

\endinput

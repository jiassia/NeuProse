/** 本地维护的离线 LaTeX 补全词表。 */
export const LATEX_VOCABULARY_VERSION = 2

const words = (text: string): readonly string[] => Object.freeze(text.trim().split(/\s+/))

export const LATEX_COMMANDS = words(`
  documentclass usepackage RequirePackage PassOptionsToPackage begin end input include includeonly
  subfile includegraphics graphicspath DeclareGraphicsExtensions bibliography bibliographystyle
  addbibresource printbibliography title author date maketitle thanks tableofcontents listoffigures
  listoftables appendix part chapter section subsection subsubsection paragraph subparagraph
  addcontentsline markboth markright label ref eqref pageref autoref nameref cref Cref vref
  cite citep citet citealt citealp parencite textcite autocite footcite nocite caption captionof
  subcaption centering raggedright raggedleft item footnote footnotemark footnotetext marginpar
  emph textbf textit textsl textsc textsf texttt textrm textnormal textup underline uline sout
  strong bfseries mdseries itshape upshape slshape scshape rmfamily sffamily ttfamily normalfont
  tiny scriptsize footnotesize small normalsize large Large LARGE huge Huge fontsize selectfont
  color textcolor colorbox fcolorbox definecolor href url hyperref hypersetup phantomsection
  newcommand renewcommand providecommand DeclareRobustCommand DeclareMathOperator NewDocumentCommand
  RenewDocumentCommand def gdef edef xdef newenvironment renewenvironment NewDocumentEnvironment
  newtheorem theoremstyle newcounter setcounter addtocounter stepcounter refstepcounter value
  setlength addtolength newlength hspace vspace hfill vfill hphantom vphantom phantom rule raisebox
  makebox parbox mbox fbox framebox linewidth textwidth textheight columnwidth indent noindent
  newline linebreak pagebreak nopagebreak newpage clearpage cleardoublepage par bigskip medskip
  smallskip stretch fill verb lstinline lstinputlisting inputminted topRule topRuleWidth toprule
  midrule bottomrule cmidrule hline cline multicolumn multirow arraystretch addlinespace infty
  text mathrm mathbf mathcal mathbb mathfrak mathsf mathtt operatorname dfrac tfrac frac binom
  sqrt sum prod int iint iiint oint lim max min sin cos tan log ln exp det gcd mod pmod
  left right middle big Big bigg Bigg overline underline vec hat widehat tilde widetilde bar dot
  ddot partial nabla forall exists neg land lor neq leq geq approx equiv sim subset subseteq
  supset supseteq in notin cup cap emptyset to mapsto rightarrow leftarrow leftrightarrow
  Rightarrow Leftarrow Leftrightarrow times cdot pm mp ldots cdots vdots ddots dots quad qquad
  alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa lambda mu nu xi
  pi varpi rho varrho sigma varsigma tau upsilon phi varphi chi psi omega Gamma Delta Theta
  Lambda Xi Pi Sigma Upsilon Phi Psi Omega
`)

export const LATEX_ENVIRONMENTS = words(`
  document abstract titlepage center flushleft flushright quote quotation verse itemize enumerate
  description figure figure* table table* tabular tabular* tabularx longtable minipage multicolumn
  multicols columns column equation equation* align align* alignat alignat* aligned gather gather*
  gathered multline multline* split flalign flalign* math displaymath cases matrix pmatrix bmatrix
  Bmatrix vmatrix Vmatrix smallmatrix array theorem lemma corollary proposition definition proof
  example remark beamer frame block alertblock tikzpicture verbatim verbatim* Verbatim lstlisting
  minted comment subfigure subtable landscape sidewaysfigure algorithm algorithmic
`)

export const LATEX_PACKAGES = words(`
  amsmath amssymb amsthm amsfonts mathtools bm cancel dsfont mathrsfs graphicx xcolor color hyperref
  cleveref url geometry fancyhdr titlesec setspace microtype fontenc inputenc fontspec unicode-math
  lmodern babel polyglossia xeCJK ctex booktabs array longtable tabularx multirow siunitx caption
  subcaption float wrapfig rotating enumitem multicol parskip biblatex natbib csquotes makeidx
  imakeidx glossaries acronyms tocloft pdfpages listings minted fancyvrb verbatim comment tikz
  pgfplots xparse etoolbox xifthen xspace iftex subfiles import standalone textcomp ulem algorithm
  algpseudocode tcolorbox xargs adjustbox changepage ragged2e todonotes
`)

export const LATEX_CITE_COMMANDS = new Set(
  words(`
  cite citep citet citealt citealp Cite Citet Citep parencite Parencite textcite Textcite autocite
  Autocite footcite footcitetext nocite smartcite Smartcite supercite fullcite footfullcite citeauthor
  citetitle citeyear citeyearpar
`),
)
export const LATEX_REF_COMMANDS = new Set(
  words('ref eqref pageref autoref nameref cref Cref vref Vref cpageref Cpageref'),
)
export const LATEX_VERBATIM_ENVIRONMENTS = new Set(
  words('verbatim verbatim* Verbatim lstlisting minted comment'),
)
export const LATEX_SECTION_LEVELS: Readonly<Record<string, number>> = Object.freeze({
  part: 0,
  chapter: 1,
  section: 2,
  subsection: 3,
  subsubsection: 4,
  paragraph: 5,
  subparagraph: 6,
})

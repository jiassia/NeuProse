export const LATEX_SYMBOLS = [
  { category: 'greek', entries: [
    ['α', '\\alpha'], ['β', '\\beta'], ['γ', '\\gamma'], ['δ', '\\delta'], ['ε', '\\epsilon'], ['θ', '\\theta'], ['λ', '\\lambda'], ['μ', '\\mu'], ['π', '\\pi'], ['ρ', '\\rho'], ['σ', '\\sigma'], ['τ', '\\tau'], ['φ', '\\phi'], ['ω', '\\omega'], ['Γ', '\\Gamma'], ['Δ', '\\Delta'], ['Θ', '\\Theta'], ['Λ', '\\Lambda'], ['Π', '\\Pi'], ['Σ', '\\Sigma'], ['Φ', '\\Phi'], ['Ω', '\\Omega'],
  ] },
  { category: 'operators', entries: [
    ['∑', '\\sum'], ['∏', '\\prod'], ['∫', '\\int'], ['∮', '\\oint'], ['∂', '\\partial'], ['∇', '\\nabla'], ['√', '\\sqrt{}'], ['∞', '\\infty'], ['±', '\\pm'], ['×', '\\times'], ['·', '\\cdot'], ['÷', '\\div'],
  ] },
  { category: 'relations', entries: [
    ['≤', '\\leq'], ['≥', '\\geq'], ['≠', '\\neq'], ['≈', '\\approx'], ['≡', '\\equiv'], ['∝', '\\propto'], ['∈', '\\in'], ['∉', '\\notin'], ['⊂', '\\subset'], ['⊆', '\\subseteq'], ['∩', '\\cap'], ['∪', '\\cup'], ['∅', '\\emptyset'], ['∀', '\\forall'], ['∃', '\\exists'],
  ] },
  { category: 'arrows', entries: [
    ['→', '\\rightarrow'], ['←', '\\leftarrow'], ['↔', '\\leftrightarrow'], ['⇒', '\\Rightarrow'], ['⇔', '\\Leftrightarrow'], ['↦', '\\mapsto'], ['↑', '\\uparrow'], ['↓', '\\downarrow'],
  ] },
] as const

export type LatexSymbolCategory = typeof LATEX_SYMBOLS[number]['category']

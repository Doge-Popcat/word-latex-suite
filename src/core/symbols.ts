/** LaTeX macro names mapped to Unicode characters. */

export const SYMBOLS: Record<string, string> = {
  // Greek
  alpha: "α", beta: "β", gamma: "γ", Gamma: "Γ", delta: "δ", Delta: "Δ",
  epsilon: "ε", varepsilon: "ϵ", zeta: "ζ", eta: "η", theta: "θ", vartheta: "ϑ",
  Theta: "Θ", iota: "ι", kappa: "κ", lambda: "λ", Lambda: "Λ", mu: "μ", nu: "ν",
  xi: "ξ", Xi: "Ξ", omicron: "ο", pi: "π", Pi: "Π", rho: "ρ", varrho: "ϱ",
  sigma: "σ", Sigma: "Σ", tau: "τ", upsilon: "υ", Upsilon: "Υ", phi: "φ",
  varphi: "ϕ", Phi: "Φ", chi: "χ", psi: "ψ", Psi: "Ψ", omega: "ω", Omega: "Ω",

  // Big operators
  int: "∫", iint: "∬", iiint: "∭", oint: "∮", sum: "∑", prod: "∏", coprod: "∐",
  bigcup: "⋃", bigcap: "⋂", bigoplus: "⨁", bigotimes: "⨂",

  // Operators and relations
  cdot: "⋅", times: "×", pm: "±", mp: "∓", div: "÷", ast: "∗", star: "⋆",
  circ: "∘", bullet: "∙", oplus: "⊕", ominus: "⊖", otimes: "⊗", oslash: "⊘",
  odot: "⊙", leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠",
  equiv: "≡", sim: "∼", simeq: "≃", approx: "≈", propto: "∝", gg: "≫",
  ll: "≪", prec: "≺", succ: "≻", partial: "∂", nabla: "∇", infty: "∞",
  hbar: "ℏ", ell: "ℓ", forall: "∀", exists: "∃", nexists: "∄", neg: "¬",
  lnot: "¬", land: "∧", wedge: "∧", lor: "∨", vee: "∨", cap: "∩", cup: "∪",
  subset: "⊂", supset: "⊃", subseteq: "⊆", supseteq: "⊇", setminus: "∖",
  emptyset: "∅", varnothing: "∅", in: "∈", notin: "∉", ni: "∋",
  parallel: "∥", perp: "⊥", mid: "|", to: "→", rightarrow: "→",
  leftarrow: "←", Rightarrow: "⇒", implies: "⇒", Leftarrow: "⇐",
  impliedby: "⇐", leftrightarrow: "↔", Leftrightarrow: "⇔", iff: "⇔",
  mapsto: "↦", uparrow: "↑", downarrow: "↓", degree: "°", dots: "…",
  ldots: "…", cdots: "⋯", vdots: "⋮", ddots: "⋱", prime: "′", angle: "∠",
  triangle: "△", square: "□", dagger: "†", ddagger: "‡", therefore: "∴",
  because: "∵", langle: "⟨", rangle: "⟩", lvert: "|", rvert: "|",
  lVert: "‖", rVert: "‖", lceil: "⌈", rceil: "⌉", lfloor: "⌊",
  rfloor: "⌋", lbrace: "{", rbrace: "}", backslash: "\\", aleph: "ℵ",
  wp: "℘", Re: "ℜ", Im: "ℑ",
};

/** Functions rendered upright, e.g. \sin. */
export const FUNCTIONS = new Set([
  "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
  "sinh", "cosh", "tanh", "log", "ln", "exp", "det", "dim", "ker", "deg",
  "arg", "max", "min", "sup", "inf", "lim", "gcd", "Pr", "mod",
]);

export const NARY: Record<string, { chr: string; limLoc: "subSup" | "undOvr" }> = {
  int: { chr: "∫", limLoc: "subSup" },
  iint: { chr: "∬", limLoc: "subSup" },
  iiint: { chr: "∭", limLoc: "subSup" },
  oint: { chr: "∮", limLoc: "subSup" },
  sum: { chr: "∑", limLoc: "undOvr" },
  prod: { chr: "∏", limLoc: "undOvr" },
  coprod: { chr: "∐", limLoc: "undOvr" },
  bigcup: { chr: "⋃", limLoc: "undOvr" },
  bigcap: { chr: "⋂", limLoc: "undOvr" },
};

/** Accent macro -> combining character. */
export const ACCENTS: Record<string, string> = {
  hat: "\u0302",
  widehat: "\u0302",
  bar: "\u0304",
  overline: "\u0305",
  vec: "\u20d7",
  overrightarrow: "\u20d7",
  dot: "\u0307",
  ddot: "\u0308",
  tilde: "\u0303",
  widetilde: "\u0303",
  underline: "\u0332",
};

/** Delimiter macro -> character. */
export const DELIMS: Record<string, string> = {
  "{": "{",
  "}": "}",
  "|": "‖",
  langle: "⟨",
  rangle: "⟩",
  lvert: "|",
  rvert: "|",
  lVert: "‖",
  rVert: "‖",
  lfloor: "⌊",
  rfloor: "⌋",
  lceil: "⌈",
  rceil: "⌉",
  lbrace: "{",
  rbrace: "}",
  backslash: "\\",
};

/** Characters that cannot be used inside OMML text without escaping. */
export function escapeXml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** LaTeX AST used by the parser, the OMML writer and the HTML preview. */

export type MathStyle =
  | "text"
  | "upright"
  | "bold"
  | "double-struck"
  | "script"
  | "fraktur";

export type MathNode =
  | { type: "run"; text: string; style?: MathStyle; chem?: boolean }
  | { type: "group"; body: MathNode[] }
  | { type: "frac"; num: MathNode[]; den: MathNode[] }
  | { type: "rad"; deg?: MathNode[]; body: MathNode[] }
  | { type: "script"; base: MathNode[]; sub?: MathNode[]; sup?: MathNode[] }
  | {
      type: "nary";
      chr: string;
      sub?: MathNode[];
      sup?: MathNode[];
      body: MathNode[];
      limLoc: "subSup" | "undOvr";
    }
  | { type: "delim"; begin: string; end: string; body: MathNode[] }
  | { type: "acc"; chr: string; body: MathNode[] }
  | { type: "under"; body: MathNode[]; annotation: MathNode[]; brace?: boolean }
  | { type: "over"; body: MathNode[]; annotation: MathNode[]; brace?: boolean }
  | { type: "bar"; pos: "top" | "bot"; body: MathNode[] }
  | { type: "matrix"; rows: MathNode[][][]; begin: string; end: string }
  | { type: "func"; name: string; sub?: MathNode[]; body: MathNode[] }
  | { type: "rowbreak" }
  | { type: "cellsep" };


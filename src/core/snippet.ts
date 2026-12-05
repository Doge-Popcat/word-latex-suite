/**
 * LaTeX Suite snippet engine, extracted from the Obsidian plugin.
 *
 * The engine works on plain text + caret offset, which makes it usable in the
 * task pane (and unit-testable without Word).
 */

import { SYMBOLS } from "./symbols.js";

/** Command names that must not be re-expanded from their own tail. */
const KNOWN_COMMANDS = new Set(Object.keys(SYMBOLS).map((name) => name.toLowerCase()));

export interface SnippetDef {
  trigger: string | RegExp;
  replacement: string;
  options?: string;
  priority?: number;
  action?: "inline" | "display";
  description?: string;
}

export interface Tabstop {
  index: number;
  start: number;
  end: number;
}

export interface Expansion {
  /** Full text after expansion. */
  text: string;
  /** Caret offset after expansion (start of the first tabstop). */
  caret: number;
  /** Tabstops ordered by index, then by position. */
  tabstops: Tabstop[];
  /** Offset where the matched trigger started in the original text. */
  matchStart: number;
  /** Length of the matched trigger. */
  matchLength: number;
  action?: "inline" | "display";
  snippet: SnippetDef;
}

const MARK_START = "\uE000";
const MARK_END = "\uE001";

/** Sort snippets by priority (desc), preserving file order for ties. */
export function sortSnippets(defs: SnippetDef[]): SnippetDef[] {
  return defs
    .map((def, index) => ({ def, index }))
    .sort((a, b) => (b.def.priority ?? 0) - (a.def.priority ?? 0) || a.index - b.index)
    .map((entry) => entry.def);
}

function regexForSuffix(trigger: RegExp): RegExp {
  const flags = trigger.flags.replace(/[gy]/g, "");
  return new RegExp(`(?:${trigger.source})$`, flags);
}

interface Match {
  length: number;
  captures: string[];
}

function matchSnippet(def: SnippetDef, before: string): Match | null {
  if (def.trigger instanceof RegExp) {
    let re: RegExp;
    try {
      re = regexForSuffix(def.trigger);
    } catch {
      return null;
    }
    const m = re.exec(before);
    if (!m) return null;
    return { length: m[0].length, captures: m.slice(1).map((c) => c ?? "") };
  }

  const trigger = def.trigger;
  if (!trigger || before.length < trigger.length) return null;
  if (!before.endsWith(trigger)) return null;

  // Do not expand "oint" inside "\oint", "cdot" inside "\cdot", etc.
  if (before.length > trigger.length) {
    const prev = before[before.length - trigger.length - 1];
    if (prev === "\\" && !trigger.startsWith("\\")) return null;
  }
  return { length: trigger.length, captures: [] };
}

function applyCaptures(replacement: string, captures: string[]): string {
  return replacement.replace(/\[\[(\d+)\]\]/g, (_, digits: string) => {
    const index = Number.parseInt(digits, 10);
    return captures[index] ?? "";
  });
}

/**
 * Expand $0 / $1 / ${0:default}. The defaults are inserted immediately and
 * their ranges become tabstops.
 */
export function buildReplacement(
  replacement: string,
  captures: string[],
): { text: string; tabstops: Tabstop[] } {
  const withCaptures = applyCaptures(replacement, captures);
  let out = "";
  const tabstops: Tabstop[] = [];
  let i = 0;

  while (i < withCaptures.length) {
    const ch = withCaptures[i];
    if (ch === "\\" && withCaptures[i + 1] === "$") {
      out += "$";
      i += 2;
      continue;
    }
    if (ch === "$") {
      const next = withCaptures[i + 1];
      if (next === "{") {
        let j = i + 2;
        let digits = "";
        while (j < withCaptures.length && /\d/.test(withCaptures[j])) {
          digits += withCaptures[j];
          j++;
        }
        if (withCaptures[j] === ":") {
          j++;
          let dflt = "";
          while (j < withCaptures.length && withCaptures[j] !== "}") {
            if (withCaptures[j] === "\\" && (withCaptures[j + 1] === "$" || withCaptures[j + 1] === "}")) {
              dflt += withCaptures[j + 1];
              j += 2;
            } else {
              dflt += withCaptures[j];
              j++;
            }
          }
          if (withCaptures[j] === "}") j++;
          const index = Number.parseInt(digits || "0", 10);
          const start = out.length;
          out += dflt;
          tabstops.push({ index, start, end: out.length });
          i = j;
          continue;
        }
        if (withCaptures[j] === "}") {
          const index = Number.parseInt(digits || "0", 10);
          tabstops.push({ index, start: out.length, end: out.length });
          i = j + 1;
          continue;
        }
      } else if (next !== undefined && /\d/.test(next)) {
        const index = Number.parseInt(next, 10);
        tabstops.push({ index, start: out.length, end: out.length });
        i += 2;
        continue;
      }
    }
    out += ch;
    i++;
  }

  tabstops.sort((a, b) => a.index - b.index || a.start - b.start);
  return { text: out, tabstops };
}

/**
 * True when `start` sits inside a LaTeX control word, e.g. the "iint" inside
 * "\iiint" or the "oint" inside "\oint". Walking back over letters until a
 * backslash catches all of these.
 */
function insideMacro(text: string, start: number): boolean {
  let i = start - 1;
  while (i >= 0 && /[A-Za-z]/.test(text[i])) i--;
  return i >= 0 && text[i] === "\\";
}

/** Find and expand the snippet that ends at `caret`, if any. */
export function expandAtCaret(
  input: string,
  caret: number,
  defs: SnippetDef[],
): Expansion | null {
  const before = input.slice(0, caret);

  // Highest priority wins; among equal priorities the longest trigger wins
  // (so "iiint" is not swallowed by "iint").
  let best: { def: SnippetDef; match: Match } | null = null;
  for (const def of defs) {
    const match = matchSnippet(def, before);
    if (!match) continue;

    // Never re-expand a command from its own tail ("\oint" must not become
    // "\o\int", "\iiint" not "\i\iint"), but allow triggers that merely follow
    // another command ("\Gamma" + "inn" -> "\Gamma\int").
    const matchStart = caret - match.length;
    const backslash = matchStart > 0 ? before.lastIndexOf("\\", matchStart - 1) : -1;
    if (backslash >= 0) {
      const command = before.slice(backslash + 1, caret);
      if (/^[A-Za-z]+$/.test(command) && KNOWN_COMMANDS.has(command.toLowerCase())) continue;
    }

    if (
      !best ||
      (def.priority ?? 0) > (best.def.priority ?? 0) ||
      ((def.priority ?? 0) === (best.def.priority ?? 0) && match.length > best.match.length)
    ) {
      best = { def, match };
    }
  }
  if (!best) return null;

  const def = best.def;
  const match = best.match;
  const start = caret - match.length;
  const action = def.action;
  if (action) {
    const text = input.slice(0, start) + input.slice(caret);
    return {
      text,
      caret: start,
      tabstops: [],
      matchStart: start,
      matchLength: match.length,
      action,
      snippet: def,
    };
  }

  const { text: replacement, tabstops } = buildReplacement(def.replacement, match.captures);
  const text = input.slice(0, start) + replacement + input.slice(caret);
  const shifted = tabstops.map((t) => ({ ...t, start: t.start + start, end: t.end + start }));
  const caretOut = shifted.length ? shifted[0].start : start + replacement.length;
  return {
    text,
    caret: caretOut,
    tabstops: shifted,
    matchStart: start,
    matchLength: match.length,
    snippet: def,
  };
}

/** Move to the next (or previous) tabstop group. */
export function nextTabstop(
  tabstops: Tabstop[],
  currentIndex: number,
  backwards = false,
): { tabstop: Tabstop; index: number } | null {
  if (!tabstops.length) return null;
  const indices = [...new Set(tabstops.map((t) => t.index))].sort((a, b) => a - b);
  const at = indices.indexOf(currentIndex);

  let nextAt: number;
  if (at === -1) {
    nextAt = backwards ? indices.length - 1 : 0;
  } else {
    nextAt = backwards ? at - 1 : at + 1;
  }
  if (nextAt < 0 || nextAt >= indices.length) return null;

  const index = indices[nextAt];
  const tabstop = tabstops.find((t) => t.index === index)!;
  return { tabstop, index };
}

export function marker(index: number): string {
  return `${MARK_START}${index}${MARK_END}`;
}


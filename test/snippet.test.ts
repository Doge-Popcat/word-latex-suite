import { test } from "node:test";
import assert from "node:assert/strict";
import { DEFAULT_SNIPPETS } from "../src/core/default-snippets.js";
import { expandAtCaret, sortSnippets, nextTabstop, buildReplacement } from "../src/core/snippet.js";

const snippets = sortSnippets(DEFAULT_SNIPPETS);

function expand(input: string): ReturnType<typeof expandAtCaret> {
  return expandAtCaret(input, input.length, snippets);
}

test("default snippet table is loaded", () => {
  assert.ok(snippets.length > 100, `expected many snippets, got ${snippets.length}`);
});

test("greek shortcut @a", () => {
  const result = expand("@a");
  assert.ok(result);
  assert.equal(result!.text, "\\alpha");
});

test("display-math action dm", () => {
  const result = expand("dm");
  assert.ok(result);
  assert.equal(result!.action, "display");
  assert.equal(result!.text, "");
});

test("inline-math action mk", () => {
  const result = expand("mk");
  assert.ok(result);
  assert.equal(result!.action, "inline");
});

test("fraction snippet // creates tabstops for num, den and after-cursor", () => {
  const result = expand("//");
  assert.ok(result);
  assert.equal(result!.text, "\\frac{}{}");
  assert.equal(result!.tabstops.length, 3);
  const num = result!.tabstops.find((t) => t.index === 0)!;
  const den = result!.tabstops.find((t) => t.index === 1)!;
  assert.equal(result!.text.slice(num.start, num.end), "");
  assert.equal(result!.text.slice(den.start, den.end), "");
  assert.ok(num.start < den.start);
});

test("default tabstop text is inserted", () => {
  const result = expand("lim");
  assert.ok(result);
  assert.ok(result!.text.includes("n"));
  assert.ok(result!.tabstops.length >= 2);
});

test("tabstops can be navigated forward", () => {
  const result = expand("//");
  const first = result!.tabstops[0];
  const second = nextTabstop(result!.tabstops, first.index, false);
  assert.ok(second);
  assert.equal(second!.index, 1);
  const third = nextTabstop(result!.tabstops, second!.index, false);
  assert.ok(third);
  assert.equal(third!.index, 2);
  const after = nextTabstop(result!.tabstops, third!.index, false);
  assert.equal(after, null);
});

test("text before the trigger is preserved", () => {
  const input = "x + //";
  const result = expandAtCaret(input, input.length, snippets);
  assert.ok(result);
  assert.ok(result!.text.startsWith("x + \\frac{}{}"));
});

test("regex snippet with capture", () => {
  const input = "3rt";
  const result = expandAtCaret(input, input.length, snippets);
  assert.ok(result);
  assert.ok(result!.text.includes("\\sqrt[3]"), result!.text);
});

test("snippets do not fire when the trigger is not at the caret", () => {
  const result = expandAtCaret("// x", 4, snippets);
  assert.equal(result, null);
});

test("buildReplacement keeps defaults and records ranges", () => {
  const built = buildReplacement("\\int_{${0:0}}^{${1:1}} $2", []);
  assert.equal(built.text, "\\int_{0}^{1} ");
  assert.equal(built.tabstops.length, 3);
  assert.equal(built.text.slice(built.tabstops[0].start, built.tabstops[0].end), "0");
});

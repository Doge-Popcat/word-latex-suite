import { test } from "node:test";
import assert from "node:assert/strict";
import { parseLatex, toOmml, toOoxml, toHtml } from "../src/core/latex.js";

test("fraction produces m:f with num/den", () => {
  const xml = toOmml(parseLatex("\\frac{a}{b}"));
  assert.match(xml, /<m:f>/);
  assert.match(xml, /<m:num>.*a.*<\/m:num>/);
  assert.match(xml, /<m:den>.*b.*<\/m:den>/);
});

test("superscript and subscript", () => {
  assert.match(toOmml(parseLatex("x^{2}")), /<m:sSup>/);
  assert.match(toOmml(parseLatex("x_{i}")), /<m:sSub>/);
  assert.match(toOmml(parseLatex("x_{i}^{2}")), /<m:sSubSup>/);
});

test("sqrt and nth root", () => {
  assert.match(toOmml(parseLatex("\\sqrt{x}")), /<m:rad>/);
  assert.match(toOmml(parseLatex("\\sqrt[3]{x}")), /<m:deg>.*3.*<\/m:deg>/);
});

test("integral becomes nary with limits", () => {
  const xml = toOmml(parseLatex("\\int_{0}^{1} x \\, dx"));
  assert.match(xml, /<m:nary>/);
  assert.match(xml, /m:chr m:val="∫"/);
  assert.match(xml, /<m:sub>.*0.*<\/m:sub>/);
  assert.match(xml, /<m:sup>.*1.*<\/m:sup>/);
});

test("sum uses under-over limits", () => {
  const xml = toOmml(parseLatex("\\sum_{i=1}^{N} i"));
  assert.match(xml, /m:limLoc m:val="undOvr"/);
});

test("greek letters", () => {
  const xml = toOmml(parseLatex("\\alpha + \\beta"));
  assert.ok(xml.includes("α"));
  assert.ok(xml.includes("β"));
});

test("text mode is marked with m:nor", () => {
  const xml = toOmml(parseLatex("\\text{hello world}"));
  assert.match(xml, /<m:nor\/>/);
  assert.ok(xml.includes("hello world"));
});

test("matrix environment", () => {
  const xml = toOmml(parseLatex("\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"));
  assert.match(xml, /<m:m>/);
  assert.match(xml, /<m:mr>/);
  assert.match(xml, /m:begChr m:val="\("/);
});

test("left/right delimiters", () => {
  const xml = toOmml(parseLatex("\\left( \\frac{a}{b} \\right)"));
  assert.match(xml, /<m:d>/);
  assert.match(xml, /m:begChr m:val="\("/);
});

test("accents", () => {
  const xml = toOmml(parseLatex("\\hat{x} + \\vec{v}"));
  assert.match(xml, /<m:acc>/);
  assert.match(xml, /m:chr m:val="\u0302"/);
  assert.ok(xml.includes("\u20d7"));
});

test("upright operator", () => {
  const xml = toOmml(parseLatex("\\sin x"));
  assert.match(xml, /m:sty m:val="p"/);
});

test("ooxml wrapper has both namespaces", () => {
  const xml = toOoxml(parseLatex("x"), true);
  assert.match(xml, /xmlns:w="http:\/\/schemas.openxmlformats.org\/wordprocessingml\/2006\/main"/);
  assert.match(xml, /xmlns:m="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/math"/);
  assert.match(xml, /<m:oMathPara>/);
});

test("html preview renders fraction and scripts", () => {
  const html = toHtml(parseLatex("\\frac{a}{b} + x^{2}"));
  assert.match(html, /class="mf"/);
  assert.match(html, /<sup><span class="mr ">2<\/span><\/sup>/);
});

test("does not crash on malformed input", () => {
  assert.doesNotThrow(() => parseLatex("\\frac{a}{"));
  assert.doesNotThrow(() => parseLatex("{{{{"));
  assert.doesNotThrow(() => parseLatex("\\unknownmacro{x}"));
});

// Stanza shapes (Ashaar.js ":shape") and stanza numbers in the Word tables.
const assert = require("node:assert/strict");
const Ashaar = require("../src/vendor/ashaar.js");
const W = require("../src/taskpane/word-html.js");
const Adopt = require("../src/taskpane/table-adopt.js");
const Sep = require("../src/taskpane/separators.js");
const TabStop = require("../src/taskpane/word-tabstop.js");

const words = ["الف", "با", "تا", "ثا", "جيم", "حا", "خا", "دال", "ذال", "را", "زا", "سين", "شين", "صاد"];
const stanza = (n, from = 0) => words.slice(from, from + n).join("\n");

const tables = (xml) => xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) || [];
const rows = (t) => t.match(/<w:tr>[\s\S]*?<\/w:tr>/g) || [];
const cells = (r) => r.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || [];
const span = (c) => Number(/<w:gridSpan w:val="(\d+)"/.exec(c)[1]);
const text = (c) => (c.match(/<w:t [^>]*>([^<]*)/g) || []).map((t) => t.replace(/^[^>]*>/, "")).join("");
const grid = (t) => (t.match(/<w:gridCol /g) || []).length;
const render = (src, opts) => tables(W.renderForWordOoxml(src, opts, Ashaar, 9360));

// Rows: right and left stand a third of a misra apart, centred halfway between.
{
  const [t] = render(stanza(5), { shape: "rlc2", gapWidth: 4 });
  const got = rows(t).map((r) => cells(r).map(span));
  assert.deepEqual(got, [[4, 6, 6], [6, 6, 4], [5, 6, 5], [6, 4, 6]]);
  assert.equal(grid(t), 16, "the same 16 columns as an unshaped couplet");
}

// Every misra has one width, however long, and refrains are red.
{
  const [t] = render("الف با تا ثا جيم حا خا \\ دال\nذال", { shape: "2c%", gapWidth: 4 });
  const [pair, refrain] = rows(t).map(cells);
  assert.equal(span(pair[0]), span(pair[2]));
  assert.equal(span(refrain[1]), span(pair[0]));
  assert.ok(!pair[0].includes("A7352A") && refrain[1].includes("A7352A"));
}

// A shape is not stacked, and a wide gap still fits Word's 63 columns.
assert.equal(rows(render(stanza(2), { shape: "2", layoutMode: "stacked" })[0]).length, 1);
assert.ok(grid(render(stanza(2), { shape: "2", gapWidth: 20, numbers: "1" })[0]) <= 63);

// Without a shape or numbers the tables are what they were.
{
  const [t] = render("الف \\ با\nتا", { gapWidth: 4 });
  assert.equal(grid(t), 16);
  assert.deepEqual(rows(t).map((r) => cells(r).map(span)), [[cells(rows(t)[0]).map(span)[0], 4, cells(rows(t)[0]).map(span)[2]], [5, 6, 5]]);
}

// Numbers: beside the first row of each stanza, starting again in each poem.
{
  const ts = render(`${stanza(3)}\n\n${stanza(3, 3)}\n---\n${stanza(3, 6)}`, { shape: "2c", numbers: "9" });
  assert.deepEqual(ts.map((t) => text(cells(rows(t)[0])[0])), ["٩", "١٠", "٩"]);
  ts.forEach((t) => rows(t).forEach((r, i) => {
    const cs = cells(r);
    if (i) assert.equal(text(cs[0]), "");
    assert.equal(text(cs[cs.length - 1]), "");
    assert.equal(cs.reduce((n, c) => n + span(c), 0), grid(t));
  }));
}

// Patterns and geometry stay in step with the cells the renderer emits, and a
// poem read back from its cells and tag rebuilds the same tables.
const poems = [
  [`${stanza(6)}\n\n${stanza(6, 6)}`, { shape: "2rlc%", numbers: "3" }],
  [`${stanza(6)}\n\n${stanza(6, 6)}`, { shape: "222", gapWidth: 4 }],
  [`:shape cc\n${stanza(2)}\n\n${stanza(4, 2)}\n:shape c%\n${stanza(1, 6)}`, { shape: "2", gapWidth: 3 }],
  [`${stanza(4)}\n\n:shape rl\n${stanza(2, 4)}`, { gapWidth: 1, numbers: "1" }],
  [`الف \\ با\n\n:shape 2c\n${stanza(3, 4)}\n---\nزا \\ سين`, { numbers: "5" }],
  [stanza(5), { shape: "2%", gapWidth: 20 }],
  [`الف \\ با \\ تا\n:shape 2r\n${stanza(3, 4)}`, { gapWidth: 3 }],
  [`الف \\ با\nتا\n:shape rl%\n${stanza(2, 4)}`, { numbers: "2" }],
];
poems.forEach(([src, opts], n) => {
  const made = render(src, opts);
  const patterns = W.poemCellPatterns(src, opts, Ashaar);
  const geometry = W.poemCellGeometry(src, opts, Ashaar, 9360);
  const live = made.map((t) => rows(t).map((r) => cells(r)));
  assert.deepEqual(live.map((t) => t.map((r) => r.map(span))), geometry.map((g) => g.rows.map((r) => r.map((c) => c.span))), `spans ${n}`);
  live.forEach((t, ti) => t.forEach((r, ri) => {
    assert.equal(r.length, patterns[ti][ri].length, `cells ${n}`);
    assert.equal(r.reduce((s, c) => s + span(c), 0), grid(made[ti]), `row width ${n}`);
    r.forEach((c, ci) => {
      const kind = patterns[ti][ri][ci];
      assert.equal(kind === "g" ? "spacing" : "content", geometry[ti].rows[ri][ci].kind);
      if (kind === "c") assert.ok(text(c), `misra ${n}`);
    });
  }));

  const tag = W.parseContentControlTag(W.contentControlTag(src, { ...opts, ...W.poemStanzaInfo(src, opts, Ashaar) }, patterns));
  const back = (blank) => live.map((t, ti) => Adopt.adoptTableToSource(
    blank ? Adopt.blankSpacingCells(t.map((r) => r.map(text)), tag.cells[ti]) : t.map((r) => r.map(text)),
    { shape: tag.shapes && tag.shapes[ti], numbered: !!tag.stanzaNumbers })).join("\n\n");
  assert.equal(back(true), back(false), `a number is never read as a misra ${n}`);
  const again = render(back(true), { ...opts, shape: "", numbers: tag.stanzaNumbers || "" });
  assert.deepEqual(again, made, `rebuild ${n}`);
});

// Rows edited in Word: the shape follows what each row now holds.
{
  const read = (r, shape) => Adopt.adoptTableToSource(r, { shape }).split("\n")[0];
  assert.equal(read([["ا", "", "ب"], ["", "ج", ""]], "2c%"), ":shape 2c%");
  assert.equal(read([["", "", ""], ["", "ج", ""]], "2c%"), ":shape c%", "an emptied row goes");
  assert.equal(read([["ا", "", ""], ["", "ج", ""]], "2r"), ":shape cr", "half a couplet does not take the next misra");
  assert.equal(read([["", "ا", ""], ["", "ب", ""]], "r"), ":shape rc", "an added row");
  assert.equal(Adopt.adoptTableToSource([["", ""]], { shape: "2" }), "");
}

// Tags without shapes read as before; bad entries read as none.
assert.equal(W.parseContentControlTag(W.contentControlTag("ا", {})).shapes, null);
assert.equal(W.parseContentControlTag(W.contentControlTag("ا", {})).stanzaNumbers, null);

// ":shape" lines survive the separator clean-up and are not verse.
{
  const src = ":shape 2c\nالف * با\nتا * ثا";
  assert.equal(Sep.normalizeSeparators(src).text, ":shape 2c\nالف \\ با\nتا \\ ثا");
  assert.equal(Sep.normalizeSeparators(":shape 22\nالف\nبا\nتا\nثا", { pairLines: true }).text, ":shape 22\nالف \\ با\nتا \\ ثا");
  assert.deepEqual(W.extractMisras(src), ["الف", "با", "تا", "ثا"]);
}

// Paragraphs and the HTML tables keep every misra of a shaped poem.
[TabStop.poemToOoxml(stanza(4), { shape: "rl2" }, Ashaar, 9360), W.renderForWord(stanza(4), { shape: "rl2" }, Ashaar)].forEach((out) =>
  words.slice(0, 4).forEach((w) => assert.ok(out.includes(w))));

console.log("stanza shapes tests passed");

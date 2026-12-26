const assert = require("assert");
const PDFLib = require("pdf-lib");
const { plan, facePlacements } = require("../src/taskpane/impose-core");
const { imposePdf, makeTestBooklet } = require("../src/taskpane/impose-pdf");
const S = (pageCount, n, direction = "rtl") => plan({ pageCount, scheme: "signatures", direction, sheetsPerSignature: n });

// 4 sheets = 16 pages
let p = S(32, 4);
assert.equal(p.sheets.length, 8);
assert.deepEqual(p.sheets.map(s => s.signature), [1,1,1,1,2,2,2,2]);
assert.deepEqual(p.sheets[0].front, [1, 16]); assert.deepEqual(p.sheets[0].back, [15, 2]);
assert.deepEqual(p.sheets[3].front, [7, 10]); assert.deepEqual(p.sheets[3].back, [9, 8]);
assert.deepEqual(p.sheets[4].front, [17, 32]);
// 5 sheets = 20 pages, LTR
p = S(40, 5, "ltr");
assert.deepEqual(p.sheets[0].front, [20, 1]); assert.deepEqual(p.sheets[5].front, [40, 21]);
// short last signature: only pads to a multiple of 4
p = S(37, 4);
assert.equal(p.paddedCount, 40); assert.deepEqual(p.blanks, [38, 39, 40]);
assert.deepEqual(p.sheets[8].front, [33, 40]); assert.deepEqual(p.sheets[9].front, [35, 38]);
// degenerate cases equal the existing schemes; folding each signature reads in order
const strip = q => q.sheets.map(s => [s.front, s.back]);
for (const d of ["rtl", "ltr"]) for (let c = 1; c <= 90; c++) {
  assert.deepEqual(strip(S(c, 1, d)), strip(plan({ pageCount: c, scheme: "quire4", direction: d })));
  assert.deepEqual(strip(S(c, 99, d)), strip(plan({ pageCount: c, scheme: "saddle", direction: d })));
  for (let n = 1; n <= 12; n++) {
    const q = S(c, n, d), read = [], groups = {};
    q.sheets.forEach(s => (groups[s.signature] = groups[s.signature] || []).push(s));
    const lead = d === "rtl" ? 0 : 1; // half holding the first leaf's recto
    Object.values(groups).forEach(g => {
      assert.ok(g.length <= n);
      g.forEach(s => read.push(s.front[lead], s.back[1 - lead]));
      g.slice().reverse().forEach(s => read.push(s.back[lead], s.front[1 - lead]));
    });
    assert.deepEqual(read, Array.from({ length: q.paddedCount }, (_, i) => i + 1));
  }
}
for (const bad of [undefined, 0, 2.5, "4"]) assert.throws(() => S(8, bad), /sheetsPerSignature/);
assert.equal(facePlacements({ pageCount: 37, scheme: "signatures", direction: "rtl", sheetsPerSignature: 4, srcWidth: 100, srcHeight: 200, paperSize: "a4" }).length, 20);

// The centre spread of each signature is flagged, including a short last one.
for (const flip of ["short", "long"]) {
  const faces = facePlacements({ pageCount: 37, scheme: "signatures", direction: "rtl", flip, sheetsPerSignature: 4, srcWidth: 100, srcHeight: 200 });
  const rotateDeg = flip === "long" ? 180 : 0;
  assert.deepEqual(faces.map((f, i) => [i, f.centreOf]).filter(([, c]) => c), [
    [7, { signature: 1, rotateDeg }], [15, { signature: 2, rotateDeg }], [19, { signature: 3, rotateDeg }],
  ]);
}
assert.ok(facePlacements({ pageCount: 8, scheme: "saddle", direction: "rtl", srcWidth: 100, srcHeight: 200 }).every((f) => !("centreOf" in f)));

(async () => {
  // Marks are optional: Helvetica is only embedded for the centre spreads, on request.
  {
    const src = await PDFLib.PDFDocument.create();
    for (let n = 1; n <= 12; n++) src.addPage([100, 200]).drawText(String(n), { x: 50, y: 100 });
    const bytes = await src.save();
    for (const [signatureMarks, want] of [[true, [0, 0, 0, 1, 0, 1]], [undefined, [0, 0, 0, 0, 0, 0]]]) {
      const out = await PDFLib.PDFDocument.load(await imposePdf(bytes, { pdfLib: PDFLib, scheme: "signatures", direction: "rtl", sheetsPerSignature: 2, signatureMarks }));
      assert.deepEqual(out.getPages().map((pg) => {
        const fonts = pg.node.Resources().lookup(PDFLib.PDFName.of("Font"));
        return fonts ? fonts.keys().length : 0;
      }), want);
    }
  }
  for (const n of [4, 5]) {
    const src = await makeTestBooklet({ pdfLib: PDFLib, scheme: "signatures", direction: "rtl", sheetsPerSignature: n, sheets: n + 1, paperSize: "a4" });
    assert.equal((await PDFLib.PDFDocument.load(src)).getPageCount(), (n + 1) * 4);
    const out = await imposePdf(src, { pdfLib: PDFLib, scheme: "signatures", direction: "rtl", flip: "short", sheetsPerSignature: n, paperSize: "a4" });
    assert.equal((await PDFLib.PDFDocument.load(out)).getPageCount(), (n + 1) * 2);
  }
  // By default the test booklet needs just two sheets of paper, in every form.
  for (const [scheme, pages] of [["saddle", 8], ["signatures", 8], ["quire4", 8], ["miniquire8", 16], ["zinefold8", 16]]) {
    const src = await makeTestBooklet({ pdfLib: PDFLib, scheme, direction: "rtl", sheetsPerSignature: 2 });
    assert.equal((await PDFLib.PDFDocument.load(src)).getPageCount(), pages, scheme);
  }
  console.log("impose-signatures tests passed");
})().catch(e => { console.error(e); process.exit(1); });

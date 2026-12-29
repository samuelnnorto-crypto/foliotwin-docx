const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const F = require("../src/core");
const base = () => fs.readFileSync("examples/field-guide.docx");
const mismatch = (a, b) => F.differences(a, b).map((r) => r.kind);
test("numbers tolerate spacing and compatible CJK units", () =>
  assert.deepEqual(mismatch("60 mm and 1,200 kg", "60毫米和1200千克"), []));
test("variable names are case sensitive", () =>
  assert.deepEqual(mismatch("Value {id}", "数值 {ID}"), ["tags"]));
test("units are significant", () => assert.deepEqual(mismatch("4 mm", "4 cm"), ["numeric"]));
test("reported captions are checked", () => assert.deepEqual(mismatch("Fig. 1", "图 2"), ["numeric"]));
test("repeated quantities matter", () => assert.deepEqual(mismatch("4 4", "4"), ["numeric"]));
test("numeric comparison is order independent", () =>
  assert.deepEqual(mismatch("30 mm or 33 mm", "33毫米或30毫米"), []));
test("supports signed decimal units", () => assert.deepEqual(mismatch("−0.4 kg", "-0.4千克"), []));
test("separates positional token parameters", () => assert.deepEqual(mismatch("%1$s", "%2$s"), ["tags"]));
test("detect number and placeholder changes together", () =>
  assert.deepEqual(mismatch("{id} 43", "{x} 42"), ["numeric", "tags"]));
test("fixed payload sample package round trip", async () => {
  const original = await F.unpack(base());
  const saved = await F.unpack(new Uint8Array(await F.pack(original).arrayBuffer()));
  assert.deepEqual([...original.keys()], [...saved.keys()]);
  for (const [name, content] of original)
    assert.deepEqual(Buffer.from(saved.get(name)), Buffer.from(content));
});
test("reject macro and traversal names", () => {
  for (const name of ["../payload", "/x", "word/vbaProject.bin", "word/activeX/foo"])
    assert.throws(() => F.safeName(name));
});
test("reject non-DOCX archives", async () => await assert.rejects(() => F.unpack(new Uint8Array(3))));
test("reject corrupted zip checksums", async () => {
  let bytes = new Uint8Array(await F.pack(await F.unpack(base())).arrayBuffer());
  bytes[80] ^= 1;
  await assert.rejects(() => F.unpack(bytes));
});
test("reject XML with custom entities", async () => {
  const m = await F.unpack(base());
  m.set("word/document.xml", "<!DOCTYPE root><root/>");
  await assert.rejects(() => F.unpack(new Uint8Array(new ArrayBuffer(22))));
  const data = new Uint8Array(await F.pack(m).arrayBuffer());
  await assert.rejects(() => F.unpack(data));
});

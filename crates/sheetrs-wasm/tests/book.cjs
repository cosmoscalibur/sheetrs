// What the JavaScript binding adds, run in Node by scripts/test-js.sh.
const assert = require("node:assert/strict");
const { Book, Search, CellError } = require(process.argv[2]);
const bytes = (text) => new TextEncoder().encode(text);
const now = 1767268800000;
let failed = 0;
function check(name, run) {
  try { run(); console.log("ok  ", name); }
  catch (e) { failed++; console.log("FAIL", name, "-", String(e.message).split("\n").slice(0, 6).join(" | ")); }
}
check("open, delete, read", () => {
  const book = new Book(bytes("a,1\nb,2.5\n"));
  assert.equal(book.format, "csv");
  book.deleteRows("Sheet1!1:1");
  assert.equal(book.pending, 1);
  assert.throws(() => book.values("Sheet1!A1"), /waiting/);
  const stats = book.apply(now);
  assert.equal(stats.operations, 1);
  assert.match(JSON.stringify(stats), /"operations":1/);
  assert.deepEqual(book.values("Sheet1!A1:B1"), [["b", 2.5]]);
});
check("formulas, errors, replace keeps the formula", () => {
  const book = new Book(bytes("2,x,y\n"));
  book.select("Sheet1!B1").replace(new Search("x"), "=A1*3");
  book.select("Sheet1!C1").replace(new Search("y"), "=1/0");
  book.select("Sheet1!B1").replace(new Search("3"), "4");
  book.calculateAll(now).apply(now);
  const [[a, b, c]] = book.values("Sheet1!A1:C1");
  assert.equal(b, 8);
  assert.ok(c instanceof CellError);
  assert.equal(c.code, "#DIV/0!");
  assert.match(JSON.stringify(c), /#DIV/);
});
check("chain, narrowing, clear, bytes", () => {
  const book = new Book(bytes("a,b\nc,a\n"));
  book.select("Sheet1!A1").used().find(new Search("a").entireCells()).clear();
  assert.equal(new TextDecoder().decode(book.toBytes(now)), ",b\nc,\n");
});
check("bad input", () => {
  const book = new Book(bytes("1\n"));
  assert.throws(() => new Book(new ArrayBuffer(4)), /Uint8Array/);
  assert.throws(() => book.deleteRows("Sheet1!D:B:1"));
  assert.throws(() => book.apply(null), /moment/);
  assert.throws(() => book.addSheet("x", -1), /position/);
  assert.deepEqual(book.values("Sheet1!A1"), [[1]]);
});
check("free, then use of another handle", () => {
  const book = new Book(bytes("1\n"));
  const other = book.deleteRows("Sheet1!1:1");
  book.free();
  assert.equal(other.pending, 1);
});
const typed = (text) => {
  const book = new Book(bytes("x\n"));
  book.select("Sheet1!A1").replace(new Search("x"), text);
  return book;
};
check("random numbers follow the moment", () => {
  const at = (moment) => {
    const book = typed("=RAND()");
    book.calculateAll(moment).apply(moment);
    return book.values("Sheet1!A1")[0][0];
  };
  assert.notEqual(at(now), at(now + 1000));
  assert.equal(at(now), at(now));
});
// Each of the `length - 1` formulas reads the next row, so that the first one follows them all.
const chain = (length, formula) => {
  const lines = [];
  for (let i = 1; i < length; i++) lines.push(String(i + 1));
  lines.push("7.5");
  const book = new Book(bytes(lines.join("\n") + "\n"));
  book.select("Sheet1!A:A").replace(new Search("^([0-9]+)$").regex(), formula);
  book.calculateAll(now).apply(now);
  return book.values("Sheet1!A1")[0][0];
};
const nested =
  "=IF(AND(A$1>0;OR(A$1<9;A$1>0));IFERROR(ROUND(SUM(MAX(MIN(ABS(INT(ROUNDUP(A$1;2)));100);0);0);2);0);0)";
check("a chain up to the limit calculates, plain and nested", () => {
  assert.equal(chain(201, "=A$1+0"), 7.5);
  assert.equal(chain(201, nested), 7);
});
check("a longer chain is an error and not a crash", () => {
  assert.throws(() => chain(202, "=A$1+0"), /too long/);
  assert.throws(() => chain(5000, nested), /too long/);
});
process.exit(failed ? 1 : 0);

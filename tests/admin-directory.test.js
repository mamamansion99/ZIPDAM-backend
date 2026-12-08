const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const source = fs.readFileSync(path.join(__dirname, "..", "Code.js"), "utf8");
const context = vm.createContext({ console });
vm.runInContext(source, context, { filename: "Code.js" });

const fakeSheet = (rows) => ({
  getLastRow: () => rows.length,
  getLastColumn: () => rows[0].length,
  getName: () => "fake",
  getRange: (r, c, nr, nc) => ({
    getValues: () => rows.slice(r - 1, r - 1 + nr).map((row) => row.slice(c - 1, c - 1 + nc)),
    getDisplayValues: () => rows.slice(r - 1, r - 1 + nr).map((row) => row.slice(c - 1, c - 1 + nc).map(String)),
  }),
});
const L1 = `U${"1".repeat(32)}`;
const L2 = `U${"2".repeat(32)}`;
const sheets = {
  Store: fakeSheet([
    ["StoreID", "Name", "Zone", "Type", "Note", "Aliases (regex)"],
    ["R031", "Mango Nuru", "Soi 24", "", "", "mango|แมงโก"],
    ["R056", "The 333", "Soi 33", "", "", "333"],
    ["R099", "Broken", "Soi 1", "", "", "("],
  ]),
  Customer: fakeSheet([
    ["lineUserId", "customerId", "name", "displayName", "store", "storeId", "area", "phone", "status"],
    [L1, L1, "", "A", "ร้านแมงโก้", "", "ซอย 24", "0812345678", ""],
    [L2, L2, "", "B", "x", "R056", "", "", ""],
    ["", "MANUAL-0001", "", "C", "Mango Nuru", "", "", "", ""],
    ["", "", "", "junk", "", "", "", "", ""],
  ]),
};
context.getSheet_ = (name) => sheets[name];
context.requireAdmin_ = () => ({ lineUserId: "admin" });

const out = JSON.parse(JSON.stringify(context.handleAdminDirectory_({})));
assert.equal(out.ok, true);
assert.deepEqual(out.stores.map((s) => s.storeId), ["R031", "R056", "R099"]);
assert.deepEqual(out.customers.map((c) => [c.displayName, c.storeId]), [["A", "R031"], ["B", "R056"], ["C", "R031"]]);
console.log("admin-directory ok");

// Tests the collection update rules with a minimal stand-in for Zotero.
const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const vm = require("vm");

function setup(itemKeys, inCollection) {
	const items = itemKeys.map((key, i) => ({ id: i + 1, key, libraryID: 1 }));
	const byKey = Object.fromEntries(items.map(i => [i.key, i]));
	const members = new Set(inCollection.map(k => byKey[k].id));
	const collection = {
		libraryID: 1,
		getChildItems: () => [...members],
		addItems: async ids => ids.forEach(id => members.add(id)),
		removeItems: async ids => ids.forEach(id => members.delete(id))
	};
	const Zotero = {
		Items: { getByLibraryAndKey: (lib, key) => byKey[key] || false },
		DB: { executeTransaction: async fn => fn() }
	};
	const ctx = { Zotero, WordCollections: null };
	vm.createContext(ctx);
	vm.runInContext(fs.readFileSync(__dirname + "/../addon/content/wordCollections.js", "utf8"), ctx);
	const wc = ctx.WordCollections;
	const keysIn = () => items.filter(i => members.has(i.id)).map(i => i.key).sort();
	const cited = keys => keys.map(k => byKey[k]);
	const parsed = keys => ({ fieldCount: keys.length, items: keys });
	return { wc, collection, keysIn, cited, parsed };
}

test("new collection: everything cited is added and tracked", async () => {
	const s = setup(["A", "B", "C"], []);
	const link = { mode: "add", managedKeys: [] };
	const r = await s.wc.applyToCollection(s.collection, s.cited(["A", "B"]), link, s.parsed(["A", "B"]));
	assert.equal(r.added, 2);
	assert.deepEqual(s.keysIn(), ["A", "B"]);
	assert.deepEqual(link.managedKeys.sort(), ["A", "B"]);
});

test("add only: a deleted citation stays in the collection", async () => {
	const s = setup(["A", "B"], ["A", "B"]);
	const link = { mode: "add", managedKeys: ["A", "B"] };
	const r = await s.wc.applyToCollection(s.collection, s.cited(["A"]), link, s.parsed(["A"]));
	assert.equal(r.removed, 0);
	assert.deepEqual(s.keysIn(), ["A", "B"]);
});

test("mirror: removes deleted citations but keeps items added by hand", async () => {
	// H was in the collection before linking, so the sync doesn't manage it
	const s = setup(["A", "B", "H"], ["H"]);
	const link = { mode: "mirror", managedKeys: [] };
	await s.wc.applyToCollection(s.collection, s.cited(["A", "B", "H"]), link, s.parsed(["A", "B", "H"]));
	assert.deepEqual(link.managedKeys.sort(), ["A", "B"]);
	// Now A and H are no longer cited
	const r = await s.wc.applyToCollection(s.collection, s.cited(["B"]), link, s.parsed(["B"]));
	assert.equal(r.removed, 1);
	assert.deepEqual(s.keysIn(), ["B", "H"]);
	assert.deepEqual(link.managedKeys, ["B"]);
});

test("mirror: an empty document never empties the collection", async () => {
	const s = setup(["A", "B"], ["A", "B"]);
	const link = { mode: "mirror", managedKeys: ["A", "B"] };
	const r = await s.wc.applyToCollection(s.collection, [], link, s.parsed([]));
	assert.equal(r.removed, 0);
	assert.ok(r.warning);
	assert.deepEqual(s.keysIn(), ["A", "B"]);
});

test("items removed by hand are forgotten by the sync", async () => {
	const s = setup(["A", "B"], ["A"]);
	const link = { mode: "mirror", managedKeys: ["A", "B"] };
	await s.wc.applyToCollection(s.collection, s.cited(["A"]), link, s.parsed(["A"]));
	assert.deepEqual(link.managedKeys, ["A"]);
});

test("one-off import without a link adds items and tracks nothing", async () => {
	const s = setup(["A", "B"], ["B"]);
	const r = await s.wc.applyToCollection(s.collection, s.cited(["A", "B"]), null, s.parsed(["A", "B"]));
	assert.equal(r.added, 1);
	assert.equal(r.alreadyIn, 1);
});

test("ZIP entry names stay unique regardless of letter case", () => {
	const s = setup([], []);
	const used = new Set();
	assert.equal(s.wc.uniqueName("Smith 2020.pdf", used), "Smith 2020.pdf");
	assert.equal(s.wc.uniqueName("smith 2020.PDF", used), "smith 2020_2.PDF");
	assert.equal(s.wc.uniqueName("Smith 2020.pdf", used), "Smith 2020_3.pdf");
});

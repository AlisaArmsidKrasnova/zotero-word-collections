// Tests the hover text of a collection in the collection tree.
const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const vm = require("vm");

function setup() {
	// ids 1-3 regular items, 4 a stand-alone note, 5 a regular item only in the subcollection
	const kinds = { 1: true, 2: true, 3: true, 4: false, 5: true };
	const sub = { id: 20, getChildItems: () => [3, 5] };
	const parent = {
		libraryID: 1, key: "PARENT",
		getChildItems: () => [1, 2, 3, 4],
		getDescendents: () => [{ id: 20, type: "collection" }]
	};
	const leaf = { libraryID: 1, key: "LEAF", getChildItems: () => [3, 5], getDescendents: () => [] };
	const empty = { libraryID: 1, key: "EMPTY", getChildItems: () => [], getDescendents: () => [] };
	const single = { libraryID: 1, key: "ONE", getChildItems: () => [1], getDescendents: () => [] };
	const Zotero = {
		Items: { get: id => (id in kinds ? { isRegularItem: () => kinds[id] } : false) },
		Collections: { get: id => (id === 20 ? sub : false) }
	};
	const ctx = { Zotero, PathUtils: { filename: p => p.split("/").pop() }, WordCollections: null };
	vm.createContext(ctx);
	vm.runInContext(fs.readFileSync(__dirname + "/../addon/content/wordCollections.js", "utf8"), ctx);
	return { wc: ctx.WordCollections, parent, leaf, empty, single };
}

test("counts regular items only and adds the total with subcollections", () => {
	const s = setup();
	s.wc._linkIndex = new Map();
	assert.equal(s.wc.collectionTooltip(s.parent), "3 items (4 with subcollections)");
});

test("singular, plural and empty collections", () => {
	const s = setup();
	s.wc._linkIndex = new Map();
	assert.equal(s.wc.collectionTooltip(s.single), "1 item");
	assert.equal(s.wc.collectionTooltip(s.empty), "0 items");
	assert.equal(s.wc.collectionTooltip(s.leaf), "2 items");
});

test("synced collections list the Word document below the count", () => {
	const s = setup();
	s.wc._linkIndex = new Map([["1/LEAF", [{ path: "/docs/Paper.docx", mode: "mirror", status: "ok" }]]]);
	assert.equal(s.wc.collectionTooltip(s.leaf), "2 items\nSynced with Word: Paper.docx (mirror)");
});

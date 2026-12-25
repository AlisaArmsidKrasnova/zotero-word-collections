// Tests which collection trees get the badge and tooltip on Zotero 10 and 11.
const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const vm = require("vm");

function load() {
	const ctx = { Zotero: { uiReadyPromise: Promise.resolve(), logError: e => { throw e; } }, WordCollections: null };
	vm.createContext(ctx);
	vm.runInContext(fs.readFileSync(__dirname + "/../addon/content/wordCollections.js", "utf8"), ctx);
	return ctx.WordCollections;
}

const tree = id => ({ id, _getIcon() {}, tree: { invalidate() {} } });
const win = pane => ({ ZoteroPane: pane, document: { getElementById: () => null } });

test("Zotero 10: the single tree is patched and restored", async () => {
	const wc = load();
	const view = tree("collection-tree");
	await wc.patchCollectionTrees(win({ collectionsView: view }));
	assert.ok(view._wcPatched);
	wc.unpatchView(view);
	assert.ok(!view._wcPatched);
});

test("Zotero 11: every loaded library tab is patched, unloaded ones are skipped", async () => {
	const wc = load();
	const a = tree("collection-tree");
	const b = tree("collection-tree-tab2");
	await wc.patchCollectionTrees(win({ libraryViews: [{ collectionsView: a }, {}, { collectionsView: b }] }));
	assert.ok(a._wcPatched && b._wcPatched);
});

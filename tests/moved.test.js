// Tests finding a renamed or moved Word document, with a fake file system.
const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const vm = require("vm");
const P = require("../addon/content/docxParser.js");

function setup(files, cites, links) {
	// files: {path: {mtime}}; cites: {path: [keys]}
	const dirs = new Set();
	for (const f of Object.keys(files)) {
		let d = f.slice(0, f.lastIndexOf("/"));
		while (d) { dirs.add(d); d = d.slice(0, Math.max(0, d.lastIndexOf("/"))); }
	}
	const IOUtils = {
		exists: async p => dirs.has(p) || p in files,
		getChildren: async (dir) => {
			if (!dirs.has(dir)) throw new Error("no dir");
			const out = new Set();
			for (const f of Object.keys(files)) if (f.startsWith(dir + "/")) out.add(dir + "/" + f.slice(dir.length + 1).split("/")[0]);
			return [...out];
		},
		stat: async p => (p in files
			? { type: "regular", size: 1000, lastModified: files[p].mtime }
			: { type: "directory", size: 0, lastModified: 0 })
	};
	const PathUtils = {
		parent: p => (p.lastIndexOf("/") > 0 ? p.slice(0, p.lastIndexOf("/")) : null),
		filename: p => p.slice(p.lastIndexOf("/") + 1)
	};
	const Zotero = { isWin: false, logError: e => { throw e; } };
	const ctx = { Zotero, IOUtils, PathUtils, WordCollections: null };
	vm.createContext(ctx);
	vm.runInContext(fs.readFileSync(__dirname + "/../addon/content/wordCollections.js", "utf8"), ctx);
	const wc = ctx.WordCollections;
	wc.parser = P;
	wc.getLinks = () => links;
	wc.parseDocument = async (path) => ({ items: (cites[path] || []).map(k => ({ uris: [`http://zotero.org/users/1/items/${k}`] })) });
	return wc;
}
const K = ["AAAAAAAA", "BBBBBBBB", "CCCCCCCC", "DDDDDDDD"];

test("a renamed file with the same modification time is found automatically", async () => {
	const link = { id: "1", path: "/drive/ms/paper_v1.docx", lastMtime: 5000, refKeys: K };
	const wc = setup({ "/drive/ms/final.docx": { mtime: 5000 }, "/drive/ms/other.docx": { mtime: 9000 } },
		{ "/drive/ms/final.docx": K, "/drive/ms/other.docx": ["ZZZZZZZZ"] }, [link]);
	assert.deepEqual(await wc.findMovedDocument(link), { path: "/drive/ms/final.docx", confidence: "exact" });
});

test("a file moved to a neighbouring folder is found", async () => {
	const link = { id: "1", path: "/drive/ms/paper.docx", lastMtime: 5000, refKeys: K };
	const wc = setup({ "/drive/archive/paper.docx": { mtime: 5000 } }, { "/drive/archive/paper.docx": K }, [link]);
	assert.equal((await wc.findMovedDocument(link)).path, "/drive/archive/paper.docx");
});

test("a file edited after the rename is offered, not accepted silently", async () => {
	const link = { id: "1", path: "/drive/ms/paper.docx", lastMtime: 5000, refKeys: K };
	const wc = setup({ "/drive/ms/renamed.docx": { mtime: 7000 }, "/drive/ms/unrelated.docx": { mtime: 8000 } },
		{ "/drive/ms/renamed.docx": [...K, "EEEEEEEE"], "/drive/ms/unrelated.docx": ["ZZZZZZZZ"] }, [link]);
	assert.deepEqual(await wc.findMovedDocument(link), { path: "/drive/ms/renamed.docx", confidence: "likely" });
});

test("same modification time but different citations is not accepted", async () => {
	const link = { id: "1", path: "/drive/ms/paper.docx", lastMtime: 5000, refKeys: K };
	const wc = setup({ "/drive/ms/x.docx": { mtime: 5000 } }, { "/drive/ms/x.docx": ["ZZZZZZZZ"] }, [link]);
	assert.equal(await wc.findMovedDocument(link), null);
});

test("documents linked elsewhere or already declined are skipped", async () => {
	const link = { id: "1", path: "/drive/ms/paper.docx", lastMtime: 5000, refKeys: K, declined: ["/drive/ms/b.docx"] };
	const other = { id: "2", path: "/drive/ms/a.docx" };
	const wc = setup({ "/drive/ms/a.docx": { mtime: 5000 }, "/drive/ms/b.docx": { mtime: 5000 } },
		{ "/drive/ms/a.docx": K, "/drive/ms/b.docx": K }, [link, other]);
	assert.equal(await wc.findMovedDocument(link), null);
});

test("works when the whole folder was renamed", async () => {
	const link = { id: "1", path: "/drive/old-name/paper.docx", lastMtime: 5000, refKeys: K };
	const wc = setup({ "/drive/new-name/paper.docx": { mtime: 5000 } }, { "/drive/new-name/paper.docx": K }, [link]);
	assert.equal((await wc.findMovedDocument(link)).path, "/drive/new-name/paper.docx");
});

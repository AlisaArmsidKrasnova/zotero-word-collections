// Run with: node --test tests/
const test = require("node:test");
const assert = require("node:assert");
const P = require("../addon/content/docxParser.js");

const cite = (id, keys) => JSON.stringify({
	citationID: id,
	citationItems: keys.map(k => ({
		id: 1, uris: [`http://zotero.org/users/123/items/${k}`],
		itemData: { title: `Title ${k}`, author: [{ family: "Doe" }], issued: { "date-parts": [[2020]] } }
	}))
});
const esc = s => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
// A field whose code is split over several runs, as Word does
const field = (code, tag = "w:instrText") => {
	const mid = Math.floor(code.length / 2);
	return `<w:r><w:fldChar w:fldCharType="begin"/></w:r>`
		+ `<w:r><${tag} xml:space="preserve">${esc(code.slice(0, mid))}</${tag}></w:r>`
		+ `<w:r><${tag}>${esc(code.slice(mid))}</${tag}></w:r>`
		+ `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(Doe, 2020)</w:t></w:r>`
		+ `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
};
const doc = body => `<w:document><w:body><w:p>${body}</w:p></w:body></w:document>`;

test("reads citations split over several runs and de-duplicates items", () => {
	const xml = doc(field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("a", ["AAAAAAAA", "BBBBBBBB"]))
		+ field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("b", ["BBBBBBBB", "CCCCCCCC"])));
	const r = P.parseParts({ "word/document.xml": xml });
	assert.equal(r.fieldCount, 2);
	assert.deepEqual(r.items.map(i => P.parseItemURI(i.uris[0]).key), ["AAAAAAAA", "BBBBBBBB", "CCCCCCCC"]);
	assert.equal(r.items[0].author, "Doe");
});

test("ignores the bibliography field and non-Zotero fields", () => {
	const xml = doc(field('ADDIN ZOTERO_BIBL {"uncited":[]} CSL_BIBLIOGRAPHY') + field("PAGE \\* MERGEFORMAT")
		+ field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("a", ["AAAAAAAA"])));
	const r = P.parseParts({ "word/document.xml": xml });
	assert.equal(r.fieldCount, 1);
});

test("skips citations deleted with Track Changes", () => {
	const xml = doc(`<w:del>${field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("a", ["AAAAAAAA"]), "w:delInstrText")}</w:del>`
		+ field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("b", ["BBBBBBBB"])));
	const r = P.parseParts({ "word/document.xml": xml });
	assert.deepEqual(r.items.map(i => P.parseItemURI(i.uris[0]).key), ["BBBBBBBB"]);
});

test("reads citations in footnotes", () => {
	const r = P.parseParts({
		"word/document.xml": doc(""),
		"word/footnotes.xml": doc(field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("f", ["FFFFFFFF"])))
	});
	assert.equal(r.items.length, 1);
});

test("counts a text-box citation only once", () => {
	const f = field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("t", ["AAAAAAAA"]));
	const r = P.parseParts({ "word/document.xml": doc(`<mc:Choice>${f}</mc:Choice><mc:Fallback>${f}</mc:Fallback>`) });
	assert.equal(r.fieldCount, 1);
});

test("reads bookmark-mode citations and ignores leftovers of deleted ones", () => {
	const code = "ITEM CSL_CITATION " + cite("bm", ["BBBBBBBB"]);
	const half = Math.floor(code.length / 2);
	const prop = (name, i, v) => `<property fmtid="x" pid="${i + 1}" name="${name}_${i}"><vt:lpwstr>${esc(v)}</vt:lpwstr></property>`;
	const custom = `<Properties>${prop("ZOTERO_BREF_abc", 2, code.slice(half))}${prop("ZOTERO_BREF_abc", 1, code.slice(0, half))}`
		+ `${prop("ZOTERO_BREF_gone", 1, "ITEM CSL_CITATION " + cite("x", ["XXXXXXXX"]))}</Properties>`;
	const xml = doc(`<w:bookmarkStart w:id="0" w:name="ZOTERO_BREF_abc"/><w:r><w:t>(Doe)</w:t></w:r><w:bookmarkEnd w:id="0"/>`);
	const r = P.parseParts({ "word/document.xml": xml, "docProps/custom.xml": custom });
	assert.deepEqual(r.items.map(i => P.parseItemURI(i.uris[0]).key), ["BBBBBBBB"]);
});

test("reports a damaged citation instead of failing", () => {
	const r = P.parseParts({ "word/document.xml": doc(field('ADDIN ZOTERO_ITEM CSL_CITATION {"citationItems": [')) });
	assert.equal(r.fieldCount, 0);
	assert.equal(r.errors.length, 1);
});

test("parses user, local and group item URIs", () => {
	assert.deepEqual(P.parseItemURI("http://zotero.org/users/6547352/items/EDCNMKWI"), { type: "user", key: "EDCNMKWI" });
	assert.deepEqual(P.parseItemURI("http://zotero.org/users/local/aBcD1234/items/EDCNMKWI"), { type: "user", key: "EDCNMKWI" });
	assert.deepEqual(P.parseItemURI("http://zotero.org/groups/42/items/EDCNMKWI"), { type: "group", groupID: 42, key: "EDCNMKWI" });
});

test("recognises a renamed document by the citations it still has", () => {
	const old = ["AAAAAAAA", "BBBBBBBB", "CCCCCCCC", "DDDDDDDD"];
	assert.equal(P.containment(old, old), 1);
	assert.equal(P.containment(old, [...old, "EEEEEEEE"]), 1); // gained a citation since
	assert.equal(P.containment(old, ["AAAAAAAA", "BBBBBBBB"]), 0.5);
	assert.equal(P.containment(old, ["ZZZZZZZZ"]), 0);
	assert.equal(P.containment([], old), 0);
});

test("only accepts a moved-document candidate that is clearly the best", () => {
	assert.equal(P.pickBestCandidate([{ path: "a", containment: 0.3 }]), null);
	assert.equal(P.pickBestCandidate([{ path: "a", containment: 0.9 }, { path: "b", containment: 0.1 }]).path, "a");
	// two similar drafts: don't guess
	assert.equal(P.pickBestCandidate([{ path: "a", containment: 0.9 }, { path: "b", containment: 0.8 }]), null);
});

test("refKeys lists each cited item once", () => {
	const xml = doc(field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("a", ["AAAAAAAA", "BBBBBBBB"]))
		+ field("ADDIN ZOTERO_ITEM CSL_CITATION " + cite("b", ["BBBBBBBB"])));
	assert.deepEqual(P.refKeys(P.parseParts({ "word/document.xml": xml })).sort(), ["AAAAAAAA", "BBBBBBBB"]);
});

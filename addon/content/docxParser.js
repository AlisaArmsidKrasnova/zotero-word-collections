/*
 * Reads Zotero citations out of the XML parts of a Word .docx file.
 *
 * This file has no Zotero dependencies so it can be tested in Node.
 * Zotero's Word plugin stores each citation either as a field code
 * ("fields" mode, the default) or as a bookmark whose code lives in the
 * document's custom properties ("bookmarks" mode). Both are handled.
 */

var WordCollectionsParser = (function () {
	"use strict";

	// Document parts that can hold citations. Footnotes and endnotes matter
	// for note styles; headers and footers are included for completeness.
	const CONTENT_PART_RE = /^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/;

	function decodeXML(str) {
		return str
			.replace(/&lt;/g, "<")
			.replace(/&gt;/g, ">")
			.replace(/&quot;/g, '"')
			.replace(/&apos;/g, "'")
			.replace(/&#x([0-9a-fA-F]+);/g, (m, hex) => String.fromCodePoint(parseInt(hex, 16)))
			.replace(/&#(\d+);/g, (m, dec) => String.fromCodePoint(parseInt(dec, 10)))
			.replace(/&amp;/g, "&");
	}

	/**
	 * Return the field codes in one XML part, in document order.
	 * Complex fields are split over several runs (fldChar begin, one or more
	 * instrText, fldChar separate, result runs, fldChar end) and can nest.
	 * Text deleted with Track Changes is stored as delInstrText and is skipped,
	 * so a citation deleted with tracking on no longer counts.
	 */
	function extractFieldCodes(xml) {
		const codes = [];
		const stack = [];
		const re = /<w:fldChar\b[^>]*?w:fldCharType="(begin|separate|end)"[^>]*>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>|<w:fldSimple\b[^>]*?w:instr="([^"]*)"/g;
		let m;
		while ((m = re.exec(xml)) !== null) {
			if (m[1] === "begin") {
				stack.push({ code: "", inCode: true });
			}
			else if (m[1] === "separate") {
				if (stack.length) stack[stack.length - 1].inCode = false;
			}
			else if (m[1] === "end") {
				const field = stack.pop();
				if (field && field.code.trim()) codes.push(decodeXML(field.code).trim());
			}
			else if (m[2] !== undefined) {
				const top = stack[stack.length - 1];
				if (top && top.inCode) top.code += m[2];
			}
			else if (m[3] !== undefined) {
				codes.push(decodeXML(m[3]).trim());
			}
		}
		return codes;
	}

	/**
	 * Bookmarks mode: the document holds bookmarks named ZOTERO_BREF_*, and the
	 * citation code is split over custom properties named <bookmark>_1, _2, ...
	 * Only bookmarks still present in the text count, because Word keeps the
	 * custom properties after a citation is deleted.
	 */
	function extractBookmarkCodes(contentXMLs, customXML) {
		if (!customXML) return [];
		const present = new Set();
		for (const xml of contentXMLs) {
			const re = /<w:bookmarkStart\b[^>]*?w:name="(ZOTERO_BREF_[^"]+)"/g;
			let m;
			while ((m = re.exec(xml)) !== null) present.add(m[1]);
		}
		if (!present.size) return [];

		const parts = new Map();
		const re = /<property\b[^>]*?name="(ZOTERO_BREF_[^"]+?)_(\d+)"[^>]*>\s*<vt:lpwstr>([\s\S]*?)<\/vt:lpwstr>/g;
		let m;
		while ((m = re.exec(customXML)) !== null) {
			const [, name, index, value] = m;
			if (!present.has(name)) continue;
			if (!parts.has(name)) parts.set(name, []);
			parts.get(name).push({ index: parseInt(index, 10), value: decodeXML(value) });
		}
		const codes = [];
		for (const chunks of parts.values()) {
			chunks.sort((a, b) => a.index - b.index);
			codes.push(chunks.map(c => c.value).join("").trim());
		}
		return codes;
	}

	/**
	 * Turn one field code into a citation, or null if it isn't a Zotero citation
	 * (e.g. the bibliography field, or an unrelated Word field).
	 */
	function parseCitationCode(code) {
		const body = code.replace(/^ADDIN\s+/, "");
		if (!/^ZOTERO_ITEM\b|^ITEM\b/.test(body)) return null;
		const start = body.indexOf("{");
		const end = body.lastIndexOf("}");
		if (start === -1 || end <= start) {
			return { error: "Citation field has no data" };
		}
		let data;
		try {
			data = JSON.parse(body.slice(start, end + 1));
		}
		catch (e) {
			return { error: "Citation field could not be read: " + e.message };
		}
		const items = (data.citationItems || []).map((ci) => {
			let uris = ci.uris || ci.uri || [];
			if (typeof uris === "string") uris = [uris];
			const itemData = ci.itemData || {};
			return {
				uris,
				title: itemData.title || "",
				author: (itemData.author && itemData.author[0] && (itemData.author[0].family || itemData.author[0].literal)) || "",
				year: (itemData.issued && itemData.issued["date-parts"] && itemData.issued["date-parts"][0] && itemData.issued["date-parts"][0][0]) || ""
			};
		});
		return { citationID: data.citationID || null, items };
	}

	/**
	 * Parse all citations from the parts of a .docx.
	 * @param {Object<string,string>} parts - map of part path to XML text
	 * @return {{citations: Object[], items: Object[], errors: string[], fieldCount: number}}
	 *   items is the list of unique cited items (by URI), in order of first citation.
	 */
	function parseParts(parts) {
		const contentXMLs = Object.keys(parts)
			.filter(name => CONTENT_PART_RE.test(name))
			.map(name => parts[name]);
		let codes = [];
		for (const xml of contentXMLs) codes = codes.concat(extractFieldCodes(xml));
		codes = codes.concat(extractBookmarkCodes(contentXMLs, parts["docProps/custom.xml"]));

		const citations = [];
		const errors = [];
		const seenCitationIDs = new Set();
		for (const code of codes) {
			const cit = parseCitationCode(code);
			if (!cit) continue;
			if (cit.error) {
				errors.push(cit.error);
				continue;
			}
			// Text boxes can appear twice in the XML (Word's fallback copy)
			if (cit.citationID && seenCitationIDs.has(cit.citationID)) continue;
			if (cit.citationID) seenCitationIDs.add(cit.citationID);
			citations.push(cit);
		}

		const items = [];
		const seen = new Set();
		for (const cit of citations) {
			for (const item of cit.items) {
				const id = item.uris[0] || JSON.stringify(item);
				if (seen.has(id)) continue;
				seen.add(id);
				items.push(item);
			}
		}
		return { citations, items, errors, fieldCount: citations.length };
	}

	/**
	 * Split a Zotero item URI into its library part and item key, without Zotero.
	 * Used as a fallback and in tests; inside Zotero, Zotero.URI is used first.
	 */
	function parseItemURI(uri) {
		const m = /zotero\.org\/(users\/local\/[^/]+|users\/\d+|groups\/\d+)\/items\/([A-Z0-9]{8})/i.exec(uri || "");
		if (!m) return null;
		const lib = m[1];
		if (lib.startsWith("groups/")) return { type: "group", groupID: parseInt(lib.split("/")[1], 10), key: m[2] };
		return { type: "user", key: m[2] };
	}

	/**
	 * The item keys a parsed document cites, used to recognise the same document
	 * after it was renamed or moved.
	 * @return {string[]}
	 */
	function refKeys(parsed) {
		const keys = new Set();
		for (const item of parsed.items) {
			const p = parseItemURI(item.uris[0]);
			if (p) keys.add(p.key);
		}
		return [...keys];
	}

	/**
	 * Share of the old document's references that a candidate still cites (0 to 1).
	 * Containment is used instead of Jaccard so a document that gained citations
	 * after being renamed still matches.
	 */
	function containment(oldKeys, candidateKeys) {
		if (!oldKeys || !oldKeys.length) return 0;
		const cand = new Set(candidateKeys);
		let shared = 0;
		for (const k of oldKeys) if (cand.has(k)) shared++;
		return shared / oldKeys.length;
	}

	/**
	 * Pick the candidate that is clearly the moved document, or null.
	 * @param {{path: string, containment: number}[]} scored
	 */
	function pickBestCandidate(scored, { minContainment = 0.5, margin = 0.2 } = {}) {
		const ranked = scored.filter(c => c.containment >= minContainment)
			.sort((a, b) => b.containment - a.containment);
		if (!ranked.length) return null;
		if (ranked.length > 1 && ranked[0].containment - ranked[1].containment < margin) return null;
		return ranked[0];
	}

	return { parseParts, parseItemURI, extractFieldCodes, parseCitationCode, decodeXML, refKeys, containment, pickBestCandidate };
})();

if (typeof module !== "undefined" && module.exports) {
	module.exports = WordCollectionsParser;
}

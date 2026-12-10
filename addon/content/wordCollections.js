/* global Zotero, Services, Components, IOUtils, PathUtils, ChromeUtils */

WordCollections = {
	PREF_LINKS: "extensions.zotero-word-collections.links",
	PREF_ZIP_SUB: "extensions.zotero-word-collections.zipIncludeSubcollections",
	TITLE: "Word Collections",
	CHECK_EVERY_MS: 60 * 1000,

	id: null,
	version: null,
	rootURI: null,
	parser: null,
	_timer: null,
	_syncing: false,
	_menuIDs: [],

	init({ id, version, rootURI, parser }) {
		this.id = id;
		this.version = version;
		this.rootURI = rootURI;
		this.parser = parser;
		Zotero.WordCollections = this;
	},

	log(msg) {
		Zotero.debug("Word Collections: " + msg);
	},

	async startup() {
		this.registerMenus();
		Zotero.PreferencePanes.register({
			pluginID: this.id,
			src: this.rootURI + "content/preferences.xhtml",
			label: this.TITLE,
			image: this.rootURI + "content/icon.svg"
		});
		for (const win of Zotero.getMainWindows()) {
			if (win.ZoteroPane) this.addToWindow(win);
		}

		this._timer = Components.classes["@mozilla.org/timer;1"]
			.createInstance(Components.interfaces.nsITimer);
		this._timer.initWithCallback(
			{ notify: () => this.syncAll({ quiet: true }).catch(e => Zotero.logError(e)) },
			this.CHECK_EVERY_MS,
			Components.interfaces.nsITimer.TYPE_REPEATING_SLACK
		);

		// Catch up on changes made while Zotero was closed
		Zotero.uiReadyPromise
			.then(() => this.syncAll({ quiet: true }))
			.catch(e => Zotero.logError(e));
	},

	shutdown() {
		if (this._timer) {
			this._timer.cancel();
			this._timer = null;
		}
		for (const menuID of this._menuIDs) {
			try {
				Zotero.MenuManager.unregisterMenu(menuID);
			}
			catch (e) {}
		}
		this._menuIDs = [];
		for (const win of Zotero.getMainWindows()) this.removeFromWindow(win);
		delete Zotero.WordCollections;
	},

	addToWindow(window) {
		window.MozXULElement.insertFTLIfNeeded("zotero-word-collections.ftl");
	},

	removeFromWindow(window) {
		const link = window.document.querySelector('[href="zotero-word-collections.ftl"]');
		if (link) link.remove();
	},

	// ---------------------------------------------------------------- menus

	registerMenus() {
		const singleCollection = (context) => {
			const rows = context.collectionTreeRows || [];
			return rows.length === 1 && rows[0].isCollection() ? rows[0].ref : null;
		};

		this._menuIDs.push(Zotero.MenuManager.registerMenu({
			menuID: "word-collections-tools",
			pluginID: this.id,
			target: "main/menubar/tools",
			menus: [
				{
					menuType: "menuitem",
					l10nID: "wc-menu-from-word",
					onCommand: () => this.openLinkDialog(Zotero.getMainWindow(), null)
				},
				{
					menuType: "menuitem",
					l10nID: "wc-menu-sync-now",
					onCommand: () => this.syncAll({ quiet: false, force: true }).catch(e => this.showError(e))
				}
			]
		}));

		this._menuIDs.push(Zotero.MenuManager.registerMenu({
			menuID: "word-collections-collection",
			pluginID: this.id,
			target: "main/library/collection",
			menus: [
				{
					menuType: "menuitem",
					l10nID: "wc-menu-add-from-word",
					onShowing: (event, context) => context.setVisible(!!singleCollection(context)),
					onCommand: (event, context) => {
						const collection = singleCollection(context);
						if (collection) this.openLinkDialog(Zotero.getMainWindow(), collection);
					}
				},
				{
					menuType: "menuitem",
					l10nID: "wc-menu-export-zip",
					onShowing: (event, context) => context.setVisible(!!singleCollection(context)),
					onCommand: (event, context) => {
						const collection = singleCollection(context);
						if (collection) {
							this.exportCollectionPDFs(Zotero.getMainWindow(), collection)
								.catch(e => this.showError(e));
						}
					}
				}
			]
		}));
	},

	// ---------------------------------------------------------------- stored links

	getLinks() {
		try {
			const links = JSON.parse(Zotero.Prefs.get(this.PREF_LINKS, true) || "[]");
			return Array.isArray(links) ? links : [];
		}
		catch (e) {
			Zotero.logError(e);
			return [];
		}
	},

	saveLinks(links) {
		Zotero.Prefs.set(this.PREF_LINKS, JSON.stringify(links), true);
		Services.obs.notifyObservers(null, "word-collections-links-changed");
	},

	updateLink(link) {
		const links = this.getLinks();
		const i = links.findIndex(l => l.id === link.id);
		if (i === -1) links.push(link);
		else links[i] = link;
		this.saveLinks(links);
	},

	removeLink(linkID) {
		this.saveLinks(this.getLinks().filter(l => l.id !== linkID));
	},

	samePath(a, b) {
		return Zotero.isWin ? a.toLowerCase() === b.toLowerCase() : a === b;
	},

	getCollectionForLink(link) {
		const c = Zotero.Collections.getByLibraryAndKey(link.libraryID, link.collectionKey);
		return c && !c.deleted ? c : null;
	},

	// ---------------------------------------------------------------- reading .docx

	/**
	 * Read the XML parts of a .docx. The file is copied to a temporary file
	 * first so that Word is never blocked from saving the original.
	 */
	async readDocxParts(path) {
		const tmp = PathUtils.join(
			Zotero.getTempDirectory().path,
			"word-collections-" + Date.now() + "-" + Zotero.Utilities.randomString(6) + ".docx"
		);
		await IOUtils.copy(path, tmp);
		const zr = Components.classes["@mozilla.org/libjar/zip-reader;1"]
			.createInstance(Components.interfaces.nsIZipReader);
		try {
			zr.open(Zotero.File.pathToFile(tmp));
			const parts = {};
			const entries = zr.findEntries(null);
			while (entries.hasMore()) {
				const name = entries.getNext();
				if (/^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/.test(name)
						|| name === "docProps/custom.xml") {
					parts[name] = this._readZipEntry(zr, name);
				}
			}
			if (!parts["word/document.xml"]) {
				throw new Error("This file doesn't look like a Word .docx document.");
			}
			return parts;
		}
		finally {
			try {
				zr.close();
			}
			catch (e) {}
			await IOUtils.remove(tmp, { ignoreAbsent: true });
		}
	},

	_readZipEntry(zr, name) {
		const Ci = Components.interfaces;
		const stream = zr.getInputStream(name);
		const cis = Components.classes["@mozilla.org/intl/converter-input-stream;1"]
			.createInstance(Ci.nsIConverterInputStream);
		cis.init(stream, "UTF-8", 0, Ci.nsIConverterInputStream.DEFAULT_REPLACEMENT_CHARACTER);
		let out = "";
		const str = {};
		while (cis.readString(0xffffffff, str) !== 0) out += str.value;
		cis.close();
		return out;
	},

	async parseDocument(path) {
		const parts = await this.readDocxParts(path);
		return this.parser.parseParts(parts);
	},

	/**
	 * Find the Zotero items for the parsed citations.
	 * @return {Promise<{found: Zotero.Item[], unmatched: Object[]}>}
	 */
	async resolveItems(parsedItems) {
		const found = [];
		const unmatched = [];
		const seenIDs = new Set();
		for (const ref of parsedItems) {
			let item = null;
			let inTrash = false;
			for (const uri of ref.uris) {
				let obj = null;
				try {
					obj = Zotero.URI.getURIItemLibraryKey(uri);
				}
				catch (e) {}
				if (!obj) {
					// URI from a different account or computer: try the key in My Library
					const p = this.parser.parseItemURI(uri);
					if (p && p.type === "user") obj = { libraryID: Zotero.Libraries.userLibraryID, key: p.key };
					else if (p && p.type === "group") {
						const libID = Zotero.Groups.getLibraryIDFromGroupID(p.groupID);
						if (libID) obj = { libraryID: libID, key: p.key };
					}
				}
				if (!obj) continue;
				const candidate = await Zotero.Items.getByLibraryAndKeyAsync(obj.libraryID, obj.key);
				if (!candidate) continue;
				if (candidate.deleted) {
					inTrash = true;
					continue;
				}
				item = candidate;
				break;
			}
			if (item && !item.isTopLevelItem()) item = item.parentItem || null;
			if (item) {
				if (!seenIDs.has(item.id)) {
					seenIDs.add(item.id);
					found.push(item);
				}
			}
			else {
				unmatched.push({ label: this.refLabel(ref), reason: inTrash ? "in the trash" : "not in your library" });
			}
		}
		return { found, unmatched };
	},

	refLabel(ref) {
		const head = [ref.author, ref.year].filter(Boolean).join(" ");
		const title = ref.title.length > 70 ? ref.title.slice(0, 67) + "..." : ref.title;
		return [head, title].filter(Boolean).join(", ") || "(untitled reference)";
	},

	// ---------------------------------------------------------------- applying to a collection

	/**
	 * Add cited items to the collection and, in mirror mode, remove items the
	 * sync added earlier that are no longer cited. Items added by hand are never
	 * removed. Removing only takes items out of the collection, never out of
	 * the library.
	 */
	async applyToCollection(collection, items, link, parsed) {
		const current = new Set(collection.getChildItems(true));
		const inLibrary = items.filter(i => i.libraryID === collection.libraryID);
		const otherLibrary = items.length - inLibrary.length;
		const toAdd = inLibrary.filter(i => !current.has(i.id));
		const alreadyIn = inLibrary.length - toAdd.length;

		let toRemove = [];
		let warning = null;
		if (link && link.mode === "mirror") {
			if (parsed.fieldCount === 0 && (link.managedKeys || []).length) {
				// An empty result usually means the citations were unlinked or the
				// file was mid-save. Don't empty the collection on that basis.
				warning = "No Zotero citations were found in the document, so nothing was removed.";
			}
			else {
				const cited = new Set(inLibrary.map(i => i.key));
				for (const key of link.managedKeys || []) {
					if (cited.has(key)) continue;
					const item = Zotero.Items.getByLibraryAndKey(collection.libraryID, key);
					if (item && current.has(item.id)) toRemove.push(item);
				}
			}
		}

		if (toAdd.length || toRemove.length) {
			await Zotero.DB.executeTransaction(async () => {
				if (toAdd.length) await collection.addItems(toAdd.map(i => i.id));
				if (toRemove.length) await collection.removeItems(toRemove.map(i => i.id));
			});
		}

		if (link) {
			const managed = new Set(link.managedKeys || []);
			for (const i of toAdd) managed.add(i.key);
			for (const i of toRemove) managed.delete(i.key);
			// Forget items that are no longer in the collection (e.g. removed by hand)
			const nowIn = new Set(collection.getChildItems(true));
			for (const key of [...managed]) {
				const item = Zotero.Items.getByLibraryAndKey(collection.libraryID, key);
				if (!item || !nowIn.has(item.id)) managed.delete(key);
			}
			link.managedKeys = [...managed];
		}

		return {
			citations: parsed.fieldCount,
			references: parsed.items.length,
			added: toAdd.length,
			alreadyIn,
			removed: toRemove.length,
			otherLibrary,
			warning
		};
	},

	// ---------------------------------------------------------------- dialog and import

	openLinkDialog(win, collection) {
		const io = {
			collectionID: collection ? collection.id : null,
			libraryID: collection ? collection.libraryID : Zotero.Libraries.userLibraryID,
			dataOut: null
		};
		win.openDialog(
			"chrome://zotero-word-collections/content/linkDialog.xhtml",
			"",
			"chrome,modal,centerscreen,resizable",
			io
		);
		if (!io.dataOut) return;
		this.importFromDialog(win, io.dataOut).catch(e => this.showError(e));
	},

	/**
	 * @param {Object} opts - {path, target: 'new'|'existing', name, libraryID,
	 *   parentID, collectionID, sync, mode: 'add'|'mirror'}
	 */
	async importFromDialog(win, opts) {
		const parsed = await this.parseDocument(opts.path);
		if (parsed.fieldCount === 0) {
			const msg = "No Zotero citations were found in this document."
				+ (parsed.errors.length ? "\n\n" + parsed.errors.join("\n") : "")
				+ "\n\nCitations must be inserted with the Zotero Word plugin and not unlinked.";
			if (!opts.sync) {
				Services.prompt.alert(win, this.TITLE, msg);
				return;
			}
			if (!Services.prompt.confirm(win, this.TITLE, msg + "\n\nLink the document anyway?")) return;
		}

		let collection;
		if (opts.target === "new") {
			collection = new Zotero.Collection();
			collection.libraryID = opts.libraryID;
			collection.name = opts.name;
			if (opts.parentID) collection.parentID = opts.parentID;
			await collection.saveTx();
		}
		else {
			collection = Zotero.Collections.get(opts.collectionID);
			if (!collection) throw new Error("The selected collection no longer exists.");
		}

		const { found, unmatched } = await this.resolveItems(parsed.items);

		let link = null;
		if (opts.sync) {
			const links = this.getLinks();
			link = links.find(l => this.samePath(l.path, opts.path)
				&& l.libraryID === collection.libraryID && l.collectionKey === collection.key);
			if (!link) {
				link = {
					id: Zotero.Utilities.randomString(10),
					path: opts.path,
					libraryID: collection.libraryID,
					collectionKey: collection.key,
					managedKeys: []
				};
			}
			link.sync = true;
			link.mode = opts.mode === "mirror" ? "mirror" : "add";
		}

		const result = await this.applyToCollection(collection, found, link, parsed);
		result.unmatched = unmatched;

		if (link) {
			const stat = await IOUtils.stat(opts.path);
			link.lastMtime = stat.lastModified;
			link.lastSync = Date.now();
			link.status = result.warning ? "warning" : "ok";
			link.message = result.warning || "";
			link.lastResult = this.storableResult(result);
			this.updateLink(link);
		}

		try {
			await win.ZoteroPane.collectionsView.selectByID("C" + collection.id);
		}
		catch (e) {}

		Services.prompt.alert(win, this.TITLE, this.formatResult(PathUtils.filename(opts.path), collection, result, link));
	},

	storableResult(result) {
		return {
			citations: result.citations,
			references: result.references,
			added: result.added,
			removed: result.removed,
			alreadyIn: result.alreadyIn,
			otherLibrary: result.otherLibrary,
			unmatched: result.unmatched.slice(0, 50)
		};
	},

	formatResult(fileName, collection, result, link) {
		const lines = [];
		lines.push(`${fileName}  >  ${collection.name}`);
		lines.push("");
		lines.push(`Citations: ${result.citations}, references: ${result.references}`);
		lines.push(`Added to collection: ${result.added}`);
		if (result.alreadyIn) lines.push(`Already in collection: ${result.alreadyIn}`);
		if (result.removed) lines.push(`Removed from collection: ${result.removed}`);
		if (result.otherLibrary) lines.push(`In a different library (not added): ${result.otherLibrary}`);
		if (result.warning) lines.push("", result.warning);
		if (result.unmatched.length) {
			lines.push("", `Not found (${result.unmatched.length}):`);
			for (const u of result.unmatched.slice(0, 15)) lines.push(`  - ${u.label} (${u.reason})`);
			if (result.unmatched.length > 15) lines.push(`  ...and ${result.unmatched.length - 15} more`);
		}
		if (link) {
			lines.push("", link.mode === "mirror"
				? "Sync is on (mirror): saved changes in Word will add and remove items."
				: "Sync is on (add only): new citations saved in Word will be added.");
			lines.push("Manage linked documents in Zotero Settings > Word Collections.");
		}
		return lines.join("\n");
	},

	// ---------------------------------------------------------------- sync

	/**
	 * Check all linked documents and update collections whose document changed.
	 * @param {Object} opts - quiet: no dialogs (background); force: ignore modification time
	 */
	async syncAll({ quiet = true, force = false } = {}) {
		if (this._syncing) return;
		this._syncing = true;
		const summaries = [];
		try {
			for (const link of this.getLinks()) {
				if (!link.sync) continue;
				const s = await this.syncLink(link, { force });
				if (s) summaries.push(s);
			}
		}
		finally {
			this._syncing = false;
		}

		if (quiet) {
			const changed = summaries.filter(s => s.changed || s.problem);
			if (changed.length) this.notify(changed.map(s => s.text));
		}
		else {
			const win = Zotero.getMainWindow();
			const text = summaries.length
				? summaries.map(s => s.text).join("\n")
				: "No linked Word documents with sync turned on.";
			Services.prompt.alert(win, this.TITLE, text);
		}
	},

	/**
	 * Sync one link. Returns a short summary, or null if nothing was checked.
	 */
	async syncLink(link, { force = false } = {}) {
		const fileName = PathUtils.filename(link.path);
		const collection = this.getCollectionForLink(link);
		const setStatus = (status, message) => {
			const changed = link.status !== status || link.message !== message;
			link.status = status;
			link.message = message;
			this.updateLink(link);
			return changed;
		};

		if (!collection) {
			const isNew = setStatus("collection-missing", "The linked collection was deleted.");
			return { problem: isNew, text: `${fileName}: linked collection not found` };
		}

		let stat;
		try {
			stat = await IOUtils.stat(link.path);
		}
		catch (e) {
			const isNew = setStatus("file-missing", "The document was moved, renamed or deleted.");
			return { problem: isNew, text: `${fileName}: document not found (moved or renamed?)` };
		}

		// Only re-read the document when Word has saved it since the last sync
		if (!force && link.lastMtime === stat.lastModified && link.status !== "file-missing") {
			return null;
		}

		let parsed;
		try {
			parsed = await this.parseDocument(link.path);
		}
		catch (e) {
			// Often a file that Word is in the middle of saving; try again next time
			this.log(`Could not read ${link.path}: ${e}`);
			if (force) setStatus("error", String(e.message || e));
			return force ? { problem: true, text: `${fileName}: could not be read (${e.message || e})` } : null;
		}

		const { found, unmatched } = await this.resolveItems(parsed.items);
		const result = await this.applyToCollection(collection, found, link, parsed);
		result.unmatched = unmatched;

		link.lastMtime = stat.lastModified;
		link.lastSync = Date.now();
		link.status = result.warning ? "warning" : "ok";
		link.message = result.warning || "";
		link.lastResult = this.storableResult(result);
		this.updateLink(link);

		const bits = [];
		if (result.added) bits.push(`${result.added} added`);
		if (result.removed) bits.push(`${result.removed} removed`);
		if (unmatched.length) bits.push(`${unmatched.length} not found`);
		if (result.warning) bits.push("no citations found, nothing removed");
		return {
			changed: !!(result.added || result.removed || result.warning),
			text: `${fileName} > ${collection.name}: ` + (bits.length ? bits.join(", ") : "up to date")
		};
	},

	notify(lines) {
		try {
			const pw = new Zotero.ProgressWindow({ closeOnClick: true });
			pw.changeHeadline(this.TITLE);
			for (const line of lines) pw.addDescription(line);
			pw.show();
			pw.startCloseTimer(8000);
		}
		catch (e) {
			Zotero.logError(e);
		}
	},

	showError(e) {
		Zotero.logError(e);
		Services.prompt.alert(Zotero.getMainWindow(), this.TITLE, "Something went wrong:\n\n" + (e.message || e));
	},

	// ---------------------------------------------------------------- ZIP export

	async exportCollectionPDFs(win, collection) {
		let includeSub = false;
		if (collection.hasChildCollections()) {
			const check = { value: !!Zotero.Prefs.get(this.PREF_ZIP_SUB, true) };
			const ok = Services.prompt.confirmCheck(
				win,
				this.TITLE,
				`Export all PDFs in "${collection.name}" to one ZIP file?`,
				"Include subcollections",
				check
			);
			if (!ok) return;
			includeSub = check.value;
			Zotero.Prefs.set(this.PREF_ZIP_SUB, includeSub, true);
		}

		const { FilePicker } = ChromeUtils.importESModule("chrome://zotero/content/modules/filePicker.mjs");
		const fp = new FilePicker();
		fp.init(win, "Export PDFs to ZIP", fp.modeSave);
		fp.appendFilter("ZIP archive", "*.zip");
		fp.defaultExtension = "zip";
		fp.defaultString = Zotero.File.getValidFileName(collection.name) + ".zip";
		const rv = await fp.show();
		if (rv !== fp.returnOK && rv !== fp.returnReplace) return;
		let zipPath = fp.file;
		if (!/\.zip$/i.test(zipPath)) zipPath += ".zip";

		const attachments = this.collectPDFAttachments(collection, includeSub);
		if (!attachments.length) {
			Services.prompt.alert(win, this.TITLE, "No PDF attachments were found in this collection.");
			return;
		}

		const progress = new Zotero.ProgressWindow({ closeOnClick: false });
		progress.changeHeadline(this.TITLE);
		progress.addDescription(`Exporting ${attachments.length} PDFs...`);
		progress.show();

		const Ci = Components.interfaces;
		const zw = Components.classes["@mozilla.org/zipwriter;1"].createInstance(Ci.nsIZipWriter);
		// PR_RDWR | PR_CREATE_FILE | PR_TRUNCATE
		zw.open(Zotero.File.pathToFile(zipPath), 0x04 | 0x08 | 0x20);
		const usedNames = new Set();
		const missing = [];
		let count = 0;
		try {
			for (const att of attachments) {
				const path = await att.getFilePathAsync();
				if (!path) {
					missing.push(this.attachmentLabel(att));
					continue;
				}
				const name = this.uniqueName(PathUtils.filename(path), usedNames);
				// PDFs are already compressed, so store them as they are
				zw.addEntryFile(name, Ci.nsIZipWriter.COMPRESSION_NONE, Zotero.File.pathToFile(path), true);
				count++;
			}
			if (count) {
				await new Promise((resolve, reject) => {
					zw.processQueue({
						onStartRequest() {},
						onStopRequest(request, status) {
							if (typeof status !== "number" || Components.isSuccessCode(status)) resolve();
							else reject(new Error("Writing the ZIP file failed (" + status + ")"));
						}
					}, null);
				});
			}
		}
		finally {
			try {
				zw.close();
			}
			catch (e) {}
			progress.close();
		}

		if (!count) {
			await IOUtils.remove(zipPath, { ignoreAbsent: true });
		}

		const lines = [count
			? `Exported ${count} PDF${count === 1 ? "" : "s"} to ${PathUtils.filename(zipPath)}.`
			: "No PDF files could be found on disk, so no ZIP file was created."];
		if (missing.length) {
			lines.push("", `File not found (${missing.length}):`);
			for (const m of missing.slice(0, 15)) lines.push("  - " + m);
			if (missing.length > 15) lines.push(`  ...and ${missing.length - 15} more`);
			lines.push("", "If your PDFs are in Google Drive, check that Drive is running and the files are available.");
		}
		Services.prompt.alert(win, this.TITLE, lines.join("\n"));
	},

	collectPDFAttachments(collection, includeSub) {
		const collections = [collection];
		if (includeSub) collections.push(...Zotero.Collections.getByParent(collection.id, true));
		const itemIDs = new Set();
		for (const c of collections) {
			for (const id of c.getChildItems(true)) itemIDs.add(id);
		}
		const result = [];
		const seen = new Set();
		const add = (att) => {
			if (!att || seen.has(att.id) || att.deleted) return;
			if (!att.isPDFAttachment()) return;
			if (att.attachmentLinkMode === Zotero.Attachments.LINK_MODE_LINKED_URL) return;
			seen.add(att.id);
			result.push(att);
		};
		for (const item of Zotero.Items.get([...itemIDs])) {
			if (item.deleted) continue;
			if (item.isAttachment()) add(item);
			else if (item.isRegularItem()) {
				for (const attID of item.getAttachments()) add(Zotero.Items.get(attID));
			}
		}
		return result;
	},

	attachmentLabel(att) {
		const parent = att.parentItem;
		const title = parent ? parent.getDisplayTitle() : att.getField("title");
		return title.length > 80 ? title.slice(0, 77) + "..." : title;
	},

	uniqueName(name, used) {
		let candidate = name;
		const dot = name.lastIndexOf(".");
		const base = dot > 0 ? name.slice(0, dot) : name;
		const ext = dot > 0 ? name.slice(dot) : "";
		let n = 2;
		while (used.has(candidate.toLowerCase())) {
			candidate = `${base}_${n++}${ext}`;
		}
		used.add(candidate.toLowerCase());
		return candidate;
	},

	// ---------------------------------------------------------------- settings pane

	PrefPane: {
		_observer: null,

		init(root) {
			const wc = Zotero.WordCollections;
			const doc = root.ownerDocument;
			const container = root.querySelector("#wc-links");
			const render = () => wc.PrefPane.render(doc, container);
			render();
			const observer = { observe: () => render() };
			Services.obs.addObserver(observer, "word-collections-links-changed");
			doc.defaultView.addEventListener("unload", () => {
				Services.obs.removeObserver(observer, "word-collections-links-changed");
			});
			root.querySelector("#wc-sync-all").addEventListener("command", () => {
				wc.syncAll({ quiet: false, force: true }).catch(e => wc.showError(e));
			});
		},

		render(doc, container) {
			const wc = Zotero.WordCollections;
			const HTML = "http://www.w3.org/1999/xhtml";
			const el = (tag, attrs = {}, text) => {
				const e = doc.createElementNS(HTML, tag);
				for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
				if (text !== undefined) e.textContent = text;
				return e;
			};
			container.replaceChildren();
			const links = wc.getLinks();
			if (!links.length) {
				container.append(el("p", { class: "wc-empty" },
					"No linked documents yet. Use Tools > New Collection from Word Document, "
					+ "or right-click a collection > Add Citations from Word Document, and tick \"Keep synced\"."));
				return;
			}
			const table = el("table", { class: "wc-table" });
			const head = el("tr");
			for (const h of ["Document", "Collection", "Mode", "Last synced", "Status", ""]) head.append(el("th", {}, h));
			table.append(head);

			for (const link of links) {
				const tr = el("tr");
				const collection = wc.getCollectionForLink(link);

				const docCell = el("td", { title: link.path }, PathUtils.filename(link.path));
				tr.append(docCell);
				tr.append(el("td", {}, collection ? collection.name : "(deleted)"));

				const modeCell = el("td");
				const select = doc.createXULElement("menulist");
				select.setAttribute("native", "true");
				const popup = doc.createXULElement("menupopup");
				for (const [value, label] of [["add", "Add only"], ["mirror", "Mirror"]]) {
					const mi = doc.createXULElement("menuitem");
					mi.setAttribute("value", value);
					mi.setAttribute("label", label);
					// The menulist isn't in the document yet, so mark the choice on the item
					if (value === (link.mode === "mirror" ? "mirror" : "add")) {
						mi.setAttribute("selected", "true");
						select.setAttribute("label", label);
						select.setAttribute("value", value);
					}
					popup.append(mi);
				}
				select.append(popup);
				select.addEventListener("command", () => {
					const l = wc.getLinks().find(x => x.id === link.id);
					if (!l || l.mode === select.value) return;
					l.mode = select.value;
					wc.updateLink(l);
				});
				modeCell.append(select);
				tr.append(modeCell);

				tr.append(el("td", {}, link.lastSync ? new Date(link.lastSync).toLocaleString() : "never"));

				const statusText = {
					"ok": "OK",
					"warning": "Warning",
					"file-missing": "Document not found",
					"collection-missing": "Collection deleted",
					"error": "Error"
				}[link.status] || "-";
				const r = link.lastResult;
				let detail = link.message || "";
				if (r) {
					detail += (detail ? " " : "") + `${r.references} references, ${r.unmatched.length} not found.`;
					if (r.unmatched.length) detail += " Not found: " + r.unmatched.map(u => u.label).join("; ");
				}
				tr.append(el("td", { title: detail }, statusText + (r && r.unmatched.length ? ` (${r.unmatched.length} not found)` : "")));

				const actions = el("td", { class: "wc-actions" });
				const syncBtn = el("button", {}, "Sync now");
				syncBtn.addEventListener("click", async () => {
					const l = wc.getLinks().find(x => x.id === link.id);
					if (!l) return;
					try {
						const s = await wc.syncLink(l, { force: true });
						Services.prompt.alert(doc.defaultView, wc.TITLE, s ? s.text : "Nothing to do.");
					}
					catch (e) {
						wc.showError(e);
					}
				});
				const relinkBtn = el("button", {}, "Relink...");
				relinkBtn.addEventListener("click", () => wc.PrefPane.relink(doc.defaultView, link.id));
				const unlinkBtn = el("button", {}, "Unlink");
				unlinkBtn.addEventListener("click", () => {
					const ok = Services.prompt.confirm(doc.defaultView, wc.TITLE,
						`Stop syncing ${PathUtils.filename(link.path)}? The collection and its items stay as they are.`);
					if (ok) wc.removeLink(link.id);
				});
				actions.append(syncBtn, relinkBtn, unlinkBtn);
				tr.append(actions);
				table.append(tr);
			}
			container.append(table);
		},

		async relink(win, linkID) {
			const wc = Zotero.WordCollections;
			const { FilePicker } = ChromeUtils.importESModule("chrome://zotero/content/modules/filePicker.mjs");
			const fp = new FilePicker();
			fp.init(win, "Choose the moved or renamed Word document", fp.modeOpen);
			fp.appendFilter("Word documents", "*.docx");
			const rv = await fp.show();
			if (rv !== fp.returnOK) return;
			const link = wc.getLinks().find(x => x.id === linkID);
			if (!link) return;
			link.path = fp.file;
			link.lastMtime = 0;
			wc.updateLink(link);
			try {
				await wc.syncLink(link, { force: true });
			}
			catch (e) {
				wc.showError(e);
			}
		}
	}
};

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
	_linkIndex: new Map(),
	_linksObserver: null,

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
		this.rebuildLinkIndex();
		this._linksObserver = {
			observe: () => {
				this.rebuildLinkIndex();
				this.refreshCollectionTrees();
			}
		};
		Services.obs.addObserver(this._linksObserver, "word-collections-links-changed");
		this.registerMenus();
		Zotero.PreferencePanes.register({
			pluginID: this.id,
			src: this.rootURI + "content/preferences.xhtml",
			scripts: [this.rootURI + "content/prefPane.js"],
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
		if (this._linksObserver) {
			Services.obs.removeObserver(this._linksObserver, "word-collections-links-changed");
			this._linksObserver = null;
		}
		for (const win of Zotero.getMainWindows()) this.removeFromWindow(win);
		delete Zotero.WordCollections;
	},

	addToWindow(window) {
		const doc = window.document;
		window.MozXULElement.insertFTLIfNeeded("zotero-word-collections.ftl");
		if (!doc.getElementById("word-collections-style")) {
			const link = doc.createElement("link");
			link.id = "word-collections-style";
			link.rel = "stylesheet";
			link.type = "text/css";
			link.href = this.rootURI + "content/collection-badge.css";
			doc.documentElement.appendChild(link);
		}
		this.patchCollectionTrees(window).catch(e => Zotero.logError(e));
	},

	removeFromWindow(window) {
		const doc = window.document;
		const ftl = doc.querySelector('[href="zotero-word-collections.ftl"]');
		if (ftl) ftl.remove();
		const style = doc.getElementById("word-collections-style");
		if (style) style.remove();
		for (const view of this.collectionViews(window)) this.unpatchView(view);
	},

	// ---------------------------------------------------------------- synced-collection badge

	/**
	 * The collection trees of a main window. Zotero 11 can have one per library
	 * tab, including none. Zotero 10 has exactly one.
	 */
	collectionViews(win) {
		const pane = win.ZoteroPane;
		if (!pane) return [];
		const views = pane.libraryViews
			? pane.libraryViews.map(v => v.collectionsView)
			: [pane.collectionsView];
		return views.filter(Boolean);
	},

	/**
	 * Zotero has no API for collection icons, so the collection tree's icon
	 * builder is wrapped on the tree instance. It adds a class that the
	 * stylesheet turns into a small badge on the icon. Removing the wrapper
	 * restores the original behaviour.
	 */
	async patchCollectionTrees(win) {
		try {
			await Zotero.uiReadyPromise;
		}
		catch (e) {}
		// In Zotero 11, trees that load later arrive through onLibraryViewLoad.
		// Zotero 10 has no such hook, so wait for its one tree.
		for (let i = 0; i < 50 && win.ZoteroPane && !win.ZoteroPane.libraryViews
				&& !win.ZoteroPane.collectionsView; i++) {
			await Zotero.Promise.delay(200);
		}
		for (const view of this.collectionViews(win)) this.patchView(win, view);
	},

	patchView(win, view) {
		if (!view || view._wcPatched) return;
		const original = view._getIcon;
		const wc = this;
		view._getIcon = function (index) {
			const icon = original.call(this, index);
			try {
				wc.decorateIcon(this, index, icon);
			}
			catch (e) {
				Zotero.logError(e);
			}
			return icon;
		};
		view._wcPatched = true;
		// Item counts are worked out when the pointer enters a row, so nothing
		// is computed for rows that are never hovered.
		const container = win.document.getElementById(view.id || "collection-tree");
		if (container) {
			const handler = (event) => {
				try {
					const rowEl = event.target.closest && event.target.closest(".row");
					if (!rowEl) return;
					const m = /-row-(\d+)$/.exec(rowEl.id || "");
					if (!m) return;
					const row = view.getRow(Number(m[1]));
					if (!row || !row.isCollection || !row.isCollection()) {
						rowEl.removeAttribute("title");
						return;
					}
					rowEl.title = wc.collectionTooltip(row.ref);
				}
				catch (e) {
					Zotero.logError(e);
				}
			};
			container.addEventListener("mouseover", handler);
			view._wcHover = { container, handler };
		}
		if (view.tree) view.tree.invalidate();
	},

	unpatchView(view) {
		try {
			if (!view || !view._wcPatched) return;
			delete view._getIcon;
			delete view._wcPatched;
			if (view._wcHover) {
				view._wcHover.container.removeEventListener("mouseover", view._wcHover.handler);
				delete view._wcHover;
			}
			if (view.tree) view.tree.invalidate();
		}
		catch (e) {
			Zotero.logError(e);
		}
	},

	refreshCollectionTrees() {
		for (const win of Zotero.getMainWindows()) {
			for (const view of this.collectionViews(win)) {
				try {
					if (view.tree) view.tree.invalidate();
				}
				catch (e) {}
			}
		}
	},

	decorateIcon(view, index, icon) {
		const row = view.getRow(index);
		if (!row || !row.isCollection || !row.isCollection()) return;
		const links = this.getLinksForCollection(row.ref);
		if (!links.length) return;
		icon.classList.add("wc-synced");
		if (links.some(l => ["file-missing", "error", "warning", "collection-missing"].includes(l.status))) icon.classList.add("wc-warning");
	},

	syncLines(links) {
		const lines = [];
		for (const l of links) {
			const name = PathUtils.filename(l.path);
			if (l.status === "file-missing") {
				lines.push(`Word document not found: ${name}`);
			}
			else if (l.status === "error" || l.status === "warning") {
				lines.push(`Synced with Word: ${name} (needs attention)`);
			}
			else {
				lines.push(`Synced with Word: ${name} (${l.mode === "mirror" ? "mirror" : "add only"})`);
			}
		}
		return lines;
	},

	/** Number of regular items (not stand-alone notes or attachments) in a set of ids. */
	countRegularItems(ids) {
		let n = 0;
		for (const id of ids) {
			const item = Zotero.Items.get(id);
			if (item && item.isRegularItem()) n++;
		}
		return n;
	},

	collectionTooltip(collection) {
		const lines = [];
		const own = new Set(collection.getChildItems(true) || []);
		const ownCount = this.countRegularItems(own);
		let text = ownCount === 1 ? "1 item" : `${ownCount} items`;
		const subs = collection.getDescendents(false, "collection") || [];
		if (subs.length) {
			const all = new Set(own);
			for (const sub of subs) {
				const c = Zotero.Collections.get(sub.id);
				if (!c) continue;
				for (const id of c.getChildItems(true) || []) all.add(id);
			}
			text += ` (${this.countRegularItems(all)} with subcollections)`;
		}
		lines.push(text);
		lines.push(...this.syncLines(this.getLinksForCollection(collection)));
		return lines.join("\n");
	},

	rebuildLinkIndex() {
		const index = new Map();
		for (const l of this.getLinks()) {
			if (!l.sync) continue;
			const key = l.libraryID + "/" + l.collectionKey;
			if (!index.has(key)) index.set(key, []);
			index.get(key).push(l);
		}
		this._linkIndex = index;
	},

	getLinksForCollection(collection) {
		return this._linkIndex.get(collection.libraryID + "/" + collection.key) || [];
	},

	// ---------------------------------------------------------------- menus

	registerMenus() {
		// Zotero's own menu icon set, so the items look like the built-in ones
		const icon = name => "chrome://zotero/skin/16/universal/" + name + ".svg";
		const singleCollection = (context) => {
			const rows = context.collectionTreeRows || [];
			return rows.length === 1 && rows[0].isCollection() ? rows[0].ref : null;
		};
		const act = action => (event, context) => {
			const collection = singleCollection(context);
			if (collection) {
				this.collectionMenuAction(action, collection).catch(e => this.showError(e));
			}
		};

		this._menuIDs.push(Zotero.MenuManager.registerMenu({
			menuID: "word-collections-tools",
			pluginID: this.id,
			target: "main/menubar/tools",
			menus: [
				{
					menuType: "menuitem",
					l10nID: "wc-menu-from-word",
					icon: icon("new-collection"),
					onCommand: () => this.openLinkDialog(Zotero.getMainWindow(), null)
				},
				{
					menuType: "menuitem",
					l10nID: "wc-menu-sync-now",
					icon: icon("sync"),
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
					icon: icon("new-collection"),
					onShowing: (event, context) => context.setVisible(!!singleCollection(context)),
					onCommand: (event, context) => {
						const collection = singleCollection(context);
						if (collection) this.openLinkDialog(Zotero.getMainWindow(), collection);
					}
				},
				{
					menuType: "submenu",
					l10nID: "wc-menu-linked",
					icon: icon("link"),
					onShowing: (event, context) => {
						const c = singleCollection(context);
						context.setVisible(!!c && this.getLinksForCollection(c).length > 0);
					},
					menus: [
						{ menuType: "menuitem", l10nID: "wc-menu-open-doc", icon: icon("page"), onCommand: act("open") },
						{ menuType: "menuitem", l10nID: "wc-menu-show-doc", icon: icon("folder-open"), onCommand: act("show") },
						{ menuType: "menuitem", l10nID: "wc-menu-sync-doc", icon: icon("sync"), onCommand: act("sync") },
						{ menuType: "separator" },
						{ menuType: "menuitem", l10nID: "wc-menu-relink-doc", icon: icon("refresh"), onCommand: act("relink") },
						{ menuType: "menuitem", l10nID: "wc-menu-stop-sync", icon: icon("unlink"), onCommand: act("stop") }
					]
				},
				{
					menuType: "menuitem",
					l10nID: "wc-menu-export-zip",
					icon: icon("export"),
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
		this.rebuildLinkIndex();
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

	normPath(p) {
		return Zotero.isWin ? p.toLowerCase() : p;
	},

	samePath(a, b) {
		return this.normPath(a) === this.normPath(b);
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
			link.refKeys = this.parser.refKeys(parsed);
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
			// Look for a renamed or moved copy when the file first goes missing,
			// and whenever the person asks for a sync themselves
			if (link.status !== "file-missing" || force) {
				const relinked = await this.handleMissingDocument(link, { interactive: force });
				if (relinked) {
					const fresh = this.getLinks().find(l => l.id === link.id);
					return fresh ? this.syncLink(fresh, { force: true }) : null;
				}
			}
			// handleMissingDocument may have stored declined candidates on a newer copy
			const latest = this.freshLink(link);
			if (latest) link.declined = latest.declined;
			const isNew = setStatus("file-missing", "The document was moved, renamed or deleted.");
			return {
				problem: isNew,
				text: `${fileName}: document not found. Right-click the collection > Linked Word Document > Relink.`
			};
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

		link.refKeys = this.parser.refKeys(parsed);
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

	// ---------------------------------------------------------------- linked document actions

	/**
	 * Ask which linked document to act on when a collection has several.
	 */
	chooseLinks(win, links, text, allowAll) {
		if (links.length === 1) return links;
		const names = links.map(l => PathUtils.filename(l.path));
		if (allowAll) names.push("All of them");
		const sel = {};
		if (!Services.prompt.select(win, this.TITLE, text, names, sel)) return [];
		if (allowAll && sel.value === links.length) return links;
		return [links[sel.value]];
	},

	freshLink(link) {
		return this.getLinks().find(l => l.id === link.id) || null;
	},

	/**
	 * The document's path if the file is there. If it is not, look for a moved
	 * copy and, failing that, offer to choose it.
	 */
	async existingPath(link) {
		if (await IOUtils.exists(link.path)) return link.path;
		if (!(await this.handleMissingDocument(link, { interactive: true }))) return null;
		const fresh = this.freshLink(link);
		return fresh && (await IOUtils.exists(fresh.path)) ? fresh.path : null;
	},

	async collectionMenuAction(action, collection) {
		const win = Zotero.getMainWindow();
		const links = this.getLinksForCollection(collection);
		if (!links.length) return;

		switch (action) {
			case "open":
			case "show": {
				const [link] = this.chooseLinks(win, links, "Which document?", false);
				if (!link) return;
				const path = await this.existingPath(link);
				if (!path) return;
				if (action === "open") Zotero.launchFile(path);
				else await Zotero.File.reveal(path);
				break;
			}
			case "sync": {
				const lines = [];
				for (const l of links) {
					const s = await this.syncLink(this.freshLink(l) || l, { force: true });
					if (s) lines.push(s.text);
				}
				Services.prompt.alert(win, this.TITLE, lines.join("\n") || "Nothing to do.");
				break;
			}
			case "relink": {
				const [link] = this.chooseLinks(win, links, "Relink which document?", false);
				if (link) await this.relinkInteractive(win, link);
				break;
			}
			case "stop": {
				const chosen = this.chooseLinks(win, links, "Stop syncing with which document?", true);
				if (!chosen.length) return;
				const names = chosen.map(l => PathUtils.filename(l.path)).join(", ");
				const ok = Services.prompt.confirm(win, this.TITLE,
					`Stop syncing "${collection.name}" with ${names}?\n\n`
					+ "The collection and its items stay as they are. Changes in Word will no longer be picked up.");
				if (!ok) return;
				for (const l of chosen) this.removeLink(l.id);
				break;
			}
		}
	},

	// ---------------------------------------------------------------- moved or renamed documents

	applyNewPath(linkID, newPath) {
		const l = this.getLinks().find(x => x.id === linkID);
		if (!l) return;
		l.path = newPath;
		l.lastMtime = 0; // read it again at the next sync
		l.status = "ok";
		l.message = "";
		l.declined = [];
		this.updateLink(l);
	},

	/**
	 * Called when a linked document can't be found. Looks nearby for a renamed
	 * or moved copy. Resolves to true if the link now points to a document.
	 */
	async handleMissingDocument(link, { interactive }) {
		const win = Zotero.getMainWindow();
		const name = PathUtils.filename(link.path);
		let found = null;
		try {
			found = await this.findMovedDocument(link);
		}
		catch (e) {
			Zotero.logError(e);
		}

		if (found) {
			const newName = PathUtils.filename(found.path);
			if (found.confidence === "exact") {
				this.applyNewPath(link.id, found.path);
				this.notify([`${name} was moved or renamed. Now synced with ${newName}.`]);
				return true;
			}
			const ok = Services.prompt.confirm(win, this.TITLE,
				`${name} was not found.\n\n${newName} (in ${PathUtils.parent(found.path)}) cites the same references.\n\n`
				+ "Is this the same document? OK keeps the sync going with it.");
			if (ok) {
				this.applyNewPath(link.id, found.path);
				return true;
			}
			const l = this.freshLink(link);
			if (l) {
				l.declined = [...(l.declined || []), found.path];
				this.updateLink(l);
			}
		}

		if (interactive) {
			const choose = Services.prompt.confirm(win, this.TITLE,
				`${name} was not found and no moved copy could be located automatically.\n\nChoose the document yourself?`);
			if (choose) return this.relinkInteractive(win, link, { sync: false });
		}
		return false;
	},

	/**
	 * Look near the old location for the same document under another name or
	 * in another folder. Renaming or moving a file keeps its modification time,
	 * which is the strongest hint. Otherwise documents modified since are
	 * compared by the references they cite.
	 * @return {Promise<{path: string, confidence: 'exact'|'likely'}|null>}
	 */
	async findMovedDocument(link) {
		const keys = link.refKeys || [];
		const oldDir = PathUtils.parent(link.path);
		const oldNorm = this.normPath(link.path);
		const others = new Set(this.getLinks().filter(l => l.id !== link.id).map(l => this.normPath(l.path)));
		const declined = new Set((link.declined || []).map(p => this.normPath(p)));

		// First folder at or above the old one that still exists
		let root = oldDir;
		for (let up = 0; root && up < 3 && !(await IOUtils.exists(root)); up++) {
			root = PathUtils.parent(root);
		}
		if (!root || !(await IOUtils.exists(root))) return null;

		const files = [];
		const seen = new Set();
		await this.scanForDocx(root, 2, files, seen);
		if (root === oldDir && PathUtils.parent(oldDir)) await this.scanForDocx(PathUtils.parent(oldDir), 1, files, seen);

		const candidates = files.filter((f) => {
			const n = this.normPath(f.path);
			return n !== oldNorm && !others.has(n) && !declined.has(n);
		});
		if (!candidates.length) return null;

		const score = async (c) => {
			try {
				return this.parser.containment(keys, this.parser.refKeys(await this.parseDocument(c.path)));
			}
			catch (e) {
				return -1;
			}
		};

		if (link.lastMtime) {
			const same = candidates.filter(c => c.mtime === link.lastMtime);
			const verified = [];
			for (const c of same) {
				if (!keys.length || (await score(c)) >= 0.8) verified.push(c);
			}
			if (verified.length === 1) return { path: verified[0].path, confidence: "exact" };
			if (verified.length > 1) {
				const sameFolder = verified.find(c => PathUtils.parent(c.path) === oldDir);
				return { path: (sameFolder || verified[0]).path, confidence: "likely" };
			}
		}

		if (!keys.length) return null;
		const recent = candidates.filter(c => c.mtime >= (link.lastMtime || 0))
			.sort((a, b) => b.mtime - a.mtime)
			.slice(0, 40);
		const scored = [];
		for (const c of recent) scored.push({ path: c.path, containment: await score(c) });
		const best = this.parser.pickBestCandidate(scored);
		return best ? { path: best.path, confidence: "likely" } : null;
	},

	async scanForDocx(dir, depth, files, seen) {
		if (seen.has(dir) || seen.size > 80 || files.length > 400) return;
		seen.add(dir);
		let children;
		try {
			children = await IOUtils.getChildren(dir);
		}
		catch (e) {
			return;
		}
		if (children.length > 3000) return;
		const subdirs = [];
		for (const p of children) {
			const name = PathUtils.filename(p);
			let st;
			try {
				st = await IOUtils.stat(p);
			}
			catch (e) {
				continue;
			}
			if (st.type === "directory") {
				if (depth > 0 && !/^[.$]/.test(name) && name !== "node_modules") subdirs.push(p);
			}
			else if (/\.docx$/i.test(name) && !name.startsWith("~$") && st.size < 100e6) {
				files.push({ path: p, mtime: st.lastModified });
			}
		}
		for (const d of subdirs) await this.scanForDocx(d, depth - 1, files, seen);
	},

	async relinkInteractive(win, link, { sync = true } = {}) {
		const { FilePicker } = ChromeUtils.importESModule("chrome://zotero/content/modules/filePicker.mjs");
		const fp = new FilePicker();
		fp.init(win, "Choose the moved or renamed Word document", fp.modeOpen);
		fp.appendFilter("Word documents", "*.docx");
		const rv = await fp.show();
		if (rv !== fp.returnOK) return false;
		return this.relinkTo(win, link, fp.file, { sync });
	},

	/**
	 * Point a link at another file. Asks first if the file cites none of the
	 * references of the old document, since mirror mode would then remove the
	 * items that the sync added earlier.
	 */
	async relinkTo(win, link, newPath, { sync = true } = {}) {
		let parsed;
		try {
			parsed = await this.parseDocument(newPath);
		}
		catch (e) {
			Services.prompt.alert(win, this.TITLE, "That file could not be read as a Word document.\n\n" + (e.message || e));
			return false;
		}
		const current = this.freshLink(link) || link;
		if ((current.refKeys || []).length
				&& this.parser.containment(current.refKeys, this.parser.refKeys(parsed)) === 0) {
			let msg = `${PathUtils.filename(newPath)} cites none of the references of ${PathUtils.filename(current.path)}. Link it anyway?`;
			if (current.mode === "mirror") {
				msg += "\n\nIn mirror mode, items that the sync added earlier and that this document does not cite will be removed from the collection.";
			}
			if (!Services.prompt.confirm(win, this.TITLE, msg)) return false;
		}
		this.applyNewPath(link.id, newPath);
		if (sync) {
			const fresh = this.freshLink(link);
			if (fresh) await this.syncLink(fresh, { force: true });
		}
		return true;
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
			const link = wc.getLinks().find(x => x.id === linkID);
			if (!link) return;
			try {
				await wc.relinkInteractive(win, link);
			}
			catch (e) {
				wc.showError(e);
			}
		}
	}
};

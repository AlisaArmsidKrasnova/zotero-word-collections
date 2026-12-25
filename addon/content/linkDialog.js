/* global Zotero, ChromeUtils, PathUtils */

var WordCollectionsDialog = {
	io: null,

	$(id) {
		return document.getElementById(id);
	},

	onLoad() {
		this.io = window.arguments[0];
		this.fillCollectionLists();

		const preselected = this.io.collectionID;
		if (preselected) {
			this.$("wc-target-existing").checked = true;
			this.$("wc-existing").value = String(preselected);
		}

		this.$("wc-browse").addEventListener("click", () => this.browse());
		for (const id of ["wc-target-new", "wc-target-existing", "wc-sync"]) {
			this.$(id).addEventListener("change", () => this.updateState());
		}
		document.addEventListener("dialogaccept", event => this.onAccept(event));
		this.updateState();
		window.sizeToContent();
	},

	/**
	 * Fill both lists with every editable library and its collections, indented.
	 * Values: "L<libraryID>" for a library, "<collectionID>" for a collection.
	 */
	fillCollectionLists() {
		const parentSelect = this.$("wc-parent");
		const existingSelect = this.$("wc-existing");
		const libraries = Zotero.Libraries.getAll().filter(lib =>
			lib.editable && (lib.libraryType === "user" || lib.libraryType === "group"));

		const addItem = (menulist, value, label, disabled) => {
			const mi = document.createXULElement("menuitem");
			mi.setAttribute("value", value);
			mi.setAttribute("label", label);
			if (disabled) mi.setAttribute("disabled", "true");
			menulist.menupopup.append(mi);
			return mi;
		};

		for (const lib of libraries) {
			addItem(parentSelect, "L" + lib.libraryID, lib.name, false);
			addItem(existingSelect, "L" + lib.libraryID, lib.name, true);
			for (const c of Zotero.Collections.getByLibrary(lib.libraryID, true)) {
				const label = "\u00a0\u00a0\u00a0\u00a0".repeat((c.level || 0) + 1) + c.name;
				addItem(parentSelect, String(c.id), label, false);
				addItem(existingSelect, String(c.id), label, false);
			}
		}
		parentSelect.value = "L" + (this.io.libraryID || Zotero.Libraries.userLibraryID);
		// Pick the first real collection in the "existing" list by default
		const firstCollection = [...existingSelect.menupopup.children].find(mi => !mi.hasAttribute("disabled"));
		if (firstCollection) existingSelect.value = firstCollection.getAttribute("value");
		else this.$("wc-target-existing").disabled = true;
	},

	async browse() {
		const { FilePicker } = ChromeUtils.importESModule("chrome://zotero/content/modules/filePicker.mjs");
		const fp = new FilePicker();
		fp.init(window, "Choose a Word document", fp.modeOpen);
		fp.appendFilter("Word documents", "*.docx");
		const rv = await fp.show();
		if (rv !== fp.returnOK) return;
		this.$("wc-path").value = fp.file;
		const name = this.$("wc-name");
		if (!name.value.trim()) {
			name.value = PathUtils.filename(fp.file).replace(/\.docx$/i, "");
		}
		this.updateState();
	},

	updateState() {
		const isNew = this.$("wc-target-new").checked;
		this.$("wc-name").disabled = !isNew;
		this.$("wc-parent").disabled = !isNew;
		this.$("wc-existing").disabled = isNew;
		const sync = this.$("wc-sync").checked;
		this.$("wc-mode-add").disabled = !sync;
		this.$("wc-mode-mirror").disabled = !sync;
		this.$("wc-mode-box").classList.toggle("wc-disabled", !sync);
		this.$("wc-error").hidden = true;
	},

	showError(msg) {
		const e = this.$("wc-error");
		e.textContent = msg;
		e.hidden = false;
		window.sizeToContent();
	},

	onAccept(event) {
		const path = this.$("wc-path").value;
		if (!path) {
			event.preventDefault();
			this.showError("Choose a Word document first.");
			return;
		}
		const out = {
			path,
			target: this.$("wc-target-new").checked ? "new" : "existing",
			sync: this.$("wc-sync").checked,
			mode: this.$("wc-mode-mirror").checked ? "mirror" : "add"
		};
		if (out.target === "new") {
			out.name = this.$("wc-name").value.trim();
			if (!out.name) {
				event.preventDefault();
				this.showError("Enter a name for the new collection.");
				return;
			}
			const parent = this.$("wc-parent").value;
			if (parent.startsWith("L")) {
				out.libraryID = parseInt(parent.slice(1), 10);
				out.parentID = null;
			}
			else {
				const c = Zotero.Collections.get(parseInt(parent, 10));
				out.libraryID = c.libraryID;
				out.parentID = c.id;
			}
		}
		else {
			const value = this.$("wc-existing").value;
			if (!value || value.startsWith("L")) {
				event.preventDefault();
				this.showError("Choose a collection.");
				return;
			}
			out.collectionID = parseInt(value, 10);
		}
		this.io.dataOut = out;
	}
};

window.addEventListener("load", () => WordCollectionsDialog.onLoad(), { once: true });

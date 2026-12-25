/* global Zotero, Services, Components */
var WordCollections;
var chromeHandle;
// The plugin's own global scope, where the other scripts are loaded
var scope = this;

function install() {}

async function startup({ id, version, rootURI }) {
	const aomStartup = Components.classes["@mozilla.org/addons/addon-manager-startup;1"]
		.getService(Components.interfaces.amIAddonManagerStartup);
	const manifestURI = Services.io.newURI(rootURI + "manifest.json");
	chromeHandle = aomStartup.registerChrome(manifestURI, [
		["content", "zotero-word-collections", "content/"]
	]);

	for (const script of ["docxParser.js", "wordCollections.js"]) {
		// allowUnsafeURL: Zotero 11 otherwise refuses scripts inside the .xpi
		Services.scriptloader.loadSubScriptWithOptions(rootURI + "content/" + script, {
			target: scope,
			ignoreCache: true,
			allowUnsafeURL: true
		});
	}
	WordCollections.init({ id, version, rootURI, parser: WordCollectionsParser });
	await WordCollections.startup();
}

function onMainWindowLoad({ window }) {
	WordCollections.addToWindow(window);
}

function onMainWindowUnload({ window }) {
	WordCollections.removeFromWindow(window);
}

// Zotero 11 only: a collection tree was opened or closed
function onLibraryViewLoad({ window, libraryView }) {
	WordCollections?.patchView(window, libraryView.collectionsView);
}

function onLibraryViewUnload({ libraryView }) {
	WordCollections?.unpatchView(libraryView.collectionsView);
}

function shutdown() {
	if (WordCollections) {
		WordCollections.shutdown();
		WordCollections = undefined;
	}
	if (chromeHandle) {
		chromeHandle.destruct();
		chromeHandle = null;
	}
}

function uninstall() {}

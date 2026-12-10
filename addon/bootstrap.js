/* global Zotero, Services, Components */
var WordCollections;
var chromeHandle;

function install() {}

async function startup({ id, version, rootURI }) {
	const aomStartup = Components.classes["@mozilla.org/addons/addon-manager-startup;1"]
		.getService(Components.interfaces.amIAddonManagerStartup);
	const manifestURI = Services.io.newURI(rootURI + "manifest.json");
	chromeHandle = aomStartup.registerChrome(manifestURI, [
		["content", "zotero-word-collections", "content/"]
	]);

	Services.scriptloader.loadSubScript(rootURI + "content/docxParser.js");
	Services.scriptloader.loadSubScript(rootURI + "content/wordCollections.js");
	WordCollections.init({ id, version, rootURI, parser: WordCollectionsParser });
	await WordCollections.startup();
}

function onMainWindowLoad({ window }) {
	WordCollections.addToWindow(window);
}

function onMainWindowUnload({ window }) {
	WordCollections.removeFromWindow(window);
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

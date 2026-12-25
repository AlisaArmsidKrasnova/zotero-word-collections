/* global Zotero */
// Fills the settings pane once Zotero has inserted it. Zotero sends a "load"
// event, which doesn't bubble, so it is caught on the way down.
document.addEventListener("load", (event) => {
	if (event.target.id === "word-collections-prefpane") {
		Zotero.WordCollections.PrefPane.init(event.target);
	}
}, true);

# Word Collections for Zotero

Tested on Windows.

A Zotero 10 and 11 plugin that:

1. **Builds a collection from a Word manuscript.** It reads the citations inserted with the Zotero Word plugin and puts the cited items into a new or existing collection.
2. **Keeps that collection in sync (optional, one way: Word to Zotero).** When you save the document in Word, the collection updates. Two modes:
   - **Add only:** new citations are added, nothing is removed.
   - **Mirror:** citations deleted in Word are also removed from the collection. Only items that the sync itself added are removed, never items you added by hand, and items are only taken out of the collection, never out of your library.
3. **Exports a collection's PDFs to one ZIP file**, with all PDFs at the top level (no folder per item). Linked files (e.g. in Google Drive) and stored files both work.

## Install

1. Download the latest `.xpi` from [Releases](../../releases).
2. In Zotero: Tools > Plugins, then the gear icon > Install Plugin From File, and choose the `.xpi`.

## Use

- **Tools > New Collection from Word Document…** opens the import dialog.
- **Right-click a collection > Add Citations from Word Document…** opens the same dialog with that collection selected.
- **Right-click a collection > Export PDFs to ZIP…** If the collection has subcollections, you can choose to include them.
- **Synced collections** show a small solid blue dot (the colour of the folder outline) on their icon (orange if the document can't be found). Hover over it to see the document name and sync mode.
- **Right-click a synced collection > Linked Word Document** to open the document, show it in its folder, sync now, relink a moved or renamed document, or stop syncing.
- **Hover over any collection** to see how many items it holds, and the total including subcollections when it has any. For synced collections the tooltip also names the linked Word document.
- **Zotero Settings > Word Collections** lists linked documents. You can change the sync mode, sync now, relink a moved or renamed document, or unlink.

Linked documents are checked every minute while Zotero is open, and once at startup. Only saved changes count.

### Renamed or moved documents

If a linked document disappears, the plugin looks for it in the same folder, its subfolders and neighbouring folders. A file that kept its modification time and cites the same references is relinked automatically. A weaker match (for example edited after the rename) is offered to you for confirmation. Otherwise use **Relink Moved or Renamed Document…**. If the document you pick cites none of the old references, you are asked before linking, because mirror mode would then remove items the sync added earlier.

### Good to know

- The document must use the Zotero Word plugin's default "Fields" storage. "Bookmarks" mode is also read but less tested.
- Citations deleted with Track Changes on count as deleted.
- If a synced document suddenly has no Zotero citations (for example after "Unlink Citations"), mirror mode removes nothing and shows a warning.
- Citations to items that are not in your library, or are in the trash, are listed as "not found".
- The plugin never writes to the Word document. It reads a temporary copy, so Word is never blocked from saving.

## Develop

```
node --test tests/*.test.js   # parser and sync-rule tests
scripts/build.sh               # builds build/word-collections-<version>.xpi
```

### Releasing

Pushing a version tag publishes a release and updates the auto-update file. From the repo folder:

```
scripts/release.sh 0.3.0
```

This sets the version in `addon/manifest.json`, runs the tests, commits, tags `v0.3.0` and pushes. GitHub Actions (`.github/workflows/release.yml`) then builds the `.xpi`, creates the GitHub release and writes `update.json` with the new version and file hash. Installed copies of the plugin check `update.json` and update themselves. The repository must be public for this to work.

You can also release from GitHub. Set the version in `addon/manifest.json`, then open Actions > Release > Run workflow on `main`.

When a new Zotero major version comes out and the plugin still works, raise `strict_max_version` (for example to `11.0.*`) in `addon/manifest.json` and in `update.json`, then release.

## Licence

MIT, see [LICENSE](LICENSE).

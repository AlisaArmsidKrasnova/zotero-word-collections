# Word Collections for Zotero

A Zotero 10 plugin that:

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
- **Zotero Settings > Word Collections** lists linked documents. You can change the sync mode, sync now, relink a moved or renamed document, or unlink.

Linked documents are checked every minute while Zotero is open, and once at startup. Only saved changes count.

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

To release: bump `version` in `addon/manifest.json` and `update.json`, build, and attach the `.xpi` to a GitHub release tagged `v<version>`.

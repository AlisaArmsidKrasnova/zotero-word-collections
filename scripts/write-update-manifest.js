// Writes the update manifest that installed copies of the plugin check.
// Usage: node scripts/write-update-manifest.js <version> <sha256> <owner/repo> <output file>
const fs = require("fs");
const [version, hash, repo, out] = process.argv.slice(2);
if (!version || !hash || !repo || !out) {
	console.error("Usage: write-update-manifest.js <version> <sha256> <owner/repo> <output>");
	process.exit(1);
}
const manifest = JSON.parse(fs.readFileSync("addon/manifest.json", "utf8"));
const zotero = manifest.applications.zotero;
const doc = {
	addons: {
		[zotero.id]: {
			updates: [
				{
					version,
					update_link: `https://github.com/${repo}/releases/download/v${version}/word-collections-${version}.xpi`,
					update_hash: `sha256:${hash}`,
					applications: {
						zotero: {
							strict_min_version: zotero.strict_min_version,
							strict_max_version: zotero.strict_max_version
						}
					}
				}
			]
		}
	}
};
fs.writeFileSync(out, JSON.stringify(doc, null, "\t") + "\n");
console.log(`Wrote ${out} for ${version}`);

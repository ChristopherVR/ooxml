import JSZip from 'jszip';

/** Give one output its own part table. Entries are shared until replaced, so
 * removing parts from a copy does not duplicate the deck's media in memory. */
export function exportArchive(zip: JSZip): JSZip {
	const output = new JSZip();
	output.files = Object.assign(Object.create(null), zip.files);
	return output;
}

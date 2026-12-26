import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { forgetSmartArtPartSources, restoreSmartArtParts } from './smartart-part-sources';

const DATA = 'ppt/diagrams/data1.xml';
const LAYOUT = 'ppt/diagrams/layout1.xml';
const RELS = 'ppt/diagrams/_rels/data1.xml.rels';
const paths = [DATA, LAYOUT, RELS];
const text = (zip: JSZip, path: string) => zip.file(path)?.async('string');

/** A package after a save that changed the data part and added its relationships. */
async function savedOnce(): Promise<JSZip> {
	const zip = new JSZip();
	zip.file(DATA, 'data').file(LAYOUT, 'layout');
	const written = await restoreSmartArtParts(zip, DATA, paths);
	zip.file(DATA, 'data edited').file(RELS, 'rels');
	await written();
	return zip;
}

describe('restoreSmartArtParts', () => {
	it('starts the next save from the parts the model was read from', async () => {
		const zip = await savedOnce();
		expect(await text(zip, DATA)).toBe('data edited');
		const written = await restoreSmartArtParts(zip, DATA, paths);
		expect(await text(zip, DATA)).toBe('data');
		expect(await text(zip, LAYOUT)).toBe('layout');
		expect(zip.file(RELS)).toBeNull();
		await written();
		// An undone change left nothing to restore.
		zip.file(DATA, 'data edited');
		await restoreSmartArtParts(zip, DATA, paths);
		expect(await text(zip, DATA)).toBe('data edited');
	});

	it('leaves a part alone that something else changed since', async () => {
		const zip = await savedOnce();
		zip.file(DATA, 'another diagram');
		await restoreSmartArtParts(zip, DATA, paths);
		expect(await text(zip, DATA)).toBe('another diagram');
	});

	it('takes the parts as they are when the model is read again', async () => {
		const zip = await savedOnce();
		forgetSmartArtPartSources(zip, DATA);
		await restoreSmartArtParts(zip, DATA, paths);
		expect(await text(zip, DATA)).toBe('data edited');
	});
});

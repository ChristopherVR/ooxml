import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import type { VisioShape } from './model';
import { buildXml, parseXml } from '../xml/index';
import { children, VISIO_NS } from './sheet';

/** Visio's Cross-Functional Flowchart template: its masters are Visio's own CFF masters. */
const template = () =>
	new Uint8Array(
		readFileSync(new URL('./__fixtures__/cross-functional-native.vsdx', import.meta.url)),
	);
const pageXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('visio/pages/page1.xml')!.async('string');

describe('text edits of a drawing that holds Visio CFF masters', () => {
	// A plain edit works on the parsed page (no copy of it); only lane commands copy the page.
	it('changes the text alone and gives the same result for the same input', async () => {
		const bytes = template();
		const before = await pageXml(bytes);
		const page = (await parseVsdx(bytes)).pages[0]!;
		const lane = page.shapes.find((shape: VisioShape) => shape.id === '6')!;
		expect(lane.masterId).toBeDefined();
		const edit = () =>
			editVsdx(bytes, [
				{ type: 'replace-plain-text', pageId: page.id, shapeId: '6', text: 'Renamed lane' },
			]);
		const first = await edit();
		const second = await edit();
		expect(second.bytes).toEqual(first.bytes);
		expect(first.changedParts).toEqual(['visio/pages/page1.xml']);
		const after = await pageXml(first.bytes);
		expect(after).toContain('Renamed lane');
		// Everything outside the edited shape's Text element is as it was.
		const withoutText = (xml: string) => {
			const root = parseXml(xml).documentElement;
			for (const shape of Array.from(root.getElementsByTagNameNS(VISIO_NS, 'Shape')))
				if (shape.getAttribute('ID') === '6')
					for (const text of children(shape, 'Text')) shape.removeChild(text);
			// The writer declares UTF-8 in its own spelling.
			return buildXml(root.ownerDocument!).replace(/^<\?xml[^?]*\?>/, '');
		};
		expect(withoutText(after)).toBe(withoutText(before));
		const edited = (await parseVsdx(first.bytes)).pages[0]!.shapes.find(
			(shape: VisioShape) => shape.id === '6',
		)!;
		expect(edited.text?.plainText).toBe('Renamed lane');
		expect(edited.masterId).toBe(lane.masterId);
	});
});

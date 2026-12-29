import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import type { VisioShapeDataFields } from './edit-shape-data-commands';
import { VisioPackage } from './package';
import { parseVsdx } from './parser';

const url = new URL('./__fixtures__/cell-text-native.vsdx', import.meta.url);
const native = new Uint8Array(readFileSync(url));
const shapeOf = async (bytes: Uint8Array, name: string) =>
	(await parseVsdx(bytes)).pages[0]!.shapes.find(({ nameU }) => nameU === name)!;
const noteOf = async (bytes: Uint8Array, name = 'two lines') =>
	(await shapeOf(bytes, name)).shapeData!.find((row) => row.name === 'Note')!;
const pageXml = async (bytes: Uint8Array) =>
	new TextDecoder().decode(
		await (await VisioPackage.open(bytes)).readBytes('visio/pages/page1.xml'),
	);
async function changePage(change: (xml: string) => string) {
	const zip = await JSZip.loadAsync(native);
	zip.file('visio/pages/page1.xml', change(await pageXml(native)));
	return zip.generateAsync({ type: 'uint8array' });
}
const editNote = async (data: Partial<VisioShapeDataFields>, bytes: Uint8Array = native) =>
	(
		await editVsdx(bytes, [
			{
				type: 'set-shape-data',
				pageId: '0',
				shapeId: (await shapeOf(native, 'two lines')).id,
				row: 'Note',
				data: {
					label: 'Note',
					prompt: 'Where it stands,\none line each',
					type: 'string',
					format: '',
					value: 'rack 4\nroom 7',
					...data,
				},
			},
		])
	).bytes;

describe('cells saved with their value as text', () => {
	it.each([
		['one line', 'Server 1 10.0.0.5'],
		['two lines', 'Server 1\n10.0.0.5'],
		['three lines', 'Server 1\n10.0.0.5\nrack 4'],
		['a tab', 'Server 1\t10.0.0.5'],
		['only a break', '\n'],
	])('shows the calculated text of an instance: %s', async (name, text) => {
		expect((await shapeOf(native, name)).text.plainText).toBe(text);
	});

	it('reads Shape Data with line breaks', async () => {
		expect(await noteOf(native)).toMatchObject({
			value: 'rack 4\nroom 7',
			prompt: 'Where it stands,\none line each',
		});
	});

	// Recorded: Visio 16 takes the attribute, and the text only where that is empty or missing.
	it.each([
		["<Cell N='Value' V='' U='STR'>", 'rack 4\nroom 7'],
		["<Cell N='Value' V='rack 5' U='STR'>", 'rack 5'],
	])('chooses between the attribute and the text as Visio does: %s', async (start, value) => {
		const saved = "<Cell N='Value' U='STR'>rack 4";
		const bytes = await changePage((xml) => xml.replaceAll(saved, `${start}rack 4`));
		expect((await noteOf(bytes)).value).toBe(value);
		// An edit elsewhere in the row does not change which one counts.
		const edited = await editNote({ label: 'Place', value }, bytes);
		expect(await noteOf(edited)).toMatchObject({ label: 'Place', value });
	});

	it('keeps texts with line breaks when another field of the row changes', async () => {
		const edited = await editNote({ label: 'Place' });
		expect(await noteOf(edited)).toMatchObject({
			label: 'Place',
			value: 'rack 4\nroom 7',
			prompt: 'Where it stands,\none line each',
		});
		expect((await noteOf(edited, 'three lines')).value).toBe('rack 4\nroom 7');
		expect((await shapeOf(edited, 'three lines')).text.plainText).toBe(
			'Server 1\n10.0.0.5\nrack 4',
		);
	});

	it('leaves nothing of an emptied text in the file, where Visio would show it again', async () => {
		const edited = await editNote({ value: '', prompt: '' });
		expect(await noteOf(edited)).toMatchObject({ value: '', prompt: '' });
		expect((await pageXml(edited)).match(/rack 4(?:\n|&#10;)room 7/g)).toHaveLength(1);
	});

	it('clears a value even when every text cell starts with CDATA', async () => {
		const bytes = await changePage((xml) =>
			xml.replaceAll(/>([^<>]+)<\/Cell>/g, '><![CDATA[$1]]></Cell>'),
		);
		expect((await noteOf(bytes)).value).toBe('rack 4\nroom 7');
		const edited = await editNote({ value: '', prompt: '' }, bytes);
		expect(await noteOf(edited)).toMatchObject({ value: '', prompt: '' });
	});

	it('reads only direct text and keeps annotations when clearing it', async () => {
		const bytes = await changePage((xml) =>
			xml.replace(
				'rack 4\nroom 7</Cell>',
				'rack 4<!--keep--><?note keep?><x:note xmlns:x="urn:custom">private</x:note>\nroom 7</Cell>',
			),
		);
		expect((await noteOf(bytes)).value).toBe('rack 4\nroom 7');
		const edited = await editNote({ value: '', prompt: '' }, bytes);
		expect((await noteOf(edited)).value).toBe('');
		const xml = await pageXml(edited);
		expect(xml).toContain('<!--keep-->');
		expect(xml).toContain('<?note keep?>');
		expect(xml).toContain('>private</x:note>');
	});

	it('does not move content of a foreign XML part that also calls its elements Cell', async () => {
		const zip = await JSZip.loadAsync(native);
		zip.file('custom.xml', '<Data xmlns="urn:custom"><Cell>kept</Cell></Data>');
		const pkg = await VisioPackage.open(await zip.generateAsync({ type: 'uint8array' }));
		const root = await pkg.readXml('custom.xml');
		expect(root.textContent).toBe('kept');
	});
});

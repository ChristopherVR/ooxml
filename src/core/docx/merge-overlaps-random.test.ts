import JSZip from 'jszip';
import { expect, it } from 'vitest';
import type { MergeSide } from '../text/merge-overlap';
import { NS } from '../xml/namespaces';
import { mergeDocxSnapshots } from './merge-snapshots';

type Paragraphs = ReadonlyMap<string, string>;

async function docx(paragraphs: Paragraphs) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		`<Types xmlns="${NS.contentTypes}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
	);
	const body = [...paragraphs]
		.map(([id, text]) => `<w:p w14:paraId="${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`)
		.join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${NS.w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
async function read(bytes: Uint8Array): Promise<[string, string][]> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return [...xml.matchAll(/paraId="(\w+)"><w:r><w:t>([^<]*)/gu)].map(([, id, text]) => [
		id!,
		text!,
	]);
}

/** Every paragraph is what its one editor made of it, or the chosen version: none more, none less. */
it('neither loses nor doubles a paragraph, whatever is chosen', async () => {
	let seed = 7;
	const random = (below: number) => {
		seed = (seed * 48271) % 2147483647;
		return seed % below;
	};
	let asked = 0;
	for (let round = 0; round < 80; round++) {
		const base = new Map(
			Array.from({ length: 6 }, (_, i) => [`A${i}`, `alpha${round}x${i} beta${i}`]),
		);
		const edit = (name: string) => {
			const list = [...base].flatMap(([id, text], i): [string, string][] => {
				const added: [string, string][] = random(6)
					? []
					: [[`${name}${i}`, `${name}new${round}x${i}`]];
				const change = random(5);
				if (change === 0) return added;
				return [[id, change === 1 ? `${name}edit${round}x${i}` : text], ...added];
			});
			return new Map(list);
		};
		const [mine, theirs] = [edit('B'), edit('C')];
		const files = [await docx(base), await docx(mine), await docx(theirs)] as const;
		const sides = new Map<string, MergeSide>();
		let result = await mergeDocxSnapshots(...files);
		if (result.status === 'unresolved') {
			// Refused as a whole: nothing to check.
			if (!result.overlaps) continue;
			asked++;
			const choices: Record<string, MergeSide> = {};
			for (const overlap of result.overlaps) {
				const side = random(2) ? 'mine' : 'theirs';
				choices[overlap.id] = side;
				const texts = [overlap.base, overlap.mine, overlap.theirs].map((shown) => shown?.text);
				const [id] = [...base].find(([, text]) => text === texts[0])!;
				expect([mine.get(id), theirs.get(id)]).toEqual(texts.slice(1));
				sides.set(id, side);
			}
			result = await mergeDocxSnapshots(...files, { choices });
		}
		if (result.status !== 'merged') continue;
		const expected = new Map<string, string>();
		for (const id of new Set([...base.keys(), ...mine.keys(), ...theirs.keys()])) {
			const [was, left, right] = [base.get(id), mine.get(id), theirs.get(id)];
			const side = sides.get(id);
			const text = side ? (side === 'mine' ? left : right) : left === was ? right : left;
			if (text !== undefined) expected.set(id, text);
		}
		const found = await read(result.bytes);
		expect(found).toHaveLength(expected.size);
		expect(new Map(found)).toEqual(expected);
	}
	expect(asked).toBeGreaterThan(20);
});

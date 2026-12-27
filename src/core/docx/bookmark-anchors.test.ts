import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { withoutBookmarks } from './bookmark-removal';
import { loadDocx } from './index';
import type { DocumentModel, Paragraph } from './model';
import { expectParagraph } from './test-support/access';
import { anchorBasis, paragraphAnchors, type TextAnchor } from './text-anchors';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const start = (id: number, name: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;

async function load(bodyXml: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

async function savedBody(
	loaded: Awaited<ReturnType<typeof load>>,
	model: DocumentModel,
): Promise<string> {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	const xml = await zip.file('word/document.xml')!.async('string');
	return xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'));
}

/** Paragraph text with `[name` and `name]` where each bookmark marker sits. */
function bracketed(xml: string): string[] {
	const names = new Map<string, string>();
	return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map(([paragraph]) =>
		[
			...paragraph.matchAll(
				/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"\/>|<w:bookmarkEnd w:id="(\d+)"\/>|<w:t[^>]*>([^<]*)<\/w:t>/g,
			),
		]
			.map(([, id, name, endId, text]) => {
				if (name) {
					names.set(id!, name);
					return `[${name}`;
				}
				if (endId) return `${names.get(endId) ?? `?${endId}`}]`;
				return text ?? '';
			})
			.join(''),
	);
}

/** Every bookmark id of `xml` has one start and one end, and each name one id. */
function expectPairs(xml: string) {
	const starts = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"/g)];
	const ends = [...xml.matchAll(/<w:bookmarkEnd w:id="(\d+)"/g)].map(([, id]) => id);
	expect(new Set(starts.map(([, id]) => id)).size).toBe(starts.length);
	expect(new Set(starts.map(([, , name]) => name)).size).toBe(starts.length);
	expect(ends.sort()).toEqual(starts.map(([, id]) => id).sort());
}

/** A paragraph with new text and anchors, as the editor hands it over after an edit. */
function edited(paragraph: Paragraph, text: string, anchors: TextAnchor[]): Paragraph {
	const runs = [{ text }];
	return {
		...paragraph,
		runs,
		bookmarks: anchors.filter((a) => a.edge === 'start' && !a.block).map((a) => a.name),
		bookmarkAnchors: { basis: anchorBasis(runs), anchors },
	};
}

const anchor = (name: string, edge: 'start' | 'end', offset: number): TextAnchor => ({
	name,
	edge,
	offset,
});

it('ends a bookmark where a tracked paste took its end', async () => {
	const loaded = await load(
		`<w:p>${run('One ')}${start(1, 'mark')}${run('two')}${end(1)}${run(' end')}</w:p>`,
	);
	const first = expectParagraph(loaded.model.blocks[0]!);
	const revision = {
		kind: 'insert',
		id: 'dve-1',
		author: 'A',
		date: '2024-01-01T00:00:00Z',
	} as const;
	const part = (id: string, runs: Paragraph['runs'], anchors: TextAnchor[]): Paragraph => ({
		type: 'paragraph',
		id,
		runs,
		bookmarkAnchors: paragraphAnchors(runs, anchors),
	});
	// The save gives the change a number, which the anchors have to follow.
	const blocks = [
		part(
			first.id,
			[{ text: 'One t' }, { text: 'new', revision }],
			[{ name: 'mark', edge: 'start', offset: 4 }],
		),
		part(
			'added',
			[{ text: 'lines', revision }, { text: 'wo end' }],
			[{ name: 'mark', edge: 'end', offset: 7 }],
		),
	];
	const xml = await savedBody(loaded, { ...loaded.model, blocks });
	expect(bracketed(xml)).toEqual(['One [marktnew', 'lineswomark] end']);
});

describe('bookmark anchors', () => {
	it('reads each bookmark edge at its character position', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' and ')}` +
				`<w:hyperlink w:anchor="x">${start(2, 'linked')}${run('link')}</w:hyperlink>${run(' tail')}</w:p>` +
				`<w:p>${run('Next')}${end(2)}${run(' line')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		expect(first!.bookmarks).toEqual(['place', 'linked']);
		expect(first!.bookmarkAnchors?.anchors).toEqual([
			anchor('place', 'start', 6),
			anchor('place', 'end', 11),
			anchor('linked', 'start', 16),
		]);
		expect(second!.bookmarkAnchors?.anchors).toEqual([anchor('linked', 'end', 4)]);
	});

	it('reads the end Word writes after a paragraph mark as a block anchor', async () => {
		// Word saves a bookmark around a whole paragraph, mark included, with its end between blocks.
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const first = expectParagraph(loaded.model.blocks[0]);
		expect(first.bookmarkAnchors?.anchors).toEqual([
			anchor('WholePara', 'start', 0),
			{ ...anchor('WholePara', 'end', 15), block: true },
		]);
	});

	it('writes a bookmark that grew around text typed inside it exactly', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' here')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		// "X" typed at the bookmark's start goes in, "Y" typed at its end stays out (Word's rule).
		const next = edited(paragraph, 'Hello XworldY here', [
			anchor('place', 'start', 6),
			anchor('place', 'end', 12),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Hello [placeXworldplace]Y here']);
		expect(xml).toContain('<w:bookmarkStart w:id="1" w:name="place"/>');
	});

	it('keeps the pair and its id when a split carries the end into a new paragraph', async () => {
		const loaded = await load(
			`<w:p>${run('One ')}${start(7, 'span')}${run('two three')}${end(7)}${run(' four')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const left = edited(paragraph, 'One two', [anchor('span', 'start', 4)]);
		const right = edited({ ...paragraph, id: 'new' }, ' three four', [anchor('span', 'end', 6)]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [left, right] });
		expect(bracketed(xml)).toEqual(['One [spantwo', ' threespan] four']);
		expectPairs(xml);
		expect(xml).toContain('<w:bookmarkEnd w:id="7"/>');
	});

	it('moves an end from a joined paragraph into the one that remains', async () => {
		const loaded = await load(
			`<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('Three')}${end(3)}${run(' four')}</w:p>`,
		);
		const first = expectParagraph(loaded.model.blocks[0]);
		const joined = edited(first, 'One twoThree four', [
			anchor('span', 'start', 4),
			anchor('span', 'end', 12),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [joined] });
		expect(bracketed(xml)).toEqual(['One [spantwoThreespan] four']);
		expectPairs(xml);
	});

	it('removes both markers of a deleted bookmark, also in another paragraph', async () => {
		const loaded = await load(
			`<w:p>${start(1, 'gone')}${run('One')}</w:p><w:p>${run('Two')}${end(1)}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [edited(first!, 'One', []), edited(second!, 'Two', [])],
		});
		expect(xml).not.toContain('bookmark');
	});

	it('adds a bookmark at a character range with a new unique id', async () => {
		const loaded = await load(`<w:p>${start(5, 'old')}${run('Hello world')}${end(5)}</w:p>`);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const next = edited(paragraph, 'Hello world', [
			anchor('old', 'start', 0),
			anchor('fresh', 'start', 2),
			anchor('fresh', 'end', 4),
			anchor('old', 'end', 11),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['[oldHe[freshllfresh]o worldold]']);
		expectPairs(xml);
		expect(xml).toContain('<w:bookmarkStart w:id="6" w:name="fresh"/>');
	});

	it('writes an empty bookmark where the anchors put it', async () => {
		const loaded = await load(`<w:p>${run('Hello world')}</w:p>`);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		const next = edited(paragraph, 'Hello world', [
			anchor('here', 'start', 5),
			anchor('here', 'end', 5),
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Hello[herehere] world']);
	});

	it('gives a new bookmark spanning paragraphs one id for both ends', async () => {
		const loaded = await load(`<w:p>${run('One')}</w:p><w:p>${run('Two')}</w:p>`);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [
				edited(first!, 'One', [anchor('across', 'start', 1)]),
				edited(second!, 'Two', [anchor('across', 'end', 2)]),
			],
		});
		expect(bracketed(xml)).toEqual(['O[acrossne', 'Twacross]o']);
		expectPairs(xml);
	});

	it('moves bookmarks with a text diff when anchors were not kept up to date', async () => {
		const loaded = await load(
			`<w:p>${run('Hello ')}${start(1, 'place')}${run('world')}${end(1)}${run(' here')}</w:p>`,
		);
		const paragraph = expectParagraph(loaded.model.blocks[0]);
		// Code that edits runs without moving anchors leaves them measured against the old text.
		const next = { ...paragraph, runs: [{ text: 'Oh hello world here' }] };
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next] });
		expect(bracketed(xml)).toEqual(['Oh hello [placeworldplace] here']);
	});

	it('keeps the block end of a whole-paragraph bookmark when the paragraph is edited', async () => {
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const next = edited(first!, 'The first paragraph', [
			anchor('WholePara', 'start', 0),
			{ ...anchor('WholePara', 'end', 19), block: true },
		]);
		const xml = await savedBody(loaded, { ...loaded.model, blocks: [next, second!] });
		expect(xml).toMatch(/<\/w:p><w:bookmarkEnd w:id="0"\/><w:p/);
		expectPairs(xml);
	});

	it('drops the block end of a whole-paragraph bookmark that was deleted', async () => {
		const loaded = await load(
			`<w:p>${start(0, 'WholePara')}${run('First paragraph')}</w:p>${end(0)}<w:p>${run('Second')}</w:p>`,
		);
		const [first, second] = loaded.model.blocks.map(expectParagraph);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [edited(first!, 'First paragraph', []), second!],
		});
		expect(xml).not.toContain('bookmark');
	});

	it('gives no notice for bookmarks, in the body or in a text box', async () => {
		const loaded = await load(
			`<w:p>${start(1, 'bm')}${run('Body')}${end(1)}</w:p><w:p>${textBox(`<w:p>${start(2, 'inBox')}${run('x')}${end(2)}</w:p>`)}</w:p>`,
		);
		expect(loaded.model.warnings.join(' ')).not.toMatch(/bookmark/i);
	});
});

const DRAWING = {
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
	wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
};
/** A run with an inline text box holding `story`. */
const textBox = (story: string) =>
	`<w:r><w:drawing><wp:inline xmlns:wp="${DRAWING.wp}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="7" name="Box"/><a:graphic xmlns:a="${DRAWING.a}"><a:graphicData uri="${DRAWING.wps}"><wps:wsp xmlns:wps="${DRAWING.wps}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${story}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

describe('bookmarks in a text box', () => {
	const STORY = `<w:p>${run('One ')}${start(3, 'span')}${run('two')}</w:p><w:p>${run('three')}${end(3)}${run(' four')}</w:p>`;
	const body = `<w:p>${start(1, 'around')}${run('Before')}${textBox(STORY)}${end(1)}</w:p>`;
	const inBox = (block: DocumentModel['blocks'][number]) =>
		expectParagraph(block)
			.runs.find((item) => item.image)!
			.image!.textBoxContent!.blocks.map(expectParagraph);
	const places = (paragraph: Paragraph) =>
		paragraph.bookmarkAnchors?.anchors.map(({ name, edge, offset }) => `${edge} ${name} ${offset}`);

	it('are read at their characters, apart from those around the box', async () => {
		const { model } = await load(body);
		expect(inBox(model.blocks[0]!).map(places)).toEqual([['start span 4'], ['end span 5']]);
		expect(places(expectParagraph(model.blocks[0]!))).toEqual(['start around 0', 'end around 7']);
	});

	it('are saved where an edit moved them', async () => {
		const loaded = await load(body);
		const outer = expectParagraph(loaded.model.blocks[0]!);
		const [first, second] = inBox(outer);
		const story = [
			edited(first!, 'One twoo', [{ name: 'span', edge: 'start', offset: 7 }]),
			edited(second!, 'three four', [{ name: 'span', edge: 'end', offset: 2 }]),
		];
		const runs = outer.runs.map((item) =>
			item.image
				? {
						...item,
						image: {
							...item.image,
							textBoxContent: { ...item.image.textBoxContent!, blocks: story },
						},
					}
				: item,
		);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [
				{ ...outer, runs, bookmarkAnchors: paragraphAnchors(runs, outer.bookmarkAnchors!.anchors) },
			],
		});
		expect(xml).toMatch(/One two<\/w:t>.*bookmarkStart w:id="3" w:name="span".*>o<\/w:t>/s);
		expect(xml).toMatch(/>th<\/w:t>.*bookmarkEnd w:id="3".*>ree four<\/w:t>/s);
		expect(xml.match(/w:name="around"/g)).toHaveLength(1);
	});

	it('share the ids of the paragraph around them, whose own markers are out of the file then', async () => {
		const loaded = await load(body);
		const outer = expectParagraph(loaded.model.blocks[0]!);
		const [first, second] = inBox(outer);
		const story = [
			edited(first!, 'One twoo', [
				{ name: 'fresh', edge: 'start', offset: 0 },
				{ name: 'fresh', edge: 'end', offset: 3 },
				{ name: 'span', edge: 'start', offset: 7 },
			]),
			edited(second!, 'three four', [{ name: 'span', edge: 'end', offset: 2 }]),
		];
		const runs = outer.runs.map((item) =>
			item.image
				? {
						...item,
						image: {
							...item.image,
							textBoxContent: { ...item.image.textBoxContent!, blocks: story },
						},
					}
				: item,
		);
		const bookmarkAnchors = paragraphAnchors(runs, outer.bookmarkAnchors!.anchors);
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [{ ...outer, runs, bookmarkAnchors }],
		});
		expectPairs(xml);
		expect(xml).toContain('<w:bookmarkStart w:id="4" w:name="fresh"/>');
	});

	it('go from the file when they are removed and the text of the box is edited too', async () => {
		const loaded = await load(body);
		const outer = expectParagraph(loaded.model.blocks[0]!);
		const [first, second] = inBox(outer);
		const blocks = withoutBookmarks(
			[
				edited(first!, 'One twoo', [{ name: 'span', edge: 'start', offset: 7 }]),
				edited(second!, 'three', [{ name: 'span', edge: 'end', offset: 2 }]),
			],
			(name) => name === 'span',
		);
		const runs = outer.runs.map((item) => {
			if (!item.image) return item;
			// The writer of plain boxes, which puts lines without anything else, is not for this one.
			expect(item.image.textBoxEditable).toBeUndefined();
			const textBoxContent = { ...item.image.textBoxContent!, blocks };
			return {
				...item,
				image: { ...item.image, textBoxContent, textBoxText: ['One twoo', 'three'] },
			};
		});
		const xml = await savedBody(loaded, {
			...loaded.model,
			blocks: [
				{ ...outer, runs, bookmarkAnchors: paragraphAnchors(runs, outer.bookmarkAnchors!.anchors) },
			],
		});
		expect(xml).toContain('One twoo');
		expect(xml).not.toContain('w:name="span"');
		expect(xml.match(/<w:bookmark(Start|End) /g)).toHaveLength(2);
	});
});

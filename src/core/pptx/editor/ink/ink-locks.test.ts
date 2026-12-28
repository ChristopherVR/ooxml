// @vitest-environment node
import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PptxHandler } from '../..';
import { deleteSlideInk, hasDeletableInk } from './delete-ink';

const fixture = new URL('../../__tests__/fixtures/e2e/ink-contentpart.pptx', import.meta.url);
const slide = 'ppt/slides/slide1.xml';
const locks =
	'<a14:cpLocks xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" noSelect="1" noRot="1"/>';

async function deck(properties: string): Promise<ArrayBuffer> {
	const source = await JSZip.loadAsync(await readFile(fixture));
	const xml = await source.file(slide)!.async('string');
	source.file(slide, xml.replace('<p14:cNvContentPartPr/>', properties));
	return source.generateAsync({ type: 'arraybuffer' });
}

const savedXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file(slide)!.async('string');

it('reads the locks of PowerPoint ink, keeps it on Delete All Ink and saves them', async () => {
	const handler = new PptxHandler();
	const { slides } = await handler.load(
		await deck(`<p14:cNvContentPartPr>${locks}</p14:cNvContentPartPr>`),
	);
	const ink = slides[0]!.elements.find((element) => element.type === 'contentPart')!;
	expect(ink.locks).toEqual({ noSelect: true, noRotation: true });
	expect(hasDeletableInk(slides[0]!.elements)).toBe(false);
	expect(deleteSlideInk(slides[0]!.elements)).toBeUndefined();
	const written = await savedXml(await handler.save(slides));
	expect(written).toMatch(/<a14:cpLocks[^>]*noSelect="1"/u);
});

it('writes locks set here onto ink that had none', async () => {
	const handler = new PptxHandler();
	const { slides } = await handler.load(await deck('<p14:cNvContentPartPr/>'));
	const elements = slides[0]!.elements.map((element) =>
		element.type === 'contentPart' ? { ...element, locks: { noMove: true } } : element,
	);
	const bytes = await handler.save([{ ...slides[0]!, elements }]);
	const written = await savedXml(bytes);
	expect(written).toMatch(
		/<p14:cNvContentPartPr><a14:cpLocks[^>]*noMove="1"[^>]*(?:\/>|><\/a14:cpLocks>)<\/p14:cNvContentPartPr>/u,
	);
	expect(written).toContain('xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"');
	expect(written).toMatch(/<p14:cNvPr[\s\S]*<p14:cNvContentPartPr>[\s\S]*<p14:nvPr/u);
	const reloaded = await new PptxHandler().load(bytes.buffer as ArrayBuffer);
	const ink = reloaded.slides[0]!.elements.find((element) => element.type === 'contentPart')!;
	expect(ink.locks).toEqual({ noMove: true });
});

it('leaves no ink part in a file saved while the deck is shared, and an undo writes it', async () => {
	const handler = new PptxHandler();
	const { slides } = await handler.load(await deck('<p14:cNvContentPartPr/>'));
	const inkFiles = async (bytes: Uint8Array) =>
		Object.keys((await JSZip.loadAsync(bytes)).files).filter((name) =>
			/^ppt\/ink\/ink\d+\.xml$/u.test(name),
		);
	const before = await inkFiles(await handler.save(slides, { sharedSession: true }));
	expect(before).toHaveLength(2);
	const cleared = slides.map((each) => ({
		...each,
		elements: deleteSlideInk(each.elements) ?? each.elements,
	}));
	const deleted = await handler.save(cleared, { sharedSession: true });
	expect(await inkFiles(deleted)).toEqual([]);

	const undone = await handler.save(slides, { sharedSession: true });
	expect(await inkFiles(undone)).toHaveLength(2);

	// A colleague who opened the file without them writes them again from the shared elements.
	const late = new PptxHandler();
	await late.load(deleted.buffer as ArrayBuffer);
	const restored = await late.save(slides, { sharedSession: true });
	expect(await inkFiles(restored)).toHaveLength(2);
});

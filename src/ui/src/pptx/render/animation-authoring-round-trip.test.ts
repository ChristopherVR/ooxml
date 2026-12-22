/**
 * Round-trip guard for element animation authoring: an effect applied through
 * the shared authoring helpers must survive save + reload AND leave real OOXML
 * `p:timing` behind, not just this app's private `pptx:editorMeta` extension.
 *
 * Without the second half the animation panel is a lie: it reloads perfectly
 * here and does nothing at all in PowerPoint, because the save path only ever
 * patched attributes on time nodes that already existed. A deck built in the
 * panel therefore reached PowerPoint with no animation on it.
 */
import JSZip from 'jszip';
import { PptxHandler } from 'ooxml-core/pptx';
import type { PptxSlide, PptxTextElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { removeAnimation, setAnimationEntrance, setDuration } from './animation-authoring';
import { applyAnimationPaint, captureAnimationPaint } from './animation-painter';
import { editRibbonAnimationTiming } from './ribbon-animation-editing';

async function saveAndReload(handler: PptxHandler, slides: PptxSlide[]) {
	const bytes = await handler.save(slides);
	const reloaded = new PptxHandler();
	const data = await reloaded.load(bytes.buffer as ArrayBuffer);
	return { data, bytes, handler: reloaded };
}

/**
 * Read a part out of the saved package. Saved decks are DEFLATE-compressed, so
 * scanning the raw bytes as text finds nothing even when the markup is there.
 */
async function readPart(bytes: Uint8Array, path: string): Promise<string> {
	const zip = await JSZip.loadAsync(bytes);
	const part = zip.file(path);
	if (!part) {
		throw new Error(`part not found in saved package: ${path}`);
	}
	return part.async('string');
}

/** Count effect time nodes: `p:cTn` elements carrying a `@presetClass`. */
function countEffects(slideXml: string): number {
	return (slideXml.match(/<p:cTn[^>]*presetClass=/g) ?? []).length;
}

/** An effect is saved only for something on the slide. */
const textBox = (id: string, x = 50): PptxTextElement => ({
	id,
	type: 'text',
	x,
	y: 50,
	width: 100,
	height: 50,
	text: id,
	textStyle: {},
});

describe('element animation save/reload round trip', () => {
	it('paints a second effect and writes ribbon timing edits into an existing timing tree', async () => {
		const { handler, data } = await PptxHandler.create({
			title: 'Animation Painter',
			initialSlideCount: 1,
		});
		const [slide] = data.slides;
		const initial = await saveAndReload(handler, [
			{ ...slide, elements: [textBox('source', 50), textBox('target', 200)] },
		]);
		const [initialSlide] = initial.data.slides;
		const [source, target] = initialSlide.elements;
		const animations = [
			{
				elementId: source.id,
				order: 0,
				entrance: 'flyIn',
				direction: 'fromLeft',
				trigger: 'onShapeClick',
				triggerShapeId: target.id,
			},
		] satisfies PptxSlide['animations'];
		const first = await saveAndReload(initial.handler, [{ ...initialSlide, animations }]);
		const [editingSlide] = first.data.slides;
		const paint = captureAnimationPaint(editingSlide, source.id)!;
		editingSlide.animations = applyAnimationPaint(paint, editingSlide, target.id);
		const painted = await saveAndReload(first.handler, [editingSlide]);
		const [paintedSlide] = painted.data.slides;
		const copied = paintedSlide.animations?.find((entry) => entry.elementId === target.id);
		expect(copied).toMatchObject({
			entrance: 'flyIn',
			direction: 'fromLeft',
			trigger: 'onClick',
		});
		expect(copied?.triggerShapeId).toBeUndefined();

		const editing = {
			slide: paintedSlide,
			elementId: target.id,
			commit: (next: NonNullable<PptxSlide['animations']>) => {
				paintedSlide.animations = next;
			},
		};
		editRibbonAnimationTiming(editing, { field: 'start', value: 'afterPrevious' });
		editRibbonAnimationTiming(editing, { field: 'duration', value: 1250 });
		editRibbonAnimationTiming(editing, { field: 'delay', value: 400 });
		const last = await saveAndReload(painted.handler, [paintedSlide]);
		const slideXml = await readPart(last.bytes, 'ppt/slides/slide1.xml');
		expect(countEffects(slideXml)).toBe(2);
		expect(slideXml).toContain('nodeType="afterEffect"');
		expect(slideXml).toContain('dur="1250"');
		expect(slideXml).toContain('delay="400"');
		expect(
			last.data.slides[0].animations?.find((entry) => entry.elementId === target.id),
		).toMatchObject({ trigger: 'afterPrevious', durationMs: 1250, delayMs: 400 });
		expect(last.data.slides[0].nativeAnimations).toEqual(
			expect.arrayContaining([
				expect.objectContaining({
					targetId: target.id,
					presetId: 2,
					presetSubtype: 8,
					triggerDelayMs: 400,
					durationMs: 1250,
					delayMs: 400,
				}),
			]),
		);
	});

	it('writes an authored entrance into p:timing, not only the editor extension', async () => {
		const { handler, data } = await PptxHandler.create({
			title: 'Animation authoring',
			initialSlideCount: 1,
		});
		const elementId = 'box';
		data.slides[0].elements = [textBox(elementId)];
		const animations = setDuration(setAnimationEntrance([], elementId, 'zoomIn'), elementId, 900);

		const { data: reloaded, bytes } = await saveAndReload(handler, [
			{ ...data.slides[0], animations },
		]);

		// The editor list survives...
		expect(reloaded.slides[0].animations?.[0]).toMatchObject({
			elementId: reloaded.slides[0].elements[0].id,
			entrance: 'zoomIn',
			durationMs: 900,
		});
		// ...and so does a real native time node, which is what PowerPoint plays.
		const native = reloaded.slides[0].nativeAnimations ?? [];
		expect(native.some((animation) => animation.presetClass === 'entr')).toBeTruthy();

		const slideXml = await readPart(bytes, 'ppt/slides/slide1.xml');
		expect(countEffects(slideXml)).toBe(1);
		// zoomIn is entrance presetID 23 (MS-OI29500 preset table).
		expect(slideXml).toContain('presetID="23"');
		expect(slideXml).toContain('<p:spTgt');
	});

	it('adds to an existing timing tree without disturbing the effects already there', async () => {
		const { handler, data } = await PptxHandler.create({
			title: 'Animation add',
			initialSlideCount: 1,
		});
		const [firstId, secondId] = ['a', 'b'];
		data.slides[0].elements = [textBox(firstId), textBox(secondId, 200)];

		const { data: once, handler: reopened } = await saveAndReload(handler, [
			{ ...data.slides[0], animations: setAnimationEntrance([], firstId, 'fadeIn') },
		]);

		const { data: twice, bytes } = await saveAndReload(reopened, [
			{
				...once.slides[0],
				animations: setAnimationEntrance(
					once.slides[0].animations ?? [],
					once.slides[0].elements[1].id,
					'flyIn',
				),
			},
		]);

		const slideXml = await readPart(bytes, 'ppt/slides/slide1.xml');
		expect(countEffects(slideXml)).toBe(2);
		expect(slideXml).toContain('presetID="10"'); // fadeIn
		expect(slideXml).toContain('presetID="2"'); // flyIn
		expect(twice.slides[0].animations).toHaveLength(2);
	});

	it('removes the LAST effect too, leaving no time node behind', async () => {
		const { handler, data } = await PptxHandler.create({
			title: 'Animation cleared',
			initialSlideCount: 1,
		});
		const elementId = 'box';
		data.slides[0].elements = [textBox(elementId)];

		const { data: once, handler: reopened } = await saveAndReload(handler, [
			{ ...data.slides[0], animations: setAnimationEntrance([], elementId, 'fadeIn') },
		]);
		expect(once.slides[0].nativeAnimations ?? []).not.toHaveLength(0);

		// Clearing the last animation used to skip the timing writer entirely, so
		// the effect stayed in the file and kept playing in PowerPoint.
		const { data: cleared, bytes } = await saveAndReload(reopened, [
			{ ...once.slides[0], animations: [] },
		]);

		expect(countEffects(await readPart(bytes, 'ppt/slides/slide1.xml'))).toBe(0);
		expect(cleared.slides[0].nativeAnimations ?? []).toHaveLength(0);
	});

	it('removes the time node again when the effect is deleted', async () => {
		const { handler, data } = await PptxHandler.create({
			title: 'Animation remove',
			initialSlideCount: 1,
		});
		const [firstId, secondId] = ['a', 'b'];
		data.slides[0].elements = [textBox(firstId), textBox(secondId, 200)];

		const authored = setAnimationEntrance(
			setAnimationEntrance([], firstId, 'fadeIn'),
			secondId,
			'flyIn',
		);
		const { data: once, handler: reopened } = await saveAndReload(handler, [
			{ ...data.slides[0], animations: authored },
		]);

		const { data: pruned, bytes } = await saveAndReload(reopened, [
			{
				...once.slides[0],
				animations: removeAnimation(once.slides[0].animations ?? [], once.slides[0].elements[1].id),
			},
		]);

		const slideXml = await readPart(bytes, 'ppt/slides/slide1.xml');
		expect(countEffects(slideXml)).toBe(1);
		expect(slideXml).toContain('presetID="10"'); // fadeIn stayed
		expect(slideXml).not.toContain('presetID="2"'); // flyIn went
		expect(pruned.slides[0].animations).toHaveLength(1);
	});
});

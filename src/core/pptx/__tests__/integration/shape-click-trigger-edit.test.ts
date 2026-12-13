/**
 * Trigger > On Click of: an effect given a trigger shape is saved as an interactive sequence whose
 * start and next conditions are `p:cond evt="onClick"` on that shape, beside the main sequence's
 * own `onBegin`, `onPrev` and `onNext` conditions, and it reloads with the same trigger.
 * The fixture is a deck PowerPoint authored over COM (`e2e/fixtures/media-bookmark-trigger.pptx`).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { PptxElement } from '../../index';

const fixture = fileURLToPath(
	new URL('../fixtures/e2e/media-bookmark-trigger.pptx', import.meta.url),
);

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

function byName(elements: PptxElement[], name: string): PptxElement {
	const found = elements.find((element) => element.name === name);
	if (!found) throw new Error(`missing element ${name}`);
	return found;
}

describe('Trigger > On Click of a shape', () => {
	it('writes onClick conditions on the trigger shape and reloads the trigger', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(buffer(new Uint8Array(readFileSync(fixture))));
		const slide = data.slides[0]!;
		const target = byName(slide.elements, 'Bookmark Target');
		const trigger = byName(slide.elements, 'Second Shape');
		slide.animations = [
			{
				elementId: target.id,
				entrance: 'fadeIn',
				durationMs: 500,
				trigger: 'onShapeClick',
				triggerShapeId: trigger.id,
			},
		];
		slide.isDirty = true;
		const saved = await handler.save(data.slides);
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');

		const interactive = xml.slice(xml.indexOf('nodeType="interactiveSeq"'));
		const spid = /<p:cNvPr id="(\d+)" name="Second Shape"/.exec(xml)?.[1];
		expect(spid).toBeDefined();
		expect(interactive).toMatch(
			new RegExp(`<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${spid}"`),
		);
		expect(xml).toContain('<p:nextCondLst><p:cond evt="onNext"');
		expect(xml).toContain('<p:prevCondLst><p:cond evt="onPrev"');

		const reSlide = (await new PptxHandler().load(buffer(saved))).slides[0]!;
		const reTarget = byName(reSlide.elements, 'Bookmark Target');
		const reTrigger = byName(reSlide.elements, 'Second Shape');
		expect(reSlide.animations?.find((a) => a.elementId === reTarget.id)).toMatchObject({
			triggerShapeId: reTrigger.id,
		});
	});
});

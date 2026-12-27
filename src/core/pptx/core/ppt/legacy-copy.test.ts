import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { must } from '../../test-support/access';
import {
	editLegacyPptCopy,
	inspectLegacyPpt,
	inspectLegacyPptRuns,
	type LegacyPptEdit,
} from './legacy-copy';

const read = (name: string) =>
	new Uint8Array(readFileSync(new URL(`../../__tests__/fixtures/${name}`, import.meta.url)));
const otherLetter = (text: string) => text.replace(/[a-z]/u, (c) => (c === 'x' ? 'y' : 'x'));

describe('binary copy of a PowerPoint 97-2003 file', () => {
	const bytes = read('picture-fixture.ppt');
	const slide = must(inspectLegacyPpt(bytes)[0]);
	const id = { slideId: slide.slideId, persistId: slide.persistId };
	const text = must(slide.texts[0]);
	const shape = must(slide.shapes[0]);

	it('replaces text in its own characters and moves a shape, in order', () => {
		const changed = otherLetter(text.text);
		const bounds = { ...shape.bounds, x: shape.bounds.x + 8 };
		const copy = editLegacyPptCopy(bytes, [
			{ ...id, type: 'text', textIndex: text.textIndex, original: text.text, text: changed },
			{ ...id, type: 'text', textIndex: text.textIndex, original: changed, text: text.text },
			{ ...id, type: 'bounds', shapeId: shape.shapeId, original: shape.bounds, bounds },
		]);
		expect(copy).toHaveLength(bytes.length);
		const saved = must(inspectLegacyPpt(copy)[0]);
		expect(saved.texts).toEqual(slide.texts);
		expect(saved.shapes[0]).toEqual({ ...shape, bounds });
	});

	it('refuses an edit of a state that is not there, a longer text and an unknown slide', () => {
		const edit = { ...id, type: 'text' as const, textIndex: text.textIndex, original: text.text };
		const refused: LegacyPptEdit[] = [
			{ ...edit, original: `${text.text}?`, text: text.text },
			{ ...edit, text: `${text.text}?` },
			{ ...edit, slideId: -1, text: otherLetter(text.text) },
			{ ...edit, textIndex: 99, text: otherLetter(text.text) },
		];
		for (const item of refused) expect(() => editLegacyPptCopy(bytes, item)).toThrow(/cannot/);
	});

	it('reads stored font sizes and refuses to change text that has an OOXML twin', () => {
		const deck = read('text-features.ppt');
		const sized = inspectLegacyPpt(deck)
			.flatMap(({ slideId, persistId, texts }) =>
				texts.map(({ textIndex }) => ({ slideId, persistId, textIndex })),
			)
			.flatMap((target) =>
				inspectLegacyPptRuns(deck, target).runs.map((run) => ({ ...target, ...run })),
			)
			.find((run) => run.directFontSizePoints !== undefined);
		const { directFontSizePoints: original, ...run } = must(sized);
		const edit = { ...run, type: 'font-size' as const, original: must(original), points: 33 };
		expect(original).toBeGreaterThan(0);
		expect(() => editLegacyPptCopy(deck, edit)).toThrow(/OOXML/);
		expect(() => editLegacyPptCopy(deck, { ...edit, original: 999 })).toThrow(/changed/);
	});

	it('returns a separate copy without edits and refuses an encrypted file', () => {
		const copy = editLegacyPptCopy(bytes, []);
		expect(copy).toEqual(bytes);
		expect(copy).not.toBe(bytes);
		expect(() => inspectLegacyPpt(read('encrypted-powerpoint.ppt'))).toThrow();
	});
});

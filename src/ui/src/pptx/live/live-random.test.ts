// @vitest-environment jsdom
/** Two people at work at the same time, in an order nobody thought of. */
import { createPresentationFromOutline } from 'ooxml-core/pptx';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeAll, beforeEach, expect, it, vi } from 'vitest';

import {
	liveEditor,
	readSlides,
	remotely,
	shapeText,
	withText,
	write,
} from './__fixtures__/live-editor';

beforeAll(() => import('./live-session'));
beforeEach(() => void vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] }));
afterEach(() => void vi.useRealTimers());

function numbers(seed: number): (below: number) => number {
	let state = seed;
	return (below) => {
		state = (Math.imul(state, 1_103_515_245) + 12_345) >>> 0;
		return (state >>> 16) % below;
	};
}
async function pass(ms: number): Promise<void> {
	for (let left = ms; left > 0; left -= 100) {
		await vi.advanceTimersByTimeAsync(100);
		await new Promise((resume) => setImmediate(resume));
	}
}

const isTitle = (element: PptxElement) => /^T/u.test(shapeText(element) ?? '');
/** What the body says: the slide's key, and what was written after it. */
const bodyOf = (slide: PptxSlide) =>
	/K\d.*/u.exec(
		slide.elements.map((shape) => (isTitle(shape) ? '' : shapeText(shape))).join(' '),
	)![0];
const keyOf = (slide: PptxSlide) => bodyOf(slide).slice(0, 2);
const titles = (slides: readonly PptxSlide[]) =>
	Object.fromEntries(
		slides.map((slide) => [keyOf(slide), shapeText(slide.elements.find(isTitle))]),
	);
const bodies = (slides: readonly PptxSlide[]) =>
	Object.fromEntries(slides.map((slide) => [keyOf(slide), bodyOf(slide)]));

it.each(Array.from({ length: Number(process.env.LIVE_SEEDS ?? 4) }, (_, at) => at + 1))(
	'loses no word of either (%i)',
	async (seed) => {
		const random = numbers(seed);
		const bytes = await createPresentationFromOutline(
			[1, 2, 3, 4].map((at) => ({ title: `T${at}`, bullets: [`K${at}`] })) as never,
		);
		const editor = await liveEditor(bytes);
		let theirs = bodies(editor.slides);
		let mine = titles(editor.slides);
		const undo: (typeof mine)[] = [];
		const redo: (typeof mine)[] = [];
		const log: string[] = [];
		let count = 0;
		for (let turn = 0; turn < 24; turn += 1) {
			const action = random(6);
			count += 1;
			if (action < 2) {
				const at = random(editor.slides.length);
				const key = keyOf(editor.slides[at]!);
				undo.push(mine);
				redo.length = 0;
				mine = { ...mine, [key]: `T mine ${count}` };
				const text = mine[key]!;
				editor.edit((slides) =>
					slides.map((slide, index) =>
						index === at
							? {
									...slide,
									elements: slide.elements.map((element) =>
										isTitle(element) ? withText(element, text) : element,
									),
								}
							: slide,
					),
				);
				log.push(`edit ${key} ${text}`);
			} else if (action === 2 && undo.length) {
				redo.push(mine);
				mine = undo.pop()!;
				editor.undo();
				log.push('undo');
			} else if (action === 3 && redo.length) {
				undo.push(mine);
				mine = redo.pop()!;
				editor.redo();
				log.push('redo');
			} else if (action === 4) {
				const [from, to] = [random(4), random(4)];
				let text = '';
				let before: Uint8Array;
				let next: Uint8Array;
				// As any client they store only on top of what they read, and a save can land meanwhile.
				do {
					before = editor.file.stored();
					const stored = await readSlides(before);
					const body = stored[from]!.elements.findIndex((element) => !isTitle(element));
					text = `${keyOf(stored[from]!)} theirs ${count}`;
					next = await remotely(before, (slides) => {
						const moved = write(from, body, text)(slides);
						moved.splice(to, 0, ...moved.splice(from, 1));
						return moved;
					});
				} while (before !== editor.file.stored());
				theirs = { ...theirs, [text.slice(0, 2)]: text };
				editor.file.changeRemotely(next);
				log.push(`they ${text} to ${to}`);
			}
			await pass([0, 300, 900, 2_500, 5_000][random(5)]!);
		}
		for (let tries = 0; tries < 400; tries += 1) {
			await pass(500);
			if (
				!editor.state.dirty &&
				JSON.stringify(bodies(editor.slides)) ===
					JSON.stringify(bodies(await readSlides(editor.file.stored())))
			)
				break;
		}
		await pass(5_000);
		const stored = await readSlides(editor.file.stored());
		const what = `${log.join('; ')} ${JSON.stringify(editor.live.getSnapshot().status)}`;
		expect(bodies(editor.slides), what).toEqual(theirs);
		expect(titles(editor.slides), what).toEqual(mine);
		expect(bodies(stored), what).toEqual(theirs);
		expect(titles(stored), what).toEqual(mine);
		expect(stored.map(keyOf), what).toEqual(editor.slides.map(keyOf));
		expect(editor.state, what).toMatchObject({ loads: 1, dirty: false });
		editor.close();
	},
	60_000,
);

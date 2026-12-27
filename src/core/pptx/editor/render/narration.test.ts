/** Narration on slides: only what the file calls narration goes, and a recording saves and reopens. */
import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../index';
import type { MediaPptxElement, PptxElement, PptxSlide } from '../../index';
import { applyNarrations, clearNarrations } from './narration';
import { containsNarration } from './slide-operations';

const box = { x: 0, y: 0, width: 10, height: 10 };
const sound = (id: string, isNarration?: boolean): MediaPptxElement => ({
	...box,
	id,
	type: 'media',
	mediaType: 'audio',
	name: 'Narration',
	...(isNarration !== undefined && { isNarration }),
});
const slide = (id: string, elements: PptxElement[], advanceAfterMs?: number): PptxSlide => ({
	id,
	rId: id,
	slideNumber: 1,
	elements,
	...(advanceAfterMs !== undefined && { transition: { type: 'fade', advanceAfterMs } }),
});
const WAV = 'data:audio/wav;base64,UklGRiQAAABXQVZFZm10IBAAAAABAAEAwF0AAIC7AAACABAAZGF0YQAAAAA=';
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==';
const recording = (seconds: number) => ({ dataUrl: WAV, mimeType: 'audio/wav', seconds });
let made = 0;
const object = {
	canvasSize: { width: 1280, height: 720 },
	name: 'Narration',
	icon: PNG,
	makeId: () => `new-${++made}`,
};
const ids = ({ elements }: PptxSlide) => elements.map(({ id }) => id);

it('clears only what is marked as narration, also in a group', () => {
	const group: PptxElement = {
		...box,
		id: 'group',
		type: 'group',
		children: [sound('inner', true), sound('song')],
	};
	const lonely: PptxElement = {
		...box,
		id: 'lonely',
		type: 'group',
		children: [sound('alone', true)],
	};
	const slides = [
		slide('a', [sound('inserted'), sound('off', false), sound('told', true), group, lonely], 500),
		slide('b', [sound('other', true)]),
		slide('c', [sound('kept')]),
	];
	const current = clearNarrations(slides, 0);
	expect(ids(current[0]!)).toEqual(['inserted', 'off', 'group']);
	expect(containsNarration(current[0]!.elements)).toBe(false);
	expect(current[0]).toMatchObject({ isDirty: true, transition: { advanceAfterMs: 500 } });
	expect(current[1]).toBe(slides[1]);

	const all = clearNarrations(slides);
	expect(all.map((one) => containsNarration(one.elements))).toEqual([false, false, false]);
	expect(all[2]).toBe(slides[2]);
	expect(ids(slides[0]!)).toHaveLength(5);
});

it('puts a recording in the place of the earlier one', () => {
	const slides = [
		slide('a', [sound('song'), sound('old', true)], 900),
		slide('b', [sound('old b', true)], 700),
		slide('c', []),
		slide('d', []),
	];
	const next = applyNarrations(
		slides,
		new Map([
			['a', { shownMs: 2000.4, sound: recording(2.5) }],
			['b', { shownMs: 3000 }],
			['c', { shownMs: 1200 }],
			['gone', { shownMs: 1000, sound: recording(1) }],
		]),
		object,
	);
	const [kept, narration] = next[0]!.elements;
	expect(kept?.id).toBe('song');
	expect(narration).toMatchObject({
		type: 'media',
		isNarration: true,
		startMode: 'auto',
		hideWhenNotPlaying: true,
		metadata: { duration: 2.5 },
	});
	expect(narration!.x + narration!.width).toBeLessThan(1280);
	expect(narration!.y + narration!.height).toBeLessThan(720);
	// Never shorter than the sound.
	expect(next[0]!.transition).toEqual({ type: 'fade', advanceAfterMs: 2500 });
	// Without a sound the slide keeps the narration it had, and its time with it.
	expect(next[1]).toBe(slides[1]);
	expect(next[2]).toMatchObject({ transition: { type: 'none', advanceAfterMs: 1200 } });
	expect(next[3]).toBe(slides[3]);
});

async function reopen(handler: PptxHandler, slides: PptxSlide[]) {
	const saved = await handler.save(slides);
	const zip = await JSZip.loadAsync(saved);
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const next = new PptxHandler();
	const data = await next.load(saved.slice().buffer);
	const media = Object.keys(zip.files).filter((path) => /\/media\/./u.test(path));
	const sounds = media.filter((path) => path.endsWith('.wav'));
	return { handler: next, slide: data.slides[0]!, xml, sounds, media };
}

it('saves, reopens, replaces and clears a narration', async () => {
	const { handler, createSlide } = await PresentationBuilder.create();
	const blank = createSlide('Blank').build();
	const tell = (from: PptxSlide, seconds: number) =>
		applyNarrations(
			[from],
			new Map([[from.id, { shownMs: 0, sound: recording(seconds) }]]),
			object,
		);

	const first = await reopen(handler, tell(blank, 2));
	expect(first.xml).toMatch(/<p:audio isNarration="1"/u);
	expect(first.xml).toMatch(/<p:transition advTm="2000"/u);
	expect(first.slide.elements).toHaveLength(1);
	expect(first.slide.elements[0]).toMatchObject({
		isNarration: true,
		startMode: 'auto',
		hideWhenNotPlaying: true,
	});

	const second = await reopen(first.handler, tell(first.slide, 5));
	expect(second.slide.elements).toHaveLength(1);
	expect(second.slide.transition?.advanceAfterMs).toBe(5000);
	expect(second.sounds).toHaveLength(1);
	// One icon, and none is left of the first recording.
	expect(second.media).toHaveLength(2);

	const cleared = await reopen(second.handler, clearNarrations([second.slide]));
	expect(cleared.slide.elements).toHaveLength(0);
	expect(cleared.xml).not.toContain('p:audio');
	expect(cleared.media).toHaveLength(0);
	expect(cleared.slide.transition?.advanceAfterMs).toBe(5000);
});

it('takes the time out of the file again after an undo between two saves', async () => {
	const { handler: builder, createSlide } = await PresentationBuilder.create();
	const { handler, slide: loaded } = await reopen(builder, [createSlide('Blank').build()]);
	const timed: PptxSlide = {
		...loaded,
		isDirty: true,
		transition: { type: 'none', advanceAfterMs: 1234 },
	};
	expect((await reopen(handler, [timed])).slide.transition?.advanceAfterMs).toBe(1234);
	const undone = await reopen(handler, [loaded]);
	expect(undone.xml).not.toContain('p:transition');
	expect(undone.slide.transition?.advanceAfterMs).toBeUndefined();
	expect((await reopen(handler, [timed])).slide.transition?.advanceAfterMs).toBe(1234);
});

it('leaves no timing for a sound that was undone between two saves', async () => {
	const { handler: builder, createSlide } = await PresentationBuilder.create();
	const { handler, slide: loaded } = await reopen(builder, [createSlide('Blank').build()]);
	const told = applyNarrations(
		[loaded],
		new Map([[loaded.id, { shownMs: 0, sound: recording(2) }]]),
		object,
	);
	expect((await reopen(handler, told)).xml).toContain('<p:audio isNarration="1"');
	const undone = await reopen(handler, [loaded]);
	expect(undone.xml).not.toContain('p:timing');
	expect(undone.media).toHaveLength(0);
	expect((await reopen(handler, told)).xml).toContain('<p:audio isNarration="1"');
	const cleared = await reopen(handler, clearNarrations(told));
	expect(cleared.xml).not.toContain('p:timing');
	expect(cleared.slide.transition?.advanceAfterMs).toBe(2000);
});

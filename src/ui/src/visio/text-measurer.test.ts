import { describe, expect, it, vi } from 'vitest';
import {
	createCanvasTextMeasurer,
	MAX_TOP_UP,
	runMeasured,
	type MeasureContext,
} from './text-measurer';

/** A canvas that knows "Known" (600 units per character) and falls back for everything else. */
function canvas(): MeasureContext & { kerning: string[] } {
	const kerning: string[] = [];
	const context = {
		font: '',
		kerning,
		set fontKerning(value: string) {
			kerning.push(value);
		},
		get fontKerning() {
			return 'auto';
		},
		measureText(text: string) {
			const size = Number(/(\d+)px/.exec(context.font)![1]);
			const families = context.font.slice(context.font.indexOf('px') + 3);
			const advance = families.startsWith('"Known"')
				? /bold/.test(context.font)
					? 0.66
					: 0.6
				: /monospace$/.test(families)
					? 0.5
					: 0.45;
			return { width: text.length * advance * size };
		},
	};
	return context;
}
const style = (fontFamily: string, extra = {}) => ({
	fontFamily,
	fontSize: 12 / 72,
	bold: false,
	italic: false,
	...extra,
});

describe('canvas text measurer', () => {
	it('measures an installed family without kerning, scaled from a large size', () => {
		const context = canvas();
		const measurer = createCanvasTextMeasurer(context);
		expect(measurer.width('abcd', style('Known'))! * 72).toBeCloseTo(4 * 0.6 * 12, 6);
		expect(measurer.width('abcd', style('Known', { bold: true }))! * 72).toBeCloseTo(
			4 * 0.66 * 12,
			6,
		);
		expect(measurer.width('ab', style('Known', { letterSpacing: 1 / 72 }))! * 72).toBeCloseTo(
			2 * 0.6 * 12 + 2,
			6,
		);
		expect(context.kerning.every((value) => value === 'none')).toBe(true);
		expect(measurer.tolerance).toBeGreaterThan(0);
	});

	it('does not measure a family the browser would replace, or styles it cannot reproduce', () => {
		const measurer = createCanvasTextMeasurer(canvas());
		expect(measurer.width('abcd', style('Missing Font'))).toBeUndefined();
		expect(measurer.width('abcd', style('Bad"Name'))).toBeUndefined();
		expect(measurer.width('abcd', style('Known', { position: 'superscript' }))).toBeUndefined();
		expect(measurer.width('abcd', style('Known', { textCase: 'small-caps' }))).toBeUndefined();
	});
});

describe('Visio adds up code points (#446)', () => {
	/** A canvas that joins "fi" (0.1 em narrower) and draws "Known" at 0.6 em a character. */
	function ligatures(): MeasureContext & { measured: string[] } {
		const measured: string[] = [];
		const context = {
			font: '',
			fontKerning: 'auto',
			measured,
			measureText(text: string) {
				measured.push(text);
				const size = Number(/(\d+)px/.exec(context.font)![1]);
				const known = context.font.includes('px "Known"');
				const width = [...text].length * (known ? 0.6 : 0.5) - (text.includes('fi') ? 0.1 : 0);
				return { width: width * size };
			},
		};
		return context;
	}

	it('measures each code point on its own, so no ligature or shaping applies', () => {
		const context = ligatures();
		const measurer = createCanvasTextMeasurer(context);
		expect(measurer.width('fifi', style('Known'))! * 72).toBeCloseTo(4 * 0.6 * 12, 6);
		expect(measurer.width('\u{1F600}', style('Known'))! * 72).toBeCloseTo(0.6 * 12, 6);
		// Each character once, after the availability probes.
		const characters = context.measured.filter((text) => [...text].length === 1);
		expect(characters).toEqual(['f', 'i', '\u{1F600}']);
	});
});

describe("the page's advances for a host FontFace (#446)", () => {
	const advances = [
		{ family: 'Host Face', bold: false, italic: false, widths: { a: 0.5, b: 0.25 } },
		{ family: 'Host Face', bold: true, italic: false, widths: { a: 0.75, b: 0.5 } },
	];

	it('adds them up for the family and style they cover, before asking the canvas', () => {
		const context = canvas();
		const measurer = createCanvasTextMeasurer(context, advances);
		expect(measurer.width('abba', style('host face'))! * 72).toBeCloseTo(1.5 * 12, 6);
		expect(measurer.width('ab', style('Host Face', { bold: true }))! * 72).toBeCloseTo(
			1.25 * 12,
			6,
		);
		expect(measurer.width('ab', style('Host Face', { letterSpacing: 1 / 72 }))! * 72).toBeCloseTo(
			0.75 * 12 + 2,
			6,
		);
		// A character or style they do not cover is not measured, and is noted for the page to
		// measure; the canvas cannot see the page's face, so it is never asked.
		expect(measurer.width('abc', style('Host Face'))).toBeUndefined();
		expect(measurer.width('ab', style('Host Face', { italic: true }))).toBeUndefined();
		expect([...measurer.missing]).toEqual(['c', 'a', 'b']);
		expect(context.kerning).toEqual([]);
	});

	it('measures characters it lacks provisionally while an edit finds them, then exactly', () => {
		const measurer = createCanvasTextMeasurer(canvas(), advances);
		expect(measurer.width('aΩ\u{1F600}', style('Host Face'))).toBeUndefined();
		// One entry per code point: the surrogate pair is one character.
		expect([...measurer.missing]).toEqual(['Ω', '\u{1F600}']);
		measurer.provisional = true;
		expect(measurer.width('aΩ', style('Host Face'))! * 72).toBeCloseTo((0.5 + 0.5) * 12, 6);
		measurer.add([
			{ family: 'Host Face', bold: false, italic: false, widths: { Ω: 0.7, '\u{1F600}': 1 } },
		]);
		measurer.provisional = false;
		expect(measurer.width('aΩ\u{1F600}', style('Host Face'))! * 72).toBeCloseTo(2.2 * 12, 6);
		// The earlier advances stay.
		expect(measurer.width('b', style('Host Face'))! * 72).toBeCloseTo(0.25 * 12, 6);
	});

	it('adds a combining mark its own advance, as Visio does', () => {
		const measurer = createCanvasTextMeasurer(null, [
			{ family: 'Host Face', bold: false, italic: false, widths: { e: 0.5, '́': 0 } },
		]);
		expect(measurer.width('ée', style('Host Face'))! * 72).toBeCloseTo(12, 6);
	});

	it('measures with them where the worker has no canvas', () => {
		const measurer = createCanvasTextMeasurer(null, advances);
		expect(measurer.width('ab', style('Host Face'))! * 72).toBeCloseTo(0.75 * 12, 6);
		expect(measurer.width('ab', style('Known'))).toBeUndefined();
	});
});

describe('runMeasured (#446)', () => {
	const advances = [{ family: 'Host Face', bold: false, italic: false, widths: { a: 0.5 } }];
	const measured = (needs: string[], advance: number) => [
		{
			family: 'Host Face',
			bold: false,
			italic: false,
			widths: Object.fromEntries(needs.map((char) => [char, advance])),
		},
	];
	/** An edit that measures `texts` in turn and returns their widths (pt). */
	const editOf = (measurer: ReturnType<typeof createCanvasTextMeasurer>, texts: string[]) => {
		const runs: (number | undefined)[][] = [];
		const run = async () => {
			const widths = texts.map((text) => {
				const width = measurer.width(text, style('Host Face'));
				return width === undefined ? undefined : Math.round(width * 72 * 1000) / 1000;
			});
			runs.push(widths);
			return widths;
		};
		return { run, runs };
	};

	it('asks the page once for every character the edit lacked, then runs it again', async () => {
		const measurer = createCanvasTextMeasurer(null, advances);
		const { run, runs } = editOf(measurer, ['aΩ', 'Жa']);
		const ask = vi.fn(async (needs: string[]) => measured(needs, 0.75));
		expect(await runMeasured(run, measurer, ask)).toEqual([15, 15]);
		expect(ask.mock.calls).toEqual([[['Ω', 'Ж']]]);
		expect(runs).toHaveLength(2);
	});

	it('runs an edit that lacks nothing once, and one without host faces as it is', async () => {
		const measurer = createCanvasTextMeasurer(null, advances);
		const { run, runs } = editOf(measurer, ['aa']);
		const ask = vi.fn(async () => []);
		expect(await runMeasured(run, measurer, ask)).toEqual([12]);
		expect(runs).toHaveLength(1);
		expect(await runMeasured(async () => 'done', undefined, ask)).toBe('done');
		expect(ask).not.toHaveBeenCalled();
	});

	it('leaves text the page cannot measure unmeasured, and does not ask again', async () => {
		const measurer = createCanvasTextMeasurer(null, advances);
		const { run, runs } = editOf(measurer, ['aΩ']);
		const ask = vi.fn(async () => []);
		expect(await runMeasured(run, measurer, ask)).toEqual([undefined]);
		expect(ask).toHaveBeenCalledOnce();
		// The first pass measured Ω provisionally, the last one leaves the text unmeasured.
		expect(runs).toEqual([[12], [undefined]]);
		expect(measurer.provisional).toBe(false);
	});

	it('asks for at most MAX_TOP_UP characters at a time and settles after two top-ups', async () => {
		const measurer = createCanvasTextMeasurer(null, advances);
		const many = Array.from({ length: MAX_TOP_UP * 3 }, (_, index) =>
			String.fromCodePoint(0x4e00 + index),
		).join('');
		const { run, runs } = editOf(measurer, [many]);
		const ask = vi.fn(async (needs: string[]) => measured(needs, 1));
		expect(await runMeasured(run, measurer, ask)).toEqual([undefined]);
		expect(ask.mock.calls.map(([needs]) => needs.length)).toEqual([MAX_TOP_UP, MAX_TOP_UP]);
		expect(runs).toHaveLength(3);
	});
});

describe('Visio shapes Arabic and Indic text (#446)', () => {
	/**
	 * A canvas where "Known" is 0.6 em a character, but a run of Arabic letters joins: each letter
	 * after the first is 0.2 em narrower, as in a cursive font. Recorded with Visio 16, TEXTWIDTH
	 * of such text equals the whole run's shaped width, not the sum of its letters' own advances
	 * (scripts/office/visio/record-visio-text-shaping.ps1: Noto Naskh Arabic, Amiri, Tahoma and Nirmala UI).
	 */
	function joining(): MeasureContext & { measured: string[] } {
		const measured: string[] = [];
		const context = {
			font: '',
			fontKerning: 'auto',
			measured,
			measureText(text: string) {
				measured.push(text);
				const size = Number(/(\d+)px/.exec(context.font)![1]);
				const known = context.font.includes('px "Known"');
				const letters = [...text];
				const arabic = letters.filter((letter) => /[؀-ۿ]/u.test(letter)).length;
				const joined = arabic > 1 ? (arabic - 1) * 0.2 : 0;
				return { width: (letters.length * (known ? 0.6 : 0.5) - joined) * size };
			},
		};
		return context;
	}
	const salam = 'سلام';

	it('measures a run of Arabic letters whole, and the Latin around it code point by code point', () => {
		const context = joining();
		const measurer = createCanvasTextMeasurer(context);
		expect(measurer.width(salam, style('Known'))! * 72).toBeCloseTo((4 * 0.6 - 3 * 0.2) * 12, 6);
		// "ab" then a run with its inner space, then "c": the space between two words belongs to
		// the run, so the joined width is that of the string as it is drawn.
		const mixed = `ab ${salam} ${salam}c`;
		const word = 4 * 0.6 - 3 * 0.2;
		expect(measurer.width(mixed, style('Known'))! * 72).toBeCloseTo(
			(4 * 0.6 + (9 * 0.6 - 7 * 0.2)) * 12,
			6,
		);
		expect(word).toBeGreaterThan(0);
		expect(context.measured).toContain(salam);
		expect(context.measured).toContain(`${salam} ${salam}`);
	});

	it('leaves Hebrew and Latin to the code point sum', () => {
		const context = joining();
		const measurer = createCanvasTextMeasurer(context);
		measurer.width('שלום Hello', style('Known'));
		// No run was measured whole: Hebrew does not join, and Latin never does.
		const whole = context.measured.filter(
			(text) => [...text].length > 1 && (/[א-ת]/u.test(text) || text.includes('Hello')),
		);
		expect(whole).toEqual([]);
	});

	it('asks the page for the runs of a host FontFace and measures them whole once it has them', () => {
		const measurer = createCanvasTextMeasurer(joining(), [
			{ family: 'Host Face', bold: false, italic: false, widths: { a: 0.5 } },
		]);
		expect(measurer.width(`a${salam}`, style('Host Face'))).toBeUndefined();
		expect([...measurer.missing]).toEqual([salam]);
		measurer.add([{ family: 'Host Face', bold: false, italic: false, widths: { [salam]: 1.5 } }]);
		expect(measurer.width(`a${salam}`, style('Host Face'))! * 72).toBeCloseTo(2 * 12, 6);
	});
});

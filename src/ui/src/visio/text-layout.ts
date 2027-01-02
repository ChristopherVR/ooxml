import { visioCasedPieces, type VisioTextRun } from 'ooxml-core/visio';
import { visioFontStack } from './font-stack';
import {
	createReferenceTextMeasurer,
	type ReferenceTextMeasurer,
} from '../fonts/reference-measure';
import { runDisplaySize, visioVerticalMeasure } from 'ooxml-core/visio/ui';
export type MeasureText = (text: string, run: VisioTextRun) => number;
export interface TextLayoutLimits {
	maxCharacters: number;
	maxMeasurements: number;
	maxLines: number;
	maxFragments: number;
	maxShapeCharacters: number;
	maxShapeMeasurements: number;
	maxShapeLines: number;
	maxShapeFragments: number;
	maxCacheEntries: number;
}
const DEFAULT_LIMITS: TextLayoutLimits = {
	maxCharacters: 250_000,
	maxMeasurements: 50_000,
	maxLines: 20_000,
	maxFragments: 30_000,
	maxShapeCharacters: 50_000,
	maxShapeMeasurements: 10_000,
	maxShapeLines: 5000,
	maxShapeFragments: 10_000,
	maxCacheEntries: 4096,
};
export class TextLayoutBudgetError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'TextLayoutBudgetError';
	}
}
interface MeasurementCache {
	byMeasure: WeakMap<MeasureText, Map<string, number>>;
	entries: number;
}
/** One bounded measurement cache and work budget per render; shape scopes share both. */
export class TextLayoutBudget {
	#characters = 0;
	#measurements = 0;
	#lines = 0;
	#fragments = 0;
	#drawing?: TextLayoutBudget;
	#exhausted = false;
	private constructor(
		readonly limits: Readonly<TextLayoutLimits>,
		private readonly cache: MeasurementCache,
		private readonly parent?: TextLayoutBudget,
	) {}
	static create(options: Partial<TextLayoutLimits> = {}): TextLayoutBudget {
		const limits = { ...DEFAULT_LIMITS, ...options };
		if (Object.values(limits).some((value) => !Number.isSafeInteger(value) || value <= 0))
			throw new TextLayoutBudgetError('Text layout limits must be positive safe integers.');
		return new TextLayoutBudget(Object.freeze(limits), { byMeasure: new WeakMap(), entries: 0 });
	}
	get characters(): number {
		return this.#characters;
	}
	get measurements(): number {
		return this.#measurements;
	}
	get lines(): number {
		return this.#lines;
	}
	get fragments(): number {
		return this.#fragments;
	}
	/**
	 * What drawing the text of the page may cost beside laying it out, a fragment being a few elements.
	 * Text past it is drawn more simply, so it leaves the budget of the layout alone.
	 */
	get drawing(): TextLayoutBudget {
		return (this.#drawing ??= new TextLayoutBudget(this.limits, this.cache));
	}
	/** Whether it had no room for something. */
	get exhausted(): boolean {
		return this.#exhausted;
	}
	/** A shape may be omitted without consuming the rest of the page's budget. */
	forShape(): TextLayoutBudget {
		return new TextLayoutBudget(
			Object.freeze({
				...this.limits,
				maxCharacters: Math.min(this.limits.maxCharacters, this.limits.maxShapeCharacters),
				maxMeasurements: Math.min(this.limits.maxMeasurements, this.limits.maxShapeMeasurements),
				maxLines: Math.min(this.limits.maxLines, this.limits.maxShapeLines),
				maxFragments: Math.min(this.limits.maxFragments, this.limits.maxShapeFragments),
			}),
			this.cache,
			this,
		);
	}
	reserveCharacters(count: number): void {
		if (
			!Number.isSafeInteger(count) ||
			count < 0 ||
			this.#characters + count > this.limits.maxCharacters
		)
			throw new TextLayoutBudgetError('Text layout exceeds its character budget.');
		this.parent?.reserveCharacters(count);
		this.#characters += count;
	}
	reserveLine(): void {
		if (this.#lines >= this.limits.maxLines)
			throw new TextLayoutBudgetError('Text layout exceeds its line budget.');
		this.parent?.reserveLine();
		++this.#lines;
	}
	/** Reserves fragments, and says whether there was room for them. */
	takeFragments(count: number): boolean {
		if (
			this.#fragments + count > this.limits.maxFragments ||
			this.parent?.takeFragments(count) === false
		) {
			this.#exhausted = true;
			return false;
		}
		this.#fragments += count;
		return true;
	}
	reserveFragment(count = 1): void {
		if (!this.takeFragments(count))
			throw new TextLayoutBudgetError('Text layout exceeds its styled-fragment budget.');
	}
	private takeMeasurement(): boolean {
		if (
			this.#measurements >= this.limits.maxMeasurements ||
			this.parent?.takeMeasurement() === false
		) {
			this.#exhausted = true;
			return false;
		}
		++this.#measurements;
		return true;
	}
	measure(text: string, run: VisioTextRun, measure: MeasureText): number {
		if (
			run.fontFamily.length > 1024 ||
			!Number.isFinite(run.fontSize) ||
			run.fontSize < 0 ||
			run.fontSize > 100
		)
			throw new TextLayoutBudgetError('Text layout has an invalid font specification.');
		// Long tokens are measured once but not retained in cache. Style and function are part of the key.
		const key =
			text.length <= 256
				? JSON.stringify([
						run.fontFamily,
						run.fallbackFont,
						run.fontSize,
						run.bold,
						run.italic,
						run.letterSpacing,
						run.fontScale,
						run.position,
						run.positionSize,
						run.textCase,
						// How far apart ideographs are in vertical text, which `Char.AsianFont` decides.
						run.hanLines?.[9],
						text,
					])
				: undefined;
		const cache = this.cache.byMeasure.get(measure);
		const cached = key === undefined ? undefined : cache?.get(key);
		if (cached !== undefined) return cached;
		if (!this.takeMeasurement())
			throw new TextLayoutBudgetError('Text layout exceeds its measurement budget.');
		const width = measure(text, run);
		if (!Number.isFinite(width) || width < 0)
			throw new TextLayoutBudgetError('Text measurement returned an invalid width.');
		if (key !== undefined && this.cache.entries < this.limits.maxCacheEntries) {
			const entries = cache ?? new Map<string, number>();
			if (!cache) this.cache.byMeasure.set(measure, entries);
			entries.set(key, width);
			++this.cache.entries;
		}
		return width;
	}
}
export const createTextLayoutBudget = (options: Partial<TextLayoutLimits> = {}): TextLayoutBudget =>
	TextLayoutBudget.create(options);

/** Visio adds up the advances of the characters: it neither kerns nor joins them to ligatures. */
const PLAIN_ADVANCES = { kerning: 'none', ligatures: 'none' } as const;
/**
 * Full-width forms: next to each other a browser can take them from another fallback font than
 * alone (a yen sign and a digit in Arial are 1.68 em wide in Chromium, not 2).
 */
const FULL_WIDTH = /[\uff00-\uffef]/;
let canvas: ReferenceTextMeasurer | null | undefined;
function referenceMeasurer(): ReferenceTextMeasurer | null {
	if (canvas === undefined) {
		const context =
			typeof CanvasRenderingContext2D === 'undefined'
				? null
				: document.createElement('canvas').getContext('2d');
		canvas = context && createReferenceTextMeasurer(context, document);
	}
	return canvas;
}
const cssFont = (run: VisioTextRun, bold: boolean | undefined) => (px: number) =>
	`${run.italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${px}px ${visioFontStack(run.fontFamily, run.fallbackFont)}`;

const boldExtras = new Map<string, number>();
/**
 * What the browser adds to each letter, in em, where a font has no bold and it makes one: 0.02 for
 * MS Gothic, MS PGothic, SimSun and Lucida Console on Windows, nothing for most others. Visio adds one
 * unit of the font's grid at most, so text is measured and painted without it.
 */
export function madeBoldExtra(run: VisioTextRun): number {
	const reference = run.bold ? referenceMeasurer() : null;
	if (!reference) return 0;
	const key = cssFont(run, true)(1);
	let extra = boldExtras.get(key);
	if (extra === undefined) {
		const [narrow = 0, ...others] = ['i', 'a', 'W'].map(
			(letter) =>
				reference.widthPerPx(letter, cssFont(run, true), PLAIN_ADVANCES) -
				reference.widthPerPx(letter, cssFont(run, false), PLAIN_ADVANCES),
		);
		// A real bold widens each letter by its own amount.
		extra =
			narrow > 0.001 && others.every((other) => Math.abs(other - narrow) < 0.0005) ? narrow : 0;
		if (boldExtras.size >= 512) boldExtras.clear();
		boldExtras.set(key, extra);
	}
	return extra;
}

export const measureBrowserText: MeasureText = (text, run) => {
	const reference = referenceMeasurer();
	const count = Array.from(text).length;
	const spacing = (run.letterSpacing ?? 0) * count;
	// Char.FontScale widens or narrows the letters and spaces, not the spacing added between them.
	const size = runDisplaySize(run) * (run.fontScale ?? 1);
	if (!reference) return Math.max(0, count * size * 0.55 + spacing);
	// Measured at a reference size: the browser rounds 8 pt (10.6667 px) down to 10.66 px.
	const font = cssFont(run, run.bold);
	const extra = madeBoldExtra(run);
	const width = (value: string, scale: number) =>
		(FULL_WIDTH.test(value) ? Array.from(value) : [value]).reduce(
			(sum, part) =>
				sum +
				reference.widthPerPx(part, font, PLAIN_ADVANCES) -
				(extra && extra * Array.from(part).length),
			0,
		) *
		size *
		scale;
	return Math.max(
		0,
		visioCasedPieces(text, run).reduce(
			(sum, piece) => sum + width(piece.text, piece.scale),
			spacing,
		),
	);
};
/** How long text is along the lines of vertical text. */
export const measureVerticalText: MeasureText = visioVerticalMeasure(measureBrowserText);

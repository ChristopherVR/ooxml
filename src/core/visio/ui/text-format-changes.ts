import type { VisioDocument, VisioParagraph, VisioShape, VisioTextRun } from '../model';
import { visioTextDialogValues, type VisioTextDialogPatch } from './text-dialog';
import type { VisioFormattedSpan } from './text-range-format';

/** A property of part of a text, as one `format-text` command sets it. */
export interface VisioFormatChange {
	start: number;
	end: number;
	patch: VisioTextDialogPatch;
}
/**
 * The most commands one change of a text may take for its formats. Each one looks for formulas in the
 * whole drawing, and an edit has ten seconds: a hundred took 0.6 s in a drawing of one shape, 2 s in
 * one of 500 and 8 s in one of 2,000. This many take one to four.
 */
export function visioMaxFormatChanges({ pages }: Pick<VisioDocument, 'pages'>): number {
	let shapes = 0;
	const pending = pages.map((page) => page.shapes);
	for (const list of pending) {
		shapes += list.length;
		for (const { children } of list) if (children.length) pending.push(children);
	}
	return Math.min(100, Math.max(1, Math.floor(60_000 / Math.max(1, shapes))));
}
/**
 * The most parts with a format of their own that a text being edited takes from pastes: it is shown
 * anew for every key. Parts that ask for what the text looks like already need no command.
 */
export const VISIO_MAX_FORMAT_SPANS = 1000;

type Values = Readonly<Record<string, unknown>>;
interface Part {
	start: number;
	end: number;
	/** What the part looks like now; worked out when it is asked for. */
	values(): Values;
}

/** Properties that one command sets together. Setting a colour also makes it opaque. */
const CHARACTERS: readonly (readonly string[])[] = [
	['fontFamily'],
	['fontSize'],
	['fontColor', 'fontColorTheme', 'fontTransparency'],
	['bold'],
	['italic'],
	['underline'],
	['strikethrough'],
	['textCase'],
	['textPosition'],
	['language'],
	['letterSpacing'],
];
const PARAGRAPHS: readonly (readonly string[])[] = [
	['horizontalAlign'],
	['indentLeft'],
	['indentRight'],
	['indentFirst'],
	['spaceBefore'],
	['spaceAfter'],
	['bulletStyle', 'bulletText'],
];

const HEX = /^#[0-9a-f]{6}$/i;
/** The format of a run and a paragraph in the words of a `format-text` command. */
export function visioFormatValues(
	shape: VisioShape,
	run?: VisioTextRun,
	paragraph?: VisioParagraph,
): Values {
	const { text } = shape;
	const values: Record<string, unknown> = {
		...visioTextDialogValues({
			...shape,
			text: {
				...text,
				runs: run ? [run] : text.runs.slice(0, 1),
				paragraphs: paragraph ? [paragraph] : [],
			},
		}),
	};
	// The dialog shows these as something they are not.
	if (!HEX.test((run ?? text).color)) delete values.fontColor;
	if (paragraph?.horizontalAlign === 'distributed') delete values.horizontalAlign;
	return values;
}

const once = (make: () => Values) => {
	let made: Values | undefined;
	return () => (made ??= make());
};
function runParts(shape: VisioShape): Part[] {
	let end = 0;
	const parts = shape.text.runs.map((run) => ({
		start: end,
		end: (end += run.text.length),
		values: once(() => visioFormatValues(shape, run)),
	}));
	// Text typed in a shape without any is in no run yet.
	return [...parts, { start: end, end: Infinity, values: once(() => visioFormatValues(shape)) }];
}

const same = (now: unknown, asked: unknown): boolean =>
	typeof now === 'number' && typeof asked === 'number'
		? Math.abs(now - asked) < 0.01
		: typeof now === 'string' && typeof asked === 'string'
			? now.toLowerCase() === asked.toLowerCase()
			: now === asked;
/** Whether a part does not have all of `asked` yet. */
const differs = (now: Values, asked: Values): boolean =>
	Object.entries({ ...(asked.fontColor !== undefined && { fontTransparency: 0 }), ...asked }).some(
		([name, value]) => !same(now[name], value),
	);

/** `gap` is how far apart two spans are that follow each other: the break between paragraphs. */
function changesOf(
	spans: readonly { start: number; end: number; values: Values }[],
	groups: typeof CHARACTERS,
	parts: readonly Part[],
	gap: 0 | 1,
): VisioFormatChange[] {
	const found = new Map<string, { start: number; end: number; patch: Record<string, unknown> }>();
	for (const group of groups) {
		let open:
			| { start: number; end: number; asked: Values; key: string; needed: boolean }
			| undefined;
		const close = () => {
			if (open?.needed) {
				const { start, end, asked } = open;
				const at = `${start}:${end}`;
				const change = found.get(at) ?? { start, end, patch: {} };
				Object.assign(change.patch, asked);
				found.set(at, change);
			}
			open = undefined;
		};
		let first = 0;
		for (const { start, end, values } of spans) {
			const asked = Object.fromEntries(
				group.filter((name) => values[name] !== undefined).map((name) => [name, values[name]]),
			);
			const key = JSON.stringify(asked);
			if (!open || open.key !== key || start - open.end > gap) {
				close();
				if (key === '{}') continue;
				open = { start, end, asked, key, needed: false };
			}
			open.end = end;
			while (first < parts.length && parts[first]!.end + gap <= start) first++;
			for (let at = first; !open.needed && at < parts.length; at++) {
				const part = parts[at]!;
				if (part.start >= end + gap) break;
				open.needed = differs(part.values(), asked);
			}
		}
		close();
	}
	return [...found.values()];
}

/**
 * The fewest `format-text` commands that give the text of `shape` the formats of `spans`, which are in
 * the order of the text. Neighbours that want the same of a property share a command, and what the
 * text looks like already needs none.
 */
export function visioFormatChanges(
	shape: VisioShape,
	spans: readonly VisioFormattedSpan[],
): VisioFormatChange[] {
	const characters = spans.filter((span) => !span.paragraph && span.end > span.start);
	const paragraphs = spans.filter((span) => span.paragraph);
	return [
		...changesOf(
			characters.map(({ start, end, patch }) => ({ start, end, values: { ...patch } })),
			CHARACTERS,
			characters.length ? runParts(shape) : [],
			0,
		),
		...changesOf(
			paragraphs.map(({ start, end, paragraph }) => ({ start, end, values: { ...paragraph } })),
			PARAGRAPHS,
			paragraphs.length
				? (shape.text.paragraphs ?? []).map((item) => ({
						start: item.start,
						end: item.end,
						values: once(() => visioFormatValues(shape, undefined, item)),
					}))
				: [],
			1,
		),
	];
}

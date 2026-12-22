// Some fields of the model are markup that saving copies as it is, with the relationships it names:
// a comment or a drawing brought in by a comparison, or an equation. The editor sets them when it
// reads a file. In a shared document a co-author's editor can set them too, so before a document that
// was shared is saved, exported or handed to the host, only the markup known from the user's own
// document stays, and an equation that is only a formula. The shared document itself is not changed:
// everybody goes on seeing what they saw.
import { onlyFormula } from '../equation-content';
import type { Comment, DocumentModel, InlineImage, TextRun } from '../model';
import { decodeXmlEntities } from '../../xml/lite-doc';
import { parseXml } from '../xml';

/** The markup of a document from before it was shared (`ownMarkup`). */
export type OwnMarkup = ReadonlySet<string>;

type Fields = Record<string, unknown>;

/** Something of an object that is copied to the file. */
interface Copied {
	/** The name of the list that holds the objects. */
	list: string;
	/** What `value` copies; undefined for nothing. */
	markup(value: Fields): unknown;
	/** Whether it can be copied although it is not in `own`. */
	harmless?(value: Fields, own: OwnMarkup): boolean;
	/** `value` with what is written instead. */
	without(value: Fields): Fields;
}

function omit<T extends object, K extends keyof T>(value: T, ...names: K[]): Omit<T, K> {
	const kept = { ...value };
	for (const name of names) delete kept[name];
	return kept;
}

/** Whether saving can write `image` as a new drawing, from its fields alone. */
const writable = ({ shape, chart, ink, payload, pictureWatermark, ...image }: InlineImage) =>
	!!(
		(image.partName && !image.unsupported) ||
		shape?.editable ||
		shape?.groupChildren ||
		chart?.chartSpace ||
		chart?.chartExSpace ||
		ink ||
		payload ||
		pictureWatermark
	);

/** A run whose drawing is written from its fields, or as its text where that cannot be done. */
function runWithoutDrawingMarkup({ image, ...run }: TextRun): TextRun {
	const drawing: InlineImage = omit(image!, 'sourceXml', 'sourceRelationships');
	if (!writable(drawing))
		return { ...run, text: drawing.altText ?? drawing.textBoxText?.join(' ') ?? '' };
	// The parts of a chart are in the file it was copied from: it is written with parts of its own.
	if (drawing.chart) drawing.chart = omit(drawing.chart, 'relId', 'partName', 'workbookPartName');
	return { ...run, image: drawing };
}

/** More than any formula has; the markup of a longer one is not read. */
const MAX_FORMULA = 1024 * 1024;

/** The text of markup that is not well-formed on its own: only the document declares a prefix. */
const looseText = (omml: string): string =>
	Array.from(
		omml.matchAll(/<(?:[\w.-]+:)?t(?:\s[^<>]*)?(?<!\/)>([^<]*)</g),
		([, text = '']) => decodeXmlEntities(text) ?? text,
	).join('');

/** The text of an equation. */
function formulaText(omml: unknown): string {
	if (typeof omml !== 'string' || omml.length > MAX_FORMULA) return '';
	try {
		return Array.from(parseXml(omml).documentElement?.getElementsByTagName('*') ?? [])
			.filter(({ localName }) => localName === 't')
			.map(({ textContent }) => textContent ?? '')
			.join('');
	} catch {
		return looseText(omml);
	}
}
const formulaOf = (value: Fields): unknown => (value as Partial<TextRun>).equation?.omml;
const isFormula = (omml: string) =>
	omml.length <= MAX_FORMULA && onlyFormula(omml, { annotations: true });

/** The markup an equation that is more than a formula had before the user edited it, by its new one. */
const edited = new Map<string, string>();

/**
 * Notes that the user of this page edited an equation. What they type is always a formula, but in a
 * paragraph of several equations the others keep their markup: it stays the document's own.
 */
export function equationEdited(before: string, after: string): void {
	if (before !== after && !isFormula(after)) edited.set(after, before);
}

/** Whether the user of this page made `omml` from an equation of `own`. */
function editedFromOwn(omml: string, own: OwnMarkup): boolean {
	const passed = new Set<string>();
	for (let from = edited.get(omml); from !== undefined; from = edited.get(from)) {
		if (own.has(JSON.stringify(['runs', from]))) return true;
		if (passed.has(from)) return false;
		passed.add(from);
	}
	return false;
}

const COPIED: readonly Copied[] = [
	{
		list: 'comments',
		markup({ contentXml, contentRelationships }: Partial<Comment>) {
			return contentXml || contentRelationships ? [contentXml, contentRelationships] : undefined;
		},
		without: (value) => omit(value, 'contentXml', 'contentRelationships'),
	},
	{
		list: 'runs',
		markup({ image }: Partial<TextRun>) {
			const { sourceXml, sourceRelationships } = image ?? {};
			return sourceXml || sourceRelationships ? [sourceXml, sourceRelationships] : undefined;
		},
		without: (value) => ({ ...runWithoutDrawingMarkup(value as unknown as TextRun) }),
	},
	{
		list: 'runs',
		markup: (value) => (value.equation ? (formulaOf(value) ?? null) : undefined),
		harmless(value, own) {
			const omml = formulaOf(value);
			return typeof omml === 'string' && (isFormula(omml) || editedFromOwn(omml, own));
		},
		without: (value) => ({ ...omit(value, 'equation'), text: formulaText(formulaOf(value)) }),
	},
];
/** The parts of the model that hold such objects, at any depth. */
const PARTS = ['blocks', 'comments', 'footnotes', 'endnotes', 'sections'] as const;

/**
 * `value`, found under `name`, with every object in it that copies markup replaced by what `read`
 * makes of it. A part in which nothing is replaced stays the same object.
 */
function mapMarkup(
	name: string,
	value: unknown,
	read: (markup: string, value: Fields, copied: Copied) => Fields,
	seen?: WeakMap<object, unknown>,
): unknown {
	if (Array.isArray(value)) {
		const items = value.map((item) => mapMarkup(name, item, read, seen));
		return items.some((item, index) => item !== value[index]) ? items : value;
	}
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
	const known = seen?.get(value);
	if (known) return known;
	let result = value as Fields;
	for (const copied of COPIED) {
		const markup = copied.list === name ? copied.markup(result) : undefined;
		if (markup !== undefined) result = read(JSON.stringify([name, markup]), result, copied);
	}
	for (const key of Object.keys(result)) {
		const field = mapMarkup(key, result[key], read, seen);
		if (field === result[key]) continue;
		if (result === value) result = { ...result };
		result[key] = field;
	}
	if (name === 'blocks') seen?.set(value, result);
	return result;
}

/** The checked blocks of a document: one edit changes few of them, and each change is told. */
const checkedBlocks = new WeakMap<OwnMarkup, WeakMap<object, unknown>>();

/** The markup in `models`, the user's own document: as it was read, and as it is now. */
export function ownMarkup(...models: readonly (Partial<DocumentModel> | undefined)[]): OwnMarkup {
	const own = new Set<string>();
	for (const model of models)
		for (const part of PARTS)
			mapMarkup(part, model?.[part], (markup, value) => {
				own.add(markup);
				return value;
			});
	return own;
}

/**
 * `model` with no markup to be copied that is not from `own`: the text or the picture is written
 * instead. The same model when it has none.
 */
export function withOwnMarkup(model: DocumentModel, own: OwnMarkup): DocumentModel {
	let checked = model;
	let seen = checkedBlocks.get(own);
	if (!seen) checkedBlocks.set(own, (seen = new WeakMap()));
	for (const part of PARTS) {
		const value = mapMarkup(
			part,
			model[part],
			(markup, item, copied) =>
				own.has(markup) || copied.harmless?.(item, own) ? item : copied.without(item),
			seen,
		);
		if (value !== model[part]) checked = { ...checked, [part]: value };
	}
	return checked;
}

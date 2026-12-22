// Some fields of the model are markup that saving copies as it is, with the relationships it names:
// a comment or a drawing brought in by a comparison. The editor sets them when it reads a
// file. In a shared document a co-author's editor can set them too, so before a document that
// was shared is saved, exported or handed to the host, only the markup known from the user's own
// document stays. The shared document itself is not changed:
// everybody goes on seeing what they saw.
import type { Comment, DocumentModel, InlineImage, TextRun } from '../model';

/** The markup of a document from before it was shared (`ownMarkup`). */
export type OwnMarkup = ReadonlySet<string>;

type Fields = Record<string, unknown>;

/** Something of an object that is copied to the file. */
interface Copied {
	/** The name of the list that holds the objects. */
	list: string;
	/** What `value` copies; undefined for nothing. */
	markup(value: Fields): unknown;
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
			(markup, item, copied) => (own.has(markup) ? item : copied.without(item)),
			seen,
		);
		if (value !== model[part]) checked = { ...checked, [part]: value };
	}
	return checked;
}

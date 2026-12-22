// Some fields of the model are markup that saving copies as it is, with the relationships it names.
// The editor sets them when it reads a file. In a shared document a co-author's editor can set them
// too, so before a document that was shared is saved, exported or handed to the host, they are
// checked here. Markup known from the user's own document always stays. The shared document itself is
// not changed: everybody goes on seeing what they saw.
//
// Every field that ends in the package as markup, a part or a relationship, and its check for a
// value that is not from the own document:
// - Comments, `contentXml` and `contentRelationships`: left out here; the text is written.
// - Drawings, `sourceXml` and `sourceRelationships`: left out here; the drawing's fields are written,
//   or its text.
// - Equations, `omml`: `onlyFormula` here, or edited from an own one; else the text is written.
// - Phonetic guides, `sourceXml`: `onlyPhoneticGuide` here, and `writeRuby` writes no other shape;
//   else the base text is written.
// - Every other field named `...Xml` or `...extLst` and the `printSettings` of a chart, at any depth:
//   `onlyFormatting` here, with pictures the own document has; else the field is left out
//   and what the model holds beside it is written. These are the kept and restored properties of runs
//   and paragraphs, the former properties of tracked changes, form field data, the fills, lines,
//   effects, 3-D, custom geometry and text of drawings, charts, the definitions of diagrams, and the
//   theme. What cannot be written without its markup becomes something that can (`savablePart`).
// - Content controls, `sourceXml` and `endSourceXml`: checked by their writer for every document
//   (`verbatimProperties`, `verbatimEndProperties`).
// - Mail merge, `dataSource`, `odsoSource` and `query`: left out here, for they name a file or a
//   database.
// - Bibliography, `packageInformation.bibliography.xml`: a list of sources or left out here.
// - Links, `href`: the scheme is checked when the relationship is made (`addExternalHyperlink`).
//   `relationshipId`: an id only, which makes no relationship.
// - Picture fills, `relId` and `linkRelId`, and the `relId` of a chart in a group: written as ids; left
//   out here unless the own document has them, or the theme (`media`), the chart or the diagram
//   (`bringsPicture`) brings the picture.
// - Chart text, `xml` of a picture bullet and of what the model has no field for: as `...Xml` above.
// - Pictures, 3-D models and embedded documents: the parts come through the shared media, which takes
//   known picture, model and Office types (`yjs-media.ts`); their relationships are internal.
// - Charts, diagrams and ink: parts written from the model, with the check of their `...Xml` above.
// - `attachedTemplate`: saving only removes it.
// - Table, row and cell properties `writtenProperties`: attributes of a fixed list of elements.
// - Headers and footers, `sourcePartName`: a part of the opened file whose relationships are copied
//   with it.
// - Styles and numbering are written from their fields; picture bullets and theme pictures are image
//   parts with internal relationships.
// - Field instructions, `fieldCode`, are text that anybody who may edit can write: not checked.
import { onlyFormula } from '../equation-content';
import type { MailMergeSettings } from '../mail-merge/settings';
import type { Comment, DocumentModel, TextRun } from '../model';
import type { PackageInformation } from '../package-information';
import { bibliographySourcesRoot } from '../bibliography-part';
import { themeSchemeMedia } from '../../drawingml/theme-fill-media';
import { NS } from '../../xml/index';
import { decodeXmlEntities } from '../../xml/lite-doc';
import { parseXml, WORD_NS } from '../xml';
import { onlyFormatting, onlyPhoneticGuide } from './raw-formatting';
import {
	bringsPicture,
	hasPictures,
	isDiagramPart,
	omit,
	referencesOf,
	runWithDrawingText,
	runWithoutDrawingMarkup,
	savablePart,
	type Fields,
	type Reference,
} from './shared-drawing-markup';

/** The markup of a document from before it was shared (`ownMarkup`). */
export type OwnMarkup = ReadonlySet<string>;

/** Something of an object that is copied to the file. */
interface Copied {
	/** The name of the field that holds the object, or the list of them. */
	holder: string;
	/** What `value` copies; undefined for nothing. */
	markup(value: Fields): unknown;
	/** Whether it can be copied although it is not in `own`. */
	harmless?(value: Fields, own: OwnMarkup): boolean;
	/** `value` with what is written instead. */
	without(value: Fields): Fields;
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
		holder: 'comments',
		markup({ contentXml, contentRelationships }: Partial<Comment>) {
			return contentXml || contentRelationships ? [contentXml, contentRelationships] : undefined;
		},
		without: (value) => omit(value, 'contentXml', 'contentRelationships'),
	},
	{
		holder: 'runs',
		markup({ image }: Partial<TextRun>) {
			const { sourceXml, sourceRelationships } = image ?? {};
			return sourceXml || sourceRelationships ? [sourceXml, sourceRelationships] : undefined;
		},
		without: (value) => ({ ...runWithoutDrawingMarkup(value as unknown as TextRun) }),
	},
	{
		holder: 'runs',
		markup: (value) => (value.equation ? (formulaOf(value) ?? null) : undefined),
		harmless(value, own) {
			const omml = formulaOf(value);
			return typeof omml === 'string' && (isFormula(omml) || editedFromOwn(omml, own));
		},
		without: (value) => ({ ...omit(value, 'equation'), text: formulaText(formulaOf(value)) }),
	},
	{
		holder: 'runs',
		markup: ({ ruby }: Partial<TextRun>) => (ruby ? (ruby.sourceXml ?? null) : undefined),
		harmless({ ruby }: Partial<TextRun>) {
			const xml: unknown = ruby?.sourceXml;
			return typeof xml === 'string' && onlyPhoneticGuide(xml);
		},
		without(value) {
			const base: unknown = (value as Partial<TextRun>).ruby?.base;
			return { ...omit(value, 'ruby'), text: typeof base === 'string' ? base : '' };
		},
	},
	{
		holder: 'mailMerge',
		markup({ dataSource, odsoSource, query }: MailMergeSettings) {
			return dataSource || odsoSource || query ? [dataSource, odsoSource, query] : undefined;
		},
		without: (value) => omit(value, 'dataSource', 'odsoSource', 'query'),
	},
	{
		holder: 'packageInformation',
		markup: ({ bibliography }: PackageInformation) => bibliography?.xml,
		harmless: ({ bibliography }: PackageInformation) =>
			typeof bibliography?.xml === 'string' && !!bibliographySourcesRoot(bibliography.xml),
		without: (value) => omit(value, 'bibliography'),
	},
];
/** The objects whose own markup is checked as a whole: the list above, or their writer. */
const CHECKED_AS_ONE: ReadonlySet<string> = new Set([
	'ruby',
	'contentControl',
	'outerContentControls',
	'bibliography',
]);

/** Lists in one another: more than Word nests tables and groups. What is deeper is left out. */
const MAX_DEPTH = 500;

/** What stands for markup that is left out where the writer needs some. */
const INSTEAD: ReadonlyMap<string, string> = new Map([
	['previousRunPropertiesXml', `<w:rPr xmlns:w="${WORD_NS}"/>`],
	['previousParagraphPropertiesXml', `<w:pPr xmlns:w="${WORD_NS}"/>`],
	['customGeometryXml', `<a:custGeom xmlns:a="${NS.a}"><a:pathLst/></a:custGeom>`],
]);

/** What `mapMarkup` does with the markup it finds. */
interface Reader {
	/** An object that copies `markup`. */
	object(markup: string, value: Fields, copied: Copied): Fields;
	/** Whether a field that is markup itself stays. */
	field(xml: string): boolean;
	/** The object `value` with its own fields read; undefined when it goes. */
	part(name: string, value: Fields, changed: boolean): Fields | undefined;
	seen?: WeakMap<object, unknown>;
	/** The objects around the one being read that bring pictures of their own. */
	around: Fields[];
	/** How many objects and lists are around it. */
	depth: number;
	/** Whether the drawing being read lost what it cannot be written without. */
	broken?: boolean;
}

/** Whether the string or list of strings `value`, found under `name`, is markup to be copied. */
const isMarkup = (name: string, value: unknown): value is string | readonly string[] =>
	/(?:Xml|[eE]xtLst|^printSettings|^xml)$/.test(name) &&
	(typeof value === 'string' ||
		(Array.isArray(value) && value.every((item) => typeof item === 'string')));

/** What `own` knows `markup` of `name` by: empty for a value that is no markup at all. */
function keyOf(name: string, markup: unknown): string {
	try {
		return JSON.stringify([name, markup]);
	} catch {
		return '';
	}
}

/** The markup `value` of the field `name`, or what stands for it. */
function mapField(name: string, value: string | readonly string[], reader: Reader): unknown {
	if (typeof value !== 'string') {
		const kept = value.filter((xml) => reader.field(xml));
		return kept.length === value.length ? value : kept;
	}
	if (reader.field(value)) return value;
	reader.broken ||= isDiagramPart(name);
	return INSTEAD.get(name);
}

/** The field `value` named `key` of an object found under `name`. */
function mapEntry(name: string, key: string, value: unknown, reader: Reader): unknown {
	if (!isMarkup(key, value)) return mapMarkup(key, value, reader);
	return CHECKED_AS_ONE.has(name) ? value : mapField(key, value, reader);
}

/**
 * `value`, found under `name`, with the markup in it as `reader` leaves it. A part in which nothing
 * is replaced stays the same object.
 */
function mapMarkup(name: string, value: unknown, reader: Reader): unknown {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return value;
	if (reader.depth > (Array.isArray(value) ? MAX_DEPTH : 2 * MAX_DEPTH))
		return Array.isArray(value) ? [] : undefined;
	const brings = hasPictures(name, value);
	reader.depth++;
	if (brings) reader.around.push(value as Fields);
	const mapped = Array.isArray(value)
		? mapList(name, value, reader)
		: mapObject(name, value, reader);
	if (brings) reader.around.pop();
	reader.depth--;
	return mapped;
}

function mapList(name: string, value: readonly unknown[], reader: Reader): readonly unknown[] {
	const items = value.map((item) => mapMarkup(name, item, reader));
	return items.some((item, index) => item !== value[index])
		? items.filter((item, index) => item !== undefined || value[index] === undefined)
		: value;
}

function mapObject(name: string, value: object, reader: Reader): unknown {
	const known = reader.seen?.get(value);
	if (known) return known;
	let result = value as Fields;
	for (const copied of COPIED) {
		const markup = copied.holder === name ? copied.markup(result) : undefined;
		if (markup !== undefined) result = reader.object(keyOf(name, markup), result, copied);
	}
	for (const key of Object.keys(result)) {
		const around = reader.broken;
		if (key === 'image') reader.broken = false;
		const mapped = mapEntry(name, key, result[key], reader);
		const broken = key === 'image' && reader.broken;
		if (key === 'image') reader.broken = !!around;
		if (broken) {
			result = { ...runWithDrawingText(result as unknown as TextRun) };
			continue;
		}
		if (mapped === result[key]) continue;
		if (result === value) result = { ...result };
		if (mapped === undefined) delete result[key];
		else result[key] = mapped;
	}
	const part = reader.part(name, result, result !== value);
	if (name === 'blocks' && part) reader.seen?.set(value, part);
	return part;
}

/** The checked parts and blocks of a document: one edit changes few of them, and each is told. */
const checkedParts = new WeakMap<OwnMarkup, WeakMap<object, unknown>>();

/** The markup in `models`, the user's own document: as it was read, and as it is now. */
export function ownMarkup(...models: readonly (Partial<DocumentModel> | undefined)[]): OwnMarkup {
	const own = new Set<string>();
	const reader: Reader = {
		object(markup, value) {
			if (markup) own.add(markup);
			return value;
		},
		field(xml) {
			own.add(xml);
			for (const [, reference, id] of xml.matchAll(/:(embed|link)="([^"<]*)"/g))
				own.add(`${reference} ${id}`);
			return true;
		},
		part(name, value) {
			for (const [reference, id] of referencesOf(name, value))
				if (typeof id === 'string') own.add(`${reference} ${id}`);
			return value;
		},
		around: [],
		depth: 0,
	};
	for (const model of models)
		for (const [name, value] of Object.entries(model ?? {})) mapMarkup(name, value, reader);
	return own;
}

/** The pictures a theme brings with it, by the ids that saving replaces with new relationships. */
function themeMedia(theme: DocumentModel['theme']): ReadonlyMap<string, unknown> | undefined {
	try {
		return themeSchemeMedia(theme?.formatScheme);
	} catch {
		return undefined;
	}
}

/**
 * `model` with no markup to be copied that is neither from `own` nor harmless: the text, the
 * picture or the fields are written instead. The same model when it has none.
 */
export function withOwnMarkup(model: DocumentModel, own: OwnMarkup): DocumentModel {
	let seen = checkedParts.get(own);
	if (!seen) checkedParts.set(own, (seen = new WeakMap()));
	let media: ReadonlyMap<string, unknown> | undefined;
	const around: Fields[] = [];
	const known = (reference: Reference, id: unknown) => {
		if (typeof id !== 'string' || !id) return false;
		if (reference === 'embed' && (media?.has(id) || bringsPicture(around, id))) return true;
		// A picture that is not stored yet is only where the chart brings it.
		return !id.startsWith('chartPicturePending') && own.has(`${reference} ${id}`);
	};
	const stored = (xml: string) =>
		[...xml.matchAll(/"(chartPicturePending[^"<]*)"/g)].every(([, id]) => known('embed', id));
	const reader: Reader = {
		object: (markup, value, copied) =>
			own.has(markup) || copied.harmless?.(value, own) ? value : copied.without(value),
		field: (xml) =>
			(own.has(xml) && stored(xml)) || onlyFormatting(xml, (id) => known('embed', id)),
		part: (name, value, changed) => savablePart(name, value, changed, known),
		seen,
		around,
		depth: 0,
	};
	const changes: Fields = {};
	for (const [name, value] of Object.entries(model)) {
		if (typeof value !== 'object' || value === null) continue;
		media = name === 'theme' ? themeMedia(model.theme) : undefined;
		const checked = seen.get(value) ?? mapMarkup(name, value, reader);
		seen.set(value, checked);
		if (checked !== value) changes[name] = checked;
	}
	return Object.keys(changes).length ? { ...model, ...changes } : model;
}

// A copy for another window: what the copied text names (notes, comments, bookmarks, styles, lists)
// and the shapes, charts and pictures in it, as text that goes on the clipboard beside the HTML.
// Other programs can read it there, so it has what was selected and nothing else of the document.
import {
	styleCatalogsOf,
	withoutPictureImageLayer,
	type InlineImage,
	type NumberingCatalog,
	type StyleCatalogs,
} from 'ooxml-core/docx';
import {
	collectAnchors,
	copiedRanges,
	drawingCopy,
	levelsForCopy,
	storyCopy,
	wholeComments,
	withReferences,
} from 'ooxml-core/docx/ui';
import { encodeBase64 } from 'ooxml-core/digest';
import { namesPath } from 'ooxml-core/drawingml/plain-picture';
import type { Slice } from 'prosemirror-model';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { copiedNotes, type CopiedParts } from './copied-parts';
import { boxTexts, carriedNow, MAX_CARRIED } from './drawing-carry';
import { isText, MAX_LENGTH, plain, selfContained, VERSION, type Fields } from './transfer-data';

/** Whether a drawing says where a file is on this device, as a chart does of its workbook. */
function namesPlace(drawing: InlineImage): boolean {
	let found = false;
	JSON.stringify(drawing, (key, value: unknown) => {
		// What is written in it was selected with it.
		found ||= isText(value) && key !== 'text' && namesPath(value);
		return value;
	});
	return found;
}

/** What the copied `slice` of `parts` needs in another window, or undefined when that is nothing. */
export function packCopy(parts: CopiedParts, slice: Slice): string | undefined {
	const { model, doc, from, to } = parts;
	if (!model) return undefined;
	const used = { paragraph: new Set<string>(), character: new Set<string>() };
	const lists = new Set<number>();
	const named = new Set<string>();
	const images = new Map<string, string>();
	const pictured = (pictures: ReadonlyMap<string, string>) => (image: InlineImage) => {
		const mark = pictures.get(image.partName);
		if (!mark || image.linkedPicture || !pack(mark)) return undefined;
		const { pictureFill, ...picture } = image;
		return {
			...picture,
			relId: '',
			partName: mark,
			...(pictureFill && { pictureFill: withoutPictureImageLayer(pictureFill) }),
		};
	};
	const pack = (mark: string): boolean => {
		if (images.has(mark)) return true;
		const bytes = parts.images.get(mark);
		const picture = bytes && plain(bytes);
		if (picture) images.set(mark, encodeBase64(picture));
		return Boolean(picture);
	};
	const references = {
		comment: (id: string) => (named.add(id), id),
		style: (kind: 'paragraph' | 'character', id: string) => (used[kind].add(id), id),
		list: (numId: number) => (lists.add(numId), numId),
	};
	const notes = new Set<string>();
	withReferences(slice, {
		...references,
		note: (node) => (notes.add(`${node.attrs.kind}s ${node.attrs.id}`), node),
	});
	let serial = 0;
	const stories: Fields = {};
	for (const [kind, all] of Object.entries(copiedNotes(parts)))
		stories[kind] = (all ?? [])
			.filter(({ id }) => notes.has(`${kind} ${id}`))
			.map(({ id, blocks }) => ({
				id,
				blocks: storyCopy(blocks, `n${serial++}-`, {
					...references,
					picture: pictured(parts.pictures),
				}),
			}));
	/** Those that come as a small document with their parts, and the text of their boxes. */
	const carried: [token: string, file: string, texts: unknown][] = [];
	const drawings = [...parts.drawings].flatMap(([token, drawing]) => {
		const { image, pictures } = drawing;
		if (image.linkedPicture) return [];
		const options = { ...references, picture: pictured(pictures) };
		const made = drawingCopy(image, `d${serial++}-`, options);
		if (made) return namesPlace(made) ? [] : [[token, made]];
		const file = carriedNow(drawing)?.file;
		const texts = file && boxTexts(image, `d${serial++}-`, options);
		if (texts && carried.length < MAX_CARRIED) carried.push([token, encodeBase64(file), texts]);
		return [];
	});
	for (const mark of parts.images.keys()) pack(mark);

	const whole = wholeComments(doc, from, to);
	const threads = parts.comments ?? [];
	const roots = new Set(
		threads
			.filter(({ id }) => named.has(id) && whole.has(id))
			.map((each) => each.parentId ?? each.id),
	);
	const comments = threads
		.filter(({ id, parentId }) => roots.has(parentId ?? id))
		.map(({ id, author, initials, date, text, resolved, parentId }) => ({
			...{ id, author, initials, date, text, resolved, parentId },
		}));

	const source = styleCatalogsOf(model);
	const styles = stylesUsed(source, used, lists);
	const numbering = listsUsed(model.numberingCatalog, lists);
	const ranges = copiedRanges(doc, from, to, collectAnchors(doc, BOOKMARK_ANCHORS));
	if (
		!notes.size &&
		!drawings.length &&
		!carried.length &&
		!images.size &&
		!comments.length &&
		!ranges &&
		!numbering &&
		!used.paragraph.size &&
		!used.character.size
	)
		return undefined;
	const write = (files: typeof carried) =>
		JSON.stringify({
			version: VERSION,
			...(selfContained({ stories, drawings, comments, styles, numbering, ranges }) as Fields),
			carried: files.map(([token, file, texts]) => [token, file, selfContained(texts)]),
			images: [...images],
		});
	const text = write(carried);
	if (text.length <= MAX_LENGTH) return text;
	// Without those drawings rather than not at all.
	const less = carried.length ? write([]) : text;
	return less.length > MAX_LENGTH ? undefined : less;
}

/** The styles that are used with those they are based on, and the lists of those. */
function stylesUsed(
	{ paragraphStyles, characterStyles }: StyleCatalogs,
	used: { paragraph: Set<string>; character: Set<string> },
	lists: Set<number>,
): StyleCatalogs {
	const own = <T>(styles: Readonly<Record<string, T>> | undefined, id: string): T | undefined =>
		styles && Object.hasOwn(styles, id) ? styles[id] : undefined;
	const paragraphs = { docDefaults: {}, warnings: [], styles: {} as Fields };
	const characters = { docDefaults: {}, warnings: [], styles: {} as Fields };
	// A set goes on with what is added to it meanwhile.
	for (const id of used.paragraph) {
		const style = own(paragraphStyles?.styles, id);
		const run = own(characterStyles?.styles, id);
		if (style?.isDefault) {
			// Every document has one: only its place under the others counts.
			paragraphs.styles[id] = { id, name: style.name, isDefault: true, formatting: {} };
			continue;
		}
		if (run) characters.styles[id] = run;
		if (!style) continue;
		paragraphs.styles[id] = style;
		if (style.basedOn) used.paragraph.add(style.basedOn);
		if (style.numbering) lists.add(style.numbering.numId);
	}
	for (const id of used.character) {
		const run = own(characterStyles?.styles, id);
		if (!run) continue;
		characters.styles[id] = run.isDefault
			? { id, name: run.name, type: 'character', isDefault: true, formatting: {} }
			: run;
		if (run.basedOn && !run.isDefault) used.character.add(run.basedOn);
	}
	return { paragraphStyles: paragraphs, characterStyles: characters } as unknown as StyleCatalogs;
}

/** The definitions of `lists`, each a list of its own. */
function listsUsed(
	catalog: NumberingCatalog | undefined,
	lists: ReadonlySet<number>,
): NumberingCatalog | undefined {
	const [nums, abstractNums]: [Fields, Fields] = [{}, {}];
	for (const numId of lists) {
		const levels = catalog && levelsForCopy(catalog, numId)?.levels;
		if (!levels) continue;
		const id = String(numId);
		nums[id] = { id, abstractNumId: id };
		abstractNums[id] = { id, levels: Object.fromEntries(levels.map((each) => [each.level, each])) };
	}
	return Object.keys(nums).length
		? ({ nums, abstractNums, warnings: [] } as unknown as NumberingCatalog)
		: undefined;
}

// A building block of the document with what its part keeps beside it: the pictures and link targets
// of the glossary document's own relationships, and the notes and comments of its own parts. It is
// read from the package when one is inserted, so loading a document does not pay for it. Only
// embedded pictures and links the editor may follow are taken over; every other relationship (linked
// pictures, objects, charts, other documents) is left behind, and `partial` says so.
import { relationshipsPartFor } from '../opc/relationships';
import { declaredEntrySize, openZip } from '../opc/zip-limits';
import { parseBlocksFromContainer } from './block-parser';
import { mapStoryBlocks } from './cell-blocks';
import { parseComments } from './comments';
import { writable } from './content-controls/clean-copy';
import type { DrawingContext } from './drawing';
import {
	GLOSSARY_XML_LIMIT,
	glossaryEntryKey,
	partKey,
	type GlossaryEntry,
} from './glossary-document';
import { isWordNavigableHref } from './hyperlink';
import type { InlineImage } from './inline-model';
import { mapMergeTextBoxes } from './mail-merge/text-boxes';
import type { Block, Comment, DocumentModel, Note, Paragraph, TextRun } from './model';
import { parseNotesPart } from './notes';
import {
	contentTypeForPart,
	parseContentTypes,
	resolveInternalTarget,
	storyRelationships,
	type Relationship,
} from './package-parts';
import { packageContextOf } from './save-context';
import type { GroupShapeChild, ShapeSpec } from './shape-model';
import { children, first, getR, named, parseXml, REL_NS, type XmlElement } from './xml';

type NoteKind = 'footnote' | 'endnote';
const PICTURE_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
/** Pictures the document takes as they are; an SVG comes with one of these as its fallback. */
const PICTURE_TYPES = /^image\/(?:png|jpe?g|gif|bmp|tiff|x-emf|x-wmf)$/i;

/** What the document gives a copy of an entry. */
export interface GlossaryPlacement {
	/** Begins the id of every block of the copy. */
	prefix: string;
	/** The part a picture of this type is kept in. */
	newPartName(contentType: string): string;
	/** A note id in no use yet; undefined where the copy cannot have notes (a header). */
	newNoteId?: ((kind: NoteKind) => string) | undefined;
	/** A comment id in no use yet; undefined where the copy cannot have comments. */
	newCommentId?: (() => string) | undefined;
}

/** A copy of an entry, ready for the document, with what goes beside its blocks. */
export interface PlacedGlossaryEntry {
	blocks: Block[];
	footnotes: Note[];
	endnotes: Note[];
	comments: Comment[];
	media: { partName: string; bytes: Uint8Array; contentType: string }[];
	/** Something of the entry was left out. */
	partial: boolean;
}

export interface GlossaryEntryContent {
	place(placement: GlossaryPlacement): PlacedGlossaryEntry;
}

interface Story {
	container: XmlElement;
	rels: ReadonlyMap<string, Relationship>;
}

const elementsIn = (container: XmlElement): XmlElement[] =>
	Array.from(container.getElementsByTagNameNS('*', '*'));

/** The id of the embedded picture an `a:blip` of a `pic:pic` shows. */
const pictureId = (element: XmlElement): string | undefined => {
	const fill = element.parentNode as XmlElement | null;
	return element.localName === 'blip' &&
		fill?.localName === 'blipFill' &&
		fill.namespaceURI === PICTURE_NS
		? getR(element, 'embed')
		: undefined;
};

/** Whether `story` names a relationship that is not one of its `rels`, or not where one is read. */
const namesMore = ({ container, rels }: Story): boolean =>
	elementsIn(container).some((element) =>
		Array.from(element.attributes).some(
			({ namespaceURI, value, localName }) =>
				namespaceURI === REL_NS &&
				// The picture stands in for the SVG drawing beside it.
				element.localName !== 'svgBlip' &&
				!(
					rels.has(value) &&
					(pictureId(element) === value
						? localName === 'embed'
						: named(element, 'hyperlink') && localName === 'id')
				),
		),
	);

/** A group without its pictures, whose parts only a saved group's own XML can name. */
function withoutPictures(shape: ShapeSpec): ShapeSpec {
	if (!shape.groupChildren) return shape;
	const kept = (child: GroupShapeChild): GroupShapeChild[] => {
		if (child.picture) return [];
		return child.shape ? [{ ...child, shape: withoutPictures(child.shape) }] : [child];
	};
	return { ...shape, groupChildren: shape.groupChildren.flatMap(kept) };
}
const holdsPictures = (shape: ShapeSpec): boolean =>
	shape.groupChildren?.some(
		(child) => child.picture || (child.shape && holdsPictures(child.shape)),
	) === true;

/** Reads `entry` of the document `loaded` was read from; undefined when its part has none of it. */
export async function readGlossaryEntry(
	loaded: DocumentModel,
	entry: GlossaryEntry,
): Promise<GlossaryEntryContent | undefined> {
	const context = packageContextOf(loaded);
	const partName = context?.base.glossaryPart;
	// A Strict package names its parts and namespaces in another way than the readers here.
	if (!context || !partName || context.strict) return undefined;
	const zip = await openZip(context.original, context.zipLimits);
	const text = async (path: string | undefined) => {
		const file = path === undefined ? undefined : zip.file(path);
		return file && declaredEntrySize(file) <= GLOSSARY_XML_LIMIT ? file.async('string') : undefined;
	};
	const relationshipsOf = async (path: string) =>
		storyRelationships(await text(relationshipsPartFor(path)), path);

	const xml = await text(partName);
	const parts = xml && first(parseXml(xml).documentElement, 'docParts');
	const key = glossaryEntryKey(entry);
	const part = parts && children(parts, 'docPart').find((each) => partKey(each) === key);
	const body = part && first(part, 'docPartBody');
	if (!body) return undefined;

	const contentTypes = parseContentTypes(await text('[Content_Types].xml'));
	const mediaParts = new Set(Object.keys(zip.files));
	const typeOf = (path: string) => contentTypeForPart(contentTypes, path) ?? '';
	/** The relationships a copy may take over. */
	const taken = (rels: ReadonlyMap<string, Relationship>) =>
		new Map(
			[...rels].filter(([, { type, mode, target }]) => {
				if (type.endsWith('/hyperlink')) return mode === 'External' && isWordNavigableHref(target);
				if (!type.endsWith('/image') || mode === 'External') return false;
				const path = resolveInternalTarget(target);
				return mediaParts.has(path) && PICTURE_TYPES.test(typeOf(path));
			}),
		);
	const bytes = new Map<string, Uint8Array>();
	const readPictures = async ({ container, rels }: Story) => {
		for (const element of elementsIn(container)) {
			const rel = rels.get(pictureId(element) ?? '');
			const path = rel?.type.endsWith('/image') && resolveInternalTarget(rel.target);
			if (path && !bytes.has(path)) bytes.set(path, await zip.file(path)!.async('uint8array'));
		}
	};
	const parse = ({ container, rels }: Story, prefix: string): Block[] => {
		const drawing: DrawingContext = {
			rels,
			contentTypes,
			mediaParts,
			parseBlocks: (inner, idPrefix) => parseBlocksFromContainer(inner, idPrefix, drawing),
		};
		return parseBlocksFromContainer(container, prefix, drawing);
	};

	const all = await relationshipsOf(partName);
	const related = (kind: string) => {
		const rel = [...all.values()].find(
			({ type, mode }) => mode !== 'External' && type.endsWith(`/${kind}`),
		);
		return rel && resolveInternalTarget(rel.target);
	};
	const story: Story = { container: body, rels: taken(all) };
	await readPictures(story);
	const names = elementsIn(body);
	const notes: Record<NoteKind, Map<string, Note>> = { footnote: new Map(), endnote: new Map() };
	let left = namesMore(story);
	for (const kind of ['footnote', 'endnote'] as const) {
		const path = related(`${kind}s`);
		if (!path || !names.some((element) => named(element, `${kind}Reference`))) continue;
		const notesXml = await text(path);
		if (!notesXml) continue;
		const rels = taken(await relationshipsOf(path));
		const stories: Story[] = [];
		for (const note of parseNotesPart(notesXml, kind, (container, prefix) => {
			stories.push({ container, rels });
			return parse({ container, rels }, prefix);
		}))
			notes[kind].set(note.id, note);
		const used = new Set(
			names
				.filter((element) => named(element, `${kind}Reference`))
				.map((element) => element.getAttributeNS(element.namespaceURI, 'id')),
		);
		for (const each of stories) {
			if (!used.has(each.container.getAttributeNS(each.container.namespaceURI, 'id'))) continue;
			await readPictures(each);
			left ||= namesMore(each);
		}
	}
	const commentsXml = names.some((element) => named(element, 'commentReference'))
		? await text(related('comments'))
		: undefined;
	const threads = commentsXml
		? parseComments(commentsXml, await text(related('commentsExtended')))
		: [];
	const blocks = parse(story, '');
	return { place: (placement) => place(blocks, notes, threads, bytes, left, placement) };
}

function place(
	source: Block[],
	notes: Readonly<Record<NoteKind, ReadonlyMap<string, Note>>>,
	threads: readonly Comment[],
	bytes: ReadonlyMap<string, Uint8Array>,
	left: boolean,
	{ prefix, newPartName, newNoteId, newCommentId }: GlossaryPlacement,
): PlacedGlossaryEntry {
	const placed: PlacedGlossaryEntry = {
		blocks: [],
		footnotes: [],
		endnotes: [],
		comments: [],
		media: [],
		partial: left,
	};
	const partNames = new Map<string, string>();
	const commentIds = new Map<string, string>();
	const noted = new Set<string>();
	let next = 0;
	const id = () => `${prefix}${next++}`;

	const commentId = (old: string): string | undefined => {
		const thread = threads.find((comment) => comment.id === old);
		if (!thread || !newCommentId) return undefined;
		if (!commentIds.has(old)) {
			// The whole thread at once, the comment before its replies.
			const root = thread.parentId ?? thread.id;
			const members = [
				...threads.filter((comment) => comment.id === root),
				...threads.filter((comment) => comment.parentId === root),
			];
			for (const comment of members)
				if (!commentIds.has(comment.id)) commentIds.set(comment.id, newCommentId());
			for (const {
				id: own,
				parentId,
				author,
				initials,
				date,
				text,
				resolved,
				textReadOnly,
			} of members) {
				// The copy is written from its text.
				if (textReadOnly) placed.partial = true;
				placed.comments.push({
					id: commentIds.get(own)!,
					author,
					text,
					...(initials !== undefined && { initials }),
					...(date !== undefined && { date }),
					...(resolved !== undefined && { resolved }),
					...(parentId !== undefined &&
						commentIds.has(parentId) && { parentId: commentIds.get(parentId)! }),
				});
			}
		}
		return commentIds.get(old);
	};

	const placeImage = (image: InlineImage): InlineImage | undefined => {
		const {
			relId: _rel,
			partName,
			svgPartName: _svg,
			drawingId: _id,
			drawingName: _name,
			...rest
		} = image;
		if (!writable(image)) return undefined;
		let { shape } = rest;
		if (shape && holdsPictures(shape)) {
			shape = withoutPictures(shape);
			placed.partial = true;
		}
		const copy = { ...rest, ...(shape && { shape }), relId: '' };
		if (!partName) return { ...copy, partName: '' };
		const data = bytes.get(partName);
		if (!data) return undefined;
		let name = partNames.get(partName);
		if (name === undefined) {
			name = newPartName(image.contentType);
			partNames.set(partName, name);
			placed.media.push({ partName: name, bytes: data, contentType: image.contentType });
		}
		return { ...copy, partName: name };
	};

	const placeRun = (run: TextRun, inBody: boolean): TextRun[] => {
		const { commentIds: held, image, link, noteReference, ...rest } = run;
		const comments = inBody ? held?.flatMap((old) => commentId(old) ?? []) : undefined;
		if (held && !comments?.length) {
			placed.partial = true;
			// The edge of a comment is nothing without it.
			if (Object.keys(run).length === 2 && !run.text) return [];
		}
		const copy: TextRun = { ...rest, ...(comments?.length && { commentIds: comments }) };
		if (link) {
			const { relationshipId: _unread, ...target } = link;
			if (Object.keys(target).length) copy.link = target;
		}
		if (image) {
			const own = placeImage(image);
			if (!own) {
				placed.partial = true;
				return [];
			}
			copy.image = own;
		}
		if (noteReference) {
			const { kind, id: old } = noteReference;
			const note = notes[kind].get(old);
			// A note has one reference, and none in another note.
			if (!inBody || !note || !newNoteId || noted.has(`${kind} ${old}`)) {
				placed.partial = true;
				return [];
			}
			noted.add(`${kind} ${old}`);
			const own = newNoteId(kind);
			placed[`${kind}s`].push({ id: own, blocks: placeBlocks(note.blocks, false) });
			copy.noteReference = { ...noteReference, id: own };
		}
		return [copy];
	};
	const placeParagraph = (paragraph: Paragraph, inBody: boolean): Paragraph => {
		const runs = paragraph.runs.flatMap((run) => placeRun(run, inBody));
		return mapMergeTextBoxes(
			{ ...paragraph, id: id(), runs: runs.length ? runs : [{ text: '' }] },
			(inner) => placeBlocks(inner, false),
		);
	};
	const placeBlocks = (list: Block[], inBody: boolean): Block[] =>
		mapStoryBlocks(list, (paragraph) => placeParagraph(paragraph, inBody), id);

	placed.blocks = placeBlocks(structuredClone(source), true);
	return placed;
}

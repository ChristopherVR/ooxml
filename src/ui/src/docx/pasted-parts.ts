// What text that was copied on this page names, brought into the document it is pasted in: each note
// reference gets a note of its own, a comment its thread, a list or a style that is not here its
// definition. Loaded with the first copy (`copied-parts.ts`), so that a paste has it at once.
import {
	createListDefinition,
	styleCatalogsOf,
	styleIdForName,
	type Comment,
	type DocumentModel,
	type StyleCatalogs,
	type WordPasteStyles,
} from 'ooxml-core/docx';
import {
	copiedRanges,
	collectAnchors,
	levelsForCopy,
	noteReferenceText,
	pastedCommentsOf,
	storyCopy,
	wholeComments,
	type PastedReferences,
} from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';
import { copiedNotes, newRevisionIds, type CopiedParts } from './copied-parts';
import { adoptPicture, type PasteMedia } from './drawing-paste';
import { entryCopyOptions } from './glossary-copy';
import { knownLists } from './known-lists';
import type { NoteKind } from './note-commands';
import type { StagedParts } from './word-paste';

export { packCopy } from './copied-transfer';
export { readCopy } from './received-copy';
export { pastedDrawing } from './drawing-paste';
export { carryNodes, carryParts, needsCarry } from './drawing-carry';

/** The spec field `field` of the plugin that has one. */
const specOf = (view: EditorView, field: string) =>
	view.state.plugins.find((plugin) => plugin.spec[field])?.spec[field];

type ParagraphStyle = NonNullable<StyleCatalogs['paragraphStyles']>['styles'][string];
type CharacterStyle = NonNullable<StyleCatalogs['characterStyles']>['styles'][string];

/** Brings the lists of `from`, each once: pasted again, it goes on in the same list. */
const broughtLists = new WeakMap<object, WeakMap<object, Map<number, number>>>();

function listsInto(
	from: CopiedParts,
	model: DocumentModel,
	source: object,
	doc: Node,
): NonNullable<PastedReferences['list']> {
	const isKnown = knownLists(model, doc);
	const lists = from.model?.numberingCatalog;
	const own = from.source === source;
	const targets = broughtLists.get(source) ?? new WeakMap<object, Map<number, number>>();
	broughtLists.set(source, targets);
	const brought = targets.get(from.source) ?? new Map<number, number>();
	targets.set(from.source, brought);
	return (numId) => {
		if (own && isKnown(numId)) return numId;
		const before = brought.get(numId);
		if (before !== undefined && model.numberingCatalog?.nums[before]) return before;
		const list = lists && levelsForCopy(lists, numId);
		if (!list) return undefined;
		try {
			const created = createListDefinition(model.numberingCatalog, list.levels);
			model.numberingCatalog = created.catalog;
			brought.set(numId, created.numId);
			return created.numId;
		} catch {
			// A definition the model would reject leaves plain paragraphs, never a broken list.
			return undefined;
		}
	};
}

/**
 * Word finds a style by its name: the one of the document is used as it is there, and one that the
 * document lacks comes along with those it is based on.
 */
function stylesInto(
	from: CopiedParts,
	staged: WordPasteStyles,
	own: boolean,
	list: NonNullable<PastedReferences['list']>,
	canAdd: boolean,
): NonNullable<PastedReferences['style']> {
	const source: StyleCatalogs = from.model ? styleCatalogsOf(from.model) : {};
	const known = new Map<string, string | undefined>();
	const stylesOf = (
		kind: 'paragraph' | 'character',
		{ paragraphStyles, characterStyles }: StyleCatalogs = source,
	): Readonly<Record<string, ParagraphStyle | CharacterStyle>> =>
		kind === 'paragraph'
			? (paragraphStyles?.styles ?? {})
			: Object.fromEntries(
					Object.entries(characterStyles?.styles ?? {}).filter(
						([, { type }]) => type === 'character',
					),
				);
	const bring = (kind: 'paragraph' | 'character', id: string): string | undefined => {
		if (own && Object.hasOwn(stylesOf(kind, staged.catalogs), id)) return id;
		const style = Object.hasOwn(stylesOf(kind), id) ? stylesOf(kind)[id] : undefined;
		if (!style) return undefined;
		const here = styleIdForName(stylesOf(kind, staged.catalogs), style.name ?? id);
		if (here) return stylesOf(kind, staged.catalogs)[here]?.isDefault ? undefined : here;
		if (!canAdd || style.isDefault) return undefined;
		const { paragraphStyles, characterStyles } = staged.catalogs;
		const taken = new Set([
			...Object.keys(paragraphStyles?.styles ?? {}),
			...Object.keys(characterStyles?.styles ?? {}),
			...Object.keys(staged.catalogs.tableStyles?.styles ?? {}),
			...(characterStyles?.reservedStyleIds ?? []),
		]);
		let next = id;
		for (let at = 1; taken.has(next); at++) next = `${id}${at}`;
		known.set(`${kind} ${id}`, next);
		// Set before those it is based on are, which can come back to it in a broken file.
		staged.created.add(next);
		// The style that all are based on has no name in a paragraph, but it has in another style.
		const basedOn =
			style.basedOn &&
			(stylesOf(kind)[style.basedOn]?.isDefault
				? Object.values(stylesOf(kind, staged.catalogs)).find(({ isDefault }) => isDefault)?.id
				: resolve(kind, style.basedOn));
		if (basedOn && staged.created.has(basedOn)) staged.needed.set(next, basedOn);
		const define = <T extends object>(definition: T): T => {
			const {
				basedOn: _base,
				linkedStyle: _pair,
				next: _next,
				...rest
			} = definition as T & {
				basedOn?: string;
				linkedStyle?: string;
				next?: string;
			};
			return structuredClone({ ...rest, id: next, ...(basedOn && { basedOn }) }) as unknown as T;
		};
		const catalogs = { ...staged.catalogs };
		if (kind === 'paragraph') {
			const { numbering, ...paragraph } = define(from.model!.paragraphStyles!.styles[id]!);
			const numId = numbering && (numbering.numId === 0 ? 0 : list(numbering.numId));
			catalogs.paragraphStyles = {
				...(catalogs.paragraphStyles ?? { docDefaults: {}, warnings: [] }),
				styles: {
					...catalogs.paragraphStyles?.styles,
					[next]: {
						...paragraph,
						...(numId !== undefined && { numbering: { ...numbering!, numId } }),
					},
				},
			};
		}
		const run = from.model?.characterStyles?.styles[id];
		if (run)
			catalogs.characterStyles = {
				...(catalogs.characterStyles ?? { docDefaults: {}, warnings: [] }),
				styles: { ...catalogs.characterStyles?.styles, [next]: define(run) },
			};
		staged.catalogs = catalogs;
		return next;
	};
	const resolve: NonNullable<PastedReferences['style']> = (kind, id) => {
		const key = `${kind} ${id}`;
		if (!known.has(key)) known.set(key, bring(kind, id));
		return known.get(key);
	};
	return resolve;
}

/** The comments of the copied text; those of a whole range get a thread of their own, as in Word. */
function commentsInto(
	view: EditorView,
	from: CopiedParts,
	own: boolean,
): PastedReferences['comment'] {
	const here = pastedCommentsOf(view.state);
	const there = new Set(here?.threads(view.state)?.map(({ id }) => id));
	const ids = new Map<string, string>();
	const brought: Comment[] = [];
	let whole: ReadonlySet<string> | undefined;
	here?.bring(brought);
	return (id) => {
		// A note keeps the comments of text that is moved in it.
		if (!here) return own && !from.comments ? id : undefined;
		// `commentLifecyclePlugin` gives the copy of a comment that is still here a thread.
		if (own && there.has(id) && !view.dragging) return id;
		if (ids.has(id)) return ids.get(id);
		const comment = from.comments?.find((each) => each.id === id);
		if (!comment || !here.threads(view.state)) return undefined;
		whole ??= from.foreign
			? new Set(from.comments?.map((each) => each.id))
			: wholeComments(from.doc, from.from, from.to);
		if (!whole.has(id)) return undefined;
		const root = comment.parentId ?? id;
		const thread = [
			...from.comments!.filter((each) => each.id === root),
			...from.comments!.filter((each) => each.parentId === root),
		];
		for (const each of thread) ids.set(each.id, here.newId());
		for (const { author, initials, date, text, displayRuns, resolved, ...each } of thread)
			brought.push({
				id: ids.get(each.id)!,
				author,
				text,
				...(displayRuns && { displayRuns }),
				...(initials !== undefined && { initials }),
				...(date !== undefined && { date }),
				...(resolved !== undefined && { resolved }),
				...(each.id !== root && { parentId: ids.get(root)! }),
			});
		return ids.get(id);
	};
}

/**
 * What the copied text `from` names, as the document of `view` has it once `staged` is added to it;
 * undefined for imported content. Word has no notes in a header, footer, note or text box: there
 * (`story`) a reference is left out.
 */
export function referencesInto(
	view: EditorView,
	from: CopiedParts,
	staged: StagedParts,
	model: DocumentModel,
	story: boolean,
): PastedReferences | undefined {
	const source: object | undefined = specOf(view, 'pasteSource')?.();
	const media: PasteMedia | undefined = specOf(view, 'pasteMedia')?.(from);
	if (!from.model || !source || !media) return undefined;
	const { doc } = view.state;
	const own = from.source === source;
	const list = listsInto(from, model, source, doc);
	const style = stylesInto(from, staged.styles, own, list, staged.styles.canCreate);
	const comment = commentsInto(view, from, own);
	const ranges = from.foreign
		? from.ranges
		: copiedRanges(from.doc, from.from, from.to, collectAnchors(from.doc, BOOKMARK_ANCHORS));
	specOf(view, 'bringRanges')?.(ranges);

	const revision = newRevisionIds();

	const { notes } = staged;
	/** The notes that have a reference already: a note has one. */
	const referenced = new Set<string>();
	doc.descendants(({ type, attrs }) => {
		if (type.name === 'noteReference') referenced.add(`${attrs.kind} ${attrs.id}`);
	});
	const there = copiedNotes(from);
	const note = (reference: Node): Node | undefined => {
		if (story) return undefined;
		const kind = reference.attrs.kind as NoteKind;
		const id = String(reference.attrs.id);
		const key = `${kind} ${id}`;
		// Cut and pasted, or its text deleted since: it is the note it was.
		if (own && !referenced.has(key) && notes?.isThere(kind, id)) {
			referenced.add(key);
			return reference;
		}
		const copied = there[`${kind}s`]?.find((each) => each.id === id);
		if (!copied || !notes) return noteReferenceText(reference);
		const options = {
			...entryCopyOptions(view, model, false, () => {}),
			style,
			list,
			revision,
			picture: (image: Parameters<typeof adoptPicture>[0]) =>
				adoptPicture(image, from.pictures.get(image.partName), media),
		};
		return reference.type.create(
			{
				...reference.attrs,
				id: notes.copy(kind, (prefix) => storyCopy(copied.blocks, prefix, options)),
			},
			null,
			reference.marks,
		);
	};
	return { note, comment, style, list, revision };
}

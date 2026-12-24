// The user's undo steps when the file under them changes. A step can put back a comment, a note or
// a picture by its id, or by the name of its part in the package. Another application numbers those
// anew with each save: where the steps speak of one that is something else now, they are given up,
// as an undo would bring back the wrong thing.
import type { DocumentModel, LoadedDocument, Note } from 'ooxml-core/docx';
import { indexZipArchive } from 'ooxml-core/opc';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { Step, StepMap, Transform } from 'prosemirror-transform';

/** The parts of prosemirror-history's state that are read here. */
interface Branch {
	items: { forEach(visit: (item: { step?: Step }) => void): void };
	addMaps(maps: readonly StepMap[]): Branch;
	addTransform(tr: Transform, selection: undefined, options: unknown, preserve: boolean): Branch;
}
interface HistoryState {
	done: Branch;
	undone: Branch;
}

const HISTORY = 'history$';
const historyOf = (state: EditorState): HistoryState | undefined =>
	(state as unknown as Record<string, HistoryState | undefined>)[HISTORY];

function stepsOf(state: EditorState): Step[] {
	const steps: Step[] = [];
	const history = historyOf(state);
	for (const branch of history ? [history.done, history.undone] : [])
		branch.items.forEach(({ step }) => void (step && steps.push(step)));
	return steps;
}

export const hasHistory = (state: EditorState): boolean => stepsOf(state).length > 0;

const pluginOf = (state: EditorState) =>
	state.plugins.find((item) => (item as unknown as { key: string }).key === HISTORY);

/**
 * Makes `tr`, which corrects what `undone` (an undo or a redo) did, a part of it: undone again with
 * it. The history itself does as much for a transaction appended to one of its own, but leaves the
 * places in the steps that are still to be undone as they were, so those would hit other text.
 */
export function joinHistory(tr: Transaction, undone: Transaction, state: EditorState): void {
	const { redo } = undone.getMeta(HISTORY) as { redo: boolean };
	const history = historyOf(state)!;
	const preserve = state.plugins.some(
		({ spec }) => (spec as { historyPreserveItems?: boolean }).historyPreserveItems,
	);
	const { config } = pluginOf(state)!.spec as { config?: unknown };
	const add = (branch: Branch) => branch.addTransform(tr, undefined, config, preserve);
	const move = (branch: Branch) => branch.addMaps(tr.mapping.maps);
	const next = {
		done: redo ? add(history.done) : move(history.done),
		undone: redo ? move(history.undone) : add(history.undone),
	};
	const historyState: unknown = Object.assign(
		Object.create(Object.getPrototypeOf(history) as object),
		history,
		next,
	);
	tr.setMeta(HISTORY, { redo, historyState });
}

/** `state` with nothing to undo or redo. */
export function withoutHistory(state: EditorState): EditorState {
	const plugin = pluginOf(state);
	const init = plugin?.spec.state?.init as (() => HistoryState) | undefined;
	if (!init) return state;
	const historyState = init.call(plugin);
	return state.apply(state.tr.setMeta(HISTORY, { redo: false, historyState }));
}

const noteText = ({ blocks }: Note): string =>
	JSON.stringify(blocks, (name, value: unknown) => (name === 'id' ? undefined : value));

/** What the ids of comments and notes stand for. */
function meaningsOf(model: DocumentModel): Map<string, string> {
	const found = new Map<string, string>();
	for (const { id, author, date, text } of model.comments ?? [])
		found.set(`comment ${id}`, JSON.stringify([author, date, text]));
	for (const kind of ['footnotes', 'endnotes'] as const)
		for (const note of model[kind] ?? []) found.set(`${kind} ${note.id}`, noteText(note));
	return found;
}

/** The ids of `before` that are gone in `after`, or stand for something that had another id. */
function movedIds(before: DocumentModel, after: DocumentModel): Set<string> {
	const [old, now] = [meaningsOf(before), meaningsOf(after)];
	const known = new Map<string, string>();
	const kindOf = (key: string) => key.slice(0, key.indexOf(' '));
	for (const [key, value] of old) known.set(`${kindOf(key)} ${value}`, key);
	const moved = new Set<string>();
	for (const [key, value] of old) {
		const current = now.get(key);
		// Edited by somebody it is still the same one; moved, its content is now under another id.
		const was = current === undefined ? undefined : known.get(`${kindOf(key)} ${current}`);
		if (current === undefined || (current !== value && was && was !== key)) moved.add(key);
	}
	return moved;
}

type Parts = ReadonlyMap<string, { readonly crc: number; readonly uncompressedSize: number }>;

function partsOf(bytes: Uint8Array): Parts | undefined {
	try {
		return indexZipArchive(bytes)?.entries;
	} catch {
		return undefined;
	}
}

/** The names of parts of `before` that are gone or have other content in `after`. */
export function changedParts(before: Uint8Array, after: Uint8Array): Set<string> | undefined {
	const [old, now] = [partsOf(before), partsOf(after)];
	if (!old || !now) return undefined;
	const changed = new Set<string>();
	for (const [name, part] of old) {
		const same = now.get(name);
		if (same?.crc !== part.crc || same.uncompressedSize !== part.uncompressedSize)
			changed.add(name);
	}
	return changed;
}

/**
 * `changed` (since the file was opened) without what is so in the user's own document too, which is
 * no change by others, and with what others changed of parts it added. Pictures stay as they are: an
 * undo can bring back one by the name that another has now.
 */
export function changedByOthers(
	changed: ReadonlySet<string> | undefined,
	mine: Uint8Array,
	after: Uint8Array,
): ReadonlySet<string> | undefined {
	const [own, theirs] = [partsOf(mine), changedParts(mine, after)];
	if (!changed || !own || !theirs) return undefined;
	const isPicture = (name: string) => name.startsWith('word/media/');
	return new Set([
		...[...theirs].filter((name) => !isPicture(name)),
		...[...changed].filter((name) => isPicture(name) || !own.has(name)),
	]);
}

interface Versions {
	before: DocumentModel;
	after: Pick<LoadedDocument, 'model' | 'media'>;
	/** As `changedParts` gives them, without the pictures that stay at hand. */
	parts: ReadonlySet<string> | undefined;
}

/** Whether undo or redo could still speak of something that is something else in the new version. */
export function isHistoryStale(state: EditorState, { before, after, parts }: Versions): boolean {
	const steps = stepsOf(state);
	if (!steps.length) return false;
	if (!parts) return true;
	const moved = movedIds(before, after.model);
	if (!moved.size && !parts.size) return false;
	const names = new Set<string>();
	const visit = (value: unknown): void => {
		if (typeof value === 'string') {
			for (const [name] of value.matchAll(/word\/[\w./-]+/g)) names.add(name);
			// Formatting, drawings and threads are kept as text.
			if (/^[[{]/.test(value))
				try {
					visit(JSON.parse(value));
				} catch {
					// Text of the document that only looks like it.
				}
		} else if (Array.isArray(value)) value.forEach(visit);
		else if (value && typeof value === 'object') {
			const { type, attrs, commentIds, kind, id } = value as Record<string, unknown>;
			const own = attrs as { id?: unknown; ids?: unknown; kind?: unknown } | undefined;
			if (type === 'comment' || type === 'commentPoint') names.add(`comment ${String(own?.id)}`);
			if (type === 'noteReference') names.add(`${String(own?.kind)}s ${String(own?.id)}`);
			if (kind === 'footnote' || kind === 'endnote') names.add(`${kind}s ${String(id)}`);
			for (const list of [commentIds, own?.ids])
				if (Array.isArray(list)) for (const item of list) names.add(`comment ${String(item)}`);
			Object.values(value).forEach(visit);
		}
	};
	for (const step of steps) {
		visit(step.toJSON());
		// A comment, a note or a header put back whole names what it is.
		const { attr } = step as { attr?: unknown };
		if ((attr === 'commentThreads' || attr === 'noteParts') && moved.size) return true;
	}
	return [...names].some((name) => moved.has(name) || parts.has(name));
}

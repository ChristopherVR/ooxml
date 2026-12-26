// The text of the notes, headers and footers of a room, letter by letter. Beside it the room keeps
// each of them whole, in its record and in the attribute (`ui/yjs-shared-list.ts`), as editors of an
// earlier version know them. Such an editor changes only those, so the shared text of a story counts
// while its record was written by an editor that knows it. `docx:stories` says which those are
// (`@<client id>`) and by the key of a record which text is the one of it. A text begins as what the
// story was before its first edit, or as an earlier version left it: everybody who begins it makes
// the same one, with the same ids, so two who do that while apart share it when they meet.
import { digest } from 'lib0/hash/sha256';
import * as Y from 'yjs';
import { parseJson } from '../ui/parse-json';
import type { StoryStore } from '../ui/yjs-shared-list';
import { readStory, writeStory } from './story-fragment';
import {
	isStory,
	sameStory,
	stableJson,
	storyBlocks,
	takeStory,
	type StoryPart,
} from './story-model';

/** Part of what the first ids of a text are made from: another way to write one needs another. */
const VERSION = 'word-story-1';
const NAMES = /^(?:footnotes|endnotes|content):/;

/** A number of 48 bits for `text`, which nobody can make another text for. */
const numberOf = (text: string): number =>
	digest(new TextEncoder().encode(text))
		.subarray(0, 6)
		.reduce((number, byte) => number * 256 + byte, 0);

const parseEntry = (text: string) => parseJson(text) as { blocks?: unknown } | null | undefined;
const partsOf = (entry: string): StoryPart[] | undefined => {
	const blocks = parseEntry(entry)?.blocks;
	return isStory(blocks) ? takeStory(blocks) : undefined;
};

const nameOf = (key: string, name: string) => `docx:story:${key}:${name}`;

/** The update that begins the text `name` with `parts`, the same one for everybody. */
function beginning(name: string, parts: readonly StoryPart[]): Uint8Array {
	const doc = new Y.Doc();
	// Above the ids that Yjs draws for people.
	doc.clientID = 2 ** 32 + numberOf(`${VERSION} ${name}`);
	writeStory(doc.getXmlFragment(name), parts);
	return Y.encodeStateAsUpdate(doc);
}

export class RoomStories implements StoryStore {
	private readonly current: Y.Map<unknown>;
	/** What was read of each text since it changed last. */
	private readonly known = new Map<
		Y.XmlFragment,
		{ parts: StoryPart[]; entry?: string; result?: string }
	>();
	private readonly texts = new Set<Y.XmlFragment>();
	private readonly listeners = new Set<() => void>();
	/** Told of each text this person writes in, for their undo history. */
	onWrite: ((text: Y.XmlFragment) => void) | undefined;

	constructor(private readonly doc: Y.Doc) {
		this.current = doc.getMap('docx:stories');
		doc.on('beforeObserverCalls', this.before);
		doc.on('afterTransaction', this.after);
	}

	destroy(): void {
		this.doc.off('beforeObserverCalls', this.before);
		this.doc.off('afterTransaction', this.after);
		this.listeners.clear();
	}

	observe(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	/** Forgets what was read of the texts that `transaction` changed, before anybody is told of it. */
	private readonly before = ({ changed }: Y.Transaction): void => {
		for (const type of changed.keys()) {
			let root = type as unknown as { _item: Y.Item | null } | undefined;
			while (root?._item) root = root._item.parent as typeof root;
			this.known.delete(root as unknown as Y.XmlFragment);
		}
	};

	private readonly after = ({ changedParentTypes }: Y.Transaction): void => {
		const changed = [...changedParentTypes.keys()].some(
			(type) =>
				(type as unknown) === this.current || this.texts.has(type as unknown as Y.XmlFragment),
		);
		if (changed) for (const listener of this.listeners) listener();
	};

	private textNamed(key: string, name: string): Y.XmlFragment {
		const text = this.doc.getXmlFragment(nameOf(key, name));
		this.texts.add(text);
		return text;
	}

	/** The text of a story, unless an editor that does not know it wrote its record last. */
	private textOf(key: string, records: Y.Map<string>): Y.XmlFragment | undefined {
		const name = this.current.get(key);
		const writer = records._map.get(key)?.id.client;
		if (typeof name !== 'string' || !this.current.has(`@${writer}`)) return undefined;
		const text = this.textNamed(key, name);
		return text.length ? text : undefined;
	}

	private read(text: Y.XmlFragment) {
		let known = this.known.get(text);
		if (!known) this.known.set(text, (known = { parts: readStory(text) }));
		return known;
	}

	entry(key: string, entry: string, records: Y.Map<string>): string {
		const text = NAMES.test(key) ? this.textOf(key, records) : undefined;
		if (!text) return entry;
		const known = this.read(text);
		if (known.entry !== entry) {
			const whole = partsOf(entry);
			const blocks = whole && !sameStory(whole, known.parts) && storyBlocks(known.parts);
			known.entry = entry;
			// Whatever somebody else put there, it is only taken for a story when it is one.
			known.result = isStory(blocks) ? JSON.stringify({ ...parseEntry(entry), blocks }) : entry;
		}
		return known.result!;
	}

	begin(key: string, entry: string, records: Y.Map<string>): void {
		const parts = NAMES.test(key) ? partsOf(entry) : undefined;
		if (!parts) return;
		let text = this.textOf(key, records);
		// An editor that knows only the attribute can have written it over the text. Everybody finds that
		// at once: were each to write it in the text, it would be there as often.
		if (!text || !this.says(text, parts)) {
			// What an earlier version wrote begins a text of its own, though it says what another did.
			const item = records._map.get(key);
			const from = item && !item.deleted ? `${item.id.client}.${item.id.clock}` : '';
			const name = `${numberOf(stableJson(parts)).toString(36)}.${from}`;
			text = this.textNamed(key, name);
			if (!text.length) Y.applyUpdate(this.doc, beginning(nameOf(key, name), parts), this);
			this.current.set(key, name);
		}
		this.onWrite?.(text);
	}

	/** Whether `parts` is what is read of `text`. */
	private says(text: Y.XmlFragment, parts: readonly StoryPart[]): boolean {
		const now = this.read(text).parts;
		const blocks = storyBlocks(now);
		return sameStory(now, parts) || (isStory(blocks) && sameStory(takeStory(blocks), parts));
	}

	write(key: string, entry: string): void {
		const name = this.current.get(key);
		const parts = NAMES.test(key) ? partsOf(entry) : undefined;
		if (parts && typeof name === 'string') writeStory(this.textNamed(key, name), parts);
	}

	announce(): void {
		const name = `@${this.doc.clientID}`;
		if (!this.current.has(name)) this.current.set(name, true);
	}
}

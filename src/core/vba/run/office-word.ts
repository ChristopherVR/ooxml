import { VbaHostError } from './host-objects';
import {
	officeCollection,
	officeCollectionClass,
	officeGetters,
	officeIndex,
	officeIndexedProperty,
	officeItem,
	officeLong,
	officeReadClass,
	officeText,
	type VbaOfficeHost,
} from './office';
import type { VbaWireObject, VbaWireValue } from './wire';
import { checkRange, WordStory, type WordStoryPort } from './word-story';
import { wordBookmarks } from './word-bookmarks';
import { wordCharacters } from './word-characters';

interface TextRange {
	readonly start: number;
	readonly end: number;
}

function position(value: VbaWireValue | undefined, fallback: number): number {
	return value === undefined || value.t === 'missing' ? fallback : officeIndex(value);
}

function stringArgument(value: VbaWireValue | undefined): string {
	if (value?.t !== 'string') throw new VbaHostError(13);
	return value.v;
}

/** Word's main text story, using zero-based character positions. */
export function wordVbaHost(
	input: WordStoryPort & {
		readonly name: () => string;
	},
): VbaOfficeHost {
	return (objects) => {
		const story = new WordStory(input);
		officeReadClass(objects, 'Application', ['Name', 'ActiveDocument', 'Selection']);
		const collections = [officeIndexedProperty('Bookmarks'), officeIndexedProperty('Characters')];
		objects.defineClass({
			name: 'Document',
			members: [
				{ name: 'Name', get: true },
				{ name: 'Content', get: true },
				{ name: 'Range', get: true, params: ['Start', 'End'] },
				officeIndexedProperty('Paragraphs'),
				...collections,
			],
		});
		officeCollectionClass(objects, 'Paragraphs');
		officeReadClass(objects, 'Paragraph', ['Range']);
		objects.defineClass({
			name: 'Range',
			defaultMember: 'Text',
			members: [
				{ name: 'Start', get: true, let: true },
				{ name: 'End', get: true, let: true },
				{ name: 'Duplicate', get: true },
				{ name: 'Document', get: true },
				{ name: 'Select', call: true, params: [] },
				{ name: 'InRange', get: true, params: ['Range'], required: 1 },
				{ name: 'IsEqual', get: true, params: ['Range'], required: 1 },
				...collections,
				{ name: 'SetRange', call: true, params: ['Start', 'End'], required: 2 },
				{ name: 'Collapse', call: true, params: ['Direction'] },
				{ name: 'InsertBefore', call: true, params: ['Text'], required: 1 },
				{ name: 'InsertAfter', call: true, params: ['Text'], required: 1 },
				{ name: 'Text', get: true, let: !!input.replaceText },
			],
		});
		const spans = new WeakMap<object, () => TextRange>();
		const resolve = (value: VbaWireValue | undefined) => {
			const key = value?.t === 'object' && value.id && objects.objectKey(value.id);
			const span = key && spans.get(key);
			if (!span) throw new VbaHostError(13);
			return span();
		};
		const range = (from: number, to: number): VbaWireObject => {
			const span = story.track(from, to);
			const handle = objects.add('Range', {
				get: officeGetters({
					Bookmarks: bookmarks(span.read),
					Characters: characters(span.read),
					Document: () => document,
					InRange: ([value]) => {
						const a = span.read(),
							b = resolve(value);
						return { t: 'boolean', v: a.start >= b.start && a.end <= b.end };
					},
					IsEqual: ([value]) => {
						const a = span.read(),
							b = resolve(value);
						return { t: 'boolean', v: a.start === b.start && a.end === b.end };
					},
					Start: () => officeLong(span.read().start),
					End: () => officeLong(span.read().end),
					Duplicate: () => {
						const { start, end } = span.read();
						return range(start, end);
					},
					Text: () => {
						const { start, end } = span.read();
						return officeText(input.text().slice(start, end));
					},
				}),
				let: (member, _args, value) => {
					if (member === 'Text') return span.replace(stringArgument(value), 'replace');
					const { start, end } = span.read();
					const n = officeIndex(value);
					span.set(
						member === 'Start'
							? { start: n, end: Math.max(n, end) }
							: { start: Math.min(start, n), end: n },
					);
				},
				call: (member, [first, second]) => {
					const { start, end } = span.read();
					if (member === 'Select') story.select({ start, end });
					else if (member === 'SetRange')
						span.set({ start: officeIndex(first), end: officeIndex(second) });
					else if (member === 'Collapse') {
						const direction = position(first, 1);
						if (direction !== 0 && direction !== 1) throw new VbaHostError(4608);
						const point = direction === 1 ? start : end;
						span.set({ start: point, end: point });
					} else
						span.replace(stringArgument(first), member === 'InsertBefore' ? 'before' : 'after');
					return undefined;
				},
			});
			spans.set(objects.objectKey(handle.id!)!, span.read);
			return handle;
		};
		const bookmarks = wordBookmarks(objects, input, story, range, resolve);
		const characters = wordCharacters(objects, range);
		const selected = () => story.selection();
		objects.defineClass({
			name: 'Selection',
			defaultMember: 'Text',
			members: [
				...collections,
				...['Range', 'Start', 'End', 'Document'].map((name) => ({ name, get: true })),
				{ name: 'Text', get: true, let: !!input.replaceText },
				{ name: 'SetRange', call: true, params: ['Start', 'End'], required: 2 },
				{ name: 'Collapse', call: true, params: ['Direction'] },
			],
		});
		const selection: VbaWireObject = objects.add('Selection', {
			get: officeGetters({
				Bookmarks: bookmarks(selected),
				Characters: characters(selected),
				Document: () => document,
				Start: () => officeLong(selected().start),
				End: () => officeLong(selected().end),
				Range: () => {
					const { start, end } = selected();
					return range(start, end);
				},
				Text: () => {
					const { start, end } = selected();
					return officeText(input.text().slice(start, end));
				},
			}),
			let: (_member, _args, value) => {
				const { start, end } = selected();
				const span = story.track(start, end);
				span.replace(stringArgument(value), 'replace');
				if (input.select) story.select(span.read());
			},
			call: (member, [first, second]) => {
				if (member === 'SetRange')
					story.select({ start: officeIndex(first), end: officeIndex(second) });
				else {
					const direction = position(first, 1);
					if (direction !== 0 && direction !== 1) throw new VbaHostError(4608);
					const point = direction ? selected().start : selected().end;
					story.select({ start: point, end: point });
				}
				return undefined;
			},
		});
		let lastText: string | undefined;
		let paragraphs: (TextRange & { readonly name: string })[] = [];
		const paragraphRanges = () => {
			const text = input.text();
			if (text === lastText) return paragraphs;
			lastText = text;
			paragraphs = [];
			let start = 0;
			for (const mark of text.matchAll(/\r\u0007?/gu)) {
				const end = mark.index + mark[0].length;
				paragraphs.push({ start, end, name: '' });
				start = end;
			}
			if (start < text.length) paragraphs.push({ start, end: text.length, name: '' });
			return paragraphs;
		};
		const paragraph = ({ start, end }: TextRange) => {
			const span = story.track(start, end);
			return objects.add('Paragraph', {
				get: officeGetters({
					Range: () => {
						const live = span.read();
						return range(live.start, live.end);
					},
				}),
			});
		};
		const collection = officeCollection(objects, 'Paragraphs', paragraphRanges, paragraph, {
			error: 5941,
		});
		const document: VbaWireObject = objects.add('Document', {
			get: officeGetters({
				Bookmarks: bookmarks(),
				Characters: characters(() => ({ start: 0, end: input.text().length })),
				Name: () => officeText(input.name()),
				Content: () => range(0, input.text().length),
				Paragraphs: ([index]) =>
					index && index.t !== 'missing'
						? officeItem(paragraphRanges(), index, paragraph, 5941)
						: collection,
				Range: ([from, to]) => {
					const length = input.text().length;
					const start = position(from, 0);
					const end = position(to, length);
					checkRange({ start, end }, length);
					return range(start, end);
				},
			}),
		});
		const application = objects.add('Application', {
			get: officeGetters({
				Name: () => officeText('Microsoft Word'),
				ActiveDocument: () => document,
				Selection: () => selection,
			}),
		});
		return {
			constants: { wdCollapseEnd: 0, wdCollapseStart: 1 },
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActiveDocument', object: document },
				{ name: 'Selection', object: selection },
			],
			documentObject: (_module, cls) => (cls === 'Document' ? document : undefined),
		};
	};
}

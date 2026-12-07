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
import type { VbaWireValue } from './wire';

interface TextRange {
	readonly start: number;
	readonly end: number;
}

function position(value: VbaWireValue | undefined, fallback: number): number {
	return value === undefined || value.t === 'missing' ? fallback : officeIndex(value);
}

function checkRange({ start, end }: TextRange, length: number): void {
	if (start < 0 || end < start || end > length) throw new VbaHostError(4608, 'Value out of range.');
}

/** Word's main text story, using zero-based character positions. */
export function wordVbaHost(input: {
	readonly name: () => string;
	readonly text: () => string;
	/** Replace plain text through the editor and return the new end of the range. */
	readonly replaceText?: (range: TextRange, value: string) => number;
}): VbaOfficeHost {
	return (objects) => {
		officeReadClass(objects, 'Application', ['Name', 'ActiveDocument']);
		objects.defineClass({
			name: 'Document',
			members: [
				{ name: 'Name', get: true },
				{ name: 'Content', get: true },
				{ name: 'Range', get: true, params: ['Start', 'End'] },
				officeIndexedProperty('Paragraphs'),
			],
		});
		officeCollectionClass(objects, 'Paragraphs');
		officeReadClass(objects, 'Paragraph', ['Range']);
		objects.defineClass({
			name: 'Range',
			members: [
				{ name: 'Start', get: true },
				{ name: 'End', get: true },
				{ name: 'Text', get: true, let: !!input.replaceText },
			],
		});
		const range = (start: number, initialEnd: number) => {
			let end = initialEnd;
			return objects.add('Range', {
				get: officeGetters({
					Start: () => officeLong(start),
					End: () => officeLong(end),
					Text: () => {
						const text = input.text();
						checkRange({ start, end }, text.length);
						return officeText(text.slice(start, end));
					},
				}),
				let: (_member, _args, value) => {
					if (!input.replaceText) throw new VbaHostError(70);
					if (value.t !== 'string') throw new VbaHostError(13);
					if (value.v.length > 1_000_000) throw new VbaHostError(7);
					checkRange({ start, end }, input.text().length);
					end = input.replaceText({ start, end }, value.v);
				},
			});
		};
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
		const paragraph = ({ start, end }: TextRange) =>
			objects.add('Paragraph', { get: officeGetters({ Range: () => range(start, end) }) });
		const collection = officeCollection(objects, 'Paragraphs', paragraphRanges, paragraph, {
			error: 5941,
		});
		const document = objects.add('Document', {
			get: officeGetters({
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
			}),
		});
		return {
			globals: [
				{ name: 'Application', object: application },
				{ name: 'ActiveDocument', object: document },
			],
			documentObject: (_module, cls) => (cls === 'Document' ? document : undefined),
		};
	};
}

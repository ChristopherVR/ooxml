import {
	DRAWINGS_AS_TEXT_MESSAGE,
	DRAWINGS_NOT_HERE_MESSAGE,
	LEFT_OUT_MESSAGE,
} from 'ooxml-core/collab';
import {
	createDocument,
	type DocumentModel,
	type InlineImage,
	type Paragraph,
} from 'ooxml-core/docx';
import { ownMarkup, withOwnMarkup } from 'ooxml-core/docx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { changedDrawings, digestOf, leftOutOf } from './shared-drawings';
import { SharedDrawings, type SharedSave } from './shared-save';

const drawing = (altText: string) => ({
	text: '',
	image: {
		relId: '',
		partName: '',
		contentType: '',
		widthPx: 1,
		heightPx: 1,
		altText,
	} satisfies InlineImage,
});
const having = (...names: string[]): DocumentModel => ({
	...createDocument(),
	blocks: names.map((name) => ({ type: 'paragraph' as const, id: name, runs: [drawing(name)] })),
	comments: [{ id: 'c', author: 'Ada', text: 'c' }],
});
/** A writer that refuses the drawings with `bad` in their text, and gives the names of the others. */
const writer = () =>
	vi.fn(async (model: DocumentModel) => {
		const images = model.blocks.flatMap((block) =>
			block.type === 'paragraph'
				? block.runs.flatMap(({ image }) => (image ? [image.altText!] : []))
				: [],
		);
		if (images.some((name) => name.includes('bad'))) throw new Error('refused');
		return new TextEncoder().encode(images.join());
	});
const text = (bytes: Uint8Array) => new TextDecoder().decode(bytes);

/** The drawings of a document that had `own` when it was shared, and then got `received`. */
function shared(own: DocumentModel, received: DocumentModel): SharedDrawings {
	const drawings = new SharedDrawings([own]);
	drawings.received(own, received);
	return drawings;
}
const save = (
	drawings: SharedDrawings,
	model: DocumentModel,
	write: (model: DocumentModel) => Promise<Uint8Array>,
	tell: (messages: readonly string[]) => void = () => undefined,
	options: Partial<SharedSave> = {},
) => {
	const own = ownMarkup();
	const checked = withOwnMarkup(model, own);
	return drawings.save({
		own,
		raw: model,
		checked,
		model: checked,
		write,
		tell,
		copy: false,
		search: true,
		pending: new Map(),
		...options,
	});
};
const names = (count: number, name: string) =>
	Array.from({ length: count }, (_, index) => `${name} ${index}`);

describe('a save of a shared document', () => {
	afterEach(() => vi.useRealTimers());

	it('writes once when the writer takes the model as it is', async () => {
		const [write, told] = [writer(), vi.fn()];
		const model = having('a', 'b');
		expect(text(await save(shared(having(), model), model, write, told))).toBe('a,b');
		expect(write.mock.calls).toEqual([[model]]);
		expect(told).not.toHaveBeenCalled();
	});

	it('writes only the drawings of others that the writer refuses as their text', async () => {
		const [write, told] = [writer(), vi.fn()];
		const model = having('a', 'bad 1', 'b', 'c', 'd', 'bad 2', 'e');
		const drawings = shared(having('a'), model);
		expect(text(await save(drawings, model, write, told))).toBe('a,b,c,d,e');
		expect(told).toHaveBeenCalledTimes(1);
		expect(model.blocks[1]).toMatchObject({ runs: [{ image: { altText: 'bad 1' } }] });
		// The next save starts without them, and tries them once more: both, and each.
		write.mockClear();
		expect(text(await save(drawings, model, write, told))).toBe('a,b,c,d,e');
		expect(write).toHaveBeenCalledTimes(4);
		expect(told).toHaveBeenCalledTimes(1);
		const [written] = write.mock.calls[0]!;
		expect(written.comments).toBe(model.comments);
		expect(written.blocks[1]).toEqual({
			type: 'paragraph',
			id: 'bad 1',
			runs: [{ text: 'bad 1' }],
		});
	});

	describe('with drawings that were pasted in the editor of somebody else', () => {
		const pasted = (id: string, drawingName?: string) => {
			const { image } = drawing('described');
			const shape = { preset: 'rect' } as InlineImage['shape'];
			return { text: '', image: { ...image, drawingId: id, drawingName, shape } as InlineImage };
		};
		const holding = (...runs: ReturnType<typeof pasted>[]): DocumentModel => ({
			...createDocument(),
			blocks: [{ type: 'paragraph', id: 'p', runs }],
		});

		it('names them once for the file, and again when it was not saved', async () => {
			const told = vi.fn();
			const model = holding(
				pasted('c1-2-3x', 'Box 1'),
				pasted('c1-2-4x'),
				pasted('c1-2-5x', 'Mine'),
			);
			const drawings = shared(having(), model);
			const part = { bytes: new Uint8Array(), contentType: '', drawing: {} as never };
			const pending = new Map([['c1-2-5x', part]]);
			await save(drawings, model, async () => new Uint8Array(), told, { pending });
			expect(told.mock.calls).toEqual([[[DRAWINGS_NOT_HERE_MESSAGE], 'Box 1, described']]);
			await save(drawings, model, async () => new Uint8Array(), told, { pending });
			expect(told).toHaveBeenCalledTimes(1);
			drawings.notSaved();
			told.mockClear();
			await save(drawings, model, async () => new Uint8Array(), told, { pending });
			expect(told).not.toHaveBeenCalled();
		});

		it('names no more than a message can have', async () => {
			const told = vi.fn();
			const many = names(30, 'x'.repeat(100)).map((name, at) => pasted(`c1-2-${at}x`, name));
			const model = holding(...many);
			await save(shared(having(), model), model, async () => new Uint8Array(), told);
			const [[, text]] = told.mock.calls as [[unknown, string]];
			expect(text.length).toBeLessThan(700);
			expect(text).toMatch(/, \.\.\.$/);
		});

		it('says nothing of a drawing of the file, or one that is written anew', async () => {
			const told = vi.fn();
			const inFile = pasted('7', 'Of the file');
			const made = pasted('c1-2-3x', 'Made here');
			made.image.shape = { ...made.image.shape!, editable: true };
			const model = holding(inFile, made);
			await save(shared(model, model), model, async () => new Uint8Array(), told);
			expect(told).not.toHaveBeenCalled();
		});
	});

	it('fails, and leaves nothing out, for a drawing of the user', async () => {
		const own = having('own bad');
		const both = having('own bad', 'bad');
		const edited = having('edited bad', 'a');
		const cases: [SharedDrawings, DocumentModel, number][] = [
			// As it was when the document was shared.
			[shared(own, own), own, 1],
			// Beside one of somebody else: once more as it is, and once without that.
			[shared(own, both), both, 3],
			// Made or edited by the user since.
			[shared(own, own), edited, 1],
		];
		for (const [drawings, model, times] of cases) {
			const [write, told] = [writer(), vi.fn()];
			await expect(save(drawings, model, write, told)).rejects.toThrow('refused');
			expect(write).toHaveBeenCalledTimes(times);
			expect(told).not.toHaveBeenCalled();
		}
	});

	it('knows a drawing of the user that somebody else moved', async () => {
		const drawings = new SharedDrawings([having()]);
		const mine = having('a', 'my bad');
		drawings.received(mine, having('a'));
		drawings.received(having('a'), mine);
		const write = writer();
		await expect(save(drawings, mine, write)).rejects.toThrow('refused');
		expect(write).toHaveBeenCalledTimes(1);
	});

	it('does not search again for a minute while the same model fails', async () => {
		vi.useFakeTimers();
		const model = having('a', 'b');
		const drawings = shared(having(), model);
		const write = vi.fn(async (): Promise<Uint8Array> => {
			throw new Error('disk');
		});
		const times = async (next: DocumentModel) => {
			write.mockClear();
			await expect(save(drawings, next, write)).rejects.toThrow('disk');
			return write.mock.calls.length;
		};
		expect(await times(model)).toBe(3);
		expect(await times({ ...model })).toBe(1);
		expect(await times(having('a', 'b'))).toBe(3);
		vi.setSystemTime(Date.now() + 61_000);
		expect(await times({ ...model })).toBe(3);
	});

	it('finds many bad drawings among many', async () => {
		const good = names(280, 'good');
		const all = good.flatMap((name, index) => (index % 14 ? [name] : [name, `bad ${index}`]));
		const model = having(...all);
		expect(text(await save(shared(having(), model), model, writer()))).toBe(good.join());
	});

	it('suspects the drawings that came since the last save first', async () => {
		const good = names(50, 'good');
		const model = having(...good);
		const drawings = shared(having(), model);
		await save(drawings, model, writer());
		const next = { ...model, blocks: [...model.blocks, ...having('bad').blocks] };
		drawings.received(model, next);
		const write = writer();
		expect(text(await save(drawings, next, write))).toBe(good.join());
		expect(write).toHaveBeenCalledTimes(3);
	});

	it('gives the best file it has when the time of the minute is used, and goes on later', async () => {
		vi.useFakeTimers();
		const model = having('a', 'bad', 'b', 'c');
		const drawings = shared(having(), model);
		const quick = writer();
		const write = vi.fn(async (next: DocumentModel) => {
			vi.setSystemTime(Date.now() + 6000);
			return quick(next);
		});
		const tell = vi.fn();
		// Twice as it is and once without all of them: a try takes longer than a minute allows.
		expect(text(await save(drawings, model, write, tell))).toBe('');
		expect(write).toHaveBeenCalledTimes(3);
		expect(tell.mock.calls).toEqual([[[DRAWINGS_AS_TEXT_MESSAGE]]]);
		write.mockClear();
		expect(text(await save(drawings, model, write, tell))).toBe('');
		expect(write).toHaveBeenCalledTimes(1);
		// One try in each minute, so that the good ones come back in the end.
		let saved = '';
		for (let minute = 0; minute < 6; minute++) {
			vi.setSystemTime(Date.now() + 61_000);
			write.mockClear();
			saved = text(await save(drawings, model, write, tell));
			expect(write.mock.calls.length).toBeLessThan(3);
		}
		expect(saved).toBe('a,b,c');
		expect(tell).toHaveBeenCalledTimes(1);
	});

	it('tells again when more is left out, each with its own message', async () => {
		const first = having('a', 'bad 1');
		first.comments![0] = { ...first.comments![0]!, contentXml: '<w:comment/>' };
		const drawings = shared(having(), first);
		const tell = vi.fn();
		await save(drawings, first, writer(), tell);
		await save(drawings, first, writer(), tell);
		expect(tell.mock.calls).toEqual([[[DRAWINGS_AS_TEXT_MESSAGE, LEFT_OUT_MESSAGE]]]);
		const second = { ...first, blocks: [...first.blocks, ...having('bad 2').blocks] };
		drawings.received(first, second);
		tell.mockClear();
		await save(drawings, second, writer(), tell);
		expect(tell.mock.calls).toEqual([[[DRAWINGS_AS_TEXT_MESSAGE]]]);
	});

	it('tells of what is left out before it gives the file, and not of a save that failed', async () => {
		const model = having('a', 'bad');
		const order: string[] = [];
		const tell = () => void order.push('told');
		const drawings = shared(having(), model);
		await save(drawings, model, writer(), tell).then(() => order.push('saved'));
		expect(order).toEqual(['told', 'saved']);
		const own = having('own bad', 'bad');
		const failing = shared(having('own bad'), own);
		await expect(save(failing, own, writer(), tell)).rejects.toThrow('refused');
		expect(order).toHaveLength(2);
	});

	it('leaves nothing out for an error that passes', async () => {
		const model = having('chart');
		const tell = vi.fn();
		const failing = (times: number) => {
			const quick = writer();
			return vi.fn(async (next: DocumentModel) => {
				if (times-- > 0) throw new Error('memory');
				return quick(next);
			});
		};
		const drawings = shared(having(), model);
		expect(text(await save(drawings, model, failing(1), tell))).toBe('chart');
		expect(tell).not.toHaveBeenCalled();
		// One that lasts for two tries leaves it out of that file only.
		expect(text(await save(drawings, model, failing(2), tell))).toBe('');
		expect(text(await save(drawings, model, failing(0), tell))).toBe('chart');
		expect(tell).toHaveBeenCalledTimes(1);
		expect(text(await save(drawings, model, failing(2), tell))).toBe('');
		expect(tell).toHaveBeenCalledTimes(2);
	});

	it('does not leave a drawing out because of the format', async () => {
		const model = having('a', 'bad');
		const drawings = shared(having(), model);
		const write = writer();
		await expect(save(drawings, model, write, undefined, { search: false })).rejects.toThrow();
		expect(write).toHaveBeenCalledTimes(1);
		const all = vi.fn(async (next: DocumentModel) => {
			expect(next).toBe(model);
			return new Uint8Array();
		});
		await save(drawings, model, all);
		expect(all).toHaveBeenCalledTimes(1);
	});

	it('counts a drawing that the user made meanwhile as theirs when somebody copies it', async () => {
		const drawings = new SharedDrawings([having()]);
		const mine = having('my bad');
		const both = { ...mine, blocks: [...mine.blocks, ...having('my bad').blocks] };
		drawings.received(mine, both);
		await expect(save(drawings, both, writer())).rejects.toThrow('refused');
	});

	it('tells again when the bytes did not become a file', async () => {
		const model = having('a', 'bad');
		const drawings = shared(having(), model);
		const tell = vi.fn();
		await save(drawings, model, writer(), tell);
		drawings.notSaved();
		await save(drawings, model, writer(), tell);
		expect(tell).toHaveBeenCalledTimes(2);
		// A later save that told of nothing new takes nothing back.
		await save(drawings, model, writer(), tell);
		drawings.notSaved();
		await save(drawings, model, writer(), tell);
		expect(tell).toHaveBeenCalledTimes(2);
	});

	it('counts a drawing that the user made and took away as theirs', async () => {
		const drawings = new SharedDrawings([having()]);
		const mine = having('my bad');
		drawings.edited(mine, having());
		drawings.received(having(), mine);
		await expect(save(drawings, mine, writer())).rejects.toThrow('refused');
	});

	it('writes a drawing again once its picture has arrived', async () => {
		const model = having('a', 'late');
		const drawings = shared(having(), model);
		let arrived = false;
		const quick = writer();
		const write = vi.fn(async (next: DocumentModel) => {
			const saved = await quick(next);
			if (!arrived && text(saved).includes('late')) throw new Error('no picture');
			return saved;
		});
		expect(text(await save(drawings, model, write))).toBe('a');
		arrived = true;
		drawings.mediaChanged();
		expect(text(await save(drawings, model, write))).toBe('a,late');
		write.mockClear();
		expect(text(await save(drawings, model, write))).toBe('a,late');
		expect(write).toHaveBeenCalledTimes(1);
	});
});

describe('the drawings a change brings', () => {
	const paragraph = (...runs: Paragraph['runs']): DocumentModel => ({
		...createDocument(),
		blocks: [{ type: 'paragraph', id: 'p', runs }],
	});

	it('are not those that stand in a paragraph somebody types in, which are not made JSON', () => {
		const picture = 'x'.repeat(100_000);
		const before = paragraph({ text: 'a' }, drawing(picture), drawing('b'));
		const after = paragraph({ text: 'ab' }, drawing(picture), drawing('b'));
		const json = vi.spyOn(JSON, 'stringify');
		try {
			expect(changedDrawings(before, after)).toEqual({ gone: [], come: [] });
			expect(json).not.toHaveBeenCalled();
		} finally {
			json.mockRestore();
		}
	});

	it('are the new ones among the others, by short digests', () => {
		const picture = 'x'.repeat(100_000);
		const before = paragraph(drawing('a'), drawing(picture), drawing('c'));
		const after = paragraph(drawing('a'), drawing(`${picture}y`), drawing('c'));
		const { gone, come } = changedDrawings(before, after);
		expect([gone.length, come.length]).toEqual([1, 1]);
		expect(gone[0]).not.toBe(come[0]);
		expect(gone[0]!.length).toBeLessThan(40);
		expect(gone[0]).toBe(digestOf(structuredClone(drawing(picture).image)));
	});

	it('can be nested deeper than anything that is saved', () => {
		let deep: unknown = 'x';
		for (let depth = 0; depth < 200_000; depth++) deep = [deep];
		const run = { ...drawing('a'), image: { ...drawing('a').image, chart: deep } as never };
		expect(() => changedDrawings(paragraph(), paragraph(run))).not.toThrow();
	});
});

it('what the check left out is a drawing or something else', () => {
	const model = having('a', 'b');
	const [first, second] = model.blocks as [Paragraph, Paragraph];
	const lost = { ...first, runs: [{ text: 'a' }] };
	expect(leftOutOf(model, { ...model, blocks: [lost, second] })).toEqual({
		drawings: new Set([digestOf(first.runs[0]!.image)]),
		other: new Set(),
	});
	const { other } = leftOutOf({ ...model, theme: { fillXml: '<a/>' } }, { ...model, theme: {} });
	expect(other.size).toBe(1);
	expect(leftOutOf(model, model)).toEqual({ drawings: new Set(), other: new Set() });
});

import { createDocument, type DocumentModel, type InlineImage } from 'ooxml-core/docx';
import { ownMarkup } from 'ooxml-core/docx/ui';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { SharedDrawings } from './shared-save';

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
	told: () => void = () => undefined,
) => drawings.save(ownMarkup(), model, write, told);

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
		// The next save starts without them.
		write.mockClear();
		expect(text(await save(drawings, model, write, told))).toBe('a,b,c,d,e');
		expect(write).toHaveBeenCalledTimes(1);
		const [written] = write.mock.calls[0]!;
		expect(written.comments).toBe(model.comments);
		expect(written.blocks[1]).toEqual({
			type: 'paragraph',
			id: 'bad 1',
			runs: [{ text: 'bad 1' }],
		});
	});

	it('fails, and leaves nothing out, for a drawing of the user', async () => {
		const own = having('own bad');
		const both = having('own bad', 'bad');
		const edited = having('edited bad', 'a');
		const cases: [SharedDrawings, DocumentModel, number][] = [
			// As it was when the document was shared.
			[shared(own, own), own, 1],
			// Beside one of somebody else: one more try.
			[shared(own, both), both, 2],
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

	it('does not search again while the same model fails', async () => {
		const model = having('a', 'b');
		const drawings = shared(having(), model);
		const write = vi.fn(async (): Promise<Uint8Array> => {
			throw new Error('disk');
		});
		await expect(save(drawings, model, write)).rejects.toThrow('disk');
		expect(write).toHaveBeenCalledTimes(2);
		await expect(save(drawings, { ...model }, write)).rejects.toThrow('disk');
		expect(write).toHaveBeenCalledTimes(3);
		await expect(save(drawings, having('a', 'b'), write)).rejects.toThrow('disk');
		expect(write).toHaveBeenCalledTimes(5);
	});

	it('gives up after too many tries, also for the next edits', async () => {
		const many = having(...Array.from({ length: 200 }, (_, index) => `bad ${index}`));
		const drawings = shared(having(), many);
		const [write, told] = [writer(), vi.fn()];
		await expect(save(drawings, many, write, told)).rejects.toThrow('refused');
		expect(write.mock.calls.length).toBeLessThan(70);
		expect(told).not.toHaveBeenCalled();
		write.mockClear();
		await expect(save(drawings, structuredClone(many), write, told)).rejects.toThrow('refused');
		expect(write).toHaveBeenCalledTimes(1);
	});

	it('gives up after some seconds', async () => {
		vi.useFakeTimers();
		const model = having('a', 'bad', 'b', 'c');
		const slow = writer();
		const write = vi.fn(async (next: DocumentModel) => {
			vi.setSystemTime(Date.now() + 3000);
			return slow(next);
		});
		await expect(save(shared(having(), model), model, write)).rejects.toThrow('refused');
		expect(write).toHaveBeenCalledTimes(3);
	});
});

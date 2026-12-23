// The page remembers that something was copied: @vitest-fresh-modules
import type { ElementCopySource, PptxElement } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { listenForCopiedElements, wereElementsCopied } from './element-copy-signal';
import type { CopyDeck } from './element-copy-source';
import {
	ELEMENT_TRANSFER_ATTRIBUTE,
	ELEMENT_TRANSFER_FORMAT,
	mayHoldElements,
	packElements,
	readTransferredElements,
} from './element-transfer';
import { serializeElementClipboard } from './element-clipboard';
import { writeSystemClipboard } from './system-clipboard-copy';

const shape = (id: string, fields: Partial<PptxElement> = {}): PptxElement =>
	({ id, type: 'shape', x: 5, y: 5, width: 10, height: 10, ...fields }) as PptxElement;

const source = {} as ElementCopySource;
const deck = (adopt: CopyDeck['adoptElements']): CopyDeck => ({
	copySource: () => source,
	adoptElements: adopt,
});

const clipboard = (text: string, format = ELEMENT_TRANSFER_FORMAT) => ({
	read: async () =>
		[{ types: [format], getType: async () => new Blob([text]) }] as unknown as ClipboardItem[],
});

afterEach(() => vi.unstubAllGlobals());

describe('packElements', () => {
	it('writes the elements with their parts for any deck, as they were when copied', async () => {
		const element = shape('a');
		const adopt = vi.fn(async (elements: readonly PptxElement[]) => {
			await Promise.resolve();
			return { elements: [...elements], leftOut: ['part' as const] };
		});
		const packed = packElements([element], deck(adopt))!;
		element.x = 99;
		const blob = await packed;
		expect(adopt).toHaveBeenCalledExactlyOnceWith([expect.anything()], source, true);
		const read = await readTransferredElements(clipboard(await blob.text()));
		expect(read?.elements).toHaveLength(1);
		// The offset of a paste is added to where it was.
		expect(read!.elements[0]!.x).toBeLessThan(99);
		expect(read!.elements[0]!.id).not.toBe('a');
		expect(read?.notice?.parts).toStrictEqual([{ key: 'pptx.paste.leftOut.part' }]);
	});

	it('gives empty data when the parts cannot be read, so that the rest of the copy stays', async () => {
		const failing = deck(async () => {
			throw new Error('broken');
		});
		expect((await packElements([shape('a')], failing)!).size).toBe(0);
	});

	it('gives nothing without elements or a deck', () => {
		expect(packElements([shape('a')], undefined)).toBeUndefined();
		expect(packElements([shape('a')], {})).toBeUndefined();
		expect(packElements([], deck(vi.fn()))).toBeUndefined();
	});
});

describe('readTransferredElements', () => {
	it.each([
		['nothing', ''],
		['other text', 'hello'],
		['other data', '{"elements":[]}'],
		['an element without a size', serializeElementClipboard([{ id: 'a' } as PptxElement])],
	])('reads nothing from %s', async (_name, text) => {
		expect(await readTransferredElements(clipboard(text))).toBeUndefined();
	});

	it('reads nothing of another format, without permission or without the browser', async () => {
		const text = serializeElementClipboard([shape('a')]);
		expect(await readTransferredElements(clipboard(text, 'text/plain'))).toBeUndefined();
		const denied = { read: () => Promise.reject(new Error('denied')) };
		expect(await readTransferredElements(denied)).toBeUndefined();
		vi.stubGlobal('navigator', {});
		expect(await readTransferredElements()).toBeUndefined();
	});

	it('says when something was refused', async () => {
		const text = serializeElementClipboard([
			shape('a', { actionClick: { action: 'ppaction://program', url: 'C:\\tool.exe' } }),
		]);
		const read = await readTransferredElements(clipboard(text));
		expect(JSON.stringify(read?.elements)).not.toContain('tool.exe');
		expect(read?.notice?.parts).toStrictEqual([{ key: 'pptx.paste.leftOut.part' }]);
	});

	it('ignores reasons it does not know', async () => {
		const text = serializeElementClipboard([shape('a')], false, ['toString', '<b>']);
		expect((await readTransferredElements(clipboard(text)))?.notice).toBeUndefined();
	});
});

describe('the copy', () => {
	it('offers the elements where the browser has the format, and marks its HTML', async () => {
		class Item {
			static supports = () => true;
			constructor(readonly items: Record<string, Blob | Promise<Blob>>) {}
		}
		const write = vi.fn(async (_items: ClipboardItem[]) => undefined);
		const adopt = async (elements: readonly PptxElement[]) => ({
			elements: [...elements],
			leftOut: [],
		});
		const element = shape('a', { text: 'Hello' } as Partial<PptxElement>);
		const copy = (open: CopyDeck | undefined) =>
			writeSystemClipboard(
				{ text: 'Hello', elements: [element], deck: open },
				{ write },
				Item as unknown as Parameters<typeof writeSystemClipboard>[2],
			);
		await copy(undefined);
		await copy(deck(adopt));
		const [plain, packed] = write.mock.calls.map(([items]) => (items[0] as unknown as Item).items);
		expect(plain).not.toHaveProperty([ELEMENT_TRANSFER_FORMAT]);
		expect(await (await plain!['text/html'])?.text()).not.toContain(ELEMENT_TRANSFER_ATTRIBUTE);
		expect((await packed![ELEMENT_TRANSFER_FORMAT])?.size).toBeGreaterThan(0);
		expect(await (await packed!['text/html'])?.text()).toContain(ELEMENT_TRANSFER_ATTRIBUTE);
	});
});

describe('mayHoldElements', () => {
	it('knows the mark in the HTML, and asks nothing about other text', async () => {
		expect(await mayHoldElements(`<div ${ELEMENT_TRANSFER_ATTRIBUTE}="">`, false)).toBe(true);
		expect(await mayHoldElements('<p>Hello</p>', false)).toBe(false);
	});
});

it('hears of a copy in another window, also one from before it was open', () => {
	const channels: Channel[] = [];
	const sent: unknown[] = [];
	class Channel {
		onmessage?: (event: { data: unknown }) => void;
		closed = false;
		constructor() {
			channels.push(this);
		}
		postMessage(data: unknown): void {
			sent.push(data);
		}
		close(): void {
			this.closed = true;
		}
	}
	vi.stubGlobal('BroadcastChannel', Channel);
	const known = wereElementsCopied();
	const stop = listenForCopiedElements();
	expect(sent).toStrictEqual(known ? [] : ['asked']);
	channels[0]!.onmessage!({ data: 'copied' });
	expect(wereElementsCopied()).toBe(true);
	channels[0]!.onmessage!({ data: 'asked' });
	expect(sent.at(-1)).toBe('copied');
	stop();
	expect(channels[0]!.closed).toBe(true);
});

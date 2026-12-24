// @vitest-environment jsdom
import { PptxHandler } from 'ooxml-core/pptx';
import type { MediaPptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { insertEntryEnabled, INSERT_GROUPS } from '../render/ribbon-insert-layout';
import type { RibbonInsertState } from '../render/ribbon-insert-state';
import { createGraphicInsert } from './ribbon-graphic-insert';

class TestRecorder extends EventTarget {
	state: RecordingState = 'inactive';
	start() {
		this.state = 'recording';
	}
	stop() {
		this.state = 'inactive';
		const data = new Blob(['webm']);
		this.dispatchEvent(Object.assign(new Event('dataavailable'), { data }));
		this.dispatchEvent(new Event('stop'));
	}
}

const release = vi.fn();
const getUserMedia = vi.fn();
const decode = vi.fn();
const slide = (): PptxSlide => ({ id: 'one', rId: 'rId1', slideNumber: 1, elements: [] });

beforeEach(() => {
	getUserMedia.mockResolvedValue({ getTracks: () => [{ stop: release }] });
	// Two channels of four samples.
	decode.mockResolvedValue({
		length: 4,
		sampleRate: 24_000,
		numberOfChannels: 2,
		getChannelData: (channel: number) => new Float32Array(4).fill(channel ? 0.5 : 0),
	});
	Object.defineProperty(navigator, 'mediaDevices', { configurable: true, value: { getUserMedia } });
	vi.stubGlobal('MediaRecorder', TestRecorder);
	vi.stubGlobal(
		'OfflineAudioContext',
		class {
			decodeAudioData = decode;
		},
	);
});

afterEach(() => {
	document.body.replaceChildren();
	Reflect.deleteProperty(navigator, 'mediaDevices');
	vi.useRealTimers();
	vi.unstubAllGlobals();
	vi.resetAllMocks();
});

async function open() {
	const insert = vi.fn<(element: PptxElement) => void>();
	const deck = { slides: [slide()] };
	const state = {
		editable: true,
		getGraphicTarget: () => ({
			slides: deck.slides,
			slideIndex: 0,
			canvasSize: { width: 960, height: 540 },
			insert,
		}),
	} as unknown as RibbonInsertState;
	const host = document.body.appendChild(document.createElement('div'));
	createGraphicInsert(host, () => state)({ kind: 'workflow', value: 'recordAudio' });
	const dialog = await vi.waitFor(
		() => {
			const found = host.querySelector('office-ui-dialog');
			expect(found).not.toBeNull();
			return found!;
		},
		{ timeout: 20_000 },
	);
	const button = dialog.querySelector('button')!;
	const status = dialog.querySelector('[role="status"]')!;
	const record = async () => {
		button.click();
		await vi.waitFor(() => expect(button.textContent).toBe('pptx.record.stopAndInsert'));
	};
	return { deck, dialog, button, status, insert, record };
}

it('asks for the microphone on Record, and embeds a WAV sound that is saved', async () => {
	const ui = await open();
	expect(getUserMedia).not.toHaveBeenCalled();
	await ui.record();
	expect(getUserMedia).toHaveBeenCalledExactlyOnceWith({ audio: true });
	// Someone else in a shared session edits the slide meanwhile.
	ui.deck.slides = [{ ...ui.deck.slides[0]!, notes: 'edited' }];
	ui.button.click();
	await vi.waitFor(() => expect(ui.insert).toHaveBeenCalledOnce());
	expect(release).toHaveBeenCalledOnce();
	const element = ui.insert.mock.lastCall![0] as MediaPptxElement;
	expect(element).toMatchObject({ type: 'media', mediaType: 'audio', mediaMimeType: 'audio/wav' });

	const { handler, createSlide } = await PptxHandler.create();
	const target = createSlide('Blank').build();
	target.elements.push(element);
	const loaded = await new PptxHandler().load(await handler.save([target]));
	const saved = loaded.slides[0]!.elements.find(({ type }) => type === 'media') as MediaPptxElement;
	expect(saved.mediaPath).toMatch(/\.wav$/u);
	const bytes = Uint8Array.from(atob(element.mediaData!.split(',')[1]!), (c) => c.charCodeAt(0));
	const view = new DataView(bytes.buffer);
	// One channel, 24 kHz, the mean of both channels.
	expect([view.getUint16(22, true), view.getUint32(24, true), bytes.length]).toEqual([
		1, 24_000, 52,
	]);
	expect(view.getInt16(44, true)).toBe(Math.round(0.25 * 0x7fff));
});

it('discards the recording and turns the microphone off when the dialog is closed', async () => {
	const ui = await open();
	await ui.record();
	ui.dialog.close();
	expect(release).toHaveBeenCalledOnce();
	expect(decode).not.toHaveBeenCalled();
	expect(ui.insert).not.toHaveBeenCalled();
});

it('says why it failed and can record again', async () => {
	const ui = await open();
	getUserMedia.mockRejectedValueOnce(new DOMException('no', 'NotAllowedError'));
	ui.button.click();
	await vi.waitFor(() => expect(ui.status.textContent).toBe('pptx.record.microphoneFailed'));
	decode.mockRejectedValueOnce(new Error('unreadable'));
	await ui.record();
	ui.button.click();
	await vi.waitFor(() => expect(ui.status.textContent).toBe('pptx.record.audioFailed'));
	expect(ui.button.disabled).toBe(false);
	await ui.record();
	ui.button.click();
	await vi.waitFor(() => expect(ui.insert).toHaveBeenCalledOnce());
});

it('stops by itself at the limit', async () => {
	const ui = await open();
	vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
	ui.button.click();
	await vi.advanceTimersByTimeAsync(9 * 60_000);
	expect(ui.button.textContent).toBe('pptx.record.stopAndInsert');
	expect(ui.button.disabled).toBe(false);
	await vi.advanceTimersByTimeAsync(60_000);
	expect(release).toHaveBeenCalledOnce();
	vi.useRealTimers();
	await vi.waitFor(() => expect(ui.insert).toHaveBeenCalledOnce());
});

it('is offered only where the browser can record', () => {
	const entry = INSERT_GROUPS.flatMap((group) => group.items)
		.flatMap((item) => item.menu ?? [])
		.find(({ id }) => id === 'recordAudio')!;
	const state = {
		editable: true,
		getGraphicTarget: () => ({ slides: [slide()], slideIndex: 0 }),
	} as unknown as RibbonInsertState;
	expect(insertEntryEnabled(state, entry)).toBe(true);
	vi.stubGlobal('MediaRecorder', undefined);
	expect(insertEntryEnabled(state, entry)).toBe(false);
});

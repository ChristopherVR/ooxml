// @vitest-environment jsdom
import { afterEach, beforeAll, expect, it, vi } from 'vitest';
import type { MediaPptxElement } from 'ooxml-core/pptx';
import './contextual-ribbon-controls';
import { registerPptxWebControls } from './index';

beforeAll(registerPptxWebControls);
afterEach(() => document.body.replaceChildren());

const video: MediaPptxElement = {
	id: 'video',
	type: 'media',
	mediaType: 'video',
	x: 0,
	y: 0,
	width: 160,
	height: 90,
	mediaPath: 'ppt/media/clip.mp4',
	volume: 0.8,
};

it('edits the selected clip and gates unsupported options', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	const patch = vi.fn();
	strip.group = 'playback.options';
	strip.state = { element: video, editable: true, translate: (key) => key, patch };
	document.body.append(strip);
	const volume = await vi.waitFor(() => {
		const input = strip.querySelector<HTMLElementTagNameMap['pptx-ui-select']>(
			'[data-ribbon-control="playback.options.volume"] pptx-ui-select',
		);
		expect(input?.value).toBe('high');
		return input!;
	});
	volume.value = 'medium';
	volume.dispatchEvent(new Event('change'));
	expect(patch).toHaveBeenCalledWith('video', { volume: 0.5, muted: false });
	volume.value = 'low';
	volume.dispatchEvent(new Event('change'));
	expect(patch).toHaveBeenCalledWith('video', { volume: 0.33, muted: false });
	volume.value = 'mute';
	volume.dispatchEvent(new Event('change'));
	expect(patch).toHaveBeenCalledWith('video', { muted: true });
	expect(
		strip
			.querySelector('[data-ribbon-control="playback.options.across"]')
			?.hasAttribute('disabled'),
	).toBe(true);
	const start = strip.querySelector<HTMLElementTagNameMap['pptx-ui-select']>(
		'[data-ribbon-control="playback.options.start"] pptx-ui-select',
	)!;
	start.value = 'sequence';
	start.dispatchEvent(new Event('change'));
	expect(patch).toHaveBeenCalledWith('video', {
		startMode: 'sequence',
		autoPlay: false,
	});
	strip.state = { ...strip.state, editable: false };
	expect(volume.disabled).toBe(true);
});

it.each(['audio', 'video'] as const)(
	'edits %s dimensions using the same ribbon fields',
	async (mediaType) => {
		const strip = document.createElement('pptx-ui-contextual-ribbon');
		const patch = vi.fn();
		strip.group = `${mediaType}Format.size`;
		strip.state = {
			element: { ...video, mediaType },
			editable: true,
			translate: (key) => key,
			patch,
		};
		document.body.append(strip);
		const dimensions = await vi.waitFor(() => {
			const fields = [
				...strip.querySelectorAll<HTMLInputElement>('.contextual-number input[type="number"]'),
			];
			expect(fields.map((field) => field.value)).toEqual(['160', '90']);
			return fields;
		});
		for (const [index, dimension] of (['width', 'height'] as const).entries()) {
			const field = dimensions[index]!;
			field.value = '120';
			field.dispatchEvent(new Event('change'));
			expect(patch).toHaveBeenCalledWith(video.id, { [dimension]: 120 });
		}
	},
);

it('explains why trim and fade are unavailable for media outside a picture', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	strip.group = 'playback.editing';
	strip.state = {
		element: { ...video, rawXml: { 'p:nvGraphicFramePr': {} } },
		editable: true,
		translate: (key) => key,
		patch: vi.fn(),
	};
	document.body.append(strip);
	await vi.waitFor(() => {
		const trim = strip.querySelector('[data-ribbon-control="playback.editing.trim"]');
		const fade = strip.querySelector<HTMLInputElement>(
			'[data-ribbon-control="playback.editing.fadeIn"] input',
		);
		expect(trim?.hasAttribute('disabled')).toBe(true);
		expect(fade?.disabled).toBe(true);
		expect(trim?.shadowRoot?.querySelector('button')?.getAttribute('aria-description')).toBe(
			'This command requires embedded media in a picture.',
		);
		expect(fade?.getAttribute('aria-description')).toBe(trim?.getAttribute('title'));
		expect(trim?.getAttribute('title')).toBe('This command requires embedded media in a picture.');
		expect(fade?.parentElement?.title).toBe(trim?.getAttribute('title'));
	});
});

it('shows disabled shape commands when the SmartArt data part is missing', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	strip.group = 'smartArtFormat.shapes';
	strip.state = {
		element: { id: 'diagram', type: 'smartArt', x: 0, y: 0, width: 160, height: 90 },
		editable: true,
		translate: (key) => key,
		patch: vi.fn(),
	};
	document.body.append(strip);
	await vi.waitFor(() => {
		const larger = strip.querySelector('[data-ribbon-control="smartArtFormat.shapes.larger"]');
		expect(larger?.hasAttribute('disabled')).toBe(true);
		expect(larger?.getAttribute('title')).toBe('The selected node has no editable drawing shape.');
	});
});

it('adds a bookmark when randomUUID is unavailable', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	const patch = vi.fn();
	strip.group = 'playback.bookmarks';
	strip.state = { element: video, editable: true, translate: (key) => key, patch };
	const player = document.createElement('video');
	player.dataset.elementId = video.id;
	player.dataset.pptxElement = 'true';
	player.currentTime = 1.25;
	document.body.append(strip, player);
	const command = await vi.waitFor(() => {
		const button = strip.querySelector('[data-ribbon-control="playback.bookmarks.add"]');
		expect(button).not.toBeNull();
		return button!;
	});
	const randomUUID = vi.spyOn(crypto, 'randomUUID').mockImplementation(() => {
		throw new Error('randomUUID is unavailable');
	});
	try {
		command.dispatchEvent(new CustomEvent('command-request'));
		expect(randomUUID).not.toHaveBeenCalled();
		expect(patch).toHaveBeenCalledWith('video', {
			bookmarks: [{ id: expect.any(String), time: 1.25, label: 'Bookmark 1' }],
		});
	} finally {
		randomUUID.mockRestore();
	}
});

async function mountShapeSize(
	options: {
		editable?: boolean;
		noResize?: boolean;
		noChangeAspect?: boolean;
		selectedIds?: string[];
		type?: 'shape' | 'text';
	} = {},
) {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	const patch = vi.fn();
	strip.group = 'shapeFormat.size';
	strip.state = {
		element: {
			...video,
			id: 'shape',
			type: options.type ?? 'shape',
			locks: {
				noResize: options.noResize ?? false,
				noChangeAspect: options.noChangeAspect ?? false,
			},
		},
		editable: options.editable ?? true,
		selectedIds: options.selectedIds,
		translate: (key) => key,
		patch,
	};
	document.body.append(strip);
	const fields = await vi.waitFor(() => {
		const fields = [
			...strip.querySelectorAll<HTMLInputElement>('.contextual-number input[type="number"]'),
		];
		expect(fields).toHaveLength(2);
		return fields;
	});
	return { height: fields[0]!, width: fields[1]!, patch };
}

function inputDimension(field: HTMLInputElement, value: string) {
	field.value = value;
	field.dispatchEvent(new Event('change'));
}

it.each(['shape', 'text'] as const)(
	'edits the selected %s dimensions independently',
	async (type) => {
		const { height, width, patch } = await mountShapeSize({ type });
		expect(height.value).toBe('90');
		expect(width.value).toBe('160');
		inputDimension(height, '120.5');
		inputDimension(width, '200');
		expect(patch.mock.calls).toEqual([
			['shape', { height: 120.5 }],
			['shape', { width: 200 }],
		]);
		inputDimension(height, '0');
		inputDimension(width, '');
		expect(patch).toHaveBeenCalledTimes(2);
	},
);

it('accepts a binding’s primary-only selection with an empty ID list', async () => {
	const { width, patch } = await mountShapeSize({ selectedIds: [] });
	expect(width.disabled).toBe(false);
	inputDimension(width, '280');
	expect(patch).toHaveBeenCalledWith('shape', { width: 280 });
});

it('preserves an authored aspect lock from either field', async () => {
	const { height, width, patch } = await mountShapeSize({ noChangeAspect: true });
	inputDimension(height, '180');
	inputDimension(width, '80');
	expect(patch.mock.calls).toEqual([
		['shape', { height: 180, width: 320 }],
		['shape', { width: 80, height: 45 }],
	]);
});

it.each([
	{ noResize: true },
	{ editable: false },
	{ selectedIds: ['shape', 'second'] },
	{ selectedIds: ['stale'] },
])('refuses a dimension edit when the selection is not resizable: %j', async (options) => {
	const { width, height, patch } = await mountShapeSize(options);
	expect(width.disabled).toBe(true);
	expect(height.disabled).toBe(true);
	inputDimension(width, '320');
	inputDimension(height, '180');
	expect(patch).not.toHaveBeenCalled();
});

it('opens the shape description without editing it and disables ambiguous or read-only selections', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	const altText = vi.fn();
	const patch = vi.fn();
	const element = { id: 'outline', type: 'shape', x: 0, y: 0, width: 160, height: 90 } as const;
	const state = { element, editable: true, translate: (key: string) => key, altText, patch };
	strip.group = 'shapeFormat.accessibility';
	strip.state = { ...state, selectedIds: [] };
	document.body.append(strip);
	const button = await vi.waitFor(() => {
		const command = strip.querySelector(
			'[data-ribbon-control="shapeFormat.accessibility.altText"]',
		);
		const rendered = command?.shadowRoot?.querySelector('button');
		if (!rendered) throw new Error('Alt Text command not rendered.');
		return rendered;
	});
	expect(button.disabled).toBe(false);
	button.click();
	expect(altText).toHaveBeenCalledExactlyOnceWith('altText');
	expect(patch).not.toHaveBeenCalled();

	for (const override of [
		{ selectedIds: ['outline', 'second'] },
		{ selectedIds: ['stale'] },
		{ editable: false },
		{ altText: undefined },
	]) {
		strip.state = { ...state, ...override };
		await vi.waitFor(() => expect(button.disabled).toBe(true));
		button.click();
	}
	expect(altText).toHaveBeenCalledTimes(1);
});

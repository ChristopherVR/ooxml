// @vitest-environment jsdom
import { afterEach, beforeAll, expect, it, vi } from 'vitest';
import type { MediaPptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import './contextual-ribbon-controls';
import { registerPptxWebControls } from './index';
import { trackSmartArtCanvasSelection } from './smartart-canvas-selection';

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
			const field = dimensions.at(index)!;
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

it('changes the shapes of a diagram that has no drawing yet', async () => {
	const nodes = [
		{ id: 'a', text: 'Alpha' },
		{ id: 'b', text: 'Beta' },
	];
	const editor = document.createElement('div');
	editor.setAttribute('data-pptx-editor-chrome', '');
	editor.innerHTML =
		'<div data-pptx-viewport><div data-pptx-element="true" data-element-id="diagram">' +
		'<span data-smartart-node-id="a"></span></div></div>';
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	strip.group = 'smartArtFormat.shapes';
	const patch = vi.fn();
	const element = {
		id: 'diagram',
		type: 'smartArt' as const,
		x: 0,
		y: 0,
		width: 400,
		height: 200,
		smartArtData: { nodes },
	};
	strip.state = { element, editable: true, translate: (key) => key, patch };
	editor.append(strip);
	document.body.append(editor);
	const tracking = new AbortController();
	trackSmartArtCanvasSelection(strip, tracking.signal);
	await vi.waitFor(() => expect(strip.querySelector('[data-ribbon-control]')).not.toBeNull());
	editor
		.querySelector('span')!
		.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, button: 0 }));
	const larger = await vi.waitFor(() => {
		const control = strip.querySelector<HTMLElement>(
			'[data-ribbon-control="smartArtFormat.shapes.larger"]',
		)!;
		expect(control.hasAttribute('disabled')).toBe(false);
		return control;
	});
	larger.shadowRoot!.querySelector('button')!.click();
	const data = patch.mock.calls[0]?.[1].smartArtData;
	expect(data.drawingDirty).toBe(true);
	const [first, second] = data.drawingShapes;
	expect(first.width).toBeCloseTo(second.width * 1.15, 3);
	tracking.abort();
	editor.remove();
});

it('enables SmartArt Format shape styles even when cached drawingShapes are absent', async () => {
	const { smartArtStyleContext, smartArtStylePick } =
		await import('../render/ribbon-galleries/smartart-format-gallery');
	const { buildRibbonGallery } = await import('../render/ribbon-galleries/gallery-registry');
	const node = { id: 'n1', text: 'Alpha' };
	const ctx = smartArtStyleContext(node, undefined, undefined);
	const descriptor = buildRibbonGallery('shapeStyles', ctx);
	expect(descriptor.disabled).toBe(false);
	const firstId = descriptor.sections[0]?.items[0]?.id;
	expect(firstId).toBeTruthy();
	const picked = smartArtStylePick('shapeStyles', firstId!, ctx);
	expect(picked).toBeDefined();
	expect(picked?.style).toBeDefined();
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

it('shows mixed dimensions as blank and changes only the current slide in one transaction', async () => {
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	strip.group = 'shapeFormat.size';
	const first: PptxElement = { id: 'a', type: 'shape', x: 42, y: 50, width: 100, height: 80 };
	const second: PptxElement = {
		...first,
		id: 'b',
		x: 200,
		width: 160,
		locks: { noChangeAspect: true },
	};
	const slides: PptxSlide[] = ['old', 'active'].map((id, i) => ({
		id,
		rId: id,
		slideNumber: i + 1,
		elements: [first, second],
	}));
	const patch = vi.fn();
	const updateSlides = vi.fn<(fn: (s: PptxSlide[]) => PptxSlide[]) => void>();
	strip.state = {
		element: first,
		selectedIds: ['a', 'b'],
		slideIndex: 1,
		slides,
		editable: true,
		translate: (key) => key,
		patch,
		updateSlides,
	};
	document.body.append(strip);
	await vi.waitFor(() => expect(strip.querySelectorAll('input')).toHaveLength(2));
	const [height, width] = strip.querySelectorAll('input');
	expect(height!.value).toBe('80');
	expect(width!.value).toBe('');
	inputDimension(height!, '80');
	inputDimension(width!, '');
	expect(updateSlides).not.toHaveBeenCalled();
	inputDimension(width!, '240');
	expect(patch).not.toHaveBeenCalled();
	expect(updateSlides).toHaveBeenCalledOnce();
	const commit = updateSlides.mock.calls[0]![0];
	const resized = commit(slides);
	expect(resized[0]).toBe(slides[0]);
	expect(resized[1]?.elements).toEqual([
		{ ...first, width: 240 },
		{ ...second, width: 240, height: 120 },
	]);
	const locked = [
		slides[0]!,
		{ ...slides[1]!, elements: [first, { ...second, locks: { noResize: true } }] },
	];
	expect(commit(locked)).toBe(locked);
	const moved = slides.toReversed();
	expect(commit(moved)).toBe(moved);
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

it('sizes a table from Table Layout, scaling its rows, and locks its ratio', async () => {
	const patch = vi.fn();
	const strip = document.createElement('pptx-ui-contextual-ribbon');
	strip.group = 'tableLayout.tableSize';
	strip.state = {
		element: {
			id: 't',
			type: 'table',
			x: 0,
			y: 0,
			width: 200,
			height: 80,
			tableData: {
				columnWidths: [1],
				rows: [
					{ height: 20, cells: [] },
					{ height: 60, cells: [] },
				],
			},
		},
		editable: true,
		translate: (key) => key,
		patch,
	};
	document.body.append(strip);
	const [height, width] = await vi.waitFor(() => {
		const fields = [...strip.querySelectorAll<HTMLInputElement>('input[type="number"]')];
		expect(fields).toHaveLength(2);
		return fields as [HTMLInputElement, HTMLInputElement];
	});
	inputDimension(height, '160');
	expect(patch).toHaveBeenLastCalledWith('t', {
		width: 200,
		height: 160,
		tableData: {
			columnWidths: [1],
			rows: [
				{ height: 40, cells: [] },
				{ height: 120, cells: [] },
			],
		},
	});
	inputDimension(width, '300');
	expect(patch.mock.lastCall![1]).toMatchObject({ width: 300, height: 80 });
	strip
		.querySelector('pptx-ui-ribbon-toggle')!
		.dispatchEvent(new CustomEvent('toggle-request', { detail: { checked: true } }));
	expect(patch).toHaveBeenLastCalledWith('t', { locks: { noChangeAspect: true } });
});

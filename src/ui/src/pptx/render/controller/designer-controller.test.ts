// @vitest-environment happy-dom
import type { DesignerOptions } from 'ooxml-core/pptx/designer';
import { afterEach, expect, it, vi } from 'vitest';

import { BODY_SLOT_ATTRIBUTE } from '../editor-chrome/chrome-state';
import {
	createDesignerController,
	type DesignerController,
	type DesignerHost,
} from './designer-controller';

let controller: DesignerController | undefined;
const root = document.createElement('div');
afterEach(() => {
	controller?.dispose();
	root.remove();
});

function create(
	options: DesignerOptions = {},
	canEdit = true,
	formatPane?: DesignerHost['formatPane'],
) {
	document.body.append(root);
	const view = vi.fn(() => ({
		slide: undefined,
		templates: undefined,
		slideCount: 0,
		canvasSize: { width: 1280, height: 720 },
		themeColorMap: undefined,
		canEdit,
		isShared: false,
	}));
	controller = createDesignerController({
		root: () => root,
		view,
		options: () => options,
		locale: () => 'en',
		translate: (key) => key,
		apply: vi.fn(),
		...(formatPane && { formatPane }),
	});
	return { controller, view };
}
const pane = () => root.querySelector('pptx-ui-designer-pane');

it('opens and closes the pane and tells the ribbon', async () => {
	const { controller } = create();
	const heard = vi.fn();
	controller.subscribe(heard);
	controller.toggle();
	expect(controller.getSnapshot().isOpen).toBe(true);
	await vi.waitFor(() => expect(pane()).not.toBeNull(), 5_000);
	controller.toggle();
	expect(controller.getSnapshot().isOpen).toBe(false);
	expect(pane()).toBeNull();
	expect(heard).toHaveBeenCalledTimes(2);
});

it('closes the Format pane while it is open, and gives it back unless another pane took over', async () => {
	document.body.append(root);
	const body = root.appendChild(document.createElement('div'));
	body.setAttribute('data-pptx-chrome', 'body');
	let isFormatOpen = true;
	const { controller } = create({}, true, {
		isOpen: () => isFormatOpen,
		setOpen: (isOpen) => (isFormatOpen = isOpen),
	});
	controller.toggle();
	await vi.waitFor(() => expect(isFormatOpen).toBe(false), 5_000);
	controller.toggle();
	expect(isFormatOpen).toBe(true);

	controller.toggle();
	await vi.waitFor(() => expect(isFormatOpen).toBe(false), 5_000);
	const other = document.createElement('div');
	other.setAttribute(BODY_SLOT_ATTRIBUTE, 'pane');
	body.append(other);
	await vi.waitFor(() => expect(controller.getSnapshot().isOpen).toBe(false));
	expect(isFormatOpen).toBe(false);

	// A command that opens the Format pane closes Designer.
	isFormatOpen = true;
	controller.toggle();
	await vi.waitFor(() => expect(isFormatOpen).toBe(false), 5_000);
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(true);
	isFormatOpen = true;
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(false);
	expect(isFormatOpen).toBe(true);
	body.remove();
});

it('does not open for a read-only deck or when the host turned it off', () => {
	create({}, false).controller.toggle();
	expect(controller!.getSnapshot().isOpen).toBe(false);
	create({ enabled: false }).controller.toggle();
	expect(controller!.getSnapshot().isOpen).toBe(false);
});

it('closes when the host turns it off, and reads the slide only while it is open', async () => {
	const options: DesignerOptions = {};
	const { controller, view } = create(options);
	controller.sync();
	expect(view).not.toHaveBeenCalled();
	controller.toggle();
	view.mockClear();
	// Also while the pane still loads: the effects of a binding track what they read.
	controller.sync();
	expect(view).toHaveBeenCalled();
	await vi.waitFor(() => expect(pane()).not.toBeNull(), 5_000);
	options.enabled = false;
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(false);
	expect(pane()).toBeNull();
});

it('stays closed when it is closed before it has loaded', async () => {
	const { controller } = create();
	controller.toggle();
	controller.close();
	await new Promise((resolve) => setTimeout(resolve, 50));
	expect(pane()).toBeNull();
});

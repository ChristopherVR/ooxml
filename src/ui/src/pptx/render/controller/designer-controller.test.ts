// @vitest-environment happy-dom
import type { DesignerOptions } from 'ooxml-core/pptx/designer';
import { afterEach, expect, it, vi } from 'vitest';

import { createDesignerController, type DesignerController } from './designer-controller';

let controller: DesignerController | undefined;
const root = document.createElement('div');
afterEach(() => {
	controller?.dispose();
	root.remove();
});

function create(options: DesignerOptions = {}, canEdit = true) {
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

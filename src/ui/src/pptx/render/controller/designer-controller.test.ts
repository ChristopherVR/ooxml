// @vitest-environment happy-dom
import type { DesignerOptions } from 'ooxml-core/pptx/designer';
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { BODY_SLOT_ATTRIBUTE } from '../editor-chrome/chrome-state';
import {
	createDesignerController,
	type DesignerController,
	type DesignerHost,
} from './designer-controller';

// The pane's code loads with its first opening, which takes a busy computer longer than a test waits.
beforeAll(() => import('../../designer/designer-session'), 60_000);

let controller: DesignerController | undefined;
const root = document.createElement('div');
afterEach(() => {
	controller?.dispose();
	root.remove();
});

function create(options: DesignerOptions = {}, canEdit = true, panes?: DesignerHost['panes']) {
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
		...(panes && { panes }),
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

it('closes the other panes while it is open, and gives them back unless one took over', async () => {
	document.body.append(root);
	const body = root.appendChild(document.createElement('div'));
	body.setAttribute('data-pptx-chrome', 'body');
	const open = { format: true, comments: true, selection: false };
	const names = ['format', 'comments', 'selection'] as const;
	const { controller } = create(
		{},
		true,
		names.map((name) => ({
			isOpen: () => open[name],
			setOpen: (isOpen: boolean) => {
				open[name] = isOpen;
				controller.sync();
			},
		})),
	);
	const isOver = () =>
		vi.waitFor(() => expect(open).toEqual({ format: false, comments: false, selection: false }), {
			timeout: 5_000,
		});
	controller.toggle();
	await isOver();
	expect(controller.getSnapshot().isOpen).toBe(true);
	controller.toggle();
	expect(open).toEqual({ format: true, comments: true, selection: false });

	controller.toggle();
	await isOver();
	const other = document.createElement('div');
	other.setAttribute(BODY_SLOT_ATTRIBUTE, 'pane');
	body.append(other);
	await vi.waitFor(() => expect(controller.getSnapshot().isOpen).toBe(false));
	expect(open.format).toBe(false);

	// A command that opens one of them closes Designer.
	for (const name of names) {
		controller.toggle();
		await vi.waitFor(() => expect(pane()).not.toBeNull(), 5_000);
		open[name] = true;
		controller.sync();
		expect(controller.getSnapshot().isOpen).toBe(false);
		expect(open).toEqual({ format: false, comments: false, selection: false, [name]: true });
		open[name] = false;
	}
	body.remove();
});

it('waits for a pane that tells only after a render that it is closed', async () => {
	let isTold = true;
	let isClosing = false;
	const { controller } = create({}, true, [
		{ isOpen: () => isTold, setOpen: (isOpen) => (isClosing = !isOpen) },
	]);
	controller.toggle();
	await vi.waitFor(() => expect(isClosing).toBe(true), 5_000);
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(true);
	isTold = false;
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(true);
	isTold = true;
	controller.sync();
	expect(controller.getSnapshot().isOpen).toBe(false);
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

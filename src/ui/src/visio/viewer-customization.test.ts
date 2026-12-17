import { afterEach, describe, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { mountViewer } from './binding';
import type { VisioCustomization } from './index';
import { emitRibbonAction } from './ribbon-action';
import { ViewerClipboard } from './viewer-clipboard';
import { resolveVisioCustomization, visioActionBlocked } from './viewer-customization';
import type { CloudFileProvider } from 'ooxml-core/embedding';

const provider: CloudFileProvider = {
	id: 'onedrive',
	label: 'OneDrive',
	account: () => null,
	signIn: async () => ({ name: 'Ada' }),
	list: async () => ({ entries: [] }),
	open: async () => {
		throw new Error('not used');
	},
};

afterEach(() => document.body.replaceChildren());

function mount(customization?: VisioCustomization) {
	const host = document.createElement('div');
	document.body.append(host);
	const viewer = mountViewer(host, {
		document: structuredClone(demoDocument),
		...(customization ? { customization } : {}),
	});
	return { viewer, root: viewer.element.shadowRoot! };
}
type Backstage = HTMLElement & { items: readonly { id: string; label: string; group?: string }[] };
const backstage = (root: ShadowRoot) => root.querySelector('office-ui-backstage') as Backstage;
const navIds = (root: ShadowRoot) => backstage(root).items.map((item) => item.id);

describe('<visio-viewer> customization', () => {
	it('resolves capabilities and refuses the actions they govern', () => {
		const resolved = resolveVisioCustomization({ capabilities: { copy: false, find: false } });
		expect(visioActionBlocked(resolved, { type: 'clipboard', operation: 'copy' })).toBe(true);
		expect(visioActionBlocked(resolved, { type: 'clipboard', operation: 'paste' })).toBe(false);
		expect(visioActionBlocked(resolved, { type: 'search' })).toBe(true);
		expect(visioActionBlocked(resolved, { type: 'grid' })).toBe(false);
		expect(resolved.commands.has('ctx-copy')).toBe(true);
	});

	it('hides governed commands and shows them again when the capability is removed', () => {
		const { viewer, root } = mount({ capabilities: { copy: false, comment: false } });
		const cut = root.querySelector<HTMLElement>('[command="cut"]')!;
		const comment = root.querySelector<HTMLElement>('[command="ctx-comment"]')!;
		expect(cut.hidden).toBe(true);
		expect(comment.hidden).toBe(true);
		expect(root.querySelector<HTMLElement>('[command="paste"]')?.hidden ?? false).toBe(false);
		viewer.update({ customization: null });
		expect(cut.hidden).toBe(false);
		expect(comment.hidden).toBe(false);
		viewer.destroy();
	});

	it('refuses the element copy and cut API with copy off', async () => {
		const run = vi.spyOn(ViewerClipboard.prototype, 'run').mockResolvedValue(undefined);
		const { viewer } = mount({ capabilities: { copy: false } });
		try {
			await viewer.element.copySelection();
			await viewer.element.cutSelection();
			expect(run).not.toHaveBeenCalled();
			await viewer.element.pasteSelection();
			expect(run).toHaveBeenCalledExactlyOnceWith('paste');
		} finally {
			run.mockRestore();
			viewer.destroy();
		}
	});

	it('refuses copy and cut from document fields with copy off, not from search boxes', () => {
		const { viewer, root } = mount({ capabilities: { copy: false } });
		const field = document.createElement('textarea');
		const search = Object.assign(document.createElement('input'), { type: 'search' });
		root.append(field, search);
		const fire = (target: Element, type: string) => {
			const event = new Event(type, { bubbles: true, cancelable: true, composed: true });
			target.dispatchEvent(event);
			return event.defaultPrevented;
		};
		expect(fire(field, 'copy')).toBe(true);
		expect(fire(field, 'cut')).toBe(true);
		expect(fire(field, 'paste')).toBe(false);
		expect(fire(search, 'copy')).toBe(false);
		viewer.update({ customization: null });
		expect(fire(field, 'copy')).toBe(false);
		viewer.destroy();
	});

	it('refuses a drag of selected text with copy off and keeps the viewer drags', () => {
		const { viewer, root } = mount({ capabilities: { copy: false } });
		const drag = (types: Record<string, string>) => {
			const data = new Map(Object.entries(types));
			const event = new Event('dragstart', { bubbles: true, cancelable: true, composed: true });
			Object.defineProperty(event, 'dataTransfer', {
				value: {
					get types() {
						return [...data.keys()];
					},
					clearData: (type: string) => data.delete(type),
				},
			});
			root.querySelector('.viewport, main, div')!.dispatchEvent(event);
			return { prevented: event.defaultPrevented, data };
		};
		expect(drag({ 'text/plain': 'Shape text' }).prevented).toBe(true);
		const own = drag({
			'application/x-visio-viewer-master': 'Rectangle',
			'text/plain': 'Rectangle',
		});
		expect(own.prevented).toBe(false);
		expect([...own.data.keys()]).toEqual(['application/x-visio-viewer-master']);
		viewer.update({ customization: null });
		expect(drag({ 'text/plain': 'Shape text' }).prevented).toBe(false);
		viewer.destroy();
	});

	it('refuses the Shape Reports Copy and Export CSV commands themselves', async () => {
		const writeText = vi.fn(async () => undefined);
		Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText } });
		const create = vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:report');
		const { viewer, root } = mount({ capabilities: { copy: false, export: false } });
		try {
			const dialog = root.querySelector<HTMLElement & { open: boolean }>('.shape-report-dialog')!;
			emitRibbonAction(dialog, { type: 'review', command: 'shape-reports' });
			expect(dialog.open).toBe(true);
			for (const command of ['shape-report-copy', 'shape-report-export-csv']) {
				const button = root.querySelector(`[command="${command}"]`)!;
				expect((button as HTMLElement).hidden).toBe(true);
				button.dispatchEvent(new CustomEvent('office-command', { bubbles: true }));
			}
			await Promise.resolve();
			expect(writeText).not.toHaveBeenCalled();
			expect(create).not.toHaveBeenCalled();
		} finally {
			create.mockRestore();
			Reflect.deleteProperty(navigator, 'clipboard');
			viewer.destroy();
		}
	});

	it('edit: false overrides canEdit until it is removed', () => {
		const { viewer } = mount({ capabilities: { edit: false } });
		expect(viewer.element.canEdit).toBe(false);
		viewer.update({ canEdit: true });
		expect(viewer.element.canEdit).toBe(false);
		viewer.update({ customization: {} });
		expect(viewer.element.canEdit).toBe(true);
		viewer.destroy();
	});

	it('shows Account only when there are storage providers, as in Word and Excel', () => {
		const { viewer, root } = mount();
		expect(navIds(root)).not.toContain('account');
		viewer.update({ fileProviders: [provider] });
		expect(navIds(root)).toContain('account');
		viewer.update({ fileProviders: [] });
		expect(navIds(root)).not.toContain('account');
		viewer.destroy();
	});

	it('removes the File tab pages of disabled capabilities', () => {
		const { viewer, root } = mount({
			capabilities: { open: false, save: false, print: false, share: false, settings: false },
		});
		expect(navIds(root)).toEqual(['info', 'export', 'close', 'feedback']);
		viewer.update({ customization: null });
		expect(navIds(root)).toContain('print');
		viewer.destroy();
	});

	it('adds host File tab pages, mounts them on show and tears them down', () => {
		const destroy = vi.fn();
		const render = vi.fn((container: HTMLElement, context: { pageCount: number }) => {
			container.textContent = `${context.pageCount} pages`;
			return { destroy };
		});
		const { viewer, root } = mount({
			backstage: {
				extraPages: [
					{ id: 'about', label: 'About', group: 'footer', render: 'acme-about' },
					{ id: 'policies', label: 'Policies', render },
				],
			},
		});
		const ids = navIds(root);
		expect(ids.indexOf('host.policies')).toBe(ids.indexOf('close') + 1);
		expect(ids.at(-1)).toBe('host.about');
		backstage(root).dispatchEvent(
			new CustomEvent('office-backstage-select', {
				detail: { id: 'host.policies' },
				cancelable: true,
			}),
		);
		const page = backstage(root).querySelector('[data-backstage-page="host.policies"]')!;
		expect(page.textContent).toBe(`${demoDocument.pages.length} pages`);
		viewer.update({ customization: null });
		expect(destroy).toHaveBeenCalledTimes(1);
		expect(navIds(root)).not.toContain('host.policies');
		viewer.destroy();
	});

	it('adds host commands to the shape and page menus and runs them with the selection', () => {
		const onSelect = vi.fn();
		const { viewer, root } = mount({
			contextMenu: {
				extraCommands: [
					{ id: 'send', label: 'Send to chat', onSelect },
					{ id: 'shape-only', label: 'Shape only', when: (c) => c.target === 'shape', onSelect },
				],
			},
		});
		const shape = root.querySelector<SVGGElement>('svg.paper [data-shape-id="s1"]')!;
		shape.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 30, clientY: 40 }));
		const menu = root.querySelector<HTMLElement>('[data-context-menu="shape"]')!;
		const first = menu.firstElementChild!;
		expect(first.getAttribute('command')).toBe('host:send');
		expect(menu.querySelector('[command="host:shape-only"]')).not.toBeNull();
		first.shadowRoot!.querySelector('button')!.click();
		expect(onSelect).toHaveBeenCalledWith(
			expect.objectContaining({
				target: 'shape',
				pageIndex: 0,
				shapes: [expect.objectContaining({ id: 's1' })],
			}),
		);
		root
			.querySelector('.viewport')!
			.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 5, clientY: 5 }));
		const page = root.querySelector<HTMLElement>('[data-context-menu="page"]')!;
		expect(page.querySelector('[command="host:send"]')).not.toBeNull();
		expect(page.querySelector('[command="host:shape-only"]')).toBeNull();
		viewer.destroy();
	});
});

describe('<visio-viewer> customization menus and Quick Access', () => {
	it('tidies the shape menu separators around hidden entries', () => {
		const { viewer, root } = mount({ capabilities: { copy: false, comment: false } });
		const shape = root.querySelector<SVGGElement>('svg.paper [data-shape-id="s1"]')!;
		shape.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, clientX: 30, clientY: 40 }));
		const menu = root.querySelector<HTMLElement>('[data-context-menu="shape"]')!;
		const shown = [...menu.children].filter((node) => !(node as HTMLElement).hidden);
		const separator = (node: Element | undefined) => node?.localName === 'office-ui-menu-separator';
		expect(separator(shown[0])).toBe(false);
		expect(separator(shown.at(-1))).toBe(false);
		expect(shown.some((node, i) => separator(node) && separator(shown[i + 1]))).toBe(false);
		viewer.destroy();
	});

	it('drops Quick Access Save when save is off', () => {
		const { viewer, root } = mount({ capabilities: { save: false } });
		const bar = root.querySelector('office-ui-title-bar') as HTMLElement & {
			state: { quickAccess: { items: { id: string }[] } };
		};
		expect(bar.state.quickAccess.items.map((item) => item.id)).toEqual(['undo', 'redo']);
		viewer.update({ customization: null });
		expect(bar.state.quickAccess.items.map((item) => item.id)).toContain('save');
		viewer.destroy();
	});
});

describe('<visio-viewer> shape reports and the capabilities', () => {
	it('drops Export CSV with export and Copy with copy, and shows them again after', () => {
		const { viewer, root } = mount();
		const button = (command: string) =>
			root.querySelector<HTMLElement>(`.shape-report-dialog [command="${command}"]`)!;
		expect(button('shape-report-export-csv').hidden).toBe(false);
		viewer.element.customization = { capabilities: { export: false, copy: false } };
		expect(button('shape-report-export-csv').hidden).toBe(true);
		expect(button('shape-report-copy').hidden).toBe(true);
		expect(button('shape-report-close').hidden).toBe(false);
		viewer.element.customization = null;
		expect(button('shape-report-export-csv').hidden).toBe(false);
		expect(button('shape-report-copy').hidden).toBe(false);
		viewer.destroy();
	});
});

describe('<visio-viewer> customization and the other read-only locks', () => {
	it('a customization or canEdit never lifts a viewer role, and leaving keeps edit: false', () => {
		const { viewer } = mount();
		const element = viewer.element;
		// What sharing does while the role is `viewer` (viewer-share.ts).
		element.controller.setRoleReadOnly(true);
		element.customization = { capabilities: { print: false } };
		element.customization = null;
		element.canEdit = true;
		expect(element.canEdit).toBe(false);
		element.customization = { capabilities: { edit: false } };
		// Leaving the room.
		element.controller.setRoleReadOnly(false);
		expect(element.canEdit).toBe(false);
		element.readOnly = false;
		element.canEdit = true;
		expect(element.canEdit).toBe(false);
		element.customization = null;
		expect(element.canEdit).toBe(true);
		viewer.destroy();
	});
});

describe('<visio-viewer> customization after the ribbon is built', () => {
	it('keeps capability-hidden commands out of Tell me, and brings them back', () => {
		const { viewer, root } = mount({ capabilities: { copy: false } });
		const search = root.querySelector<HTMLElement & { commands: { id: string }[] }>('.tell-me')!;
		const focus = () =>
			search.dispatchEvent(new FocusEvent('focusin', { bubbles: true, composed: true }));
		focus();
		expect(search.commands.map((command) => command.id)).not.toContain('copy');
		expect(search.commands.map((command) => command.id)).toContain('paste');
		viewer.update({ customization: null });
		focus();
		expect(search.commands.map((command) => command.id)).toContain('copy');
		viewer.destroy();
	});

	it('keeps commands hidden when the ribbon is relocalized', () => {
		const { viewer, root } = mount({ capabilities: { copy: false } });
		viewer.element.setAttribute('locale', 'fr');
		expect(root.querySelector<HTMLElement>('[command="copy"]')!.hidden).toBe(true);
		viewer.destroy();
	});
});

/**
 * Context menu for the document surface. Opens on right click, Shift+F10 or the ContextMenu key.
 * What it offers comes from context-menu-items.ts; this module owns the DOM, keyboard navigation,
 * dismissal and viewport clamping in the shared `office-ui-context-menu` element; this module
 * wires it to the editor.
 */
import { defineContextMenu } from '../controls-chrome';
import type { OfficeMenuItem, OfficeMenuState } from '../controls';
import type { EditorView } from 'prosemirror-view';
import { clipboardReadAllowed } from '../files/clipboard-read';
import { copyOrCut, pasteClipboard } from './context-menu-actions';
import { computeMenuItems, menuStateFromView, type MenuItem } from './context-menu-items';
import { removeLink } from './link-commands';
import { toggleFieldCodes } from './field-commands';
import { selectPictureAt } from './picture-format-commands';
import { selectObjectAt } from './arrange-selection';
import { translate, type EditorLocale } from './localization';
import type { RibbonAction } from './ribbon-action';
import type { NoteKind } from './note-commands';
import { withHostMenuItems } from '../embedding/host-menu';
import type { FindingMenu } from '../proofing/finding-menu';
import { withoutHiddenEntries } from 'ooxml-core/embedding';
import type { ResolvedWordCustomization, WordMenuContext } from './customization';

/** `items` without the `hidden` ids; a removed group start passes its separator on. */
export function withoutMenuItems(
	items: readonly MenuItem[],
	hidden: ReadonlySet<string>,
): MenuItem[] {
	return withoutHiddenEntries(items, (item) => hidden.has(item.id));
}

/** The snapshot a host command receives. */
function menuContext(view: EditorView, readOnly: boolean): WordMenuContext {
	const { from, to } = view.state.selection;
	const state = menuStateFromView(view, readOnly);
	return {
		selectedText: view.state.doc.textBetween(from, to, '\n'),
		from,
		to,
		readOnly: state.readOnly,
		inTable: state.inTable,
		onLink: state.onLink,
	};
}

export interface ContextMenuHost {
	/** Element the menu is appended to (inside the shadow root, so theme tokens apply). */
	container: HTMLElement;
	/** Element whose `contextmenu` events open the menu. */
	target: HTMLElement;
	view(): EditorView | undefined;
	/** Returns focus to the document surface (which may be non-editable). */
	focusDocument(): void;
	readOnly(): boolean;
	/** The footnote or endnote whose text editor is open, if any. */
	activeNote?(): { kind: NoteKind; id: string } | undefined;
	locale(): EditorLocale;
	run(action: RibbonAction): void;
	warn(message: string): void;
	/** The host customisation: entries capabilities remove and host commands to add. */
	customization(): ResolvedWordCustomization;
	/** What the host's proofing services found where the selection is. */
	finding?(view: EditorView): FindingMenu | undefined;
}

export interface ContextMenu {
	readonly isOpen: boolean;
	readonly element: HTMLElement | undefined;
	open(x: number, y: number): void;
	/** Opens at the caret, for Shift+F10 and the ContextMenu key. */
	openAtCaret(): void;
	close(restoreFocus?: boolean): void;
}

/** Browsers may also fire `contextmenu` for the key that we already handled; ignore that echo. */
const KEY_ECHO_MS = 500;

/**
 * A right click moves the caret, and the editor then scrolls it into view a frame or two after
 * the menu opened. Scrolls this soon after opening are that echo, not the user moving away.
 */
const SCROLL_SETTLE_MS = 300;

/** Where a right click opens the menu: the editing surface, or the print layout's pages. */
const MENU_SURFACE = '.ProseMirror, .dve-print-pages';

export function createContextMenu(host: ContextMenuHost): ContextMenu {
	let menu: (HTMLElement & { state: OfficeMenuState }) | undefined;
	let disposeDismiss: (() => void) | undefined;
	let keyOpenedAt = -Infinity;

	const close = (restoreFocus = true) => {
		if (!menu) return;
		menu.remove();
		menu = undefined;
		disposeDismiss?.();
		disposeDismiss = undefined;
		if (restoreFocus) host.focusDocument();
	};

	const execute = async (item: MenuItem, view: EditorView) => {
		const { command } = item;
		if (command.kind === 'ribbon') host.run(command.action);
		else if (command.kind === 'removeLink') {
			removeLink(view);
			view.focus();
		} else if (command.kind === 'toggleFieldCodes') {
			toggleFieldCodes(view, false);
			view.focus();
		} else if (command.op === 'paste') {
			if (!(await pasteClipboard(view)))
				host.warn(translate(host.locale(), 'menu.clipboardDenied'));
		} else if (host.customization().blockCopy) return;
		else if (!(await copyOrCut(view, command.op)))
			host.warn(translate(host.locale(), 'menu.clipboardDenied'));
	};

	const rows = (items: MenuItem[], locale: EditorLocale): OfficeMenuItem[] =>
		items.map((item) => ({
			id: item.id,
			label: item.text?.(locale) ?? translate(locale, item.label),
			disabled: item.disabled,
			separatorBefore: item.separatorBefore,
			...(item.heading ? { heading: translate(locale, item.heading) } : {}),
			...(item.checked !== undefined ? { checked: item.checked } : {}),
			...(item.disabled && item.reason ? { title: translate(locale, item.reason) } : {}),
		}));

	const watchDismissal = () => {
		const dismiss = () => close(false);
		const openedAt = performance.now();
		const scrolled = () => {
			if (performance.now() - openedAt >= SCROLL_SETTLE_MS) dismiss();
		};
		window.addEventListener('scroll', scrolled, true);
		// `scroll` is not composed, so the shadow-tree canvas needs its own listener.
		host.target.addEventListener('scroll', scrolled);
		window.addEventListener('resize', dismiss);
		window.addEventListener('blur', dismiss);
		return () => {
			window.removeEventListener('scroll', scrolled, true);
			host.target.removeEventListener('scroll', scrolled);
			window.removeEventListener('resize', dismiss);
			window.removeEventListener('blur', dismiss);
		};
	};

	const open = (x: number, y: number) => {
		const view = host.view();
		if (!view) return;
		close(false);
		defineContextMenu();
		const locale = host.locale();
		const resolved = host.customization();
		const items = withoutMenuItems(
			computeMenuItems(menuStateFromView(view, host.readOnly(), host.activeNote?.())),
			resolved.menuItems,
		);
		const finding = host.finding?.(view);
		const own = rows(items, locale);
		// A finding's suggestions come first, as in Word.
		if (finding && own[0]) own[0] = { ...own[0], separatorBefore: true };
		const extra = withHostMenuItems(
			[...(finding?.items ?? []), ...own],
			resolved.menuCommands,
			menuContext(view, host.readOnly()),
		);
		const element = document.createElement('office-ui-context-menu') as HTMLElement & {
			state: OfficeMenuState;
		};
		const state: OfficeMenuState = {
			x,
			y,
			label: finding?.label ?? translate(locale, 'menu.context'),
			items: extra.items,
		};
		element.state = state;
		element.addEventListener('office-menu-request', (event) => {
			const id = (event as CustomEvent<{ id: string }>).detail.id;
			if (id.startsWith('host:')) {
				close();
				extra.run(id);
				return;
			}
			if (finding?.items.some((item) => item.id === id)) {
				close();
				finding.run(id);
				return;
			}
			const item = items.find((candidate) => candidate.id === id);
			const current = host.view();
			if (!item || !current) return;
			close();
			void execute(item, current);
		});
		// Escape and Tab restore focus to the document; an outside click leaves it where it landed.
		element.addEventListener('office-menu-close', (event) =>
			close((event as CustomEvent<{ reason: string }>).detail.reason !== 'outside'),
		);
		menu = element;
		host.container.append(element);
		disposeDismiss = watchDismissal();
		if (items.some((item) => item.id === 'paste' && !item.disabled))
			void clipboardReadAllowed().then((allowed) => {
				if (allowed || menu !== element) return;
				const denied = translate(locale, 'menu.clipboardDenied');
				element.state = {
					...state,
					items: state.items.map((row) =>
						row.id === 'paste' ? { ...row, disabled: true, title: denied } : row,
					),
				};
			});
	};

	host.target.addEventListener('contextmenu', (event) => {
		if (!(event.target as Element).closest?.(MENU_SURFACE)) return;
		event.preventDefault();
		if (performance.now() - keyOpenedAt < KEY_ECHO_MS) return;
		const view = host.view();
		if (view && !selectPictureAt(view, event.target)) selectObjectAt(view, event.target);
		const { clientX, clientY } = event;
		// Let the browser and ProseMirror move the caret to the click before reading the selection.
		setTimeout(() => open(clientX, clientY), 0);
	});

	return {
		get isOpen() {
			return Boolean(menu);
		},
		get element() {
			return menu;
		},
		open,
		openAtCaret() {
			const view = host.view();
			if (!view) return;
			keyOpenedAt = performance.now();
			const caret = view.coordsAtPos(view.state.selection.head);
			open(caret.left, caret.bottom);
		},
		close,
	};
}

import {
	ribbonMenuArrowId,
	type RibbonCommandMenu,
	type RibbonGroupView,
} from '../render/ribbon-command-view';
import { showInTopLayer } from '../../ribbon/top-layer';

/** The section's groups as it draws them, with an arrow after each command that has a menu. */
export function withMenuArrows(groups: readonly RibbonGroupView[]): {
	groups: readonly RibbonGroupView[];
	menus: ReadonlyMap<string, RibbonCommandMenu>;
} {
	const menus = new Map<string, RibbonCommandMenu>();
	const drawn = groups.map((group) => {
		if (!group.commands.some(({ menu }) => menu)) return group;
		return {
			...group,
			commands: group.commands.flatMap((command) => {
				if (!command.menu) return [command];
				const id = ribbonMenuArrowId(command.id);
				menus.set(id, command.menu);
				const arrow = {
					id: id as typeof command.id,
					label: command.menu.label,
					icon: 'chevronDown',
					expanded: false,
					...(command.hidden ? { hidden: true } : {}),
				};
				return [command, arrow];
			}),
		};
	});
	return { groups: menus.size > 0 ? drawn : groups, menus };
}

/**
 * Opens `menu` under `button`. A chosen row is reported to `run`; the menu then goes away, as it
 * does on Escape, Tab or a press outside, and focus returns to the button.
 */
export function openRibbonMenu(
	button: Element,
	parent: Element,
	menu: RibbonCommandMenu,
	run: (id: string) => void,
	closed: () => void,
): () => void {
	const doc = button.ownerDocument;
	const element = doc.createElement('pptx-ui-context-menu');
	const { left, bottom } = button.getBoundingClientRect();
	element.state = {
		x: left,
		y: bottom,
		label: menu.label,
		items: menu.items.map((item) => ({ ...item })),
	};
	let pressed = false;
	const onPress = (): void => {
		pressed = true;
	};
	button.addEventListener('pointerdown', onPress);
	const close = (): void => {
		if (!element.isConnected) return;
		button.removeEventListener('pointerdown', onPress);
		element.remove();
		closed();
	};
	element.addEventListener('menu-request', (event) => {
		event.stopPropagation();
		close();
		run((event as CustomEvent<{ id: string }>).detail.id);
	});
	element.addEventListener('menu-close', (event) => {
		event.stopPropagation();
		if ((event as CustomEvent<{ reason: string }>).detail.reason !== 'outside') {
			close();
			return;
		}
		// A press on the arrow itself is outside too, but its click closes the menu: closing here
		// would make that click open it again.
		setTimeout(() => {
			if (!pressed) close();
			pressed = false;
		});
	});
	parent.append(element);
	// A collapsed group's flyout, which can hold the arrow, is in the top layer as well.
	showInTopLayer(element);
	return close;
}

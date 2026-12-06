import type { RibbonAction } from './ribbon-action';
import type { UnderlineKind } from './font-format';
import { emit } from './events';
import { openColorGridPopover } from './ribbon-color-grid';
import { splitInline, tool } from './ribbon-parts';
import type { RibbonIcon } from './ribbon-icons';

/** Split commands retain the default action while exposing Word's related choices. */
function split(
	main: HTMLButtonElement,
	label: string,
	choices: Array<[string, string]>,
	action: (value: string) => RibbonAction,
	large = false,
): HTMLElement {
	const control = splitInline(main, label, choices, action);
	control.classList.add('ribbon-command-split');
	if (large) control.classList.add('ribbon-command-split-large');
	return control;
}

export function pasteSplit(): HTMLElement {
	return split(
		tool('Paste', 'paste', { type: 'clipboard', key: 'paste' }, { large: true }),
		'Paste options',
		[
			['paste', 'Paste'],
			['text', 'Keep text only'],
			['special', 'Paste Special...'],
		],
		(value) =>
			value === 'special'
				? { type: 'formatDialog', kind: 'pasteSpecial' }
				: { type: 'clipboard', key: 'paste', plainText: value === 'text' },
		true,
	);
}

/**
 * Underline and its menu: the line styles, and Underline color, which opens Word's colour grid
 * (Automatic follows the text colour; a Theme Colors pick keeps its theme reference).
 */
export function underlineSplit(): HTMLElement {
	const control = split(
		tool('Underline', 'underline', { type: 'format', key: 'underline' }),
		'Underline style',
		[
			['single', 'Single'],
			['double', 'Double'],
			['dotted', 'Dotted'],
			['dash', 'Dashed'],
			['wave', 'Wave'],
			['none', '(none)'],
			['color', 'Underline color'],
		],
		(value) => ({ type: 'underline', value: value as UnderlineKind }),
	);
	const menu = control.querySelector('select')!;
	// Captured on the way down, so the menu's own handler never reports `color` as a style.
	control.addEventListener(
		'change',
		(event) => {
			if (menu.value !== 'color') return;
			event.stopPropagation();
			menu.selectedIndex = -1;
			openColorGridPopover(
				menu.parentElement ?? menu,
				(value, theme) =>
					emit(menu, 'ribbon-action', {
						type: 'underlineColor',
						value,
						...(theme ? { theme } : {}),
					}),
				{ noneLabel: 'Automatic' },
			);
		},
		true,
	);
	return control;
}

export function listSplit(key: 'bullet' | 'number'): HTMLElement {
	const label = key === 'bullet' ? 'Bulleted list' : 'Numbered list';
	const icon: RibbonIcon = key === 'bullet' ? 'bullets' : 'numbering';
	return split(
		tool(label, icon, { type: 'list', key }),
		key === 'bullet' ? 'Bullets options' : 'Numbering options',
		[
			[key, label],
			...(key === 'bullet' ? [['picture', 'Picture bullet...'] as [string, string]] : []),
			['remove', 'Remove list'],
		],
		(value) =>
			value === 'picture'
				? { type: 'pictureBullet' }
				: { type: 'list', key: value as 'bullet' | 'number' | 'remove' },
	);
}

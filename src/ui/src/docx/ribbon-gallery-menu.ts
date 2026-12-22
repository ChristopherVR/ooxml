import { galleryLook, type GalleryKind } from './ribbon-gallery-look';
import { closeRibbonPopover, mountPopover } from './ribbon-popover';
import type { RibbonAction } from './ribbon-action';
import type { RibbonIcon } from './ribbon-icons';
import { menuSelect } from './ribbon-parts';
import { emit } from './events';
import { localeOf, translate } from './localization';

export { galleryLook } from './ribbon-gallery-look';

/**
 * Dispatched while the pointer or the arrow keys are on an entry of a gallery with `preview`: the
 * action choosing it would raise, or `undefined` when the preview is over.
 */
export const RIBBON_PREVIEW = 'ribbon-preview';

/** A command listed under a gallery's entries, such as Line Spacing Options. */
export interface GalleryCommand {
	label: string;
	action: RibbonAction;
}

/**
 * A dropdown command like `menuSelect`, but choosing opens a gallery of page thumbnails (Word's
 * Margins, Size, Orientation and Columns) instead of the browser's plain list. The real `<select>`
 * stays in the DOM so the editor keeps reading and writing `select.value`, and the keyboard still
 * changes it directly.
 */
export function menuGallery(
	label: string,
	icon: RibbonIcon,
	kind: GalleryKind,
	values: Array<[string, string]>,
	action: (value: string) => RibbonAction,
	options: {
		compact?: boolean;
		momentary?: boolean;
		inline?: boolean;
		commands?: GalleryCommand[];
		/** Shows what an entry would do while the pointer is on it (`RIBBON_PREVIEW`). */
		preview?: boolean;
	} = {},
): HTMLElement {
	const wrap = menuSelect(label, icon, values, action, options);
	wrap.classList.add('ribbon-menu-gallery');
	const control = wrap.querySelector('select')!;
	control.setAttribute('aria-haspopup', 'menu');
	const preview = options.preview
		? (value: string | undefined) => {
				const detail = value === undefined ? undefined : action(value);
				wrap.dispatchEvent(
					new CustomEvent(RIBBON_PREVIEW, { detail, bubbles: true, composed: true }),
				);
			}
		: undefined;
	const open = () => {
		if (!control.disabled) openGallery(wrap, control, kind, options.commands ?? [], preview);
	};
	wrap.addEventListener('click', (event) => {
		if (control.disabled) return;
		event.preventDefault();
		open();
	});
	control.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' || event.key === ' ' || event.key === 'ArrowDown') {
			event.preventDefault();
			open();
		}
	});
	return wrap;
}

function openGallery(
	anchor: HTMLElement,
	control: HTMLSelectElement,
	kind: GalleryKind,
	commands: GalleryCommand[],
	preview?: (value: string | undefined) => void,
): void {
	const pop = document.createElement('div');
	pop.className = 'ribbon-popover ribbon-gallery-menu';
	if (kind === 'pictureStyle') pop.classList.add('picture-style-gallery');
	pop.setAttribute('role', 'menu');
	pop.setAttribute('aria-label', control.getAttribute('aria-label') ?? '');
	const locale = localeOf(anchor);
	const say = (text: string) => translate(locale, text as never);
	for (const option of [...control.options]) {
		const look = kind === 'list' ? undefined : galleryLook(kind, option.value, say);
		const item = document.createElement('button');
		item.type = 'button';
		item.setAttribute('role', 'menuitemradio');
		item.setAttribute('aria-checked', String(option.value === control.value));
		item.dataset.value = option.value;
		item.disabled = option.disabled;
		const reason = option.getAttribute('aria-description');
		if (item.disabled && reason) {
			item.title = reason;
			item.setAttribute('aria-description', reason);
		}
		const name = document.createElement('span');
		name.className = 'gallery-name';
		name.textContent = option.textContent;
		const words = document.createElement('span');
		words.className = 'gallery-words';
		words.append(name);
		if (look?.detail) {
			const detail = document.createElement('span');
			detail.className = 'gallery-detail';
			detail.textContent = look.detail;
			words.append(detail);
		}
		if (look) item.append(look.thumb);
		if (kind === 'pictureStyle') {
			item.title = option.textContent ?? '';
			item.setAttribute('aria-label', item.title);
		} else item.append(words);
		if (preview && !item.disabled)
			item.addEventListener('pointerenter', (event) => {
				if (event.pointerType !== 'touch') preview(option.value);
			});
		item.addEventListener('mousedown', (event) => event.preventDefault());
		item.addEventListener('click', () => {
			closeRibbonPopover();
			control.focus({ preventScroll: true });
			control.value = option.value;
			control.dispatchEvent(new Event('change', { bubbles: true }));
		});
		pop.append(item);
	}
	for (const command of commands) {
		const item = document.createElement('button');
		item.type = 'button';
		item.setAttribute('role', 'menuitem');
		item.className = 'gallery-command';
		item.textContent = say(command.label);
		item.addEventListener('mousedown', (event) => event.preventDefault());
		item.addEventListener('click', () => {
			closeRibbonPopover();
			control.focus({ preventScroll: true });
			emit(anchor, 'ribbon-action', command.action);
		});
		pop.append(item);
	}
	const over = preview && (() => preview(undefined));
	if (over) pop.addEventListener('pointerleave', over);
	if (!mountPopover(anchor, pop, control, 'start', undefined, over)) return;
	const items = [...pop.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
	const focus = (index: number) => {
		items.forEach((item, i) => (item.tabIndex = i === index ? 0 : -1));
		items[index]?.focus();
	};
	focus(
		Math.max(
			0,
			items.findIndex((item) => item.getAttribute('aria-checked') === 'true'),
		),
	);
	pop.addEventListener('keydown', (event) => {
		if (event.key === 'Tab') {
			closeRibbonPopover();
			control.focus({ preventScroll: true });
			return;
		}
		const current = items.findIndex((item) => item === event.target);
		const last = items.length - 1;
		const step =
			kind === 'pictureStyle'
				? items.filter((item) => item.offsetTop === items[0]?.offsetTop).length
				: 1;
		const next =
			event.key === 'Home'
				? 0
				: event.key === 'End'
					? last
					: kind === 'pictureStyle' && event.key === 'ArrowRight'
						? (current + 1) % items.length
						: kind === 'pictureStyle' && event.key === 'ArrowLeft'
							? (current + last) % items.length
							: event.key === 'ArrowDown'
								? (current + step) % items.length
								: event.key === 'ArrowUp'
									? (current + items.length - step) % items.length
									: undefined;
		if (next === undefined) return;
		event.preventDefault();
		focus(next);
		preview?.(items[next]?.dataset.value);
	});
}

import { placePopupAt } from '../../ribbon/popup-placement';

/**
 * PowerPoint's "More" button on an in-ribbon gallery (Transitions, Animations): it drops the
 * whole gallery down over the ribbon as a grid of every tile, rather than paging the one-row
 * strip sideways. The same tile buttons are shown, so their state, labels and handlers stay
 * as they are: the strip itself becomes the drop-down while `data-expanded` is set on the
 * gallery (the styles lay it out as a wrapping grid). Escape, a press outside, a resize or a
 * pick closes it.
 */
export interface StripGalleryExpander {
	readonly isOpen: boolean;
	close(focusMore?: boolean): void;
}

const TILE = 'button:not(:disabled)';

export function attachStripGalleryExpander(
	gallery: HTMLElement,
	strip: HTMLElement,
	more: HTMLButtonElement,
): StripGalleryExpander {
	const doc = gallery.ownerDocument;
	let open = false;
	more.setAttribute('aria-haspopup', 'true');
	more.setAttribute('aria-expanded', 'false');
	const tiles = () => [...strip.querySelectorAll<HTMLButtonElement>(TILE)];
	const place = (): void => {
		const box = gallery.getBoundingClientRect();
		strip.style.width = `${Math.round(box.width)}px`;
		// Drop down from the gallery's own top edge, over the in-ribbon row, as PowerPoint does.
		placePopupAt(strip, { left: box.left, top: box.top, bottom: box.top }, { gap: 0 });
	};
	const outside = (event: Event): void => {
		if (!event.composedPath().includes(gallery)) close(false);
	};
	const onResize = (): void => close(false);
	const listen = (on: boolean): void => {
		const method = on ? 'addEventListener' : 'removeEventListener';
		doc[method]('pointerdown', outside, true);
		doc.defaultView?.[method]('resize', onResize);
	};
	function close(focusMore = false): void {
		if (!open) return;
		open = false;
		delete gallery.dataset['expanded'];
		gallery.style.removeProperty('width');
		for (const name of ['width', 'left', 'top', 'max-height', 'overflow-y']) {
			strip.style.removeProperty(name);
		}
		delete strip.dataset['popupCapped'];
		more.setAttribute('aria-expanded', 'false');
		listen(false);
		if (focusMore) more.focus();
	}
	const show = (): void => {
		if (open) return;
		open = true;
		// Hold the gallery's place in the ribbon while its strip floats above it.
		gallery.style.width = `${Math.round(gallery.getBoundingClientRect().width)}px`;
		gallery.dataset['expanded'] = '';
		more.setAttribute('aria-expanded', 'true');
		strip.scrollLeft = 0;
		place();
		listen(true);
		const list = tiles();
		(list.find((tile) => tile.getAttribute('aria-pressed') === 'true') ?? list[0])?.focus({
			preventScroll: true,
		});
	};
	more.addEventListener('click', () => (open ? close(true) : show()));
	strip.addEventListener('keydown', (event) => {
		if (!open) return;
		const list = tiles();
		const from = list.indexOf(event.target as HTMLButtonElement);
		const move = (index: number): void => {
			event.preventDefault();
			list[(index + list.length) % list.length]?.focus();
		};
		if (event.key === 'Escape') {
			event.preventDefault();
			event.stopPropagation();
			close(true);
		} else if (event.key === 'Tab') {
			close(false);
		} else if (event.key === 'ArrowRight' || event.key === 'ArrowDown') {
			move(from + 1);
		} else if (event.key === 'ArrowLeft' || event.key === 'ArrowUp') {
			move(from < 0 ? -1 : from - 1);
		} else if (event.key === 'Home') {
			move(0);
		} else if (event.key === 'End') {
			move(-1);
		}
	});
	// A pick closes the drop-down and gives focus back to More, as a menu does.
	strip.addEventListener('click', (event) => {
		if (open && (event.target as Element | null)?.closest?.(TILE)) close(true);
	});
	return {
		get isOpen() {
			return open;
		},
		close,
	};
}

/** The expanded look shared by both galleries: the strip as a wrapping drop-down grid. */
export const STRIP_GALLERY_EXPANDED_CSS = `
.gallery[data-expanded] .strip { position:fixed; z-index:1300; box-sizing:border-box; flex-wrap:wrap; align-content:flex-start; overflow-x:hidden; overflow-y:auto; padding:4px; border:1px solid var(--pptx-border,#374151); border-radius:4px; background:var(--pptx-popover,var(--pptx-card,#1f1f2e)); color:var(--pptx-popover-foreground,var(--pptx-foreground,#f8fafc)); box-shadow:0 8px 24px #0005; scroll-snap-type:none; }
.gallery[data-expanded] .more { background:var(--pptx-accent,#33334d); }
@media (forced-colors: active) { .gallery[data-expanded] .strip { border-color:ButtonText; } }
`;

// The bar between the two windows of View Side by Side: drag it, or use the arrow keys, Home and
// End, to give one of them more of the screen. Reset Window Position shares it equally again.
import type { WindowBox } from 'ooxml-core/xlsx/ui';
import { clampSize, splitterKey, type SplitterInput } from '../../vba/editor/editor-splitters';

/** Neither window gets smaller than this much of the area, in percent. */
const LEAST = 20;

type Orientation = SplitterInput['orientation'];

/** How the bar between two arranged windows runs; windows that overlap have none. */
export function dividerBetween(boxes: readonly WindowBox[]): Orientation | undefined {
	const [first] = boxes;
	if (!first || boxes.length !== 2) return undefined;
	if (first.width === 100) return 'horizontal';
	return first.height === 100 ? 'vertical' : undefined;
}

/** Adds the bar to `area`, between the two `frames`; `change` hears the first one's percentage. */
export function mountDivider(
	area: HTMLElement,
	frames: readonly HTMLElement[],
	orientation: Orientation,
	share: number,
	change: (share: number) => void,
): HTMLElement {
	const vertical = orientation === 'vertical';
	const [start, extent] = vertical ? (['left', 'width'] as const) : (['top', 'height'] as const);
	const bar = area.ownerDocument.createElement('div');
	const place = (next: number): void => {
		share = Math.min(Math.max(next, LEAST), 100 - LEAST);
		frames[0]!.style[extent] = `${share}%`;
		frames[1]!.style[start] = `${share}%`;
		frames[1]!.style[extent] = `${100 - share}%`;
		bar.style[start] = `${share}%`;
		bar.setAttribute('aria-valuenow', String(Math.round(share)));
		change(share);
	};
	/** The bar in pixels of the area as it is now. */
	const now = () => {
		const size = (vertical ? area.clientWidth : area.clientHeight) || 1;
		const edge = (size * LEAST) / 100;
		return { size, value: (size * share) / 100, min: edge, max: size - edge };
	};
	bar.className = 'xve-window-divider';
	bar.tabIndex = 0;
	bar.setAttribute('role', 'separator');
	bar.setAttribute('aria-orientation', orientation);
	bar.setAttribute('aria-valuemin', String(LEAST));
	bar.setAttribute('aria-valuemax', String(100 - LEAST));
	bar.addEventListener('keydown', (event) => {
		const { size, ...at } = now();
		const next = splitterKey({ orientation, label: '', controls: '', change() {}, ...at }, event);
		if (next === null) return;
		event.preventDefault();
		event.stopPropagation();
		place((next / size) * 100);
	});
	bar.addEventListener('pointerdown', (event) => {
		if (event.button !== 0) return;
		event.preventDefault();
		bar.focus();
		bar.setPointerCapture?.(event.pointerId);
		const pressed = vertical ? event.clientX : event.clientY;
		const { size, value, min, max } = now();
		const move = (moved: PointerEvent): void => {
			const by = (vertical ? moved.clientX : moved.clientY) - pressed;
			place((clampSize(value + by, min, max) / size) * 100);
		};
		const up = (): void => {
			bar.removeEventListener('pointermove', move);
			bar.removeEventListener('pointerup', up);
			bar.removeEventListener('pointercancel', up);
		};
		bar.addEventListener('pointermove', move);
		bar.addEventListener('pointerup', up);
		bar.addEventListener('pointercancel', up);
	});
	place(share);
	area.append(bar);
	return bar;
}

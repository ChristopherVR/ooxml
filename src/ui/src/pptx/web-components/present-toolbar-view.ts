import {
	formatElapsed,
	formatSlideCounter,
	HIGHLIGHTER_COLORS,
	PEN_COLORS,
	PRESENT_TOOLBAR_COLLAPSIBLE,
	PRESENT_TOOLBAR_CONTROLS,
	presentToolbarBlackboardActive,
	showAutoAdvanceLabelKey,
} from '../render';
import type {
	ChromeTranslate,
	PresentToolbarIntent,
	PresentToolbarTool,
	PresentToolbarViewState,
} from '../render';
import { createLucideIcon } from './lucide-icon';
import type { LucideIconName } from './lucide-icon';

type PaletteTool = 'pen' | 'highlighter';
const PALETTES: Record<PaletteTool, readonly string[]> = {
	pen: PEN_COLORS,
	highlighter: HIGHLIGHTER_COLORS,
};
const identity: ChromeTranslate = (key) => key;

export interface PresentToolbarView {
	bar: HTMLElement;
	render(state: PresentToolbarViewState): void;
	/** Update the elapsed readout; ticks call this once a second. */
	renderElapsed(startTime: number | null): void;
	/** Close the colour palettes and the More panel. */
	closePalettes(): void;
	/** Puts Update Slides, which shows while a newer version waits, before Presenter View and End. */
	placeUpdate(button: HTMLElement, status: HTMLElement): void;
}

const MORE_LABEL_KEY = 'pptx.presentationToolbar.moreTools';

/** Build the show toolbar DOM once from the shared inventory; `render` only patches. */
export function createPresentToolbarView(
	doc: Document,
	emit: (intent: PresentToolbarIntent) => void,
): PresentToolbarView {
	const el = <K extends keyof HTMLElementTagNameMap>(tag: K, className = '') => {
		const node = doc.createElement(tag);
		node.className = className;
		return node;
	};
	const buttons = new Map<string, HTMLButtonElement>();
	const labelled: [HTMLElement, string][] = [];
	const bar = el('div', 'bar');
	bar.setAttribute('part', 'bar');
	// A click on the bar must not advance the slide underneath it.
	bar.addEventListener('click', (event) => event.stopPropagation());
	let counter!: HTMLElement;
	let elapsed!: HTMLElement;
	const bars = new Map<PaletteTool, HTMLElement>();
	const palettes = new Map<PaletteTool, { box: HTMLElement; swatches: HTMLButtonElement[] }>();
	let open: PaletteTool | null = null;
	// On a narrow screen the secondary tools sit in a panel the More button opens
	// (`PRESENT_TOOLBAR_COLLAPSIBLE`). On a wide one the panel is `display:
	// contents` and More is not drawn, so the bar is the same row it always was.
	// The open state only matters to the narrow layout; see the element's styles.
	const more = el('button', 'more');
	more.type = 'button';
	more.dataset.pptxPresentMore = '';
	more.setAttribute('aria-expanded', 'false');
	more.setAttribute('aria-controls', 'pptx-present-more');
	more.append(createLucideIcon(doc, 'ellipsis'));
	labelled.push([more, MORE_LABEL_KEY]);
	const panel = el('div', 'secondary');
	panel.id = 'pptx-present-more';
	panel.setAttribute('part', 'more-panel');
	panel.dataset.pptxPresentMorePanel = '';
	const setMoreOpen = (value: boolean): void => {
		panel.classList.toggle('open', value);
		more.setAttribute('aria-expanded', String(value));
	};
	const syncPalettes = (): void => {
		for (const [tool, { box }] of palettes) {
			box.hidden = open !== tool;
		}
	};
	const closePalettes = (): void => {
		open = null;
		syncPalettes();
		setMoreOpen(false);
	};
	const togglePalette = (tool: PaletteTool): void => {
		open = open === tool ? null : tool;
		syncPalettes();
	};
	const moreOpen = (): boolean => more.getAttribute('aria-expanded') === 'true';
	more.addEventListener('click', () => {
		const next = !moreOpen();
		closePalettes();
		setMoreOpen(next);
	});
	// Escape while the panel is open closes it and returns to More, rather than
	// reaching the show's own Escape (which ends the show).
	bar.addEventListener('keydown', (event) => {
		if (event.key !== 'Escape' || !moreOpen()) {
			return;
		}
		event.preventDefault();
		event.stopPropagation();
		closePalettes();
		more.focus();
	});
	const button = (id: string, className: string, icon: LucideIconName, labelKey: string) => {
		const node = el('button', className);
		node.type = 'button';
		node.dataset.pptxPresentControl = id;
		node.append(createLucideIcon(doc, icon));
		buttons.set(id, node);
		labelled.push([node, labelKey]);
		return node;
	};
	let group: HTMLElement | null = null;
	for (const control of PRESENT_TOOLBAR_CONTROLS) {
		const icon = control.icon as LucideIconName | undefined;
		const labelKey = control.labelKey ?? '';
		let node: HTMLElement;
		if (control.kind === 'divider') {
			node = el('div', 'divider');
			node.dataset.pptxPresentControl = control.id;
		} else if (control.kind === 'counter') {
			node = counter = el('span', 'counter');
			node.dataset.pptxPresentControl = control.id;
		} else if (control.kind === 'timer') {
			node = el('div', 'timer');
			node.dataset.pptxPresentControl = control.id;
			elapsed = el('span');
			node.append(createLucideIcon(doc, icon as LucideIconName), elapsed);
			labelled.push([node, labelKey]);
		} else {
			const id = control.id;
			node = button(id, control.kind === 'caret' ? 'caret' : id, icon as LucideIconName, labelKey);
			if (id === 'previous' || id === 'next') {
				node.addEventListener('click', () =>
					emit({ id: 'move', direction: id === 'next' ? 1 : -1 }),
				);
			} else if (id === 'pen' || id === 'highlighter') {
				const tool: PaletteTool = id;
				const swatch = el('span', 'swatch-bar');
				bars.set(tool, swatch);
				node.append(swatch);
				node.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'tool', tool });
				});
				node.addEventListener('contextmenu', (event) => {
					event.preventDefault();
					togglePalette(tool);
				});
			} else if (id === 'pen-color' || id === 'highlighter-color') {
				const tool: PaletteTool = id === 'pen-color' ? 'pen' : 'highlighter';
				node.addEventListener('click', () => togglePalette(tool));
			} else if (id === 'laser' || id === 'eraser') {
				node.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'tool', tool: id satisfies PresentToolbarTool });
				});
			} else if (id === 'auto-advance') {
				node.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'autoAdvance' });
				});
			} else if (id === 'blackboard') {
				node.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'blackboard' });
				});
			} else if (id === 'clear') {
				node.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'clear' });
				});
			} else if (id === 'presenter-view') {
				node.addEventListener('click', () => emit({ id: 'presenterView' }));
			} else if (id === 'end') {
				node.addEventListener('click', () => emit({ id: 'end' }));
			}
		}
		// The secondary slots land in the More panel, which follows the More button.
		const parent = PRESENT_TOOLBAR_COLLAPSIBLE.includes(control.id) ? panel : bar;
		if (parent === panel && !bar.contains(panel)) {
			bar.append(more, panel);
		}
		if (control.id === 'pen' || control.id === 'highlighter') {
			group = el('div', 'group');
			group.append(node);
			parent.append(group);
		} else if ((control.id === 'pen-color' || control.id === 'highlighter-color') && group) {
			const tool: PaletteTool = control.id === 'pen-color' ? 'pen' : 'highlighter';
			const box = el('div', 'palette');
			box.hidden = true;
			const swatches = PALETTES[tool].map((color) => {
				const swatch = el('button', 'swatch');
				swatch.type = 'button';
				swatch.dataset.color = color;
				swatch.style.backgroundColor = color;
				swatch.addEventListener('click', () => {
					closePalettes();
					emit({ id: 'color', tool, color });
				});
				return swatch;
			});
			box.append(...swatches);
			palettes.set(tool, { box, swatches });
			group.append(node, box);
			group = null;
		} else {
			parent.append(node);
		}
	}
	const get = (id: string) => buttons.get(id)!;
	const renderElapsed = (startTime: number | null): void => {
		elapsed.textContent = formatElapsed(startTime ? Math.max(0, Date.now() - startTime) : 0);
	};
	// Only a slide with a timing has anything to pause, so the button is absent on
	// the others. Its name and icon say what it does next, so it has no pressed state.
	const renderAutoAdvance = (
		state: PresentToolbarViewState['autoAdvance'],
		t: ChromeTranslate,
	): void => {
		const node = get('auto-advance');
		if (!state) {
			node.remove();
			return;
		}
		const label = t(showAutoAdvanceLabelKey(state));
		node.setAttribute('aria-label', label);
		node.title = label;
		if (node.dataset.state !== state) {
			node.dataset.state = state;
			node.replaceChildren(createLucideIcon(doc, state === 'paused' ? 'play' : 'pause'));
		}
		if (node.parentElement !== panel) {
			panel.querySelector('[data-pptx-present-control="timer"]')?.after(node);
		}
	};
	return {
		bar,
		closePalettes,
		renderElapsed,
		placeUpdate: (update, status) => bar.insertBefore(update, get('presenter-view')).after(status),
		render(state) {
			const t = state.translate ?? identity;
			for (const [node, key] of labelled) {
				const text = t(key);
				node.setAttribute('aria-label', text);
				node.title = text;
			}
			counter.textContent = formatSlideCounter(state.current, state.total);
			get('previous').disabled = state.current <= 0;
			get('next').disabled = state.current >= state.total - 1;
			get('clear').disabled = !(state.hasSlideAnnotations ?? state.hasAnnotations);
			const press = (id: string, on: boolean) => get(id).setAttribute('aria-pressed', String(on));
			for (const tool of ['laser', 'pen', 'highlighter', 'eraser'] as const) {
				press(tool, state.tool === tool);
			}
			press('blackboard', presentToolbarBlackboardActive(state));
			press('presenter-view', state.presenterViewActive === true);
			renderAutoAdvance(state.autoAdvance, t);
			// Absent (not merely hidden) when the host cannot open a presenter view.
			const presenterView = get('presenter-view');
			if (state.presenterViewVisible !== true) {
				presenterView.remove();
			} else if (!presenterView.isConnected) {
				bar.insertBefore(presenterView, get('end'));
			}
			bars.get('pen')!.style.backgroundColor = state.penColor;
			bars.get('highlighter')!.style.backgroundColor = state.highlighterColor;
			for (const [tool, { swatches }] of palettes) {
				const current = tool === 'pen' ? state.penColor : state.highlighterColor;
				for (const swatch of swatches) {
					swatch.setAttribute('aria-pressed', String(swatch.dataset.color === current));
					swatch.setAttribute(
						'aria-label',
						t(
							tool === 'pen'
								? 'pptx.presentationToolbar.penColorValue'
								: 'pptx.presentationToolbar.highlighterColorValue',
							{ color: swatch.dataset.color ?? '' },
						),
					);
				}
			}
			renderElapsed(state.startTime);
		},
	};
}

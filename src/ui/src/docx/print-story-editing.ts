import type { Block, DocumentModel } from 'ooxml-core/docx';
import type { PartsController } from './parts-controller';
import type { HeaderFooterSlotName } from './header-footer-editor';
import { effectiveHeaderFooter } from './header-footer-link';
import { newHeaderFooterId } from './header-footer-commands';
import { headerFooterElement } from './print-header-footer';
import { lazyModule } from '../lazy-module';
import { STORY_FLOAT_TOOLS } from './print-float-selection';
import { HEADER_FOOTER_CUES, addStoryCues, removeStoryCues } from './print-story-cues';
import type { EditorLocale } from './localization';

export interface PrintStoryHost {
	/** The `.dve-print-pages` element. */
	pages: HTMLElement;
	parts: Pick<PartsController, 'editOnPage' | 'closeOpenStory'> &
		Partial<Pick<PartsController, 'activeView'>>;
	model(): DocumentModel;
	printActive(): boolean;
	/** `page` is the zero-based index of the page the open editor lives on. */
	holdLayout(held: boolean, page?: number): void;
	/** The interface language, for the story tabs `customization.headerFooterCues` draws. */
	locale?(): EditorLocale;
}

const EDITING = 'dve-print-story-editing';
const withStoryFloats = lazyModule(() => import('./drawing-overlays'));
const isPages = (node: Node) =>
	node instanceof HTMLElement &&
	(node.classList.contains('dve-print-pages') || node.classList.contains('dve-print-page'));

/** The header or footer area of a page under a viewport point, or undefined for the body. */
function areaAt(
	sheet: HTMLElement,
	clientY: number,
): { kind: 'headers' | 'footers'; element: HTMLElement | null } | undefined {
	const rect = sheet.getBoundingClientRect();
	const scale = (sheet.offsetHeight ? rect.height / sheet.offsetHeight : 1) || 1;
	const y = (clientY - rect.top) / scale;
	const header = sheet.querySelector<HTMLElement>(':scope > .dve-print-header');
	const footer = sheet.querySelector<HTMLElement>(':scope > .dve-print-footer');
	// A tall header or footer reaches into the body area; its own box counts as the story.
	const headerBottom = header ? (header.getBoundingClientRect().bottom - rect.top) / scale : 0;
	if (y < Math.max(Number(sheet.dataset.marginTop), headerBottom))
		return { kind: 'headers', element: header };
	const footerTop = footer ? (footer.getBoundingClientRect().top - rect.top) / scale : Infinity;
	if (y > Math.min(sheet.offsetHeight - Number(sheet.dataset.marginBottom), footerTop))
		return { kind: 'footers', element: footer };
	return undefined;
}

/**
 * Double-clicking a page's header or footer area edits it in place, as in Word: the body dims, the
 * Header & Footer ribbon tab appears, and Escape or a double-click on the body closes it.
 */
export function attachPrintStoryEditing(host: PrintStoryHost): () => void {
	const controller = new AbortController();
	let editing: HTMLElement | undefined;
	let cues: MutationObserver | undefined;
	/** The story's floating drawings on the page, which the open editor draws itself. */
	let hidden: HTMLElement[] = [];
	let detachFloats: (() => void) | undefined;
	const finish = () => {
		editing = undefined;
		detachFloats?.();
		detachFloats = undefined;
		for (const element of hidden.splice(0)) element.style.visibility = '';
		cues?.disconnect();
		cues = undefined;
		removeStoryCues(host.pages);
		host.pages.classList.remove(EDITING);
		host.holdLayout(false);
	};
	// customization.headerFooterCues: every page shown while the story is open is marked, those
	// Print Layout draws later (scrolling) too. The option can change while the story is open
	// (`applyViewOptions` toggles the class), so the cues follow the class until the story closes.
	const showCues = (open: { sheet: HTMLElement; kind: 'headers' | 'footers' }) => {
		const sync = () => {
			if (!host.pages.classList.contains(HEADER_FOOTER_CUES)) {
				removeStoryCues(host.pages);
				return;
			}
			const model = host.model();
			const locale = host.locale?.() ?? 'en';
			for (const sheet of host.pages.querySelectorAll<HTMLElement>('.dve-print-page'))
				addStoryCues(sheet, model, locale, open);
		};
		sync();
		// Only pages added or redrawn and the option's class matter, not typing in the open story.
		cues = new MutationObserver((records) => {
			if (
				records.some(({ type, target }) =>
					type === 'attributes' ? target === host.pages : isPages(target),
				)
			)
				sync();
		});
		cues.observe(host.pages, {
			childList: true,
			subtree: true,
			attributes: true,
			attributeFilter: ['class'],
		});
	};
	host.pages.addEventListener(
		'dblclick',
		(event) => {
			if (!host.printActive() || !(event.target instanceof Element)) return;
			if (editing) {
				if (!event.target.closest('.dve-header-footer-editing')) {
					host.parts.closeOpenStory();
					event.stopPropagation();
					event.preventDefault();
				}
				return;
			}
			const sheet = event.target.closest<HTMLElement>('.dve-print-page');
			if (!sheet?.dataset.sectionIndex) return;
			const area = areaAt(sheet, event.clientY);
			if (!area) return;
			const sectionIndex = Number(sheet.dataset.sectionIndex);
			const slot = (sheet.dataset.headerFooterSlot ?? 'default') as HeaderFooterSlotName;
			const model = host.model();
			const stored = effectiveHeaderFooter(model, sectionIndex, area.kind, slot);
			const blocks: Block[] = stored?.blocks ?? [
				{ type: 'paragraph', id: newHeaderFooterId(), runs: [] },
			];
			const kind = area.kind === 'headers' ? 'header' : 'footer';
			let container = area.element;
			if (!container) {
				// An empty story has no element yet; give it the place a header or footer would take.
				container = headerFooterElement(kind);
				container.style.left = `${sheet.dataset.marginLeft}px`;
				container.style.right = `${sheet.dataset.marginRight}px`;
				container.style[kind === 'header' ? 'top' : 'bottom'] =
					`${sheet.dataset[kind === 'header' ? 'headerDistance' : 'footerDistance']}px`;
				sheet.append(container);
			}
			host.holdLayout(true, Number(sheet.dataset.pageIndex));
			const target = container;
			// The page that the editor's floating drawings are placed on (`picture-float-style.ts`).
			target.style.setProperty('--dve-page-width', `${sheet.offsetWidth}px`);
			target.style.setProperty('--dve-margin-left', `${sheet.dataset.marginLeft}px`);
			target.style.setProperty('--dve-margin-right', `${sheet.dataset.marginRight}px`);
			const opened = host.parts.editOnPage({
				container: target,
				kind: area.kind,
				slot,
				sectionIndex,
				blocks,
				closed: finish,
			});
			if (!opened) {
				host.holdLayout(false);
				if (!area.element) target.remove();
				return;
			}
			editing = target;
			hidden = [
				...sheet.querySelectorAll<HTMLElement>(`:scope > .dve-print-float[data-story="${kind}"]`),
			];
			for (const element of hidden) element.style.visibility = 'hidden';
			host.pages.classList.add(EDITING);
			const view = host.parts.activeView?.();
			if (view)
				// Without it the drawings are still selected and changed from the ribbon.
				void withStoryFloats(
					({ attachPrintStoryFloats }) => {
						if (editing === target && !view.isDestroyed)
							detachFloats = attachPrintStoryFloats(target, view, STORY_FLOAT_TOOLS);
					},
					() => undefined,
				);
			showCues({ sheet, kind: area.kind });
			event.preventDefault();
			event.stopPropagation();
		},
		{ capture: true, signal: controller.signal },
	);
	// While a story is open the body cannot take focus or a caret; the editor keeps it.
	host.pages.addEventListener(
		'pointerdown',
		(event) => {
			if (!editing || !(event.target instanceof Element)) return;
			// The handles of a drawing of the story are drawn on the page, beside it.
			if (
				event.target.closest(
					'.dve-header-footer-editing, .dve-print-float-handle, .office-warp-handle',
				)
			)
				return;
			event.preventDefault();
			event.stopImmediatePropagation();
		},
		{ capture: true, signal: controller.signal },
	);
	return () => {
		controller.abort();
		if (editing) host.parts.closeOpenStory();
	};
}

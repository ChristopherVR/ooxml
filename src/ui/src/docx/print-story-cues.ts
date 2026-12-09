import type { DocumentModel } from 'ooxml-core/docx';
import type { HeaderFooterSlotName } from './header-footer-editor';
import { headerFooterStoryName } from './search-panel-options';
import type { EditorLocale } from './localization';

/** Set on the Print Layout pages by `customization.headerFooterCues`. */
export const HEADER_FOOTER_CUES = 'dve-print-header-footer-cues';
const CUE = 'dve-print-story-cue';

function px(value: string | undefined): number {
	const number = Number.parseFloat(value ?? '');
	return Number.isFinite(number) ? number : 0;
}

/**
 * Where a page's header ends and its footer starts, in the page's own pixels, as Word draws its
 * dashed lines: at the margin, or past it when the story is taller.
 */
function edges(sheet: HTMLElement): { header: number; footer: number } {
	const height = sheet.offsetHeight || px(sheet.style.height);
	const header = sheet.querySelector<HTMLElement>(':scope > .dve-print-header');
	const footer = sheet.querySelector<HTMLElement>(':scope > .dve-print-footer');
	const marginTop = px(sheet.dataset.marginTop);
	const marginBottom = px(sheet.dataset.marginBottom);
	const headerBottom = header ? px(header.style.top) + px(header.style.height) : 0;
	const footerTop = footer ? height - px(footer.style.bottom) - px(footer.style.height) : height;
	return {
		header: Math.max(marginTop, headerBottom),
		footer: Math.min(height - marginBottom, footerTop),
	};
}

function cue(
	kind: 'header' | 'footer',
	label: string,
	top: number,
	left: number,
	active: boolean,
): HTMLElement {
	const line = document.createElement('div');
	line.className = CUE;
	line.dataset.kind = kind;
	line.toggleAttribute('data-active', active);
	line.setAttribute('aria-hidden', 'true');
	line.style.top = `${top}px`;
	const tab = document.createElement('span');
	tab.className = `${CUE}-label`;
	tab.textContent = label;
	tab.style.left = `${left}px`;
	line.append(tab);
	return line;
}

/**
 * Marks every page's header and footer while one is open, as Word does: a dashed line where the
 * story meets the body and a tab naming it ("First page header", "-Section 2-" when the document
 * has several sections). `open` is the story being edited, whose tab is drawn as the active one.
 */
export function addStoryCues(
	sheet: HTMLElement,
	model: DocumentModel,
	locale: EditorLocale,
	open?: { sheet: HTMLElement; kind: 'headers' | 'footers' },
): void {
	if (!sheet.dataset.sectionIndex || sheet.querySelector(`:scope > .${CUE}`)) return;
	const sectionIndex = Number(sheet.dataset.sectionIndex);
	const slot = (sheet.dataset.headerFooterSlot ?? 'default') as HeaderFooterSlotName;
	const sections = model.sections?.length ?? 1;
	const left = px(sheet.dataset.marginLeft);
	const { header, footer } = edges(sheet);
	const name = (kind: 'header' | 'footer') =>
		headerFooterStoryName(locale, kind, slot, sections > 1 ? sectionIndex : undefined);
	const here = open?.sheet === sheet;
	sheet.append(
		cue('header', name('header'), header, left, here && open?.kind === 'headers'),
		cue('footer', name('footer'), footer, left, here && open?.kind === 'footers'),
	);
}

export function removeStoryCues(root: ParentNode): void {
	for (const element of root.querySelectorAll(`.${CUE}`)) element.remove();
}
